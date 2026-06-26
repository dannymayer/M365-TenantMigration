#Requires -Version 5.1

<#
.SYNOPSIS
    Pre-flight readiness check for the cross-tenant migration suite.

.DESCRIPTION
    Verifies, BEFORE any change is made, that the workstation and tenants are
    ready. Read-only. Runs a series of checks and prints a pass/warn/fail table,
    then writes a readiness report CSV. Returns a non-zero count of failures in
    the summary so it can gate an automated pipeline.

    Checks performed:
      * Required PowerShell modules are installed (and their versions).
      * The configuration parses and contains the required sections/keys.
      * (Unless -Offline) Microsoft Graph connectivity to the TARGET tenant, and
        that the configured license SKUs exist with at least one available unit.
      * (Unless -Offline) Presence of a Cross-Tenant User Data Migration style SKU
        in the target tenant (heuristic match; reported for the admin to confirm).
      * (-IncludeSource) Graph connectivity to the SOURCE tenant.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER Offline
    Run only the module + configuration checks; skip all live tenant connections.

.PARAMETER IncludeSource
    Also test Microsoft Graph connectivity to the source tenant.

.EXAMPLE
    .\01-Test-MigrationReadiness.ps1 -ConfigPath ..\config\MigrationConfig.psd1

.EXAMPLE
    .\01-Test-MigrationReadiness.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Offline
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter()]
    [switch]$Offline,

    [Parameter()]
    [switch]$IncludeSource
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

$results = [System.Collections.Generic.List[object]]::new()
function Add-Check {
    param(
        [Parameter(Mandatory)][string]$Area,
        [Parameter(Mandatory)][string]$Check,
        [Parameter(Mandatory)][ValidateSet('Pass', 'Warn', 'Fail')][string]$Status,
        [string]$Detail = ''
    )
    $results.Add([pscustomobject]@{ Area = $Area; Check = $Check; Status = $Status; Detail = $Detail })
}

try {
    # --- Module checks -----------------------------------------------------
    $requiredModules = @(
        'Microsoft.Graph.Authentication',
        'Microsoft.Graph.Applications',
        'ExchangeOnlineManagement',
        'Microsoft.Online.SharePoint.PowerShell'
    )
    foreach ($module in $requiredModules) {
        $found = Get-Module -ListAvailable -Name $module |
            Sort-Object Version -Descending | Select-Object -First 1
        if ($found) {
            Add-Check -Area 'Modules' -Check $module -Status 'Pass' -Detail "v$($found.Version)"
        }
        else {
            Add-Check -Area 'Modules' -Check $module -Status 'Fail' -Detail 'Not installed. Run 00-Install-Prerequisites.ps1.'
        }
    }

    # --- Configuration checks ---------------------------------------------
    foreach ($section in @('SourceTenant', 'TargetTenant', 'MailboxMigration', 'Paths')) {
        if ($cfg.ContainsKey($section)) {
            Add-Check -Area 'Config' -Check "Section '$section'" -Status 'Pass'
        }
        else {
            Add-Check -Area 'Config' -Check "Section '$section'" -Status 'Fail' -Detail 'Missing from config.'
        }
    }

    # Tenant IDs should be GUIDs, not domains (the EXO org-relationship cmdlets require GUIDs).
    foreach ($side in @('SourceTenant', 'TargetTenant')) {
        if ($cfg.ContainsKey($side) -and $cfg[$side].ContainsKey('TenantId')) {
            $id = $cfg[$side].TenantId
            $isGuid = [guid]::TryParse($id, [ref]([guid]::Empty))
            $isPlaceholder = $id -match '^0{8}-|^1{8}-'
            if ($isPlaceholder) {
                Add-Check -Area 'Config' -Check "$side.TenantId" -Status 'Fail' -Detail 'Still the example placeholder GUID.'
            }
            elseif ($isGuid) {
                Add-Check -Area 'Config' -Check "$side.TenantId" -Status 'Pass'
            }
            else {
                Add-Check -Area 'Config' -Check "$side.TenantId" -Status 'Fail' -Detail 'Must be a tenant GUID, not a domain name.'
            }
        }
    }

    if ($Offline) {
        Write-MigrationLog -Message 'Offline mode: skipping live tenant connectivity checks.' -Level Info
    }
    else {
        # --- Target Graph connectivity + licensing -------------------------
        try {
            Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId -Scopes @('Organization.Read.All')
            Add-Check -Area 'Connectivity' -Check 'Graph (target)' -Status 'Pass'

            $skus = Get-MgSubscribedSku -All -ErrorAction Stop
            foreach ($sku in $cfg.TargetTenant.LicenseSkuIds) {
                $match = $skus | Where-Object { $_.SkuPartNumber -eq $sku }
                if (-not $match) {
                    Add-Check -Area 'Licensing' -Check "SKU $sku" -Status 'Fail' -Detail 'Not present in target tenant.'
                }
                else {
                    $available = $match.PrepaidUnits.Enabled - $match.ConsumedUnits
                    $status = if ($available -gt 0) { 'Pass' } else { 'Warn' }
                    Add-Check -Area 'Licensing' -Check "SKU $sku" -Status $status `
                        -Detail "$available of $($match.PrepaidUnits.Enabled) available."
                }
            }

            # Heuristic: surface any cross-tenant / migration SKU for the admin to confirm.
            $xtSku = $skus | Where-Object { $_.SkuPartNumber -match 'CROSSTENANT|CROSS_TENANT|MIGRATION' }
            if ($xtSku) {
                foreach ($s in $xtSku) {
                    $available = $s.PrepaidUnits.Enabled - $s.ConsumedUnits
                    $status = if ($available -gt 0) { 'Pass' } else { 'Warn' }
                    Add-Check -Area 'Licensing' -Check "Cross-tenant SKU $($s.SkuPartNumber)" -Status $status `
                        -Detail "$available of $($s.PrepaidUnits.Enabled) available."
                }
            }
            else {
                Add-Check -Area 'Licensing' -Check 'Cross-Tenant User Data Migration SKU' -Status 'Warn' `
                    -Detail 'No matching SKU found by name; confirm migration licenses are present in the target tenant.'
            }
        }
        catch {
            Add-Check -Area 'Connectivity' -Check 'Graph (target)' -Status 'Fail' -Detail $_.Exception.Message
        }

        # --- Source Graph connectivity (optional) --------------------------
        if ($IncludeSource) {
            try {
                Connect-MigrationGraph -TenantId $cfg.SourceTenant.TenantId -Scopes @('Organization.Read.All')
                Add-Check -Area 'Connectivity' -Check 'Graph (source)' -Status 'Pass'
            }
            catch {
                Add-Check -Area 'Connectivity' -Check 'Graph (source)' -Status 'Fail' -Detail $_.Exception.Message
            }
        }
    }

    # --- Report ------------------------------------------------------------
    $results | Format-Table -AutoSize

    if (-not (Test-Path -LiteralPath $cfg.Paths.ExportRoot)) {
        New-Item -Path $cfg.Paths.ExportRoot -ItemType Directory -Force | Out-Null
    }
    $reportPath = Join-Path $cfg.Paths.ExportRoot 'readiness-report.csv'
    $results | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8

    $fails = @($results | Where-Object Status -eq 'Fail')
    $warns = @($results | Where-Object Status -eq 'Warn')
    if ($fails.Count -gt 0) {
        Write-MigrationLog -Message "Readiness: $($fails.Count) FAIL, $($warns.Count) WARN. Resolve failures before proceeding. Report: $reportPath" -Level Error
    }
    elseif ($warns.Count -gt 0) {
        Write-MigrationLog -Message "Readiness: 0 FAIL, $($warns.Count) WARN. Review warnings. Report: $reportPath" -Level Warning
    }
    else {
        Write-MigrationLog -Message "Readiness: all checks passed. Report: $reportPath" -Level Success
    }
}
catch {
    Write-MigrationLog -Message "Readiness check failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
