#Requires -Version 5.1

<#
.SYNOPSIS
    Starts cross-tenant OneDrive content moves for users in the user map.

.DESCRIPTION
    Initiated from the SOURCE tenant. For each mapped user, calls
    Start-SPOCrossTenantUserContentMove to move their OneDrive into the target
    tenant. Up to 4,000 moves can be queued per batch.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER TargetCrossTenantHostUrl
    The target tenant's cross-tenant host URL (Get-SPOCrossTenantHostUrl on target).

.PARAMETER PreferredMoveBeginDateUtc
    Optional UTC start time to schedule the moves.

.EXAMPLE
    .\41-Start-OneDriveMigration.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -TargetCrossTenantHostUrl https://fabrikam-my.sharepoint.com -WhatIf
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [ValidatePattern('^https://.+-my\.sharepoint\.com/?$')]
    [string]$TargetCrossTenantHostUrl,

    [Parameter()]
    [datetime]$PreferredMoveBeginDateUtc
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

if (-not (Test-Path -LiteralPath $cfg.Paths.UserMap)) {
    throw "User map not found. Run 10 first."
}

try {
    Connect-MigrationSPO -AdminUrl $cfg.SourceTenant.SpoAdminUrl

    $map = Import-Csv -LiteralPath $cfg.Paths.UserMap | Where-Object { $_.SourceUpn -and $_.TargetUpn }
    Write-MigrationLog -Message "Queuing OneDrive moves for $($map.Count) users." -Level Info

    foreach ($row in $map) {
        if ($PSCmdlet.ShouldProcess($row.SourceUpn, 'Start OneDrive cross-tenant move')) {
            $params = @{
                SourceUserPrincipalName  = $row.SourceUpn
                TargetUserPrincipalName  = $row.TargetUpn
                TargetCrossTenantHostUrl = $TargetCrossTenantHostUrl
                ErrorAction              = 'Stop'
            }
            if ($PSBoundParameters.ContainsKey('PreferredMoveBeginDateUtc')) {
                $params['PreferredMoveBeginDate'] = $PreferredMoveBeginDateUtc.ToUniversalTime()
            }
            try {
                Start-SPOCrossTenantUserContentMove @params
                Write-MigrationLog -Message "Queued OneDrive move: $($row.SourceUpn) -> $($row.TargetUpn)." -Level Success
            }
            catch {
                Write-MigrationLog -Message "Failed to queue $($row.SourceUpn): $($_.Exception.Message)" -Level Error
            }
        }
    }

    Write-MigrationLog -Message "OneDrive moves queued. Monitor with 43-Get-SPOMigrationStatus.ps1." -Level Success
}
catch {
    Write-MigrationLog -Message "OneDrive migration failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
