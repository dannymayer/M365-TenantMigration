#Requires -Version 5.1

<#
.SYNOPSIS
    Provisions user accounts and assigns licenses in the TARGET tenant.

.DESCRIPTION
    Reads the user-map CSV (SourceUpn,TargetUpn,Alias) and creates each target
    user in the target tenant via Microsoft Graph, then optionally assigns the
    configured license SKUs. Existing users are skipped (idempotent). A random
    initial password is generated and written to a secure CSV for the admin to
    distribute.

    NOTE: Do NOT assign an Exchange Online license to a user you intend to
    pre-stage as a MailUser for cross-tenant mailbox migration until the
    ExchangeGUID has been stamped (see 31-Initialize-TargetMailUsers.ps1). Assigning
    Exchange before the GUID provisions a brand-new empty mailbox. For that reason
    this script assigns licenses ONLY when -AssignLicenses is specified.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER AssignLicenses
    Also assign the configured license SKUs. Omit for mailbox-migration users.

.EXAMPLE
    .\20-New-TargetUsers.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -WhatIf

.EXAMPLE
    .\20-New-TargetUsers.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -AssignLicenses
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter()]
    [switch]$AssignLicenses
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

$userMapPath = $cfg.Paths.UserMap
if (-not (Test-Path -LiteralPath $userMapPath)) {
    throw "User map not found at '$userMapPath'. Run 10-Export-SourceInventory.ps1 and edit the TargetUpn column first."
}

function Get-RandomPassword {
    # 16-char password meeting M365 complexity. Generates an in-memory value only
    # (Get verb: it produces a value and changes no system state).
    [CmdletBinding()]
    [OutputType([string])]
    param([int]$Length = 16)

    $sets = @(
        'ABCDEFGHJKLMNPQRSTUVWXYZ',
        'abcdefghijkmnpqrstuvwxyz',
        '23456789',
        '!@#$%^&*-_'
    )
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    $bytes = [byte[]]::new($Length)
    $rng.GetBytes($bytes)
    $all = -join $sets
    $chars = for ($i = 0; $i -lt $Length; $i++) { $all[$bytes[$i] % $all.Length] }
    # Guarantee at least one character from each set.
    for ($i = 0; $i -lt $sets.Count; $i++) {
        $chars[$i] = $sets[$i][(Get-Random -Maximum $sets[$i].Length)]
    }
    -join ($chars | Sort-Object { Get-Random })
}

try {
    Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId

    $map = Import-Csv -LiteralPath $userMapPath
    Write-MigrationLog -Message "Loaded $($map.Count) users from map." -Level Info

    $skuMap = @{}
    Get-MgSubscribedSku -All | ForEach-Object { $skuMap[$_.SkuPartNumber] = $_.SkuId }

    $passwords = [System.Collections.Generic.List[object]]::new()

    foreach ($row in $map) {
        if ([string]::IsNullOrWhiteSpace($row.TargetUpn)) {
            Write-MigrationLog -Message "Skipping row with empty TargetUpn (source: $($row.SourceUpn))." -Level Warning
            continue
        }

        # Server-side filter rather than retrieving all users.
        $existing = Get-MgUser -Filter "userPrincipalName eq '$($row.TargetUpn)'" -ErrorAction SilentlyContinue
        if ($existing) {
            Write-MigrationLog -Message "User already exists: $($row.TargetUpn). Skipping create." -Level Info
        }
        elseif ($PSCmdlet.ShouldProcess($row.TargetUpn, 'Create target user')) {
            $password = Get-RandomPassword
            $displayName = ($row.SourceUpn -split '@')[0]
            $body = @{
                accountEnabled    = $true
                displayName       = $displayName
                mailNickname      = $row.Alias
                userPrincipalName = $row.TargetUpn
                passwordProfile   = @{
                    password                      = $password
                    forceChangePasswordNextSignIn = $true
                }
            }
            try {
                New-MgUser -BodyParameter $body -ErrorAction Stop | Out-Null
                $passwords.Add([pscustomobject]@{ TargetUpn = $row.TargetUpn; InitialPassword = $password })
                Write-MigrationLog -Message "Created $($row.TargetUpn)." -Level Success
            }
            catch {
                Write-MigrationLog -Message "Failed to create $($row.TargetUpn): $($_.Exception.Message)" -Level Error
                continue
            }
        }

        if ($AssignLicenses) {
            foreach ($sku in $cfg.TargetTenant.LicenseSkuIds) {
                if (-not $skuMap.ContainsKey($sku)) {
                    Write-MigrationLog -Message "SKU '$sku' not found in target tenant; skipping." -Level Warning
                    continue
                }
                if ($PSCmdlet.ShouldProcess($row.TargetUpn, "Assign license $sku")) {
                    try {
                        Set-MgUserLicense -UserId $row.TargetUpn -AddLicenses @(@{ SkuId = $skuMap[$sku] }) -RemoveLicenses @() -ErrorAction Stop | Out-Null
                        Write-MigrationLog -Message "Assigned $sku to $($row.TargetUpn)." -Level Success
                    }
                    catch {
                        Write-MigrationLog -Message "Failed to license $($row.TargetUpn): $($_.Exception.Message)" -Level Error
                    }
                }
            }
        }
    }

    if ($passwords.Count -gt 0) {
        $pwPath = Join-Path $cfg.Paths.ExportRoot 'target-initial-passwords.csv'
        $passwords | Export-Csv -Path $pwPath -NoTypeInformation -Encoding UTF8
        Write-MigrationLog -Message "Initial passwords written to $pwPath. Distribute securely, then DELETE this file." -Level Warning
    }

    Write-MigrationLog -Message 'Target user provisioning complete.' -Level Success
}
catch {
    # Surface the failure to the caller after logging.
    Write-MigrationLog -Message "Provisioning failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
