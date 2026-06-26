#Requires -Version 5.1

<#
.SYNOPSIS
    Reports the status of cross-tenant OneDrive / SharePoint content moves.

.DESCRIPTION
    Run from the SOURCE tenant. Queries Get-SPOCrossTenantUserContentMoveState
    against the partner (target) cross-tenant host URL. Optionally narrows to a
    single user. Read-only.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER PartnerCrossTenantHostUrl
    The target tenant's cross-tenant host URL.

.PARAMETER SourceUserPrincipalName
    Optional single user to report on.

.EXAMPLE
    .\43-Get-SPOMigrationStatus.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -PartnerCrossTenantHostUrl https://fabrikam-my.sharepoint.com
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [ValidatePattern('^https://.+\.sharepoint\.com/?$')]
    [string]$PartnerCrossTenantHostUrl,

    [Parameter()]
    [string]$SourceUserPrincipalName
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath

try {
    Connect-MigrationSPO -AdminUrl $cfg.SourceTenant.SpoAdminUrl

    $params = @{ PartnerCrossTenantHostUrl = $PartnerCrossTenantHostUrl; ErrorAction = 'Stop' }
    if ($SourceUserPrincipalName) { $params['SourceUserPrincipalName'] = $SourceUserPrincipalName }

    Get-SPOCrossTenantUserContentMoveState @params | Format-Table -AutoSize
}
catch {
    Write-Warning "SPO status query failed: $($_.Exception.Message)"
    throw
}
