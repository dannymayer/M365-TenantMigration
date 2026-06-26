#Requires -Version 5.1

<#
.SYNOPSIS
    Establishes the SharePoint Online cross-tenant relationship between tenants.

.DESCRIPTION
    Uses Set-SPOCrossTenantRelationship to authorise content moves between the
    source and target tenants, and reports each tenant's cross-tenant host URL
    (needed by the OneDrive/site move scripts). Run on BOTH tenants.

    NOTE: Cross-tenant SharePoint/OneDrive moves are a one-time "move" (the
    content leaves the source and a redirect is left behind). There is no
    incremental/delta pass. Not supported in GCC/GCC High/DoD.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER Side
    Which tenant you are connected to: Source or Target.

.PARAMETER PartnerCrossTenantHostUrl
    The OTHER tenant's cross-tenant host URL (from Get-SPOCrossTenantHostUrl run
    on that tenant). Required to authorise the relationship.

.EXAMPLE
    # First, on each tenant, capture its own host URL:
    #   Connect-SPOService ...; Get-SPOCrossTenantHostUrl
    .\40-Initialize-SPOCrossTenantTrust.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Side Target -PartnerCrossTenantHostUrl https://contoso-my.sharepoint.com

.LINK
    https://learn.microsoft.com/microsoft-365/migration/cross-tenant-onedrive-migration
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [ValidateSet('Source', 'Target')]
    [string]$Side,

    [Parameter(Mandatory)]
    [ValidatePattern('^https://.+\.sharepoint\.com/?$')]
    [string]$PartnerCrossTenantHostUrl
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

$adminUrl = if ($Side -eq 'Source') { $cfg.SourceTenant.SpoAdminUrl } else { $cfg.TargetTenant.SpoAdminUrl }

try {
    Connect-MigrationSPO -AdminUrl $adminUrl

    $myHostUrl = Get-SPOCrossTenantHostUrl
    Write-MigrationLog -Message "This tenant's cross-tenant host URL: $myHostUrl (share this with the partner admin)." -Level Info

    if ($PSCmdlet.ShouldProcess($PartnerCrossTenantHostUrl, "Authorise SPO cross-tenant relationship ($Side side)")) {
        Set-SPOCrossTenantRelationship -PartnerCrossTenantHostUrl $PartnerCrossTenantHostUrl -ErrorAction Stop
        Write-MigrationLog -Message "Cross-tenant relationship authorised toward $PartnerCrossTenantHostUrl." -Level Success
    }

    Write-MigrationLog -Message "Run this script on BOTH tenants before starting any content moves." -Level Warning
}
catch {
    Write-MigrationLog -Message "SPO trust setup failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
