#Requires -Version 5.1

<#
.SYNOPSIS
    Starts cross-tenant SharePoint site content moves.

.DESCRIPTION
    Initiated from the SOURCE tenant. Reads a site-map CSV (SourceSiteUrl,
    TargetSiteUrl) and calls Start-SPOCrossTenantSiteContentMove for each pair.

    IMPORTANT - two constraints that are easy to get wrong:
      * LICENSE: native cross-tenant SITE moves require the "Cross-Tenant Shared
        Data Migration" SKU (per-100 GB, Enterprise Agreement only). This is a
        DIFFERENT license from the per-user "Cross-Tenant User Data Migration"
        SKU that covers mailboxes and OneDrive. Without it, this script cannot
        run - use the license-free fallback in 44-Export-SharePointSiteContent.ps1
        (download) + the free SharePoint Migration Tool (SPMT) to re-upload.
      * TARGET SITE: the target site must NOT already exist - the move fails if
        it does, and cannot merge/overwrite. For group-connected sites, use
        Start-SPOCrossTenantGroupContentMove (alias-based) instead, with the
        target M365 Group pre-created so its alias matches the target site URL.

    This script only handles STANDALONE (non-group) sites via
    Start-SPOCrossTenantSiteContentMove. Like OneDrive moves, it is a one-time
    move with no incremental pass.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER SiteMapPath
    CSV with columns SourceSiteUrl,TargetSiteUrl.

.PARAMETER TargetCrossTenantHostUrl
    The target tenant's cross-tenant host URL (root, e.g. https://fabrikam.sharepoint.com).

.EXAMPLE
    .\42-Start-SharePointSiteMigration.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -SiteMapPath ..\export\site-map.csv -TargetCrossTenantHostUrl https://fabrikam.sharepoint.com -WhatIf

.LINK
    https://learn.microsoft.com/microsoft-365/migration/cross-tenant-sharepoint-site-migration
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$SiteMapPath,

    [Parameter(Mandatory)]
    [ValidatePattern('^https://.+\.sharepoint\.com/?$')]
    [string]$TargetCrossTenantHostUrl
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

try {
    Connect-MigrationSPO -AdminUrl $cfg.SourceTenant.SpoAdminUrl

    $sites = Import-Csv -LiteralPath $SiteMapPath | Where-Object { $_.SourceSiteUrl -and $_.TargetSiteUrl }
    if (-not $sites) { throw "Site map '$SiteMapPath' has no usable rows (need SourceSiteUrl,TargetSiteUrl)." }

    Write-MigrationLog -Message "Queuing $($sites.Count) site content moves." -Level Info

    foreach ($site in $sites) {
        if ($PSCmdlet.ShouldProcess($site.SourceSiteUrl, "Move to $($site.TargetSiteUrl)")) {
            try {
                Start-SPOCrossTenantSiteContentMove `
                    -SourceSiteUrl $site.SourceSiteUrl `
                    -TargetSiteUrl $site.TargetSiteUrl `
                    -TargetCrossTenantHostUrl $TargetCrossTenantHostUrl -ErrorAction Stop
                Write-MigrationLog -Message "Queued: $($site.SourceSiteUrl) -> $($site.TargetSiteUrl)." -Level Success
            }
            catch {
                Write-MigrationLog -Message "Failed to queue $($site.SourceSiteUrl): $($_.Exception.Message)" -Level Error
            }
        }
    }

    Write-MigrationLog -Message "Site moves queued. Monitor with 43-Get-SPOMigrationStatus.ps1." -Level Success
}
catch {
    Write-MigrationLog -Message "Site migration failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
