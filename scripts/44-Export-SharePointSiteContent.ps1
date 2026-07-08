#Requires -Version 5.1

<#
.SYNOPSIS
    Downloads SharePoint document-library content from the SOURCE tenant to a
    local staging folder, for manual re-upload into pre-scaffolded target sites.

.DESCRIPTION
    License-free fallback for cross-tenant SharePoint SITE content. Native
    cross-tenant site moves (script 42) require the Cross-Tenant Shared Data
    Migration SKU; when that SKU is unavailable, use this instead.

    For each in-scope source site (from the site map), this connects with
    PnP.PowerShell and downloads every non-hidden document library, preserving
    folder structure, under <ContentStagingRoot>\<siteKey>\<library>\...  A
    per-run manifest CSV records every file, its size, and its status.

    Intended end-to-end path:
      1. Scaffold target Groups/Teams (script 50) and any standalone sites so a
         destination library exists.
      2. Run THIS script to download source content to a file share. It is
         READ-ONLY against the source and safe to re-run.
      3. Upload the staged file share into the matching target libraries with
         the FREE Microsoft SharePoint Migration Tool (SPMT), using its
         "file share" source. (No ShareGate, no paid SKU.)

    Run with -WhatIf to enumerate what WOULD be downloaded without writing files.

    PREREQUISITES:
      * PnP.PowerShell (installed by script 00). The SPO admin module cannot read
        file content; PnP is required.
      * An Entra app registration whose client ID you pass as -ClientId, granted a
        delegated SharePoint read permission (e.g. Sites.Read.All / AllSites.Read).
        PnP.PowerShell no longer ships a default multitenant app, so you must
        supply your own -ClientId.
      * Sign in interactively as a SOURCE tenant admin (or a user with read access
        to the sites) when prompted. Do this BEFORE the source hits the day-60
        unlicensed read-only lockout - downloads still work read-only, but the
        content is archived/inaccessible at day 93.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER ClientId
    Entra app (client) ID used by Connect-PnPOnline -Interactive.

.PARAMETER SiteMapPath
    Optional override for the site-map CSV (columns: SourceSiteUrl,TargetSiteUrl,
    Include). Defaults to Paths.SiteMap. If it does not exist, a starter map is
    generated from source-sharepoint-sites.csv (system sites pre-marked Include=No)
    and the script stops so you can review it.

.EXAMPLE
    .\44-Export-SharePointSiteContent.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -ClientId 1234abcd-... -WhatIf
    Lists every file that would be downloaded, per site and library, without writing anything.

.EXAMPLE
    .\44-Export-SharePointSiteContent.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -ClientId 1234abcd-...
    Downloads all in-scope content to the staging folder and writes a manifest.

.NOTES
    Downloading does not preserve SharePoint version history, and SPMT re-stamps
    Created/Modified/Author only approximately from a file-share source. If full
    fidelity matters for a specific library, flag it for separate handling.
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [ValidatePattern('^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$')]
    [string]$ClientId,

    [Parameter()]
    [string]$SiteMapPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

# Site templates that are service/plumbing sites - never user content worth moving.
$systemTemplates = @('SPSMSITEHOST#0', 'SRCHCEN#0', 'APPCATALOG#0', 'POINTPUBLISHINGHUB#0', 'POINTPUBLISHINGTOPIC#0')
# Document libraries that are plumbing, not user content.
$excludedLibraries = @('Form Templates', 'Style Library', 'Site Assets', 'Preservation Hold Library', 'Site Pages')

# Resolve fallback paths (config is a hashtable).
$stagingRoot = if ($cfg.Paths.ContainsKey('ContentStagingRoot')) { $cfg.Paths.ContentStagingRoot } else { Join-Path $cfg.Paths.ExportRoot '..\staging' }
if (-not $SiteMapPath) {
    $SiteMapPath = if ($cfg.Paths.ContainsKey('SiteMap')) { $cfg.Paths.SiteMap } else { Join-Path $cfg.Paths.ExportRoot 'site-map.csv' }
}

# --- Generate a starter site map if none exists, then stop for review. --------
if (-not (Test-Path -LiteralPath $SiteMapPath)) {
    $sitesCsv = Join-Path $cfg.Paths.ExportRoot 'source-sharepoint-sites.csv'
    if (-not (Test-Path -LiteralPath $sitesCsv)) {
        throw "No site map and no '$sitesCsv' to build one from. Run 10-Export-SourceInventory.ps1 first."
    }
    $rows = Import-Csv -LiteralPath $sitesCsv | ForEach-Object {
        $isSystem = ($systemTemplates -contains $_.Template) -or
                    ($_.Url -eq $cfg.SourceTenant.SpoRootUrl) -or
                    ($_.Url -like '*-my.sharepoint.com*')
        [pscustomobject]@{
            SourceSiteUrl = $_.Url
            TargetSiteUrl = ''   # fill in after scaffolding the target site (script 50 for group sites)
            Include       = if ($isSystem) { 'No' } else { 'Yes' }
        }
    }
    $rows | Export-Csv -LiteralPath $SiteMapPath -NoTypeInformation -Encoding UTF8
    Write-MigrationLog -Message "Starter site map written to $SiteMapPath. Review the Include flags, fill TargetSiteUrl, then re-run." -Level Warning
    return
}

$map = Import-Csv -LiteralPath $SiteMapPath | Where-Object { $_.Include -eq 'Yes' -and $_.SourceSiteUrl }
if (-not $map) { throw "Site map '$SiteMapPath' has no rows with Include=Yes." }

Write-MigrationLog -Message "Exporting content from $($map.Count) site(s) to '$stagingRoot'." -Level Info
$manifest = New-Object System.Collections.Generic.List[object]

try {
    foreach ($site in $map) {
        Write-MigrationLog -Message "Connecting to $($site.SourceSiteUrl) ..." -Level Info
        try {
            Connect-PnPOnline -Url $site.SourceSiteUrl -Interactive -ClientId $ClientId -ErrorAction Stop
        }
        catch {
            Write-MigrationLog -Message "Skipping $($site.SourceSiteUrl) - connect failed: $($_.Exception.Message)" -Level Error
            continue
        }

        $siteKey = ($site.SourceSiteUrl.TrimEnd('/') -split '/')[-1]
        $sitePath = [uri]::new($site.SourceSiteUrl).AbsolutePath.TrimEnd('/')   # e.g. /sites/OfficeManagement ('' for root)

        # BaseTemplate 101 = document library.
        $libraries = Get-PnPList | Where-Object {
            $_.BaseTemplate -eq 101 -and -not $_.Hidden -and $excludedLibraries -notcontains $_.Title
        }

        foreach ($lib in $libraries) {
            Write-MigrationLog -Message "  Library '$($lib.Title)' ($($lib.ItemCount) items)" -Level Info
            $items = Get-PnPListItem -List $lib -PageSize 500 -Fields FileRef, FileLeafRef, FSObjType, SMTotalFileStreamSize -ErrorAction Stop

            foreach ($item in $items) {
                if ($item.FieldValues.FSObjType -ne 0) { continue }   # 0 = file, 1 = folder

                $fileRef = $item.FieldValues.FileRef
                $leaf    = $item.FieldValues.FileLeafRef
                $size    = $item.FieldValues.SMTotalFileStreamSize

                # Path within the site (library + subfolders), used to mirror structure locally.
                $relWithinSite = $fileRef
                if ($sitePath -and $fileRef.StartsWith($sitePath)) {
                    $relWithinSite = $fileRef.Substring($sitePath.Length)
                }
                $relDir   = Split-Path -Path $relWithinSite.TrimStart('/') -Parent
                $localDir = Join-Path (Join-Path $stagingRoot $siteKey) $relDir

                $status = 'WhatIf'
                if ($PSCmdlet.ShouldProcess($fileRef, "Download to $localDir")) {
                    try {
                        if (-not (Test-Path -LiteralPath $localDir)) {
                            New-Item -Path $localDir -ItemType Directory -Force | Out-Null
                        }
                        Get-PnPFile -Url $fileRef -Path $localDir -FileName $leaf -AsFile -Force -ErrorAction Stop
                        $status = 'OK'
                    }
                    catch {
                        $status = "FAIL: $($_.Exception.Message)"
                        Write-MigrationLog -Message "    Failed: $fileRef - $($_.Exception.Message)" -Level Error
                    }
                }

                $manifest.Add([pscustomobject]@{
                        Site      = $site.SourceSiteUrl
                        Library   = $lib.Title
                        File      = $fileRef
                        SizeBytes = $size
                        LocalDir  = $localDir
                        Status    = $status
                    })
            }
        }

        Disconnect-PnPOnline -ErrorAction SilentlyContinue
    }

    $stamp        = Get-Date -Format 'yyyyMMdd-HHmmss'
    $manifestPath = Join-Path $cfg.Paths.ExportRoot "spo-content-manifest-$stamp.csv"
    $manifest | Export-Csv -LiteralPath $manifestPath -NoTypeInformation -Encoding UTF8

    $ok   = @($manifest | Where-Object Status -EQ 'OK').Count
    $fail = @($manifest | Where-Object { $_.Status -like 'FAIL*' }).Count
    Write-MigrationLog -Message "Done. $ok downloaded, $fail failed, $($manifest.Count) total. Manifest: $manifestPath" -Level Success
    Write-MigrationLog -Message "Next: upload '$stagingRoot' into the matching target libraries with the free SharePoint Migration Tool (SPMT), file-share source." -Level Warning
}
catch {
    Write-MigrationLog -Message "Content export failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
