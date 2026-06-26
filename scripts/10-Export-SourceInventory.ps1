#Requires -Version 5.1

<#
.SYNOPSIS
    Exports a full inventory of the SOURCE tenant for migration planning.

.DESCRIPTION
    Connects to Microsoft Graph, Exchange Online, and SharePoint Online on the
    source tenant and writes CSV inventories of users, licenses, mailboxes
    (including key Exchange attributes needed to pre-stage target MailUsers),
    Microsoft 365 Groups / Teams, SharePoint sites, and OneDrive sites. Also
    emits a starter user-map CSV (SourceUpn -> TargetUpn) for downstream scripts.

    This script is read-only against the source tenant.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.EXAMPLE
    .\10-Export-SourceInventory.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Verbose

.OUTPUTS
    CSV files under the configured ExportRoot.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

$exportRoot = $cfg.Paths.ExportRoot
if (-not (Test-Path -LiteralPath $exportRoot)) {
    New-Item -Path $exportRoot -ItemType Directory -Force | Out-Null
}

# Helper: export with UTF-8 (no BOM) and consistent failure handling.
function Export-Inventory {
    param(
        [Parameter(Mandatory)][object[]]$Data,
        [Parameter(Mandatory)][string]$Name
    )
    $path = Join-Path $exportRoot $Name
    $Data | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    Write-MigrationLog -Message "Wrote $($Data.Count) rows to $path" -Level Success
}

try {
    Connect-MigrationGraph -TenantId $cfg.SourceTenant.TenantId
    Connect-MigrationExchange -UserPrincipalName $cfg.SourceTenant.AdminUpn
    Connect-MigrationSPO -AdminUrl $cfg.SourceTenant.SpoAdminUrl

    # --- Users + licenses --------------------------------------------------
    Write-MigrationLog -Message 'Exporting users...' -Level Info
    $users = Get-MgUser -All -Property 'id,displayName,userPrincipalName,mail,givenName,surname,jobTitle,department,accountEnabled,proxyAddresses' |
        Select-Object DisplayName, UserPrincipalName, Mail, GivenName, Surname, JobTitle, Department, AccountEnabled,
            @{ Name = 'ProxyAddresses'; Expression = { $_.ProxyAddresses -join ';' } }
    Export-Inventory -Data $users -Name 'source-users.csv'

    # --- Mailboxes (attributes needed to pre-stage target MailUsers) -------
    Write-MigrationLog -Message 'Exporting mailbox attributes...' -Level Info
    $mailboxes = Get-Mailbox -ResultSize Unlimited |
        Select-Object DisplayName, PrimarySmtpAddress, UserPrincipalName, Alias, RecipientTypeDetails,
            ExchangeGuid, ArchiveGuid, LegacyExchangeDN,
            @{ Name = 'EmailAddresses'; Expression = { $_.EmailAddresses -join ';' } }
    Export-Inventory -Data $mailboxes -Name 'source-mailboxes.csv'

    # --- Mailboxes on hold (these are BLOCKED from cross-tenant moves) -----
    Write-MigrationLog -Message 'Checking for holds (these block migration)...' -Level Info
    $held = Get-Mailbox -ResultSize Unlimited |
        Where-Object { $_.LitigationHoldEnabled -or $_.ComplianceTagHoldApplied -or $_.InPlaceHolds } |
        Select-Object DisplayName, PrimarySmtpAddress, LitigationHoldEnabled,
            @{ Name = 'InPlaceHolds'; Expression = { $_.InPlaceHolds -join ';' } }
    if ($held) {
        Export-Inventory -Data $held -Name 'source-mailboxes-on-hold.csv'
        Write-MigrationLog -Message "WARNING: $($held.Count) mailbox(es) on hold will NOT migrate until holds are removed." -Level Warning
    }

    # --- Microsoft 365 Groups / Teams --------------------------------------
    Write-MigrationLog -Message 'Exporting Microsoft 365 Groups / Teams...' -Level Info
    $groups = Get-MgGroup -All -Property 'id,displayName,mail,mailNickname,groupTypes,resourceProvisioningOptions,visibility' |
        Select-Object DisplayName, Mail, MailNickname, Visibility,
            @{ Name = 'GroupTypes'; Expression = { $_.GroupTypes -join ';' } },
            @{ Name = 'IsTeam'; Expression = { $_.AdditionalProperties.resourceProvisioningOptions -contains 'Team' } }
    Export-Inventory -Data $groups -Name 'source-groups-teams.csv'

    # --- SharePoint sites --------------------------------------------------
    Write-MigrationLog -Message 'Exporting SharePoint sites...' -Level Info
    $sites = Get-SPOSite -Limit All |
        Select-Object Title, Url, Owner, Template, StorageUsageCurrent, LastContentModifiedDate
    Export-Inventory -Data $sites -Name 'source-sharepoint-sites.csv'

    # --- OneDrive sites ----------------------------------------------------
    Write-MigrationLog -Message 'Exporting OneDrive sites...' -Level Info
    $oneDrives = Get-SPOSite -IncludePersonalSite $true -Limit All -Filter "Url -like '-my.sharepoint.com/personal/'" |
        Select-Object Owner, Url, StorageUsageCurrent, LastContentModifiedDate
    Export-Inventory -Data $oneDrives -Name 'source-onedrive-sites.csv'

    # --- Starter user map (edit TargetUpn before running provisioning) -----
    $userMapPath = $cfg.Paths.UserMap
    if (-not (Test-Path -LiteralPath $userMapPath)) {
        $map = $users | ForEach-Object {
            # Suggest a target UPN from the primary mail address; fall back to source UPN.
            $suggestedTarget = if ($_.Mail) { $_.Mail } else { $_.UserPrincipalName }
            [pscustomobject]@{
                SourceUpn = $_.UserPrincipalName
                TargetUpn = $suggestedTarget
                Alias     = ($_.UserPrincipalName -split '@')[0]
            }
        }
        $map | Export-Csv -Path $userMapPath -NoTypeInformation -Encoding UTF8
        Write-MigrationLog -Message "Created starter user map at $userMapPath. REVIEW and edit TargetUpn values before provisioning." -Level Warning
    }
    else {
        Write-MigrationLog -Message "User map already exists at $userMapPath; left unchanged." -Level Info
    }

    Write-MigrationLog -Message 'Source inventory export complete.' -Level Success
}
catch {
    Write-MigrationLog -Message "Export failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
