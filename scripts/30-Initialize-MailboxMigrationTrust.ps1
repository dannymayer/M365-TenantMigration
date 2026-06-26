#Requires -Version 5.1

<#
.SYNOPSIS
    Configures the Exchange Online cross-tenant mailbox migration trust.

.DESCRIPTION
    Creates/updates the organization relationship on BOTH tenants and the
    migration endpoint on the TARGET tenant, per Microsoft's cross-tenant mailbox
    migration process. Run with -Side Target while connected to the target
    tenant, and -Side Source while connected to the source tenant.

    Prerequisites (now scripted earlier in the suite):
      1. In the TARGET tenant, run 05-New-MigrationApp.ps1 to register the
         migration app, grant target admin consent, and create the client secret.
         It also prints the source adminconsent URL and (with -UpdateConfig) writes
         MailboxMigration.AppId into the config.
      2. The SOURCE admin opens that adminconsent URL and accepts:
         https://login.microsoftonline.com/<SourceInitialDomain>/adminconsent?client_id=<AppId>&redirect_uri=https://office.com
      3. In the SOURCE tenant, run 06-New-SourceScopeGroup.ps1 to create the
         mail-enabled security group named in MailboxMigration.PublishedScopeGroup
         and add the mailboxes allowed to move.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER Side
    Which tenant you are currently connected to: Target or Source.

.PARAMETER ApplicationSecret
    The client secret for the migration app (required on Target to create the endpoint).

.EXAMPLE
    # On the target tenant
    .\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Side Target -ApplicationSecret (Read-Host -AsSecureString)

.EXAMPLE
    # On the source tenant (after target side and admin consent are done)
    .\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Side Source

.LINK
    https://learn.microsoft.com/microsoft-365/migration/cross-tenant-mailbox-migration
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [ValidateSet('Target', 'Source')]
    [string]$Side,

    [Parameter()]
    [securestring]$ApplicationSecret
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

$mm        = $cfg.MailboxMigration
$sourceId  = $cfg.SourceTenant.TenantId
$targetId  = $cfg.TargetTenant.TenantId

try {
    if ($Side -eq 'Target') {
        Connect-MigrationExchange -UserPrincipalName $cfg.TargetTenant.AdminUpn

        # 1. Migration endpoint (requires the app secret).
        if (-not $ApplicationSecret) {
            throw "On the Target side you must supply -ApplicationSecret (the migration app's client secret)."
        }
        $existingEndpoint = Get-MigrationEndpoint -Identity $mm.MigrationEndpointName -ErrorAction SilentlyContinue
        if ($existingEndpoint) {
            Write-MigrationLog -Message "Migration endpoint '$($mm.MigrationEndpointName)' already exists." -Level Info
        }
        elseif ($PSCmdlet.ShouldProcess($mm.MigrationEndpointName, 'Create cross-tenant migration endpoint')) {
            # Per Microsoft's cross-tenant guidance: RemoteServer is always
            # outlook.office.com, RemoteTenant is the SOURCE tenant GUID, and the
            # PSCredential carries the migration app's AppId (username) + secret.
            $appCred = [System.Management.Automation.PSCredential]::new($mm.AppId, $ApplicationSecret)
            New-MigrationEndpoint -Name $mm.MigrationEndpointName `
                -RemoteServer 'outlook.office.com' `
                -RemoteTenant $sourceId `
                -Credentials $appCred `
                -ExchangeRemoteMove:$true -ErrorAction Stop | Out-Null
            Write-MigrationLog -Message "Created migration endpoint '$($mm.MigrationEndpointName)'." -Level Success
        }

        # 2. Organization relationship on target (Inbound capability).
        if ($PSCmdlet.ShouldProcess($mm.TargetOrgRelationshipName, 'Create/Update org relationship (Inbound)')) {
            $orgParams = @{
                DomainNames           = $sourceId
                MailboxMoveEnabled    = $true
                MailboxMoveCapability = 'Inbound'
                Enabled               = $true
            }
            $existing = Get-OrganizationRelationship -Identity $mm.TargetOrgRelationshipName -ErrorAction SilentlyContinue
            if ($existing) {
                Set-OrganizationRelationship -Identity $mm.TargetOrgRelationshipName @orgParams -ErrorAction Stop
            }
            else {
                New-OrganizationRelationship -Name $mm.TargetOrgRelationshipName @orgParams -ErrorAction Stop | Out-Null
            }
            Write-MigrationLog -Message "Org relationship '$($mm.TargetOrgRelationshipName)' set (Inbound)." -Level Success
        }
    }
    else {
        # SOURCE side
        Connect-MigrationExchange -UserPrincipalName $cfg.SourceTenant.AdminUpn

        if ($PSCmdlet.ShouldProcess($mm.SourceOrgRelationshipName, 'Create/Update org relationship (RemoteOutbound)')) {
            $orgParams = @{
                DomainNames                  = $targetId
                MailboxMoveEnabled           = $true
                MailboxMoveCapability        = 'RemoteOutbound'
                Enabled                      = $true
                OAuthApplicationId           = $mm.AppId
                MailboxMovePublishedScopes   = $mm.PublishedScopeGroup
            }
            $existing = Get-OrganizationRelationship -Identity $mm.SourceOrgRelationshipName -ErrorAction SilentlyContinue
            if ($existing) {
                Set-OrganizationRelationship -Identity $mm.SourceOrgRelationshipName @orgParams -ErrorAction Stop
            }
            else {
                New-OrganizationRelationship -Name $mm.SourceOrgRelationshipName @orgParams -ErrorAction Stop | Out-Null
            }
            Write-MigrationLog -Message "Org relationship '$($mm.SourceOrgRelationshipName)' set (RemoteOutbound, scope group '$($mm.PublishedScopeGroup)')." -Level Success
        }
    }

    Write-MigrationLog -Message "$Side-side mailbox migration trust configuration complete." -Level Success
}
catch {
    Write-MigrationLog -Message "Trust setup failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
