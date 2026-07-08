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

.PARAMETER SkipVerification
    Skip the endpoint connectivity test in New-MigrationEndpoint. Useful when the
    source tenant admin consent URL has not been visited yet; the endpoint is created
    without validating the live connection to outlook.office.com.

.EXAMPLE
    # On the target tenant
    .\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Side Target -ApplicationSecret (Read-Host -AsSecureString)

.EXAMPLE
    # On the target tenant, skipping the connectivity test (source consent not yet granted)
    .\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Side Target -ApplicationSecret (Read-Host -AsSecureString) -SkipVerification

.EXAMPLE
    # On the source tenant (after target side and admin consent are done)
    .\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Side Source

.LINK
    https://learn.microsoft.com/microsoft-365/migration/cross-tenant-mailbox-migration

.NOTES
    Migration endpoint requirements (hard-won — a misconfigured endpoint is the #1
    cause of the persistent "connection to outlook.office.com could not be completed /
    mrsproxy.svc unavailable / ServerTooBusy" failure):
      * -ApplicationId <AppId> is passed EXPLICITLY, in addition to -Credentials.
        Without it the endpoint's ApplicationId is blank, it cannot run the OAuth flow,
        and EVERY move fails with the error above. This script passes it; if you build
        an endpoint by hand, you must too. Verify afterwards:
            Get-MigrationEndpoint <name> | fl ApplicationId   # must be populated
        A blank ApplicationId cannot be fixed with Set-MigrationEndpoint (it validates
        before saving and just re-fails) — remove and recreate the endpoint.
      * RemoteTenant is the SOURCE tenant's .onmicrosoft.com initial domain
        (cfg.SourceTenant.InitialDomain), NOT the tenant GUID.

    Secret handling: pass 05-New-MigrationApp.ps1's -PassThru $app.ClientSecret (a
    [securestring]) straight into -ApplicationSecret. NEVER run ConvertFrom-SecureString
    on it first — that produces a DPAPI-encrypted blob (hundreds of chars) that fails
    identically to a bad endpoint. A real client secret is ~40 chars; this script throws
    if the supplied secret is implausibly long.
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
    [securestring]$ApplicationSecret,

    [Parameter()]
    [switch]$SkipVerification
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

        # Guard: AppId must be a real GUID. A blank/placeholder AppId produces a
        # migration endpoint with an empty ApplicationId, which cannot obtain an
        # OAuth token against the source and fails every move with
        # 'CommunicationErrorTransientException ... mrsproxy.svc unavailable'.
        if ($mm.AppId -notmatch '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') {
            throw "MailboxMigration.AppId ('$($mm.AppId)') is not a valid GUID. Run 05-New-MigrationApp.ps1 -UpdateConfig first so the real AppId is written to the config before creating the endpoint."
        }

        # Guard: catch a ConvertFrom-SecureString / DPAPI-encrypted blob passed in
        # place of the raw secret. An Entra client secret value is ~40 characters;
        # an encrypted blob is several hundred. SecureString.Length gives the
        # character count without ever exposing the plaintext.
        if ($ApplicationSecret.Length -gt 120) {
            throw ("The supplied -ApplicationSecret is {0} characters, far longer than an Entra client secret (~40). " -f $ApplicationSecret.Length) +
                  "This usually means a ConvertFrom-SecureString/encrypted blob was passed instead of the secret value. " +
                  "Pass 05-New-MigrationApp.ps1's securestring straight through with no conversion: -ApplicationSecret `$app.ClientSecret"
        }
        $existingEndpoint = Get-MigrationEndpoint -Identity $mm.MigrationEndpointName -ErrorAction SilentlyContinue
        if ($existingEndpoint) {
            Write-MigrationLog -Message "Migration endpoint '$($mm.MigrationEndpointName)' already exists." -Level Info
        }
        elseif ($PSCmdlet.ShouldProcess($mm.MigrationEndpointName, 'Create cross-tenant migration endpoint')) {
            # Per Microsoft's cross-tenant guidance (New-MigrationEndpoint docs):
            #   RemoteServer  = outlook.office.com (always)
            #   RemoteTenant  = the SOURCE tenant's .onmicrosoft.com initial domain (NOT the GUID)
            #   Credentials   = migration app's AppId (username) + client secret
            #   ApplicationId = the AppId, passed EXPLICITLY. Credentials alone is NOT enough;
            #                   without -ApplicationId the endpoint's ApplicationId is blank and
            #                   it cannot run the OAuth flow, so every move fails with
            #                   'CommunicationErrorTransientException ... mrsproxy.svc unavailable'.
            $appCred = [System.Management.Automation.PSCredential]::new($mm.AppId, $ApplicationSecret)
            $endpointParams = @{
                Name               = $mm.MigrationEndpointName
                RemoteServer       = 'outlook.office.com'
                RemoteTenant       = $cfg.SourceTenant.InitialDomain
                Credentials        = $appCred
                ApplicationId      = $mm.AppId
                ExchangeRemoteMove = $true
                ErrorAction        = 'Stop'
            }
            if ($SkipVerification) { $endpointParams['SkipVerification'] = $true }
            New-MigrationEndpoint @endpointParams | Out-Null
            Write-MigrationLog -Message "Created migration endpoint '$($mm.MigrationEndpointName)'." -Level Success
        }

        # Verify the endpoint actually bound the migration app. A blank ApplicationId
        # is the classic cause of later 'mrsproxy.svc unavailable' sync failures: the
        # endpoint has no identity to obtain an OAuth token against the source with.
        $endpointCheck = Get-MigrationEndpoint -Identity $mm.MigrationEndpointName -ErrorAction SilentlyContinue
        if ($endpointCheck) {
            if ([string]::IsNullOrWhiteSpace($endpointCheck.ApplicationId)) {
                throw "Migration endpoint '$($mm.MigrationEndpointName)' exists but its ApplicationId is blank; the app credential did not bind. Remove it (Remove-MigrationEndpoint) and recreate with a valid AppId + secret."
            }
            elseif ($endpointCheck.ApplicationId -ne $mm.AppId) {
                Write-MigrationLog -Message "WARNING: endpoint ApplicationId ($($endpointCheck.ApplicationId)) does not match config AppId ($($mm.AppId))." -Level Warning
            }
            else {
                Write-MigrationLog -Message "Verified endpoint ApplicationId is bound ($($endpointCheck.ApplicationId))." -Level Success
            }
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
