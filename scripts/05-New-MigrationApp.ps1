#Requires -Version 5.1

<#
.SYNOPSIS
    Creates the cross-tenant mailbox migration application in the TARGET tenant.

.DESCRIPTION
    Automates what the Microsoft documentation describes as a manual portal
    process: in the TARGET (receiving) tenant it

      1. registers a multi-tenant Entra application with the Office 365 Exchange
         Online 'Mailbox.Migration' application permission and the required
         https://office.com redirect URI,
      2. creates the application's service principal (enterprise app),
      3. grants TARGET admin consent for Mailbox.Migration (an app-role
         assignment from the app's service principal to the Exchange Online
         resource), and
      4. generates a client secret.

    It then prints the admin-consent URL the SOURCE tenant administrator must
    open, and (with -UpdateConfig) writes the new AppId back into the config so
    downstream scripts (30, 32) pick it up automatically.

    The app must be multi-tenant (signInAudience = AzureADMultipleOrgs) so the
    source tenant can consent to it. The Mailbox.Migration app-role GUID is
    resolved at run time from the Exchange Online service principal rather than
    hard-coded.

    SECURITY: the generated client secret is returned as a [securestring] (via
    -PassThru) and is NOT written to the log, transcript, or disk. Pass it
    straight into 30-Initialize-MailboxMigrationTrust.ps1 in the same session, e.g.

        $app = .\05-New-MigrationApp.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -UpdateConfig -PassThru
        .\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Side Target -ApplicationSecret $app.ClientSecret

    Use -ShowSecret only if you must read the plaintext (it will then appear in
    the transcript).

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER UpdateConfig
    Write the generated AppId back into the config file's MailboxMigration.AppId.

.PARAMETER ShowSecret
    Display the client secret in plaintext once. WARNING: this is captured by the
    transcript started by Initialize-MigrationLog. Prefer -PassThru.

.PARAMETER PassThru
    Emit an object with AppId, TenantId, ClientSecret (securestring), SecretExpires,
    and SourceConsentUrl.

.EXAMPLE
    # Create the app, grant target consent, write the AppId back to config:
    .\05-New-MigrationApp.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -UpdateConfig -WhatIf

.EXAMPLE
    $app = .\05-New-MigrationApp.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -UpdateConfig -PassThru
    # $app.ClientSecret is a securestring you can pass to script 30.

.LINK
    https://learn.microsoft.com/microsoft-365/migration/cross-tenant-mailbox-migration

.NOTES
    Run while connected to the TARGET tenant. Requires the signed-in admin to be
    able to consent to Application.ReadWrite.All and AppRoleAssignment.ReadWrite.All
    (Global Administrator or Privileged Role / Application Administrator).
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingConvertToSecureStringWithPlainText', '',
    Justification = 'Add-MgApplicationPassword returns the secret only as a plaintext property (SecretText). Converting it to a SecureString immediately, then clearing the plaintext, IS the secure handling here.')]
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter()]
    [switch]$UpdateConfig,

    [Parameter()]
    [switch]$ShowSecret,

    [Parameter()]
    [switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

# Well-known first-party resource: Office 365 Exchange Online. Stable across all
# commercial tenants; the Mailbox.Migration app role lives on its service principal.
$ExoResourceAppId  = '00000002-0000-0ff1-ce00-000000000000'
$MailboxMigrationRoleValue = 'Mailbox.Migration'

$mm = $cfg.MailboxMigration

try {
    Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId -Scopes @(
        'Application.ReadWrite.All',
        'AppRoleAssignment.ReadWrite.All',
        'Directory.Read.All'
    )

    # --- 1. Resolve the Exchange Online service principal + Mailbox.Migration role
    Write-MigrationLog -Message "Resolving Exchange Online resource ($ExoResourceAppId) in the target tenant..." -Level Info
    $exoSp = Get-MgServicePrincipal -Filter "appId eq '$ExoResourceAppId'" -ErrorAction SilentlyContinue
    if (-not $exoSp) {
        # First use of EXO as an API in this tenant: instantiate its service principal.
        if ($PSCmdlet.ShouldProcess('Office 365 Exchange Online', 'Instantiate resource service principal')) {
            $exoSp = New-MgServicePrincipal -AppId $ExoResourceAppId -ErrorAction Stop
            Write-MigrationLog -Message "Instantiated Exchange Online service principal." -Level Success
        }
    }
    if (-not $exoSp) { throw "Exchange Online service principal is unavailable; cannot resolve '$MailboxMigrationRoleValue'." }

    $migrationRole = $exoSp.AppRoles | Where-Object { $_.Value -eq $MailboxMigrationRoleValue }
    if (-not $migrationRole) {
        throw "App role '$MailboxMigrationRoleValue' not found on the Exchange Online service principal."
    }
    Write-MigrationLog -Message "Resolved '$MailboxMigrationRoleValue' app role ($($migrationRole.Id))." -Level Success

    # --- 2. Create (or reuse) the application registration
    $existingApp = Get-MgApplication -Filter "displayName eq '$($mm.AppDisplayName)'" -ErrorAction SilentlyContinue |
        Select-Object -First 1

    if ($existingApp) {
        Write-MigrationLog -Message "Application '$($mm.AppDisplayName)' already exists (AppId $($existingApp.AppId)); reusing." -Level Info
        $app = $existingApp
    }
    elseif ($PSCmdlet.ShouldProcess($mm.AppDisplayName, 'Register cross-tenant migration application')) {
        $appBody = @{
            DisplayName            = $mm.AppDisplayName
            SignInAudience         = 'AzureADMultipleOrgs'   # multi-tenant: source tenant must consent
            Web                    = @{ RedirectUris = @($mm.AppRedirectUri) }
            RequiredResourceAccess = @(
                @{
                    ResourceAppId  = $ExoResourceAppId
                    ResourceAccess = @(
                        @{ Id = $migrationRole.Id; Type = 'Role' }   # Type 'Role' = application permission
                    )
                }
            )
        }
        $app = New-MgApplication -BodyParameter $appBody -ErrorAction Stop
        Write-MigrationLog -Message "Registered application '$($mm.AppDisplayName)' (AppId $($app.AppId))." -Level Success
    }
    else {
        # -WhatIf: nothing further can be done without an app object.
        Write-MigrationLog -Message 'WhatIf: application not created; skipping remaining steps.' -Level Info
        return
    }

    # --- 3. Ensure the application's service principal exists (enterprise app)
    $appSp = Get-MgServicePrincipal -Filter "appId eq '$($app.AppId)'" -ErrorAction SilentlyContinue
    if (-not $appSp) {
        if ($PSCmdlet.ShouldProcess($app.AppId, 'Create service principal for migration app')) {
            $appSp = New-MgServicePrincipal -AppId $app.AppId -ErrorAction Stop
            Write-MigrationLog -Message "Created service principal for the migration app." -Level Success
            Start-Sleep -Seconds 10   # allow directory replication before the role assignment
        }
    }

    # --- 4. Grant TARGET admin consent (app-role assignment to the EXO resource)
    if ($appSp) {
        $alreadyGranted = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $appSp.Id -ErrorAction SilentlyContinue |
            Where-Object { $_.AppRoleId -eq $migrationRole.Id -and $_.ResourceId -eq $exoSp.Id }

        if ($alreadyGranted) {
            Write-MigrationLog -Message "Target admin consent for '$MailboxMigrationRoleValue' already granted." -Level Info
        }
        elseif ($PSCmdlet.ShouldProcess($mm.AppDisplayName, "Grant target admin consent ($MailboxMigrationRoleValue)")) {
            # Application permissions take a moment to be assignable after SP creation; retry briefly.
            $assigned = $false
            for ($attempt = 1; $attempt -le 3 -and -not $assigned; $attempt++) {
                try {
                    New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $appSp.Id `
                        -PrincipalId $appSp.Id `
                        -ResourceId  $exoSp.Id `
                        -AppRoleId   $migrationRole.Id -ErrorAction Stop | Out-Null
                    $assigned = $true
                    Write-MigrationLog -Message "Granted target admin consent for '$MailboxMigrationRoleValue'." -Level Success
                }
                catch {
                    if ($attempt -lt 3) {
                        Write-MigrationLog -Message "Consent grant attempt $attempt failed; retrying in 10s..." -Level Warning
                        Start-Sleep -Seconds 10
                    }
                    else {
                        Write-MigrationLog -Message "Could not grant admin consent automatically: $($_.Exception.Message). Grant it in the portal (Enterprise applications > $($mm.AppDisplayName) > Permissions > Grant admin consent)." -Level Warning
                    }
                }
            }
        }
    }

    # --- 5. Create a client secret
    $clientSecret = $null
    $secretExpires = $null
    if ($PSCmdlet.ShouldProcess($app.AppId, 'Add client secret')) {
        $secretExpires = (Get-Date).AddDays([int]$mm.SecretValidityDays)
        $secretResult = Add-MgApplicationPassword -ApplicationId $app.Id -PasswordCredential @{
            DisplayName   = "cross-tenant-migration ($(Get-Date -Format 'yyyy-MM-dd'))"
            EndDateTime   = $secretExpires
        } -ErrorAction Stop

        # Convert to securestring immediately; never log the plaintext.
        $clientSecret = ConvertTo-SecureString -String $secretResult.SecretText -AsPlainText -Force
        $secretResult.SecretText = $null
        Write-MigrationLog -Message "Created client secret (expires $($secretExpires.ToString('yyyy-MM-dd'))). Secret value returned as a securestring; not logged." -Level Success
    }

    # --- 6. Persist the AppId into the config if requested
    if ($UpdateConfig -and $app.AppId) {
        Set-MigrationConfigValue -Path $ConfigPath -Key 'AppId' -Value $app.AppId
    }

    # --- 7. Emit the SOURCE-tenant admin-consent URL
    $consentUrl = "https://login.microsoftonline.com/$($cfg.SourceTenant.InitialDomain)/adminconsent?client_id=$($app.AppId)&redirect_uri=$($mm.AppRedirectUri)"
    Write-MigrationLog -Message "ACTION (source admin): open this URL signed in as a SOURCE-tenant Global Admin and Accept:" -Level Warning
    Write-MigrationLog -Message "  $consentUrl" -Level Warning

    if ($ShowSecret -and $clientSecret) {
        $plain = [System.Net.NetworkCredential]::new('', $clientSecret).Password
        Write-Warning "Client secret (store securely; appears in transcript): $plain"
    }

    Write-MigrationLog -Message 'Migration application setup complete.' -Level Success

    if ($PassThru) {
        [pscustomobject]@{
            AppId            = $app.AppId
            ObjectId         = $app.Id
            TenantId         = $cfg.TargetTenant.TenantId
            ClientSecret     = $clientSecret
            SecretExpires    = $secretExpires
            SourceConsentUrl = $consentUrl
        }
    }
}
catch {
    Write-MigrationLog -Message "Migration app creation failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
