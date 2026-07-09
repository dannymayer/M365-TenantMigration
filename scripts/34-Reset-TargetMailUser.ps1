#Requires -Version 5.1

<#
.SYNOPSIS
    Abandons a stuck cross-tenant move for one user and provisions a FRESH target
    mailbox from the licence already assigned.

.DESCRIPTION
    Use this when you give up on the native move for a quarantined/stalled user
    (see RUNBOOK.md section 11a/11b) and just need them working in Outlook. The target object
    is a MailUser that has an Exchange licence but NO mailbox, because the source
    ExchangeGuid stamped by script 31 holds provisioning back waiting for a move
    that will never complete ("Having an ExchangeGuid stamped ... prevents a
    mailbox from being provisioned").

    This script makes the licence provision a fresh mailbox by, in order:
      1. Recording the current ExchangeGuid / ArchiveGuid / addresses (audit).
      2. Removing the Exchange licence SKU (forces a clean re-provision on re-add).
      3. Clearing ExchangeGuid (and ArchiveGuid) to ([Guid]::Empty).
      4. Setting UsageLocation (required before Exchange will provision).
      5. Re-adding the Exchange licence SKU.
      6. Polling until the mailbox appears, then stamping the primary SMTP.

    The remove-then-re-add licence toggle is deliberate: clearing the GUID while
    the licence stays attached does not reliably re-trigger provisioning, and
    doing the toggle in one step prevents the "forgot to re-add the licence"
    mistake that leaves the user with only the cross-tenant migration SKU (which
    grants no mailbox).

    GOTCHAS this script exists to encode:
      * `Disable-MailUser` is ON-PREMISES ONLY - it does not exist in Exchange
        Online, so it cannot be used to demote the MailUser.
      * `Set-Mailbox` in Exchange Online has NO `-PrimarySmtpAddress` parameter;
        the primary is set via `-WindowsEmailAddress`.

    IRREVERSIBLE: clearing the ExchangeGuid ends any chance of the native move
    completing for this user. It touches only the TARGET; the SOURCE mailbox is
    untouched and remains the ONLY copy of history. EXPORT THE SOURCE MAILBOX TO
    PST FIRST (source is on a ~30-day-from-unlicensing purge clock). Run -WhatIf
    to preview.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER Identity
    UPN of the target MailUser to reset (e.g. jas@steinbrennergroup.com).

.PARAMETER ExchangeSkuPartNumber
    SkuPartNumber of the licence that provisions a mailbox (must be assigned to
    the user). Defaults to O365_BUSINESS_PREMIUM.

.PARAMETER PrimarySmtpAddress
    Primary SMTP to stamp once the mailbox exists. Defaults to -Identity.

.PARAMETER UsageLocation
    Two-letter country code required for licensing. Defaults to US.

.PARAMETER TimeoutMinutes
    How long to poll for the new mailbox before returning. Defaults to 60.

.PARAMETER NoWait
    Do the reset and return immediately without polling for the mailbox.

.EXAMPLE
    .\34-Reset-TargetMailUser.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Identity jas@steinbrennergroup.com -WhatIf

.EXAMPLE
    .\34-Reset-TargetMailUser.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Identity jas@steinbrennergroup.com
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [string]$Identity,

    [Parameter()]
    [string]$ExchangeSkuPartNumber = 'O365_BUSINESS_PREMIUM',

    [Parameter()]
    [string]$PrimarySmtpAddress,

    [Parameter()]
    [ValidatePattern('^[A-Za-z]{2}$')]
    [string]$UsageLocation = 'US',

    [Parameter()]
    [int]$TimeoutMinutes = 60,

    [Parameter()]
    [switch]$NoWait
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

if (-not $PrimarySmtpAddress) { $PrimarySmtpAddress = $Identity }

try {
    Connect-MigrationExchange -UserPrincipalName $cfg.TargetTenant.AdminUpn
    Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId

    # --- Validate current state -------------------------------------------------
    $mbx = Get-Mailbox -Identity $Identity -ErrorAction SilentlyContinue
    if ($mbx) {
        Write-MigrationLog -Message "$Identity is already a mailbox ($($mbx.RecipientTypeDetails)). Nothing to do." -Level Success
        return
    }

    $mailUser = Get-MailUser -Identity $Identity -ErrorAction SilentlyContinue
    if (-not $mailUser) {
        throw "$Identity is neither a mailbox nor a MailUser in the target tenant. Check the identity."
    }

    Write-MigrationLog -Message "Current MailUser: ExchangeGuid=$($mailUser.ExchangeGuid) ArchiveGuid=$($mailUser.ArchiveGuid) ExternalEmailAddress=$($mailUser.ExternalEmailAddress)" -Level Info
    Write-MigrationLog -Message "Proxies: $($mailUser.EmailAddresses -join ';')" -Level Info
    Write-MigrationLog -Message 'IRREVERSIBLE: this ends the native move for this user. Ensure the SOURCE mailbox has been exported to PST first.' -Level Warning

    # --- Resolve the Exchange licence SKU --------------------------------------
    $sku = Get-MgSubscribedSku -All | Where-Object { $_.SkuPartNumber -eq $ExchangeSkuPartNumber }
    if (-not $sku) {
        throw "SKU '$ExchangeSkuPartNumber' not found in the target tenant (Get-MgSubscribedSku)."
    }
    $skuId = $sku.SkuId

    $user = Get-MgUser -UserId $Identity -Property Id, DisplayName, UsageLocation, AccountEnabled, AssignedLicenses
    if ($user.AssignedLicenses.SkuId -notcontains $skuId) {
        Write-MigrationLog -Message "WARNING: '$ExchangeSkuPartNumber' is not currently assigned to $Identity; it will be added." -Level Warning
    }
    if (-not $user.AccountEnabled) {
        Write-MigrationLog -Message "NOTE: AccountEnabled is not True - the user cannot sign in to Outlook until enabled (Update-MgUser -AccountEnabled:\$true)." -Level Warning
    }

    if (-not $PSCmdlet.ShouldProcess($Identity, "Clear ExchangeGuid + toggle '$ExchangeSkuPartNumber' licence to provision a fresh mailbox")) {
        Write-MigrationLog -Message '-WhatIf: no changes made.' -Level Info
        return
    }

    # --- 1. Remove the Exchange licence (clean re-provision on re-add) ----------
    Write-MigrationLog -Message "Removing licence '$ExchangeSkuPartNumber' ($skuId)..." -Level Info
    Set-MgUserLicense -UserId $Identity -RemoveLicenses @($skuId) -AddLicenses @() | Out-Null

    # --- 2. Clear the stamped migration GUIDs -----------------------------------
    Write-MigrationLog -Message 'Clearing ExchangeGuid...' -Level Info
    Set-MailUser -Identity $Identity -ExchangeGuid ([Guid]::Empty)
    if ($mailUser.ArchiveGuid -and $mailUser.ArchiveGuid -ne [Guid]::Empty) {
        try { Set-MailUser -Identity $Identity -ArchiveGuid ([Guid]::Empty) }
        catch { Write-MigrationLog -Message "Could not clear ArchiveGuid (continuing): $($_.Exception.Message)" -Level Warning }
    }

    # --- 3. UsageLocation (required before provisioning) ------------------------
    Write-MigrationLog -Message "Setting UsageLocation=$UsageLocation..." -Level Info
    Update-MgUser -UserId $Identity -UsageLocation $UsageLocation

    # --- 4. Re-add the Exchange licence -> fresh mailbox provisions -------------
    Write-MigrationLog -Message "Re-adding licence '$ExchangeSkuPartNumber'..." -Level Info
    Set-MgUserLicense -UserId $Identity -AddLicenses @(@{ SkuId = $skuId }) -RemoveLicenses @() | Out-Null

    if ($NoWait) {
        Write-MigrationLog -Message "Licence re-added. Mailbox provisioning can take minutes to ~1 hour. Re-run Get-Mailbox $Identity, then set the primary SMTP with Set-Mailbox -WindowsEmailAddress." -Level Success
        return
    }

    # --- 5. Poll for the new mailbox --------------------------------------------
    Write-MigrationLog -Message "Waiting up to $TimeoutMinutes min for the mailbox to provision..." -Level Info
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    $mbx = $null
    do {
        Start-Sleep -Seconds 60
        $mbx = Get-Mailbox -Identity $Identity -ErrorAction SilentlyContinue
        if (-not $mbx) { Write-MigrationLog -Message '  ...not yet provisioned...' -Level Info }
    } until ($mbx -or (Get-Date) -gt $deadline)

    if (-not $mbx) {
        Write-MigrationLog -Message "Mailbox not provisioned within $TimeoutMinutes min. Confirm '$ExchangeSkuPartNumber' shows on the user (Get-MgUserLicenseDetail) and check ServiceProvisioningErrors, then keep polling Get-Mailbox." -Level Warning
        return
    }

    # --- 6. Stamp the primary SMTP (EXO uses -WindowsEmailAddress) --------------
    Write-MigrationLog -Message "Mailbox provisioned. Setting primary SMTP to $PrimarySmtpAddress..." -Level Info
    Set-Mailbox -Identity $Identity -WindowsEmailAddress $PrimarySmtpAddress

    Write-MigrationLog -Message "Done. $Identity is now a mailbox with primary $PrimarySmtpAddress. Confirm AccountEnabled, then import the source PST." -Level Success
}
catch {
    Write-MigrationLog -Message "Reset failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
