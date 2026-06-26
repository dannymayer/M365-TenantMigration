#Requires -Version 5.1

<#
.SYNOPSIS
    Pre-stages target MailUser objects with the source Exchange attributes
    required for cross-tenant mailbox migration.

.DESCRIPTION
    For each user in the user map, creates (or updates) a MailUser in the target
    tenant whose ExchangeGuid, ArchiveGuid, proxy addresses, and source
    LegacyExchangeDN (as an X500 address) match the source mailbox. MRS uses the
    matching ExchangeGuid to connect the source mailbox to the target object.

    Source attributes are read from source-mailboxes.csv produced by
    10-Export-SourceInventory.ps1.

    IMPORTANT ordering rules (from Microsoft guidance):
      * The target object must be a MailUser, NOT a licensed mailbox, before the move.
      * Apply the Exchange Online license only AFTER the ExchangeGuid is stamped,
        otherwise a new empty mailbox is provisioned.
      * A "Cross Tenant User Data Migration" license is required on the target user.
      * If a target object previously had a mailbox/ExchangeGuid that does not match,
        clear it with: Set-User <id> -PermanentlyClearPreviousMailboxInfo (irreversible).

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.EXAMPLE
    .\31-Initialize-TargetMailUsers.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -WhatIf
#>

[CmdletBinding(SupportsShouldProcess)]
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

$mailboxCsv = Join-Path $cfg.Paths.ExportRoot 'source-mailboxes.csv'
if (-not (Test-Path -LiteralPath $mailboxCsv)) {
    throw "Source mailbox export not found at '$mailboxCsv'. Run 10-Export-SourceInventory.ps1 first."
}
if (-not (Test-Path -LiteralPath $cfg.Paths.UserMap)) {
    throw "User map not found. Run 10 and edit TargetUpn values first."
}

try {
    Connect-MigrationExchange -UserPrincipalName $cfg.TargetTenant.AdminUpn

    $sourceMailboxes = Import-Csv -LiteralPath $mailboxCsv
    $map = Import-Csv -LiteralPath $cfg.Paths.UserMap

    # Index source mailboxes by source UPN for fast lookup.
    $sourceByUpn = @{}
    foreach ($mbx in $sourceMailboxes) { $sourceByUpn[$mbx.UserPrincipalName] = $mbx }

    $routingDomain = $cfg.TargetTenant.TargetDeliveryDomain

    foreach ($row in $map) {
        if (-not $sourceByUpn.ContainsKey($row.SourceUpn)) {
            Write-MigrationLog -Message "No source mailbox data for $($row.SourceUpn); skipping." -Level Warning
            continue
        }
        $src = $sourceByUpn[$row.SourceUpn]

        # Routing (external) address points at the target routing domain.
        $externalAddress = "$($row.Alias)@$routingDomain"

        # Build proxy address array: keep source SMTP addresses plus the source
        # LegacyExchangeDN preserved as an X500 address so replies/free-busy work.
        $proxies = @()
        if ($src.EmailAddresses) { $proxies += ($src.EmailAddresses -split ';') }
        if ($src.LegacyExchangeDN) { $proxies += "X500:$($src.LegacyExchangeDN)" }
        $proxies = $proxies | Where-Object { $_ } | Select-Object -Unique

        $existing = Get-MailUser -Identity $row.TargetUpn -ErrorAction SilentlyContinue
        if (-not $existing) {
            if ($PSCmdlet.ShouldProcess($row.TargetUpn, 'Create MailUser')) {
                New-MailUser -Name $row.Alias `
                    -MicrosoftOnlineServicesID $row.TargetUpn `
                    -ExternalEmailAddress $externalAddress `
                    -PrimarySmtpAddress $row.TargetUpn -ErrorAction Stop | Out-Null
                Write-MigrationLog -Message "Created MailUser $($row.TargetUpn)." -Level Success
            }
        }

        if ($PSCmdlet.ShouldProcess($row.TargetUpn, 'Stamp ExchangeGuid, proxies, X500')) {
            # ExchangeGuid match is the critical attribute MRS keys on.
            Set-MailUser -Identity $row.TargetUpn `
                -ExchangeGuid $src.ExchangeGuid `
                -EmailAddresses $proxies -ErrorAction Stop

            if ($src.ArchiveGuid -and $src.ArchiveGuid -ne '00000000-0000-0000-0000-000000000000') {
                Set-MailUser -Identity $row.TargetUpn -ArchiveGuid $src.ArchiveGuid -ErrorAction Stop
            }
            Write-MigrationLog -Message "Stamped attributes on $($row.TargetUpn) (ExchangeGuid $($src.ExchangeGuid))." -Level Success
        }
    }

    Write-MigrationLog -Message 'Target MailUser pre-staging complete. Now assign Exchange + Cross-Tenant User Data Migration licenses, then run 32.' -Level Success
}
catch {
    Write-MigrationLog -Message "Pre-staging failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
