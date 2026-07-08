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

    ADDRESSING (hard-won): the target MailUser primary and every proxy must be in a
    domain that is ACCEPTED in the target tenant. The source mailbox's proxies include
    its VANITY domain (e.g. SMTP:/SIP:user@contoso.com), which still belongs to the
    source tenant until cutover and is NOT accepted in the target. Stamping it makes the
    mailbox move fail with NotAcceptedDomainException. This script therefore:
      * sets the primary to SMTP:<TargetUpn> (a target-accepted domain),
      * keeps source proxies (SMTP/SIP/etc.) ONLY where the domain is target-accepted
        (checked via Get-AcceptedDomain), forced to secondary,
      * always keeps the X500 (LegacyExchangeDN),
      * DROPS all vanity-domain addresses — they are re-added at cutover once the domain
        moves to the target.
    Operational: freeze target-object edits/deletes during a wave. Re-created objects
    lose their licenses (re-assign Exchange + Cross-Tenant migration). Do not bulk-delete
    #EXT# guests — some are legitimate collaborators; restore innocent ones with
    Restore-MgDirectoryDeletedItem.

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
    Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId

    $sourceMailboxes = Import-Csv -LiteralPath $mailboxCsv
    $map = Import-Csv -LiteralPath $cfg.Paths.UserMap

    # Index source mailboxes by source UPN for fast lookup.
    $sourceByUpn = @{}
    foreach ($mbx in $sourceMailboxes) { $sourceByUpn[$mbx.UserPrincipalName] = $mbx }

    # ExternalEmailAddress on the TARGET MailUser must be on the SOURCE tenant's routing
    # domain — an address that is external to the target Exchange organization. This routes
    # inbound mail to the source mailbox during the migration window. TargetDeliveryDomain
    # is the target tenant's own initial domain and belongs on the SOURCE MailUser and on
    # move-request cmdlets, not here.
    $sourceRoutingDomain = $cfg.SourceTenant.InitialDomain

    # Accepted domains of the TARGET tenant. An SMTP proxy in any other domain — notably
    # the SOURCE vanity domain, which still belongs to the source tenant until cutover —
    # cannot be stamped on the target MailUser: the mailbox move rejects it with
    # NotAcceptedDomainException. Such addresses are added later, during domain cutover.
    $acceptedDomains = @((Get-AcceptedDomain -ErrorAction Stop).DomainName)

    foreach ($row in $map) {
        if (-not $sourceByUpn.ContainsKey($row.SourceUpn)) {
            Write-MigrationLog -Message "No source mailbox data for $($row.SourceUpn); skipping." -Level Warning
            continue
        }
        $src = $sourceByUpn[$row.SourceUpn]

        # External address routes to the source mailbox during migration.
        $externalAddress = "$($row.Alias)@$sourceRoutingDomain"

        # Build proxy address array. The primary is always the target-accepted TargetUpn
        # (uppercase 'SMTP:'). Source SMTP proxies are kept ONLY if their domain is accepted
        # in the target tenant, and are forced to secondary (lowercase 'smtp:') so they can
        # never override the primary. Source vanity-domain SMTPs are intentionally dropped
        # here (they fail the move with NotAcceptedDomainException) and re-added at cutover.
        # The source LegacyExchangeDN is preserved as an X500 so replies/free-busy work.
        $proxies = @("SMTP:$($row.TargetUpn)")
        if ($src.EmailAddresses) {
            foreach ($addr in ($src.EmailAddresses -split ';')) {
                if ([string]::IsNullOrWhiteSpace($addr)) { continue }
                if ($addr -match '^(?<type>[^:]+):(?<local>[^@]+)@(?<domain>.+)$') {
                    # Any domain-bearing proxy (smtp, sip, etc.): keep ONLY if the domain is
                    # accepted in the target tenant. Source vanity-domain addresses of every
                    # type fail the move with NotAcceptedDomainException, so drop them here
                    # and re-add at cutover once the domain moves to the target.
                    if ($acceptedDomains -contains $matches['domain']) {
                        if ($matches['type'] -match '^smtp$') {
                            $proxies += "smtp:$($matches['local'])@$($matches['domain'])"  # force secondary
                        }
                        else {
                            $proxies += $addr   # non-SMTP (SIP, etc.) in an accepted domain
                        }
                    }
                }
                else {
                    $proxies += $addr   # no domain (X500 DN, etc.) — always safe to keep
                }
            }
        }
        if ($src.LegacyExchangeDN) { $proxies += "X500:$($src.LegacyExchangeDN)" }
        $proxies = $proxies | Where-Object { $_ } | Select-Object -Unique

        Write-MigrationLog -Message "Checking Exchange recipient state for $($row.TargetUpn)..." -Level Info
        $existing = Get-Recipient -Filter "Alias -eq '$($row.Alias)'" -ErrorAction SilentlyContinue
        if ($existing -and $existing.RecipientType -eq 'MailContact') {
            # Migration users are B2B guests in the target tenant; Exchange represents every
            # B2B guest as a MailContact. The contact and its Entra ID guest object must be
            # removed before a MailUser can be created for the migrating mailbox.
            if ($PSCmdlet.ShouldProcess($existing.Identity, 'Remove MailContact (B2B guest) to allow MailUser creation')) {
                $guestEmail = $existing.PrimarySmtpAddress
                Write-MigrationLog -Message "Removing MailContact '$($existing.Identity)' ($guestEmail)..." -Level Info
                Remove-MailContact -Identity $existing.Identity -Confirm:$false -ErrorAction Stop

                # Remove the corresponding Entra ID guest. Query by mail address to avoid
                # the hanging UPN lookup against *.onmicrosoft.com addresses.
                $guestEntraUser = Get-MgUser -Filter "mail eq '$guestEmail' and userType eq 'Guest'" -ErrorAction SilentlyContinue
                if ($guestEntraUser) {
                    Write-MigrationLog -Message "Removing Entra ID guest $($guestEntraUser.UserPrincipalName) ($($guestEntraUser.Id))..." -Level Info
                    Remove-MgUser -UserId $guestEntraUser.Id -ErrorAction Stop

                    # Soft-delete is async — wait before permanently purging so the deleted
                    # item appears in the recycle bin and all address locks are released.
                    Write-MigrationLog -Message "Waiting 20 s for Entra ID to process soft-delete of $($guestEntraUser.Id)..." -Level Info
                    Start-Sleep -Seconds 20
                    Remove-MgDirectoryDeletedItem -DirectoryObjectId $guestEntraUser.Id -ErrorAction SilentlyContinue

                    # Give the permanent purge time to propagate before New-MgUser claims the address.
                    Write-MigrationLog -Message "Waiting 20 s for Entra ID to release address after permanent purge..." -Level Info
                    Start-Sleep -Seconds 20
                }
                $existing = $null
                Write-MigrationLog -Message "Removed guest contact for $($row.TargetUpn). Proceeding to create MailUser." -Level Info
            } else {
                continue
            }
        } elseif ($existing -and $existing.RecipientType -ne 'MailUser') {
            Write-MigrationLog -Message "$($row.TargetUpn) exists as '$($existing.RecipientType)' — cannot auto-create MailUser. Remove the conflicting object first." -Level Warning
            continue
        }

        if (-not $existing) {
            # A prior partial run may have left a stale Entra ID member user (created by
            # New-MgUser) at this UPN while New-MailUser failed. New-MailUser creates both
            # the Entra ID account and the Exchange MailUser in one atomic step — if an Entra
            # ID user already exists at the same UPN, Exchange's linking path fails with a
            # generic "server side error" that retrying does not resolve. Soft-delete then
            # hard-purge any such stale object first so the UPN is free.
            $staleRemoved = $false
            if ($PSCmdlet.ShouldProcess($row.TargetUpn, 'Remove stale Entra ID member user (if present)')) {
                try {
                    Remove-MgUser -UserId $row.TargetUpn -Confirm:$false -ErrorAction Stop
                    $staleRemoved = $true
                    Write-MigrationLog -Message "Soft-deleted stale Entra ID user $($row.TargetUpn)." -Level Info
                } catch {
                    # 404/ResourceNotFound means no stale user exists — not an error.
                    if ($_.Exception.Message -notlike '*ResourceNotFound*' -and
                        $_.Exception.Message -notlike '*does not exist*' -and
                        $_.Exception.Message -notlike '*404*' -and
                        $_.Exception.Message -notlike '*Request_ResourceNotFound*') {
                        Write-MigrationLog -Message "Warning removing stale user: $($_.Exception.Message)" -Level Warning
                    }
                }
            }
            if ($staleRemoved) {
                Write-MigrationLog -Message "Waiting 20 s for Entra ID to process soft-delete..." -Level Info
                Start-Sleep -Seconds 20
                $deletedStale = Get-MgDirectoryDeletedItemAsUser `
                    -Filter "userPrincipalName eq '$($row.TargetUpn)'" `
                    -ErrorAction SilentlyContinue
                if ($deletedStale) {
                    Remove-MgDirectoryDeletedItem -DirectoryObjectId $deletedStale.Id -ErrorAction SilentlyContinue
                    Write-MigrationLog -Message "Hard-purged stale user. Waiting 20 s for address release..." -Level Info
                    Start-Sleep -Seconds 20
                }
            }

            # New-MailUser creates both the Entra ID account and the Exchange MailUser in one
            # atomic step. Retry on transient errors — Exchange may need time after a
            # MailContact deletion before it accepts the alias for a new MailUser.
            if ($PSCmdlet.ShouldProcess($row.TargetUpn, 'Create MailUser (Entra ID + Exchange)')) {
                $rng      = [System.Security.Cryptography.RandomNumberGenerator]::Create()
                $rawBytes = [byte[]]::new(18)
                $upnPrefix = ($row.TargetUpn -split '@')[0]
                $suffix   = '!7Qv2'  # special, digit, uppercase, lowercase — no A-F/a-f
                do {
                    $rng.GetBytes($rawBytes)
                    $randomPart = [System.Convert]::ToBase64String($rawBytes)
                    $tempPw = $randomPart + $suffix
                } while ($randomPart -imatch [regex]::Escape($row.Alias) -or
                         $randomPart -imatch [regex]::Escape($upnPrefix))
                $securePw = [System.Security.SecureString]::new()
                foreach ($char in $tempPw.ToCharArray()) { $securePw.AppendChar($char) }

                $maxAttempts = 5
                $attempt     = 0
                $created     = $false
                do {
                    $attempt++
                    try {
                        Write-MigrationLog -Message "Creating MailUser $($row.TargetUpn) (attempt $attempt/$maxAttempts)..." -Level Info
                        New-MailUser -Name $row.Alias `
                            -MicrosoftOnlineServicesID $row.TargetUpn `
                            -ExternalEmailAddress $externalAddress `
                            -PrimarySmtpAddress $row.TargetUpn `
                            -Password $securePw -ErrorAction Stop | Out-Null
                        $created = $true
                        Write-MigrationLog -Message "MailUser $($row.TargetUpn) created." -Level Success
                    } catch {
                        if ($_.Exception.Message -like '*already exists*' -or
                            $_.Exception.Message -like '*ObjectConflict*') {
                            Write-MigrationLog -Message "$($row.TargetUpn) already exists in Exchange; proceeding." -Level Info
                            $created = $true
                        } elseif ($attempt -lt $maxAttempts) {
                            Write-MigrationLog -Message "New-MailUser error (attempt $attempt/$maxAttempts): $($_.Exception.Message). Waiting 30 s..." -Level Info
                            Start-Sleep -Seconds 30
                        } else {
                            throw
                        }
                    }
                } while (-not $created -and $attempt -lt $maxAttempts)
            }
        }

        if ($PSCmdlet.ShouldProcess($row.TargetUpn, 'Stamp ExchangeGuid, proxies, X500')) {
            # ExchangeGuid match is the critical attribute MRS keys on.
            Set-MailUser -Identity $row.TargetUpn `
                -ExchangeGuid $src.ExchangeGuid `
                -ExternalEmailAddress $externalAddress `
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
