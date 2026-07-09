# M365 Cross-Tenant Migration Suite

PowerShell scripts to migrate a **small (<10 user) Microsoft 365 tenant** into a
larger parent-org tenant using Microsoft's **native cross-tenant** capabilities:
cross-tenant mailbox migration (Exchange Online + MRS), cross-tenant
OneDrive/SharePoint content moves, user provisioning, Teams/Groups re-creation,
and custom-domain cutover.

All scripts follow the [PowerShell scripting best-practices guide](https://dstreefkerk.github.io/2025-06-powershell-scripting-best-practices/):
`#Requires`, `[CmdletBinding()]`, approved verbs, comment-based help, parameter
validation, `-ErrorAction Stop` inside `try/catch`, `SupportsShouldProcess`
(`-WhatIf`) on every state-changing operation, server-side filtering, splatting
(no `Invoke-Expression`), and `try/finally` cleanup.

> **Run every state-changing script with `-WhatIf` first.** Cross-tenant
> OneDrive/SharePoint moves and mailbox moves are **one-way** — there is no
> incremental/delta pass, and the source copy is removed on success.

## Layout

```
M365-TenantMigration/
  README.md
  RUNBOOK.md                         # step-by-step operational runbook (start here to run a migration)
  .gitignore                         # keeps secrets, the populated config, exports and logs out of source control
  PSScriptAnalyzerSettings.psd1      # lint rules (incl. 5.1 syntax-compatibility check)
  config/
    MigrationConfig.example.psd1     # copy to MigrationConfig.psd1 and fill in
  modules/
    M365Migration.Common.psd1        # module manifest (versioned)
    M365Migration.Common.psm1        # logging, config load/write-back, connection helpers
  scripts/
    00-Install-Prerequisites.ps1
    01-Test-MigrationReadiness.ps1
    05-New-MigrationApp.ps1          # TARGET: register migration app, grant consent, create secret
    06-New-SourceScopeGroup.ps1      # SOURCE: mail-enabled security group scoping who may move
    10-Export-SourceInventory.ps1
    20-New-TargetUsers.ps1
    30-Initialize-MailboxMigrationTrust.ps1
    31-Initialize-TargetMailUsers.ps1
    32-Start-MailboxMigrationBatch.ps1
    33-Get-MailboxMigrationStatus.ps1
    40-Initialize-SPOCrossTenantTrust.ps1
    41-Start-OneDriveMigration.ps1
    42-Start-SharePointSiteMigration.ps1
    43-Get-SPOMigrationStatus.ps1
    50-New-TeamsAndGroups.ps1
    60-Invoke-DomainCutover.ps1
    99-Test-MigrationCompletion.ps1
  tests/
    M365Migration.Common.Tests.ps1   # module, manifest, config, logging, config write-back
    Scripts.Tests.ps1                # per-script parse/help/CmdletBinding/verb + PSScriptAnalyzer gate
```

> **Running an actual migration? Follow [RUNBOOK.md](RUNBOOK.md).** It walks the
> scripts in order with guidance for target admins, source admins, and end users.

## Prerequisites

- Windows PowerShell 5.1 or PowerShell 7+ (the SharePoint Online module requires
  Windows PowerShell 5.1).
- Global Administrator (or equivalent least-privilege roles) in **both** tenants.
- Licenses in the target tenant: an Exchange Online plan **plus** a
  **Cross-Tenant User Data Migration** license per migrating user.
- Run `scripts/00-Install-Prerequisites.ps1` to install the Graph, Exchange
  Online, SharePoint Online, PSScriptAnalyzer, and Pester modules.

Then copy `config/MigrationConfig.example.psd1` to `config/MigrationConfig.psd1`
and fill in tenant IDs (GUIDs), domains, and admin UPNs. The migration app ID is
created for you by `05-New-MigrationApp.ps1 -UpdateConfig` (leave the placeholder).

## Recommended run order

| # | Script | Tenant / where run | Notes |
|---|--------|--------------------|-------|
| 0 | `00-Install-Prerequisites.ps1` | Admin workstation | One-time. |
| 1 | `01-Test-MigrationReadiness.ps1` | Admin workstation | Read-only pre-flight: modules, config, connectivity, licensing. |
| 2 | `05-New-MigrationApp.ps1 -UpdateConfig` | Target | Registers the migration app, grants target consent, creates the secret, writes the AppId to config, prints the source consent URL. |
| 3 | `10-Export-SourceInventory.ps1` | Source | Read-only. Produces inventories + starter `user-map.csv`. **Edit `TargetUpn` in the map.** |
| 4 | `06-New-SourceScopeGroup.ps1` | Source | Creates the mail-enabled security group scoping who may move (members from the user map). |
| 5 | `20-New-TargetUsers.ps1` | Target | Creates accounts. For mailbox-migration users, run **without** `-AssignLicenses` here. |
| 6 | `30-Initialize-MailboxMigrationTrust.ps1 -Side Target` | Target | Uses the migration app secret. Creates endpoint + org relationship. |
| 7 | `30-Initialize-MailboxMigrationTrust.ps1 -Side Source` | Source | After the source admin grants app consent (see step 2's URL). |
| 8 | `31-Initialize-TargetMailUsers.ps1` | Target | Stamps `ExchangeGuid`/proxies/X500. **Then** assign Exchange + Cross-Tenant migration licenses. |
| 9 | `32-Start-MailboxMigrationBatch.ps1` | Target | Validates endpoint, creates batch. |
| 10 | `33-Get-MailboxMigrationStatus.ps1` | Target | Monitor; finalize when synced. |
| 11 | `40-Initialize-SPOCrossTenantTrust.ps1` | Both | Authorise SPO relationship (run on each tenant). |
| 12 | `41-Start-OneDriveMigration.ps1` | Source | Queue OneDrive moves. |
| 13 | `42-Start-SharePointSiteMigration.ps1` | Source | Provide a `site-map.csv` (SourceSiteUrl,TargetSiteUrl); target sites must exist. |
| 14 | `43-Get-SPOMigrationStatus.ps1` | Source | Monitor SPO/OneDrive moves. |
| 15 | `50-New-TeamsAndGroups.ps1` | Target | Re-creates Group/Team shells; move libraries via step 13. |
| 16 | `60-Invoke-DomainCutover.ps1 -Phase Precheck` | Source | List objects blocking domain removal. |
| 17 | `60-Invoke-DomainCutover.ps1 -Phase Remove` | Source | Remove custom domain from source. |
| 18 | `60-Invoke-DomainCutover.ps1 -Phase AddVerify` | Target | Add + verify domain; then update MX/Autodiscover/SPF/DKIM at registrar. |
| 19 | `99-Test-MigrationCompletion.ps1` | Target | Validation report. |

See **[RUNBOOK.md](RUNBOOK.md)** for the full procedure with per-role guidance and "what to expect".

## Manual steps (not scripted)

App registration and the scope group are now scripted (`05`, `06`). These steps
still require a person in a browser or a different tenant's admin:

1. **Source admin consent:** the *source* tenant admin opens the `adminconsent`
   URL that `05-New-MigrationApp.ps1` prints, signs in as a source Global Admin,
   and clicks **Accept**. This is inherently interactive and cross-tenant, so it
   cannot be done from the target admin's session.
2. **DNS changes** at your registrar after domain verification (MX, Autodiscover,
   SPF, DKIM) — see `60-Invoke-DomainCutover.ps1`.

## Known native-tooling limitations

- **One-way moves.** OneDrive/SharePoint and mailbox cross-tenant moves are a
  single "move", not a sync. No delta passes.
- **Mailboxes on hold are blocked.** Litigation/retention holds must be removed
  before a mailbox can move (script 10 flags these).
- **Teams chat/channel posts do not migrate** with native tooling. Group/Team
  shells and SharePoint document libraries do; conversation history needs a
  third-party tool if it must be preserved.
- **Teams meeting URLs** become invalid after a mailbox move and must be
  recreated.
- **Not supported** in GCC / GCC High / DoD clouds for SPO cross-tenant moves.

## Troubleshooting & operational notes

Hard-won lessons from real runs. Full diagnostic ladder in
**[RUNBOOK.md §11](RUNBOOK.md)**; a complete **by-hand fallback procedure** (drive
the migration with native cmdlets when the scripts are blocked) is in
**[RUNBOOK.md §12](RUNBOOK.md)**.

- **The migration endpoint MUST be created with `-ApplicationId` (and `RemoteTenant`
  = the source `.onmicrosoft.com` domain, not the GUID).** `-Credentials` alone is not
  enough — without `-ApplicationId` the endpoint's `ApplicationId` is **blank**, it
  can't run the OAuth flow, and *every* move (and `Test-MigrationServerAvailability`)
  fails with *"connection to outlook.office.com could not be completed / mrsproxy.svc
  unavailable / ServerTooBusy."* This looks exactly like a trust/consent/secret
  problem and is none of those. After creating the endpoint, **verify**
  `Get-MigrationEndpoint … | fl ApplicationId` is populated; a blank one can't be
  repaired with `Set-MigrationEndpoint` (delete and recreate). Prove the app itself is
  fine independently with a direct client-credentials token request against the source
  authority (a token with `roles: Mailbox.Migration` = app/consent/secret all good).
  Script 30 now passes `-ApplicationId` and the source domain. *(A brand-new secret can
  occasionally need a few minutes, but that is rare next to the blank-ApplicationId
  cause.)*
- **Never `ConvertFrom-SecureString` the app secret.** Pass `$app.ClientSecret` (a
  `securestring`) from `05` straight into `30`'s `-ApplicationSecret`. Converting it
  yields a DPAPI-encrypted **blob** (hundreds of chars) that fails identically to the
  endpoint error above. A real secret is ~40 chars; script 30 now guards against an
  over-long value.
- **WAM auth-broker crash in VS Code / Windows Terminal.** `Connect-ExchangeOnline`
  can throw `RuntimeBroker` `NullReferenceException` in embedded terminals. The
  module's `Connect-MigrationExchange` sets `-DisableWAM $true` to avoid it; use the
  same flag for any by-hand `Connect-ExchangeOnline`.
- **`ExternalEmailAddress` on the target MailUser = the SOURCE `.onmicrosoft.com`
  routing domain**, not the target's `TargetDeliveryDomain`. The wrong one causes a
  `SMTP:… is already being used` proxy conflict.
- **B2B guests block MailUser creation.** Migrating users that already exist as B2B
  guests appear as **MailContacts**; script 31 removes the contact and the Entra
  guest (and purges the soft-deleted object) before creating the MailUser.
- **Create the MailUser atomically with `New-MailUser`.** Pre-creating the Entra ID
  user (`New-MgUser`) then linking causes a persistent *"A server side error has
  occurred."* (`Enable-MailUser` is on-premises only — it does not exist in EXO.)
- **Whole batch stuck `Syncing` at 0 items with `mrsproxy.svc` "ServerTooBusy".**
  **First check the endpoint `ApplicationId` (above)** — a blank one is the most common
  real cause and fails permanently. Once that's verified, a *transient* version can be
  cross-tenant trust still propagating (hours; up to 24–48 h); the **batch retries
  transients automatically** while `Test-MigrationServerAvailability` (a one-shot) does
  not, so script 32 treats a transient pre-check as a warning and proceeds. If it
  persists after config, consent, secret, `ApplicationId`, and a **hand-built endpoint**
  all verify, it is a **Microsoft backend issue** → open a **Sev A** case.
- **`NotAcceptedDomainException` on the move.** The target MailUser carries a **source
  vanity-domain** proxy (SMTP **or** SIP) that isn't an accepted domain in the target
  until cutover. Script 31 now stamps only target-accepted domains (+ the X500) and
  defers the vanity addresses to cutover.
- **`MigrationRecipientNotFoundException` / target MailUser soft-deleted.** Caused by
  **target-object churn** — don't let multiple admins delete/re-create the target
  MailUsers mid-wave. Re-created objects also **lose their licenses** (re-assign). Some
  `#EXT#` guests are legitimate collaborators — never bulk-delete guests; restore
  innocent ones with `Restore-MgDirectoryDeletedItem`.
- **A single mailbox stalls ~10% / 0 items, then `Job is quarantined`** (log loops on
  *"Failed to convert property tag … Unresolvable property tag"* during *"Shard mailbox
  … merged"*). Corrupt **named property in a source shard** — *not* a quota issue
  (verify with CSS-Exchange `Test-MailboxExtendedProperty.ps1`). A fresh move request
  clears transient corruption; a deterministic one quarantines → **Microsoft support**
  (export the report with `-IncludeReport -DiagnosticInfo 'showtimeslots,verbose'`). See
  **[RUNBOOK.md §11a](RUNBOOK.md)**.
- **A migrated user can't sign into Outlook / has no mailbox.** The target object is a
  **MailUser with a licence but no mailbox** — the source `ExchangeGuid` stamped by script
  31 blocks provisioning while the (now-abandoned) move never completes. Clear the GUID and
  **toggle the Exchange licence** (remove → clear `ExchangeGuid` → set `UsageLocation` →
  re-add) so a fresh mailbox provisions; stamp the primary with `Set-Mailbox
  -WindowsEmailAddress` (**EXO has no `-PrimarySmtpAddress`**), and note **`Disable-MailUser`
  is on-premises only**. Scripted as `34-Reset-TargetMailUser.ps1`; full procedure incl. the
  source-PST rescue in **[RUNBOOK.md §11b](RUNBOOK.md)**. Irreversible — export the source
  mailbox first.
- **`Set-Mailbox -AttributesToClear` is on-premises only** — you cannot clear a stale
  `MailboxMoveRemoteHostName` on an EXO source that way. Release a stuck move by
  removing the migration user/batch on the **target**; the source clears on its own
  (`MailboxMoveStatus: None` = not locked, safe to re-run).
- **Cross-Tenant User Data Migration license is mandatory** (either source or target
  user) or the move throws `CrossTenantMigrationWithoutLicensePermanentException`.
- **.NET file APIs and relative paths.** `[System.IO.File]::ReadAllBytes` resolves
  relative paths against the process working directory (the user profile), not the
  PowerShell location — resolve to an absolute path first (`Resolve-Path
  … .ProviderPath`).

## Testing & linting

```powershell
# Static analysis (uses the repo's ruleset, incl. a Windows PowerShell 5.1
# syntax-compatibility check so PS7-only syntax is flagged before it ships).
Invoke-ScriptAnalyzer -Path .\scripts  -Recurse -Settings .\PSScriptAnalyzerSettings.psd1
Invoke-ScriptAnalyzer -Path .\modules  -Recurse -Settings .\PSScriptAnalyzerSettings.psd1

# Unit tests (module + manifest + config + logging + per-script quality gate)
Invoke-Pester -Path .\tests -Output Detailed
```

The `tests/Scripts.Tests.ps1` gate asserts every script parses, declares
`[CmdletBinding()]`, carries comment-based help, and uses an **approved verb** in
its file name — and runs PSScriptAnalyzer with zero Error-severity findings.

## References

- Cross-tenant mailbox migration — https://learn.microsoft.com/microsoft-365/migration/cross-tenant-mailbox-migration
- Cross-tenant OneDrive migration — https://learn.microsoft.com/microsoft-365/migration/cross-tenant-onedrive-migration
- Cross-tenant SharePoint site migration — https://learn.microsoft.com/microsoft-365/migration/cross-tenant-sharepoint-site-migration
- Add/verify a domain — https://learn.microsoft.com/microsoft-365/admin/setup/add-domain
