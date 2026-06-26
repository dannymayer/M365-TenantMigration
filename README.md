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
