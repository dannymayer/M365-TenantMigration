# M365 Cross-Tenant Migration — Runbook

This runbook drives a **small (< 10 user) Microsoft 365 cross-tenant migration**
using the scripts in this repository. It is organised by phase; each step names
the script that performs it, who runs it, where, what to expect, and how to
verify success before moving on.

- **Source tenant** — the small tenant being absorbed (e.g. `contoso.com`).
- **Target tenant** — the larger parent org receiving the users (e.g. `fabrikam.com`).

> **Golden rules**
> 1. **Run every state-changing script with `-WhatIf` first**, read the planned
>    actions, then re-run without `-WhatIf`.
> 2. **Cross-tenant mailbox, OneDrive, and SharePoint moves are one-way.** There
>    is no delta/resync pass, and the source copy is removed on success.
> 3. **Mailboxes on any hold cannot move.** Resolve holds first (script `10`
>    flags them).
> 4. Every script writes a timestamped log and transcript under `logs/`. Keep
>    them — they are your audit trail.

---

## 1. Roles and responsibilities

| Role | Who | Responsibilities |
|------|-----|------------------|
| **Target admin** | Global Admin in the receiving (parent) tenant | Runs most scripts: app registration, user provisioning, mailbox trust (target side), batches, finalisation, domain add/verify, validation. Owns the config file and licenses. |
| **Source admin** | Global Admin in the tenant being absorbed | Grants admin consent to the migration app, runs the source-side trust + scope-group + content-move scripts, repoints/removes the source domain. |
| **End users (source)** | The people being migrated | Keep working until told otherwise; complete a short set of post-cutover actions (re-sign-in, re-add mobile accounts, recreate Teams meetings). |
| **Migration lead** | Whoever owns the project | Schedules the cutover window, drives communications, makes go/no-go calls at each gate. |

The target admin and source admin may be **different people in different tenants**.
The runbook calls out which side each step runs on. Steps that need both happen
in sequence, not simultaneously.

---

## 2. Timeline at a glance

```
        PREP            BUILD TRUST           MOVE DATA            CUTOVER         CLOSE
   ┌───────────┐   ┌──────────────────┐  ┌────────────────┐  ┌──────────────┐  ┌────────┐
   │ 00 01 05  │   │ 06  20  30  31   │  │ 32 33  40 41   │  │ 60 (domain)  │  │  99    │
   │ 10        │   │                  │  │ 42 43  50      │  │ finalize mbx │  │ verify │
   └───────────┘   └──────────────────┘  └────────────────┘  └──────────────┘  └────────┘
     days before        T-7 .. T-2           T-2 .. T-0          cutover day      T+0..T+3
```

The numbers are script prefixes. A typical small-tenant migration runs over 1–2
weeks of preparation with a single weekend cutover window.

---

## 3. One-time setup (admin workstation)

### Step 0 — Install prerequisites
- **Who / where:** Target admin, on the migration workstation.
- **Run:**
  ```powershell
  .\scripts\00-Install-Prerequisites.ps1 -Verbose
  ```
- **What it does:** installs the Microsoft Graph, Exchange Online, SharePoint
  Online, PSScriptAnalyzer, and Pester modules for the current user.
- **What to expect:** `[OK]`/`[INSTALL]` lines per module. The SharePoint Online
  module requires **Windows PowerShell 5.1**; run the SPO-dependent steps (40–43)
  from a 5.1 session.
- **Then:** copy `config\MigrationConfig.example.psd1` to
  `config\MigrationConfig.psd1` and fill in tenant GUIDs, domains, and admin UPNs.
  Leave the `AppId` placeholder — step 05 fills it in. **Never commit the
  populated config** (`.gitignore` already excludes it).

### Step 1 — Readiness check
- **Who / where:** Target admin, workstation.
- **Run:**
  ```powershell
  .\scripts\01-Test-MigrationReadiness.ps1 -ConfigPath .\config\MigrationConfig.psd1
  # add -IncludeSource to also test source connectivity, or -Offline for module/config only
  ```
- **What it does:** read-only checks of modules, config sections, tenant-ID
  format, target Graph connectivity, and license availability (including a
  heuristic search for a Cross-Tenant User Data Migration SKU).
- **What to expect:** a Pass/Warn/Fail table and `export\readiness-report.csv`.
  **Resolve every FAIL before continuing.** Common warnings: no spare license
  units, or the migration SKU not matched by name (confirm it manually).

---

## 4. Build the migration trust

### Step 2 — Create the migration app (TARGET)
- **Who / where:** Target admin, connected to the **target** tenant.
- **Run:**
  ```powershell
  # Preview first:
  .\scripts\05-New-MigrationApp.ps1 -ConfigPath .\config\MigrationConfig.psd1 -UpdateConfig -WhatIf

  # Then capture the secret in-session and hand it to step 6 without it touching disk:
  $app = .\scripts\05-New-MigrationApp.ps1 -ConfigPath .\config\MigrationConfig.psd1 -UpdateConfig -PassThru
  ```
- **What it does:** registers a **multi-tenant** Entra application with the
  Office 365 Exchange Online **`Mailbox.Migration`** application permission and
  the `https://office.com` redirect URI; creates its service principal; **grants
  target admin consent** automatically; creates a client secret; writes the new
  AppId into the config (`-UpdateConfig`); and prints the **source admin-consent
  URL**.
- **What to expect:**
  - Log lines confirming the app, consent grant, and secret (the secret value is
    **not** logged — it is returned on `$app.ClientSecret` as a `securestring`).
  - A warning line containing the **source consent URL** — copy it for the next
    step.
  - If automatic consent fails (replication lag / insufficient role), the script
    tells you to grant it in the portal: *Enterprise applications → the app →
    Permissions → Grant admin consent*.
- **Validation:** `MailboxMigration.AppId` in the config is now a real GUID
  (not the placeholder).

### Step 2a — Source admin consent (SOURCE, interactive)
- **Who / where:** **Source admin**, in a browser, signed in as a source Global
  Admin.
- **Action:** open the consent URL printed by step 2 and click **Accept**:
  ```
  https://login.microsoftonline.com/<source-initialdomain>/adminconsent?client_id=<AppId>&redirect_uri=https://office.com
  ```
- **Why it is manual:** consent is granted *in the source tenant* by a *source
  admin*; the target admin cannot perform it. This is the one unavoidable
  cross-tenant handoff.
- **Validation:** the app appears under *Enterprise applications* in the source
  tenant. If the endpoint creation in step 6 fails with an auth error, consent
  has not propagated yet — wait and retry.

### Step 3 — Export the source inventory (SOURCE)
- **Who / where:** Source admin (or target admin with source credentials),
  connected to the **source** tenant.
- **Run:**
  ```powershell
  .\scripts\10-Export-SourceInventory.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Verbose
  ```
- **What it does (read-only):** writes CSV inventories of users, mailboxes (with
  the `ExchangeGuid`/`LegacyExchangeDN` needed later), groups/Teams, SharePoint
  and OneDrive sites, and a **starter `export\user-map.csv`**.
- **What to expect / ACTION:** if any mailboxes are on hold, you get
  `source-mailboxes-on-hold.csv` and a warning — **those mailboxes will not move
  until the holds are removed.** Open `export\user-map.csv` and **edit the
  `TargetUpn` column** to the intended target addresses before continuing.

### Step 4 — Source scope group (SOURCE)
- **Who / where:** Source admin, connected to the **source** tenant.
- **Run:**
  ```powershell
  .\scripts\06-New-SourceScopeGroup.ps1 -ConfigPath .\config\MigrationConfig.psd1 -WhatIf
  .\scripts\06-New-SourceScopeGroup.ps1 -ConfigPath .\config\MigrationConfig.psd1
  ```
- **What it does:** creates the mail-enabled security group named in
  `MailboxMigration.PublishedScopeGroup` and adds every `SourceUpn` from the user
  map. This group is what the source organization relationship (step 7) publishes
  as the set of mailboxes permitted to move.
- **What to expect:** one "Added …" line per member; users already in the group
  are skipped. **Do not nest groups**, and keep each user in only one scope group.

### Step 5 — Provision target users (TARGET)
- **Who / where:** Target admin, connected to the **target** tenant.
- **Run:**
  ```powershell
  .\scripts\20-New-TargetUsers.ps1 -ConfigPath .\config\MigrationConfig.psd1 -WhatIf
  .\scripts\20-New-TargetUsers.ps1 -ConfigPath .\config\MigrationConfig.psd1
  ```
- **What it does:** creates each target user from the user map with a random
  initial password. **Do NOT pass `-AssignLicenses` for mailbox-migration users**
  — Exchange licensing happens *after* the `ExchangeGuid` is stamped (step 8),
  otherwise an empty mailbox is provisioned.
- **What to expect:** `export\target-initial-passwords.csv` is written.
  **Distribute these securely and then delete the file.**

### Step 6 — Mailbox migration trust, TARGET side
- **Who / where:** Target admin, connected to the **target** tenant. Requires the
  app secret from step 2 (`$app.ClientSecret`).
- **Run:**
  ```powershell
  .\scripts\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Side Target -ApplicationSecret $app.ClientSecret -WhatIf
  .\scripts\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Side Target -ApplicationSecret $app.ClientSecret
  ```
  (If you did not keep `$app` in-session, re-run step 2 or supply the secret with
  `-ApplicationSecret (Read-Host -AsSecureString)`.)
- **What it does:** creates the migration **endpoint** (`outlook.office.com`,
  source tenant GUID, app credential) and the **inbound** organization
  relationship on the target.
- **What to expect:** failures here usually mean **source consent (step 2a) has
  not been granted/propagated** — confirm with the source admin and retry.

### Step 7 — Mailbox migration trust, SOURCE side
- **Who / where:** Source admin, connected to the **source** tenant. Run *after*
  step 2a consent and step 4 scope group exist.
- **Run:**
  ```powershell
  .\scripts\30-Initialize-MailboxMigrationTrust.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Side Source
  ```
- **What it does:** creates the **RemoteOutbound** organization relationship,
  wiring in the app id and the published scope group.

### Step 8 — Pre-stage target MailUsers (TARGET)
- **Who / where:** Target admin, connected to the **target** tenant.
- **Run:**
  ```powershell
  .\scripts\31-Initialize-TargetMailUsers.ps1 -ConfigPath .\config\MigrationConfig.psd1 -WhatIf
  .\scripts\31-Initialize-TargetMailUsers.ps1 -ConfigPath .\config\MigrationConfig.psd1
  ```
- **What it does:** creates/updates a **MailUser** per mapped user and stamps the
  source `ExchangeGuid`, proxy addresses, and `LegacyExchangeDN` (as X500). MRS
  keys on the matching `ExchangeGuid`.
- **ACTION after this step:** assign each migrating user an **Exchange Online**
  license **and** a **Cross-Tenant User Data Migration** license in the target.
  Order matters: license *after* the GUID is stamped.

---

## 5. Move the data

### Step 9 — Start the mailbox batch (TARGET)
- **Run:**
  ```powershell
  .\scripts\32-Start-MailboxMigrationBatch.ps1 -ConfigPath .\config\MigrationConfig.psd1 -BatchName Wave1 -WhatIf
  .\scripts\32-Start-MailboxMigrationBatch.ps1 -ConfigPath .\config\MigrationConfig.psd1 -BatchName Wave1 -AutoStart
  ```
- **What it does:** validates the endpoint (`Test-MigrationServerAvailability`),
  builds the batch CSV from the user map, and creates the batch. Add
  `-AutoComplete` to finalise each mailbox automatically as it syncs, or omit it
  to control finalisation manually at cutover.
- **What to expect:** initial sync runs in the background; large mailboxes take
  hours. Users keep using the **source** mailbox until finalisation.

### Step 10 — Monitor the mailbox batch (TARGET)
- **Run:**
  ```powershell
  .\scripts\33-Get-MailboxMigrationStatus.ps1 -ConfigPath .\config\MigrationConfig.psd1 -BatchName Wave1
  ```
- **What to expect:** per-user `PercentDone`/`ItemsSynced`/`Error`. Wait for
  `Synced`/`AutoSuspended` before finalising. **Finalisation is the point of no
  return for that mailbox** — the source mailbox is deleted on success.

### Step 11 — SharePoint/OneDrive trust (BOTH)
- **Who / where:** run on **each** tenant (Windows PowerShell 5.1).
- **Run (on each side):**
  ```powershell
  # First capture each tenant's own host URL:
  #   Connect-SPOService -Url <admin-url>; Get-SPOCrossTenantHostUrl
  .\scripts\40-Initialize-SPOCrossTenantTrust.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Side Target -PartnerCrossTenantHostUrl <source-host-url>
  .\scripts\40-Initialize-SPOCrossTenantTrust.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Side Source -PartnerCrossTenantHostUrl <target-host-url>
  ```
- **What it does:** authorises the SPO cross-tenant relationship in both
  directions and prints each tenant's cross-tenant host URL. **Not supported in
  GCC/GCC High/DoD.**

### Step 12 — Move OneDrive (SOURCE)
- **Run:**
  ```powershell
  .\scripts\41-Start-OneDriveMigration.ps1 -ConfigPath .\config\MigrationConfig.psd1 -TargetCrossTenantHostUrl <target-my-host-url> -WhatIf
  .\scripts\41-Start-OneDriveMigration.ps1 -ConfigPath .\config\MigrationConfig.psd1 -TargetCrossTenantHostUrl <target-my-host-url>
  ```
- **What to expect:** one queued move per user; a redirect is left in the source.
  This is a one-time move — no delta pass.

### Step 13 — Move SharePoint sites (SOURCE)
- **Prereq:** create `export\site-map.csv` with `SourceSiteUrl,TargetSiteUrl`, and
  **pre-create the target site collections**.
- **Run:**
  ```powershell
  .\scripts\42-Start-SharePointSiteMigration.ps1 -ConfigPath .\config\MigrationConfig.psd1 -SiteMapPath .\export\site-map.csv -TargetCrossTenantHostUrl <target-root-host-url> -WhatIf
  .\scripts\42-Start-SharePointSiteMigration.ps1 -ConfigPath .\config\MigrationConfig.psd1 -SiteMapPath .\export\site-map.csv -TargetCrossTenantHostUrl <target-root-host-url>
  ```

### Step 14 — Monitor content moves (SOURCE)
- **Run:**
  ```powershell
  .\scripts\43-Get-SPOMigrationStatus.ps1 -ConfigPath .\config\MigrationConfig.psd1 -PartnerCrossTenantHostUrl <target-host-url>
  ```

### Step 15 — Re-create Teams and Groups (TARGET)
- **Run:**
  ```powershell
  .\scripts\50-New-TeamsAndGroups.ps1 -ConfigPath .\config\MigrationConfig.psd1 -WhatIf
  .\scripts\50-New-TeamsAndGroups.ps1 -ConfigPath .\config\MigrationConfig.psd1
  ```
- **What it does:** re-creates Group/Team **shells** and team-enables them. Move
  the associated **document libraries** with step 13.
- **What to expect — important limits:** native tooling does **not** migrate
  Teams **chat/channel conversations** or **meeting URLs**. Channel posts need a
  third-party tool if they must be preserved; meeting links must be recreated by
  users after cutover.

---

## 6. Cutover

1. **Finalise mailboxes.** When step 10 shows mailboxes synced, complete the
   batch (auto via `-AutoComplete`, or `Complete-MigrationBatch`/per-user
   finalisation). After finalisation the source mailbox is gone.
2. **Domain cutover** (a custom domain can live in only one tenant):
   ```powershell
   # SOURCE: find anything still referencing the domain
   .\scripts\60-Invoke-DomainCutover.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Phase Precheck
   # SOURCE: after repointing those objects to *.onmicrosoft.com, remove the domain
   .\scripts\60-Invoke-DomainCutover.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Phase Remove
   # TARGET: add + verify the domain, then update DNS at the registrar
   .\scripts\60-Invoke-DomainCutover.ps1 -ConfigPath .\config\MigrationConfig.psd1 -Phase AddVerify
   ```
3. **DNS at the registrar** (after target verification): MX →
   `<target>.mail.protection.outlook.com`, Autodiscover CNAME →
   `autodiscover.outlook.com`, SPF TXT → `v=spf1 include:spf.protection.outlook.com -all`,
   and the two **DKIM** CNAMEs from the target (`Get-DkimSigningConfig`). Mail
   flow follows DNS — schedule the cutover when low mail volume is expected and
   allow for propagation.

---

## 7. Close-out

### Step 16 — Post-migration validation (TARGET)
- **Run:**
  ```powershell
  .\scripts\99-Test-MigrationCompletion.ps1 -ConfigPath .\config\MigrationConfig.psd1
  ```
- **What it does:** confirms mapped users exist and are licensed, mailboxes are
  real `UserMailbox` recipients (no longer MailUsers), and the domain is verified
  in the target. Writes `export\post-migration-validation.csv`.
- **Go/no-go:** investigate any row where `UserExists`/`MailboxReady` is false.

### Cleanup
- Delete `export\target-initial-passwords.csv` once distributed.
- Archive `logs\` transcripts with the project records.
- Decommission the source scope group, org relationships, and the migration app
  (and its secret) once the migration is signed off.

---

## 8. Rollback and contingency

| Situation | Reality | Action |
|-----------|---------|--------|
| Mailbox **not yet finalised** | Source mailbox still intact | Suspend/remove the migration user; users keep using source. Safe. |
| Mailbox **finalised** | Source mailbox **deleted** — no rollback | Restore from target; to reverse, run the whole process in the opposite direction (see Microsoft's "move back" guidance). |
| OneDrive/SharePoint moved | One-way; redirect left at source | No delta/rollback. Re-moving requires manual content copy. |
| Domain removed from source | Domain free to add to target | Re-adding to source means removing from target + re-verifying — disruptive. |
| Consent / endpoint errors | Trust not established | Re-verify step 2a consent, scope group (step 4), and tenant **GUIDs** in config. |

Because the data moves are irreversible, the real safety mechanism is the
**`-WhatIf` preview + the validation gates at steps 1, 10, 14, and 16**. Do not
finalise mailboxes or remove the domain until you have explicit go decisions.

---

## 9. Guidance for **source-tenant end users**

Share the following with the people being migrated. (An email-ready version is in
the appendix.)

**Before cutover — keep working as normal.**
- Continue using your current email, OneDrive, and Teams. Nothing changes for you
  until the cutover date the project team announces.
- Tidy up: empty large Deleted Items, and remove files you no longer need from
  OneDrive — smaller mailboxes and drives move faster.
- Note that **Teams chat history and channel conversations do not transfer**, and
  **scheduled Teams meeting links will stop working** after the move. Save
  anything you need from chats, and be ready to recreate recurring meetings.

**On/after cutover — a few one-time actions.**
- Sign in with your **new** account (new sign-in address; you will get a
  temporary password to change on first sign-in).
- **Outlook:** restart Outlook; if prompted, create a new profile for the new
  account. Mobile Outlook: remove and re-add the account.
- **OneDrive:** sign out of the OneDrive app and sign back in with the new account
  to re-sync; old "share" links you sent others may need re-sharing.
- **Teams:** sign in with the new account; rejoin/recreate your teams; **recreate
  any meetings you organise** (old links are invalid).
- **What carries over:** email, calendar, contacts, tasks, notes, and your
  OneDrive/SharePoint files.
- **What does not:** Teams chat/channel message history, old meeting links, and
  any mailbox that was on legal/retention hold (the project team handles holds
  separately).

**Who to contact:** route problems to the migration lead / your IT contact, not
to Microsoft support.

---

## 10. Quick reference

**Generated files (under `export/`):** `source-*.csv` inventories,
`user-map.csv` (edit `TargetUpn`), `source-mailboxes-on-hold.csv` (blockers),
`target-initial-passwords.csv` (distribute then delete), `batch-*.csv`,
`site-map.csv` (you create), `readiness-report.csv`,
`domain-removal-blockers.csv`, `post-migration-validation.csv`.

**Common errors:**
- *Endpoint/auth failure on step 6* → source consent (2a) missing or not
  propagated; or wrong tenant GUID in config.
- *"new empty mailbox" instead of migrated content* → user was licensed for
  Exchange **before** the `ExchangeGuid` was stamped (step 8 ordering).
- *Mailbox skipped* → on hold (see `source-mailboxes-on-hold.csv`) or not in the
  scope group (step 4).
- *SPO cmdlets not found* → run from **Windows PowerShell 5.1**.

---

## Appendix — end-user email template

> **Subject: Your email and files are moving to <Target Org> — what you need to do**
>
> Hi <Name>,
>
> As part of joining <Target Org>, your Microsoft 365 account (email, calendar,
> contacts, and OneDrive/SharePoint files) will move to the <Target Org> tenant
> on **<cutover date>**. Here's what to expect.
>
> **Before <cutover date>:** keep working as normal. To help the move go quickly,
> please empty large Deleted Items and remove files you don't need from OneDrive.
> Save anything important from **Teams chats** — chat and channel message history
> does **not** transfer, and existing **Teams meeting links will stop working**.
>
> **On <cutover date>:** we'll move your data. You may notice email is briefly
> delayed while DNS updates.
>
> **After the move — a few one-time steps:**
> 1. Sign in with your new address **<new UPN>** using the temporary password
>    we'll send separately (you'll be asked to change it).
> 2. Restart Outlook (create a new profile if prompted); on mobile, remove and
>    re-add the account.
> 3. Sign out/in of the OneDrive app to re-sync your files.
> 4. Sign in to Teams, rejoin your teams, and **recreate any meetings you
>    organise**.
>
> Your email, calendar, contacts, and files come with you. If anything looks
> wrong, contact **<IT contact / migration lead>** — not Microsoft.
>
> Thanks,
> <Migration team>
