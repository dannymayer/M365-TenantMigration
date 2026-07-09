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
- **What it does:** creates the migration **endpoint** and the **inbound**
  organization relationship on the target. The endpoint must be built **exactly**
  as Microsoft documents it (script 30 now does):
  - `RemoteServer` = `outlook.office.com`
  - `RemoteTenant` = the **source tenant's `.onmicrosoft.com` initial domain**
    (e.g. `contoso.onmicrosoft.com`) — **not** the tenant GUID.
  - `Credentials` = PSCredential of AppId (username) + client secret.
  - **`-ApplicationId <AppId>` passed explicitly.**
- **⚠ The endpoint failure that cost *days* on a real run — read this.** If the
  endpoint is created **without `-ApplicationId`**, `Get-MigrationEndpoint` shows a
  **blank `ApplicationId`**, the endpoint has no identity to run the OAuth flow, and
  **every** move — plus `Test-MigrationServerAvailability` — fails with *"The
  connection to the server 'outlook.office.com' could not be completed … mrsproxy.svc
  is unavailable … ServerTooBusy."* It masquerades as a trust/consent/secret problem
  but is **none of those**. `-Credentials` alone is **not** sufficient; the AppId must
  also be passed via `-ApplicationId`. **Always verify right after creating it:**
  ```powershell
  Get-MigrationEndpoint -Identity <name> | fl Identity,RemoteServer,RemoteTenant,ApplicationId
  ```
  `ApplicationId` **must** be populated and equal `MailboxMigration.AppId`. If it is
  blank, the endpoint is broken — **remove and recreate** it. `Set-MigrationEndpoint`
  **cannot** repair a blank ApplicationId (it validates before saving, so it just
  re-fails); delete with `Remove-MigrationEndpoint` and recreate. You can prove the
  *app* itself is fine independently of the endpoint by acquiring a token directly:
  ```powershell
  $body=@{client_id='<AppId>';scope='https://outlook.office.com/.default';grant_type='client_credentials';client_secret='<secret>'}
  Invoke-RestMethod -Method Post -Body $body -Uri "https://login.microsoftonline.com/<SOURCE_TENANT_ID>/oauth2/v2.0/token"
  ```
  A token here **with** `roles: Mailbox.Migration` proves consent + secret + app are
  correct — so a failing endpoint is a *config* problem (usually the missing
  `-ApplicationId`), not the credential.
- **Never transform the secret — pass `$app.ClientSecret` (a `securestring`) straight
  into `-ApplicationSecret`.** In particular **do not run `ConvertFrom-SecureString`**
  on it: that returns a **DPAPI-encrypted blob** (hundreds of characters), and feeding
  it as the secret produces the *same* generic "connection could not be completed"
  error. Sanity check — a real client secret is **~40 characters**; if
  `[System.Net.NetworkCredential]::new('',$app.ClientSecret).Password.Length` is in
  the hundreds, you grabbed the wrong value. (Re-typing via `Read-Host -AsSecureString`
  invites a one-character typo with the identical symptom — prefer in-session
  `$app.ClientSecret`.)
- **Other causes, once the endpoint config above is correct:** a create/verify failure
  then usually means **source consent (step 2a) has not been granted/propagated**
  (confirm the source service principal exists — §11), or occasionally a brand-new
  secret needs a few minutes. Adding **`-SkipVerification`** lets you create the
  endpoint before consent lands, but you **must** then confirm `ApplicationId` is
  populated yourself and validate with a real 1-user test batch (the connectivity
  probe alone is not proof — see step 9).
- **WAM auth-broker crash in VS Code / Windows Terminal:** the scripts connect via
  the module's `Connect-MigrationExchange`, which sets **`-DisableWAM $true`** to
  avoid a known `RuntimeBroker` `NullReferenceException` in embedded terminals. If
  you ever call `Connect-ExchangeOnline` **by hand** and hit that crash, add
  `-DisableWAM $true` (or run from a standalone PowerShell console).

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
- **`ExternalEmailAddress` points at the SOURCE routing domain.** The target
  MailUser's external address must be `alias@<source>.onmicrosoft.com` (an address
  external to the *target* org that routes to the still-live source mailbox during
  migration) — **not** the target's own `TargetDeliveryDomain`. Using the target
  routing domain causes a proxy-address conflict (`SMTP:… is already being used`).
- **Only stamp addresses in TARGET-accepted domains — the source vanity domain
  must wait for cutover.** The source mailbox's proxies include its vanity domain
  (e.g. `SMTP:user@contoso.com`, and often a `SIP:user@contoso.com`). That domain
  still belongs to the *source* tenant until cutover, so it is **not** an accepted
  domain in the target. If you copy the source proxy list verbatim onto the target
  MailUser, the object tolerates it (only a warning), but **the mailbox move then
  fails with `NotAcceptedDomainException: You can't use the domain <vanity> because
  it's not an accepted domain for your organization.`** Script 31 now fetches
  `Get-AcceptedDomain` and stamps **only** the target-accepted primary
  (`SMTP:<TargetUpn>`) plus source proxies whose domain is accepted, plus the
  `X500:` LegacyExchangeDN — **every** vanity-domain address (SMTP *and* SIP) is
  dropped and re-added later at cutover. If you build MailUsers by hand, do the same
  filtering. Verify before the batch:
  ```powershell
  Get-MailUser <TargetUpn> | fl PrimarySmtpAddress,@{n='Proxies';e={$_.EmailAddresses -join ';'}}
  ```
  The primary must be `@<target>.onmicrosoft.com` and there must be **no**
  `steinbrenner`-style vanity-domain SMTP/SIP proxy.
- **One person owns target-object staging — coordinate, do not churn.** On a real
  run, two admins independently deleted and re-created these MailUsers, which
  produced days of `MigrationRecipientNotFoundException` (the migration target
  vanished mid-sync) and hundreds of soft-deleted objects. **Freeze target-object
  edits/deletes for the wave**, and note that **licenses do not follow a re-created
  object** — if you delete and re-stage a MailUser, its Exchange + Cross-Tenant
  migration licenses must be **re-assigned** to the new object. Also: some
  `#EXT#` guests in the parent tenant are *legitimate collaborators*, not migration
  artifacts — never bulk-delete guests; restore any innocent ones with
  `Restore-MgDirectoryDeletedItem`.
- **B2B guests are handled automatically.** If the migrating users already exist
  in the target as **B2B guests**, Exchange represents each as a **MailContact**,
  which blocks `New-MailUser` for the same alias. The script detects the
  MailContact, removes it **and** the corresponding Entra ID guest (soft-delete →
  purge from the recycle bin so the address/UPN is released), then creates the
  MailUser. This is why the script waits ~40 s per converted guest.
- **MailUser creation is a single atomic `New-MailUser`.** Do **not** pre-create
  the Entra ID user with `New-MgUser` and then link it — Exchange's linking path
  fails with a persistent *"A server side error has occurred"* when an Entra ID
  user already exists at that UPN. The script creates both objects in one call and
  retries transient errors. (`Enable-MailUser` does not exist in Exchange Online —
  it is on-premises only.)
- **ACTION after this step:** assign each migrating user an **Exchange Online**
  license **and** a **Cross-Tenant User Data Migration** license in the target.
  Order matters: license *after* the GUID is stamped.
  - The **Cross-Tenant User Data Migration** add-on is a **hard requirement** — the
    move fails with `CrossTenantMigrationWithoutLicensePermanentException` if it is
    missing on both the source and target user. It can be assigned on **either**
    side. Verify it is present *before* step 9, or the batch stalls at finalisation.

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
- **The endpoint pre-check is intentionally non-fatal on *transient* faults.**
  `Test-MigrationServerAvailability` is a **one-shot** probe: it reports
  `Result=Failed` on any transient blip (e.g. `ServerTooBusy` while the
  cross-tenant trust is still propagating). The batch engine, by contrast,
  **retries transient MRSProxy faults automatically for hours.** So the script
  warns and proceeds on a transient result, and only hard-stops on a *permanent*
  error (access denied, bad endpoint). Do not gate go/no-go on this one-shot test.
  - **But do not wave away a *persistent* failure for days.** If the probe keeps
    returning `ServerTooBusy`/`mrsproxy.svc unavailable`, first confirm it is not a
    real endpoint defect: `Get-MigrationEndpoint … | fl ApplicationId` must be
    populated (a blank ApplicationId fails **forever**, not transiently — see step 6).
    The definitive test is a **real 1-user test batch**, not the synthetic probe:
    ```powershell
    Set-Content .\config\test.csv "EmailAddress`n<a-target-mailuser-upn>" -Encoding utf8NoBOM
    New-MigrationBatch -Name TestOne -SourceEndpoint <endpoint> -TargetDeliveryDomain <target-initialdomain> `
        -CSVData ([System.IO.File]::ReadAllBytes((Resolve-Path .\config\test.csv).ProviderPath)) -AutoStart
    ```
    Use the **target** address in the CSV. If the test mailbox moves past the initial
    ~10% and `SyncedItemCount` climbs, the endpoint is genuinely healthy.
- **CSV path is resolved to an absolute path** before the batch reads it. Earlier
  versions failed with *"Could not find a part of the path …\export\batch-*.csv"*
  because `[System.IO.File]::ReadAllBytes` resolves relative paths against .NET's
  working directory (the user profile), not PowerShell's location. If you adapt
  other scripts to read files with .NET APIs, use `Resolve-Path … .ProviderPath`.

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
| Batch stuck `Syncing`, 0 items, transient `mrsproxy.svc` error | Trust config correct but MRS can't open the data channel | Work the **Troubleshooting playbook** (§11). If config, consent, secret, and a hand-built endpoint all check out, it is a **Microsoft backend issue** — open a **Sev A** support case and leave the batch parked; it resumes when Microsoft clears it. |
| Scripts broken / blocked mid-migration | Automation cannot proceed | Fall back to the **manual procedure** (§12) — the same native cmdlets the scripts wrap, run by hand. |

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
- *Endpoint/auth failure on step 6, or batch/`Test-MigrationServerAvailability`
  reporting "connection to outlook.office.com could not be completed / mrsproxy.svc
  unavailable / ServerTooBusy"* → **check the endpoint's `ApplicationId` first**
  (`Get-MigrationEndpoint … | fl ApplicationId`). **Blank = endpoint built without
  `-ApplicationId`** — the #1 cause; remove and recreate it (step 6). Other causes,
  once ApplicationId is populated: source consent (2a) missing/not propagated; a
  **DPAPI-blob secret** (never `ConvertFrom-SecureString`) or a mistyped secret;
  `RemoteTenant` set to the GUID instead of the source `.onmicrosoft.com` domain;
  or wrong tenant GUID in config. A **freshly minted secret** may need a few minutes,
  but that is rare next to the blank-ApplicationId cause.
- *`NotAcceptedDomainException: You can't use the domain <vanity> …` (step 9 / move)*
  → the target MailUser carries a **source vanity-domain** proxy (SMTP **or** SIP)
  that isn't accepted in the target yet. Re-run step 8 (script 31 filters to
  target-accepted domains) or strip the vanity addresses by hand; they return at
  cutover.
- *`MigrationRecipientNotFoundException: A recipient wasn't found for …`* → the target
  MailUser is missing or **soft-deleted** (often from target-object churn). Confirm
  with `Get-MailUser … -SoftDeletedMailUser`; re-stage via step 8, and freeze
  target-object edits for the wave. Also ensure the batch CSV uses the **target**
  address, not the source address.
- *Move stuck at ~10% / 0 items, log loops on "Failed to convert property tag … Can't
  resolve all property tags to property definitions / Unresolvable property tag", then
  "Job is quarantined"* → a corrupt/orphaned **named property in a source mailbox
  shard** (see §11a). Not a quota issue — confirm with `Test-MailboxExtendedProperty.ps1`.
  A fresh move request clears *transient* corruption; a *deterministic* one quarantines
  and needs a **Microsoft support** case.
- *Need to clear a stale `MailboxMoveRemoteHostName` on the source* → **`Set-Mailbox
  -AttributesToClear` is on-premises only — it does not exist in Exchange Online.**
  Release a stuck source move by removing the migration user/batch on the **target**;
  the source attributes clear on their own. `MailboxMoveStatus: None` means the mailbox
  is not locked and a fresh move can start even if `RemoteHostName` residue lingers.
- *"A server side error has occurred" from `New-MailUser` (step 8)* → do not
  pre-create the Entra ID user; the script creates the MailUser atomically. A
  lingering Entra ID user at that UPN blocks the linking path — the script
  soft-deletes/purges stale objects first.
- *`SMTP:… is already being used` (step 8)* → `ExternalEmailAddress` was set to the
  **target** routing domain; it must be the **source** `.onmicrosoft.com` domain.
- *B2B guest / MailContact blocks MailUser (step 8)* → handled automatically; the
  script removes the MailContact + Entra guest and waits for the address to release.
- *`Test-MigrationServerAvailability` / batch move: `mrsproxy.svc` "unavailable /
  ServerTooBusy" (transient)* → cross-tenant trust still propagating (can take
  hours). The batch retries automatically; the one-shot test does not. If it
  persists after config is fully verified, see §11 (it points to a Microsoft
  backend issue).
- *`Test-MigrationServerAvailability` "not recognized"* → the console is not
  connected to Exchange Online; connect via `Connect-MigrationExchange` (or
  `Connect-ExchangeOnline -DisableWAM $true`).
- *`RuntimeBroker` `NullReferenceException` on connect* → WAM broker crash in an
  embedded terminal; use `-DisableWAM $true` (the module already does).
- *`CrossTenantMigrationWithoutLicensePermanentException`* → the Cross-Tenant User
  Data Migration license is missing on both source and target user; assign it on
  either side.
- *"Could not find a part of the path …\export\batch-*.csv"* → relative path read by
  a .NET API; resolved to an absolute path in step 9 (`Resolve-Path .ProviderPath`).
- *"new empty mailbox" instead of migrated content* → user was licensed for
  Exchange **before** the `ExchangeGuid` was stamped (step 8 ordering).
- *Mailbox skipped* → on hold (see `source-mailboxes-on-hold.csv`) or not in the
  scope group (step 4).
- *SPO cmdlets not found* → run from **Windows PowerShell 5.1**.

---

## 11. Troubleshooting playbook — mailbox batch fails to sync

If a mailbox batch sits in `Syncing` with **0 items** and every mailbox reports a
transient `mrsproxy.svc` fault (*"The HTTP service located at
https://outlook.office.com/EWS/mrsproxy.svc is unavailable … ServerTooBusy"*), work
this ladder **in order**. Each rung either fixes it or eliminates a cause, so that
if you reach the bottom you can escalate to Microsoft with proof rather than guesses.

1. **Is the endpoint's `ApplicationId` populated? (most common real cause.)**
   ```powershell
   Get-MigrationEndpoint -Identity <name> | fl Identity,RemoteServer,RemoteTenant,ApplicationId
   ```
   If `ApplicationId` is **blank**, the endpoint was created without `-ApplicationId`
   and can never authenticate — this produces the exact `ServerTooBusy`/`mrsproxy.svc`
   symptom **permanently** (not transiently). `Remove-MigrationEndpoint` and recreate
   it with `-ApplicationId <AppId>` and `-RemoteTenant <source-initialdomain>`
   (step 6). `Set-MigrationEndpoint` can't fix a blank ApplicationId — it validates
   before saving and just re-fails. **Prove the app itself works** (isolating the
   endpoint from the credential) with a direct client-credentials token request
   against the source tenant authority (see step 6); a token carrying
   `roles: Mailbox.Migration` means the app/consent/secret are fine and the endpoint
   config is the problem.

2. **Is it just propagation?** A newly built trust (org relationships + consent +
   endpoint) can take **hours** (Microsoft documents up to 24–48 h) to become
   effective in the MRS backend. The batch retries transients on its own — leave it
   in `Syncing` and check `33-Get-MailboxMigrationStatus.ps1` periodically. Do **not**
   delete/recreate the batch each time; that resets its retry progress.

3. **Verify the SOURCE organization relationship** (source EXO):
   ```powershell
   Get-OrganizationRelationship | fl Name,Enabled,MailboxMoveEnabled,MailboxMoveCapability,OAuthApplicationId,MailboxMovePublishedScopes,DomainNames
   ```
   Expect `MailboxMoveCapability = RemoteOutbound`, `Enabled = True`,
   `OAuthApplicationId` = the migration AppId, `DomainNames` = the **target** tenant
   GUID, and `MailboxMovePublishedScopes` = the scope group. Also confirm the
   **TARGET** relationship exists (`MailboxMoveCapability = Inbound`, `Enabled = True`,
   `DomainNames` = the **source** tenant GUID) — it is easy to miss if the step-6 run
   errored partway.

4. **Verify the scope group actually contains the mailboxes** (source EXO):
   ```powershell
   Get-DistributionGroupMember CrossTenantMailboxMigration_Allowed | ft PrimarySmtpAddress
   ```

5. **Verify SOURCE admin consent created the service principal, with the right role**
   (source Graph):
   ```powershell
   Connect-MgGraph -TenantId <SOURCE_TENANT_ID> -Scopes 'Application.Read.All','Directory.Read.All'
   $sp = Get-MgServicePrincipal -Filter "appId eq '<AppId>'"
   $sp | ft DisplayName,Id,AppId
   Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id | ft ResourceDisplayName,AppRoleId
   ```
   You must see the SP **and** an app-role assignment to **Office 365 Exchange
   Online**. Confirm the assigned `AppRoleId` really is `Mailbox.Migration`:
   `$exo = Get-MgServicePrincipal -Filter "appId eq '00000002-0000-0ff1-ce00-000000000000'"; $exo.AppRoles | ? Id -eq '<AppRoleId>' | fl Value`.
   No SP = consent never landed on this AppId → have the source admin re-open the
   consent URL from step 2.

6. **Verify the secret works — test it directly, don't guess.** The fastest,
   unambiguous check is a client-credentials token request against the **source**
   authority (see step 6's snippet). A returned token with `roles: Mailbox.Migration`
   proves the secret + consent + app are all good — so the fault is the *endpoint*
   (rung 1), not the credential. If the token request itself fails with
   `invalid_client`/`AADSTS7000215`, the secret is wrong (often a `ConvertFrom-SecureString`
   DPAPI blob — re-mint with `05-New-MigrationApp.ps1 -PassThru` and pass
   `$app.ClientSecret` straight through, no conversion).

7. **Rule out source EWS/app blocks** (source EXO):
   ```powershell
   Get-OrganizationConfig | fl EwsEnabled,EwsApplicationAccessPolicy,EwsAllowList,EwsBlockList
   ```
   Blank = defaults (EWS open, no allow/block list) = not blocking. If
   `EwsApplicationAccessPolicy = EnforceAllowList` and the app is absent, or
   `EwsEnabled = $false`, that blocks MRSProxy — fix it.

8. **Check the SOURCE Service Principal sign-in logs** (Entra → Monitoring →
   Sign-in logs → **Service principal sign-ins**, filter by AppId). A **Success**
   entry for the app against resource *Office 365 Exchange Online* proves the auth
   chain works and the failure is downstream (MRSProxy). No entries at all suggests
   MRS isn't even reaching auth. Capture the **Request ID** and **Correlation ID** —
   they are gold for a support case.

9. **Prove it is not the config/tooling — hand-build an endpoint** (target EXO). Note
   the **`-ApplicationId`** and the **source `.onmicrosoft.com` domain** for
   `-RemoteTenant` — the two things whose omission caused this symptom on a real run:
   ```powershell
   $cred = New-Object System.Management.Automation.PSCredential('<AppId>', (Read-Host -AsSecureString 'secret'))
   New-MigrationEndpoint -Name ManualProbe -RemoteServer outlook.office.com `
       -RemoteTenant <source-initialdomain> -Credentials $cred -ExchangeRemoteMove:$true `
       -ApplicationId <AppId>
   Get-MigrationEndpoint ManualProbe | fl ApplicationId   # MUST be populated
   Test-MigrationServerAvailability -Endpoint ManualProbe -TestMailbox <a-target-mailuser-upn>
   Remove-MigrationEndpoint ManualProbe -Confirm:$false   # cleanup
   ```
   If a spec-exact, hand-built endpoint (ApplicationId populated) fails **identically**,
   the scripts are exonerated — the problem is the backend/trust, not this repo.

10. **Check Service Health** (M365 admin center → Health → Service health, filter to
    Exchange Online) for an active migration/MRSProxy incident — it may carry an ETA.

11. **Escalate — Microsoft Sev A.** If rungs 1–10 all check out and it still fails,
    it is a **Microsoft-side backend issue** you cannot fix from either tenant. Open
    a **Severity A** case. Include: both tenant GUIDs, AppId, the `ServerTooBusy` /
    `mrsproxy.svc` error text, the successful SP sign-in **Request/Correlation IDs**,
    and that a **hand-built endpoint (ApplicationId populated) fails identically**
    (config/tooling ruled out). Leave the batch parked in `Syncing`; it resumes
    automatically once MS clears it. No cutover has occurred, so source mailboxes stay
    fully live — this is a staging delay, not an outage.

---

## 11a. Troubleshooting — a mailbox syncs partway then stalls/quarantines

Distinct from the whole-batch `mrsproxy.svc` failure above: here **most** mailboxes
migrate fine but **one or a few** stall at ~10% with **0 items**, no error, then
eventually log `Job is quarantined`. Pull the move log — this is where the real
reason lives:
```powershell
$s = Get-MigrationUserStatistics -Identity <TargetUpn> -IncludeReport
$s | fl Status,StatusDetail,PercentageComplete,SyncedItemCount,BytesTransferred,LastSuccessfulSyncTime
$s.Report.Entries  | Select -Last 30 | fl CreationTime,Type,Message
$s.Report.Failures | Select -Last 5  | fl DateTime,FailureType,Message
```

1. **Queued vs stuck.** Run the status twice ~20 min apart. If `BytesTransferred`
   climbs, it is just slow/large or queued behind the endpoint's concurrency cap
   (~10 concurrent) — leave it. Frozen bytes + old `LastSuccessfulSyncTime` = stuck.

2. **Loop on `Failed to convert property tag … Unresolvable property tag` during
   "Content from the Shard mailbox … will be merged", cycling
   `ResumeRequestAfterWorkitemTransientException`.** This is a corrupt/orphaned
   **named property** in a source mailbox shard. **It is not a quota problem** —
   confirm with the CSS-Exchange
   [`Test-MailboxExtendedProperty.ps1`](https://microsoft.github.io/CSS-Exchange/M365/Test-MailboxExtendedProperty/)
   against the source mailbox (a mailbox well under quota still hits this).

3. **Try a fresh move request** — remove the migration user and re-add it in a new
   batch. This rebuilds the move from scratch and clears a *transient* corrupt
   sync-state (it recovered the worst-stuck mailbox on a real run):
   ```powershell
   Get-MigrationUser -Identity <TargetUpn> | Remove-MigrationUser -Confirm:$false
   # …re-add via a fresh New-MigrationBatch (target address in the CSV), -AutoStart
   ```

4. **If it re-stalls and logs `Job is quarantined`, stop resetting.** MRS has parked
   a deterministically-failing move; more resets just re-quarantine. There is **no
   tenant-admin way to skip the bad property** (cross-tenant batch moves don't expose
   the `MoveOptions` skip switches a regular `New-MoveRequest` has). Export the report
   and open a **Microsoft support case** — they can repair the corrupt named-property
   definition in the source shard:
   ```powershell
   Get-MigrationUserStatistics -Identity <TargetUpn> -IncludeReport -DiagnosticInfo 'showtimeslots,verbose' |
       Export-Clixml .\logs\<user>-movereport.xml
   ```
   Don't let a few such stragglers hold up the healthy mailboxes — they keep
   incremental-syncing at 95% until cutover, and the stuck ones can complete in a
   later pass once Microsoft clears the corruption.

---

## 11b. Abandoning a quarantined user and provisioning a fresh mailbox

When you can't wait for the Microsoft case in §11a and just need the user working in
Outlook, abandon the native move and let their **existing licence** build a fresh,
empty target mailbox. Import their history from PST afterwards.

**Symptom:** the user can't sign into Outlook while others can. The target object is a
**MailUser with a licence but no mailbox** — the source `ExchangeGuid` stamped by
script 31 holds provisioning back waiting for a move that will never finish:
```powershell
Get-User    <TargetUpn> | fl RecipientTypeDetails,PreviousRecipientTypeDetails   # MailUser / None
Get-Mailbox <TargetUpn> -ErrorAction SilentlyContinue                            # nothing = no mailbox
Get-MailUser <TargetUpn> | fl ExchangeGuid,ArchiveGuid,ExternalEmailAddress      # non-zero ExchangeGuid = the block
Get-MgUserLicenseDetail -UserId <TargetUpn>                                       # confirm an Exchange SKU is present
```

**Scripted:** `34-Reset-TargetMailUser.ps1 -Identity <TargetUpn>` (run `-WhatIf` first)
does the whole toggle safely. Or by hand, in this order:
```powershell
# 1. RESCUE FIRST - export the SOURCE mailbox to PST before touching anything (see below).
# 2. Remove the Exchange licence SKU (forces a clean re-provision on re-add)
Set-MgUserLicense -UserId <TargetUpn> -RemoveLicenses @('<ExchangeSkuId>') -AddLicenses @()
# 3. Clear the stamped GUID(s)
Set-MailUser <TargetUpn> -ExchangeGuid ([Guid]::Empty)      # and -ArchiveGuid ([Guid]::Empty) if stamped
# 4. UsageLocation is required before Exchange will provision
Update-MgUser -UserId <TargetUpn> -UsageLocation US
# 5. Re-add the licence -> a fresh mailbox provisions in minutes to ~1 hour
Set-MgUserLicense -UserId <TargetUpn> -AddLicenses @(@{SkuId='<ExchangeSkuId>'}) -RemoveLicenses @()
Get-Mailbox <TargetUpn> -ErrorAction SilentlyContinue       # re-run until it returns
# 6. Stamp the primary (EXO Set-Mailbox has NO -PrimarySmtpAddress; use -WindowsEmailAddress)
Set-Mailbox <TargetUpn> -WindowsEmailAddress <TargetUpn>
```

**Gotchas this encodes:**

- **`Disable-MailUser` is on-premises only** — it does not exist in Exchange Online, so
  you cannot use it to demote the MailUser. Clearing the `ExchangeGuid` is the cloud path.
- **The licence toggle (steps 2 + 5) is deliberate.** Clearing the GUID while the licence
  stays attached does not reliably re-trigger provisioning; removing then re-adding forces
  a clean evaluation. Do not stop after removing — leaving only the
  `CROSS_TENANT_USER_DATA_MIGRATION_COMMERCIAL` SKU grants **no** mailbox, so nothing builds.
- If Outlook still walls after the mailbox exists, confirm `AccountEnabled` is `True`
  (`Get-MgUser -UserId <TargetUpn> -Property AccountEnabled`).

**IRREVERSIBLE + data safety:** clearing the `ExchangeGuid` ends any chance of the native
move ever completing for this user. It only touches the **target**; the **source** mailbox
is untouched and is the **only** copy of their history. The unlicensed source is on a
~30-day-from-lapse purge clock (no holds on these mailboxes), so **export the source mailbox
to PST first** — a temporary/trial licence on that one source mailbox + an Outlook *Export
to a .pst*, or Purview eDiscovery export if the source still has eDiscovery-capable licensing.
Reload it after provisioning via Outlook drag-and-drop or **Purview → Import PST**
(`New-MailboxImportRequest` does **not** exist in Exchange Online).

---

## 12. Manual fallback — completing the migration by hand

If the scripts are blocked (module/tooling breakage, environment issues, or you
simply need to bypass them), the whole migration can be driven with the **native
cmdlets the scripts wrap**. Nothing here needs this repo. The **golden rules and the
irreversibility of finalisation/domain removal still apply** — and the licensing and
ordering requirements are unchanged.

**Substitute your own values:** `<AppId>`, `<SOURCE_TENANT_ID>`,
`<TARGET_TENANT_ID>`, `<source-initialdomain>` (e.g. `contoso.onmicrosoft.com`),
`<target-initialdomain>`, target admin UPN, and per-user `alias` / `SourceUpn` /
`TargetUpn` / `ExchangeGuid` / `LegacyExchangeDN`.

### A. Connect (both tenants, as needed)
```powershell
# Exchange Online (use -DisableWAM in VS Code / Windows Terminal to dodge the WAM crash)
Connect-ExchangeOnline -UserPrincipalName <admin-upn> -DisableWAM $true -ShowBanner:$false
# Graph (for user objects / consent checks)
Connect-MgGraph -TenantId <TENANT_ID> -Scopes 'Directory.ReadWrite.All','Application.ReadWrite.All'
```

### B. Migration app + consent (portal is simplest)
1. **Target tenant → Entra → App registrations → New registration.** Multi-tenant
   (*Accounts in any organizational directory*), Redirect URI **Web** =
   `https://office.com`. Copy the **Application (client) ID**.
2. **API permissions → Add → APIs my organization uses →** *Office 365 Exchange
   Online* → **Application permissions** → **Mailbox.Migration** → Add → **Grant
   admin consent** (target).
3. **Certificates & secrets → New client secret.** Copy the value now (once).
4. **Source admin** opens and Accepts:
   `https://login.microsoftonline.com/<source-initialdomain>/adminconsent?client_id=<AppId>&redirect_uri=https://office.com`

### C. Organization relationships
```powershell
# TARGET side (inbound)
New-OrganizationRelationship -Name "SourceToTarget" -DomainNames <SOURCE_TENANT_ID> `
    -MailboxMoveEnabled $true -MailboxMoveCapability Inbound -Enabled $true

# SOURCE side (remote outbound) — after consent + scope group exist
New-DistributionGroup -Name "CrossTenantMailboxMigration_Allowed" -Type Security `
    -PrimarySmtpAddress xt-migration-allowed@<source-initialdomain>
Add-DistributionGroupMember -Identity "CrossTenantMailboxMigration_Allowed" -Member <SourceUpn>   # repeat per user
New-OrganizationRelationship -Name "TargetFromSource" -DomainNames <TARGET_TENANT_ID> `
    -MailboxMoveEnabled $true -MailboxMoveCapability RemoteOutbound -Enabled $true `
    -OAuthApplicationId <AppId> -MailboxMovePublishedScopes "CrossTenantMailboxMigration_Allowed"
```

### D. Migration endpoint (TARGET)
```powershell
$cred = New-Object System.Management.Automation.PSCredential('<AppId>', (Read-Host -AsSecureString 'secret'))
New-MigrationEndpoint -Name "CrossTenantEndpoint" -RemoteServer outlook.office.com `
    -RemoteTenant <source-initialdomain> -Credentials $cred -ExchangeRemoteMove:$true `
    -ApplicationId <AppId>
# -ApplicationId is REQUIRED (not just -Credentials) and -RemoteTenant is the source
# .onmicrosoft.com DOMAIN, not the GUID. Then verify the app actually bound:
Get-MigrationEndpoint CrossTenantEndpoint | fl ApplicationId    # must NOT be blank
# A blank ApplicationId => every move fails "mrsproxy.svc unavailable / ServerTooBusy".
# Add -SkipVerification only to create before source consent lands; still verify ApplicationId.
```

### E. Pre-stage each target MailUser (TARGET)
Get `ExchangeGuid`, `ArchiveGuid`, `LegacyExchangeDN`, and proxy addresses from the
source (`Get-Mailbox <SourceUpn> | fl ExchangeGuid,ArchiveGuid,LegacyExchangeDN,EmailAddresses`).
```powershell
# If the user is already a B2B guest, remove the MailContact + Entra guest first so the alias frees up:
#   Get-MailContact -Identity <alias> ; Remove-MailContact <id> -Confirm:$false
#   (then Remove-MgUser on the guest, wait, Remove-MgDirectoryDeletedItem to purge)

$pw = ConvertTo-SecureString (New-Guid).Guid -AsPlainText -Force   # throwaway; MailUser has no mailbox
New-MailUser -Name <alias> -MicrosoftOnlineServicesID <TargetUpn> `
    -ExternalEmailAddress "<alias>@<source-initialdomain>" `   # SOURCE routing domain, not target
    -PrimarySmtpAddress <TargetUpn> -Password $pw

Set-MailUser -Identity <TargetUpn> -ExchangeGuid <source ExchangeGuid> `
    -ExternalEmailAddress "<alias>@<source-initialdomain>" `
    -EmailAddresses @("SMTP:<TargetUpn>", "X500:<source LegacyExchangeDN>")
# IMPORTANT: primary must be a TARGET-accepted domain (SMTP:<TargetUpn>). Do NOT stamp
# the source VANITY domain here (e.g. SMTP:/SIP:user@contoso.com) — it isn't an accepted
# domain in the target yet, so the move fails with NotAcceptedDomainException. Keep only
# the X500 and any source proxies whose domain IS target-accepted; add the vanity
# addresses at cutover once the domain moves over.
# If the source mailbox has an archive:
#   Set-MailUser -Identity <TargetUpn> -ArchiveGuid <source ArchiveGuid>
```
**Then** assign each user an **Exchange Online** license **and** a **Cross-Tenant
User Data Migration** license (either tenant) — *after* the GUID is stamped.

### F. Start + monitor + finalise the batch (TARGET)
```powershell
# CSV with one column 'EmailAddress' listing each target UPN:
"EmailAddress","<TargetUpn1>","<TargetUpn2>" | Set-Content .\batch.csv   # (one per line)

New-MigrationBatch -Name Wave1 -SourceEndpoint "CrossTenantEndpoint" `
    -CSVData ([System.IO.File]::ReadAllBytes((Resolve-Path .\batch.csv).ProviderPath)) `
    -TargetDeliveryDomain <target-initialdomain> -AutoStart
# (omit -AutoComplete so you finalise manually at cutover)

Get-MigrationUser -BatchId Wave1 | ft Identity,Status,SkippedItemCount
Get-MigrationUserStatistics <TargetUpn> | fl Status,PercentageComplete,*Error*

# When synced and you are ready to cut over (IRREVERSIBLE — source mailbox is deleted):
Complete-MigrationBatch -Identity Wave1
```
A transient `mrsproxy.svc` / `ServerTooBusy` fault here is the same one covered in
§11 — let the batch retry; work the ladder if it persists.

### G. OneDrive / SharePoint, Teams, domain (by hand)
- **SPO trust + moves** (Windows PowerShell 5.1): `Connect-SPOService`,
  `Get-SPOCrossTenantHostUrl`, `Set-SPOCrossTenantRelationship`, then
  `Start-SPOUserAndContentMove` (OneDrive) / `Start-SPOSiteContentMove` (sites);
  monitor with `Get-SPOUserAndContentMoveState` / `Get-SPOSiteContentMoveState`.
- **Teams/Groups**: recreate Group/Team shells (`New-MgGroup` + `New-Team`); move
  document libraries as SharePoint content. Chat/channel history and meeting URLs do
  not migrate.
- **Domain cutover**: SOURCE `Remove-MsolDomain`/portal after repointing objects to
  `*.onmicrosoft.com`; TARGET add + verify the domain (Entra portal), then update
  **MX / Autodiscover / SPF / DKIM** at the registrar (DKIM CNAMEs from
  `Get-DkimSigningConfig` in the target).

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
