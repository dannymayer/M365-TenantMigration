# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What This Repo Does

PowerShell toolkit for migrating small Microsoft 365 tenants (<10 users) into a larger parent-organization tenant using Microsoft's native cross-tenant capabilities. Covers Exchange Online mailboxes, OneDrive/SharePoint content, user provisioning, Teams/Groups recreation, and custom domain cutover.

## Commands

**Install prerequisites (run once):**
```powershell
.\scripts\00-Install-Prerequisites.ps1 -Verbose
```

**Run tests:**
```powershell
Invoke-Pester -Path .\tests -Output Detailed
```

**Run a single test file:**
```powershell
Invoke-Pester -Path .\tests\M365Migration.Common.Tests.ps1 -Output Detailed
```

**Lint scripts:**
```powershell
Invoke-ScriptAnalyzer -Path .\scripts -Recurse -Settings .\PSScriptAnalyzerSettings.psd1
Invoke-ScriptAnalyzer -Path .\modules -Recurse -Settings .\PSScriptAnalyzerSettings.psd1
```

**Preview a migration script without making changes:**
```powershell
.\scripts\<script>.ps1 -WhatIf
```

## Architecture

### Module + Scripts Pattern

All 17 scripts import `.\modules\M365Migration.Common.psm1` at startup. The module provides the only shared state (config, logging, connections); scripts do not share state with each other.

**Module exports:**
- `Import-MigrationConfig` / `Set-MigrationConfigValue` — loads `MigrationConfig.psd1`; write-back preserves comments
- `Initialize-MigrationLog` — creates timestamped log + transcript in `logs/`
- `Write-MigrationLog` — leveled (Info/Warning/Error/Success) output to host + file
- `Connect-MigrationGraph` / `Connect-MigrationExchange` / `Connect-MigrationSPO` — tenant connections

### Script Execution Phases

Scripts are numbered to enforce run order:

| Range | Phase | Purpose |
|-------|-------|---------|
| 00–10 | Prep | Prerequisites, readiness checks, app registration, inventory export |
| 20–31 | Build Trust | Scope group, user provisioning, mailbox trust/mail-user setup |
| 32–50 | Move Data | Mailbox batches, SPO trust, OneDrive/SharePoint moves, Teams/Groups |
| 60 | Cutover | Domain removal, verification, cutover (three sub-phases) |
| 99 | Close | Final validation and completion report |

### Configuration

The single `config/MigrationConfig.psd1` file (copied from `MigrationConfig.example.psd1`) drives everything. It has four top-level keys: `SourceTenant`, `TargetTenant`, `MailboxMigration`, and `Paths`. Scripts read it once via `Import-MigrationConfig` — never hard-code tenant IDs, domain names, or paths in script bodies.

Script 05 (app registration) generates `AppId` and writes it back to the config using `Set-MigrationConfigValue`.

## Required PowerShell Conventions

Every script in this repo must follow these patterns — PSScriptAnalyzer and the `Scripts.Tests.ps1` quality gate enforce them:

- `#Requires -Version 5.1` at the top of every script
- `[CmdletBinding(SupportsShouldProcess)]` on all state-changing scripts; use `$PSCmdlet.ShouldProcess()` before any write/move/delete
- Comment-based help with at minimum `.SYNOPSIS`, `.DESCRIPTION`, and `.EXAMPLE`
- `Set-StrictMode -Version Latest` and `$ErrorActionPreference = 'Stop'` at script scope
- All error handling via `try/catch` blocks
- No `Invoke-Expression`; use splatting for parameter passing
- Script filenames must use approved PowerShell verbs (Get, New, Start, Test, Invoke, Initialize, etc.)
- Server-side filtering only — never retrieve all objects and filter client-side
- UTF-8 (no BOM) encoding for all CSV and config files

The linter targets compatibility with both PS 5.1 and PS 7.4 (`PSScriptAnalyzerSettings.psd1` sets `CompatibilityTargetedProfiles`).

## Operational Constraints

**Irreversible operations:** Cross-tenant mailbox, OneDrive, and SharePoint moves are one-way — source copies are deleted on success. Always run with `-WhatIf` first and confirm with the RUNBOOK.md verification steps.

**Blocked mailboxes:** Litigation hold, compliance hold, or in-place hold mailboxes cannot migrate. Script 10 flags them; holds must be removed before proceeding.

**Not automated (manual steps required):**
1. Source tenant admin consent to the migration app (interactive, cross-tenant)
2. DNS changes (MX, Autodiscover, SPF, DKIM) at the registrar after domain verification

**Not supported:**
- Teams chat/channel history migration (document libraries do migrate)
- SPO cross-tenant moves in GCC/GCC High/DoD clouds
- Tenants with more than ~10 users (not validated at scale)
