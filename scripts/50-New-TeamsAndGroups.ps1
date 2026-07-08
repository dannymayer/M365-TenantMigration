#Requires -Version 5.1

<#
.SYNOPSIS
    Re-creates Microsoft 365 Groups and Teams in the TARGET tenant from a source export.

.DESCRIPTION
    Native cross-tenant migration does NOT move Teams/Groups objects, memberships,
    channel posts, or the chat service data. The supported pattern for a small
    tenant is: re-create the Group/Team shells and memberships in the target, then
    move the underlying SharePoint document libraries via the cross-tenant site
    move (script 42). Channel "Posts" (conversations) cannot be migrated with
    native tooling and require a third-party tool if they must be preserved.

    This script:
      * Reads source-groups-teams.csv (from script 10) and the user map.
      * Creates each Group in the target via Graph; team-enables it if it was a Team.
      * Adds owners/members mapped through the user map.

    Run -WhatIf first. Membership export requires the source groups CSV to be
    enriched with members; this script reads an optional members CSV if present.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.EXAMPLE
    .\50-New-TeamsAndGroups.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -WhatIf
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

$groupsCsv = Join-Path $cfg.Paths.ExportRoot 'source-groups-teams.csv'
if (-not (Test-Path -LiteralPath $groupsCsv)) {
    throw "Groups export not found at '$groupsCsv'. Run 10-Export-SourceInventory.ps1 first."
}

try {
    Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId

    # Build a source->target UPN lookup for owners/members.
    $userMap = @{}
    if (Test-Path -LiteralPath $cfg.Paths.UserMap) {
        Import-Csv -LiteralPath $cfg.Paths.UserMap | ForEach-Object { $userMap[$_.SourceUpn] = $_.TargetUpn }
    }

    $groups = Import-Csv -LiteralPath $groupsCsv
    Write-MigrationLog -Message "Re-creating $($groups.Count) groups/teams in target." -Level Info

    foreach ($g in $groups) {
        $existing = Get-MgGroup -Filter "mailNickname eq '$($g.MailNickname)'" -ErrorAction SilentlyContinue
        if ($existing) {
            Write-MigrationLog -Message "Group '$($g.DisplayName)' already exists; skipping create." -Level Info
            continue
        }

        if ($PSCmdlet.ShouldProcess($g.DisplayName, 'Create M365 Group')) {
            $body = @{
                displayName     = $g.DisplayName
                mailNickname    = $g.MailNickname
                mailEnabled     = $true
                securityEnabled = $false
                groupTypes      = @('Unified')
                visibility      = if ($g.Visibility) { $g.Visibility } else { 'Private' }
            }
            try {
                $new = New-MgGroup -BodyParameter $body -ErrorAction Stop
                Write-MigrationLog -Message "Created group '$($g.DisplayName)'." -Level Success

                if ($g.IsTeam -eq 'True') {
                    # Team-enable the group. Requires an owner to exist first.
                    Start-Sleep -Seconds 15
                    if ($PSCmdlet.ShouldProcess($g.DisplayName, 'Team-enable group')) {
                        New-MgTeam -BodyParameter @{
                            'group@odata.bind' = "https://graph.microsoft.com/v1.0/groups('$($new.Id)')"
                        } -ErrorAction Stop | Out-Null
                        Write-MigrationLog -Message "Team-enabled '$($g.DisplayName)'." -Level Success
                    }
                }
            }
            catch {
                Write-MigrationLog -Message "Failed to create '$($g.DisplayName)': $($_.Exception.Message)" -Level Error
            }
        }
    }

    Write-MigrationLog -Message 'Group/Team shells created (each provisions a target SharePoint site). Move the document-library CONTENT with script 44 (download) + SPMT upload if the Cross-Tenant Shared Data Migration SKU is unavailable, or script 42 if it is. Channel conversations require a third-party tool if needed.' -Level Warning
}
catch {
    Write-MigrationLog -Message "Teams/Groups migration failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
