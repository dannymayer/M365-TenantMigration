#Requires -Version 5.1

<#
.SYNOPSIS
    Creates the source-tenant mail-enabled security group that scopes which
    mailboxes are allowed to migrate.

.DESCRIPTION
    Cross-tenant mailbox migration requires at least one mail-enabled security
    group in the SOURCE tenant. Its members are the only mailboxes the source
    administrator permits to move; the group name is referenced by the source
    organization relationship (MailboxMovePublishedScopes, set in
    30-Initialize-MailboxMigrationTrust.ps1 -Side Source).

    Run this while connected to the SOURCE tenant. It creates the group (name =
    MailboxMigration.PublishedScopeGroup) if absent and adds each SourceUpn from
    the user map as a member (idempotent; existing members are skipped).

    Microsoft guidance: do not nest groups, and do not place a user in more than
    one scope group. For very large migrations, use multiple groups per wave.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER MemberUpns
    Optional explicit list of source UPNs to add. Defaults to every SourceUpn in
    the user map.

.EXAMPLE
    .\06-New-SourceScopeGroup.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -WhatIf

.LINK
    https://learn.microsoft.com/microsoft-365/migration/cross-tenant-mailbox-migration
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter()]
    [string[]]$MemberUpns
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

$mm        = $cfg.MailboxMigration
$groupName = $mm.PublishedScopeGroup

try {
    Connect-MigrationExchange -UserPrincipalName $cfg.SourceTenant.AdminUpn

    # --- Resolve the member list ------------------------------------------
    if (-not $MemberUpns) {
        if (-not (Test-Path -LiteralPath $cfg.Paths.UserMap)) {
            throw "No -MemberUpns supplied and user map not found at '$($cfg.Paths.UserMap)'. Run 10-Export-SourceInventory.ps1 first."
        }
        $MemberUpns = Import-Csv -LiteralPath $cfg.Paths.UserMap |
            Where-Object { $_.SourceUpn } |
            Select-Object -ExpandProperty SourceUpn -Unique
    }
    Write-MigrationLog -Message "Scope group will contain $($MemberUpns.Count) member(s)." -Level Info

    # --- Create the group if absent ---------------------------------------
    $group = Get-DistributionGroup -Identity $groupName -ErrorAction SilentlyContinue
    if ($group) {
        Write-MigrationLog -Message "Scope group '$groupName' already exists." -Level Info
    }
    elseif ($PSCmdlet.ShouldProcess($groupName, 'Create mail-enabled security group')) {
        $newParams = @{
            Name                 = $groupName
            DisplayName          = $mm.ScopeGroupDisplayName
            Type                 = 'Security'
            PrimarySmtpAddress   = $mm.ScopeGroupPrimarySmtp
            ErrorAction          = 'Stop'
        }
        $group = New-DistributionGroup @newParams
        Write-MigrationLog -Message "Created mail-enabled security group '$groupName'." -Level Success
    }

    # --- Add members (idempotent) -----------------------------------------
    if ($group) {
        $current = @(Get-DistributionGroupMember -Identity $groupName -ResultSize Unlimited -ErrorAction SilentlyContinue |
            ForEach-Object { $_.PrimarySmtpAddress.ToString().ToLower() })

        foreach ($upn in $MemberUpns) {
            $recipient = Get-Recipient -Identity $upn -ErrorAction SilentlyContinue
            if (-not $recipient) {
                Write-MigrationLog -Message "No source recipient found for '$upn'; skipping." -Level Warning
                continue
            }
            if ($current -contains $recipient.PrimarySmtpAddress.ToString().ToLower()) {
                Write-MigrationLog -Message "'$upn' is already a member; skipping." -Level Info
                continue
            }
            if ($PSCmdlet.ShouldProcess($upn, "Add to scope group '$groupName'")) {
                try {
                    Add-DistributionGroupMember -Identity $groupName -Member $upn -ErrorAction Stop
                    Write-MigrationLog -Message "Added '$upn' to '$groupName'." -Level Success
                }
                catch {
                    Write-MigrationLog -Message "Failed to add '$upn': $($_.Exception.Message)" -Level Error
                }
            }
        }
    }

    Write-MigrationLog -Message "Scope group ready. Reference it as MailboxMovePublishedScopes when running 30 -Side Source." -Level Success
}
catch {
    Write-MigrationLog -Message "Scope group setup failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
