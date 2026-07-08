#Requires -Version 5.1

<#
.SYNOPSIS
    Reports the status of a cross-tenant mailbox migration batch and its users.

.DESCRIPTION
    Connected to the TARGET tenant, prints batch-level status and per-user
    move-request statistics (percent complete, items transferred, errors).
    Read-only.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER BatchName
    The migration batch to report on.

.EXAMPLE
    .\33-Get-MailboxMigrationStatus.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -BatchName Wave1

.NOTES
    This overview table truncates the Error column (Format-Table). For the FULL,
    untruncated error and the underlying move log — essential for diagnosing a stuck
    or failed user — query the per-user statistics directly:

        Get-MigrationUserStatistics -Identity <user> | Format-List Status,StatusDetail,Error
        $s = Get-MigrationUserStatistics -Identity <user> -IncludeReport
        $s.Report.Entries  | Select -Last 30 | fl CreationTime,Type,Message   # why it is stalled
        $s.Report.Failures | Select -Last 5  | fl DateTime,FailureType,Message

    Common signatures (see RUNBOOK.md §11 / §11a):
      * "mrsproxy.svc unavailable / ServerTooBusy"  -> endpoint ApplicationId blank / trust (§11)
      * "NotAcceptedDomainException"                -> source vanity domain on target MailUser
      * "CrossTenantMigrationWithoutLicense..."     -> missing Cross-Tenant migration license
      * "Unresolvable property tag" then "quarantined" -> corrupt named property in source shard (§11a)
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [string]$BatchName
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath

try {
    Connect-MigrationExchange -UserPrincipalName $cfg.TargetTenant.AdminUpn

    $batch = Get-MigrationBatch -Identity $BatchName -ErrorAction Stop
    Write-Host ("Batch '{0}': {1}  ({2}/{3} complete)" -f $batch.Identity, $batch.Status, $batch.TotalCount, $batch.TotalCount) -ForegroundColor Cyan

    Get-MigrationUser -BatchId $BatchName -ErrorAction Stop |
        ForEach-Object {
            $stats = Get-MigrationUserStatistics -Identity $_.Identity -ErrorAction SilentlyContinue
            [pscustomobject]@{
                Identity      = $_.Identity
                Status        = $_.Status
                PercentDone   = if ($stats) { $stats.PercentageComplete } else { 'n/a' }
                ItemsSynced   = if ($stats) { $stats.SyncedItemCount } else { 'n/a' }
                Error         = if ($stats) { $stats.Error } else { '' }
            }
        } | Format-Table -AutoSize
}
catch {
    Write-Warning "Status query failed: $($_.Exception.Message)"
    throw
}
