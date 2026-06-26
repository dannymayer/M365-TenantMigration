#Requires -Version 5.1

<#
.SYNOPSIS
    Starts a cross-tenant mailbox migration batch from the TARGET tenant.

.DESCRIPTION
    Validates the migration endpoint, builds the batch CSV (EmailAddress column)
    from the user map, and creates a migration batch with New-MigrationBatch.
    Migration batches are always initiated from the target tenant.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER BatchName
    Name for the migration batch.

.PARAMETER AutoStart
    Start syncing immediately. Omit to create the batch in a stopped state.

.PARAMETER AutoComplete
    Automatically finalize each mailbox as it completes initial sync.

.EXAMPLE
    .\32-Start-MailboxMigrationBatch.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -BatchName Wave1 -AutoStart

.LINK
    https://learn.microsoft.com/microsoft-365/migration/cross-tenant-mailbox-migration
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [ValidatePattern('^[A-Za-z0-9_-]{1,64}$')]
    [string]$BatchName,

    [Parameter()]
    [switch]$AutoStart,

    [Parameter()]
    [switch]$AutoComplete
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

if (-not (Test-Path -LiteralPath $cfg.Paths.UserMap)) {
    throw "User map not found. Run 10 first."
}

try {
    Connect-MigrationExchange -UserPrincipalName $cfg.TargetTenant.AdminUpn

    $endpointName = $cfg.MailboxMigration.MigrationEndpointName

    # Validate the endpoint can reach the source before committing the batch.
    $sampleMailbox = (Import-Csv -LiteralPath $cfg.Paths.UserMap | Select-Object -First 1).TargetUpn
    Write-MigrationLog -Message "Validating migration endpoint '$endpointName' with test mailbox $sampleMailbox..." -Level Info
    Test-MigrationServerAvailability -Endpoint $endpointName -TestMailbox $sampleMailbox -ErrorAction Stop | Out-Null
    Write-MigrationLog -Message 'Endpoint validation succeeded.' -Level Success

    # Build the batch CSV (cross-tenant batches expect an EmailAddress column of
    # the source primary SMTP / target object identity).
    $batchCsvPath = Join-Path $cfg.Paths.ExportRoot "batch-$BatchName.csv"
    Import-Csv -LiteralPath $cfg.Paths.UserMap |
        Where-Object { $_.TargetUpn } |
        Select-Object @{ Name = 'EmailAddress'; Expression = { $_.TargetUpn } } |
        Export-Csv -Path $batchCsvPath -NoTypeInformation -Encoding UTF8
    Write-MigrationLog -Message "Batch CSV written to $batchCsvPath." -Level Info

    if ($PSCmdlet.ShouldProcess($BatchName, 'Create cross-tenant migration batch')) {
        $batchParams = @{
            Name                  = $BatchName
            SourceEndpoint        = $endpointName
            CSVData               = [System.IO.File]::ReadAllBytes($batchCsvPath)
            TargetDeliveryDomain  = $cfg.TargetTenant.TargetDeliveryDomain
            ErrorAction           = 'Stop'
        }
        if ($AutoStart)    { $batchParams['AutoStart'] = $true }
        if ($AutoComplete) { $batchParams['AutoComplete'] = $true }

        New-MigrationBatch @batchParams | Out-Null
        Write-MigrationLog -Message "Migration batch '$BatchName' created. Use 33-Get-MailboxMigrationStatus.ps1 to monitor." -Level Success
    }
}
catch {
    Write-MigrationLog -Message "Batch creation failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
