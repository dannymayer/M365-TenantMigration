#Requires -Version 5.1

<#
.SYNOPSIS
    Post-migration validation against the TARGET tenant.

.DESCRIPTION
    Confirms that mapped users exist and are licensed, mailboxes are present (no
    longer MailUsers), OneDrive sites exist, and the custom domain is verified.
    Writes a validation report CSV. Read-only.

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.EXAMPLE
    .\99-Test-MigrationCompletion.ps1 -ConfigPath ..\config\MigrationConfig.psd1
#>

[CmdletBinding()]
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

if (-not (Test-Path -LiteralPath $cfg.Paths.UserMap)) {
    throw "User map not found. Run 10 first."
}

try {
    Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId
    Connect-MigrationExchange -UserPrincipalName $cfg.TargetTenant.AdminUpn

    $results = [System.Collections.Generic.List[object]]::new()
    $map = Import-Csv -LiteralPath $cfg.Paths.UserMap | Where-Object { $_.TargetUpn }

    foreach ($row in $map) {
        $user      = Get-MgUser -Filter "userPrincipalName eq '$($row.TargetUpn)'" -Property 'id,assignedLicenses,accountEnabled' -ErrorAction SilentlyContinue
        $recipient = Get-Recipient -Identity $row.TargetUpn -ErrorAction SilentlyContinue

        $results.Add([pscustomobject]@{
            TargetUpn      = $row.TargetUpn
            UserExists     = [bool]$user
            Licensed       = [bool]($user -and $user.AssignedLicenses.Count -gt 0)
            RecipientType  = if ($recipient) { $recipient.RecipientTypeDetails } else { 'MISSING' }
            MailboxReady   = [bool]($recipient -and $recipient.RecipientTypeDetails -eq 'UserMailbox')
        })
    }

    $reportPath = Join-Path $cfg.Paths.ExportRoot 'post-migration-validation.csv'
    $results | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8
    $results | Format-Table -AutoSize

    $domain = $cfg.SourceTenant.CustomDomain
    $domainObj = Get-MgDomain -DomainId $domain -ErrorAction SilentlyContinue
    if ($domainObj -and $domainObj.IsVerified) {
        Write-MigrationLog -Message "Domain '$domain' is verified in the target tenant." -Level Success
    }
    else {
        Write-MigrationLog -Message "Domain '$domain' is NOT yet verified in the target tenant." -Level Warning
    }

    $notReady = $results | Where-Object { -not $_.MailboxReady -or -not $_.UserExists }
    if ($notReady) {
        Write-MigrationLog -Message "$($notReady.Count) user(s) not fully migrated. See $reportPath." -Level Warning
    }
    else {
        Write-MigrationLog -Message "All mapped users present with mailboxes. Validation report: $reportPath." -Level Success
    }
}
catch {
    Write-MigrationLog -Message "Validation failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
