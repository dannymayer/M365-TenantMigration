#Requires -Version 5.1

<#
.SYNOPSIS
    Coordinates the custom-domain cutover from the source tenant to the target tenant.

.DESCRIPTION
    A custom domain (e.g. contoso.com) can exist in only ONE tenant at a time. To
    move it you must remove every reference to it in the SOURCE tenant, remove the
    domain there, then add and verify it in the TARGET tenant, then update public
    DNS to point at the target.

    This script orchestrates the supported steps and PAUSES at the manual DNS
    verification step. It supports three phases via -Phase:

      Precheck  : (Source) report objects still referencing the custom domain that
                  would block removal (user UPNs, proxy addresses, group SMTP).
      Remove    : (Source) remove the custom domain from the source tenant.
                  Run AFTER all references are repointed to the *.onmicrosoft.com domain.
      AddVerify : (Target) add the custom domain to the target and emit the DNS TXT
                  record needed to verify ownership; re-run to complete verification.

    DNS records to update at your registrar AFTER verification (guidance printed):
      MX           -> <target>.mail.protection.outlook.com
      Autodiscover -> autodiscover.outlook.com (CNAME)
      SPF (TXT)    -> v=spf1 include:spf.protection.outlook.com -all
      DKIM         -> two CNAMEs from the target tenant (Get-DkimSigningConfig)

.PARAMETER ConfigPath
    Path to the populated MigrationConfig.psd1.

.PARAMETER Phase
    Precheck | Remove | AddVerify.

.EXAMPLE
    .\60-Invoke-DomainCutover.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Phase Precheck

.EXAMPLE
    .\60-Invoke-DomainCutover.ps1 -ConfigPath ..\config\MigrationConfig.psd1 -Phase AddVerify

.LINK
    https://learn.microsoft.com/microsoft-365/admin/setup/add-domain
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ConfigPath,

    [Parameter(Mandatory)]
    [ValidateSet('Precheck', 'Remove', 'AddVerify')]
    [string]$Phase
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..\modules\M365Migration.Common.psm1') -Force

$cfg = Import-MigrationConfig -Path $ConfigPath
Initialize-MigrationLog -Path $cfg.Paths.LogRoot

$domain = $cfg.SourceTenant.CustomDomain

try {
    switch ($Phase) {

        'Precheck' {
            Connect-MigrationGraph -TenantId $cfg.SourceTenant.TenantId
            Write-MigrationLog -Message "Checking source tenant for objects referencing '$domain'..." -Level Info

            $blockers = [System.Collections.Generic.List[object]]::new()

            Get-MgUser -All -Property 'userPrincipalName,proxyAddresses' |
                Where-Object {
                    $_.UserPrincipalName -like "*@$domain" -or
                    ($_.ProxyAddresses -join ';') -like "*@$domain*"
                } |
                ForEach-Object { $blockers.Add([pscustomobject]@{ Type = 'User'; Identity = $_.UserPrincipalName }) }

            Get-MgGroup -All -Property 'displayName,mail,proxyAddresses' |
                Where-Object { $_.Mail -like "*@$domain" -or ($_.ProxyAddresses -join ';') -like "*@$domain*" } |
                ForEach-Object { $blockers.Add([pscustomobject]@{ Type = 'Group'; Identity = $_.Mail }) }

            if ($blockers.Count -gt 0) {
                $path = Join-Path $cfg.Paths.ExportRoot 'domain-removal-blockers.csv'
                $blockers | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
                Write-MigrationLog -Message "$($blockers.Count) object(s) still reference '$domain'. See $path. Repoint these to $($cfg.SourceTenant.InitialDomain) before the Remove phase." -Level Warning
            }
            else {
                Write-MigrationLog -Message "No blocking references found. Safe to proceed to the Remove phase." -Level Success
            }
        }

        'Remove' {
            Connect-MigrationGraph -TenantId $cfg.SourceTenant.TenantId
            if ($PSCmdlet.ShouldProcess($domain, 'Remove custom domain from SOURCE tenant')) {
                $domainObj = Get-MgDomain -DomainId $domain -ErrorAction SilentlyContinue
                if (-not $domainObj) {
                    Write-MigrationLog -Message "Domain '$domain' not present in source tenant; nothing to remove." -Level Info
                }
                else {
                    Remove-MgDomain -DomainId $domain -ErrorAction Stop
                    Write-MigrationLog -Message "Removed '$domain' from source tenant. Allow replication before adding to target." -Level Success
                }
            }
        }

        'AddVerify' {
            Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId

            $existing = Get-MgDomain -DomainId $domain -ErrorAction SilentlyContinue
            if (-not $existing) {
                if ($PSCmdlet.ShouldProcess($domain, 'Add custom domain to TARGET tenant')) {
                    New-MgDomain -BodyParameter @{ id = $domain } -ErrorAction Stop | Out-Null
                    Write-MigrationLog -Message "Added '$domain' to target tenant (unverified)." -Level Success
                }
            }

            # Emit the TXT verification record.
            $verification = Get-MgDomainVerificationDnsRecord -DomainId $domain -ErrorAction Stop |
                Where-Object { $_.RecordType -eq 'Txt' }
            foreach ($rec in $verification) {
                Write-MigrationLog -Message "Create DNS TXT record: host '@'  value '$($rec.AdditionalProperties.text)'  TTL 3600" -Level Warning
            }

            # Attempt verification (succeeds only once the TXT record has propagated).
            if ($PSCmdlet.ShouldProcess($domain, 'Verify domain in target tenant')) {
                try {
                    Confirm-MgDomain -DomainId $domain -ErrorAction Stop
                    Write-MigrationLog -Message "Domain '$domain' verified in target tenant." -Level Success
                    Write-MigrationLog -Message "Next: repoint MX, Autodiscover, SPF, and DKIM (Get-DkimSigningConfig on target) at the registrar." -Level Warning
                }
                catch {
                    Write-MigrationLog -Message "Verification not yet successful (DNS may not have propagated). Re-run AddVerify later: $($_.Exception.Message)" -Level Warning
                }
            }
        }
    }
}
catch {
    Write-MigrationLog -Message "Domain cutover ($Phase) failed: $($_.Exception.Message)" -Level Error
    throw
}
finally {
    if (Get-Command Stop-Transcript -ErrorAction SilentlyContinue) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
    }
}
