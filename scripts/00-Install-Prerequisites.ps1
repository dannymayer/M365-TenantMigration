#Requires -Version 5.1

<#
.SYNOPSIS
    Installs and verifies the PowerShell modules required by the migration suite.

.DESCRIPTION
    Installs the Microsoft Graph, Exchange Online, and SharePoint Online modules
    for the current user, plus PSScriptAnalyzer and Pester for development. Run
    once per administrator workstation before using the rest of the suite.

.PARAMETER Scope
    Install scope passed to Install-Module. Defaults to CurrentUser.

.EXAMPLE
    .\00-Install-Prerequisites.ps1 -Verbose

.NOTES
    Run an elevated PowerShell session if you choose -Scope AllUsers.
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter()]
    [ValidateSet('CurrentUser', 'AllUsers')]
    [string]$Scope = 'CurrentUser'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$requiredModules = @(
    'Microsoft.Graph',
    'ExchangeOnlineManagement',
    'Microsoft.Online.SharePoint.PowerShell',
    'PnP.PowerShell',                          # file-level SPO access for the content-download fallback (script 44)
    'PSScriptAnalyzer',
    'Pester'
)

# Ensure TLS 1.2 for the PowerShell Gallery on older hosts.
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

if ((Get-PSRepository -Name PSGallery).InstallationPolicy -ne 'Trusted') {
    Write-Verbose 'Marking PSGallery as trusted for this session.'
    Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
}

foreach ($module in $requiredModules) {
    $installed = Get-Module -ListAvailable -Name $module |
        Sort-Object Version -Descending |
        Select-Object -First 1

    if ($installed) {
        Write-Host "[OK]      $module $($installed.Version) already installed." -ForegroundColor Green
        continue
    }

    if ($PSCmdlet.ShouldProcess($module, "Install-Module (scope $Scope)")) {
        try {
            Install-Module -Name $module -Scope $Scope -Force -AllowClobber -ErrorAction Stop
            Write-Host "[INSTALL] $module installed." -ForegroundColor Cyan
        }
        catch {
            Write-Warning "Failed to install $module : $($_.Exception.Message)"
        }
    }
}

Write-Host "`nPrerequisite check complete." -ForegroundColor Green
