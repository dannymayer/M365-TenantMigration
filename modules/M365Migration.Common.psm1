#Requires -Version 5.1

<#
.SYNOPSIS
    Shared helper functions for the M365 cross-tenant migration suite.

.DESCRIPTION
    Provides configuration loading, structured logging/transcript handling, and
    connection helpers for Microsoft Graph, Exchange Online, and SharePoint Online.

    Dot-source nothing directly: import this module from each script with
    Import-Module .\modules\M365Migration.Common.psm1 -Force

.NOTES
    Author : Migration toolkit
    Style  : Follows https://dstreefkerk.github.io/2025-06-powershell-scripting-best-practices/
             Approved verbs, CmdletBinding, comment-based help, -ErrorAction Stop in
             try/catch, ShouldProcess on state changes, no Invoke-Expression.
#>

Set-StrictMode -Version Latest

# Module-scoped state
$script:LogFile = $null

#region Configuration

function Import-MigrationConfig {
    <#
    .SYNOPSIS
        Loads and validates a migration configuration data file (.psd1).

    .PARAMETER Path
        Path to the configuration .psd1 file.

    .EXAMPLE
        $cfg = Import-MigrationConfig -Path .\config\MigrationConfig.psd1

    .OUTPUTS
        System.Collections.Hashtable
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)]
        [ValidateScript({
            if (-not (Test-Path -LiteralPath $_ -PathType Leaf)) {
                throw "Configuration file not found: $_"
            }
            $true
        })]
        [string]$Path
    )

    try {
        # Import-PowerShellDataFile safely parses .psd1 without executing arbitrary code.
        $config = Import-PowerShellDataFile -LiteralPath $Path -ErrorAction Stop
    }
    catch {
        throw "Failed to parse configuration file '$Path': $($_.Exception.Message)"
    }

    foreach ($required in @('SourceTenant', 'TargetTenant')) {
        if (-not $config.ContainsKey($required)) {
            throw "Configuration is missing required section: '$required'."
        }
    }

    Write-MigrationLog -Message "Loaded configuration from '$Path'." -Level Info
    return $config
}

function Set-MigrationConfigValue {
    <#
    .SYNOPSIS
        Writes a single scalar value back into a migration configuration .psd1 in place.

    .DESCRIPTION
        Performs a targeted, comment-preserving text replacement of one
        "Key = '...'" assignment in the .psd1 file. Used so generated values (for
        example the migration app's AppId) can be persisted without hand-editing.

        Only string (quoted) assignments are supported, and the key must appear
        exactly once in the file. This is deliberately conservative: it refuses to
        guess when a key is ambiguous.

    .PARAMETER Path
        Path to the .psd1 file to update.

    .PARAMETER Key
        The (unqualified) key name to update, e.g. 'AppId'.

    .PARAMETER Value
        The new string value to store.

    .EXAMPLE
        Set-MigrationConfigValue -Path .\config\MigrationConfig.psd1 -Key AppId -Value $appId

    .OUTPUTS
        None.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
        [string]$Path,

        [Parameter(Mandatory)]
        [ValidatePattern('^[A-Za-z_][A-Za-z0-9_]*$')]
        [string]$Key,

        [Parameter(Mandatory)]
        [string]$Value
    )

    $content = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop

    # Match:  <Key> = 'anything'   (single-quoted scalar), preserving surrounding text.
    $pattern = "(?m)^(\s*$([regex]::Escape($Key))\s*=\s*')[^']*(')"
    $found = [regex]::Matches($content, $pattern)
    if ($found.Count -eq 0) {
        throw "Key '$Key' (as a single-quoted assignment) was not found in '$Path'."
    }
    if ($found.Count -gt 1) {
        throw "Key '$Key' appears $($found.Count) times in '$Path'; refusing to update an ambiguous key."
    }

    $updated = [regex]::Replace($content, $pattern, "`${1}$Value`${2}")

    if ($PSCmdlet.ShouldProcess($Path, "Set $Key = '$Value'")) {
        # Resolve to absolute path: [System.IO.File] uses the .NET working directory, not PS's.
        $resolvedPath = (Resolve-Path -LiteralPath $Path).ProviderPath
        [System.IO.File]::WriteAllText($resolvedPath, $updated, (New-Object System.Text.UTF8Encoding($false)))
        Write-MigrationLog -Message "Updated '$Key' in $Path." -Level Success
    }
}

#endregion Configuration

#region Logging

function Initialize-MigrationLog {
    <#
    .SYNOPSIS
        Sets the log file used by Write-MigrationLog and starts a transcript.

    .PARAMETER Path
        Directory in which to create the log. A timestamped file is created inside it.

    .EXAMPLE
        Initialize-MigrationLog -Path .\logs
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter()]
        [string]$Path = (Join-Path -Path (Get-Location) -ChildPath 'logs')
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        if ($PSCmdlet.ShouldProcess($Path, 'Create log directory')) {
            New-Item -Path $Path -ItemType Directory -Force | Out-Null
        }
    }

    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:LogFile = Join-Path -Path $Path -ChildPath "migration-$stamp.log"

    if ($PSCmdlet.ShouldProcess($script:LogFile, 'Start transcript')) {
        try {
            Start-Transcript -Path (Join-Path -Path $Path -ChildPath "transcript-$stamp.log") -Append -ErrorAction Stop | Out-Null
        }
        catch {
            Write-Warning "Could not start transcript: $($_.Exception.Message)"
        }
    }

    Write-MigrationLog -Message "Logging initialised. Log file: $script:LogFile" -Level Info
}

function Write-MigrationLog {
    <#
    .SYNOPSIS
        Writes a timestamped, levelled message to host and (if configured) the log file.

    .PARAMETER Message
        The text to log.

    .PARAMETER Level
        Severity. One of Info, Warning, Error, Success.

    .EXAMPLE
        Write-MigrationLog -Message 'Batch started' -Level Success
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        [string]$Message,

        [Parameter()]
        [ValidateSet('Info', 'Warning', 'Error', 'Success')]
        [string]$Level = 'Info'
    )

    process {
        $line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level.ToUpper(), $Message

        switch ($Level) {
            'Warning' { Write-Warning $Message }
            'Error'   { Write-Host $line -ForegroundColor Red }
            'Success' { Write-Host $line -ForegroundColor Green }
            default   { Write-Host $line -ForegroundColor Cyan }
        }

        if ($script:LogFile) {
            # UTF-8 without BOM is written by Out-File -Encoding utf8 on PS 6+; on 5.1 use .NET.
            try {
                Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 -ErrorAction Stop
            }
            catch {
                Write-Warning "Failed to write to log file: $($_.Exception.Message)"
            }
        }
    }
}

#endregion Logging

#region Connections

function Connect-MigrationGraph {
    <#
    .SYNOPSIS
        Connects to Microsoft Graph for a given tenant with the scopes the suite needs.

    .PARAMETER TenantId
        The directory (tenant) GUID or *.onmicrosoft.com domain.

    .PARAMETER Scopes
        Delegated scopes to request.

    .EXAMPLE
        Connect-MigrationGraph -TenantId $cfg.TargetTenant.TenantId
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$TenantId,

        [Parameter()]
        [string[]]$Scopes = @(
            'User.ReadWrite.All',
            'Group.ReadWrite.All',
            'Directory.ReadWrite.All',
            'Domain.ReadWrite.All',
            'Organization.Read.All'
        )
    )

    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        throw "Microsoft.Graph module not found. Run 00-Install-Prerequisites.ps1 first."
    }

    Write-MigrationLog -Message "Connecting to Microsoft Graph (tenant $TenantId)..." -Level Info
    try {
        Connect-MgGraph -TenantId $TenantId -Scopes $Scopes -NoWelcome -ErrorAction Stop
    }
    catch {
        throw "Microsoft Graph connection failed for tenant '$TenantId': $($_.Exception.Message)"
    }

    $context = Get-MgContext
    Write-MigrationLog -Message "Connected to Graph as $($context.Account) in tenant $($context.TenantId)." -Level Success
}

function Connect-MigrationExchange {
    <#
    .SYNOPSIS
        Connects to Exchange Online PowerShell for the specified tenant.

    .PARAMETER Organization
        The tenant's *.onmicrosoft.com name (used for app-only) or routing domain.

    .PARAMETER UserPrincipalName
        Admin UPN for interactive connection.

    .EXAMPLE
        Connect-MigrationExchange -UserPrincipalName admin@target.onmicrosoft.com
    #>
    [CmdletBinding()]
    param(
        [Parameter()]
        [string]$Organization,

        [Parameter()]
        [string]$UserPrincipalName
    )

    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        throw "ExchangeOnlineManagement module not found. Run 00-Install-Prerequisites.ps1 first."
    }

    # DisableWAM: WAM (Windows Authentication Manager) crashes in embedded terminals
    # (VS Code, Windows Terminal) with a NullReferenceException on RuntimeBroker.
    # Disabling it forces the standard browser popup, which works in all contexts.
    $params = @{ ShowBanner = $false; DisableWAM = $true; ErrorAction = 'Stop' }
    if ($UserPrincipalName) { $params['UserPrincipalName'] = $UserPrincipalName }
    if ($Organization)      { $params['Organization'] = $Organization }

    Write-MigrationLog -Message "Connecting to Exchange Online ($Organization$UserPrincipalName)..." -Level Info
    try {
        Connect-ExchangeOnline @params
    }
    catch {
        # If browser auth also fails, fall back to device code flow (-Device).
        $stackText = if ($_.Exception.StackTrace) { $_.Exception.StackTrace } else { '' }
        if (-not $stackText -and $_.Exception.InnerException) {
            $stackText = if ($_.Exception.InnerException.StackTrace) { $_.Exception.InnerException.StackTrace } else { '' }
        }
        if ($stackText -match 'RuntimeBroker') {
            Write-MigrationLog -Message 'Browser auth unavailable; retrying with device code authentication.' -Level Warning
            $params['Device'] = $true
            try {
                Connect-ExchangeOnline @params
            }
            catch {
                throw "Exchange Online connection failed: $($_.Exception.Message)"
            }
        }
        else {
            throw "Exchange Online connection failed: $($_.Exception.Message)"
        }
    }
    Write-MigrationLog -Message "Connected to Exchange Online." -Level Success
}

function Connect-MigrationSPO {
    <#
    .SYNOPSIS
        Connects to SharePoint Online admin endpoint for the specified tenant.

    .PARAMETER AdminUrl
        The SPO admin URL, e.g. https://contoso-admin.sharepoint.com

    .EXAMPLE
        Connect-MigrationSPO -AdminUrl https://target-admin.sharepoint.com
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidatePattern('^https://.+-admin\.sharepoint\.com/?$')]
        [string]$AdminUrl
    )

    if (-not (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
        throw "Microsoft.Online.SharePoint.PowerShell module not found. Run 00-Install-Prerequisites.ps1 first."
    }

    Write-MigrationLog -Message "Connecting to SharePoint Online ($AdminUrl)..." -Level Info
    try {
        # ModernAuth forces OAuth 2.0; UseSystemBrowser avoids WAM, which crashes in
        # embedded terminals (VS Code, Windows Terminal) with a NullReferenceException.
        Connect-SPOService -Url $AdminUrl -ModernAuth $true -UseSystemBrowser $true -ErrorAction Stop
    }
    catch {
        throw "SharePoint Online connection failed: $($_.Exception.Message)"
    }
    Write-MigrationLog -Message "Connected to SharePoint Online." -Level Success
}

#endregion Connections

Export-ModuleMember -Function @(
    'Import-MigrationConfig',
    'Set-MigrationConfigValue',
    'Initialize-MigrationLog',
    'Write-MigrationLog',
    'Connect-MigrationGraph',
    'Connect-MigrationExchange',
    'Connect-MigrationSPO'
)
