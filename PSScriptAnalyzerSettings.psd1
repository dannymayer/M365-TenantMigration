#
# PSScriptAnalyzer settings for the M365 cross-tenant migration suite.
#
# Run:  Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1
#
@{
    # Use the curated default rule set as the baseline.
    IncludeDefaultRules = $true

    # Target the lowest supported edition/version so the analyzer flags any
    # syntax (e.g. the PS7 ternary) that would break Windows PowerShell 5.1.
    Rules = @{
        PSUseCompatibleSyntax = @{
            Enable         = $true
            TargetVersions = @('5.1', '7.4')
        }
    }

    ExcludeRules = @(
        # The suite intentionally writes coloured status lines to the host
        # (Write-MigrationLog) for interactive operators; Write-Host is desired.
        'PSAvoidUsingWriteHost'
    )
}
