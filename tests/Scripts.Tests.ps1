#Requires -Modules Pester

<#
.SYNOPSIS
    Quality gate for every script in the suite.

.DESCRIPTION
    For each .ps1 under scripts/, asserts that it parses without syntax errors,
    declares [CmdletBinding()], carries comment-based help (.SYNOPSIS), and uses
    an approved PowerShell verb in its file name. Also runs PSScriptAnalyzer (if
    installed) and fails on any Error-severity diagnostic.

    Run: Invoke-Pester -Path .\tests -Output Detailed
#>

BeforeDiscovery {
    $scriptsDir       = Join-Path (Split-Path $PSScriptRoot -Parent) 'scripts'
    $script:AllScripts = Get-ChildItem -Path $scriptsDir -Filter '*.ps1' -File
    $approvedVerbs     = (Get-Verb).Verb
}

Describe 'Script quality: <_.Name>' -ForEach $AllScripts {

    BeforeAll {
        $script:Path    = $_.FullName
        $script:Name    = $_.Name
        $script:Tokens  = $null
        $script:Errors  = $null
        $script:Ast     = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$Tokens, [ref]$Errors)
        $script:Content = Get-Content -LiteralPath $Path -Raw
    }

    It 'parses without syntax errors' {
        $Errors | Should -BeNullOrEmpty
    }

    It 'declares [CmdletBinding()]' {
        $Content | Should -Match '\[CmdletBinding'
    }

    It 'has comment-based help with a synopsis' {
        $Ast.GetHelpContent().Synopsis | Should -Not -BeNullOrEmpty
    }

    It 'uses an approved verb in its file name' {
        # File name pattern: NN-Verb-Noun.ps1
        if ($Name -match '^\d+-([A-Za-z]+)-') {
            $verb = $Matches[1]
            (Get-Verb).Verb | Should -Contain $verb
        }
        else {
            throw "File name '$Name' does not match the expected 'NN-Verb-Noun.ps1' pattern."
        }
    }
}

Describe 'PSScriptAnalyzer' {

    BeforeAll {
        $script:HasAnalyzer = [bool](Get-Module -ListAvailable -Name PSScriptAnalyzer)
        $script:Root        = Split-Path $PSScriptRoot -Parent
        $script:Settings    = Join-Path $Root 'PSScriptAnalyzerSettings.psd1'
    }

    It 'reports no Error-severity diagnostics across scripts and modules' {
        if (-not $HasAnalyzer) {
            Set-ItResult -Skipped -Because 'PSScriptAnalyzer is not installed.'
            return
        }
        $diagnostics = foreach ($dir in @('scripts', 'modules')) {
            $params = @{ Path = (Join-Path $Root $dir); Recurse = $true }
            if (Test-Path -LiteralPath $Settings) { $params['Settings'] = $Settings }
            Invoke-ScriptAnalyzer @params
        }
        $errors = @($diagnostics | Where-Object Severity -eq 'Error')
        if ($errors.Count -gt 0) {
            $errors | ForEach-Object { Write-Host ("  {0}:{1} {2}" -f $_.ScriptName, $_.Line, $_.Message) }
        }
        $errors.Count | Should -Be 0
    }
}
