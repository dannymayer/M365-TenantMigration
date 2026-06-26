#Requires -Modules Pester

<#
.SYNOPSIS
    Pester tests for the shared module and config template.

.DESCRIPTION
    Validates that the module imports, exports the expected functions, that the
    example config parses and contains the required sections, and that logging
    writes to disk. Run with: Invoke-Pester -Path .\tests -Output Detailed
#>

BeforeAll {
    $script:Root         = Split-Path $PSScriptRoot -Parent
    $script:ModulePath   = Join-Path $Root 'modules\M365Migration.Common.psm1'
    $script:ManifestPath = Join-Path $Root 'modules\M365Migration.Common.psd1'
    $script:ConfigPath   = Join-Path $Root 'config\MigrationConfig.example.psd1'
    Import-Module $ModulePath -Force
}

Describe 'M365Migration.Common module' {

    It 'imports without error' {
        Get-Module M365Migration.Common | Should -Not -BeNullOrEmpty
    }

    It 'exports the expected public functions' {
        $expected = @(
            'Import-MigrationConfig', 'Set-MigrationConfigValue', 'Initialize-MigrationLog',
            'Write-MigrationLog', 'Connect-MigrationGraph', 'Connect-MigrationExchange',
            'Connect-MigrationSPO'
        )
        $exported = (Get-Command -Module M365Migration.Common).Name
        foreach ($fn in $expected) { $exported | Should -Contain $fn }
    }

    It 'has a valid module manifest whose exports match the module' {
        $manifest = Test-ModuleManifest -Path $ManifestPath -ErrorAction Stop
        $manifest | Should -Not -BeNullOrEmpty
        $exported = (Get-Command -Module M365Migration.Common).Name
        foreach ($fn in $manifest.ExportedFunctions.Keys) { $exported | Should -Contain $fn }
    }

    It 'each public function has comment-based help' {
        foreach ($fn in (Get-Command -Module M365Migration.Common)) {
            (Get-Help $fn.Name).Synopsis | Should -Not -BeNullOrEmpty
        }
    }
}

Describe 'Configuration template' {

    It 'parses as a PowerShell data file' {
        { Import-PowerShellDataFile -LiteralPath $ConfigPath } | Should -Not -Throw
    }

    It 'contains the required top-level sections' {
        $cfg = Import-PowerShellDataFile -LiteralPath $ConfigPath
        $cfg.Keys | Should -Contain 'SourceTenant'
        $cfg.Keys | Should -Contain 'TargetTenant'
        $cfg.Keys | Should -Contain 'MailboxMigration'
    }

    It 'contains the keys consumed by the app-registration and scope-group scripts' {
        $cfg = Import-PowerShellDataFile -LiteralPath $ConfigPath
        foreach ($key in @('AppDisplayName', 'AppRedirectUri', 'SecretValidityDays',
                'ScopeGroupDisplayName', 'ScopeGroupPrimarySmtp')) {
            $cfg.MailboxMigration.Keys | Should -Contain $key
        }
    }

    It 'Import-MigrationConfig rejects a missing file' {
        { Import-MigrationConfig -Path 'X:\does\not\exist.psd1' } | Should -Throw
    }
}

Describe 'Set-MigrationConfigValue' {

    BeforeEach {
        $script:tmpConfig = Join-Path ([System.IO.Path]::GetTempPath()) ("cfg-" + [guid]::NewGuid() + '.psd1')
        Copy-Item -LiteralPath $ConfigPath -Destination $tmpConfig -Force
    }

    AfterEach {
        Remove-Item -LiteralPath $tmpConfig -Force -ErrorAction SilentlyContinue
    }

    It 'writes a new scalar value that round-trips through Import-PowerShellDataFile' {
        $newId = '99999999-9999-9999-9999-999999999999'
        Set-MigrationConfigValue -Path $tmpConfig -Key 'AppId' -Value $newId -WhatIf:$false
        $cfg = Import-PowerShellDataFile -LiteralPath $tmpConfig
        $cfg.MailboxMigration.AppId | Should -Be $newId
    }

    It 'throws when the key is not present' {
        { Set-MigrationConfigValue -Path $tmpConfig -Key 'NoSuchKey' -Value 'x' -WhatIf:$false } | Should -Throw
    }

    It 'honours -WhatIf (leaves the file unchanged)' {
        $before = Get-Content -LiteralPath $tmpConfig -Raw
        Set-MigrationConfigValue -Path $tmpConfig -Key 'AppId' -Value 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa' -WhatIf
        (Get-Content -LiteralPath $tmpConfig -Raw) | Should -Be $before
    }
}

Describe 'Logging' {

    It 'writes a log line to the configured file' {
        $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ("m365mig-" + [guid]::NewGuid())
        Initialize-MigrationLog -Path $tmp -WhatIf:$false
        Write-MigrationLog -Message 'unit-test-entry' -Level Info
        $log = Get-ChildItem -Path $tmp -Filter 'migration-*.log' | Select-Object -First 1
        $log | Should -Not -BeNullOrEmpty
        (Get-Content $log.FullName -Raw) | Should -Match 'unit-test-entry'
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}
