#
# Module manifest for M365Migration.Common
#
# Generated to give the shared helper module a versioned, discoverable identity.
# Import the module by manifest:  Import-Module .\modules\M365Migration.Common.psd1 -Force
#
@{
    RootModule        = 'M365Migration.Common.psm1'
    ModuleVersion     = '1.1.0'
    GUID              = 'b1f3c2a4-7d58-4e2b-9a1c-3f6e8d0a5c47'
    Author            = 'Migration toolkit'
    CompanyName       = 'LaSalle'
    Copyright         = '(c) LaSalle. All rights reserved.'
    Description       = 'Shared helpers (config load/write-back, logging/transcript, and Graph/Exchange/SharePoint connection helpers) for the M365 cross-tenant migration suite.'

    # The SharePoint Online module requires Windows PowerShell 5.1; the suite
    # targets 5.1 as the lowest common denominator.
    PowerShellVersion = '5.1'

    # Modules the suite depends on are NOT force-loaded here (that would make
    # Import-Module fail on a workstation that has not yet run
    # 00-Install-Prerequisites.ps1). Each connection helper checks availability
    # at call time instead. The expected modules are:
    #   Microsoft.Graph, ExchangeOnlineManagement,
    #   Microsoft.Online.SharePoint.PowerShell

    FunctionsToExport = @(
        'Import-MigrationConfig',
        'Set-MigrationConfigValue',
        'Initialize-MigrationLog',
        'Write-MigrationLog',
        'Connect-MigrationGraph',
        'Connect-MigrationExchange',
        'Connect-MigrationSPO'
    )
    CmdletsToExport   = @()
    VariablesToExport = @()
    AliasesToExport   = @()

    PrivateData = @{
        PSData = @{
            Tags         = @('Microsoft365', 'Migration', 'CrossTenant', 'ExchangeOnline', 'SharePoint', 'Graph')
            ProjectUri   = ''
            ReleaseNotes = '1.1.0 - Added Set-MigrationConfigValue (config write-back) and module manifest.'
        }
    }
}
