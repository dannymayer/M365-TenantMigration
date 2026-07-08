#
# M365 cross-tenant migration configuration.
#
# Copy this file to MigrationConfig.psd1 and fill in the values for your two
# tenants. Do NOT commit the populated file or any secrets to source control.
#
# Tenant IDs must be the GUID (not the domain) wherever a *.TenantId field is used,
# because the Exchange organization-relationship cmdlets require the GUID.
#
# NOTE: SourceTenant.InitialDomain (the *.onmicrosoft.com value) is used as the
# migration endpoint's -RemoteTenant (script 30). The endpoint wants the source
# .onmicrosoft.com DOMAIN there, not the GUID — keep this value accurate.
#

@{

    # ----------------------------------------------------------------------
    # Source tenant (the small tenant being absorbed)
    # ----------------------------------------------------------------------
    SourceTenant = @{
        DisplayName     = 'Contoso (source)'
        TenantId        = '00000000-0000-0000-0000-000000000000'
        InitialDomain   = 'contoso.onmicrosoft.com'
        CustomDomain    = 'contoso.com'
        AdminUpn        = 'admin@contoso.onmicrosoft.com'
        SpoAdminUrl     = 'https://contoso-admin.sharepoint.com'
        SpoRootUrl      = 'https://contoso.sharepoint.com'
        MyUrl           = 'https://contoso-my.sharepoint.com'
    }

    # ----------------------------------------------------------------------
    # Target tenant (the larger parent org)
    # ----------------------------------------------------------------------
    TargetTenant = @{
        DisplayName     = 'Fabrikam (target)'
        TenantId        = '11111111-1111-1111-1111-111111111111'
        InitialDomain   = 'fabrikam.onmicrosoft.com'
        AdminUpn        = 'admin@fabrikam.onmicrosoft.com'
        SpoAdminUrl     = 'https://fabrikam-admin.sharepoint.com'
        SpoRootUrl      = 'https://fabrikam.sharepoint.com'
        MyUrl           = 'https://fabrikam-my.sharepoint.com'

        # Routing domain used as TargetDeliveryDomain for mailbox moves.
        TargetDeliveryDomain = 'fabrikam.onmicrosoft.com'

        # License SKU part numbers to assign to provisioned users (Get-MgSubscribedSku).
        LicenseSkuIds   = @('ENTERPRISEPACK')   # e.g. Office 365 E3
    }

    # ----------------------------------------------------------------------
    # Cross-tenant mailbox migration trust (Exchange Online)
    # ----------------------------------------------------------------------
    MailboxMigration = @{
        # Entra app registration created in the TARGET tenant.
        # Leave the placeholder GUID below; 05-New-MigrationApp.ps1 creates the
        # app and (with -UpdateConfig) writes the real AppId back into this file.
        AppId                       = '22222222-2222-2222-2222-222222222222'

        # Display name for the migration app created by 05-New-MigrationApp.ps1.
        AppDisplayName              = 'M365 Cross-Tenant Migration'
        # Redirect URI required by the cross-tenant mailbox migration flow.
        AppRedirectUri              = 'https://office.com'
        # Lifetime (days) of the client secret 05-New-MigrationApp.ps1 generates.
        SecretValidityDays          = 180

        # The migration endpoint name created on the target tenant.
        MigrationEndpointName       = 'CrossTenantEndpoint'
        # Org relationship object names.
        SourceOrgRelationshipName   = 'FabrikamTarget'
        TargetOrgRelationshipName   = 'ContosoSource'

        # Mail-enabled security group (in SOURCE) scoping who may be moved.
        PublishedScopeGroup         = 'CrossTenantMailboxMigration_Allowed'
        # Display name + primary SMTP used when 06-New-SourceScopeGroup.ps1
        # creates that group in the source tenant.
        ScopeGroupDisplayName       = 'Cross-Tenant Mailbox Migration (Allowed)'
        ScopeGroupPrimarySmtp       = 'xt-migration-allowed@contoso.onmicrosoft.com'
    }

    # ----------------------------------------------------------------------
    # Paths
    # ----------------------------------------------------------------------
    Paths = @{
        ExportRoot = '.\export'
        LogRoot    = '.\logs'
        UserMap    = '.\export\user-map.csv'   # SourceUpn,TargetUpn,Alias mapping

        # SharePoint content fallback (used when the Cross-Tenant Shared Data
        # Migration SKU is unavailable; see 44-Export-SharePointSiteContent.ps1).
        SiteMap            = '.\export\site-map.csv'   # SourceSiteUrl,TargetSiteUrl,Include
        ContentStagingRoot = '.\staging'               # local file share for downloaded SPO content (SPMT upload source)
    }
}
