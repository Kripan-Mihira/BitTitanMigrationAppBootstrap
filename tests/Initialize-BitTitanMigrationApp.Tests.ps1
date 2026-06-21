# Requires Pester 5+
# The tests exercise local helper functions only. They do not sign in to Microsoft Graph or make tenant changes.

BeforeAll {
    $scriptPath = Join-Path -Path $PSScriptRoot -ChildPath '../src/Initialize-BitTitanMigrationApp.ps1'
    . $scriptPath
}

Describe 'Get-ServiceAccountUpn' {
    It 'builds a service-account UPN from an alias and verified tenant domain' {
        Get-ServiceAccountUpn -Alias 'S-BitTitanMig' -Domain 'contoso.onmicrosoft.com' |
            Should -Be 'S-BitTitanMig@contoso.onmicrosoft.com'
    }
}

Describe 'ConvertTo-ODataStringLiteral' {
    It 'escapes apostrophes for an OData string literal' {
        ConvertTo-ODataStringLiteral -Value "BitTitan's App" |
            Should -Be "BitTitan''s App"
    }
}

Describe 'ConvertFrom-SecureStringToPlainText' {
    It 'converts a SecureString for the narrow API boundary where Graph requires plain text' {
        $secureValue = ConvertTo-SecureString -String 'P@ssw0rd-Example!' -AsPlainText -Force
        ConvertFrom-SecureStringToPlainText -SecureString $secureValue |
            Should -Be 'P@ssw0rd-Example!'
    }
}

Describe 'Merge-RequiredResourceAccess' {
    It 'preserves existing resources and adds only missing access entries' {
        $existing = @(
            @{
                ResourceAppId = 'existing-resource'
                ResourceAccess = @(
                    @{ Id = 'existing-role'; Type = 'Role' }
                )
            },
            @{
                ResourceAppId = 'exchange-resource'
                ResourceAccess = @(
                    @{ Id = 'existing-scope'; Type = 'Scope' }
                )
            }
        )

        $required = @(
            @{
                ResourceAppId = 'exchange-resource'
                ResourceAccess = @(
                    @{ Id = 'existing-scope'; Type = 'Scope' },
                    @{ Id = 'new-role'; Type = 'Role' }
                )
            }
        )

        $result = @(Merge-RequiredResourceAccess -Existing $existing -Required $required)

        $result.Count | Should -Be 2
        ($result | Where-Object ResourceAppId -eq 'existing-resource').ResourceAccess.Count | Should -Be 1
        ($result | Where-Object ResourceAppId -eq 'exchange-resource').ResourceAccess.Count | Should -Be 2
    }
}

Describe 'Get-BitTitanPermissionSet' {
    It 'returns the expected Exchange Online resource-access model' {
        $exchangeServicePrincipal = [PSCustomObject]@{
            AppId = '00000002-0000-0ff1-ce00-000000000000'
            Oauth2PermissionScopes = @(
                [PSCustomObject]@{ Id = 'scope-ews'; Value = 'EWS.AccessAsUser.All' }
            )
            AppRoles = @(
                [PSCustomObject]@{ Id = 'role-full-access'; Value = 'full_access_as_app' },
                [PSCustomObject]@{ Id = 'role-manage-as-app'; Value = 'Exchange.ManageAsApp' }
            )
        }

        $result = Get-BitTitanPermissionSet -ExchangeServicePrincipal $exchangeServicePrincipal

        $result.DelegatedScopes.Count | Should -Be 1
        $result.ApplicationRoles.Count | Should -Be 2
        $result.RequiredResourceAccess[0].ResourceAccess.Count | Should -Be 3
    }
}

Describe 'Get-ConfigurationSummary' {
    It 'does not add a client-secret value to normal metadata' {
        $summary = Get-ConfigurationSummary `
            -TenantId 'tenant-id' `
            -Application ([PSCustomObject]@{ DisplayName = 'BitTitan-Migration'; AppId = 'app-id'; Id = 'app-object-id' }) `
            -ServicePrincipal ([PSCustomObject]@{ Id = 'service-principal-id' }) `
            -ServiceAccountUpn 'S-BitTitanMig@contoso.onmicrosoft.com' `
            -ServiceAccountCreated $true `
            -ReusedApplication $false `
            -ClientSecretExpiresOn ([datetime]'2027-01-01') `
            -ConfigurationSummaryPath 'C:\output\summary.json'

        $summary.PSObject.Properties.Name | Should -Not -Contain 'ClientSecretValue'
        $summary.ApplicationId | Should -Be 'app-id'
    }
}
