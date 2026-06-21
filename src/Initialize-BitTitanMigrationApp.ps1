#requires -Version 7.2
#requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Applications, Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.Identity.SignIns

<#+
.SYNOPSIS
Creates and configures a Microsoft Entra application and optional service account for BitTitan MigrationWiz.

.DESCRIPTION
This script creates or reuses a single-tenant Microsoft Entra application, its service principal,
required Office 365 Exchange Online API permissions, and an optional service account. It can also
create a time-bound client secret and grant tenant-wide delegated consent for EWS.AccessAsUser.All.

The script is intentionally destructive/configurational: it creates directory objects, permissions,
and credentials. Review the migration scenario and BitTitan documentation before execution.

The client secret is never written to the log or configuration-summary JSON. Plaintext CSV export
is disabled by default and requires -ExportPlainTextSecretToCsv.

.NOTES
PowerShell: 7.2+
Modules: Microsoft.Graph.Authentication, Microsoft.Graph.Applications, Microsoft.Graph.Users,
         Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.Identity.SignIns

.LINK
https://help.bittitan.com/
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [ValidatePattern('^[A-Za-z0-9][A-Za-z0-9.-]*[A-Za-z0-9]$')]
    [string]$ServiceAccountDomain,

    [ValidatePattern('^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$')]
    [string]$ServiceAccountAlias = 'S-BitTitanMig',

    [ValidateNotNullOrEmpty()]
    [string]$ServiceAccountDisplayName = 'BitTitan Migration Service Account',

    [ValidateNotNullOrEmpty()]
    [string]$ServiceAccountGivenName = 'BitTitan',

    [ValidateNotNullOrEmpty()]
    [string]$ServiceAccountSurname = 'Migration',

    [ValidatePattern('^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$')]
    [string]$ServiceAccountMailNickname = 'SBitTitanMig',

    [SecureString]$ServiceAccountPassword,

    [switch]$SkipServiceAccount,

    [switch]$ReuseExistingServiceAccount,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$ApplicationDisplayName = 'BitTitan-Migration',

    [switch]$ReuseExistingApplication,

    [bool]$EnablePublicClientFlows = $true,

    [bool]$GrantDelegatedAdminConsent = $true,

    [switch]$SkipClientSecret,

    [ValidateRange(1, 24)]
    [int]$ClientSecretValidityMonths = 12,

    [ValidateNotNullOrEmpty()]
    [string]$ClientSecretDisplayName = 'MigrationWiz-ClientSecret',

    [switch]$ExportPlainTextSecretToCsv,

    [string]$SecretExportPath,

    [switch]$PassThruSecret,

    [ValidateNotNullOrEmpty()]
    [string]$OutputPath = (Join-Path -Path (Get-Location) -ChildPath 'output'),

    [switch]$KeepGraphConnection
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ExchangeOnlineResourceAppId = '00000002-0000-0ff1-ce00-000000000000'
$script:LogPath = $null

function Assert-RequiredCommand {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$Name
    )

    foreach ($commandName in $Name) {
        if (-not (Get-Command -Name $commandName -ErrorAction SilentlyContinue)) {
            throw "Required Microsoft Graph command '$commandName' was not found. Install or update the required Microsoft.Graph modules."
        }
    }
}

function Write-Log {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('INFO', 'WARN', 'ERROR')]
        [string]$Level,

        [Parameter(Mandatory)]
        [string]$Message
    )

    $timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss K')
    $line = "[$timestamp] [$Level] $Message"

    switch ($Level) {
        'INFO' { Write-Verbose $line }
        'WARN' { Write-Warning $line }
        'ERROR' { Write-Error $line }
    }

    if ($script:LogPath) {
        Add-Content -LiteralPath $script:LogPath -Value $line -Encoding utf8
    }
}

function Invoke-WithRetry {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [scriptblock]$ScriptBlock,

        [Parameter(Mandatory)]
        [string]$Operation,

        [ValidateRange(1, 6)]
        [int]$MaxAttempts = 4
    )

    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            return & $ScriptBlock
        }
        catch {
            $message = $_.Exception.Message
            $isTransient = $message -match '(?i)429|throttl|timeout|temporar|503|504|service unavailable|gateway'

            if (-not $isTransient -or $attempt -eq $MaxAttempts) {
                throw
            }

            $delaySeconds = [Math]::Min(30, [Math]::Pow(2, $attempt))
            Write-Log -Level WARN -Message "$Operation failed on attempt $attempt of $MaxAttempts. Retrying in $delaySeconds seconds. Error: $message"
            Start-Sleep -Seconds $delaySeconds
        }
    }
}

function ConvertFrom-SecureStringToPlainText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [SecureString]$SecureString
    )

    $bstr = [IntPtr]::Zero
    try {
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
        return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    }
    finally {
        if ($bstr -ne [IntPtr]::Zero) {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
        }
    }
}

function ConvertTo-ODataStringLiteral {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Value
    )

    return $Value.Replace("'", "''")
}

function Get-BitTitanPermissionSet {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object]$ExchangeServicePrincipal
    )

    $requiredDelegatedScopeNames = @('EWS.AccessAsUser.All')
    $requiredApplicationRoleNames = @('full_access_as_app', 'Exchange.ManageAsApp')

    $delegatedScopes = @()
    foreach ($scopeName in $requiredDelegatedScopeNames) {
        $scope = @($ExchangeServicePrincipal.Oauth2PermissionScopes | Where-Object { $_.Value -eq $scopeName })
        if ($scope.Count -ne 1) {
            throw "The required Exchange Online delegated permission '$scopeName' could not be resolved. Verify the Office 365 Exchange Online service principal."
        }
        $delegatedScopes += $scope[0]
    }

    $applicationRoles = @()
    foreach ($roleName in $requiredApplicationRoleNames) {
        $role = @($ExchangeServicePrincipal.AppRoles | Where-Object { $_.Value -eq $roleName })
        if ($role.Count -ne 1) {
            throw "The required Exchange Online application permission '$roleName' could not be resolved. Verify the Office 365 Exchange Online service principal."
        }
        $applicationRoles += $role[0]
    }

    $resourceAccess = @()
    foreach ($scope in $delegatedScopes) {
        $resourceAccess += @{
            Id   = $scope.Id
            Type = 'Scope'
        }
    }

    foreach ($role in $applicationRoles) {
        $resourceAccess += @{
            Id   = $role.Id
            Type = 'Role'
        }
    }

    return [PSCustomObject]@{
        DelegatedScopes = $delegatedScopes
        ApplicationRoles = $applicationRoles
        RequiredResourceAccess = @(
            @{
                ResourceAppId  = $ExchangeServicePrincipal.AppId
                ResourceAccess = $resourceAccess
            }
        )
    }
}

function Merge-RequiredResourceAccess {
    [CmdletBinding()]
    param(
        [object[]]$Existing,

        [Parameter(Mandatory)]
        [object[]]$Required
    )

    $merged = @()

    foreach ($existingEntry in @($Existing | Where-Object { $null -ne $_ })) {
        $existingResourceAccess = @()
        foreach ($access in @($existingEntry.ResourceAccess)) {
            $existingResourceAccess += @{
                Id   = $access.Id
                Type = $access.Type
            }
        }

        $merged += @{
            ResourceAppId  = $existingEntry.ResourceAppId
            ResourceAccess = $existingResourceAccess
        }
    }

    foreach ($requiredEntry in $Required) {
        $target = @($merged | Where-Object { $_.ResourceAppId -eq $requiredEntry.ResourceAppId })

        if ($target.Count -eq 0) {
            $newResourceAccess = @()
            foreach ($access in @($requiredEntry.ResourceAccess)) {
                $newResourceAccess += @{
                    Id   = $access.Id
                    Type = $access.Type
                }
            }

            $merged += @{
                ResourceAppId  = $requiredEntry.ResourceAppId
                ResourceAccess = $newResourceAccess
            }
            continue
        }

        foreach ($requiredAccess in @($requiredEntry.ResourceAccess)) {
            $exists = @($target[0].ResourceAccess | Where-Object {
                $_.Id -eq $requiredAccess.Id -and $_.Type -eq $requiredAccess.Type
            })

            if ($exists.Count -eq 0) {
                $target[0].ResourceAccess += @{
                    Id   = $requiredAccess.Id
                    Type = $requiredAccess.Type
                }
            }
        }
    }

    return $merged
}

function Get-ServiceAccountUpn {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Alias,

        [Parameter(Mandatory)]
        [string]$Domain
    )

    return "$Alias@$Domain"
}

function Get-ConfigurationSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$TenantId,

        [Parameter(Mandatory)]
        [object]$Application,

        [Parameter(Mandatory)]
        [object]$ServicePrincipal,

        [string]$ServiceAccountUpn,

        [bool]$ServiceAccountCreated,

        [bool]$ReusedApplication,

        [Nullable[datetime]]$ClientSecretExpiresOn,

        [string]$ConfigurationSummaryPath
    )

    return [PSCustomObject]@{
        TenantId                 = $TenantId
        ApplicationDisplayName   = $Application.DisplayName
        ApplicationId            = $Application.AppId
        ApplicationObjectId      = $Application.Id
        ServicePrincipalObjectId = $ServicePrincipal.Id
        ServiceAccountUpn        = $ServiceAccountUpn
        ServiceAccountCreated    = $ServiceAccountCreated
        ReusedApplication        = $ReusedApplication
        ClientSecretExpiresOn    = $ClientSecretExpiresOn
        ConfigurationSummaryPath = $ConfigurationSummaryPath
    }
}

function Export-ConfigurationSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object]$Summary,

        [Parameter(Mandatory)]
        [string]$Path
    )

    $directory = Split-Path -Path $Path -Parent
    if (-not (Test-Path -LiteralPath $directory)) {
        New-Item -Path $directory -ItemType Directory -Force | Out-Null
    }

    $Summary | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $Path -Encoding utf8
}

function Get-GraphConnectionScopes {
    [CmdletBinding()]
    param()

    return @(
        'Application.ReadWrite.All',
        'AppRoleAssignment.ReadWrite.All',
        'DelegatedPermissionGrant.ReadWrite.All',
        'Domain.Read.All',
        'Organization.Read.All',
        'User.ReadWrite.All'
    )
}

if ($MyInvocation.InvocationName -ne '.') {
    $connectedByScript = $false
    $plainTextServiceAccountPassword = $null
    $createdSecretValue = $null

    try {
        if ($WhatIfPreference) {
            Write-Output ([PSCustomObject]@{
                PlannedAction              = 'Create or reuse BitTitan MigrationWiz application and optional service account'
                ServiceAccountDomain       = $ServiceAccountDomain
                ServiceAccountUpn          = if ($SkipServiceAccount) { $null } else { Get-ServiceAccountUpn -Alias $ServiceAccountAlias -Domain $ServiceAccountDomain }
                ApplicationDisplayName     = $ApplicationDisplayName
                EnablePublicClientFlows    = $EnablePublicClientFlows
                GrantDelegatedAdminConsent = $GrantDelegatedAdminConsent
                CreateClientSecret         = -not $SkipClientSecret
                OutputPath                 = $OutputPath
            })
            return
        }

        Assert-RequiredCommand -Name @(
            'Connect-MgGraph',
            'Disconnect-MgGraph',
            'Get-MgContext',
            'Get-MgDomain',
            'Get-MgOrganization',
            'Get-MgApplication',
            'New-MgApplication',
            'Update-MgApplication',
            'Add-MgApplicationPassword',
            'Get-MgServicePrincipal',
            'New-MgServicePrincipal',
            'Get-MgServicePrincipalAppRoleAssignment',
            'New-MgServicePrincipalAppRoleAssignment',
            'Get-MgOauth2PermissionGrant',
            'New-MgOauth2PermissionGrant',
            'Update-MgOauth2PermissionGrant',
            'Get-MgUser',
            'New-MgUser'
        )

        New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null
        $runTimestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
        $script:LogPath = Join-Path -Path $OutputPath -ChildPath "BitTitanMigrationApp-$runTimestamp.log"
        Write-Log -Level INFO -Message 'Starting BitTitan MigrationWiz application configuration.'

        $requiredScopes = Get-GraphConnectionScopes
        Connect-MgGraph -Scopes $requiredScopes -NoWelcome
        $connectedByScript = $true

        $context = Get-MgContext
        if (-not $context -or -not $context.Account) {
            throw 'Microsoft Graph sign-in was not established. Use an Entra administrator account and retry.'
        }

        Write-Log -Level INFO -Message "Connected to Microsoft Graph as $($context.Account)."

        $organization = @(Get-MgOrganization -All | Select-Object -First 1)
        if ($organization.Count -ne 1) {
            throw 'Could not retrieve exactly one Microsoft Entra organization object from the connected tenant.'
        }

        $tenantId = $organization[0].Id
        $availableDomains = @(Get-MgDomain -All)
        $selectedDomain = @($availableDomains | Where-Object { $_.Id -ieq $ServiceAccountDomain })

        if ($selectedDomain.Count -ne 1) {
            throw "The domain '$ServiceAccountDomain' was not found in the connected tenant. Use a verified tenant domain."
        }

        if (-not $selectedDomain[0].IsVerified) {
            throw "The domain '$ServiceAccountDomain' is not verified in the connected tenant. Choose a verified domain."
        }

        $serviceAccountUpn = if ($SkipServiceAccount) { $null } else { Get-ServiceAccountUpn -Alias $ServiceAccountAlias -Domain $ServiceAccountDomain }
        $serviceAccountCreated = $false

        if (-not $SkipServiceAccount) {
            $escapedUpn = ConvertTo-ODataStringLiteral -Value $serviceAccountUpn
            $existingServiceAccount = @(Get-MgUser -Filter "userPrincipalName eq '$escapedUpn'" -Property 'Id,DisplayName,UserPrincipalName')

            if ($existingServiceAccount.Count -gt 1) {
                throw "More than one user object was returned for '$serviceAccountUpn'. Resolve the directory inconsistency before continuing."
            }

            if ($existingServiceAccount.Count -eq 1) {
                if (-not $ReuseExistingServiceAccount) {
                    throw "A service account with UPN '$serviceAccountUpn' already exists. Use -ReuseExistingServiceAccount only after confirming it is the intended account."
                }

                Write-Log -Level INFO -Message "Reusing existing service account '$serviceAccountUpn'."
            }
            else {
                if (-not $ServiceAccountPassword) {
                    $ServiceAccountPassword = Read-Host -Prompt "Enter password for $serviceAccountUpn" -AsSecureString
                }

                if (-not $PSCmdlet.ShouldProcess($serviceAccountUpn, 'Create Microsoft Entra service account')) {
                    throw 'Service account creation was not approved.'
                }

                $plainTextServiceAccountPassword = ConvertFrom-SecureStringToPlainText -SecureString $ServiceAccountPassword
                $passwordProfile = @{
                    Password                      = $plainTextServiceAccountPassword
                    ForceChangePasswordNextSignIn = $false
                }

                Invoke-WithRetry -Operation "Create service account '$serviceAccountUpn'" -ScriptBlock {
                    New-MgUser -AccountEnabled `
                        -DisplayName $ServiceAccountDisplayName `
                        -GivenName $ServiceAccountGivenName `
                        -Surname $ServiceAccountSurname `
                        -UserPrincipalName $serviceAccountUpn `
                        -MailNickname $ServiceAccountMailNickname `
                        -PasswordProfile $passwordProfile | Out-Null
                }

                $serviceAccountCreated = $true
                Write-Log -Level INFO -Message "Created service account '$serviceAccountUpn'."
            }
        }

        $escapedApplicationName = ConvertTo-ODataStringLiteral -Value $ApplicationDisplayName
        $existingApplications = @(Get-MgApplication -Filter "displayName eq '$escapedApplicationName'" -Property 'Id,AppId,DisplayName,RequiredResourceAccess,IsFallbackPublicClient')

        if ($existingApplications.Count -gt 1) {
            throw "Multiple applications were found with display name '$ApplicationDisplayName'. Use a unique name or resolve the duplicates before continuing."
        }

        $reusedApplication = $false
        if ($existingApplications.Count -eq 1) {
            if (-not $ReuseExistingApplication) {
                throw "An application named '$ApplicationDisplayName' already exists. Use -ReuseExistingApplication only after validating its AppId and owners."
            }

            $application = $existingApplications[0]
            $reusedApplication = $true
            Write-Log -Level INFO -Message "Reusing existing application '$ApplicationDisplayName' with AppId '$($application.AppId)'."
        }
        else {
            if (-not $PSCmdlet.ShouldProcess($ApplicationDisplayName, 'Create Microsoft Entra application registration')) {
                throw 'Application creation was not approved.'
            }

            $application = Invoke-WithRetry -Operation "Create application '$ApplicationDisplayName'" -ScriptBlock {
                New-MgApplication -DisplayName $ApplicationDisplayName -SignInAudience 'AzureADMyOrg'
            }

            Write-Log -Level INFO -Message "Created application '$ApplicationDisplayName' with AppId '$($application.AppId)'."
        }

        $application = Get-MgApplication -ApplicationId $application.Id -Property 'Id,AppId,DisplayName,RequiredResourceAccess,IsFallbackPublicClient'

        $exchangeServicePrincipals = @(Get-MgServicePrincipal -Filter "appId eq '$script:ExchangeOnlineResourceAppId'" -Property 'Id,AppId,DisplayName,AppRoles,OAuth2PermissionScopes')
        if ($exchangeServicePrincipals.Count -ne 1) {
            throw 'Could not resolve exactly one Office 365 Exchange Online service principal in the connected tenant.'
        }

        $exchangeServicePrincipal = $exchangeServicePrincipals[0]
        $permissionSet = Get-BitTitanPermissionSet -ExchangeServicePrincipal $exchangeServicePrincipal
        $mergedRequiredResourceAccess = @(Merge-RequiredResourceAccess -Existing $application.RequiredResourceAccess -Required $permissionSet.RequiredResourceAccess)

        if (-not $PSCmdlet.ShouldProcess($ApplicationDisplayName, 'Configure Exchange Online API permission requirements and public-client setting')) {
            throw 'Application configuration was not approved.'
        }

        Invoke-WithRetry -Operation "Update application '$ApplicationDisplayName' permission requirements" -ScriptBlock {
            Update-MgApplication -ApplicationId $application.Id -BodyParameter @{
                RequiredResourceAccess = $mergedRequiredResourceAccess
                IsFallbackPublicClient = $EnablePublicClientFlows
            }
        }

        Write-Log -Level INFO -Message "Configured required Exchange Online permissions. Public client flows enabled: $EnablePublicClientFlows."

        $applicationServicePrincipals = @(Get-MgServicePrincipal -Filter "appId eq '$($application.AppId)'" -Property 'Id,AppId,DisplayName')
        if ($applicationServicePrincipals.Count -gt 1) {
            throw "Multiple service principals were found for AppId '$($application.AppId)'. Resolve the duplication before continuing."
        }

        if ($applicationServicePrincipals.Count -eq 1) {
            $applicationServicePrincipal = $applicationServicePrincipals[0]
            Write-Log -Level INFO -Message "Using existing service principal '$($applicationServicePrincipal.Id)'."
        }
        else {
            if (-not $PSCmdlet.ShouldProcess($ApplicationDisplayName, 'Create service principal')) {
                throw 'Service principal creation was not approved.'
            }

            $applicationServicePrincipal = Invoke-WithRetry -Operation "Create service principal for '$ApplicationDisplayName'" -ScriptBlock {
                New-MgServicePrincipal -AppId $application.AppId
            }
            Write-Log -Level INFO -Message "Created service principal '$($applicationServicePrincipal.Id)'."
        }

        $existingAppRoleAssignments = @(Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $applicationServicePrincipal.Id -All)
        foreach ($appRole in $permissionSet.ApplicationRoles) {
            $assignmentExists = @($existingAppRoleAssignments | Where-Object {
                $_.ResourceId -eq $exchangeServicePrincipal.Id -and $_.AppRoleId -eq $appRole.Id
            })

            if ($assignmentExists.Count -gt 0) {
                Write-Log -Level INFO -Message "Application permission '$($appRole.Value)' is already granted."
                continue
            }

            if (-not $PSCmdlet.ShouldProcess($ApplicationDisplayName, "Grant Exchange Online application permission '$($appRole.Value)'")) {
                throw "Granting application permission '$($appRole.Value)' was not approved."
            }

            Invoke-WithRetry -Operation "Grant application permission '$($appRole.Value)'" -ScriptBlock {
                New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $applicationServicePrincipal.Id `
                    -PrincipalId $applicationServicePrincipal.Id `
                    -ResourceId $exchangeServicePrincipal.Id `
                    -AppRoleId $appRole.Id | Out-Null
            }
            Write-Log -Level INFO -Message "Granted Exchange Online application permission '$($appRole.Value)'."
        }

        if ($GrantDelegatedAdminConsent) {
            $delegatedScopeValues = @($permissionSet.DelegatedScopes | ForEach-Object { $_.Value })
            $desiredScopeString = ($delegatedScopeValues | Sort-Object -Unique) -join ' '
            $existingConsentGrants = @(Get-MgOauth2PermissionGrant -Filter "clientId eq '$($applicationServicePrincipal.Id)' and resourceId eq '$($exchangeServicePrincipal.Id)' and consentType eq 'AllPrincipals'" -All)

            if ($existingConsentGrants.Count -gt 1) {
                throw "Multiple tenant-wide delegated consent grants were found for '$ApplicationDisplayName' and Exchange Online. Review and consolidate them before continuing."
            }

            if ($existingConsentGrants.Count -eq 1) {
                $existingScopeValues = @($existingConsentGrants[0].Scope -split ' ' | Where-Object { $_ })
                $combinedScopeString = (@($existingScopeValues + $delegatedScopeValues) | Sort-Object -Unique) -join ' '

                if ($combinedScopeString -ne $existingConsentGrants[0].Scope) {
                    if (-not $PSCmdlet.ShouldProcess($ApplicationDisplayName, "Update tenant-wide delegated consent to include '$desiredScopeString'")) {
                        throw 'Delegated consent update was not approved.'
                    }

                    Invoke-WithRetry -Operation 'Update delegated admin consent' -ScriptBlock {
                        Update-MgOauth2PermissionGrant -OAuth2PermissionGrantId $existingConsentGrants[0].Id -BodyParameter @{ Scope = $combinedScopeString } | Out-Null
                    }
                    Write-Log -Level INFO -Message "Updated delegated admin consent: $combinedScopeString."
                }
                else {
                    Write-Log -Level INFO -Message "Delegated admin consent '$desiredScopeString' is already present."
                }
            }
            else {
                if (-not $PSCmdlet.ShouldProcess($ApplicationDisplayName, "Grant tenant-wide delegated consent '$desiredScopeString'")) {
                    throw 'Delegated consent grant was not approved.'
                }

                Invoke-WithRetry -Operation 'Grant delegated admin consent' -ScriptBlock {
                    New-MgOauth2PermissionGrant -BodyParameter @{
                        ClientId     = $applicationServicePrincipal.Id
                        ConsentType  = 'AllPrincipals'
                        ResourceId   = $exchangeServicePrincipal.Id
                        Scope        = $desiredScopeString
                    } | Out-Null
                }
                Write-Log -Level INFO -Message "Granted delegated admin consent: $desiredScopeString."
            }
        }
        else {
            Write-Log -Level WARN -Message 'Delegated admin consent was skipped. The required delegated scope remains configured but has not been tenant-wide consented by this script.'
        }

        $clientSecretExpiresOn = $null
        if (-not $SkipClientSecret) {
            if (-not $PSCmdlet.ShouldProcess($ApplicationDisplayName, "Create client secret '$ClientSecretDisplayName'")) {
                throw 'Client secret creation was not approved.'
            }

            $clientSecretExpiresOn = (Get-Date).ToUniversalTime().AddMonths($ClientSecretValidityMonths)
            $secret = Invoke-WithRetry -Operation "Create client secret '$ClientSecretDisplayName'" -ScriptBlock {
                Add-MgApplicationPassword -ApplicationId $application.Id -PasswordCredential @{
                    DisplayName = $ClientSecretDisplayName
                    EndDateTime = $clientSecretExpiresOn
                }
            }
            $createdSecretValue = $secret.SecretText
            Write-Log -Level INFO -Message "Created client secret '$ClientSecretDisplayName' that expires on $clientSecretExpiresOn. The secret value is not written to logs or metadata."
        }

        $summaryPath = Join-Path -Path $OutputPath -ChildPath "BitTitanMigrationApp-ConfigurationSummary-$runTimestamp.json"
        $summary = Get-ConfigurationSummary `
            -TenantId $tenantId `
            -Application $application `
            -ServicePrincipal $applicationServicePrincipal `
            -ServiceAccountUpn $serviceAccountUpn `
            -ServiceAccountCreated $serviceAccountCreated `
            -ReusedApplication $reusedApplication `
            -ClientSecretExpiresOn $clientSecretExpiresOn `
            -ConfigurationSummaryPath $summaryPath

        Export-ConfigurationSummary -Summary $summary -Path $summaryPath
        Write-Log -Level INFO -Message "Configuration metadata saved to '$summaryPath'."

        if ($ExportPlainTextSecretToCsv) {
            if ([string]::IsNullOrWhiteSpace($createdSecretValue)) {
                throw 'Plaintext secret export was requested, but no client secret was created. Remove -SkipClientSecret and rerun, or do not request secret export.'
            }

            if ([string]::IsNullOrWhiteSpace($SecretExportPath)) {
                $SecretExportPath = Join-Path -Path $OutputPath -ChildPath "BitTitanMigrationApp-Secret-$runTimestamp.csv"
            }

            $secretExportDirectory = Split-Path -Path $SecretExportPath -Parent
            if (-not (Test-Path -LiteralPath $secretExportDirectory)) {
                New-Item -Path $secretExportDirectory -ItemType Directory -Force | Out-Null
            }

            [PSCustomObject]@{
                TenantId          = $tenantId
                ClientId          = $application.AppId
                ClientSecretValue = $createdSecretValue
                ServiceAccount    = $serviceAccountUpn
                SecretExpiresOn   = $clientSecretExpiresOn
            } | Export-Csv -LiteralPath $SecretExportPath -NoTypeInformation -Encoding utf8

            Write-Warning "A plaintext client-secret CSV was written to '$SecretExportPath'. Store it only in an approved secret manager and delete the file immediately after secure storage."
        }

        if (-not [string]::IsNullOrWhiteSpace($createdSecretValue)) {
            if ($PassThruSecret) {
                $summary | Add-Member -NotePropertyName ClientSecretValue -NotePropertyValue $createdSecretValue
            }
            else {
                Write-Warning 'The client secret value is displayed once below. Store it only in an approved secret manager. It is not logged or saved to the configuration-summary JSON.'
                Write-Host "Client secret value: $createdSecretValue" -ForegroundColor Yellow
            }
        }

        Write-Log -Level INFO -Message 'BitTitan MigrationWiz application configuration completed successfully.'
        $summary
    }
    catch {
        $errorMessage = $_.Exception.Message
        if ($script:LogPath) {
            Add-Content -LiteralPath $script:LogPath -Value "[$((Get-Date).ToString('yyyy-MM-dd HH:mm:ss K'))] [ERROR] $errorMessage" -Encoding utf8
        }
        throw
    }
    finally {
        $plainTextServiceAccountPassword = $null
        $createdSecretValue = $null

        if ($connectedByScript -and -not $KeepGraphConnection) {
            Disconnect-MgGraph | Out-Null
        }
    }
}
