<#
.SYNOPSIS
Sets up OfficeAgent for Copilot Studio in one run: the Entra app registrations, admin consent,
the Azure deployment, and the values to paste into Copilot Studio's MCP wizard.

.DESCRIPTION
Needs the Azure CLI (az), signed in with `az login` as someone who can create app registrations
and deploy to the subscription. Granting admin consent needs a Global, Application or Cloud
Application Administrator; without one, the script prints the consent link to send to one.

Running it again reuses the app registrations it created and redeploys with the new parameters.
Each run adds a client secret to the Copilot Studio app, and to the API app unless
-CredentialType ManagedIdentity is used; delete old ones under Certificates & secrets.

-MaxReplicas above 1 and -KeepReceipts give the server's managed identity access to the storage
account, which needs Owner or User Access Administrator on the resource group.

.EXAMPLE
./setup.ps1 -ResourceGroup officeagent -Location westeurope `
    -OutputFolder "https://contoso.sharepoint.com/sites/legal/Shared Documents/OfficeAgent" `
    -TemplatesFolder "https://contoso.sharepoint.com/sites/brand/Templates"

.EXAMPLE
./setup.ps1 -ResourceGroup officeagent -Location westeurope -DryRun
Prints every command it would run, and changes nothing.

.EXAMPLE
./setup.ps1 -ResourceGroup officeagent -Location westeurope -CredentialType ManagedIdentity -MaxReplicas 3 -KeepReceipts -ApplicationInsights
No secret on the API app: a federated credential trusts the server's managed identity. Three
instances, every write's receipt kept unchangeable for a year, and a trace span per tool call.

.EXAMPLE
./setup.ps1 -ResourceGroup officeagent -Location westeurope -ExtraAudience "api://auth-1234/<client-id>"
Also accepts tokens for the Microsoft 365 Copilot agent's single sign-on audience (deploy/m365).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $ResourceGroup,
    [Parameter(Mandatory = $true)] [string] $Location,
    [string] $Name = 'officeagent',
    [ValidateSet('Copilot', 'Full')] [string] $ToolProfile = 'Copilot',
    [string] $OutputFolder = '',
    [string] $TemplatesFolder = '',
    [string] $GraphBaseUrl = 'https://graph.microsoft.com/v1.0',
    [string[]] $ExtraAudience = @(),
    [switch] $RevisionAuthorFromActor,
    [ValidateSet('ClientSecret', 'ManagedIdentity')] [string] $CredentialType = 'ClientSecret',
    [ValidateRange(1, 10)] [int] $MaxReplicas = 1,
    [switch] $KeepReceipts,
    [switch] $ApplicationInsights,
    [switch] $RequireSensitivityLabel,
    [switch] $DryRun
)

$ErrorActionPreference = 'Stop'
$graphAppId = '00000003-0000-0000-c000-000000000000'
$graphRoot = $GraphBaseUrl -replace '/v1\.0/?$', ''
$template = Join-Path $PSScriptRoot 'main.bicep'
$work = Join-Path ([System.IO.Path]::GetTempPath()) ("officeagent-setup-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null

# A plain function, not an advanced one: az options such as -o reach $args as they are.
function Invoke-Az {
    $Arguments = [string[]]$args
    if ($DryRun) {
        Write-Host ("[dry run] az " + ($Arguments -join ' '))
        return '00000000-0000-0000-0000-000000000000'
    }
    $output = & az @Arguments
    if ($LASTEXITCODE -ne 0) { throw "az $($Arguments[0]) $($Arguments[1]) failed (exit $LASTEXITCODE)." }
    return $output
}

function Write-Body([string] $FileName, $Value) {
    $path = Join-Path $work $FileName
    # UTF-8 without a byte order mark, which Windows PowerShell's Set-Content would add.
    [System.IO.File]::WriteAllText($path, (ConvertTo-Json -InputObject $Value -Depth 10), (New-Object System.Text.UTF8Encoding $false))
    return "@$path"
}

function Get-OrCreateApp([string] $DisplayName) {
    $existing = if ($DryRun) { '' } else { & az ad app list --display-name $DisplayName --query '[0].appId' -o tsv }
    if ($existing) {
        Write-Host "Reusing app registration $DisplayName ($existing)."
        return $existing
    }
    Write-Host "Creating app registration $DisplayName."
    return (Invoke-Az ad app create --display-name $DisplayName --sign-in-audience AzureADMyOrg --query appId -o tsv)
}

function Get-ObjectId([string] $AppId) {
    return (Invoke-Az ad app show --id $AppId --query id -o tsv)
}

function Confirm-ServicePrincipal([string] $AppId) {
    $existing = if ($DryRun) { '' } else { & az ad sp list --filter "appId eq '$AppId'" --query '[0].id' -o tsv }
    if (-not $existing) { Invoke-Az ad sp create --id $AppId --query id -o tsv | Out-Null }
}

function Get-GraphScopeId([string] $Value) {
    if ($DryRun) { return '00000000-0000-0000-0000-000000000000' }
    $id = & az ad sp show --id $graphAppId --query "oauth2PermissionScopes[?value=='$Value'].id | [0]" -o tsv
    if (-not $id) { throw "Microsoft Graph has no delegated permission named $Value in this cloud." }
    return $id
}

function Grant-AdminConsent([string] $AppId, [string] $TenantId) {
    if ($DryRun) { Write-Host "[dry run] az ad app permission admin-consent --id $AppId"; return $true }
    & az ad app permission admin-consent --id $AppId 2>$null
    if ($LASTEXITCODE -eq 0) { return $true }
    Write-Warning "Admin consent for $AppId needs an administrator. Send them this link:"
    Write-Host "  $($script:loginEndpoint)$TenantId/adminconsent?client_id=$AppId"
    return $false
}

try {
    if (-not $DryRun -and -not (Get-Command az -ErrorAction SilentlyContinue)) {
        throw 'The Azure CLI (az) is not installed. See https://learn.microsoft.com/cli/azure/install-azure-cli'
    }
    $tenantId = Invoke-Az account show --query tenantId -o tsv
    $script:loginEndpoint = if ($DryRun) { 'https://login.microsoftonline.com/' } else { & az cloud show --query endpoints.activeDirectory -o tsv }
    if (-not $script:loginEndpoint.EndsWith('/')) { $script:loginEndpoint += '/' }

    # 1. The middle-tier API app: v2 tokens, the access_as_user scope, Graph delegated permissions.
    $apiAppId = Get-OrCreateApp "$Name-api"
    $apiObjectId = Get-ObjectId $apiAppId
    $scopeId = if ($DryRun) { '' } else { & az ad app show --id $apiAppId --query "api.oauth2PermissionScopes[?value=='access_as_user'].id | [0]" -o tsv }
    if (-not $scopeId) { $scopeId = [guid]::NewGuid().ToString() }
    $scope = @{
        id                      = $scopeId
        value                   = 'access_as_user'
        type                    = 'User'
        isEnabled               = $true
        adminConsentDisplayName = 'Edit documents as the signed-in user'
        adminConsentDescription = 'Lets OfficeAgent read and edit the documents the signed-in user can open in SharePoint and OneDrive, as that user.'
        userConsentDisplayName  = 'Edit your documents'
        userConsentDescription  = 'Lets OfficeAgent read and edit documents you can open, as you.'
    }
    $apiBody = @{
        identifierUris         = @("api://$apiAppId")
        api                    = @{ requestedAccessTokenVersion = 2; oauth2PermissionScopes = @($scope) }
        requiredResourceAccess = @(@{
            resourceAppId  = $graphAppId
            resourceAccess = @(
                @{ id = (Get-GraphScopeId 'Files.ReadWrite.All'); type = 'Scope' },
                @{ id = (Get-GraphScopeId 'User.Read'); type = 'Scope' }
            )
        })
    }
    Invoke-Az rest --method PATCH --uri "$graphRoot/v1.0/applications/$apiObjectId" --headers 'Content-Type=application/json' --body (Write-Body 'api.json' $apiBody) | Out-Null
    Confirm-ServicePrincipal $apiAppId
    # With a managed identity the API app gets a federated credential after the deployment instead.
    $apiSecret = ''
    if ($CredentialType -eq 'ClientSecret') {
        $apiSecret = Invoke-Az ad app credential reset --id $apiAppId --append --display-name 'officeagent-obo' --years 1 --query password -o tsv
    }

    # 2. The app Copilot Studio signs users in with. It may ask for access_as_user and nothing else.
    $clientAppId = Get-OrCreateApp "$Name-copilot-studio"
    $clientObjectId = Get-ObjectId $clientAppId
    $clientBody = @{
        requiredResourceAccess = @(@{
            resourceAppId  = $apiAppId
            resourceAccess = @(@{ id = $scopeId; type = 'Scope' })
        })
    }
    Invoke-Az rest --method PATCH --uri "$graphRoot/v1.0/applications/$clientObjectId" --headers 'Content-Type=application/json' --body (Write-Body 'client.json' $clientBody) | Out-Null
    Confirm-ServicePrincipal $clientAppId
    $clientSecret = Invoke-Az ad app credential reset --id $clientAppId --append --display-name 'copilot-studio' --years 1 --query password -o tsv

    # Users are not asked to consent to the API when they sign in through the Copilot Studio app.
    # The whole api object is sent again: a PATCH replaces it, so a partial one would drop the scope.
    $preAuthorized = @{
        api = @{
            requestedAccessTokenVersion = 2
            oauth2PermissionScopes      = @($scope)
            preAuthorizedApplications   = @(@{ appId = $clientAppId; delegatedPermissionIds = @($scopeId) })
        }
    }
    Invoke-Az rest --method PATCH --uri "$graphRoot/v1.0/applications/$apiObjectId" --headers 'Content-Type=application/json' --body (Write-Body 'preauthorized.json' $preAuthorized) | Out-Null

    # 3. Admin consent for the Graph permissions.
    $consented = Grant-AdminConsent $apiAppId $tenantId

    # 4. The deployment. The API secret goes straight into it and is never printed.
    Invoke-Az group create --name $ResourceGroup --location $Location --query id -o tsv | Out-Null
    $parameters = @{
        '$schema'      = 'https://schema.management.azure.com/schemas/2019-04-01/deploymentParameters.json#'
        contentVersion = '1.0.0.0'
        parameters     = @{
            name                    = @{ value = $Name }
            apiClientId             = @{ value = $apiAppId }
            apiClientSecret         = @{ value = $apiSecret }
            toolProfile             = @{ value = $ToolProfile }
            outputFolder            = @{ value = $OutputFolder }
            templatesFolder         = @{ value = $TemplatesFolder }
            graphBaseUrl            = @{ value = $GraphBaseUrl }
            extraAudiences          = @{ value = @($ExtraAudience) }
            revisionAuthorFromActor = @{ value = [bool]$RevisionAuthorFromActor }
            credentialType          = @{ value = $CredentialType }
            maxReplicas             = @{ value = $MaxReplicas }
            keepReceipts            = @{ value = [bool]$KeepReceipts }
            applicationInsights     = @{ value = [bool]$ApplicationInsights }
            requireSensitivityLabel = @{ value = [bool]$RequireSensitivityLabel }
        }
    }
    $parameterFile = (Write-Body 'parameters.json' $parameters).Substring(1)
    $outputs = Invoke-Az deployment group create --resource-group $ResourceGroup --name "officeagent-setup" `
        --template-file $template --parameters "@$parameterFile" --query properties.outputs -o json
    # The parameter file holds the API secret: remove it as soon as the deployment has it.
    try { Remove-Item -Path $parameterFile -Force -ErrorAction Stop } catch { Write-Warning "Delete ${parameterFile}: it holds the API app's secret." }

    if ($DryRun) {
        $values = @{
            serverUrl = 'https://<server>/'; authorizationUrl = '<authorization-url>'; tokenUrl = '<token-url>'
            scopes = "api://$apiAppId/access_as_user openid profile offline_access"
            issuer = '<issuer>'; subject = '<managed-identity-object-id>'; audience = 'api://AzureADTokenExchange'
        }
    }
    else {
        $parsed = ($outputs -join "`n") | ConvertFrom-Json
        $values = @{
            serverUrl        = $parsed.serverUrl.value
            authorizationUrl = $parsed.authorizationUrl.value
            tokenUrl         = $parsed.tokenUrl.value
            scopes           = $parsed.scopes.value
            issuer           = $parsed.federatedCredentialIssuer.value
            subject          = $parsed.federatedCredentialSubject.value
            audience         = $parsed.federatedCredentialAudience.value
        }
    }

    # 5. With a managed identity: the API app trusts tokens the deployment's identity gets, in
    # place of a secret. Added once; a rerun with the same identity finds it.
    if ($CredentialType -eq 'ManagedIdentity') {
        $existing = if ($DryRun) { '' } else { Invoke-Az ad app federated-credential list --id $apiAppId --query "[?subject=='$($values.subject)'].name | [0]" -o tsv }
        if (-not $existing) {
            $federated = @{
                name        = "$Name-managed-identity"
                issuer      = $values.issuer
                subject     = $values.subject
                audiences   = @($values.audience)
                description = 'The OfficeAgent server proves it is this app with its managed identity.'
            }
            Invoke-Az ad app federated-credential create --id $apiAppId --parameters "@$((Write-Body 'federated.json' $federated).Substring(1))" --query name -o tsv | Out-Null
        }
    }

    Write-Host ''
    Write-Host 'OfficeAgent is deployed. In Copilot Studio, open your agent > Tools > Add a tool > New tool > Model Context Protocol, and enter:'
    Write-Host ''
    Write-Host "  Server name         OfficeAgent"
    Write-Host "  Server description  Edits and creates Word, PowerPoint and Excel documents in SharePoint and OneDrive"
    Write-Host "  Server URL          $($values.serverUrl)"
    Write-Host "  Authentication      OAuth 2.0 > Manual"
    Write-Host "  Client ID           $clientAppId"
    Write-Host "  Client secret       $clientSecret"
    Write-Host "  Authorization URL   $($values.authorizationUrl)"
    Write-Host "  Token URL           $($values.tokenUrl)"
    Write-Host "  Refresh URL         $($values.tokenUrl)"
    Write-Host "  Scopes              $($values.scopes)"
    Write-Host ''
    Write-Host 'The client secret is shown once. Paste it into the wizard; it is not stored anywhere else.'
    Write-Host 'After you select Create, copy the Redirect URL the wizard shows and run:'
    Write-Host ''
    Write-Host "  az ad app update --id $clientAppId --web-redirect-uris <redirect-url>"
    Write-Host ''
    if (-not $consented) { Write-Host 'Then ask an administrator to open the consent link above.' }
}
finally {
    try { Remove-Item -Path $work -Recurse -Force -ErrorAction Stop } catch { Write-Verbose "Could not remove $work." }
}
