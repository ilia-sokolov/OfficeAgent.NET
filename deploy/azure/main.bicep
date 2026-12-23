// OfficeAgent.NET MCP server on Azure Container Apps, for Copilot Studio, Microsoft 365 Copilot
// and other hosted clients. Acts as the signed-in user against SharePoint through On-Behalf-Of.
// See README.md. After changing this file, regenerate azuredeploy.json:
//   az bicep build --file deploy/azure/main.bicep --outfile deploy/azure/azuredeploy.json

@description('Region for every resource.')
param location string = resourceGroup().location

@description('Base name for the resources. Lowercase letters, digits and hyphens.')
@minLength(3)
@maxLength(20)
param name string = 'officeagent'

@description('Server image. Pin an exact version; review release notes before moving it.')
param image string = 'ghcr.io/ilia-sokolov/officeagent-mcp:1.5.0'

@description('Run the renderer image in its own internal container app, so the full and Edit profiles get render_document and render_preview. The Copilot profile has no render tools.')
param rendering bool = false

@description('Renderer image, at the same version as the server image.')
param rendererImage string = 'ghcr.io/ilia-sokolov/officeagent-renderer:1.5.0'

@secure()
@description('Key the server sends the renderer. Generated for each deployment unless given.')
param rendererKey string = newGuid()

@description('Entra tenant of the signed-in users.')
param tenantId string = subscription().tenantId

@description('Application (client) id of the middle-tier API app registration.')
param apiClientId string

@description('How the server proves it is the API app in the On-Behalf-Of exchange. ClientSecret: a secret, from apiClientSecret or Key Vault. ManagedIdentity: a federated credential on the app registration that trusts this deployment\'s managed identity, so there is no secret (see the federatedCredential outputs).')
@allowed([ 'ClientSecret', 'ManagedIdentity' ])
param credentialType string = 'ClientSecret'

@description('Client secret of that app registration, used for the On-Behalf-Of exchange. Leave empty with keyVaultSecretUri or credentialType ManagedIdentity.')
@secure()
param apiClientSecret string = ''

@description('Key Vault secret URI holding the client secret, such as https://myvault.vault.azure.net/secrets/officeagent-api. The vault must use Azure RBAC and be in this resource group; the server identity is given Key Vault Secrets User on it, which needs Owner or User Access Administrator. Used instead of apiClientSecret.')
param keyVaultSecretUri string = ''

@description('Connection id agents address documents under.')
param connectionId string = 'sharepoint'

@description('Instances kept running. 0 saves money, and the first call after idle starts slowly.')
@minValue(0)
@maxValue(10)
param minReplicas int = 1

@description('Most instances to run. Above 1, the server runs stateless and keeps registrations in Blob Storage so every instance resolves the same ids. Granting the identity access to that storage needs Owner or User Access Administrator on the resource group.')
@minValue(1)
@maxValue(10)
param maxReplicas int = 1

@description('Copy every committed receipt into a Blob container with a time-based retention policy, so the record of each write cannot be changed or deleted for receiptRetentionDays. Needs Owner or User Access Administrator on the resource group.')
param keepReceipts bool = false

@description('Days each receipt is kept unchangeable. The policy starts unlocked; lock it in the portal once agreed.')
@minValue(1)
@maxValue(146000)
param receiptRetentionDays int = 365

@description('Send one trace span per tool call (tool, connection, outcome, user object id; no document content) to a new Application Insights resource.')
param applicationInsights bool = false

@description('Subnet for the Container Apps environment, to run inside your virtual network: a resource id of an empty /23 or larger subnet. Empty: no virtual network.')
param infrastructureSubnetId string = ''

@description('With a subnet: reach the server only from inside the virtual network.')
param internalOnly bool = false

@description('Who may use which connection, by Entra group object id or app role: [ { connectionId, readGroups: [], writeGroups: [] } ]. Read groups read and preview; write groups also save and create. Once any rule is set, a connection without one is closed. Empty: every signed-in user may use every connection, as themselves.')
param accessRules array = []

@description('Refuse to make documents from templates that carry no Microsoft Purview sensitivity label.')
param requireSensitivityLabel bool = false

@description('Author tracked changes and comments with the signed-in user\'s display name.')
param revisionAuthorFromActor bool = false

@description('Tools to publish. Copilot: ten job-shaped tools for Copilot Studio and Microsoft 365 Copilot. Full: every tool, for coding agents and custom hosts. Edit: seven plan tools to open, read and edit documents, for coding agents that only edit.')
@allowed([ 'Copilot', 'Full', 'Edit' ])
param toolProfile string = 'Copilot'

@description('With toolProfile Copilot: revise_document and update_workbook save nothing themselves; Microsoft 365 Copilot shows the changes with Apply and Discard, and only Apply saves. Leave off for Copilot Studio, which does not show them.')
param reviewBeforeSave bool = false

@description('SharePoint folder for new copies and new documents, as a folder URL or a driveId/itemId pair. Empty: new copies are saved beside the source and nothing new is created.')
param outputFolder string = ''

@description('SharePoint folder holding the organization\'s templates, as a folder URL or a driveId/itemId pair. Added as a read-only connection named templates. Empty: no templates connection.')
param templatesFolder string = ''

@description('File extensions agents may open and save on the documents connection.')
param allowedExtensions array = [ '.docx', '.pptx', '.xlsx' ]

@description('More token audiences to accept, such as the application id of a Microsoft 365 Copilot agent that calls the server directly.')
param extraAudiences array = []

@description('Microsoft Graph base URL. Change for a sovereign cloud, for example https://graph.microsoft.us/v1.0.')
param graphBaseUrl string = 'https://graph.microsoft.com/v1.0'

@description('Audience of the managed identity token the federated credential accepts. Empty: the one for this cloud (api://AzureADTokenExchange, or the USGov or China variant).')
param federatedTokenAudience string = ''

var suffix = uniqueString(resourceGroup().id, name)
var share = 'officeagent-data'
var loginEndpoint = environment().authentication.loginEndpoint
var loginAuthority = endsWith(loginEndpoint, '/') ? take(loginEndpoint, length(loginEndpoint) - 1) : loginEndpoint
var issuer = '${loginEndpoint}${tenantId}/v2.0'
var graphScope = '${replace(graphBaseUrl, '/v1.0', '')}/.default'
var useManagedIdentity = credentialType == 'ManagedIdentity'
var useBlob = maxReplicas > 1 || keepReceipts
var tokenExchangeAudience = !empty(federatedTokenAudience)
  ? federatedTokenAudience
  : environment().name == 'AzureUSGovernment'
      ? 'api://AzureADTokenExchangeUSGov'
      : environment().name == 'AzureChinaCloud' ? 'api://AzureADTokenExchangeChina' : 'api://AzureADTokenExchange'
var blobEndpoint = storage.properties.primaryEndpoints.blob
var storageBlobDataContributor = 'ba92f5b4-2d11-453d-a403-e96b0029c9fe'
var keyVaultSecretsUser = '4633458b-17de-408a-b874-0445c86b69e6'
var useKeyVault = !useManagedIdentity && !empty(keyVaultSecretUri)
var keyVaultName = useKeyVault ? split(split(keyVaultSecretUri, '//')[1], '.')[0] : 'none'

// How each SharePoint connection proves it is the API app, and where it keeps registrations.
var credentials = [
  useManagedIdentity ? [
    { name: 'OfficeAgent__SharePointConnections__0__ManagedIdentityClientId', value: identity.properties.clientId }
    { name: 'OfficeAgent__SharePointConnections__0__FederatedTokenAudience', value: tokenExchangeAudience }
  ] : [ { name: 'OfficeAgent__SharePointConnections__0__ClientSecret', secretRef: 'api-client-secret' } ]
  useManagedIdentity ? [
    { name: 'OfficeAgent__SharePointConnections__1__ManagedIdentityClientId', value: identity.properties.clientId }
    { name: 'OfficeAgent__SharePointConnections__1__FederatedTokenAudience', value: tokenExchangeAudience }
  ] : [ { name: 'OfficeAgent__SharePointConnections__1__ClientSecret', secretRef: 'api-client-secret' } ]
]
var registrationStores = [
  maxReplicas > 1
    ? [ { name: 'OfficeAgent__SharePointConnections__0__RegistrationStoreUri', value: '${blobEndpoint}registrations' } ]
    : [ { name: 'OfficeAgent__SharePointConnections__0__RegistrationIndexPath', value: '/data/registrations.json' } ]
  maxReplicas > 1
    ? [ { name: 'OfficeAgent__SharePointConnections__1__RegistrationStoreUri', value: '${blobEndpoint}registrations' } ]
    : [ { name: 'OfficeAgent__SharePointConnections__1__RegistrationIndexPath', value: '/data/template-registrations.json' } ]
]

// Settings every SharePoint connection shares: the user's identity through On-Behalf-Of, and the
// cloud's Graph and login endpoints.
var documentsConnection = [
  { name: 'OfficeAgent__SharePointConnections__0__ConnectionId', value: connectionId }
  { name: 'OfficeAgent__SharePointConnections__0__AuthMode', value: 'onBehalfOf' }
  { name: 'OfficeAgent__SharePointConnections__0__TenantId', value: tenantId }
  { name: 'OfficeAgent__SharePointConnections__0__ClientId', value: apiClientId }
  { name: 'OfficeAgent__SharePointConnections__0__GraphBaseUrl', value: graphBaseUrl }
  { name: 'OfficeAgent__SharePointConnections__0__LoginAuthority', value: loginAuthority }
  { name: 'OfficeAgent__SharePointConnections__0__OnBehalfOfScope', value: graphScope }
]
var documentsCredential = credentials[0]
var documentsRegistrations = registrationStores[0]
var documentExtensions = [for (extension, index) in allowedExtensions: {
  name: 'OfficeAgent__SharePointConnections__0__AllowedExtensions__${index}'
  value: extension
}]
var outputSettings = empty(outputFolder) ? [] : [
  { name: 'OfficeAgent__AllowCreation', value: 'true' }
  { name: 'OfficeAgent__SharePointConnections__0__OutputFolder', value: outputFolder }
]
// Templates are read through their own read-only connection, so nothing an agent does can change one.
var templateExtensions = [ '.dotx', '.potx', '.xltx', '.docx', '.pptx', '.xlsx' ]
var templateExtensionSettings = [for (extension, index) in templateExtensions: {
  name: 'OfficeAgent__SharePointConnections__1__AllowedExtensions__${index}'
  value: extension
}]
var templatesConnection = empty(templatesFolder) ? [] : concat([
  { name: 'OfficeAgent__SharePointConnections__1__ConnectionId', value: 'templates' }
  { name: 'OfficeAgent__SharePointConnections__1__ReadOnly', value: 'true' }
  { name: 'OfficeAgent__SharePointConnections__1__TemplatesFolder', value: templatesFolder }
  { name: 'OfficeAgent__SharePointConnections__1__TemplateLocation', value: 'Organization' }
  { name: 'OfficeAgent__SharePointConnections__1__AuthMode', value: 'onBehalfOf' }
  { name: 'OfficeAgent__SharePointConnections__1__TenantId', value: tenantId }
  { name: 'OfficeAgent__SharePointConnections__1__ClientId', value: apiClientId }
  { name: 'OfficeAgent__SharePointConnections__1__GraphBaseUrl', value: graphBaseUrl }
  { name: 'OfficeAgent__SharePointConnections__1__LoginAuthority', value: loginAuthority }
  { name: 'OfficeAgent__SharePointConnections__1__OnBehalfOfScope', value: graphScope }
], templateExtensionSettings,
  credentials[1], registrationStores[1])
var serverSettings = [
  // Copilot Studio asks the user for every required input the model leaves out.
  { name: 'OfficeAgent__StrictToolSchemas', value: 'false' }
  // A retried call must not apply the same plan twice. The Copilot profile's tools build their
  // plan inside each call, so a snapshot cannot stop a retry there; under this setting they would
  // refuse every direct save. ReviewBeforeSave protects them instead: Apply carries the snapshot.
  { name: 'OfficeAgent__RequirePlanSnapshot', value: toolProfile == 'Copilot' ? 'false' : 'true' }
  { name: 'OfficeAgent__ReviewBeforeSave', value: string(reviewBeforeSave && toolProfile == 'Copilot') }
  { name: 'OfficeAgent__RevisionAuthorFromActor', value: string(revisionAuthorFromActor) }
  { name: 'OfficeAgent__ToolProfile', value: toolProfile }
  { name: 'OfficeAgent__RequireSensitivityLabel', value: string(requireSensitivityLabel) }
  // Easy Auth below refuses unauthenticated calls and sets this header, so it can be trusted;
  // it is read only when OfficeAgent__AccessRules are configured.
  { name: 'OfficeAgent__TrustEasyAuthPrincipal', value: 'true' }
  // DefaultAzureCredential uses this identity for Blob Storage.
  { name: 'AZURE_CLIENT_ID', value: identity.properties.clientId }
]
var accessSettings = flatten(map(range(0, length(accessRules)), i => concat(
  [ { name: 'OfficeAgent__AccessRules__${i}__ConnectionId', value: accessRules[i].connectionId } ],
  map(range(0, length(accessRules[i].?readGroups ?? [])), j => {
    name: 'OfficeAgent__AccessRules__${i}__ReadGroups__${j}'
    value: accessRules[i].readGroups[j]
  }),
  map(range(0, length(accessRules[i].?writeGroups ?? [])), j => {
    name: 'OfficeAgent__AccessRules__${i}__WriteGroups__${j}'
    value: accessRules[i].writeGroups[j]
  }))))
// Several instances share nothing in memory: no MCP sessions, and no session connection.
// A retry may reach another instance, so the instances share their record of recent saves.
var scaleSettings = maxReplicas > 1 ? [
  { name: 'OfficeAgent__StatelessHttp', value: 'true' }
  { name: 'OfficeAgent__RecentSaves__StoreUri', value: '${blobEndpoint}registrations' }
  { name: 'OfficeAgent__RecentSaves__ManagedIdentityClientId', value: identity.properties.clientId }
] : []
var receiptSettings = keepReceipts ? [
  { name: 'OfficeAgent__Receipts__StoreUri', value: '${blobEndpoint}receipts' }
  { name: 'OfficeAgent__Receipts__ManagedIdentityClientId', value: identity.properties.clientId }
] : []
// The renderer is reachable only inside the environment, and only with the key.
var renderingSettings = rendering ? [
  { name: 'OfficeAgent__Rendering__Backend', value: 'Remote' }
  { name: 'OfficeAgent__Rendering__Endpoint', value: 'https://${renderer!.properties.configuration.ingress.fqdn}/' }
  { name: 'OfficeAgent__Rendering__ApiKey', secretRef: 'renderer-key' }
] : []
var rendererSecret = rendering ? [ { name: 'renderer-key', value: rendererKey } ] : []
var telemetrySettings = applicationInsights ? [
  { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', secretRef: 'appinsights-connection-string' }
] : []
var clientSecret = useManagedIdentity ? [] : useKeyVault
  ? [ { name: 'api-client-secret', keyVaultUrl: keyVaultSecretUri, identity: identity.id } ]
  : [ { name: 'api-client-secret', value: apiClientSecret } ]
var telemetrySecret = applicationInsights ? [
  { name: 'appinsights-connection-string', value: insights!.properties.ConnectionString }
] : []

// The server's own identity: reads the Key Vault secret, writes Blob Storage, and with
// credentialType ManagedIdentity stands in for the client secret through a federated credential.
resource identity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${name}-id-${suffix}'
  location: location
}

resource logs 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: '${name}-logs-${suffix}'
  location: location
  properties: {
    sku: { name: 'PerGB2018' }
    retentionInDays: 30
  }
}

resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: take('oa${suffix}', 24)
  location: location
  sku: { name: 'Standard_LRS' }
  kind: 'StorageV2'
  properties: {
    minimumTlsVersion: 'TLS1_2'
    allowBlobPublicAccess: false
    supportsHttpsTrafficOnly: true
  }
}

resource blobs 'Microsoft.Storage/storageAccounts/blobServices@2023-05-01' = if (useBlob) {
  parent: storage
  name: 'default'
}

resource registrations 'Microsoft.Storage/storageAccounts/blobServices/containers@2023-05-01' = if (maxReplicas > 1) {
  parent: blobs
  name: 'registrations'
}

// Records of recent saves matter for 15 minutes; storage deletes them after a day.
resource recentSaveCleanup 'Microsoft.Storage/storageAccounts/managementPolicies@2023-05-01' = if (maxReplicas > 1) {
  parent: storage
  name: 'default'
  properties: {
    policy: {
      rules: [
        {
          name: 'delete-recent-saves'
          enabled: true
          type: 'Lifecycle'
          definition: {
            filters: { blobTypes: [ 'blockBlob' ], prefixMatch: [ 'registrations/recent-saves/' ] }
            actions: { baseBlob: { delete: { daysAfterModificationGreaterThan: 1 } } }
          }
        }
      ]
    }
  }
}

resource receipts 'Microsoft.Storage/storageAccounts/blobServices/containers@2023-05-01' = if (keepReceipts) {
  parent: blobs
  name: 'receipts'
}

// Receipts cannot be changed or deleted for the retention period, by the server or anyone else.
resource receiptRetention 'Microsoft.Storage/storageAccounts/blobServices/containers/immutabilityPolicies@2023-05-01' = if (keepReceipts) {
  parent: receipts
  name: 'default'
  properties: {
    immutabilityPeriodSinceCreationInDays: receiptRetentionDays
    allowProtectedAppendWrites: false
  }
}

resource blobAccess 'Microsoft.Authorization/roleAssignments@2022-04-01' = if (useBlob) {
  scope: storage
  name: guid(storage.id, identity.id, storageBlobDataContributor)
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', storageBlobDataContributor)
    principalId: identity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

resource vault 'Microsoft.KeyVault/vaults@2023-07-01' existing = if (useKeyVault) {
  name: keyVaultName
}

resource vaultAccess 'Microsoft.Authorization/roleAssignments@2022-04-01' = if (useKeyVault) {
  scope: vault
  name: guid(vault.id, identity.id, keyVaultSecretsUser)
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', keyVaultSecretsUser)
    principalId: identity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

resource insights 'Microsoft.Insights/components@2020-02-02' = if (applicationInsights) {
  name: '${name}-insights-${suffix}'
  location: location
  kind: 'web'
  properties: {
    Application_Type: 'web'
    WorkspaceResourceId: logs.id
  }
}

resource files 'Microsoft.Storage/storageAccounts/fileServices@2023-05-01' = {
  parent: storage
  name: 'default'
}

resource dataShare 'Microsoft.Storage/storageAccounts/fileServices/shares@2023-05-01' = {
  parent: files
  name: share
  properties: { shareQuota: 1 }
}

resource managedEnvironment 'Microsoft.App/managedEnvironments@2024-03-01' = {
  name: '${name}-env-${suffix}'
  location: location
  properties: {
    vnetConfiguration: empty(infrastructureSubnetId) ? null : {
      infrastructureSubnetId: infrastructureSubnetId
      internal: internalOnly
    }
    appLogsConfiguration: {
      destination: 'log-analytics'
      logAnalyticsConfiguration: {
        customerId: logs.properties.customerId
        sharedKey: logs.listKeys().primarySharedKey
      }
    }
  }
}

resource environmentStorage 'Microsoft.App/managedEnvironments/storages@2024-03-01' = {
  parent: managedEnvironment
  name: 'data'
  properties: {
    azureFile: {
      accountName: storage.name
      accountKey: storage.listKeys().keys[0].value
      shareName: dataShare.name
      accessMode: 'ReadWrite'
    }
  }
}

resource app 'Microsoft.App/containerApps@2024-03-01' = {
  name: name
  location: location
  identity: {
    type: 'UserAssigned'
    userAssignedIdentities: { '${identity.id}': {} }
  }
  // Access to the vault and storage, and the containers, exist before the first instance starts.
  dependsOn: [ vaultAccess, blobAccess, registrations, receiptRetention ]
  properties: {
    managedEnvironmentId: managedEnvironment.id
    configuration: {
      ingress: {
        external: true
        targetPort: 8080
        allowInsecure: false
      }
      secrets: concat(clientSecret, telemetrySecret, rendererSecret)
    }
    template: {
      containers: [
        {
          name: 'officeagent-mcp'
          image: image
          resources: { cpu: json('0.5'), memory: '1Gi' }
          env: concat(serverSettings, accessSettings, scaleSettings, receiptSettings, telemetrySettings, renderingSettings,
            documentsConnection, documentsCredential, documentsRegistrations, documentExtensions, outputSettings, templatesConnection)
          volumeMounts: [
            { volumeName: 'data', mountPath: '/data' }
          ]
          probes: [
            {
              type: 'Liveness'
              httpGet: { path: '/healthz', port: 8080 }
              initialDelaySeconds: 10
              periodSeconds: 30
            }
          ]
        }
      ]
      // One instance keeps registrations in a file on the share; more keep them in Blob Storage.
      scale: {
        minReplicas: min(minReplicas, maxReplicas)
        maxReplicas: maxReplicas
      }
      volumes: [
        { name: 'data', storageType: 'AzureFile', storageName: environmentStorage.name }
      ]
    }
  }
}

// LibreOffice and PDFium for render_document and render_preview, on an internal address. Each
// render gets a fresh LibreOffice profile, but the container serves many renders; see
// deploy/renderer/README.md for when to prefer one container per render.
resource renderer 'Microsoft.App/containerApps@2024-03-01' = if (rendering) {
  name: '${name}-renderer'
  location: location
  properties: {
    managedEnvironmentId: managedEnvironment.id
    configuration: {
      ingress: {
        external: false
        targetPort: 8080
        allowInsecure: false
      }
      secrets: [ { name: 'renderer-key', value: rendererKey } ]
    }
    template: {
      containers: [
        {
          name: 'officeagent-renderer'
          image: rendererImage
          args: [ '--serve' ]
          resources: { cpu: json('1.0'), memory: '2Gi' }
          env: [ { name: 'OFFICEAGENT_RENDERER_KEY', secretRef: 'renderer-key' } ]
          probes: [
            {
              type: 'Liveness'
              httpGet: { path: '/healthz', port: 8080 }
              initialDelaySeconds: 10
              periodSeconds: 30
            }
          ]
        }
      ]
      // One render at a time per instance; a busy instance answers 429 and more start.
      scale: {
        minReplicas: 1
        maxReplicas: 3
        rules: [ { name: 'renders', http: { metadata: { concurrentRequests: '1' } } } ]
      }
    }
  }
}

// The server has no authentication of its own. Container Apps validates the caller's Entra token
// here and forwards it unchanged, and the server exchanges it for the user's Graph access.
resource auth 'Microsoft.App/containerApps/authConfigs@2024-03-01' = {
  parent: app
  name: 'current'
  properties: {
    platform: { enabled: true }
    globalValidation: {
      unauthenticatedClientAction: 'Return401'
      excludedPaths: [ '/healthz' ]
    }
    identityProviders: {
      azureActiveDirectory: {
        enabled: true
        registration: {
          clientId: apiClientId
          openIdIssuer: issuer
        }
        validation: {
          allowedAudiences: concat([ apiClientId, 'api://${apiClientId}' ], extraAudiences)
        }
      }
    }
  }
}

@description('MCP endpoint to give a client.')
output serverUrl string = 'https://${app.properties.configuration.ingress.fqdn}/'

@description('Copilot Studio MCP wizard, Manual OAuth: authorization URL.')
output authorizationUrl string = '${loginEndpoint}${tenantId}/oauth2/v2.0/authorize'

@description('Copilot Studio MCP wizard, Manual OAuth: token URL and refresh URL.')
output tokenUrl string = '${loginEndpoint}${tenantId}/oauth2/v2.0/token'

@description('Copilot Studio MCP wizard, Manual OAuth: scopes to request.')
output scopes string = 'api://${apiClientId}/access_as_user openid profile offline_access'

@description('Client id of the server\'s managed identity.')
output managedIdentityClientId string = identity.properties.clientId

@description('Object id of the server managed identity.')
output managedIdentityPrincipalId string = identity.properties.principalId

@description('credentialType ManagedIdentity: add a federated credential to the API app registration with this issuer, ...')
output federatedCredentialIssuer string = '${loginEndpoint}${tenantId}/v2.0'

@description('... this subject (the managed identity\'s object id) ...')
output federatedCredentialSubject string = identity.properties.principalId

@description('... and this audience.')
output federatedCredentialAudience string = tokenExchangeAudience
