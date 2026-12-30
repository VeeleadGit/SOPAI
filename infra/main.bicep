// SOPAI: Policy & Procedure AI for SharePoint. One-click install into a new resource group.
// Build: az bicep build --file infra/main.bicep --outfile infra/azuredeploy.json   (or: node scripts/template.js)
extension microsoftGraphV1
var release = loadJsonContent('release.json')

@description('Short name used to build every resource name (3-12 lowercase letters or digits).')
@minLength(3)
@maxLength(12)
param appName string

@description('Azure region for all resources.')
param location string = resourceGroup().location

@description('Azure OpenAI chat model name.')
param modelName string = 'gpt-5.4-mini'

@description('Model version (from the region model list).')
param modelVersion string = '2026-03-17'

@description('Model capacity in thousand tokens per minute (GlobalStandard).')
@minValue(1)
@maxValue(1000)
param modelCapacity int = 50

@description('Policy SharePoint site address, e.g. https://contoso.sharepoint.com/sites/Policies')
param policySiteUrl string

@description('Procedure SharePoint site address (optional). Empty turns Procedure AI off.')
param procedureSiteUrl string = ''

@description('Nightly re-processing time (NCRONTAB, UTC). Default 20:30 UTC = 02:00 IST.')
param nightlySchedule string = '0 30 20 * * *'

@description('Address of the installer page, allowed by CORS so it can run the setup check.')
param installerOrigin string = 'https://veeleadgit.github.io'

@description('Code package. Fixed per template version; do not change.')
param packageUri string = 'https://github.com/${loadJsonContent('release.json').repo}/releases/download/${loadJsonContent('release.json').tag}/app.zip'

// ---------------------------------------------------------------- derived values
var policyParts = split(trim(policySiteUrl), '/')   // ['https:', '', 'host', 'sites', 'Name']
var spHost = policyParts[2]
var spSitePath = '/${join(filter(skip(policyParts, 3), p => !empty(p)), '/')}'
var procedureParts = split(trim(procedureSiteUrl), '/')
var hasProcedure = length(procedureParts) > 3
var piHost = hasProcedure ? procedureParts[2] : ''
var piSitePath = hasProcedure ? '/${join(filter(skip(procedureParts, 3), p => !empty(p)), '/')}' : ''

var suffix = take(uniqueString(resourceGroup().id), 6)
var names = {
  storage: toLower('st${appName}${suffix}')
  kv: 'kv-${appName}-${suffix}'
  aoai: 'aoai-${appName}-${suffix}'
  plan: 'plan-${appName}-${suffix}'
  func: 'func-${appName}-${suffix}'
  appi: 'appi-${appName}-${suffix}'
  law: 'log-${appName}-${suffix}'
  deployId: 'id-${appName}-${suffix}'
}
var deployContainer = 'app-package'

var roles = {
  blobOwner: 'b7e6dc6d-f1e8-4753-8033-0f276bb0955b'
  queueContrib: '974c5e8b-45b9-4653-ba55-5f855dd0fb88'
  tableContrib: '0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3'
  metricsPublisher: '3913510d-42f4-4e42-8a64-420c390055eb'
  openAiUser: '5e0bd9bd-7b93-4f28-af87-19fc36ad61bd'
  kvSecretsUser: '4633458b-17de-408a-b874-0445c86b69e6'
}
// ---------------------------------------------------------------- storage
resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: names.storage
  location: location
  kind: 'StorageV2'
  sku: { name: 'Standard_LRS' }
  properties: {
    allowBlobPublicAccess: false
    allowSharedKeyAccess: false
    minimumTlsVersion: 'TLS1_2'
    supportsHttpsTrafficOnly: true
  }
}
resource blobSvc 'Microsoft.Storage/storageAccounts/blobServices@2023-05-01' = {
  parent: storage
  name: 'default'
}
resource container 'Microsoft.Storage/storageAccounts/blobServices/containers@2023-05-01' = {
  parent: blobSvc
  name: deployContainer
}

// ---------------------------------------------------------------- monitoring
resource law 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: names.law
  location: location
  properties: { sku: { name: 'PerGB2018' }, retentionInDays: 30 }
}
resource appi 'Microsoft.Insights/components@2020-02-02' = {
  name: names.appi
  location: location
  kind: 'web'
  properties: { Application_Type: 'web', WorkspaceResourceId: law.id, DisableLocalAuth: true }
}

// ---------------------------------------------------------------- key vault (kept for parity; no secrets needed)
resource kv 'Microsoft.KeyVault/vaults@2023-07-01' = {
  name: names.kv
  location: location
  properties: {
    tenantId: subscription().tenantId
    sku: { family: 'A', name: 'standard' }
    enableRbacAuthorization: true
    enableSoftDelete: true
    softDeleteRetentionInDays: 7
  }
}

// ---------------------------------------------------------------- Azure OpenAI
resource aoai 'Microsoft.CognitiveServices/accounts@2024-10-01' = {
  name: names.aoai
  location: location
  kind: 'OpenAI'
  sku: { name: 'S0' }
  properties: {
    customSubDomainName: names.aoai
    publicNetworkAccess: 'Enabled'
    disableLocalAuth: true
  }
}
resource model 'Microsoft.CognitiveServices/accounts/deployments@2024-10-01' = {
  parent: aoai
  name: modelName
  sku: { name: 'GlobalStandard', capacity: modelCapacity }
  properties: { model: { format: 'OpenAI', name: modelName, version: modelVersion } }
}

// ---------------------------------------------------------------- identity used to install the code package
// Created with its storage role BEFORE the Function App, so the role has spread when the code is installed
// (a role created at the same time as the install fails with 403 on some deployments).
resource deployId 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: names.deployId
  location: location
}
resource rDeployBlob 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storage
  name: guid(storage.id, deployId.id, roles.blobOwner)
  properties: { principalId: deployId.properties.principalId, principalType: 'ServicePrincipal', roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roles.blobOwner) }
}

// ---------------------------------------------------------------- Function App (Flex Consumption)
resource plan 'Microsoft.Web/serverfarms@2024-04-01' = {
  name: names.plan
  location: location
  kind: 'functionapp'
  sku: { tier: 'FlexConsumption', name: 'FC1' }
  properties: { reserved: true }
}

resource func 'Microsoft.Web/sites@2024-04-01' = {
  name: names.func
  location: location
  kind: 'functionapp,linux'
  identity: { type: 'SystemAssigned, UserAssigned', userAssignedIdentities: { '${deployId.id}': {} } }
  dependsOn: [ rDeployBlob ]
  properties: {
    serverFarmId: plan.id
    httpsOnly: true
    functionAppConfig: {
      deployment: {
        storage: {
          type: 'blobContainer'
          value: '${storage.properties.primaryEndpoints.blob}${deployContainer}'
          authentication: { type: 'UserAssignedIdentity', userAssignedIdentityResourceId: deployId.id }
        }
      }
      scaleAndConcurrency: { maximumInstanceCount: 40, instanceMemoryMB: 2048 }
      runtime: { name: 'python', version: '3.12' }
    }
    siteConfig: {
      minTlsVersion: '1.2'
      ftpsState: 'Disabled'
      cors: { allowedOrigins: [ 'https://${spHost}', installerOrigin ], supportCredentials: false }
      appSettings: [
        { name: 'AzureWebJobsStorage__accountName', value: storage.name }
        { name: 'AzureWebJobsStorage__credential', value: 'managedidentity' }
        { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', value: appi.properties.ConnectionString }
        { name: 'APPLICATIONINSIGHTS_AUTHENTICATION_STRING', value: 'Authorization=AAD' }
        { name: 'AOAI_ENDPOINT', value: aoai.properties.endpoint }
        { name: 'AOAI_DEPLOYMENT', value: model.name }
        { name: 'SP_HOST', value: spHost }
        { name: 'SP_SITE_PATH', value: spSitePath }
        { name: 'AI_LIBRARY', value: 'AI-Processed' }
        { name: 'PI_HOST', value: piHost }
        { name: 'PI_SITE_PATH', value: piSitePath }
        { name: 'NIGHTLY_SCHEDULE', value: nightlySchedule }
        { name: 'SOPAI_VERSION', value: release.tag }
        { name: 'FUNCTION_APP_RESOURCE_ID', value: resourceId('Microsoft.Web/sites', names.func) }
        { name: 'CONFIG_LIST_URL', value: 'Lists/PolicyConfiguration' }
      ]
    }
  }
}

// ---------------------------------------------------------------- Azure role assignments for the Function App identity
var principalId = func.identity.principalId

resource rBlob 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storage
  name: guid(storage.id, func.id, roles.blobOwner)
  properties: { principalId: principalId, principalType: 'ServicePrincipal', roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roles.blobOwner) }
}
resource rQueue 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storage
  name: guid(storage.id, func.id, roles.queueContrib)
  properties: { principalId: principalId, principalType: 'ServicePrincipal', roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roles.queueContrib) }
}
resource rTable 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storage
  name: guid(storage.id, func.id, roles.tableContrib)
  properties: { principalId: principalId, principalType: 'ServicePrincipal', roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roles.tableContrib) }
}
resource rMetrics 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: appi
  name: guid(appi.id, func.id, roles.metricsPublisher)
  properties: { principalId: principalId, principalType: 'ServicePrincipal', roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roles.metricsPublisher) }
}
resource rOpenAi 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: aoai
  name: guid(aoai.id, func.id, roles.openAiUser)
  properties: { principalId: principalId, principalType: 'ServicePrincipal', roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roles.openAiUser) }
}
resource rKv 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: kv
  name: guid(kv.id, func.id, roles.kvSecretsUser)
  properties: { principalId: principalId, principalType: 'ServicePrincipal', roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roles.kvSecretsUser) }
}

// The app reads its own function key (to save it in the site's configuration list): one action on itself only.
resource keyRole 'Microsoft.Authorization/roleDefinitions@2022-04-01' = {
  name: guid(resourceGroup().id, names.func, 'read-own-key')
  properties: {
    roleName: 'SOPAI read own function key (${names.func})'
    description: 'Lets ${names.func} read its own function keys.'
    type: 'CustomRole'
    permissions: [ { actions: [ 'Microsoft.Web/sites/read', 'Microsoft.Web/sites/host/listkeys/action' ] } ]
    assignableScopes: [ resourceGroup().id ]
  }
}
resource rKeys 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: func
  name: guid(func.id, keyRole.id)
  properties: { principalId: principalId, principalType: 'ServicePrincipal', roleDefinitionId: keyRole.id }
}

// ---------------------------------------------------------------- Microsoft Graph: SharePoint access
// Granted by the deployment itself (deploy from the Azure portal as a Global Administrator).
// Sites.Manage.All: read/write items and files and create lists/libraries (the app creates AI-Processed).
resource graphSp 'Microsoft.Graph/servicePrincipals@v1.0' existing = {
  appId: '00000003-0000-0000-c000-000000000000'
}
resource graphGrant 'Microsoft.Graph/appRoleAssignedTo@v1.0' = {
  appRoleId: '0c0bf378-bf22-4481-8f81-9e89a9b4960a' // Sites.Manage.All
  principalId: principalId
  resourceId: graphSp.id
}

// ---------------------------------------------------------------- code install
resource code 'Microsoft.Web/sites/extensions@2024-04-01' = {
  parent: func
  name: 'onedeploy'
  properties: { packageUri: packageUri, remoteBuild: false }
  dependsOn: [ rBlob, rQueue, rTable, rDeployBlob, rKeys, graphGrant, container ]
}

// ---------------------------------------------------------------- outputs (portal final page + SPFx installer)
@description('Base address of the AI API. Save in the SPFx AI settings.')
output apiBaseUrl string = 'https://${func.properties.defaultHostName}/api'
@description('GET with header x-functions-key; ready=true when everything works.')
output setupCheckUrl string = 'https://${func.properties.defaultHostName}/api/setup/check'
@description('Function App name.')
output functionAppName string = func.name
@description('Function App resource ID (used to read the function key).')
output functionAppResourceId string = func.id
@description('Object ID of the app identity (has Sites.Manage.All).')
output grantTo string = principalId
@description('Same as grantTo (for support).')
output managedIdentityObjectId string = principalId
@description('True when a Procedure site was given.')
output procedureAiEnabled bool = hasProcedure
@description('Where to find the function key in the portal.')
output keyLocation string = 'Azure portal > ${func.name} > Functions > App keys > default'
@description('What to do after the deployment.')
output nextSteps string = 'Nothing to do. Within about 15 minutes the app checks SharePoint, every list and the AI model, then saves its address and key in the site list Policy Configuration (row azureSetup, stage done, written last).'
@description('Template release tag.')
output templateVersion string = release.tag
