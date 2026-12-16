// main.bicep
// Creates everything the AMC round-robin service needs in ONE resource group:
//   - Storage account        (Function host files + the AmcRotation table)
//   - Log Analytics + App Insights (logs and alerts)
//   - Flex Consumption plan + Function App (.NET isolated, system-assigned identity)
//   - Role assignments so the Function App can use the storage account without keys
//   - App settings the code reads (see Settings.cs)
//
// Deploy (resource group must already exist):
//   az deployment group create -g rg-amc-roundrobin -f main.bicep -p main.bicepparam

targetScope = 'resourceGroup'

// ---------- Parameters ----------

@description('Short name used to build resource names, e.g. amcrr. Lowercase letters and numbers, 3-10 characters.')
@minLength(3)
@maxLength(10)
param baseName string = 'amcrr'

@description('Azure region. Must be a region that supports Flex Consumption.')
param location string = resourceGroup().location

@description('Runtime version for the .NET isolated Function App. Must match TargetFramework in the .csproj (net10.0 -> 10.0).')
@allowed([
  '8.0'
  '9.0'
  '10.0'
])
param dotnetVersion string = '10.0'

@description('Encompass API base URL.')
param encompassBaseUrl string = 'https://api.elliemae.com'

@description('Encompass instance ID, e.g. BE12345678.')
param encompassInstanceId string

@description('Developer Connect API client ID.')
param encompassClientId string

@description('Developer Connect API client secret.')
@secure()
param encompassClientSecret string

@description('Encompass API user name.')
param encompassApiUserName string

@description('Encompass API user password.')
@secure()
param encompassApiUserPassword string

@description('Long random string. Use the same value as the signingKey when creating the Encompass webhook.')
@secure()
param webhookSigningKey string

@description('Comma-separated starting AMC list. Only used to seed an empty rotation table.')
param seedAmcs string = 'Accurate Group,Think Lattice,ServiceLink'

@description('NCRONTAB schedule for the sweep (default every 15 minutes).')
param sweepSchedule string = '0 */15 * * * *'

@description('Highest number of instances the app can scale out to. Keep low: webhook volume is small.')
@minValue(1)
@maxValue(100)
param maximumInstanceCount int = 10

// ---------- Names ----------

var suffix = uniqueString(resourceGroup().id)
var storageName = toLower('st${baseName}${take(suffix, 8)}')   // storage names: 3-24 chars, lowercase letters + numbers only
var planName = 'plan-${baseName}'
var functionAppName = 'func-${baseName}-${take(suffix, 6)}'
var logName = 'log-${baseName}'
var appInsightsName = 'appi-${baseName}'
var deployContainerName = 'app-package'                        // Flex Consumption keeps the deployed code in this blob container

// ---------- Storage ----------

resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: storageName
  location: location
  sku: { name: 'Standard_LRS' }
  kind: 'StorageV2'
  properties: {
    minimumTlsVersion: 'TLS1_2'
    allowBlobPublicAccess: false
    supportsHttpsTrafficOnly: true
  }
}

resource blobService 'Microsoft.Storage/storageAccounts/blobServices@2023-05-01' = {
  parent: storage
  name: 'default'
}

resource deployContainer 'Microsoft.Storage/storageAccounts/blobServices/containers@2023-05-01' = {
  parent: blobService
  name: deployContainerName
  properties: { publicAccess: 'None' }
}

// The AmcRotation table is created by the app on first run (RotationStore.cs), so it is not declared here.

// ---------- Monitoring ----------

resource logWorkspace 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: logName
  location: location
  properties: {
    sku: { name: 'PerGB2018' }
    retentionInDays: 30
  }
}

resource appInsights 'Microsoft.Insights/components@2020-02-02' = {
  name: appInsightsName
  location: location
  kind: 'web'
  properties: {
    Application_Type: 'web'
    WorkspaceResourceId: logWorkspace.id
  }
}

// ---------- Function App (Flex Consumption) ----------

resource plan 'Microsoft.Web/serverfarms@2024-04-01' = {
  name: planName
  location: location
  kind: 'functionapp'
  sku: {
    name: 'FC1'
    tier: 'FlexConsumption'
  }
  properties: {
    reserved: true // Linux
  }
}

// Connection string for the rotation table. RotationStore.cs uses a connection string today.
// (Option for later: switch the code to DefaultAzureCredential and drop this secret.)
var storageKey = storage.listKeys().keys[0].value
var rotationStorageConnection = 'DefaultEndpointsProtocol=https;AccountName=${storage.name};AccountKey=${storageKey};EndpointSuffix=${environment().suffixes.storage}'

resource functionApp 'Microsoft.Web/sites@2024-04-01' = {
  name: functionAppName
  location: location
  kind: 'functionapp,linux'
  identity: { type: 'SystemAssigned' }
  properties: {
    serverFarmId: plan.id
    httpsOnly: true
    functionAppConfig: {
      deployment: {
        storage: {
          type: 'blobContainer'
          value: '${storage.properties.primaryEndpoints.blob}${deployContainerName}'
          authentication: { type: 'SystemAssignedIdentity' }
        }
      }
      scaleAndConcurrency: {
        maximumInstanceCount: maximumInstanceCount
        instanceMemoryMB: 2048
      }
      runtime: {
        name: 'dotnet-isolated'
        version: dotnetVersion
      }
    }
    siteConfig: {
      minTlsVersion: '1.2'
      ftpsState: 'Disabled'
      appSettings: [
        // Functions host storage, using the app's managed identity (no keys)
        { name: 'AzureWebJobsStorage__accountName', value: storage.name }
        { name: 'AzureWebJobsStorage__credential', value: 'managedidentity' }

        // Logging
        { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', value: appInsights.properties.ConnectionString }

        // Encompass (read by Settings.cs)
        { name: 'Encompass__BaseUrl', value: encompassBaseUrl }
        { name: 'Encompass__InstanceId', value: encompassInstanceId }
        { name: 'Encompass__ClientId', value: encompassClientId }
        { name: 'Encompass__ClientSecret', value: encompassClientSecret }
        { name: 'Encompass__ApiUserName', value: encompassApiUserName }
        { name: 'Encompass__ApiUserPassword', value: encompassApiUserPassword }
        { name: 'Encompass__WebhookSigningKey', value: webhookSigningKey }

        // Rotation table (read by Settings.cs / RotationStore.cs)
        { name: 'Rotation__StorageConnection', value: rotationStorageConnection }
        { name: 'Rotation__SeedAmcs', value: seedAmcs }
        { name: 'Rotation__SweepSchedule', value: sweepSchedule }
      ]
    }
  }
  dependsOn: [
    deployContainer
  ]
}

// ---------- Role assignments: let the Function App use the storage account ----------

// Built-in role IDs
var roleBlobDataOwner = 'b7e6dc6d-f1e8-4753-8033-0f276bb0955b'        // Storage Blob Data Owner
var roleQueueDataContributor = '974c5e8b-45b9-4653-ba55-5f855dd0fb88' // Storage Queue Data Contributor
var roleTableDataContributor = '0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3' // Storage Table Data Contributor

resource blobOwner 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storage
  name: guid(storage.id, functionApp.id, roleBlobDataOwner)
  properties: {
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roleBlobDataOwner)
  }
}

resource queueContributor 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storage
  name: guid(storage.id, functionApp.id, roleQueueDataContributor)
  properties: {
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roleQueueDataContributor)
  }
}

resource tableContributor 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storage
  name: guid(storage.id, functionApp.id, roleTableDataContributor)
  properties: {
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roleTableDataContributor)
  }
}

// ---------- Outputs ----------

output functionAppName string = functionApp.name
output functionAppHostName string = functionApp.properties.defaultHostName
output webhookUrlWithoutKey string = 'https://${functionApp.properties.defaultHostName}/api/EncompassWebhook'
output storageAccountName string = storage.name
