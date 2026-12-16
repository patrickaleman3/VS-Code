// main.dev.bicepparam : values for the DEV environment (Encompass TEST/SANDBOX instance, not production).
// Secrets are read from environment variables. The pipeline fills them from the Azure DevOps variable group
// "amc-roundrobin-dev". For a manual deployment from your computer, set them in PowerShell first:
//   $env:ENCOMPASS_CLIENT_SECRET = '...'
//   $env:ENCOMPASS_API_USER_PASSWORD = '...'
//   $env:ENCOMPASS_WEBHOOK_SIGNING_KEY = '...'   # a different value from production
//   az deployment group create -g rg-amc-roundrobin-dev -f main.bicep -p main.dev.bicepparam

using './main.bicep'

param baseName = 'amcrrdev'
param dotnetVersion = '10.0'

param encompassBaseUrl = 'https://api.elliemae.com'
param encompassInstanceId = 'TODO-DEV-INSTANCE-ID'     // TODO: your Encompass TEST instance ID
param encompassClientId = 'TODO-DEV-CLIENT-ID'         // TODO: Developer Connect API client for the test instance
param encompassApiUserName = 'TODO-DEV-API-USER'       // TODO: API user in the test instance

param encompassClientSecret = readEnvironmentVariable('ENCOMPASS_CLIENT_SECRET')
param encompassApiUserPassword = readEnvironmentVariable('ENCOMPASS_API_USER_PASSWORD')
param webhookSigningKey = readEnvironmentVariable('ENCOMPASS_WEBHOOK_SIGNING_KEY')

param seedAmcs = 'Accurate Group,Think Lattice,ServiceLink'
param sweepSchedule = '0 */15 * * * *'
param maximumInstanceCount = 5
