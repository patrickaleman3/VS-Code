// main.prod.bicepparam : values for the PROD environment (production Encompass instance).
// Secrets are read from environment variables. The pipeline fills them from the Azure DevOps variable group
// "amc-roundrobin-prod". For a manual deployment from your computer, set them in PowerShell first:
//   $env:ENCOMPASS_CLIENT_SECRET = '...'
//   $env:ENCOMPASS_API_USER_PASSWORD = '...'
//   $env:ENCOMPASS_WEBHOOK_SIGNING_KEY = '...'   # a different value from dev
//   az deployment group create -g rg-amc-roundrobin-prod -f main.bicep -p main.prod.bicepparam

using './main.bicep'

param baseName = 'amcrrprod'
param dotnetVersion = '10.0'

param encompassBaseUrl = 'https://api.elliemae.com'
param encompassInstanceId = 'TODO-PROD-INSTANCE-ID'     // TODO: your PRODUCTION Encompass instance ID
param encompassClientId = 'TODO-PROD-CLIENT-ID'         // TODO: Developer Connect API client for the production instance
param encompassApiUserName = 'TODO-PROD-API-USER'       // TODO: API user in production

param encompassClientSecret = readEnvironmentVariable('ENCOMPASS_CLIENT_SECRET')
param encompassApiUserPassword = readEnvironmentVariable('ENCOMPASS_API_USER_PASSWORD')
param webhookSigningKey = readEnvironmentVariable('ENCOMPASS_WEBHOOK_SIGNING_KEY')

param seedAmcs = 'Accurate Group,Think Lattice,ServiceLink'
param sweepSchedule = '0 */15 * * * *'
param maximumInstanceCount = 10
