// SOPAI: gives the app's managed identity SharePoint access (Microsoft Graph application permission Sites.Manage.All).
// Microsoft supports Graph resources in templates only from Azure CLI / PowerShell, not from the portal's Custom
// deployment page, so this is a separate template run from Azure Cloud Shell. The main deployment prints the command.
// Build: az bicep build --file infra/grant.bicep --outfile infra/grant.json
extension microsoftGraphV1

@description('Object ID of the Function App managed identity (output grantTo of the main deployment).')
param principalId string

// Sites.Manage.All: read/write list items and files, and create lists/libraries (the app creates AI-Processed).
resource graphSp 'Microsoft.Graph/servicePrincipals@v1.0' existing = {
  appId: '00000003-0000-0000-c000-000000000000'
}
resource grant 'Microsoft.Graph/appRoleAssignedTo@v1.0' = {
  appRoleId: '0c0bf378-bf22-4481-8f81-9e89a9b4960a'
  principalId: principalId
  resourceId: graphSp.id
}
