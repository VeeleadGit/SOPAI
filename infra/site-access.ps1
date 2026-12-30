# Fallback for installs from the Azure portal: gives the backend access to ONE SharePoint site.
# The installer page does the same automatically; use this only when the template was deployed from the portal.
# Run once as a Global Administrator. Holds no secret. Take FunctionAppName and Identity (grantTo) from the
# deployment's Outputs page. Default mode is Check, which changes nothing.
# SOPAI: run for the policy site (-SiteRole manage, the default) and, if Procedure AI is used, again for the
# procedure site with -SiteRole read.
param(
  [ValidateSet('Check', 'Grant', 'Undo')][string]$Mode = 'Check',
  [Parameter(Mandatory)][ValidatePattern('^https://[a-zA-Z0-9-]+\.sharepoint\.com(/|$)')][string]$SiteUrl,
  [Parameter(Mandatory)][string]$FunctionAppName,
  [Parameter(Mandatory)][ValidatePattern('^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$')][string]$Identity,
  [Parameter(Mandatory)][ValidatePattern('^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$')][string]$TenantId,
  [ValidateSet('read', 'write', 'manage', 'fullcontrol')][string]$SiteRole = 'manage',
  # Tenant-wide roles granted by older template versions; removed in Grant mode after the site access is in place.
  [string[]]$RemoveRoles = @('Sites.ReadWrite.All', 'Sites.Manage.All', 'Sites.FullControl.All')
)
$ErrorActionPreference = 'Stop'
if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) { throw 'First run: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser' }
Connect-MgGraph -TenantId $TenantId -Scopes 'Application.Read.All', 'AppRoleAssignment.ReadWrite.All', 'Sites.FullControl.All' -ContextScope Process -NoWelcome
try {
  $v1 = 'https://graph.microsoft.com/v1.0'
  $app = Invoke-MgGraphRequest GET "$v1/servicePrincipals/$Identity"
  if ($app.displayName -ne $FunctionAppName -or $app.servicePrincipalType -ne 'ManagedIdentity') { throw "This is not the identity of $FunctionAppName. Nothing was changed." }
  $u = [uri]$SiteUrl
  $path = $u.AbsolutePath.TrimEnd('/')
  $address = if ($path) { $u.Host + ':' + $path } else { $u.Host }
  $site = Invoke-MgGraphRequest GET "$v1/sites/$address"
  $graph = Invoke-MgGraphRequest GET "$v1/servicePrincipals(appId='00000003-0000-0000-c000-000000000000')"
  $roleId = { param($value) @($graph.appRoles | Where-Object { $_.value -eq $value -and $_.allowedMemberTypes -contains 'Application' })[0].id }
  $selected = & $roleId 'Sites.Selected'
  $assigned = @((Invoke-MgGraphRequest GET "$v1/servicePrincipals/$Identity/appRoleAssignments").value)
  $hasSelected = @($assigned | Where-Object { $_.appRoleId -eq $selected }).Count -gt 0
  $access = @((Invoke-MgGraphRequest GET "$v1/sites/$($site.id)/permissions").value | Where-Object { @($_.grantedToIdentitiesV2 | ForEach-Object { $_.application.id }) -contains $app.appId })
  $oldIds = @($RemoveRoles | ForEach-Object { & $roleId $_ })
  $old = @($assigned | Where-Object { $oldIds -contains $_.appRoleId })
  Write-Host "App:  $FunctionAppName"
  Write-Host "Site: $($site.webUrl)"
  Write-Host "Sites.Selected: $hasSelected. Access to this site: $($access.Count -gt 0) $(@($access.roles) -join ','). Old tenant-wide roles: $($old.Count)."
  if ($Mode -eq 'Check') { return }
  if ((Read-Host "$Mode access for $FunctionAppName on this site only? Type YES").Trim() -ne 'YES') { Write-Host 'Nothing was changed.'; return }
  if ($Mode -eq 'Undo') {
    foreach ($a in $access) { Invoke-MgGraphRequest DELETE "$v1/sites/$($site.id)/permissions/$($a.id)" | Out-Null }
    foreach ($a in @($assigned | Where-Object { $_.appRoleId -eq $selected })) { Invoke-MgGraphRequest DELETE "$v1/servicePrincipals/$Identity/appRoleAssignments/$($a.id)" | Out-Null }
    Write-Host 'Access was taken away.'
    return
  }
  if (-not $hasSelected) { Invoke-MgGraphRequest POST "$v1/servicePrincipals/$Identity/appRoleAssignments" -Body @{ principalId = $Identity; resourceId = $graph.id; appRoleId = $selected } | Out-Null }
  if (-not $access.Count) { Invoke-MgGraphRequest POST "$v1/sites/$($site.id)/permissions" -Body @{ roles = @($SiteRole); grantedToIdentities = @(@{ application = @{ id = $app.appId; displayName = $FunctionAppName } }) } | Out-Null }
  foreach ($a in $old) { Invoke-MgGraphRequest DELETE "$v1/servicePrincipals/$Identity/appRoleAssignments/$($a.id)" | Out-Null }
  Write-Host 'Done. Wait 5 to 10 minutes, then open the setup check.'
} finally { Disconnect-MgGraph | Out-Null }
