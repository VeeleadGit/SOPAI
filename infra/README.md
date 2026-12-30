# infra

| File | What it is |
|---|---|
| `main.bicep` | All Azure resources, settings, role assignments, the Microsoft Graph permission and the code install |
| `bicepconfig.json` | Enables the Bicep Microsoft Graph extension |
| `release.json` | `{ repo, tag }`: which GitHub release the code package (`app.zip`) comes from |
| `azuredeploy.json` | Compiled from `main.bicep`; the file the Deploy button opens. Never edit by hand |
| `createUiDefinition.json` | The portal form (region-aware model list, SharePoint sites, nightly time) |
| `site-access.ps1` | Older versions only (one-site access); not needed since v1.1.0 |

The template grants the app's managed identity the Microsoft Graph application permission **Sites.Manage.All**
(`Microsoft.Graph/appRoleAssignedTo`), so it must be deployed from the Azure portal by a **Global Administrator**.
It also gives the app one custom Azure role on itself (read its own function key), used to save the key in the
site's Policy Configuration list.

Rebuild after any change: `node scripts/template.js <tag>`. Publishing steps and the customer guide:
[../docs/TEMPLATE.md](../docs/TEMPLATE.md).
