# infra

| File | What it is |
|---|---|
| `main.bicep` | All Azure resources, settings, role assignments and the code install (no Microsoft Graph resources: the portal cannot deploy them) |
| `grant.bicep` / `grant.json` | Only the Microsoft Graph permission `Sites.Manage.All` for the app. Run from Azure Cloud Shell with the `grantCommand` output |
| `bicepconfig.json` | Enables the Bicep Microsoft Graph extension (used by `grant.bicep`) |
| `release.json` | `{ repo, tag }`: which GitHub release the code package (`app.zip`) comes from |
| `azuredeploy.json` | Compiled from `main.bicep`; the file the Deploy button opens. Never edit by hand |
| `createUiDefinition.json` | The portal form (region-aware model list, SharePoint sites, nightly time) |
| `site-access.ps1` | Older versions only (one-site access); not needed since v1.1.0 |

`main.bicep` is deployed from the portal form. Microsoft supports Microsoft Graph resources in templates only from
Azure CLI / PowerShell (the portal's Custom deployment fails with `Authorization_RequestDenied` on the Graph lookup),
so the permission is in `grant.bicep`, run once by a **Global Administrator** in Azure Cloud Shell. `main.bicep`
also gives the app one custom Azure role on itself (read its own function key), used to save the key in the
site's Policy Configuration list.

Rebuild after any change: `node scripts/template.js <tag>` (builds both templates). Publishing steps and the customer guide:
[../docs/TEMPLATE.md](../docs/TEMPLATE.md).
