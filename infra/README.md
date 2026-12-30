# infra

| File | What it is |
|---|---|
| `main.bicep` | All Azure resources, settings, role assignments and the code install |
| `release.json` | `{ repo, tag }`: which GitHub release the code package (`app.zip`) comes from |
| `azuredeploy.json` | Compiled from `main.bicep`; the file the Deploy button and the installer page open. Never edit by hand |
| `createUiDefinition.json` | The portal form (region-aware model list, SharePoint sites, nightly time) |
| `site-access.ps1` | Portal installs only: gives the app access to one SharePoint site (the installer page does this itself) |

The template creates Azure resources only. SharePoint access (`Sites.Selected` + one site permission) is granted by
the installer page (`../installer/`), never inside the template.

Rebuild after any change: `node scripts/template.js <tag>`. Publishing steps and the customer guide:
[../docs/TEMPLATE.md](../docs/TEMPLATE.md).
