# infra

| File | What it is |
|---|---|
| `main.bicep` | All Azure resources, settings, role assignments and the code install. No Microsoft Graph resources |
| `release.json` | `{ repo, tag }`: which GitHub release the code package (`app.zip`) comes from |
| `azuredeploy.json` | Compiled from `main.bicep`; the file the setup page deploys. Never edit by hand |

The template is deployed by the setup page (`installer/`) in two passes:

1. `installCode=false`: every Azure resource, without the app code.
2. The page gives the app's managed identity Microsoft Graph `Sites.Selected` and `write` on the policy site.
3. `installCode=true`: the same template again, now installing the code. The app's first sign-in already has access.

Microsoft refuses Microsoft Graph resources in templates started from the Azure portal or SharePoint
(`Authorization_RequestDenied`, even for a Global Administrator), so the template never contains them.

The template also gives the app one custom Azure role on itself (read its own function key), used to save the key in
the site's Policy Configuration list.

Rebuild after any change: `node scripts/template.js <tag>`. Publishing steps and the customer guide:
[../docs/TEMPLATE.md](../docs/TEMPLATE.md).
