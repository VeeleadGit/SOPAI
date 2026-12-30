# SOPAI one-click setup

Part 1 is for customers who install SOPAI. Part 2 is for the maintainers who publish a new version.

---

## Part 1 – Install SOPAI

### Before you start

| You need | Why |
|---|---|
| **Global Administrator** in Microsoft Entra ID | You run one command that gives the app the Microsoft Graph permission `Sites.Manage.All`; only a Global Admin can grant it |
| **Owner** of a **paid** Azure subscription in the same tenant (same person) | The install creates resources and assigns roles. Free trial subscriptions get no Azure OpenAI quota |
| Azure OpenAI **GlobalStandard quota** in your region | Default `gpt-5.4-mini`, 50 thousand tokens per minute. The form lists only models available in the region |
| The SOPAI SharePoint (SPFx) app installed on the policy site | It creates the lists the AI reads, including **Policy Configuration** where the app saves its details ([spfx-requirements.md](spfx-requirements.md)) |

### Install

1. Open the SOPAI web part on the policy site → **Azure setup** (or the **Deploy to Azure** button in the
   [README](../README.md)). The Azure portal opens in a new tab. Sign in as the Global Admin.
2. If the portal asks "Do you trust the authors' code?", choose **Yes** (otherwise the model list stays empty).
3. Fill in the form: subscription, **new** resource group, region, short name, AI model, capacity, the **policy site
   address** (copy it from the web part), the procedure site (optional) and the nightly refresh time.
4. **Review + create → Create.** About 5-15 minutes. The deployment:
   - creates the Function App, Azure OpenAI, storage, Key Vault and monitoring
   - installs the code
5. **Give the app SharePoint access (one command).** On the deployment's **Outputs** page copy **`grantCommand`**,
   open **https://shell.azure.com** (Bash or PowerShell, signed in as the Global Admin) and paste it. It gives the
   app the Microsoft Graph permission `Sites.Manage.All` and restarts the app, so it uses the permission at once. This cannot be part of the portal deployment: Microsoft
   supports Graph permissions in templates only from Azure CLI / PowerShell, and Cloud Shell is Azure CLI in the
   browser. Running it twice is harmless. Closed the Outputs page? Resource group → **Deployments** → the
   deployment → **Outputs**.
6. Within about 15 minutes after that, the app checks the site, every list and column and the AI model, creates the
   `AI-Processed` library, and saves its address and key in **Policy Configuration** (row `azureSetup` last, stage
   `done`). The web part shows **Connected**. Nothing else to copy.

If the deployment fails on "Failure Anomalies" / `Microsoft.AlertsManagement`, run
`az provider register --namespace Microsoft.AlertsManagement` once and deploy again.

If the web part is not Connected 30 minutes after step 5: check that `grantCommand` ran without an error, then open the deployment's **Outputs**, take `setupCheckUrl`, and call
it with the function key (Function App → **Functions → App keys → default**):
```
curl -H "x-functions-key: <key>" "<setupCheckUrl>"
```
It names every failing check (for example a missing list or column).

### What gets created

All in the new resource group, names ending in a short unique suffix:

| Resource | Purpose |
|---|---|
| Function App (Flex Consumption, Python 3.12) with a managed identity | The AI API, the nightly refresh and the 5-minute setup save |
| Managed identity `id-<short name>-<suffix>` | Only installs the code package into storage |
| Azure OpenAI + one model deployment | The AI model, used only by this app (keys turned off) |
| Storage account (no shared keys) | Function App runtime and code package |
| Key Vault | Reserved for future secrets (none stored today) |
| Log Analytics + Application Insights | Logs and errors |
| Role assignments | Lets the app's identity use storage, the model, Key Vault and monitoring, and read its own function key |

Outside the resource group (added by `grantCommand`): the Microsoft Graph application permission
**`Sites.Manage.All`** on the app's identity.
It lets the app read and write items and files and create lists and libraries in the tenant's SharePoint sites; the
app only uses the sites given in the form. It cannot change permissions or delete sites. No app registration or
client secret is created in your tenant.

### Updating and removing

- **Update:** deploy the newer version's button into the **same** resource group with the **same** short name. The
  app rewrites its rows in Policy Configuration.
- **Remove:** delete the resource group, then the rows `apiBaseUrl`, `functionKey`, `functionAppName`,
  `functionAppResourceId`, `templateVersion` and `azureSetup` in Policy Configuration. SharePoint lists and the
  `AI-Processed` library stay. The Graph permission disappears with the app's identity. The Azure OpenAI resource stays
  soft-deleted for 48 hours; purge it in Azure AI Foundry before reinstalling with the same short name.

### Things to know

- The deployed code is readable by anyone with access to the subscription.
- The function key is stored in the Policy Configuration list: keep that list readable by site owners only.
- `gpt-5.4-mini` version `2026-03-17` retires on **2027-09-21**. Before then, update to a template version with its
  successor, or reinstall with another model.

---

## Part 2 – Publish a new version (maintainers)

1. Change the code in `src/` or the template in `infra/main.bicep`.
2. Set the version and rebuild:
   ```
   node scripts/template.js v1.1.3
   ```
   This pins `infra/release.json` to the tag, rebuilds `infra/azuredeploy.json` and prints the Deploy link.
3. Check both paths (with and without a procedure site):
   ```
   az deployment group validate -g <any-test-rg> --template-file infra/azuredeploy.json --parameters appName=test policySiteUrl=https://contoso.sharepoint.com/sites/P procedureSiteUrl=""
   ```
   then `what-if` the same way. Then one real install into a test resource group on a test site.
4. Commit, then tag and push:
   ```
   git tag v1.1.3 && git push origin main v1.1.3
   ```
5. Wait for the **release** workflow: it checks the pins and the client ID, builds `app.zip`, attaches it to the
   GitHub release. Only then send links.
6. Update the version in `docs/SPFX-DEPLOY-HANDOVER.md` in the same release.

Never commit keys, tenant IDs or `local.settings.json`. The repo is public.
