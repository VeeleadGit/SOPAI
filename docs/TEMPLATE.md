# SOPAI one-click setup

Part 1 is for customers who install SOPAI. Part 2 is for the maintainers who publish a new version.

---

## Part 1 – Install SOPAI

### Before you start

| You need | Why |
|---|---|
| **Global Administrator** in Microsoft Entra ID | Approves the "Contract AI Installer" app (the publisher's installer) once and gives the backend access to your SharePoint site |
| **Owner** of a **paid** Azure subscription in the same tenant (same person) | The install creates resources and assigns roles. Free trial subscriptions get no Azure OpenAI quota |
| Azure OpenAI **GlobalStandard quota** in your region | Default `gpt-5.4-mini`, 50 thousand tokens per minute. The installer lists only models with enough free quota |
| The SOPAI SharePoint (SPFx) app installed on the policy site | It creates the lists the AI reads ([spfx-requirements.md](spfx-requirements.md)) and the **SOPAI Settings** list where the results are saved |

### Install (recommended): Azure setup button

1. Open the SOPAI web part on the policy site → **Azure setup**.
2. **Sign in with Microsoft** as the Global Admin. First time only: approve "Contract AI Installer" for your organisation.
3. Pick the subscription, region, model, capacity, the procedure site (optional) and the nightly refresh time.
4. **Install.** About 10-20 minutes. The page:
   - registers the Azure providers it needs and creates resource group `rg-sopai-<short name>`
   - deploys the template (Function App, Azure OpenAI, storage, Key Vault, monitoring)
   - gives the app access to **the policy site only** (manage) and the procedure site (read), nothing else
   - waits until the app's setup check is green, reads the existing documents once
   - saves the API address and key in the **SOPAI Settings** list
5. "Connected". The web part shows it too. Nothing to copy, no script to run.

Closed the window during install? Click **Azure setup** again: it resumes.

If your tenant blocks app consent, a Global Admin approves "Contract AI Installer" first in Entra admin center →
Enterprise applications, then repeats step 2.

### Install (fallback): Deploy to Azure button

For admins who prefer the Azure portal. More manual work.

1. Click **Deploy to Azure** in the [README](../README.md). Answer **Yes** to "Do you trust the authors' code?" or
   the model list stays empty.
2. Fill in the form (a **new** resource group), **Review + create → Create**. If it fails on
   "Failure Anomalies" / `Microsoft.AlertsManagement`, run
   `az provider register --namespace Microsoft.AlertsManagement` once and deploy again.
3. From the deployment's **Outputs**, copy `functionAppName` and `grantTo`.
4. As Global Admin, give the app access to the site(s) with [infra/site-access.ps1](../infra/site-access.ps1)
   (needs the `Microsoft.Graph.Authentication` PowerShell module):
   ```powershell
   ./site-access.ps1 -Mode Grant -SiteUrl https://contoso.sharepoint.com/sites/Policies -FunctionAppName <functionAppName> -Identity <grantTo> -TenantId <tenant ID>
   # only if Procedure AI is used:
   ./site-access.ps1 -Mode Grant -SiteUrl https://contoso.sharepoint.com/sites/ProcedureIntelligence -FunctionAppName <functionAppName> -Identity <grantTo> -TenantId <tenant ID> -SiteRole read
   ```
5. Wait 5-10 minutes. Key: Function App → **Functions → App keys → default**. Then:
   ```
   curl -H "x-functions-key: <key>" "<setupCheckUrl>"
   curl -X POST -H "x-functions-key: <key>" -H "Content-Type: application/json" -d "{}" "<apiBaseUrl>/process"
   ```
6. Enter `apiBaseUrl` and the key in the SOPAI web part's settings.

### What gets created

All in the new resource group, names ending in a short unique suffix:

| Resource | Purpose |
|---|---|
| Function App (Flex Consumption, Python 3.12) with a managed identity | The AI API and the nightly refresh |
| Azure OpenAI + one model deployment | The AI model, used only by this app (keys turned off) |
| Storage account (no shared keys) | Function App runtime and code package |
| Key Vault | Reserved for future secrets (none stored today) |
| Log Analytics + Application Insights | Logs and errors |
| Role assignments | Lets the app's identity use storage, the model, Key Vault and monitoring |

Outside the resource group (by the installer page or the script): Microsoft Graph `Sites.Selected` on the app's
identity, and a site permission on the policy site (manage) and the procedure site (read). The app cannot open any
other SharePoint site. No app registration or client secret is created in your tenant.

### Updating and removing

- **Update:** click **Azure setup** again after a new version is published (or deploy the newer button into the
  **same** resource group with the **same** short name).
- **Remove:** delete the resource group, then the `aiBackend` row in SOPAI Settings. SharePoint lists and the
  `AI-Processed` library stay. The Azure OpenAI resource stays soft-deleted for 48 hours; purge it in Azure AI Foundry
  before reinstalling with the same short name. To take away site access only:
  `./site-access.ps1 -Mode Undo …`.

### Updating from an older version

Versions before the installer page could grant tenant-wide `Sites.ReadWrite.All` and `Sites.Manage.All`. Azure does
not remove them by itself.
- **Azure setup button:** removes them automatically after the new one-site access works.
- **By hand** (Global Admin, after the setup check is green):
  ```powershell
  Connect-MgGraph -Scopes "AppRoleAssignment.ReadWrite.All","Application.Read.All"
  $mi = Get-MgServicePrincipal -Filter "displayName eq '<functionAppName>'"
  Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $mi.Id | Format-Table Id, AppRoleId
  Remove-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $mi.Id -AppRoleAssignmentId <Id>
  ```
  (`site-access.ps1 -Mode Grant` also removes them.)

### Things to know

- The deployed code is readable by anyone with access to the subscription.
- The function key is stored in the SOPAI Settings list: keep that list readable by admins only.
- `gpt-5.4-mini` version `2026-03-17` retires on **2027-09-21**. Before then, update to a template version with its
  successor, or reinstall with another model.

---

## Part 2 – Publish a new version (maintainers)

One-time, by a repo admin: GitHub repo → Settings → Pages → Source: **Deploy from a branch** → `gh-pages` / `(root)`. The installer page signs in with the publisher's existing
multi-tenant installer app; its redirect URI list must include `https://veeleadgit.github.io/SOPAI/installer/redirect.html`.

1. Change the code in `src/`, the template in `infra/main.bicep` or the page in `installer/`.
2. Set the version and rebuild:
   ```
   node scripts/template.js v1.0.1
   ```
   This pins `infra/release.json` and `installer/installer.config.json` to the tag, rebuilds `infra/azuredeploy.json`
   and prints the Deploy link and installer URL.
3. Check both paths (with and without a procedure site):
   ```
   az deployment group validate -g <any-test-rg> --template-file infra/azuredeploy.json --parameters appName=test policySiteUrl=https://contoso.sharepoint.com/sites/P procedureSiteUrl=""
   ```
   then `what-if` the same way, and `node --check` on `installer/*.js`.
4. Commit, then tag and push:
   ```
   git tag v1.0.1 && git push origin main v1.0.1
   ```
5. Wait for the **release** workflow: it checks the pins and the client ID, builds `app.zip`, attaches it to the
   GitHub release and publishes the installer page. Only then send links.
6. Update the version in `docs/SPFX-DEPLOY-HANDOVER.md` in the same release.

Never commit keys, tenant IDs or `local.settings.json`. The repo is public.
