# SOPAI one-click setup

Part 1 is for customers who install SOPAI. Part 2 is for the maintainers who publish a new version.

---

## Part 1 – Install SOPAI

### Before you start

| You need | Why |
|---|---|
| **Global Administrator** in Microsoft Entra ID | The setup page gives the app access to your SharePoint site; only a Global Admin can approve that. The first time, Microsoft asks you to approve "Contract AI Installer" for your organisation |
| **Owner** of a **paid** Azure subscription in the same tenant (same person) | The install creates resources and assigns roles. Free trial subscriptions get no Azure OpenAI quota |
| Azure OpenAI **GlobalStandard quota** in your region | Default `gpt-5.4-mini`, 50 thousand tokens per minute. The page lists only models with free quota in the region |
| The SOPAI SharePoint (SPFx) app installed on the policy site | It creates the lists the AI reads, including **Policy Configuration** where the app saves its details ([spfx-requirements.md](spfx-requirements.md)) |
| Pop-ups allowed for your SharePoint site | The setup page and the Microsoft sign-in open in pop-up windows |

### Install

1. Open the SOPAI web part on the policy site → **Azure setup**. The setup page opens in a pop-up.
2. **Sign in with Microsoft** as the Global Admin. The page checks your role and that every list and column on the
   site exists. If something is missing it says what, and changes nothing.
3. Choose the subscription, region, AI model and a short name (the resource group becomes `rg-<short name>`).
   Optional: a procedure site and the nightly refresh time.
4. Click **Install** and keep the window open (about 15-25 minutes). The page:
   1. checks you are Owner of the subscription and switches on the Azure services it needs
   2. creates the Azure resources, without the app code
   3. gives the app access to this site only (Microsoft Graph `Sites.Selected` + `write` on the site; `read` on the
      procedure site if given) and adds the `AI-Processed` library
   4. installs the app code
   5. waits until the app has tested SharePoint, every list and the AI model and saved its address and key in
      **Policy Configuration** (row `azureSetup` last, stage `done`)
5. The page shows **Connected**, and the web part shows Connected.

The order matters: the app starts only after it has access. An app that starts without access keeps that first
sign-in for hours.

If the window closes during the install, open **Azure setup** again and choose **Continue that install**. If the page
stops with a message, it says what to do (no quota, Microsoft "unusual activity" block, not Owner, missing list).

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

Outside the resource group: the Microsoft Graph application permission **`Sites.Selected`** on the app's identity,
plus `write` on the policy site (and `read` on the procedure site). The app can open **no other site**. No app
registration or client secret is created in your tenant. The "Contract AI Installer" approval is only for the setup
page, which runs in your browser; it keeps no tokens.

### Updating and removing

- **Update:** open **Azure setup** again from the newer web part and use the **same** subscription and short name. The
  app rewrites its rows in Policy Configuration. Installs from v1.1.x lose their old all-sites permission
  (`Sites.Manage.All`) once the app works with the one-site access.
- **Remove:** delete the resource group, then the rows `apiBaseUrl`, `functionKey`, `functionAppName`,
  `functionAppResourceId`, `templateVersion`, `azureSetup` and `azureInstall` in Policy Configuration. SharePoint lists
  and the `AI-Processed` library stay. The site access disappears with the app's identity. The Azure OpenAI resource
  stays soft-deleted for 48 hours; purge it in Azure AI Foundry before reinstalling with the same short name.

### Things to know

- The deployed code is readable by anyone with access to the subscription.
- The function key is stored in the Policy Configuration list: keep that list readable by site owners only.
- `gpt-5.4-mini` version `2026-03-17` retires on **2027-09-21**. Before then, update to a template version with its
  successor, or reinstall with another model.

---

## Part 2 – Publish a new version (maintainers)

1. Change the code in `src/`, the template in `infra/main.bicep` or the page in `installer/`.
2. Set the version and rebuild:
   ```
   node scripts/template.js v1.2.0
   ```
   This pins `infra/release.json` and `installer/installer.config.json` to the tag and rebuilds `infra/azuredeploy.json`.
3. Tests:
   ```
   python -m unittest discover -s tests -p "test_*.py"
   python tests/installer_page_check.py
   ```
   The second runs the real page in Microsoft Edge against a simulated Azure and Microsoft Graph.
4. Validate both passes against a real subscription (changes nothing):
   ```
   az deployment group validate -g <any-test-rg> --template-file infra/azuredeploy.json --parameters appName=test policySiteUrl=https://contoso.sharepoint.com/sites/P installCode=false
   ```
   and again with `installCode=true`. At most one real install per subscription per day: many installs make Microsoft
   block new Azure OpenAI resources ("unusual activity").
5. Commit, then tag and push:
   ```
   git tag v1.2.0 && git push origin main v1.2.0
   ```
6. Wait for the **release** workflow: it checks the pins and the client ID, builds `app.zip`, attaches it to the
   GitHub release and publishes `installer/` to GitHub Pages. Only then send links.
7. Update the version in `docs/SPFX-DEPLOY-HANDOVER.md` in the same release.

Never commit keys, tenant IDs or `local.settings.json`. The repo is public.
