# SOPAI: Azure setup from SPFx, handover

**For:** the SPFx team. **From:** the backend team. **Template version:** `v1.1.3`.

SOPAI is the AI backend behind three assistants: **Employee AI** (answers questions from published policies),
**Management AI** (checks a new policy request for duplicates) and **Procedure AI** (gives technicians approved steps
for a machine fault). It runs in the **customer's own Azure subscription**.

How the setup works:

1. The SPFx **"Azure setup"** button opens the Azure portal form in a **new tab** (one fixed URL, same for every
   customer).
2. The customer's **Global Administrator**, who is also **Owner of a paid Azure subscription**, fills in the form and
   clicks **Create**.
3. The deployment builds everything and installs the code (5-15 minutes).
4. **One step for the Global Admin:** on the deployment's **Outputs** page, copy **`grantCommand`**, open
   **https://shell.azure.com** (Bash or PowerShell) and paste it. It gives the app its SharePoint permission
   (Microsoft Graph `Sites.Manage.All`). Why this is a separate step: Microsoft only allows Microsoft Graph
   permissions in templates from Azure CLI / PowerShell, not from the portal form. Cloud Shell is Azure CLI in the
   browser, so nothing needs to be installed.
5. Within about 15 minutes after that the app tests SharePoint, every list and column, and the AI model. **Only if everything
   passes**, it writes its connection details into the site's **Policy Configuration** list, with the row
   **`azureSetup`** (`"stage": "done"`) written **last**.
6. The web part reads those rows and shows **Connected**.

---

## 1. The button

```ts
const AZURE_SETUP_URL =
  "https://portal.azure.com/#create/Microsoft.Template/uri/" +
  "https%3A%2F%2Fraw.githubusercontent.com%2FVeeleadGit%2FSOPAI%2Fv1.1.3%2Finfra%2Fazuredeploy.json" +
  "/createUIDefinitionUri/" +
  "https%3A%2F%2Fraw.githubusercontent.com%2FVeeleadGit%2FSOPAI%2Fv1.1.3%2Finfra%2FcreateUiDefinition.json";

private openAzureSetup(): void {
  window.open(AZURE_SETUP_URL, "_blank", "noopener");
}
```

- Show the button to site owners only (convenience; the deployment itself needs a Global Admin).
- Show the **site address** next to the button with a copy icon (`this.context.pageContext.web.absoluteUrl`): the
  admin pastes it into the form. The portal cannot pre-fill it.
- Add a **"Check again"** button that re-reads the Policy Configuration rows (section 4).
- No `webApiPermissionRequests` are needed. Remove any added earlier.

## 2. What the admin fills in the portal form

| Field | Value |
|---|---|
| Subscription, Resource group, Region | A paid subscription; **Create new** resource group; a region with model quota |
| Short name | 3-12 lowercase letters or digits (used in the Azure resource names) |
| AI model, Capacity | Only models available in the region are listed. `gpt-5.4-mini` recommended, capacity 50 |
| Policy site address | The site the web part runs on, e.g. `https://contoso.sharepoint.com/sites/PolicyAndProcedure` |
| Procedure site address | Optional. Empty turns Procedure AI off |
| Nightly refresh | NCRONTAB in UTC; default `0 30 20 * * *` = 02:00 IST |

If the portal asks **"Do you trust the authors' code?"**, choose **Yes**, or the model list stays empty.

After **Create** finishes: **Outputs → `grantCommand`** → copy → open https://shell.azure.com → paste → Enter. It looks
like this (the resource group and ID are filled in for each install):

```
az deployment group create -g <resource group> -n sopai-grant --template-uri https://raw.githubusercontent.com/VeeleadGit/SOPAI/v1.1.3/infra/grant.json -p principalId=<app identity id> && az functionapp restart -g <resource group> -n <function app>
```

The restart matters: without it the app can keep using its old sign-in token (without the permission) for hours.

Running it twice is harmless. If the Outputs page was closed: Azure portal → the resource group → **Deployments** →
the SOPAI deployment → **Outputs**.

## 3. What the SPFx package must create (before the button is used)

On the **policy site**. The app finds every list by its **web address** inside the site, not by its title.

| List / library | Web address | Required columns |
|---|---|---|
| Policy Documents (library) | `PolicyDocuments` | `VL_DocumentId`, `VL_Status` (choices `Draft`, `Under Review`, `Pending Approval`, `Published`, `Inactive`), `VL_Version`, `VL_EffectiveDate`, `VL_PublishedOn`, `VL_Department` (lookup), `VL_Category` (lookup) |
| Procedure Documents (library) | `ProcedureDocuments` | Same as Policy Documents |
| Policy Departments | `Lists/PolicyDepartments` | `Title` |
| Policy Categories | `Lists/PolicyCategories` | `Title` |
| **Policy Configuration** | `Lists/PolicyConfiguration` | `Title`, `VL_Value` (Multiple lines of text, plain). **Site owners only** (it will hold the function key) |
| AI-Processed | created by the app | **Do not create.** Recommended: remove normal users' access after it appears |

On the **procedure site** (only if Procedure AI is used): `Procedures` (library) and `Lists/ProcedureSteps`, columns
in [spfx-requirements.md](spfx-requirements.md) Part 1. Missing procedure lists do not block the setup; Procedure AI
stays off until they exist.

Checked on the test site `/sites/PolicyAndProcedure`: every list and column above exists except the procedure lists.

## 4. The rows the app writes in Policy Configuration

`Title` = row name, `VL_Value` = value. The app only adds or updates these rows; it never touches other rows.

| Title | VL_Value |
|---|---|
| `apiBaseUrl` | `https://func-<short name>-<suffix>.azurewebsites.net/api` |
| `functionKey` | The function key (secret) |
| `functionAppName` | `func-<short name>-<suffix>` |
| `functionAppResourceId` | `/subscriptions/…/resourceGroups/…/providers/Microsoft.Web/sites/…` |
| `templateVersion` | `v1.1.3` |
| **`azureSetup`** (written **last**) | JSON, below |

```json
{
  "stage": "done",
  "apiBaseUrl": "https://func-<short name>-<suffix>.azurewebsites.net/api",
  "functionAppName": "func-<short name>-<suffix>",
  "templateVersion": "v1.1.3",
  "procedureAiEnabled": false,
  "installedOn": "2026-12-30T15:49:00+00:00",
  "updatedOn": "2026-12-30T15:49:00+00:00"
}
```

| What the web part finds | Show |
|---|---|
| No `azureSetup` row | "Not set up" + Azure setup button. If the admin deployed less than 15-20 minutes ago: "Setting up, check again in a few minutes" |
| `azureSetup.stage` = `saving` | "Updating…" (the app is rewriting the values; read again shortly) |
| `azureSetup.stage` = `done` | "Connected (`templateVersion`)". Read `apiBaseUrl` and `functionKey` |

**Only trust the values when `stage` is `done`.** On an update the app first sets `stage` to `saving`, rewrites the
values, then sets `done` again.

**Your existing rows:** the test site already has SPFx rows `AiMode` (`mock`), `AiAskUrl`, `AiCheckUrl`,
`AiProcessUrl`, `AiTestFunctionKey`, `AiAgentSetupStatus`. The backend does **not** write those. Either read the rows
above instead, or map them:

| Your row | Take from |
|---|---|
| `AiAskUrl` | `apiBaseUrl` + `/employee/ask` |
| `AiCheckUrl` | `apiBaseUrl` + `/management/check` |
| `AiProcessUrl` | `apiBaseUrl` + `/process` |
| `AiTestFunctionKey` | `functionKey` |
| `AiMode`, `AiAgentSetupStatus` | Your values (e.g. live / completed) when `azureSetup.stage` is `done` |

If you prefer the backend to fill your rows directly, send us the exact values you expect in `AiMode` and
`AiAgentSetupStatus`.

## 5. Calling the AI

`POST {apiBaseUrl}/<route>` with header `x-functions-key: {functionKey}` and a JSON body. Full formats: [api.md](api.md).

| Assistant | Route | Use |
|---|---|---|
| Employee AI | `employee/ask` | Chat: `{"question": "...", "allowedDocumentIds": [...]}` (optional audience filter) |
| Management AI | `management/check` | `{"title", "type": "Policy|Procedure", "department", "description"}` |
| Procedure AI | `procedure/ask` | Hide it when `procedureAiEnabled` is `false` |
| Processing | `process` | Call after Publish / new version / Inactive (also runs nightly) |

Calls without the key or with a wrong key get **401**. Bad input gets **400** with a plain message.

**The key:** anyone who can read Policy Configuration can call the AI API. Keep that list **site owners only**, and
never put the key in the .sppkg or source code. A later version can replace the key with Entra ID sign-in.

## 6. What happens after Create (for support)

| Step | Who | Time |
|---|---|---|
| Azure resources, AI model, code install | Azure deployment | 5-15 min |
| SharePoint permission `Sites.Manage.All` for the app | The Global Admin runs `grantCommand` in Cloud Shell | 1 min |
| Permission becomes active | Microsoft | Usually within 15 min |
| Checks: site, every list and column, AI-Processed library (created if missing), AI model | The app, every 5 min until all pass | Usually the first run |
| Save the rows, `azureSetup` last | The app | Right after the checks pass |

If the rows never appear, first check that `grantCommand` was run (Azure portal → Microsoft Entra ID → Enterprise
applications → filter *Managed Identities* → `func-…` → Permissions should list `Sites.Manage.All`). Then: the **Outputs** of the deployment show `setupCheckUrl`. Opening it with the function key
(Azure portal → the Function App → App keys) lists exactly which check fails, e.g. a missing list or column.

**What `Sites.Manage.All` allows:** the app can read and write items and files, and create lists and libraries, in the
tenant's SharePoint sites. It uses it only for the sites given in the form. It cannot change permissions or delete
sites.

## 7. Updating and uninstalling

- **Update:** the admin opens the new version's button URL and deploys into the **same resource group with the same
  short name**. The app rewrites the rows (`saving` → `done`). The permission stays; `grantCommand` is not needed again.
- **Reinstall into a new resource group:** the new install takes the rows over once. The old install sees that the
  rows name another app and stops writing. Delete the old resource group afterwards.
- **Uninstall:** delete the resource group in the Azure portal, then delete the six rows above. SharePoint lists and
  the AI-Processed library stay. Reusing the same short name within 48 hours may fail (the deleted Azure OpenAI
  resource is kept that long).

## 8. Test checklist (please report back)

- [ ] Button opens the portal form in a new tab.
- [ ] Global Admin deploys from the portal form → deployment **Succeeded**, Outputs show `grantCommand`.
- [ ] Global Admin runs `grantCommand` in Cloud Shell → within about 20 minutes the six rows exist and `azureSetup.stage` is `done`.
- [ ] Web part shows Connected and the Employee AI answers with the saved key.
- [ ] A missing list (e.g. Policy Categories renamed): no rows are written; the setup check names the list.
- [ ] Deploying again into the same resource group: rows updated, nothing duplicated.
- [ ] Empty procedure site: `procedureAiEnabled` is `false`, Procedure AI panel hidden.

## 9. Tested by the backend team (30 Dec 2026, test site `/sites/PolicyAndProcedure`)

Passed: deployment with the Graph permission, all checks, AI-Processed created by the app, rows saved with
`azureSetup` last, saved key matches the real key, second run changes nothing, Employee AI and Management AI on dummy
policies, 401 without a key. Dummy data was deleted afterwards.

Not yet verified: Procedure AI on a real procedure site (the test site has no procedure lists).
