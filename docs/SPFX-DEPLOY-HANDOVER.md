# SOPAI: Azure setup from SPFx, handover

**For:** the SPFx team. **From:** the backend team. **Template and installer version:** `v1.0.0`.

SOPAI is the AI backend behind three assistants: **Employee AI** (answers questions from published policies),
**Management AI** (checks a new policy request for duplicates) and **Procedure AI** (gives technicians approved steps
for a machine fault). It runs in the **customer's own Azure subscription**: an Azure Function App, its own Azure OpenAI
model, storage, Key Vault and monitoring.

The SPFx app does not call Azure itself. Its **"Azure setup"** button opens our installer page. The page signs the
Global Admin in, installs everything into their Azure subscription, gives the backend access to the policy site (and
the procedure site, if given) only, and writes the results into the **SOPAI Settings** list. SPFx then re-reads that
row. Nobody copies anything and nobody runs a script.

The same page and the same button work for **every customer tenant**: the button passes the site address and tenant
ID, so nothing in this document changes per customer.

Who runs it: a **Global Administrator** who is also **Owner** of a **paid** Azure subscription, in the same tenant as
the site.

---

## 1. What the admin sees

1. **Azure setup** in the web part → popup opens.
2. **Sign in with Microsoft** → first time only in that tenant: consent screen for **"Contract AI Installer"** (our
   publisher's installer app, shared by our products) → **Accept** (tick "Consent on behalf of your organization").
3. Pick **subscription** and **region**, then the SOPAI choices:
   - short name for the Azure resources (3-12 lowercase letters or digits)
   - AI model (only models with enough free quota in that region are listed; `gpt-5.4-mini` recommended)
   - capacity (default 50 thousand tokens per minute, enough for about 100 users)
   - procedure site address (optional; empty = Procedure AI off)
   - nightly refresh time (admin's local time)
4. **Install** → progress for about 10-20 minutes → **"Connected"**. The popup tells the web part, and the web part
   shows Connected.

## 2. Fixed values

| Name | Value |
|---|---|
| `INSTALLER_URL` | `https://veeleadgit.github.io/SOPAI/installer/` |
| `INSTALLER_ORIGIN` | `https://veeleadgit.github.io` |
| Template version | `v1.0.0` |
| Settings list / row | `SOPAI Settings` on the policy site, row `Title = "aiBackend"`, JSON in `SettingValue` |

No `webApiPermissionRequests` are needed for the install. Remove any added earlier for "Windows Azure Service
Management API" or "Microsoft Graph / Application.Read.All".

## 3. What the SPFx package must create (before the button is used)

On the **policy site** (the site the web part runs on):

| List / library | Purpose | Details |
|---|---|---|
| **`SOPAI Settings`** (custom list) | The installer writes the results here | `Title` (built in) + `SettingValue` (Multiple lines of text, **plain text**). **Break inheritance: site owners only** (the row holds the function key) |
| `Policy Documents` (library, versioning on) | Read by Employee AI and Management AI | Columns: [spfx-requirements.md](spfx-requirements.md) Part 1 |
| `Procedure Documents` (library, versioning on) | Same | Same columns as Policy Documents |
| `Policy Departments`, `Policy Categories` (lists) | Lookups read by the AI | `Title` required |
| `AI-Processed` | **Do not create.** The AI creates and fills it | Recommended: remove normal users' access |

On the **procedure site** (only if Procedure AI is used): `Procedures` (library) and `Procedure Steps` (list), exact
columns in [spfx-requirements.md](spfx-requirements.md) Part 1.

At the end of the install the page runs the backend's setup check, which reports any missing list or column by name.

## 4. Code

```ts
const INSTALLER_URL = "https://veeleadgit.github.io/SOPAI/installer/";
const INSTALLER_ORIGIN = "https://veeleadgit.github.io";

private openSetup(): void {
  const url = `${INSTALLER_URL}?site=${encodeURIComponent(this.context.pageContext.web.absoluteUrl)}`
            + `&tenant=${this.context.pageContext.aadInfo.tenantId}`;
  const popup = window.open(url, "installer", "width=760,height=860");
  if (!popup) { this.showMessage("Allow pop-ups for this site, then try again."); return; }
  const onMessage = (e: MessageEvent) => {
    if (e.origin !== INSTALLER_ORIGIN || e.data?.type !== "installer-result") return;
    window.removeEventListener("message", onMessage);
    this.reloadSettings();                    // read the SOPAI Settings row; never use values from the message
    if (e.data.status === "done") popup.close();
  };
  window.addEventListener("message", onMessage);
}
```

- Open it from the **policy site**: the page uses that site as the policy site.
- Show the button only to site admins (convenience; the page itself refuses non-admins).
- Add a **"Check again"** button that calls `reloadSettings()`: if the popup was closed, the row still has the latest
  state.
- The message the page sends is `{ type: "installer-result", status: "done" | "failed", version, message }`. It never
  contains the key or URLs: always read them from the list.

## 5. The settings row (`SettingValue`)

```json
{
  "stage": "deploying | granted | done",
  "subscriptionId": "…",
  "resourceGroup": "rg-sopai-<short name>",
  "deploymentName": "sopai-20270105101500",
  "templateVersion": "v1.0.0",
  "apiBaseUrl": "https://func-<short name>-<suffix>.azurewebsites.net/api",
  "functionKey": "…",
  "functionAppName": "func-<short name>-<suffix>",
  "functionAppResourceId": "/subscriptions/…/resourceGroups/…/providers/Microsoft.Web/sites/…",
  "procedureAiEnabled": true,
  "installedOn": "…",
  "updatedOn": "…"
}
```

| `stage` | Show |
|---|---|
| no row | "Not set up" + Azure setup button |
| `deploying`, `granted` | "Setup not finished" + "Open setup again" (the page resumes) |
| `done` | "Connected (v1.0.0)" |

**Calling the AI** once `stage` is `done`: `POST {apiBaseUrl}/<route>` with header `x-functions-key: {functionKey}`
and a JSON body. Full request/response formats: [api.md](api.md).

| Assistant | Route | Use |
|---|---|---|
| Employee AI | `employee/ask` | Chat; send `allowedDocumentIds` for audience filtering |
| Management AI | `management/check` | Duplicate check on "new policy request" |
| Procedure AI | `procedure/ask` | Technician panel; hide it when `procedureAiEnabled` is `false` |
| Processing | `process` | Call after Publish / new version / Inactive |

**The key:** stored in the `SOPAI Settings` row, so the list must be readable by **site owners only**. Anyone who can
read the key can call the AI API. Never put it in the .sppkg or source code.

## 6. Stages the page runs

| Stage | What happens | Done when |
|---|---|---|
| 1. Sign in + consent | Global Admin signs in; the page checks the admin role | Admin role confirmed |
| 2. Prepare subscription | Registers the Azure providers it needs, creates `rg-sopai-<short name>` | Registered |
| 3. Deploy | Creates the Azure resources and installs the code (5-10 min). Saves `stage: deploying` first, so a closed popup resumes | `Succeeded` |
| 4. Site access | Gives the app `Sites.Selected` + **manage** on the policy site and **read** on the procedure site. No other site | Granted (`stage: granted`) |
| 5. Ready | Polls the backend's setup check (permissions take 5-10 min) | `ready: true` |
| 6. First read | Reads the existing documents once (large libraries finish in the nightly run) | Done or deferred |
| 7. Save | Writes the row above, tells the web part | `stage: done` |

Every stage is safe to run again: running setup on a finished install changes nothing.

## 7. Messages the page may show

| Message | Meaning / what to tell the admin |
|---|---|
| Open this page from the Azure setup button in the SharePoint app | Opened without `site`/`tenant`, or with bad values |
| Only a Global Administrator can run this setup. Nothing was changed | Wrong person |
| Consent screen blocked / "needs admin approval" | The tenant blocks app consent: approve "Contract AI Installer" in Entra admin center → Enterprise applications, then retry |
| You signed in to a different organisation than this SharePoint site | Wrong account |
| The list "SOPAI Settings" is missing on this site | Install or update the SPFx app first; nothing was changed |
| You must be Owner of the Azure subscription / no active subscription | Contributor is not enough; free trials have no model quota |
| No model has enough free quota in this region | Pick another region or lower the capacity |
| Microsoft blocked creating Azure OpenAI in this subscription | Azure support request with the tracking ID, or another subscription |
| A resource with this short name already exists or was deleted in the last 48 hours | Choose another short name |
| The code install failed because permissions were still spreading | Open Azure setup again: it resumes |
| Installed, but not ready yet. … | Lists the failing checks (missing list/column, permission still spreading); open setup again later |
| This deployment cannot be trusted … Nothing was granted | The saved resume details were changed; start a new install |

## 8. Updating and uninstalling

- **Update:** the same button after we publish a new version. It updates the same resource group and keeps the row.
- **Uninstall:** delete the resource group in the Azure portal, then delete the `aiBackend` row. SharePoint lists and
  the `AI-Processed` library stay. Reinstalling with the same short name within 48 hours may fail (the deleted Azure
  OpenAI resource is kept that long).

## 9. Test checklist (please report the results back)

- [ ] Global Admin: consent → install → Connected; the row holds the values above.
- [ ] Non-admin: the page refuses, nothing created.
- [ ] `SOPAI Settings` missing: the page says so before changing anything.
- [ ] Close the popup during install; "Open setup again" resumes.
- [ ] Pop-ups blocked: the clear message shows.
- [ ] Run setup again on a finished install: still Connected, nothing duplicated.
- [ ] Empty procedure site: `procedureAiEnabled` is `false`, Procedure AI panel hidden.
- [ ] `POST {apiBaseUrl}/employee/ask` works with the saved key.

Report: which items passed, the exact text of any message, and how long the install took.

## 10. Not yet verified by the backend team

- A full install through the page in a customer-like tenant (sign-in, consent, deploy, site access, save).
- That SharePoint accepts the `manage` site role directly; the page falls back to "create with write, then raise to
  manage" if not.
- Resume after closing the popup.
