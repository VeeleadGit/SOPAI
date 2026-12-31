# SOPAI: Azure setup from SPFx, handover

**For:** the SPFx team. **From:** the backend team. **Agent version of this guide:** [SPFX-AGENT-GUIDE.md](SPFX-AGENT-GUIDE.md). **Template version:** `v1.2.0`.

SOPAI is the AI backend behind three assistants: **Employee AI** (answers questions from published policies),
**Management AI** (checks a new policy request for duplicates) and **Procedure AI** (gives technicians approved steps
for a machine fault). It runs in the **customer's own Azure subscription**.

**What changed in v1.2.0:** the Azure portal button is gone. Microsoft refused the SharePoint permission when the
template was started from the portal (`Authorization_RequestDenied`, even for a Global Administrator). The button now
opens **our setup page**, which does everything in one go. The rows the web part reads (section 4) are **unchanged**.

How the setup works:

1. The SPFx **"Azure setup"** button opens the setup page in a **pop-up window**, with the site address and tenant ID.
2. The customer's **Global Administrator**, who is also **Owner of a paid Azure subscription**, signs in. The first
   time, Microsoft asks them to approve **"Contract AI Installer"** for the organisation.
3. The page checks the account, this site's lists and columns, the subscription and the AI quota **before creating
   anything**. The admin chooses subscription, region, model and a short name, and clicks **Install**.
4. The page creates the Azure resources, gives the app access to **this site only**, installs the app, and waits until
   the app has tested SharePoint and the AI model. About 15-25 minutes. No command, no script.
5. The **app itself** then writes its address and key into the site's **Policy Configuration** list, with the row
   **`azureSetup`** (`"stage": "done"`) written **last**. The page tells the web part, and shows **Connected**.

---

## 1. The button

```ts
const SETUP_PAGE = "https://veeleadgit.github.io/SOPAI/installer/";
const SETUP_ORIGIN = "https://veeleadgit.github.io";

private openAzureSetup(): void {
  const site = this.context.pageContext.web.absoluteUrl;
  const tenant = this.context.pageContext.aadInfo.tenantId.toString();
  const url = `${SETUP_PAGE}?site=${encodeURIComponent(site)}&tenant=${encodeURIComponent(tenant)}`;
  const popup = window.open(url, "sopai-setup", "popup,width=720,height=860");
  if (!popup) { this.showMessage("Allow pop-ups for this SharePoint site, then click Azure setup again."); return; }

  const onMessage = (e: MessageEvent): void => {
    if (e.origin !== SETUP_ORIGIN || e.source !== popup || e.data?.type !== "installer-result") return;
    window.removeEventListener("message", onMessage);
    this.readSettingsAgain();   // section 4: re-read Policy Configuration; never trust the message alone
  };
  window.addEventListener("message", onMessage);
}
```

- The message is `{ type: "installer-result", status: "done" | "failed", version, message }`. It **never contains the
  key**. Always re-read Policy Configuration (section 4) and decide from `azureSetup`.
- Show the button to site owners (convenience; the page itself refuses anyone who is not a Global Administrator).
- Add a **"Check again"** button that re-reads the rows, for when the admin closed the pop-up.
- No `webApiPermissionRequests` and no Azure permissions are needed in the .sppkg. Remove any added earlier.
- The page refuses to run inside an iframe: use `window.open`, not an embedded frame.

## 2. What the admin sees on the page

| Step | What happens |
|---|---|
| Sign in | Microsoft sign-in pop-up. Refused (nothing changed): not Global Administrator, account from another organisation, consent not given, pop-up blocked |
| Site check | Every list and column in section 3. If one is missing, the page names it and stops. Nothing is changed |
| Choose | Subscription (Owner required), region (only regions that support it), AI model (only models with free quota there, `gpt-5.4-mini` recommended), short name (resource group `rg-<short name>`), procedure site (optional), nightly refresh time (local time) |
| Install | 1. Prepare the subscription 2. Create the Azure resources 3. Give the app access to this site 4. Install the app 5. Test the app and save its settings |
| Connected | The app answered, tested SharePoint and the AI model, and saved its rows |

If the window is closed during the install, opening Azure setup again offers **"Continue that install"**. Running it
again duplicates nothing.

## 3. What the SPFx package must create (before the button is used)

On the **policy site**. The page and the app find every list by its **web address** inside the site, not by its title.

| List / library | Web address | Required columns |
|---|---|---|
| Policy Documents (library) | `PolicyDocuments` | `VL_DocumentId`, `VL_Status` (choices `Draft`, `Under Review`, `Pending Approval`, `Published`, `Inactive`), `VL_Version`, `VL_EffectiveDate`, `VL_PublishedOn`, `VL_Department` (lookup), `VL_Category` (lookup) |
| Procedure Documents (library) | `ProcedureDocuments` | Same as Policy Documents |
| Policy Departments | `Lists/PolicyDepartments` | `Title` |
| Policy Categories | `Lists/PolicyCategories` | `Title` |
| **Policy Configuration** | `Lists/PolicyConfiguration` | `Title`, `VL_Value` (Multiple lines of text, plain). **Site owners only** (it will hold the function key) |
| AI-Processed | created by the setup page | **Do not create.** Recommended: remove normal users' access after it appears |

On the **procedure site** (only if the admin enters one): `Procedures` (library) and `Lists/ProcedureSteps`, columns
in [spfx-requirements.md](spfx-requirements.md) Part 1. The page checks them before creating anything.

Checked on the test site `/sites/PolicyAndProcedure` (read only): every policy-site list and column above exists.

## 4. The rows in Policy Configuration (unchanged from v1.1.x)

`Title` = row name, `VL_Value` = value. The app only adds or updates these rows; it never touches other rows.

| Title | VL_Value | Written by |
|---|---|---|
| `apiBaseUrl` | `https://func-<short name>-<suffix>.azurewebsites.net/api` | the app |
| `functionKey` | The function key (secret) | the app |
| `functionAppName` | `func-<short name>-<suffix>` | the app |
| `functionAppResourceId` | `/subscriptions/…/resourceGroups/…/providers/Microsoft.Web/sites/…` | the app |
| `templateVersion` | `v1.2.0` | the app |
| **`azureSetup`** (written **last**) | JSON, below | the app |
| `azureInstall` | The setup page's own progress (resource group, stage). **No key. Ignore it** | the page |

```json
{
  "stage": "done",
  "apiBaseUrl": "https://func-<short name>-<suffix>.azurewebsites.net/api",
  "functionAppName": "func-<short name>-<suffix>",
  "templateVersion": "v1.2.0",
  "procedureAiEnabled": false,
  "installedOn": "2026-12-31T10:00:00+00:00",
  "updatedOn": "2026-12-31T10:00:00+00:00"
}
```

| What the web part finds | Show |
|---|---|
| No `azureSetup` row | "Not set up" + Azure setup button |
| `azureSetup.stage` = `saving` | "Updating…" (the app is rewriting the values; read again shortly) |
| `azureSetup.stage` = `done` | "Connected (`templateVersion`)". Read `apiBaseUrl` and `functionKey` |

**Only trust the values when `stage` is `done`.** The app writes them only after it has tested SharePoint, every list
and column, and the AI model.

**Your existing rows:** the test site has SPFx rows `AiMode` (`mock`), `AiAskUrl`, `AiCheckUrl`, `AiProcessUrl`,
`AiTestFunctionKey`, `AiAgentSetupStatus`. The backend does **not** write those. Either read the rows above instead, or
map them:

| Your row | Take from |
|---|---|
| `AiAskUrl` | `apiBaseUrl` + `/employee/ask` |
| `AiCheckUrl` | `apiBaseUrl` + `/management/check` |
| `AiProcessUrl` | `apiBaseUrl` + `/process` |
| `AiTestFunctionKey` | `functionKey` |
| `AiMode`, `AiAgentSetupStatus` | Your values (e.g. live / completed) when `azureSetup.stage` is `done` |

## 5. Calling the AI

`POST {apiBaseUrl}/<route>` with header `x-functions-key: {functionKey}` and a JSON body. Full formats: [api.md](api.md).

| Assistant | Route | Use |
|---|---|---|
| Employee AI | `employee/ask` | Chat: `{"question": "...", "allowedDocumentIds": [...]}` (optional audience filter) |
| Management AI | `management/check` | `{"title", "type": "Policy|Procedure", "department", "description"}` |
| Procedure AI | `procedure/ask` | Hide it when `procedureAiEnabled` is `false` |
| Processing | `process` | Call after Publish / new version / Inactive (also runs nightly) |

Calls without the key or with a wrong key get **401**. Bad input gets **400** with a plain message.

**Who can read the key:** everyone who can read Policy Configuration, Owners and Contributors of the Azure resource
group, and the app itself. Keep the list **site owners only**, and never put the key in the .sppkg or source code.

## 6. Access the app gets

| What | Where | Why |
|---|---|---|
| Microsoft Graph `Sites.Selected` | The app's managed identity | Opens nothing by itself; only the sites below |
| `write` on the policy site | This site only | Read documents and lists, write its JSON files to AI-Processed, write its rows to Policy Configuration |
| `read` on the procedure site | Only if one was given | Read Procedures and Procedure Steps |

No other site. No app registration or secret is created in the customer's tenant. Installs from v1.1.x had
`Sites.Manage.All` (all sites); the page removes it once the app works with the one-site access.

If the rows never appear: open Azure setup again. It continues where it stopped and names what is missing.

## 7. Updating and uninstalling

- **Update:** open Azure setup again (from the new web part version), use the **same subscription and short name**.
  The app rewrites the rows (`saving` → `done`).
- **Reinstall into a new resource group:** the newest install takes the rows over. The old install sees that the rows
  name another app and stops writing. Delete the old resource group afterwards.
- **Uninstall:** delete the resource group in the Azure portal, then delete the rows above. SharePoint lists and the
  AI-Processed library stay. Reusing the same short name within 48 hours may fail (the deleted Azure OpenAI resource
  is kept that long).

## 8. Test checklist (please report back)

- [ ] Button opens the setup page in a pop-up, with `site` and `tenant` filled in.
- [ ] Pop-ups blocked: the web part says so.
- [ ] A site owner who is not Global Administrator: refused at sign-in, nothing created.
- [ ] Global Admin installs → page shows **Connected** → the web part receives the message and re-reads the rows →
      `azureSetup.stage` is `done`.
- [ ] Web part shows Connected and the Employee AI answers with the saved key.
- [ ] Close the pop-up during the install, open it again → "Continue that install" → Connected.
- [ ] A missing list (e.g. Policy Categories renamed): the page names it at sign-in, nothing is created.
- [ ] Empty procedure site: `procedureAiEnabled` is `false`, Procedure AI panel hidden.

## 9. Test status (31 Dec 2026)

See [TEST-REPORT.md](TEST-REPORT.md). **Not ready for customers yet:** one full install through the published page,
clicked by a person in a browser, is still missing.
