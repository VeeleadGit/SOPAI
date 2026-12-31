# SOPAI Azure setup: guide and agent prompt for the SPFx team

**For:** the SPFx team and the coding agent they use. **Backend version:** `v1.2.0`.
**Short version:** the "Azure setup" button opens our setup page in a pop-up. A Global Administrator signs in, picks a
few options and clicks Install. About 15-25 minutes later the backend writes its address and key into the site's
**Policy Configuration** list. The web part then reads those rows and shows "Connected".

Contents:

1. [What happens, step by step](#1-what-happens-step-by-step)
2. [Who does what](#2-who-does-what)
3. [What must exist on the site before the button is used](#3-what-must-exist-on-the-site-before-the-button-is-used)
4. [Prompt for your coding agent](#4-prompt-for-your-coding-agent) (copy and paste)
5. [How to test](#5-how-to-test)
6. [If something goes wrong](#6-if-something-goes-wrong)
7. [What to send back to us](#7-what-to-send-back-to-us)

Links:

| What | Link |
|---|---|
| Setup page (the button opens this) | https://veeleadgit.github.io/SOPAI/installer/ |
| Full technical handover (rows, API, access) | https://github.com/VeeleadGit/SOPAI/blob/main/docs/SPFX-DEPLOY-HANDOVER.md |
| API formats | https://github.com/VeeleadGit/SOPAI/blob/main/docs/api.md |
| List and column requirements | https://github.com/VeeleadGit/SOPAI/blob/main/docs/spfx-requirements.md |
| Test report | https://github.com/VeeleadGit/SOPAI/blob/main/docs/TEST-REPORT.md |

---

## 1. What happens, step by step

| # | Who | What they see or do |
|---|---|---|
| 1 | Site owner | Opens the SOPAI web part. It shows **"Not set up"** and an **Azure setup** button |
| 2 | Global Admin | Clicks **Azure setup**. A **pop-up window** opens with our setup page (not the Azure portal) |
| 3 | Global Admin | Clicks **Sign in** and signs in with their Microsoft work account |
| 4 | Global Admin | First time only: Microsoft asks to approve **"Contract AI Installer"** for the organisation. Tick "Consent on behalf of your organisation" and click **Accept** |
| 5 | Setup page | Checks the account is Global Administrator, and checks every list and column on the site. If anything is missing it names it and stops. **Nothing is created yet** |
| 6 | Global Admin | Fills in the form: **subscription**, **region**, **AI model** (`gpt-5.4-mini` recommended), **short name** (e.g. `sopai`), optional **procedure site**, **nightly refresh time** |
| 7 | Global Admin | Clicks **Install** |
| 8 | Setup page | Runs 5 steps and shows progress: Prepare the subscription → Create the Azure resources → Give the app access to this site → Install the app → Test the app and save its settings |
| 9 | Backend app | Tests SharePoint and the AI model, then writes its rows into **Policy Configuration**. The row `azureSetup` with `"stage": "done"` is written **last** |
| 10 | Setup page | Shows **Connected** and sends a message to the web part |
| 11 | Web part | Re-reads Policy Configuration, sees `azureSetup.stage = done`, shows **Connected**. The AI assistants now work |

No command line, no Cloud Shell, no Azure portal, no script.

### The rows the backend writes into Policy Configuration

List web address: `Lists/PolicyConfiguration`. Column `Title` = row name, column `VL_Value` = value.
**The list name is fixed. The backend always writes here.**

| Title | VL_Value |
|---|---|
| `apiBaseUrl` | `https://func-<short name>-<suffix>.azurewebsites.net/api` |
| `functionKey` | The function key (secret) |
| `functionAppName` | `func-<short name>-<suffix>` |
| `functionAppResourceId` | `/subscriptions/…/resourceGroups/…/providers/Microsoft.Web/sites/…` |
| `templateVersion` | `v1.2.0` |
| `azureSetup` (last) | `{"stage":"done","apiBaseUrl":"…","functionAppName":"…","templateVersion":"v1.2.0","procedureAiEnabled":false,"installedOn":"…","updatedOn":"…"}` |
| `azureInstall` | Setup page progress. No key. **Ignore it** |

## 2. Who does what

| Task | Who |
|---|---|
| Build the button and the "read the rows" logic in the web part | **Your coding agent** (prompt in section 4) |
| Create the lists and columns on the site | Your SPFx package (already done, per your team) |
| Click Azure setup, sign in, approve, click Install | **A person** who is Global Administrator. An agent cannot do this step: Microsoft sign-in, MFA and the approval screen need a person |
| Create Azure resources, give access, install, test, save the rows | The setup page and backend, automatically |

**Requirements for the person clicking Install:**
- **Global Administrator** of the Microsoft 365 tenant.
- **Owner** of a **paid** Azure subscription (free trial subscriptions get no AI quota).
- Pop-ups allowed for the SharePoint site.
- Use a **new short name** each test (e.g. `sopaitest1`, `sopaitest2`). Lowercase letters and numbers, 3-12 characters.

## 3. What must exist on the site before the button is used

The setup page finds lists by their **web address**, not their title.

| List / library | Web address | Columns |
|---|---|---|
| Policy Documents (library) | `PolicyDocuments` | `VL_DocumentId`, `VL_Status`, `VL_Version`, `VL_EffectiveDate`, `VL_PublishedOn`, `VL_Department`, `VL_Category` |
| Procedure Documents (library) | `ProcedureDocuments` | same as above |
| Policy Departments | `Lists/PolicyDepartments` | `Title` |
| Policy Categories | `Lists/PolicyCategories` | `Title` |
| Policy Configuration | `Lists/PolicyConfiguration` | `Title`, `VL_Value` (multiple lines, plain text). **Site owners only**, because it holds the key |
| AI-Processed | **do not create** | The setup page creates it |

Procedure site (only if one is entered): `Procedures` library (`PI_DocId`, `PI_Revision`, `PI_Lifecycle`,
`PI_Equipment`, `PI_DocType`, `PI_Criticality`) and `Lists/ProcedureSteps`. Full list in spfx-requirements.md.

---

## 4. Prompt for your coding agent

Copy everything inside the box and give it to your agent, in your SPFx project folder.

````text
You are working in our SPFx web part project for SOPAI (Policy & Procedure AI).
Goal: add a one-click "Azure setup" button that opens the SOPAI setup page in a pop-up, and make the web part
read the backend settings from the site's Policy Configuration list. Do not build any Azure logic yourself.

Background (read first):
- Full handover: https://github.com/VeeleadGit/SOPAI/blob/main/docs/SPFX-DEPLOY-HANDOVER.md
- API formats:   https://github.com/VeeleadGit/SOPAI/blob/main/docs/api.md
- The setup page does all Azure work: it creates resources, gives SharePoint access, installs the backend.
  The backend then writes its settings into the list Lists/PolicyConfiguration (columns Title, VL_Value).

TASK 1: The button
- Add an "Azure setup" button, shown to site owners (people with Manage Web / full control on the site).
- On click, run exactly this logic (adapt names to our code style):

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
      this.readSettingsAgain();
    };
    window.addEventListener("message", onMessage);
  }

- Use window.open. Do NOT put the page in an iframe (it refuses to run in one).
- Add a "Check again" button that just calls readSettingsAgain(), for when the admin closed the pop-up.

TASK 2: Read the settings
- readSettingsAgain() reads these rows from Lists/PolicyConfiguration (Title = row name, VL_Value = value),
  using the current user's SharePoint access (SPHttpClient or PnPjs):
  apiBaseUrl, functionKey, functionAppName, templateVersion, azureSetup.
- azureSetup.VL_Value is JSON. Parse it safely (try/catch).
- Show the status:
    no azureSetup row                -> "Not set up" + Azure setup button
    azureSetup.stage == "saving"     -> "Updating..." (read again after 30 seconds)
    azureSetup.stage == "done"       -> "Connected (" + templateVersion + ")"
- Only use apiBaseUrl and functionKey when azureSetup.stage is "done".
- Never trust the pop-up message alone; always decide from the list rows.
- Ignore the row "azureInstall" (it belongs to the setup page).

TASK 3: Our older rows
- The site also has our older rows AiMode, AiAskUrl, AiCheckUrl, AiProcessUrl, AiTestFunctionKey,
  AiAgentSetupStatus. The backend does NOT write these. Either switch the code to the rows above, or, when
  azureSetup.stage is "done", fill them like this:
    AiAskUrl          = apiBaseUrl + "/employee/ask"
    AiCheckUrl        = apiBaseUrl + "/management/check"
    AiProcessUrl      = apiBaseUrl + "/process"
    AiTestFunctionKey = functionKey
    AiMode = "live", AiAgentSetupStatus = "completed"
  Prefer switching to the new rows if it is a small change.

TASK 4: Calling the AI
- POST {apiBaseUrl}/employee/ask, /management/check, /procedure/ask, /process
  with header "x-functions-key: {functionKey}" and a JSON body (formats in api.md).
- Hide the Procedure AI panel when azureSetup.procedureAiEnabled is false.
- Show a plain message for 401 (key wrong: "Run Azure setup again") and 400 (show the message returned).

RULES (must follow)
- Never hard-code the function key, URL or tenant ID in code, config or the .sppkg. Always read them from the list.
- Never log the function key to the console.
- Do not add webApiPermissionRequests or any Azure / Graph permission to package-solution.json.
  Remove any that were added for the old Azure setup.
- Do not create the AI-Processed library; the setup page creates it.
- Do not call Azure Resource Manager or Microsoft Graph from the web part for setup.
- Do not change the list names or column names listed in the handover.
- Keep Policy Configuration readable by site owners only (do not loosen its permissions).

DONE WHEN
- gulp build and gulp bundle --ship and gulp package-solution --ship succeed with no errors.
- On the test site: the button opens the setup page pop-up with site and tenant in the address.
- With pop-ups blocked, the web part shows the pop-up message.
- With no azureSetup row the web part shows "Not set up"; with a "done" row it shows "Connected (v1.2.0)"
  and the Employee AI answers a question.
- Report: the files you changed, the build output, and screenshots of "Not set up" and "Connected".
````

---

## 5. How to test

**Before 6 pm: check that Microsoft's block is gone.** Our test subscription was blocked by Microsoft for AI
resources ("unusual activity", error 715-123420). If it is still blocked, step 1 below stops with that message. Only
an **empty resource group** (`rg-<short name>`) is left. It costs nothing and can be deleted.

1. Deploy the new .sppkg to the test site. Open the page with the web part. It shows **Not set up**.
2. As **Global Administrator**, click **Azure setup**. The pop-up opens.
3. Sign in. Approve "Contract AI Installer" if asked.
4. Fill in: subscription, region (e.g. East US), model `gpt-5.4-mini`, a **new** short name (e.g. `sopaitest1`),
   procedure site (leave empty unless you have one), nightly time (keep default).
5. Click **Install**. Wait for **Connected** (15-25 minutes). Do not close the window. If you do, click Azure setup
   again and choose **Continue that install**.
6. Back in the web part: it shows **Connected (v1.2.0)**.
7. Open Policy Configuration: the rows `apiBaseUrl`, `functionKey`, `functionAppName`, `functionAppResourceId`,
   `templateVersion`, `azureSetup` exist.
8. Publish one policy document (status `Published`), wait 5 minutes (or let the web part call `/process`), then ask
   Employee AI a question about it. It answers with the document name as source.
9. Try Management AI with a title similar to an existing policy. It warns about the duplicate.

Extra checks (if time allows):
- A site owner who is **not** Global Admin clicks Azure setup: refused at sign-in, nothing created.
- Rename one list temporarily: the page names the missing list and creates nothing. Rename it back.
- Pop-ups blocked: the web part tells the user.

## 6. If something goes wrong

| Message on the setup page | Meaning | What to do |
|---|---|---|
| "unusual activity" / 715-123420 | Microsoft has blocked new AI resources on that subscription | Not a code problem. Use another subscription, or the subscription owner opens an Azure support request with the tracking ID |
| Not a Global Administrator | Wrong account | Sign in with a Global Admin |
| Not Owner of the subscription | Missing Azure role | Use a subscription where you are Owner |
| Quota / no models listed | No AI quota in that region | Pick another region, or request quota |
| A list or column is missing | Site not prepared | Create it (section 3), then click Azure setup again |
| Name already used / soft-deleted | Short name used in the last 48 hours | Use a new short name |
| Pop-up blocked | Browser setting | Allow pop-ups for the SharePoint site |
| Waits a long time at "Test the app" | SharePoint access is still being activated | Wait. The page restarts the app once by itself. If still not done after 25 minutes, send us a screenshot |

## 7. What to send back to us

- Screenshot of each step of the setup page, and the final screen.
- The exact text of any error message.
- The short name, region and model you chose.
- Screenshot of the Policy Configuration list after the install (**hide the `functionKey` value**).
- Whether Employee AI and Management AI answered.
