# Test report, v1.2.0

31 December 2026. **Not ready for customers yet:** one full install through the published setup page, clicked by a
person in a browser, is still missing.

## Why v1.2.0 exists
Up to v1.1.2 the template asked for the SharePoint permission itself (Microsoft Graph resources in Bicep). That worked
from the Azure command line, which is how we tested, but Microsoft refuses it from the Azure portal and from SharePoint
(`Authorization_RequestDenied` on `graphSp`), even for a Global Administrator. v1.1.3 moved the permission to a Cloud
Shell command, which customers should not have to run. v1.2.0 replaces both with our own setup page and the existing
"Contract AI Installer" app: one click, no command.

## Setup page in a real browser, simulated Azure and Microsoft Graph
`python tests/installer_page_check.py`: the real page in Microsoft Edge. **56 of 56 checks pass.** A deliberately
broken order (code installed before access) was caught by the test.

| Area | Result |
|---|---|
| Full install ends Connected; order is Azure resources → access + AI-Processed library → app code | Pass |
| Access is `Sites.Selected` + `write` on the policy site only; `read` on the procedure site when given; the old `Sites.Manage.All` is removed, other permissions stay | Pass |
| Both deployment passes use the same settings; nightly time is sent in UTC | Pass |
| Running it twice duplicates nothing; a closed window can be continued without a second install, after the admin confirms which app gets which access; declining gives no access | Pass |
| App locked out by an early sign-in: the page restarts it once, then Connected | Pass |
| Refused with no change: not Global Administrator, other organisation, sign-in closed, pop-up blocked, no consent, no subscription, not Owner, missing list or column (policy or procedure site), bad or tampered page address, procedure site in another SharePoint | Pass |
| Clear message, no deployment: no quota, Microsoft "unusual activity" block | Pass |
| Azure failure shown and not offered again; failed code install repeated; refused permission stops before code; app never ready says why; another install on the site is not shown as Connected | Pass |
| No access for an install that is not ours: other template, code, site, procedure site, app, identity or address, or a damaged saved install | Pass |
| No key on the page, in its progress row, or in the message to SPFx; refuses to run inside another page; no sideways scrolling on a phone | Pass |

## Backend
`python -m unittest discover -s tests -p "test_*.py"`: 3 tests pass. Every Graph call in the app (19) stays inside
one site (`/sites/...` or `/drives/...`); no tenant-wide endpoint (`/shares/`, search, users). The app opens documents
by drive item, never by link. A token without permissions is not kept.

## Real Azure, read only
`az deployment group validate` for both passes (`installCode=false` and `true`): **blocked** by Microsoft on our test
subscription (`715-123420`, "unusual activity" on Azure OpenAI, seen since 30 December after many test installs). Not a
template error; the page shows a clear message for it. Needs to pass before publishing to customers.

## Earlier findings that shaped v1.2.0 (measured on 30 December)
- An app that signed in before it had SharePoint access kept that sign-in for more than 10 minutes after the access was
  given; a restart fixed it at once. Hence the order (access before code) and the one restart in the page.

## Not tested yet
- `az deployment group validate` and a real install on a subscription Microsoft does not block
- A full install through the published page, with a real sign-in and the real "Contract AI Installer" consent
- The app working with one-site access (`Sites.Selected` + `write`) on the real site, with real `.docx` and `.pdf`
  documents, all five functions
- Procedure AI on a real procedure site (the test site has no procedure lists)
- The SPFx web part opening the page and showing Connected
- Updating an existing v1.1.x install (qa3) to v1.2.0 through the page
- An install in another company's tenant
