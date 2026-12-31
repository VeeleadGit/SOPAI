# SOPAI – What the SPFx team must provide

SOPAI is the AI backend (Azure Functions + Azure OpenAI) behind three assistants:

| Assistant | Reads from | Endpoint |
|---|---|---|
| Employee AI | Policy site: Policy Documents, Procedure Documents | `POST /api/employee/ask` |
| Management AI | Policy site: same libraries, all versions | `POST /api/management/check` |
| Procedure AI | Procedure site: Procedures, Procedure Steps | `POST /api/procedure/ask` |

The setup page (opened by the SPFx "Azure setup" button) installs the backend and checks these lists before creating anything. **The AI only works if the SharePoint lists below exist with
these exact internal names, column names and choice values.** The SPFx package owns creating them.

Columns marked **AI** are read by the AI. If one is missing or renamed, that assistant fails or skips documents.
Other columns are used only by the SPFx app; keep them as you like.

---

## Part 1 – SharePoint lists the SPFx package must create

### Policy site (Employee AI + Management AI)

#### Library: `Policy Documents` (document library, versioning ON, major versions)
#### Library: `Procedure Documents` (document library, same columns as Policy Documents)

| Internal name | Display name | Type | AI | Rule |
|---|---|---|---|---|
| `Title` | Policy / Procedure Name | Text | **AI** | Shown in AI citations |
| `VL_DocumentId` | Policy / Procedure ID | Text | **AI** | Unique, never changed or reused, e.g. `POL-HR-001`, `PRC-IT-001`. It is the AI's file name |
| `VL_Status` | Status | Choice | **AI** | Exactly: `Draft`, `Under Review`, `Pending Approval`, `Published`, `Inactive` |
| `VL_Version` | Version | Text | **AI** | e.g. `1.0`, `1.1`, `2.0`. New number for every published version |
| `VL_EffectiveDate` | Effective date | Date | **AI** | |
| `VL_PublishedOn` | Published on | Date | **AI** | |
| `VL_Department` | Department | Lookup → `Policy Departments` (Title) | **AI** | |
| `VL_Category` | Category | Lookup → `Policy Categories` (Title) | **AI** | |
| `VL_Owner`, `VL_Reviewer`, `VL_Approver` | Owner, Reviewer, Approver | Person | | |
| `VL_PublishedVersion` | Published version | Text | | |
| `VL_ReviewDate`, `VL_NextReviewDate` | Review date, Next review date | Date | | |
| `VL_ReviewFrequency` | Review frequency (months) | Number | | |
| `VL_Summary` | Summary | Multi-line text | | |
| `VL_RiskLevel` | Risk level | Choice: `Low`, `Medium`, `High` | | |
| `VL_RequiresAck` | Requires acknowledgement | Yes/No | | |
| `VL_Audience` | Audience | Multi-line text | | Audience filtering is done by the SPFx app (see Part 3) |
| `VL_RelatedIds` | Related documents | Multi-line text | | |
| `VL_ChangeType` | Change type | Choice: `New`, `Update`, `Retire` | | |
| `VL_Content` | Content | Multi-line text | | |

#### List: `Policy Departments`
| Internal name | Type | AI |
|---|---|---|
| `Title` | Text (required) | **AI** – department name shown by the AI |
| `VL_DeptHead` | Text | |
| `VL_Active` | Yes/No | |

#### List: `Policy Categories`
| Internal name | Type | AI |
|---|---|---|
| `Title` | Text (required) | **AI** – category name |
| `VL_Description` | Multi-line text | |
| `VL_Active` | Yes/No | |

#### List: `Policy Configuration` (web address `Lists/PolicyConfiguration`) – site owners only
The app saves its API address and key here (rows `apiBaseUrl`, `functionKey`, `functionAppName`,
`functionAppResourceId`, `templateVersion`, and `azureSetup` last). Columns: `Title` and `VL_Value` (Multiple lines of
text, plain). Break permission inheritance: site owners only, because a row holds the function key. Details:
[SPFX-DEPLOY-HANDOVER.md](SPFX-DEPLOY-HANDOVER.md).

The app finds every list by its **web address** in the site: `PolicyDocuments`, `ProcedureDocuments`,
`Lists/PolicyDepartments`, `Lists/PolicyCategories`, `Lists/PolicyConfiguration`. Keep those addresses.

#### Library: `AI-Processed` – do **not** create it
The AI creates and fills it (one JSON per document + `catalog.json`). Recommended: SPFx/admin removes normal users'
access to it; the SPFx app must never write to it.

### Procedure site (Procedure AI) – optional

Leave the procedure site empty on the setup page if a customer does not use Procedure AI. Web addresses: `Procedures` (library) and `Lists/ProcedureSteps`.

#### Library: `Procedures` (document library)

| Internal name | Display name | Type | AI | Rule |
|---|---|---|---|---|
| `Title` | Title | Text | **AI** | Procedure title shown to technicians |
| `PI_DocId` | Document ID | Text (required) | **AI** | e.g. `SOP-018`. Links the steps to the document |
| `PI_Revision` | Revision | Text (required) | **AI** | `A`, `B`, ... The AI uses the latest Active revision. `Rev A` is also accepted |
| `PI_Lifecycle` | Lifecycle | Choice | **AI** | Exactly: `Draft`, `In Review`, `Active`, `Superseded`, `Retired`. Only `Active` is used |
| `PI_Equipment` | Equipment and models | Text | **AI** | Machine name, e.g. `Carton sealer CS-50`. Used to match questions |
| `PI_DocType` | Document type | Choice | **AI** | e.g. `SOP`, `Work Instruction`, `Troubleshooting Guide`, `Manual`, `Safety Procedure` |
| `PI_Criticality` | Criticality | Choice: `Low`, `Medium`, `High`, `Critical` | **AI** | Shown with the answer |
| other `PI_` columns | (Location, Owner, Audience, Next review, Supersedes, Model fields, ...) | | | App only |

#### List: `Procedure Steps`

One row per step, safety check or tool of a procedure revision.

| Internal name | Display name | Type | AI | Rule |
|---|---|---|---|---|
| `Title` | Title | Text (required) | **AI** | Step title |
| `PI_StepId` | Step ID | Text | **AI** | Unique, e.g. `SOP-018.A.001` |
| `PI_ProcedureId` | Document ID | Text | **AI** | Must equal the procedure's `PI_DocId` |
| `PI_Revision` | Revision | Text | **AI** | Must equal the procedure's `PI_Revision` |
| `PI_RowType` | Row type | Choice | **AI** | Exactly: `Step`, `SafetyCheck`, `Tool`, `Change`, `Evidence`, `Knowledge` |
| `PI_StepNo` | Step Number | Text | **AI** | |
| `PI_DisplayOrder` | Display Order | Number | **AI** | Order of the rows |
| `PI_Section` | Section | Text | **AI** | |
| `PI_Description` | Step Description | Multi-line text | **AI** | The instruction |
| `PI_ExpectedResult` | Expected Result | Multi-line text | **AI** | |
| `PI_Warning` | Warning | Multi-line text | **AI** | |
| `PI_ReadingJson` | Reading (JSON) | Multi-line text | **AI** | |
| `PI_RulesJson` | Decision rules (JSON) | Multi-line text | **AI** | |
| `PI_Approved` | Approved | Yes/No | **AI** | Only `Yes` rows are used |
| `PI_ModelId`, `PI_ShortDescription`, `PI_ExtraJson`, `PI_IsSample` | | | | App only |

---

## Part 2 – Data rules the SPFx app must follow

**Policy and Procedure Documents**
1. Only `VL_Status = Published` or `Inactive` reach the AI. Draft / Under Review / Pending Approval never do.
2. A new version is uploaded **to the same file** (check out → upload → set `VL_Version`, `VL_EffectiveDate`,
   `VL_PublishedOn`, `VL_Status = Published` → check in as a **major** version, Graph `checkInAs: "published"`).
   Never upload a new version as a new file.
3. To retire a document set `VL_Status = Inactive`. Never delete it.
4. After any Publish / new version / Inactive, call `POST /api/process` from your server (background, 5–10 s per
   changed document). A nightly run also catches anything missed.
5. Files: `.docx` (best), text-based `.pdf`, `.txt`. Use Word headings or numbered headings ("1. Purpose") – they become
   the section names in AI citations.

**Procedures**
1. Only `PI_Lifecycle = Active` procedures, their latest revision, and `PI_Approved = Yes` step rows are used.
2. Step rows must carry the same `PI_ProcedureId` and `PI_Revision` as their procedure.
3. Changes show up in Procedure AI within 10 minutes (no `/process` call needed).

---

## Part 3 – What the SPFx app must provide

| # | Item | Details |
|---|---|---|
| 1 | **"Azure setup" button** | Opens the setup page in a pop-up (`?site=&tenant=`); the page installs everything and the app saves its details in `Policy Configuration`. Pop-up code, message and rows: [SPFX-DEPLOY-HANDOVER.md](SPFX-DEPLOY-HANDOVER.md). No `webApiPermissionRequests` needed. |
| 2 | **Read the settings** | Read the `azureSetup`, `apiBaseUrl` and `functionKey` rows of `Policy Configuration`; trust them only when `azureSetup.stage` is `done`. Call the API with `apiBaseUrl` + header `x-functions-key`. Add a "Check again" button. |
| 3 | **Key protection** | `Policy Configuration` readable by site owners only; never put the key in the .sppkg or source code. |
| 4 | **Setup check** | Run by the app itself every 5 minutes until it passes. Optional in SPFx: `GET <apiBaseUrl>/setup/check` with the key shows `{ ready, checks: [{ name, ok, detail }] }` for support. |
| 5 | **Audience filtering** | The AI does not know who may see which document. Send the allowed IDs in `allowedDocumentIds` on `/employee/ask`. |
| 6 | **Call `/process`** | After Publish / new version / Inactive (Part 2, rule 4). |
| 7 | **Three chat/assist UIs** | Employee AI chat, Management AI duplicate dialog on "new policy request", Procedure AI technician panel. Request/response formats: [api.md](api.md). |
| 8 | **Security** | Render AI text as plain text only (no `innerHTML`). Browser calls work only from the customer's SharePoint address (CORS is set by the template). Sign-in / key protection is owned by the SPFx team. |

## Part 4 – What we provide to the SPFx team

- This document and [api.md](api.md) (all request/response formats, errors, timeouts).
- With the template release: `docs/SPFX-DEPLOY-HANDOVER.md` (the Azure setup button URL, code, and the rows the app
  saves).
- A test environment URL and test key on request (sent privately, never in this repo).
