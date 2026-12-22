# SOPAI API

Base URL: `https://<function-app>.azurewebsites.net/api` (shown on the deployment's final page).
Every call: `POST`, header `x-functions-key: <key>`, `Content-Type: application/json`, body max 20 KB.

| HTTP | Meaning |
|---|---|
| 200 | OK |
| 400 | `{"error": "..."}` – bad input (too short, unknown field). Show the message |
| 401 | Missing or wrong key |
| 500 | `{"error": "Something went wrong. Please try again later."}` – allow retry |

Timeouts: set 60 s for the assistants, 230 s for `/process`. Typical: Employee 7–10 s, Procedure 5–10 s, Management 10–17 s.

---

## Employee AI – `POST /employee/ask`
Answers from **Published** documents, **current version only**. Never guesses.

```json
{ "question": "How long must my password be?",            // required, 3–1000 chars
  "allowedDocumentIds": ["POL-IT-001", "POL-HR-001"] }     // optional, max 1000
```
Found:
```json
{ "found": true,
  "answer": "Passwords must be at least 12 characters long.",
  "citations": [{ "documentId": "POL-IT-001", "title": "Information Security Policy", "version": "2.4",
                  "section": "3. Passwords", "url": "https://<tenant>.sharepoint.com/..." }] }
```
Not found:
```json
{ "found": false,
  "answer": "I could not find this in the published policies and procedures. Please contact HR or the policy owner.",
  "citations": [] }
```

## Management AI – `POST /management/check`
Finds duplicates/similar documents across **all statuses and versions**, before a new policy is created.

```json
{ "title": "Hybrid Work From Home Policy",        // required, 3–200 chars
  "type": "Policy",                               // required: "Policy" or "Procedure"
  "department": "HR",                             // optional, max 100
  "description": "Rules for working from home" }  // optional, max 4000
```
Match found:
```json
{ "similarFound": true,
  "message": "A similar policy already exists: Remote work policy (v1.0, 2026, Active). Create new or update existing?",
  "options": ["Create new", "Update existing"],
  "matches": [{ "documentId": "POL-HR-002", "title": "Remote work policy", "verdict": "duplicate",
                "reason": "...", "version": "1.0", "year": "2026", "status": "Active", "url": "..." }] }
```
No match: `{"similarFound": false, "matches": [], "message": null, "options": []}`

## Procedure AI – `POST /procedure/ask`
Answers from **Active** procedures, latest revision, **Approved** steps. Steps are copied from SharePoint, never written by the AI.

```json
{ "question": "Cold-room compressor CR-2 fault Q-77 low suction pressure",   // required, 3–1000 chars
  "equipment": "Cold-room compressor CR-2" }                                // optional machine filter
```
Found:
```json
{ "found": true,
  "answer": "Follow the safety checks, then confirm the fault and suction pressure ...",
  "procedures": [{ "documentId": "SOP-018", "revision": "A", "title": "...", "equipment": "Cold-room compressor CR-2",
                   "criticality": "Medium", "url": "..." }],
  "steps": [{ "documentId": "SOP-018", "stepId": "SOP-018.A.007", "stepNo": "1",
              "title": "Read fault code and note suction pressure",
              "instruction": "Confirm the controller shows fault Q-77 ...",
              "expectedResult": "(only if set)", "warning": "(only if set)" }],
  "safetyChecks": [{ "documentId": "SOP-018", "title": "Wear PPE", "instruction": "..." }],
  "tools": [{ "documentId": "SOP-018", "title": "Digital thermometer" }] }
```
Not found:
```json
{ "found": false,
  "answer": "I could not find an approved procedure for this. Please contact your supervisor or the procedure owner.",
  "procedures": [], "steps": [], "safetyChecks": [], "tools": [] }
```
UI: show safety checks first, then tools, then numbered steps; `warning` in an alert box.

## Processing – `POST /process`
Body `{}`. Re-processes changed Policy/Procedure Documents into the AI-Processed library. Call from your server after
Publish / new version / Inactive. Returns `{"report": ["POL-HR-001: unchanged", "POL-IT-001: added versions 2.4 -> Active", ...]}`;
a line with `ERROR` means that one document failed. Also runs nightly.

## Test from Windows cmd
```cmd
set KEY=PASTE_KEY_HERE
set BASE=https://<function-app>.azurewebsites.net/api
curl -s -X POST "%BASE%/employee/ask" -H "x-functions-key: %KEY%" -H "Content-Type: application/json" -d "{\"question\":\"How long must my password be?\"}"
curl -s -X POST "%BASE%/management/check" -H "x-functions-key: %KEY%" -H "Content-Type: application/json" -d "{\"title\":\"Hybrid Work From Home Policy\",\"type\":\"Policy\",\"department\":\"HR\",\"description\":\"Rules for working from home some days a week\"}"
curl -s -X POST "%BASE%/procedure/ask" -H "x-functions-key: %KEY%" -H "Content-Type: application/json" -d "{\"question\":\"Cold-room compressor CR-2 fault Q-77 low suction pressure\"}"
curl -s -X POST "%BASE%/process" -H "x-functions-key: %KEY%" -H "Content-Type: application/json" -d "{}"
```
