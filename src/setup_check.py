"""GET /api/setup/check: plain-language readiness report for installers and admins.

Returns {"ready": bool, "checks": [{"name", "ok", "detail"}]}. Also creates the AI-Processed library on first run.
Every check catches its own errors, so one failure never hides the others.
"""
import os
import urllib.parse

import procedure_bot
from core import HttpError, ai_drive, ai_library, chat_json, graph, list_path, setting, site_id
from processing import libraries, lookup_lists

POLICY_COLUMNS = ["VL_DocumentId", "VL_Status", "VL_Version", "VL_EffectiveDate", "VL_PublishedOn",
                  "VL_Department", "VL_Category"]
STATUS_VALUES = ["Draft", "Under Review", "Pending Approval", "Published", "Inactive"]
PROCEDURE_COLUMNS = ["PI_DocId", "PI_Revision", "PI_Lifecycle", "PI_Equipment", "PI_DocType", "PI_Criticality"]
STEP_COLUMNS = ["PI_StepId", "PI_ProcedureId", "PI_Revision", "PI_RowType", "PI_StepNo", "PI_DisplayOrder",
                "PI_Section", "PI_Description", "PI_ExpectedResult", "PI_Warning", "PI_ReadingJson", "PI_RulesJson",
                "PI_Approved"]
PERMISSION_HINT = ("SharePoint permission is not active yet. New permissions take 5-10 minutes: wait and run the "
                   "setup check again. If it stays red, open Azure setup in the SOPAI SharePoint app again (it grants "
                   "access to the site), or for portal installs a Global Admin runs infra/site-access.ps1 (see the setup guide).")


def _explain(e):
    if isinstance(e, HttpError) and e.code in (401, 403):
        return PERMISSION_HINT
    if isinstance(e, HttpError) and e.code == 404:
        return "Not found."
    return f"{type(e).__name__}: {str(e)[:200]}"


def _columns(path):
    cols = graph("GET", f"{path}/columns?$select=name,choice")["value"]
    return {c["name"]: c for c in cols}


def _list_check(name, path, required, choices=None):
    """One check per list: exists, required columns present, choice values present."""
    try:
        cols = _columns(path)
    except HttpError as e:
        detail = f"List '{name}' not found. The SPFx package must create it." if e.code == 404 else _explain(e)
        return {"name": f"List: {name}", "ok": False, "detail": detail}
    missing = [c for c in required if c not in cols]
    problems = [f"missing column(s): {', '.join(missing)}"] if missing else []
    for col, values in (choices or {}).items():
        have = set((cols.get(col, {}).get("choice") or {}).get("choices", []))
        absent = [v for v in values if v not in have]
        if col in cols and absent:
            problems.append(f"column {col} is missing choice value(s): {', '.join(absent)}")
    return {"name": f"List: {name}", "ok": not problems,
            "detail": "; ".join(problems) if problems else "Found with all required columns."}


def setup_check():
    checks = []

    missing = [n for n in ("SP_HOST", "SP_SITE_PATH", "AOAI_ENDPOINT", "AOAI_DEPLOYMENT") if not os.environ.get(n)]
    checks.append({"name": "Settings", "ok": not missing,
                   "detail": f"Missing app setting(s): {', '.join(missing)}" if missing else "All required settings present."})
    if missing:
        return {"ready": False, "checks": checks}

    # Policy site access
    try:
        site_id()
        checks.append({"name": "SharePoint access (policy site)", "ok": True,
                       "detail": f"Can open {setting('SP_HOST')}{setting('SP_SITE_PATH')}."})
        site_ok = True
    except Exception as e:  # noqa: BLE001 - reported in plain words
        checks.append({"name": "SharePoint access (policy site)", "ok": False, "detail": _explain(e)})
        site_ok = False

    if site_ok:
        for name in libraries().values():
            checks.append(_list_check(name, list_path(name), POLICY_COLUMNS, {"VL_Status": STATUS_VALUES}))
        for name in lookup_lists().values():
            checks.append(_list_check(name, list_path(name), ["Title"]))
        try:
            ai_drive()  # creates the library if it does not exist
            checks.append({"name": f"Library: {ai_library()}", "ok": True, "detail": "Ready (created automatically if it was missing)."})
        except Exception as e:  # noqa: BLE001
            detail = _explain(e)
            if isinstance(e, HttpError) and e.code == 403:
                detail = "Cannot create the AI-Processed library: the app needs the manage role on the policy site. " + PERMISSION_HINT
            checks.append({"name": f"Library: {ai_library()}", "ok": False, "detail": detail})

    # Procedure site (optional)
    if procedure_bot.enabled():
        first_procedure_check = len(checks)
        try:
            lists = f"/sites/{procedure_bot.procedure_site()}/lists"
            checks.append({"name": "SharePoint access (procedure site)", "ok": True, "detail": "Can open the procedure site."})
            for name, required in ((procedure_bot.procedures_list(), PROCEDURE_COLUMNS),
                                   (procedure_bot.steps_list(), STEP_COLUMNS)):
                checks.append(_list_check(name, f"{lists}/{urllib.parse.quote(name)}", required,
                                          {"PI_Lifecycle": ["Active"]} if "PI_Lifecycle" in required else None))
        except Exception as e:  # noqa: BLE001
            checks.append({"name": "SharePoint access (procedure site)", "ok": False, "detail": _explain(e)})
        # Procedure AI is optional: its problems are reported but do not block the policy bots or the install.
        for c in checks[first_procedure_check:]:
            c["optional"] = True
    else:
        checks.append({"name": "Procedure AI", "ok": True, "detail": "Not set up (no procedure site given). Skipped."})

    # Model answers structured JSON
    try:
        reply = chat_json('Reply as JSON: {"ok": true}', "Health check")
        ok = reply.get("ok") is True
        checks.append({"name": f"AI model ({setting('AOAI_DEPLOYMENT')})", "ok": ok,
                       "detail": "Answers in the expected format." if ok else "Model answered but not in the expected format."})
    except Exception as e:  # noqa: BLE001
        detail = _explain(e)
        if isinstance(e, HttpError) and e.code in (401, 403):
            detail = "The Function App cannot use the AI model yet (role still propagating). Wait 5 minutes and retry."
        checks.append({"name": f"AI model ({setting('AOAI_DEPLOYMENT')})", "ok": False, "detail": detail})

    return {"ready": all(c["ok"] or c.get("optional") for c in checks), "checks": checks}
