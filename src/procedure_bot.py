"""Procedure AI: answers technician questions from the Procedure Intelligence site's Procedure Steps list.

Rules:
- Only procedures whose Lifecycle is Active, latest revision only, and only steps marked Approved.
- Two steps: pick the matching procedures from a short catalog, then answer from their steps only.
- Steps, warnings, tools and links in the reply are rebuilt from SharePoint data, never written by the model.
- Lists are read live from SharePoint and cached for 10 minutes (no separate processing step).
"""
import json
import logging
import time

from bots import BadRequest, _only_fields, _text
from core import chat_json, env, graph, graph_all, list_path, setting

NOT_FOUND = ("I could not find an approved procedure for this. "
             "Please contact your supervisor or the procedure owner.")

PICK_PROMPT = (
    "You route a technician's question to maintenance procedures. Each procedure lists its equipment and step titles. "
    "Pick up to 2 procedures that most likely contain the fix or the steps asked for. "
    "If the question names equipment, only pick procedures for that equipment. Pick none if nothing is relevant. "
    'Reply as JSON: {"documentIds": ["..."]}')
ANSWER_PROMPT = (
    "You are the Procedure Assistant for plant technicians. Answer using ONLY the procedure rows provided. "
    "Do not use outside knowledge and do not guess. If the rows do not answer the question, set found to false. "
    "Write a short answer (1-3 sentences) and list the stepIds of the rows the technician should follow, in order. "
    'Reply as JSON: {"found": true|false, "answer": "...", "stepIds": ["..."]}')

_CACHE = {"at": 0, "data": None}
CACHE_SECONDS = 600


def _rev(value):
    return (value or "").replace("Rev", "").strip()


def enabled():
    return bool(setting("PI_SITE_PATH"))


def procedures_list():
    return setting("PI_PROCEDURES_LIST", "Procedures")  # web address inside the procedure site


def steps_list():
    return setting("PI_STEPS_LIST", "Lists/ProcedureSteps")


_SITE = {}


def procedure_site():
    if "id" not in _SITE:
        _SITE["id"] = graph("GET", f"/sites/{setting('PI_HOST') or env('SP_HOST')}:{env('PI_SITE_PATH')}")["id"]
    return _SITE["id"]


def _load():
    """Active procedures (latest revision) with their approved rows, cached."""
    if _CACHE["data"] and time.time() - _CACHE["at"] < CACHE_SECONDS:
        return _CACHE["data"]
    site = procedure_site()
    files = graph_all(f"{list_path(procedures_list(), site)}/items"
                      "?$expand=fields,driveItem($select=webUrl)&$top=500")
    procedures = {}
    for item in files:
        f = item["fields"]
        doc_id = f.get("PI_DocId")
        if not doc_id or f.get("PI_Lifecycle") != "Active":
            continue
        if doc_id in procedures and _rev(f.get("PI_Revision")) <= procedures[doc_id]["revision"]:
            continue
        procedures[doc_id] = {
            "documentId": doc_id, "revision": _rev(f.get("PI_Revision")), "title": f.get("Title") or "",
            "equipment": f.get("PI_Equipment") or "", "docType": f.get("PI_DocType") or "",
            "criticality": f.get("PI_Criticality") or "", "url": (item.get("driveItem") or {}).get("webUrl"),
            "rows": [],
        }
    for item in graph_all(f"{list_path(steps_list(), site)}/items?$expand=fields&$top=999"):
        f = item["fields"]
        proc = procedures.get(f.get("PI_ProcedureId"))
        if not proc or not f.get("PI_Approved") or _rev(f.get("PI_Revision")) != proc["revision"]:
            continue
        proc["rows"].append({
            "stepId": f.get("PI_StepId") or f"{proc['documentId']}.{item['id']}", "type": f.get("PI_RowType") or "Step",
            "order": f.get("PI_DisplayOrder") or 0, "stepNo": f.get("PI_StepNo") or "", "section": f.get("PI_Section") or "",
            "title": f.get("Title") or "", "instruction": f.get("PI_Description") or "",
            "expectedResult": f.get("PI_ExpectedResult") or "", "warning": f.get("PI_Warning") or "",
            "rules": f.get("PI_RulesJson") or "", "reading": f.get("PI_ReadingJson") or "",
        })
    data = {k: p for k, p in procedures.items() if p["rows"]}
    for p in data.values():
        p["rows"].sort(key=lambda r: r["order"])
    _CACHE.update(at=time.time(), data=data)
    return data


def _public_step(row, doc_id):
    out = {"documentId": doc_id, "stepId": row["stepId"], "stepNo": row["stepNo"], "title": row["title"],
           "instruction": row["instruction"]}
    if row["expectedResult"]:
        out["expectedResult"] = row["expectedResult"]
    if row["warning"]:
        out["warning"] = row["warning"]
    return out


def procedure_ask(body):
    if not enabled():
        raise BadRequest("Procedure AI is not set up (no Procedure site address was given at install)")
    _only_fields(body, {"question", "equipment"})
    question = _text(body.get("question"), "question", 3, 1000)
    equipment = body.get("equipment")
    if equipment is not None:
        equipment = _text(equipment, "equipment", 1, 200)

    procedures = _load()
    if equipment:
        procedures = {k: p for k, p in procedures.items() if equipment.lower() in p["equipment"].lower()}
    catalog = [{"documentId": p["documentId"], "title": p["title"], "equipment": p["equipment"], "type": p["docType"],
                "stepTitles": [r["title"][:80] for r in p["rows"] if r["type"] == "Step"][:40]}
               for p in procedures.values()]
    reply = chat_json(PICK_PROMPT, json.dumps({"question": question, "procedures": catalog}, ensure_ascii=False)) if catalog else {}
    ids = [i for i in dict.fromkeys(reply.get("documentIds", [])) if i in procedures][:2]
    if not ids:
        logging.info("procedure_ask not_found (no procedure picked)")
        return {"found": False, "answer": NOT_FOUND, "procedures": [], "steps": [], "safetyChecks": [], "tools": []}

    chosen = {i: procedures[i] for i in ids}
    payload = [{"documentId": p["documentId"], "title": p["title"], "equipment": p["equipment"],
                "rows": [{k: v for k, v in r.items() if v and k != "order"} for r in p["rows"]]} for p in chosen.values()]
    reply = chat_json(ANSWER_PROMPT, json.dumps({"question": question, "procedures": payload}, ensure_ascii=False))

    by_id = {r["stepId"]: (doc_id, r) for doc_id, p in chosen.items() for r in p["rows"]}
    # Safety checks and tools are returned in their own lists, so keep them out of the numbered steps.
    steps = [_public_step(by_id[s][1], by_id[s][0]) for s in dict.fromkeys(reply.get("stepIds", []))
             if s in by_id and by_id[s][1]["type"] not in ("SafetyCheck", "Tool")]
    if not reply.get("found") or not steps:
        logging.info("procedure_ask not_found (picked %s)", ids)
        return {"found": False, "answer": NOT_FOUND, "procedures": [], "steps": [], "safetyChecks": [], "tools": []}

    used = list(dict.fromkeys(s["documentId"] for s in steps))
    logging.info("procedure_ask answered from %s", used)
    return {
        "found": True,
        "answer": str(reply.get("answer", ""))[:1500],
        "procedures": [{k: chosen[d][k] for k in ("documentId", "revision", "title", "equipment", "criticality", "url")}
                       for d in used],
        "steps": steps,
        "safetyChecks": [{"documentId": d, "title": r["title"], "instruction": r["instruction"]}
                         for d in used for r in chosen[d]["rows"] if r["type"] == "SafetyCheck"],
        "tools": [{"documentId": d, "title": r["title"]} for d in used for r in chosen[d]["rows"] if r["type"] == "Tool"],
    }
