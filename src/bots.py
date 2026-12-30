"""Step 6: Employee AI (answers from active published documents only).
Step 7: Management AI (finds similar / duplicate documents across all versions and statuses).
"""
import json
import logging

from core import chat_json, read_json

NOT_FOUND = ("I could not find this in the published policies and procedures. "
             "Please contact HR or the policy owner.")

PICK_PROMPT = (
    "You route an employee question to company policy documents. From the catalog, pick up to 3 documents "
    "that most likely contain the answer. Pick none if no document is relevant. "
    'Reply as JSON: {"documentIds": ["..."]}')
ANSWER_PROMPT = (
    "You are the Employee Policy Assistant. Answer the question using ONLY the documents provided. "
    "Do not use outside knowledge and do not guess. If the documents do not contain the answer, set found to false. "
    "Keep the answer short and clear. Cite every document and section you used. "
    'Reply as JSON: {"found": true|false, "answer": "...", "citations": [{"documentId": "...", "section": "..."}]}')
SHORTLIST_PROMPT = (
    "A requester wants to create a new company policy or procedure. From the catalog (active and inactive documents), "
    "pick up to 8 documents whose topic could overlap with the request. Judge by subject and purpose, not by shared "
    "template words such as Purpose, Scope or Violations. "
    'Reply as JSON: {"documentIds": ["..."]}')
JUDGE_PROMPT = (
    "A requester wants to create a new company policy or procedure. For each existing document, decide: "
    "'duplicate' (same subject and purpose; the existing one should be updated instead), "
    "'similar' (strong overlap on part of the subject), or 'not_related'. Ignore shared template sections. "
    "Give a one-sentence reason. "
    'Reply as JSON: {"matches": [{"documentId": "...", "verdict": "duplicate|similar|not_related", "reason": "..."}]}')


class BadRequest(ValueError):
    pass


def _text(value, name, min_len, max_len):
    if not isinstance(value, str) or not (min_len <= len(value.strip()) <= max_len):
        raise BadRequest(f"'{name}' must be text of {min_len}-{max_len} characters")
    return value.strip()


def _only_fields(body, allowed):
    if not isinstance(body, dict):
        raise BadRequest("Body must be a JSON object")
    extra = set(body) - set(allowed)
    if extra:
        raise BadRequest(f"Unexpected fields: {', '.join(sorted(extra))}")


def _catalog():
    """Documents processed so far. Empty before the first processing run (new install): bots answer 'not found'."""
    catalog = read_json("catalog.json")
    return (catalog or {}).get("documents", [])


def _pick(prompt, request, docs, limit):
    reply = chat_json(prompt, json.dumps({"request": request, "catalog": docs}, ensure_ascii=False))
    valid = {d["documentId"] for d in docs}
    return [i for i in dict.fromkeys(reply.get("documentIds", [])) if i in valid][:limit]


# ---------------------------------------------------------------- Employee AI
def employee_ask(body):
    _only_fields(body, {"question", "allowedDocumentIds"})
    question = _text(body.get("question"), "question", 3, 1000)
    allowed = body.get("allowedDocumentIds")
    if allowed is not None and (not isinstance(allowed, list) or len(allowed) > 1000
                                or not all(isinstance(i, str) and len(i) <= 50 for i in allowed)):
        raise BadRequest("'allowedDocumentIds' must be a list of document IDs")

    # Server-side rule: only Active (published) documents, optionally narrowed by the front end's audience list.
    docs = [d for d in _catalog() if d["status"] == "Active" and (allowed is None or d["documentId"] in set(allowed))]
    catalog = [{k: d[k] for k in ("documentId", "title", "type", "department", "summary")} for d in docs]
    ids = _pick(PICK_PROMPT, question, catalog, 3) if catalog else []
    if not ids:
        logging.info("employee_ask not_found (no document picked)")
        return {"found": False, "answer": NOT_FOUND, "citations": []}

    documents = {}
    for doc_id in ids:
        doc = read_json(f"{doc_id}.json")
        if doc and doc["status"] == "Active":
            documents[doc_id] = doc  # history is NOT sent: employees see the current version only
    payload = [{"documentId": d["documentId"], "title": d["title"], "type": d["type"],
                "version": d["current"]["version"], "effectiveDate": d["current"]["effectiveDate"],
                "sections": d["current"]["sections"]} for d in documents.values()]
    reply = chat_json(ANSWER_PROMPT, json.dumps({"question": question, "documents": payload}, ensure_ascii=False))

    citations = []
    for c in reply.get("citations", []):
        doc = documents.get(c.get("documentId"))
        if doc:  # title, version and link come from our data, never from the model
            citations.append({"documentId": doc["documentId"], "title": doc["title"], "version": doc["current"]["version"],
                              "section": str(c.get("section", ""))[:200], "url": doc["sharepointUrl"]})
    if not reply.get("found") or not citations:
        logging.info("employee_ask not_found (picked %s)", ids)
        return {"found": False, "answer": NOT_FOUND, "citations": []}
    logging.info("employee_ask answered from %s", [c["documentId"] for c in citations])
    return {"found": True, "answer": reply.get("answer", ""), "citations": citations}


# ---------------------------------------------------------------- Management AI
def management_check(body):
    _only_fields(body, {"title", "type", "department", "description"})
    request = {
        "title": _text(body.get("title"), "title", 3, 200),
        "type": body.get("type"),
        "department": _text(body.get("department", "-"), "department", 1, 100),
        "description": _text(body.get("description", "-"), "description", 1, 4000),
    }
    if request["type"] not in ("Policy", "Procedure"):
        raise BadRequest("'type' must be Policy or Procedure")

    docs = _catalog()  # all statuses, all versions
    catalog = [{k: d[k] for k in ("documentId", "title", "type", "department", "status", "version", "summary")} for d in docs]
    ids = _pick(SHORTLIST_PROMPT, request, catalog, 8) if catalog else []
    documents = {i: d for i in ids if (d := read_json(f"{i}.json"))}
    matches = []
    if documents:
        payload = [{"documentId": d["documentId"], "title": d["title"], "type": d["type"], "department": d["department"],
                    "status": d["status"], "summary": d["summary"], "current": d["current"], "history": d["history"]}
                   for d in documents.values()]
        reply = chat_json(JUDGE_PROMPT, json.dumps({"request": request, "existingDocuments": payload}, ensure_ascii=False))
        for m in reply.get("matches", []):
            doc = documents.get(m.get("documentId"))
            if doc and m.get("verdict") in ("duplicate", "similar"):
                matches.append({"documentId": doc["documentId"], "title": doc["title"], "verdict": m["verdict"],
                                "reason": str(m.get("reason", ""))[:300], "version": doc["current"]["version"],
                                "year": (doc["current"]["effectiveDate"] or "")[:4], "status": doc["status"],
                                "url": doc["sharepointUrl"]})
    matches.sort(key=lambda m: m["verdict"] != "duplicate")
    logging.info("management_check %r -> %s", request["title"], [(m["documentId"], m["verdict"]) for m in matches])

    if not matches:
        return {"similarFound": False, "matches": [], "message": None, "options": []}
    top = matches[0]
    message = (f"A similar {documents[top['documentId']]['type'].lower()} already exists: "
               f"{top['title']} (v{top['version']}, {top['year']}, {top['status']}). Create new or update existing?")
    return {"similarFound": True, "matches": matches, "message": message, "options": ["Create new", "Update existing"]}
