"""Step 5: SharePoint policy/procedure libraries -> one JSON per document + catalog.json in the AI-Processed library.

Rules:
- Only documents with Status Published or Inactive are processed; drafts never reach the AI.
- "current" holds the full text of the latest published version.
- "history" holds older published versions as change notes only (no full text).
- Nothing is deleted; Inactive documents stay, marked Inactive.
"""
import datetime
import json
import logging

from core import chat_json, drive_id, graph, graph_all, list_path, read_json, setting, write_json
from extract import extract_sections

def libraries():
    """Web addresses of the libraries inside the policy site (setting values may also be list IDs)."""
    return {"Policy": setting("POLICY_LIBRARY", "PolicyDocuments"),
            "Procedure": setting("PROCEDURE_LIBRARY", "ProcedureDocuments")}


def lookup_lists():
    return {"dept": setting("DEPARTMENTS_LIST", "Lists/PolicyDepartments"),
            "cat": setting("CATEGORIES_LIST", "Lists/PolicyCategories")}
STATUS = {"Published": "Active", "Inactive": "Inactive"}

CHANGES_PROMPT = (
    "You compare two published versions of a company policy or procedure. "
    "List every concrete change from the OLD version to the NEW version: changed numbers, limits, dates, rules, "
    "added or removed sections. Be short and specific (e.g. 'Annual leave changed from 15 to 18 days'). "
    "If only dates changed, say exactly which dates. "
    'Reply as JSON: {"changes": ["..."]}')
SUMMARY_PROMPT = (
    "Summarise this company policy or procedure in 2-3 plain sentences: what it covers and who it applies to. "
    'Reply as JSON: {"summary": "..."}')


def _lookup_titles(list_name):
    return {i["id"]: i["fields"].get("Title") for i in graph_all(list_path(list_name) + "/items?$expand=fields($select=Title)")}


def _date(value):
    return (value or "")[:10] or None


def _published_versions(lib, item_id):
    """Ordered oldest -> newest: {document version: newest SharePoint version that published it}."""
    versions = graph_all(f"{list_path(lib)}/items/{item_id}/versions"
                         "?$expand=fields($select=VL_Version,VL_Status,VL_EffectiveDate,VL_PublishedOn)")
    latest_sp_version = versions[0]["id"] if versions else None
    published = {}
    for v in reversed(versions):  # oldest first, newer overwrite
        f = v["fields"]
        if f.get("VL_Status") == "Published" and f.get("VL_Version"):
            published[f["VL_Version"]] = v
    return published, latest_sp_version


def _download(drive, drive_item_id, sp_version, latest_sp_version):
    if sp_version == latest_sp_version:
        return graph("GET", f"/drives/{drive}/items/{drive_item_id}/content")
    return graph("GET", f"/drives/{drive}/items/{drive_item_id}/versions/{sp_version}/content")


def _text(sections):
    return "\n\n".join(f"{s['heading']}\n{s['text']}" for s in sections)


def catalog_entry(doc):
    cur = doc["current"]
    return {
        "documentId": doc["documentId"], "title": doc["title"], "type": doc["type"], "department": doc["department"],
        "category": doc["category"], "status": doc["status"], "version": cur["version"],
        "effectiveDate": cur["effectiveDate"], "summary": doc["summary"], "sharepointUrl": doc["sharepointUrl"],
        "olderVersions": [h["version"] for h in doc["history"]],
    }


def process_item(kind, lib, item, lookups):
    f = item["fields"]
    doc_id = f["VL_DocumentId"]
    doc = read_json(f"{doc_id}.json")
    if doc and doc.get("sourceETag") == item["eTag"]:
        return "unchanged", doc

    drive = drive_id(lib)
    drive_item = item["driveItem"]
    published, latest_sp = _published_versions(lib, item["id"])
    known = set()
    if doc:
        known = {doc["current"]["version"]} | {h["version"] for h in doc["history"]}

    added = []
    for version, spv in published.items():
        if version in known:
            continue
        sections = extract_sections(_download(drive, drive_item["id"], spv["id"], latest_sp), drive_item["name"])
        new_current = {"version": version, "effectiveDate": _date(spv["fields"].get("VL_EffectiveDate")),
                       "publishedOn": _date(spv["fields"].get("VL_PublishedOn")), "sections": sections}
        if doc is None:
            new_current["changesFromPrevious"] = ["Initial version"]
            doc = {"documentId": doc_id, "history": []}
        else:
            old = doc["current"]
            new_current["changesFromPrevious"] = chat_json(CHANGES_PROMPT, json.dumps({
                "OLD": {"version": old["version"], "effectiveDate": old["effectiveDate"], "text": _text(old["sections"])},
                "NEW": {"version": version, "effectiveDate": new_current["effectiveDate"], "text": _text(sections)},
            }))["changes"]
            doc["history"].insert(0, {k: v for k, v in old.items() if k != "sections"})
        doc["current"] = new_current
        added.append(version)

    if doc is None:
        return "skipped (no published version)", None

    doc.update({
        "title": f.get("Title"), "type": kind,
        "department": lookups["dept"].get(str(f.get("VL_DepartmentLookupId"))),
        "category": lookups["cat"].get(str(f.get("VL_CategoryLookupId"))),
        "status": STATUS[f["VL_Status"]], "sharepointUrl": drive_item.get("webUrl"),
        "sourceETag": item["eTag"], "processedAt": datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds"),
    })
    if added or not doc.get("summary"):
        doc["summary"] = chat_json(SUMMARY_PROMPT, f"{doc['title']}\n\n{_text(doc['current']['sections'])}")["summary"]
    write_json(f"{doc_id}.json", doc)
    return (f"added versions {', '.join(added)}" if added else "metadata updated") + f" -> {doc['status']}", doc


def process_all():
    """Process every Published/Inactive document and rewrite catalog.json. Returns a short report."""
    lookups = {k: _lookup_titles(name) for k, name in lookup_lists().items()}
    catalog = {d["documentId"]: d for d in (read_json("catalog.json") or {}).get("documents", [])}
    report = []
    for kind, lib in libraries().items():
        for item in graph_all(f"{list_path(lib)}/items?$expand=fields,driveItem($select=id,name,webUrl)"):
            f = item["fields"]
            doc_id = f.get("VL_DocumentId")
            if not doc_id or f.get("VL_Status") not in STATUS:
                continue  # drafts / in review / approval never reach the AI
            try:
                result, doc = process_item(kind, lib, item, lookups)
            except Exception as e:  # one bad document must not stop the rest
                logging.exception("processing %s failed", doc_id)
                report.append(f"{doc_id}: ERROR {e}")
                continue
            if doc:
                catalog[doc_id] = catalog_entry(doc)
            report.append(f"{doc_id}: {result}")
    write_json("catalog.json", {"updatedAt": datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds"),
                                "documents": sorted(catalog.values(), key=lambda d: d["documentId"])})
    return report
