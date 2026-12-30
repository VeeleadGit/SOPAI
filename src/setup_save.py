"""Saves the app's own connection details in the site's configuration list, only after every check passes.

Runs every 5 minutes (timer) until the azureSetup row says "done" for this version and key. Rows (Title = name):
apiBaseUrl, functionKey, functionAppName, functionAppResourceId, templateVersion, and azureSetup LAST
({"stage": "done", ...}). While it rewrites existing values, azureSetup is first set to "saving", so SPFx never
reads half-written values as finished.

Ownership: a new install takes the rows over once (its first save). After that, an app only updates rows that name
itself, so an older install left running in another resource group never overwrites a newer one. "Has saved" is a
small marker blob in the app's own storage.
"""
import datetime
import json
import logging

import procedure_bot
from core import HttpError, _identity_token, env, graph, graph_all, http, list_path, setting
from setup_check import config_list, setup_check


def _function_key():
    """Default function key, read with the app's own identity (custom role: listkeys on itself only)."""
    token, _ = _identity_token("https://management.azure.com")
    url = f"https://management.azure.com{env('FUNCTION_APP_RESOURCE_ID')}/host/default/listKeys?api-version=2023-12-01"
    keys = json.loads(http("POST", url, headers={"Authorization": f"Bearer {token}"}))
    return keys["functionKeys"]["default"]


def _marker_url():
    return (f"https://{env('AzureWebJobsStorage__accountName')}.blob.core.windows.net/"
            f"{setting('DEPLOY_CONTAINER', 'app-package')}/sopai-setup-saved.txt")


def _storage_headers():
    token, _ = _identity_token("https://storage.azure.com")
    return {"Authorization": f"Bearer {token}", "x-ms-version": "2021-08-06"}


def _has_saved_before():
    try:
        http("GET", _marker_url(), headers=_storage_headers())
        return True
    except HttpError as e:
        if e.code == 404:
            return False
        raise


def _mark_saved():
    http("PUT", _marker_url(), headers={**_storage_headers(), "x-ms-blob-type": "BlockBlob",
                                        "Content-Type": "text/plain"}, raw=b"saved")


def _rows(path, value_column):
    items = graph_all(f"{path}/items?$expand=fields($select=Title,{value_column})&$top=500")
    return {i["fields"].get("Title"): i for i in items if i["fields"].get("Title")}


def _put(path, value_column, rows, name, value):
    fields = {"Title": name, value_column: value}
    if name in rows:
        graph("PATCH", f"{path}/items/{rows[name]['id']}/fields", body=fields)
    else:
        rows[name] = graph("POST", f"{path}/items", body={"fields": fields})


def _stage(rows, value_column):
    try:
        return json.loads(rows["azureSetup"]["fields"].get(value_column) or "{}")
    except (KeyError, ValueError):
        return {}


def save_settings(force=False):
    """Returns {"saved": bool, "reason": str, "checks": [...]}. Never writes anything unless setup_check is ready."""
    config, value_column = config_list()
    version = setting("SOPAI_VERSION", "dev")
    key = _function_key()
    path = list_path(config)
    rows = _rows(path, value_column)
    done = _stage(rows, value_column)
    me = setting("WEBSITE_SITE_NAME") or env("WEBSITE_HOSTNAME").split(".")[0]
    owner = done.get("functionAppName")
    if owner and owner != me and _has_saved_before():
        return {"saved": False, "reason": f"The settings belong to another install ({owner}); not overwriting.",
                "checks": []}
    current = (rows.get("functionKey", {}).get("fields", {}).get(value_column) == key
               and done.get("stage") == "done" and done.get("templateVersion") == version)
    if current and not force:
        return {"saved": False, "reason": "Already saved for this version and key.", "checks": []}

    check = setup_check()
    if not check["ready"]:
        return {"saved": False, "reason": "Not saved: some checks failed.", "checks": check["checks"]}

    host = env("WEBSITE_HOSTNAME")
    values = {
        "apiBaseUrl": f"https://{host}/api",
        "functionKey": key,
        "functionAppName": me,
        "functionAppResourceId": env("FUNCTION_APP_RESOURCE_ID"),
        "templateVersion": version,
    }
    if "azureSetup" in rows:  # existing install: mark unfinished while values change
        _put(path, value_column, rows, "azureSetup", json.dumps({**done, "stage": "saving"}))
    for name, value in values.items():
        _put(path, value_column, rows, name, value)
    now = datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds")
    _put(path, value_column, rows, "azureSetup", json.dumps({
        "stage": "done",
        "apiBaseUrl": values["apiBaseUrl"],
        "functionAppName": values["functionAppName"],
        "templateVersion": version,
        "procedureAiEnabled": procedure_bot.enabled(),
        "installedOn": done.get("installedOn") or now,
        "updatedOn": now,
    }))
    _mark_saved()
    logging.info("setup saved to %s", config)
    return {"saved": True, "reason": "Saved. azureSetup stage is done.", "checks": check["checks"]}
