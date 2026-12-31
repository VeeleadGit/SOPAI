"""Runs the real setup page in a browser against a simulated Azure and Microsoft Graph. Nothing real is called.
    pip install playwright        (uses the installed Microsoft Edge)
    python tests/installer_page_check.py [folder for screenshots] [part 1 to 4; all parts when left out]
"""
import copy
import json
import re
import sys
import threading
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
CONFIG = json.loads((ROOT / "installer/installer.config.json").read_text())
SITE, PROC = "https://contoso.sharepoint.com/sites/Policy", "https://contoso.sharepoint.com/sites/Proc"
TENANT, SUB = "11111111-1111-1111-1111-111111111111", "22222222-2222-2222-2222-222222222222"
GA = "62e90394-69f5-4237-9190-012177145e10"
FUNC = "func-sopai-abc123"
MSAL = """export class PublicClientApplication {
  constructor(c) { window.msalConfig = c; } async initialize() {} getActiveAccount() { return this.a; } setActiveAccount(a) { this.a = a; }
  async loginPopup() { if (window.fake.login) throw Object.assign(new Error(window.fake.login), { errorCode: window.fake.login }); return { account: { tenantId: window.fake.tenant } }; }
  async acquireTokenSilent(r) { return { accessToken: r.scopes[0].includes("graph") ? "GRAPH" : "ARM" }; } }"""


class Microsoft:
    """Keeps the state of one tenant. Every write is recorded in self.writes, in order."""
    def __init__(self, **o):
        self.o = o
        self.writes, self.deployments, self.rows, self.assignments = [], {}, {}, []
        self.permissions = {"S": [], "P": []}
        self.assignments += o.get("assignments", [])
        self.rows.update(o.get("rows", {}))
        self.lists = {"S": copy.deepcopy(CONFIG["lists"]), "P": copy.deepcopy(CONFIG["procedureLists"])}
        if o.get("ai_library"): self.lists["S"]["AIProcessed"] = []
        for path, cols in o.get("columns", {}).items():
            self.lists["S"].pop(path) if cols is None else self.lists["S"].update({path: cols})
        for path, cols in o.get("proc_columns", {}).items():
            self.lists["P"].pop(path) if cols is None else self.lists["P"].update({path: cols})
        self.throttled = False
        self.restarts = 0

    def deployment(self, name):
        d = self.deployments[name]
        gid = f"/subscriptions/{SUB}/resourceGroups/{d['rg']}/providers/Microsoft.Web/sites/{FUNC}"
        out = {"functionAppResourceId": gid, "functionAppName": FUNC, "grantTo": "mi", "setupCheckUrl": f"https://{FUNC}.azurewebsites.net/api/setup/check", **self.o.get("outputs", {})}
        fail = self.o.get("fail", {}).get(name.split("-", 2)[2] if name.count("-") > 1 else "main")
        return {"properties": {"provisioningState": "Failed" if fail else "Succeeded", "templateLink": {"uri": d["uri"]},
                               "parameters": d["parameters"], "outputs": {k: {"value": v} for k, v in out.items()}}}

    def code_installed(self):
        return any(p["parameters"].get("installCode", {}).get("value") for p in self.deployments.values())

    def answer(self, method, url, body, auth):
        if FUNC in url and "azurewebsites" in url:
            assert auth == "KEY"
            granted = bool(self.permissions["S"]) and any(a["appRoleId"] == "SEL" for a in self.assignments)
            stale = self.o.get("stale_token") and not self.restarts  # app signed in before access: needs a restart
            ready = self.code_installed() and granted and not stale and not self.o.get("never_ready")
            if ready: self.rows["azureSetup"] = {"stage": "done", "functionAppName": self.o.get("owner", FUNC)}
            detail = "SharePoint permission (Sites.Selected) is not active yet." if stale else "No answer."
            return 200, {"ready": ready, "checks": [{"name": "SharePoint", "ok": ready, "detail": "" if ready else detail}]}
        assert auth == ("Bearer GRAPH" if "graph.microsoft" in url else "Bearer ARM"), url
        if method != "GET" and "/validate" not in url and "listkeys" not in url: self.writes.append((method, url.split("?")[0], body))
        return self.graph(method, url, body) if "graph.microsoft" in url else self.arm(method, url, body)

    def arm(self, method, url, body):
        p = url.split("management.azure.com")[1].split("?")[0]
        if p == "/subscriptions":
            if not self.throttled:
                self.throttled = True
                return 429, {"error": {"message": "slow down"}}
            return 200, {"value": [] if self.o.get("no_sub") else [{"subscriptionId": SUB, "displayName": "Contoso Production", "state": "Enabled"}, {"subscriptionId": "x", "displayName": "Old", "state": "Disabled"}]}
        if p.endswith("/locations"): return 200, {"value": [{"name": n, "displayName": d, "metadata": {"regionType": t}} for n, d, t in [("eastus2", "East US 2", "Physical"), ("westeurope", "West Europe", "Physical"), ("noflex", "No Flex", "Physical"), ("us", "US", "Logical")]]}
        if p.endswith("/geoRegions"): return 200, {"value": [{"name": "East US 2"}, {"name": "West Europe"}]}
        if p.endswith("/models"):
            m = lambda n, chat="true", life="GenerallyAvailable": {"kind": "OpenAI", "model": {"name": n, "version": "1", "capabilities": {"chatCompletion": chat}, "lifecycleStatus": life, "skus": [{"name": "GlobalStandard"}]}}
            return 200, {"value": [m("gpt-4.1"), m("gpt-5.4-mini"), m("noquota"), m("old", life="Deprecated"), m("embed", chat="false"), m("gpt-audio")]}
        if p.endswith("/usages"): return 200, {"value": [] if "westeurope" in p else [{"name": {"value": f"OpenAI.GlobalStandard.{n}"}, "limit": l, "currentValue": 5} for n, l in [("gpt-4.1", 45), ("gpt-5.4-mini", 500), ("noquota", 5), ("old", 99), ("embed", 99), ("gpt-audio", 99)]]}
        if p.endswith("/permissions"): return 200, {"value": [{"actions": ["*"], "notActions": ["Microsoft.Authorization/*/Write"] if self.o.get("contributor") else []}]}
        if "/deployments/" in p:
            name = p.split("/deployments/")[1].split("/")[0]
            if p.endswith("/validate"):
                if self.o.get("quota"): return 400, {"error": {"code": "InvalidTemplateDeployment", "message": "See inner errors.", "details": [{"code": "InsufficientQuota", "message": "InsufficientQuota: none left"}]}}
                if self.o.get("unusual"): return 400, {"error": {"code": "InvalidTemplateDeployment", "message": "See inner errors.", "details": [{"code": "715-123420", "message": "Our system has detected this request as unusual activity for your account."}]}}
                return 200, {}
            if p.endswith("/operations"): return 200, {"value": [{"properties": {"provisioningState": "Failed", "targetResource": {"resourceName": "aoai"}, "statusMessage": {"error": {"message": "Broken on purpose"}}}}]}
            if method == "PUT":
                q = body["properties"]
                self.deployments[name] = {"rg": p.split("/")[4], "uri": q["templateLink"]["uri"], "parameters": q["parameters"]}
                return 201, {}
            return (200, self.deployment(name)) if name in self.deployments else (404, {"error": {"code": "DeploymentNotFound", "message": "not found"}})
        if "/resourcegroups/" in p and method == "PUT": return 201, {}
        if p.endswith("/listkeys"): return 200, {"functionKeys": {"default": "KEY"}}
        if p.endswith(f"{FUNC}/restart"):
            self.restarts += 1
            return 200, {}
        if p.endswith(FUNC): return 200, {"name": FUNC, "identity": {"principalId": self.o.get("principal", "mi")}, "properties": {"defaultHostName": f"{FUNC}.azurewebsites.net"}}
        if "/providers/" in p: return 200, {"registrationState": "Registered"}
        raise AssertionError(f"unexpected {method} {url}")

    def graph(self, method, url, body):
        p = unquote(url.split("/v1.0")[1].split("?")[0])
        if p.startswith("/me/"): return 200, {"value": [{"roleTemplateId": GA}] if not self.o.get("not_admin") else [{"roleTemplateId": "other"}]}
        if p.startswith("/sites/contoso.sharepoint.com:"):
            path = p.split(":", 1)[1]
            if path == "/sites/Policy": return 200, {"id": "S"}
            if path == "/sites/Proc" and not self.o.get("no_proc_site"): return 200, {"id": "P"}
            return 404, {"error": {"message": "Item not found"}}
        m = re.match(r"/sites/(S|P)/lists$", p)
        if m:
            sid, base = m[1], SITE if m[1] == "S" else PROC
            if method == "POST": self.lists[sid][body["displayName"].replace("-", "")] = []
            return 200, {"value": [{"id": k.replace("/", "_"), "displayName": k.split("/")[-1], "webUrl": f"{base}/{k}"} for k in self.lists[sid]]}
        m = re.match(r"/sites/(S|P)/permissions$", p)
        if m:
            if method == "POST": self.permissions[m[1]].append({"id": "1", "roles": body["roles"], "grantedToIdentitiesV2": body["grantedToIdentities"]})
            return 200, {"value": self.permissions[m[1]]}
        m = re.match(r"/sites/(S|P)/lists/([^/]+)/columns", p)
        if m: return 200, {"value": [{"name": c} for c in self.lists[m[1]][m[2].replace("_", "/")]]}
        if p.endswith("/items"):
            if method == "POST": self.rows[body["fields"]["Title"]] = json.loads(body["fields"]["VL_Value"])
            return 200, {"value": [{"id": k, "fields": {"Title": k, "VL_Value": v if isinstance(v, str) else json.dumps(v)}} for k, v in self.rows.items()]}
        if p.endswith("/fields"):
            self.rows[p.split("/")[-2]] = json.loads(body["VL_Value"])
            return 200, {}
        if "appId=" in p: return 200, {"id": "G", "appRoles": [{"id": i, "value": v, "allowedMemberTypes": ["Application"]} for i, v in [("SEL", "Sites.Selected"), ("RW", "Sites.ReadWrite.All"), ("MG", "Sites.Manage.All"), ("FC", "Sites.FullControl.All")]]}
        if p == "/servicePrincipals/mi": return 200, {"id": "mi", "appId": "miapp", "displayName": FUNC, "servicePrincipalType": "ManagedIdentity"}
        if "/appRoleAssignments" in p:
            if method == "POST":
                if self.o.get("grant_refused"): return 403, {"error": {"message": "Insufficient privileges to complete the operation."}}
                self.assignments.append({"id": body["appRoleId"], **body})
            if method == "DELETE": self.assignments = [a for a in self.assignments if a["id"] != p.split("/")[-1]]
            return 200, {"value": self.assignments}
        raise AssertionError(f"unexpected {method} {url}")


class Quiet(SimpleHTTPRequestHandler):
    def log_message(self, *a): pass


server = ThreadingHTTPServer(("127.0.0.1", 0), partial(Quiet, directory=str(ROOT)))
threading.Thread(target=server.serve_forever, daemon=True).start()
BASE = f"http://127.0.0.1:{server.server_port}/installer/"
SHOTS = Path(sys.argv[1]) if len(sys.argv) > 1 and sys.argv[1] else None
PARTS = sys.argv[2:] or ["1", "2", "3", "4"]
results = []


def open_page(browser, ms, query=f"?site={SITE}&tenant={TENANT}", login="", tenant=TENANT, width=760, height=860, accept=True):
    page = browser.new_context(viewport={"width": width, "height": height}).new_page()
    page.problems, page.dialogs = [], []
    page.on("dialog", lambda d: (page.dialogs.append(d.message), d.accept() if accept else d.dismiss()))
    page.on("console", lambda m: page.problems.append(m.text) if m.type == "error" and "Failed to load resource" not in m.text else None)
    page.add_init_script(f"""window.fake = {json.dumps({'login': login, 'tenant': tenant})}; window.sent = [];
        window.opener = {{ postMessage: (m, o) => window.sent.push([m, o]) }};
        const real = window.setTimeout; window.setTimeout = (f, ms, ...a) => real(f, Math.min(ms || 0, 3), ...a);""")
    page.route("**/vendor/msal-browser.js", lambda r: r.fulfill(content_type="text/javascript", body=MSAL))

    def handle(route):
        q = route.request
        cors = {"Access-Control-Allow-Origin": "*", "Access-Control-Allow-Headers": "*", "Access-Control-Allow-Methods": "*"}
        if q.method == "OPTIONS": return route.fulfill(status=204, headers=cors)
        try: status, data = ms.answer(q.method, q.url, q.post_data_json if q.post_data else None, q.headers.get("x-functions-key") or q.headers.get("authorization"))
        except Exception as e:
            page.problems.append(f"simulator: {e!r}")
            status, data = 500, {}
        route.fulfill(status=status, json=data, headers=cors)
    page.route(re.compile(r"https://(management\.azure|graph\.microsoft|[^/]+\.azurewebsites)\."), handle)
    page.goto(BASE + query)
    wait(page, "() => !document.getElementById('step-signin').hidden || !document.getElementById('message').hidden")
    return page


def wait(page, js):
    """Polls from outside: the page's security policy blocks wait_for_function."""
    for _ in range(1200):
        if page.evaluate(js): return
        page.wait_for_timeout(25)
    raise TimeoutError(f"{js}; message: {text(page)}; {page.problems}")


def sign_in(page): page.click("#signin"); wait(page, "() => !document.getElementById('step-choose').hidden || !document.getElementById('message').hidden")
def finish(page): wait(page, "() => window.sent.length > 0")
def shot(page, name):
    if SHOTS: page.screenshot(path=str(SHOTS / f"{name}.png"), full_page=True)
def text(page): return page.inner_text("#message") if page.is_visible("#message") else ""
def check(name, ok, info=""): results.append(ok); print(("PASS " if ok else "FAIL ") + name + ("" if ok else f"   <- {info}"))
def connected(page): return page.inner_text("#progress-title") == "Connected"


def run_install(browser, name="", procedure="", **o):
    ms = Microsoft(**o)
    page = open_page(browser, ms)
    sign_in(page)
    if procedure: page.fill("#procedure", procedure)
    page.click("#install")
    finish(page)
    if name: shot(page, name)
    return ms, page


def refused(browser, name, expect, writes=0, **o):
    page_args = {k: o.pop(k) for k in ("query", "login", "tenant") if k in o}
    ms = Microsoft(**o)
    page = open_page(browser, ms, **page_args)
    if page.is_visible("#signin"): sign_in(page)
    check(name, expect in text(page) and len(ms.writes) == writes and not page.problems, (text(page), ms.writes, page.problems))
    return page


def part1(b):
    ms = Microsoft(); page = open_page(b, ms); shot(page, "1-signin"); sign_in(page); shot(page, "2-choose")
    check("only usable regions and models are offered", page.locator("#region option").all_inner_texts() == ["East US 2", "West Europe"]
          and page.locator("#model option").all_inner_texts() == ["gpt-5.4-mini (recommended)", "gpt-4.1 (1)"], page.inner_text("form"))
    check("nothing is written before Install", ms.writes == [], ms.writes)
    page.select_option("#region", "westeurope"); wait(page, "() => document.querySelector('#model').innerText.includes('None')")
    check("a region without quota blocks Install", page.is_disabled("#install"))
    page.select_option("#region", "eastus2"); wait(page, "() => !document.querySelector('#install').disabled")
    page.fill("#name", "Bad Name!"); page.click("#install")
    check("a wrong short name is refused", "3 to 12" in text(page) and ms.writes == [], text(page))
    page.fill("#name", "sopai"); page.fill("#procedure", "https://evil.sharepoint.com/sites/x"); page.click("#install")
    check("a procedure site in another SharePoint is refused", "procedure site" in text(page) and ms.writes == [], text(page))

    ms, page = run_install(b, "3-connected")
    order = [next(i for i, x in enumerate(ms.writes) if t(x)) for t in (
        lambda x: "/deployments/" in x[1] and x[2]["properties"]["parameters"]["installCode"]["value"] is False,
        lambda x: x[1].endswith("appRoleAssignments"), lambda x: x[1].endswith("/sites/S/permissions"),
        lambda x: x[1].endswith("/sites/S/lists"),
        lambda x: "/deployments/" in x[1] and x[2]["properties"]["parameters"]["installCode"]["value"] is True)]
    check("full install ends Connected", connected(page) and not page.problems, (text(page), page.problems))
    check("resources, then access and AI-Processed, then app code", order == sorted(order), order)
    check("access is Sites.Selected, write, on this site only", [a["appRoleId"] for a in ms.assignments] == ["SEL"]
          and [x["roles"] for x in ms.permissions["S"]] == [["write"]] and not ms.permissions["P"], (ms.assignments, ms.permissions))
    check("the AI-Processed library is created", "AIProcessed" in ms.lists["S"])
    first = next(d for d in ms.deployments.values() if d["parameters"]["installCode"]["value"] is False)["parameters"]
    check("first pass has the site, the nightly time in UTC and no code", first["policySiteUrl"]["value"] == SITE
          and re.fullmatch(r"0 \d{1,2} \d{1,2} \* \* \*", first["nightlySchedule"]["value"]) and first["modelCapacity"]["value"] == 50, first)
    check("both passes use the same settings", len({json.dumps({k: v for k, v in d["parameters"].items() if k != "installCode"}, sort_keys=True) for d in ms.deployments.values()}) == 1)
    sent, origin = page.evaluate("window.sent[0]")
    check("SPFx is told, without a key, and only its own address", sent["status"] == "done" and origin == "https://contoso.sharepoint.com" and "KEY" not in json.dumps(sent), (sent, origin))
    check("the key is never on the page or in the page's own row", "KEY" not in page.content() and "KEY" not in json.dumps(ms.rows.get("azureInstall")))

    writes = len(ms.writes); page2 = open_page(b, ms); sign_in(page2); page2.click("#install"); finish(page2)
    check("running it again works and duplicates nothing", connected(page2) and len(ms.assignments) == 1 and len(ms.permissions["S"]) == 1
          and len(ms.rows) == 2 and sum(1 for k in ms.lists["S"] if "AI" in k) == 1, (text(page2), ms.rows))

    ms, page = run_install(b, procedure=PROC, ai_library=True)
    check("procedure site: read access there, write here", connected(page) and [x["roles"] for x in ms.permissions["P"]] == [["read"]]
          and [x["roles"] for x in ms.permissions["S"]] == [["write"]], (text(page), ms.permissions))
    check("an existing AI-Processed library is not created again", not any(m == "POST" and u.endswith("/sites/S/lists") for m, u, _ in ms.writes))


def part2(b):
    old = [{"id": "MG", "appRoleId": "MG", "resourceId": "G"}, {"id": "other", "appRoleId": "RW", "resourceId": "another-api"}]
    ms, page = run_install(b, assignments=old)
    check("the old all-sites permission is removed, others stay", sorted(a["id"] for a in ms.assignments) == ["SEL", "other"], ms.assignments)

    ms = Microsoft(); page = open_page(b, ms); sign_in(page); page.click("#install"); finish(page)
    ms.rows["azureInstall"]["stage"] = "running"; ms.rows.pop("azureSetup"); before = len(ms.deployments)
    page = open_page(b, ms); sign_in(page); shot(page, "4-resume"); page.click("#resume"); finish(page)
    check("a closed window can be continued, without a second install", connected(page) and len(ms.deployments) == before, text(page))
    check("continuing asks the admin which app gets which access", len(page.dialogs) == 1 and FUNC in page.dialogs[0] and SITE in page.dialogs[0], page.dialogs)

    ms = Microsoft(); page = open_page(b, ms); sign_in(page); page.click("#install"); finish(page)
    ms.rows["azureInstall"]["stage"] = "running"; ms.rows.pop("azureSetup"); ms.assignments.clear(); ms.permissions["S"].clear()
    page = open_page(b, ms, accept=False); sign_in(page); page.click("#resume"); finish(page)
    check("an install someone else started: declined, no access is given", "No access was given" in text(page) and not ms.assignments and not ms.permissions["S"], (text(page), ms.assignments))

    ms, page = run_install(b, stale_token=True)
    check("app locked out by an old sign-in: restarted once, then Connected", connected(page) and ms.restarts == 1, (text(page), ms.restarts))


def part3(b):
    # refusals: nothing may be written
    refused(b, "not a Global Administrator", "Only a Global Administrator", not_admin=True)
    refused(b, "account of another organisation", "different organisation", tenant="99999999-9999-9999-9999-999999999999")
    refused(b, "sign-in window closed", "was closed", login="user_cancelled")
    refused(b, "pop-up blocked", "Allow pop-ups", login="popup_window_error")
    refused(b, "consent not given", "not approved", login="AADSTS65004 consent")
    refused(b, "no subscription", "no active Azure subscription", no_sub=True)
    shot(refused(b, "a SharePoint list is missing", "PolicyConfiguration", columns={"Lists/PolicyConfiguration": None}), "5-missing-list")
    refused(b, "a SharePoint column is missing", "VL_Category", columns={"PolicyDocuments": ["VL_DocumentId", "VL_Status", "VL_Version", "VL_EffectiveDate", "VL_PublishedOn", "VL_Department"]})
    for bad in ("", f"?site=https://evil.com/sites/x&tenant={TENANT}", f"?site=https://contoso.sharepoint.com.evil.com/sites/x&tenant={TENANT}", f"?site={SITE}&tenant=x",
                f"?site=javascript:alert(1)&tenant={TENANT}", f"?site={SITE}%3Cscript%3E/x&tenant={TENANT}"):
        refused(b, f"bad address {bad[:50] or '(none)'}", "Open this page with", query=bad)

    # failures after Install
    ms, page = run_install(b, contributor=True); check("Contributor instead of Owner: nothing is created", "must be Owner" in text(page) and not ms.writes, (text(page), ms.writes))
    ms, page = run_install(b, procedure=PROC, proc_columns={"Lists/ProcedureSteps": None}); check("procedure list missing: nothing is created", "ProcedureSteps" in text(page) and not ms.writes, (text(page), ms.writes))
    ms, page = run_install(b, quota=True); check("no quota: clear message, no deployment", "model quota" in text(page) and not ms.deployments, text(page))
    ms, page = run_install(b, unusual=True); check("unusual activity: clear message, no deployment", "unusual activity" in text(page) and "support request" in text(page) and not ms.deployments, text(page))
    ms, page = run_install(b, "6-failed", fail={"main": True}); check("Azure failure is shown and not offered again", "Broken on purpose" in text(page) and ms.rows["azureInstall"]["stage"] == "failed" and not ms.assignments, text(page))
    ms, page = run_install(b, fail={"code1": True}); check("a failed code install is repeated", connected(page) and len(ms.deployments) == 3, text(page))
    ms, page = run_install(b, grant_refused=True); check("refused permission: stops, no app code", "Insufficient privileges" in text(page) and len(ms.deployments) == 1, text(page))
    ms, page = run_install(b, never_ready=True); check("app never ready: says why and can be continued", "No answer." in text(page) and ms.rows["azureInstall"]["stage"] == "running", text(page))
    ms, page = run_install(b, owner="func-other"); check("another install owns the site: not shown as Connected", "Another install" in text(page), text(page))


def part4(b):
    # an install that is not ours must never get access
    for name, o in {"foreign identity": {"principal": "someone-else"}, "foreign app": {"outputs": {"functionAppResourceId": "/subscriptions/x/other"}},
                    "foreign address": {"outputs": {"setupCheckUrl": "https://evil.azurewebsites.net/api/setup/check"}}}.items():
        ms, page = run_install(b, **o); check(f"{name}: no access is given", "not accepted" in text(page) and not ms.assignments, text(page))
    planted = {"stage": "running", "subscriptionId": SUB, "resourceGroup": "rg-planted", "deploymentName": "sopai-20260101000000"}
    for name, change in {"another template": {"uri": "https://evil/x.json"}, "another site": {"parameters": {"policySiteUrl": {"value": "https://contoso.sharepoint.com/sites/Other"}}},
                         "other code": {"parameters": {"policySiteUrl": {"value": SITE}, "packageUri": {"value": "https://evil/app.zip"}}},
                         "foreign procedure site": {"parameters": {"policySiteUrl": {"value": SITE}, "procedureSiteUrl": {"value": "https://evil.sharepoint.com/sites/x"}}}}.items():
        ms = Microsoft(rows={"azureInstall": planted})
        ms.deployments[planted["deploymentName"]] = {"rg": "rg-planted", "uri": CONFIG["templateUrl"], "parameters": {"policySiteUrl": {"value": SITE}}, **change}
        page = open_page(b, ms); sign_in(page); page.click("#resume"); finish(page)
        check(f"planted install with {name}: no access is given", "not accepted" in text(page) and not ms.assignments, text(page))
    for bad in ({"resourceGroup": "../x"}, {"deploymentName": "x"}, {"subscriptionId": "x"}):
        ms = Microsoft(rows={"azureInstall": {**planted, "resourceGroup": "rg-abc", **bad}})
        page = open_page(b, ms); sign_in(page); check(f"damaged saved install {bad}: not offered", not page.is_visible("#resume"))

    page = open_page(b, Microsoft(), width=390, height=844); shot(page, "7-phone-signin"); sign_in(page); shot(page, "8-phone-choose")
    check("no sideways scrolling on a phone", page.evaluate("document.documentElement.scrollWidth <= innerWidth"))
    frame = b.new_page(); frame.goto(BASE + "installer.css"); frame.set_content(f'<iframe src="{BASE}?site={SITE}&tenant={TENANT}"></iframe>'); frame.wait_for_timeout(700)
    check("refuses to run inside another page", "cannot run" in frame.frames[1].inner_text("#message"))


p = sync_playwright().start()
browser = p.chromium.launch(channel="msedge")
for n in PARTS: globals()[f"part{n}"](browser)
print(f"\n{sum(results)} of {len(results)} passed", flush=True)
browser.close()
p.stop()
sys.exit(not all(results))
