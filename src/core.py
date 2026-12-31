"""Shared helpers: settings, tokens, Microsoft Graph, Azure OpenAI and the AI-Processed library."""
import base64
import json
import os
import re
import shutil
import subprocess
import time
import urllib.error
import urllib.parse
import urllib.request

GRAPH = "https://graph.microsoft.com/v1.0"


def env(name):
    value = os.environ.get(name)
    if not value:
        raise RuntimeError(f"Missing required setting: {name}")
    return value


def setting(name, default=""):
    """Optional setting with a default (list names can be overridden per customer)."""
    return os.environ.get(name) or default


class HttpError(RuntimeError):
    def __init__(self, code, message):
        super().__init__(message)
        self.code = code


def http(method, url, headers=None, body=None, raw=None):
    """Return the response bytes. Retries on 429/503."""
    data = raw if raw is not None else (json.dumps(body).encode() if body is not None else None)
    headers = dict(headers or {})
    if body is not None:
        headers["Content-Type"] = "application/json"
    for attempt in range(4):
        req = urllib.request.Request(url, data=data, method=method, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=120) as resp:
                return resp.read()
        except urllib.error.HTTPError as e:
            if e.code in (429, 503) and attempt < 3:
                time.sleep(int(e.headers.get("Retry-After") or 5))
                continue
            raise HttpError(e.code, f"{method} {url.split('?')[0]} -> {e.code}: {e.read()[:300]!r}") from None


# ---------------------------------------------------------------- tokens
_tokens = {}


def _cached(key, fetch):
    token, expires = _tokens.get(key, (None, 0))
    if time.time() < expires - 120:
        return token
    token, expires = fetch()
    _tokens[key] = (token, expires)
    return token


def _identity_token(resource):
    """Managed identity in Azure; the signed-in Azure CLI user when running locally."""
    if os.environ.get("IDENTITY_ENDPOINT"):
        url = f"{os.environ['IDENTITY_ENDPOINT']}?resource={resource}&api-version=2019-08-01"
        d = json.loads(http("GET", url, headers={"X-IDENTITY-HEADER": os.environ["IDENTITY_HEADER"]}))
        return d["access_token"], int(d["expires_on"])
    out = subprocess.run([shutil.which("az"), "account", "get-access-token", "--resource", resource, "-o", "json"],
                         capture_output=True, text=True, check=True).stdout
    d = json.loads(out)
    return d["accessToken"], int(d.get("expires_on") or time.time() + 1800)


def _has_roles(token):
    """True when the token carries application permissions (absent until the admin runs the grant command)."""
    try:
        part = token.split(".")[1]
        return bool(json.loads(base64.urlsafe_b64decode(part + "=" * (-len(part) % 4))).get("roles"))
    except (IndexError, ValueError):
        return True


def graph_token():
    """Client secret when GRAPH_SECRET is set (existing installs); otherwise the managed identity (template)."""
    def fetch():
        if not os.environ.get("GRAPH_SECRET"):
            token, expires = _identity_token("https://graph.microsoft.com")
            return token, expires if _has_roles(token) else 0  # no permission yet: ask again next time
        form = urllib.parse.urlencode({
            "client_id": env("GRAPH_CLIENT_ID"), "client_secret": env("GRAPH_SECRET"),
            "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials"}).encode()
        d = json.loads(http("POST", f"https://login.microsoftonline.com/{env('GRAPH_TENANT')}/oauth2/v2.0/token",
                            headers={"Content-Type": "application/x-www-form-urlencoded"}, raw=form))
        return d["access_token"], time.time() + int(d["expires_in"])
    return _cached("graph", fetch)


def openai_token():
    return _cached("openai", lambda: _identity_token("https://cognitiveservices.azure.com"))


# ---------------------------------------------------------------- Graph
def graph(method, path, body=None, raw=None, content_type=None):
    headers = {"Authorization": f"Bearer {graph_token()}"}
    if content_type:
        headers["Content-Type"] = content_type
    out = http(method, path if path.startswith("http") else GRAPH + path, headers=headers, body=body, raw=raw)
    try:
        return json.loads(out) if out else {}
    except ValueError:
        return out  # file content


def graph_all(path):
    """Follow @odata.nextLink paging."""
    items, url = [], path
    while url:
        page = graph("GET", url)
        items += page.get("value", [])
        url = page.get("@odata.nextLink")
    return items


_ids = {}
_GUID = re.compile(r"^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$")


def site_id():
    if "site" not in _ids:
        _ids["site"] = graph("GET", f"/sites/{env('SP_HOST')}:{env('SP_SITE_PATH')}")["id"]
    return _ids["site"]


def _squash(text):
    return re.sub(r"[\s_-]", "", text or "").lower()


def find_list(ref, site=None):
    """List ID from its web address inside the site (e.g. 'Lists/PolicyCategories' or 'PolicyDocuments').
    A list ID is accepted as is. Falls back to the display name without spaces ('AI-Processed', 'Procedure Steps')."""
    site = site or site_id()
    key = ("list", site, ref)
    if key in _ids:
        return _ids[key]
    if _GUID.match(ref):
        return ref
    want = ref.strip("/").lower()
    lists = graph_all(f"/sites/{site}/lists?$select=id,displayName,webUrl&$top=500")
    for match in (
        lambda l, path: path == want or path.endswith("/" + want),
        lambda l, path: _squash(l.get("displayName")) == _squash(want.split("/")[-1]),
    ):
        for l in lists:
            path = urllib.parse.unquote(urllib.parse.urlparse(l.get("webUrl", "")).path).strip("/").lower()
            if match(l, path):
                _ids[key] = l["id"]
                return l["id"]
    raise HttpError(404, f"List not found: {ref}")


def list_path(ref, site=None):
    site = site or site_id()
    return f"/sites/{site}/lists/{find_list(ref, site)}"


def drive_id(ref):
    key = ("drive", ref)
    if key not in _ids:
        _ids[key] = graph("GET", list_path(ref) + "/drive")["id"]
    return _ids[key]


def ai_library():
    return setting("AI_LIBRARY", "AI-Processed")


def ai_drive():
    """Drive of the AI-Processed library. The setup page creates it; the app creates it only if it may (older installs)."""
    name = ai_library()
    try:
        return drive_id(name)
    except HttpError as e:
        if e.code != 404:
            raise
    graph("POST", f"/sites/{site_id()}/lists", body={"displayName": name, "list": {"template": "documentLibrary"}})
    return drive_id(name)


# ---------------------------------------------------------------- AI-Processed library (JSON store)
def read_json(name):
    try:
        data = graph("GET", f"/drives/{ai_drive()}/root:/{urllib.parse.quote(name)}:/content")
    except HttpError as e:
        if e.code == 404:
            return None
        raise
    return data if isinstance(data, dict) else json.loads(data)


def write_json(name, obj):
    graph("PUT", f"/drives/{ai_drive()}/root:/{urllib.parse.quote(name)}:/content",
          raw=json.dumps(obj, ensure_ascii=False, indent=1).encode(), content_type="application/json")


# ---------------------------------------------------------------- Azure OpenAI
_dropped = set()  # parameters this deployment rejected (model-agnostic: works with reasoning and classic models)


def chat_json(system, user):
    """Call the chat model and return its JSON reply as a dict."""
    optional = {"reasoning_effort": "low", "response_format": {"type": "json_object"}}
    for _ in range(len(optional) + 1):
        body = {"model": env("AOAI_DEPLOYMENT"), "max_completion_tokens": 16000,
                "messages": [{"role": "system", "content": system}, {"role": "user", "content": user}],
                **{k: v for k, v in optional.items() if k not in _dropped}}
        try:
            out = http("POST", env("AOAI_ENDPOINT").rstrip("/") + "/openai/v1/chat/completions",
                       headers={"Authorization": f"Bearer {openai_token()}"}, body=body)
        except HttpError as e:
            rejected = next((k for k in optional if k not in _dropped and k in str(e)), None)
            if e.code == 400 and rejected:
                _dropped.add(rejected)
                continue
            raise
        content = json.loads(out)["choices"][0]["message"]["content"] or "{}"
        start, end = content.find("{"), content.rfind("}")
        return json.loads(content[start:end + 1] if start >= 0 else "{}")
    raise RuntimeError("model rejected every request")
