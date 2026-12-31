"""The app works with Sites.Selected (access to the given sites only).
    python -m unittest discover tests
"""
import base64
import json
import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))
import core  # noqa: E402

# Every Graph call: graph("METHOD", <path>) or graph_all(<path>), with the path as an f-string or string.
CALL = re.compile(r"""graph(?:_all)?\(\s*(?:"[A-Z]+",\s*)?(f?"[^"]*"|list_path\([^)]*\)[^,)]*|url)""")


def token(claims):
    part = base64.urlsafe_b64encode(json.dumps(claims).encode()).decode().rstrip("=")
    return f"x.{part}.y"


class GraphCallsStayInsideOneSite(unittest.TestCase):
    def test_every_graph_path_is_site_or_drive_scoped(self):
        found = []
        for f in (ROOT / "src").glob("*.py"):
            for m in CALL.finditer(f.read_text(encoding="utf-8")):
                path = m.group(1)
                found.append(path)
                if path in ("url",) or path.startswith("list_path("):
                    continue  # list_path -> /sites/{site}/lists/{id}; url = paging link from Graph itself
                self.assertRegex(path, r'^f?"(/sites/|/drives/|\{list_path|\{path\})', f"{f.name}: {path}")
        self.assertGreater(len(found), 10)

    def test_no_tenant_wide_endpoints(self):
        for f in (ROOT / "src").glob("*.py"):
            text = f.read_text(encoding="utf-8")
            for bad in ("/shares/", "/search/query", "/users/", "/me/", "/groups/"):
                self.assertNotIn(bad, text, f"{f.name} uses {bad}, which Sites.Selected does not allow")


class TokenWithoutAccessIsNotKept(unittest.TestCase):
    def test_roles_claim(self):
        self.assertTrue(core._has_roles(token({"roles": ["Sites.Selected"]})))
        self.assertFalse(core._has_roles(token({"aud": "https://graph.microsoft.com"})))


if __name__ == "__main__":
    unittest.main()
