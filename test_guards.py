"""Offline checks for selectline_wrapper: the read-only guards must hold.

Run: python test_guards.py   (no network; mcp package needed only for section 6)
"""
import importlib.util
import os
import sys
import tempfile
import urllib.parse

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("slw", os.path.join(HERE, "selectline_wrapper.py"))
slw = importlib.util.module_from_spec(spec)
spec.loader.exec_module(slw)

fails = []


def check(name, cond):
    print(("PASS " if cond else "FAIL ") + name)
    if not cond:
        fails.append(name)


# 1. Every non-GET verb is refused before a request is built.
for verb in ("POST", "PUT", "PATCH", "DELETE", "HEAD", "OPTIONS"):
    try:
        slw.http(verb, "/api/Accounting/Accounts")
        check(f"{verb} blocked", False)
    except ValueError as exc:
        check(f"{verb} blocked", "read-only" in str(exc))

# 2. The login handshake is the only allowlisted non-GET; session mutations are NOT.
check("SignIn allowlisted", slw.SIGNIN_PATH == "/api/SessionManagement/SignIn" and slw.SIGNIN_PATH in slw.AUTH_PATHS)
for path in ("/api/SessionManagement/SessionInformation", "/api/SessionManagement/SignOut",
             "/api/SessionManagement/QueueSignOut", "/api/SessionManagement/SignOutUser/x",
             "/api/SessionManagement/LogIn", "/api/Accounting/Tenants", "/api/Accounting/Accounts"):
    check(f"{path} NOT allowlisted", path not in slw.AUTH_PATHS)
try:
    slw.http("PUT", slw.TENANT_PATH, body={"tenantDatabaseName": "x"})
    check("tenant PUT blocked by default", False)
except ValueError:
    check("tenant PUT blocked by default", True)
slw.ALLOW_TENANT_SELECT = True
try:
    slw.http("PUT", "/api/SessionManagement/SignOut")
    check("SignOut blocked even with tenant opt-in", False)
except ValueError:
    check("SignOut blocked even with tenant opt-in", True)
slw.ALLOW_TENANT_SELECT = False

# 3. Login body = the proven shape (flat, PascalCase, int ApplicationKey, att_15).
sent = {}


def fake_http(method, path, query=None, body=None, timeout=None):
    sent["method"], sent["path"], sent["body"] = method, path, body
    return {"status": 200, "body": '{"SessionId":"sid-1","ForcePasswordChange":false}'}


real_http = slw.http
slw.http = fake_http
slw._session_id = None
slw.USER, slw.PASSWORD = "u", "p"
res = slw.login(force=True)
b = sent.get("body") or {}
check("POST SignIn", sent.get("method") == "POST" and sent.get("path") == "/api/SessionManagement/SignIn")
check("flat User", b.get("User") == "u")
check("flat Password", b.get("Password") == "p")
check("ApplicationKey int 8", b.get("ApplicationKey") == 8)
check("ComputerName present", isinstance(b.get("ComputerName"), str))
check("no ForceSignOut (would kill other sessions)", "ForceSignOutMyOtherApplicationSessions" not in b)
check("login ok from body SessionId", res.get("ok") is True)
slw.http = real_http
slw._session_id = None

# 4. Share paths cannot reach anything outside the share.
for bad in ("..\\..\\Windows", "..\\", "..", "..\\..\\..\\x", "a\\..\\..\\..\\b"):
    got = slw._share_path(bad)
    check(f"share walk-up clamped: {bad}", got.lower().startswith(slw.SHARE.lower()))
for bad in ("/../../etc", "C:\\Windows", "C:/Windows", "\\\\otherhost\\share", "\\ServerX\\y", "C:\\Code", "\\Windows"):
    try:
        slw._share_path(bad)
        check(f"rooted/absolute/other-UNC blocked: {bad}", False)
    except ValueError:
        check(f"rooted/absolute/other-UNC blocked: {bad}", True)
check("share root allowed", slw._share_path("") == slw.SHARE)
check("share subdir allowed", slw._share_path("SL\\Daten") == slw.SHARE + "\\SL\\Daten")
check("in-share walk stays in share", slw._share_path("SL\\..\\Backup\\x.txt") == slw.SHARE + "\\Backup\\x.txt")

# 5. GET catalog: swagger filter, XML-doc parse, path filling.
doc = {
    "info": {"title": "SelectLine Mobile API", "version": "25.2"},
    "paths": {
        "/api/Accounting/Accounts": {
            "get": {"operationId": "GetAccounts", "summary": "Konten",
                    "parameters": [{"name": "filter", "in": "query", "schema": {"type": "string"}}]},
            "post": {"operationId": "PostAccounts"},
        },
        "/api/Article/Articles/{article}": {
            "get": {"operationId": "GetArticle", "parameters":
                    [{"name": "article", "in": "path", "required": True, "schema": {"type": "string"}}]},
            "put": {"operationId": "PutArticle"},
            "delete": {"operationId": "DelArticle"},
        },
    },
}
ops = slw.swagger_get_operations(doc)
names = [o["name"] for o in ops]
check("only GET ops exposed", len(ops) == 2)
check("no write op leaked", not any(("post" in n) or ("put" in n) or ("del" in n) for n in names))
check("path param captured", ops[1]["params"][0]["required"] is True)
check("swagger None -> []", slw.swagger_get_operations({}) == [])

xml_path = os.path.join(tempfile.gettempdir(), "sl_routes_test.xml")
with open(xml_path, "wb") as fh:
    fh.write(b"<member name=\"x\">GET /api/Accounting/Accounts\n"
             b"POST /api/Accounting/Accounts\n"
             b"PUT /api/SessionManagement/SessionInformation\n"
             b"GET /api/Article/Articles/{article}\n"
             b"GET /api/Accounting/Accounts\n</member>")
real_share_path = slw._share_path
slw._share_path = lambda p: xml_path
ops2 = slw.routes_from_share()
paths = [o["path"] for o in ops2]
check("xml doc: GETs only", paths == ["/api/Accounting/Accounts", "/api/Article/Articles/{article}"])
check("xml doc: dedup", len(paths) == 2)
check("xml doc: path param parsed", ops2[1]["params"][0]["name"] == "article")
slw._share_path = real_share_path
os.remove(xml_path)


def fill(template, params):
    out = template
    for k, v in params.items():
        out = out.replace("{" + k + "}", urllib.parse.quote(str(v), safe=""))
    return out


check("missing path param detected", "{" in fill("/api/Article/Articles/{article}", {}))
check("path param injected", fill("/api/Article/Articles/{article}", {"article": "4711"}) == "/api/Article/Articles/4711")
check("traversal in param percent-encoded", fill("/x/{a}", {"a": "../../y"}) == "/x/..%2F..%2Fy")

# 6. Registration is fail-closed without a catalog, and read-only with it.
try:
    from mcp.server.fastmcp import FastMCP
except Exception:
    print("SKIP register() tests (mcp package not installed)")
else:
    real_swagger, real_routes = slw.fetch_swagger, slw.routes_from_share
    slw.fetch_swagger, slw.routes_from_share = lambda: None, lambda: []
    m1 = FastMCP("t")
    rep1 = slw.register(m1)
    check("static tools present", len(rep1["static"]) == 8)
    check("no dynamic tools without catalog", rep1["dynamic_kept"] == [])
    check("registered names are the static eight", sorted(m1._tool_manager._tools) == sorted(rep1["static"]))

    slw.fetch_swagger = lambda: doc
    m2 = FastMCP("t")
    rep2 = slw.register(m2)
    names2 = sorted(m2._tool_manager._tools)
    check("dynamic GET tools registered", len(rep2["dynamic_kept"]) == 2)
    check("source is swagger", rep2["source"] == "swagger")
    check("write ops absent from tool list", not any(("post" in n) or ("put" in n) or ("del" in n) for n in names2))
    check("all tools readOnlyHint", all(t.annotations and t.annotations.readOnlyHint for t in m2._tool_manager._tools.values()))

    slw.fetch_swagger = lambda: None
    slw.routes_from_share = lambda: slw.swagger_get_operations(doc)
    m3 = FastMCP("t")
    rep3 = slw.register(m3)
    check("xml-doc fallback used", rep3["source"] == "xml-doc" and len(rep3["dynamic_kept"]) == 2)

    slw.fetch_swagger, slw.routes_from_share = real_swagger, real_routes

print("----")
print("OK" if not fails else f"{len(fails)} FAILURES: {fails}")
sys.exit(1 if fails else 0)
