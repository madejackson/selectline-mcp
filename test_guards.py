"""Offline checks for selectline_wrapper: the read-only guards must hold.

Run: python test_guards.py   (no network; mcp package needed only for section 6)
"""
import importlib.util
import os
import sys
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

# 2. The login handshake is the only allowlisted non-GET. Session mutations are NOT.
check("login path allowed", "/api/SessionManagement/LogIn" in slw.AUTH_PATHS)
for path in ("/api/SessionManagement/SessionInformation", "/api/SessionManagement/SignOut",
             "/api/SessionManagement/QueueSignOut", "/api/Accounting/Tenants"):
    check(f"{path} NOT allowlisted", path not in slw.AUTH_PATHS)
try:
    slw.http("PUT", "/api/SessionManagement/SessionInformation", body={"tenantDatabaseName": "x"})
    check("tenant PUT blocked", False)
except ValueError:
    check("tenant PUT blocked", True)

# 3. Login body shape: camelCase, wrapped in credentialsDto (att_13/att_14 binding facts).
sent = {}


def fake_http(method, path, query=None, body=None, timeout=None):
    sent["method"] = method
    sent["path"] = path
    sent["body"] = body
    return {"status": 200, "session_id": "sid-1", "body": ""}


real_http = slw.http
slw.http = fake_http
slw._session_id = None
slw.USER, slw.PASSWORD, slw.APP_KEY = "u", "p", "Api"
res = slw.login(force=True)
slw.http = real_http
b = sent.get("body") or {}
check("login wrapped in credentialsDto", "credentialsDto" in b)
inner = b.get("credentialsDto", {})
check("camelCase user", "user" in inner and "User" not in inner)
check("camelCase password", "password" in inner and "Password" not in inner)
check("camelCase appKey as string", isinstance(inner.get("appKey"), str))
check("login ok from session header", res.get("ok") is True)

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

# 5. Swagger -> tool list keeps only GET operations.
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
by_path = {o["path"]: o for o in ops}
check("only GET ops exposed", len(ops) == 2)
check("no write op leaked", not any(("post" in n) or ("put" in n) or ("del" in n) for n in names))
check("query param captured", by_path["/api/Accounting/Accounts"]["params"][0]["name"] == "filter")
check("path param captured", by_path["/api/Article/Articles/{article}"]["params"][0]["required"] is True)


def fill(template, params):
    out = template
    for k, v in params.items():
        out = out.replace("{" + k + "}", urllib.parse.quote(str(v), safe=""))
    return out


check("missing path param detected", "{" in fill("/api/Article/Articles/{article}", {}))
check("path param injected", fill("/api/Article/Articles/{article}", {"article": "4711"}) == "/api/Article/Articles/4711")
check("traversal in param percent-encoded", fill("/x/{a}", {"a": "../../y"}) == "/x/..%2F..%2Fy")

# 6. Registration is fail-closed without swagger, and read-only with it.
try:
    from mcp.server.fastmcp import FastMCP
except Exception:
    print("SKIP register() tests (mcp package not installed)")
else:
    real_swagger = slw.fetch_swagger
    slw.fetch_swagger = lambda: None
    m1 = FastMCP("t")
    rep1 = slw.register(m1)
    check("static tools present", len(rep1["static"]) == 6)
    check("no dynamic tools without swagger", rep1["dynamic_kept"] == [])
    check("registered names are the static six", sorted(m1._tool_manager._tools) == sorted(rep1["static"]))

    slw.fetch_swagger = lambda: doc
    m2 = FastMCP("t")
    rep2 = slw.register(m2)
    names2 = sorted(m2._tool_manager._tools)
    check("dynamic GET tools registered", len(rep2["dynamic_kept"]) == 2)
    check("write ops absent from tool list", not any(("post" in n) or ("put" in n) or ("del" in n) for n in names2))
    check("all tools readOnlyHint", all(t.annotations and t.annotations.readOnlyHint for t in m2._tool_manager._tools.values()))
    slw.fetch_swagger = real_swagger

print("----")
print("OK" if not fails else f"{len(fails)} FAILURES: {fails}")
sys.exit(1 if fails else 0)
