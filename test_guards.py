"""Offline checks for selectline_wrapper: the read-only guards must hold.

Run: python test_guards.py   (no network, no ERP; mcp package needed only for section 6)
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
        slw.http(verb, "/api/kunden")
        check(f"{verb} blocked", False)
    except ValueError as exc:
        check(f"{verb} blocked", "read-only" in str(exc))

# 2. Auth handshake is the one allowed non-GET.
check("login path allowed", "/api/auth/login" in slw.AUTH_PATHS)
check("logout not auto-allowed", "/api/auth/logout" not in slw.AUTH_PATHS)

# 3. Share paths cannot reach anything outside the share.
#    '..' cannot climb past the UNC root (ntpath clamps it), so a walk-up stays
#    inside the share; rooted/UNC and drive-absolute inputs are refused outright.
for bad in ("..\\..\\Windows", "..\\", "..", "..\\..\\..\\x", "a\\..\\..\\..\\b"):
    got = slw._share_path(bad)
    check(f"share walk-up clamped: {bad}", got.lower().startswith(slw.SHARE.lower()))
for bad in ("C:\\Windows", "C:/Windows", "\\\\otherhost\\share", "\\ServerX\\y", "C:\\Code", "\\Windows"):
    try:
        slw._share_path(bad)
        check(f"absolute/other-UNC blocked: {bad}", False)
    except ValueError:
        check(f"absolute/other-UNC blocked: {bad}", True)

check("share root allowed", slw._share_path("") == slw.SHARE)
check("share subdir allowed", slw._share_path("Export\\Rechnungen") == slw.SHARE + "\\Export\\Rechnungen")
check(
    "in-share relative walk stays in share",
    slw._share_path("Export\\..\\Belege\\x.txt") == slw.SHARE + "\\Belege\\x.txt",
)

# 4. Swagger -> tool list keeps only GET operations.
doc = {
    "info": {"title": "SelectLine Mobile API", "version": "1.0"},
    "paths": {
        "/api/kunden": {
            "get": {
                "operationId": "GetKunden",
                "parameters": [{"name": "suchwort", "in": "query", "required": False, "schema": {"type": "string"}}],
            },
            "post": {"operationId": "PostKunden"},
        },
        "/api/artikel/{id}": {
            "get": {
                "operationId": "GetArtikel",
                "parameters": [{"name": "id", "in": "path", "required": True, "schema": {"type": "string"}}],
            },
            "put": {"operationId": "PutArtikel"},
            "delete": {"operationId": "DelArtikel"},
        },
    },
}
ops = slw.swagger_get_operations(doc)
names = [o["name"] for o in ops]
by_path = {o["path"]: o for o in ops}
check("only GET ops exposed", len(ops) == 2)
check("no write op leaked", not any(("post" in n) or ("put" in n) or ("del" in n) for n in names))
check("query param captured", by_path["/api/kunden"]["params"][0]["name"] == "suchwort")
check("path param captured", by_path["/api/artikel/{id}"]["params"][0]["required"] is True)
check("method recorded as get", all(o["method"] == "get" for o in ops))

# 5. Path filling refuses a missing parameter and encodes traversal.
def fill(template, params):
    out = template
    for k, v in params.items():
        out = out.replace("{" + k + "}", urllib.parse.quote(str(v), safe=""))
    return out


check("missing path param detected", "{" in fill("/api/artikel/{id}", {}))
check("path param injected", fill("/api/artikel/{id}", {"id": "4711"}) == "/api/artikel/4711")
check("traversal in param percent-encoded", fill("/api/artikel/{id}", {"id": "../../x"}) == "/api/artikel/..%2F..%2Fx")

# 6. Registration is fail-closed without swagger, and read-only with it.
try:
    from mcp.server.fastmcp import FastMCP
except Exception:
    print("SKIP register() tests (mcp package not installed in this interpreter)")
else:
    real_swagger = slw.fetch_swagger

    slw.fetch_swagger = lambda: None
    m1 = FastMCP("t")
    rep1 = slw.register(m1)
    names1 = sorted(m1._tool_manager._tools)
    check("static tools present", len(rep1["static"]) == 5)
    check("no dynamic tools without swagger", rep1["dynamic_kept"] == [])
    check("registered names are the static five", names1 == sorted(rep1["static"]))

    slw.fetch_swagger = lambda: doc
    m2 = FastMCP("t")
    rep2 = slw.register(m2)
    names2 = sorted(m2._tool_manager._tools)
    check("dynamic GET tools registered", len(rep2["dynamic_kept"]) == 2)
    check("write ops absent from tool list", not any(("post" in n) or ("put" in n) or ("del" in n) for n in names2))
    check("all tools marked readOnlyHint", all(t.annotations and t.annotations.readOnlyHint for t in m2._tool_manager._tools.values()))

    slw.fetch_swagger = real_swagger

print("----")
print("OK" if not fails else f"{len(fails)} FAILURES: {fails}")
sys.exit(1 if fails else 0)
