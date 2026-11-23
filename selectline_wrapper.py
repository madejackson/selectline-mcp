r"""Read-only MCP server for the SelectLine ERP (mobile API + file share).

Runs on nb03 (Windows): the Plurality container has no route to dc01, so this is
a LOCAL stdio MCP server in the Plurality client's mcp.json, like Outlook.

HARD RULE - READ ONLY. No writes, ever, in production.
  * HTTP: GET only, plus the login handshake (POST SignIn). Every other method
    is refused BEFORE the request is built.
  * Tenant selection (PUT SessionInformation) is a session mutation: blocked by
    default. Enable only with SL_ALLOW_TENANT_SELECT=1 (session-level, no data).
  * File share: listing and reading only; paths normalized, stay inside share.
  * Tool registration fail-closed: GET operations only.

Auth (proven on dc01):
  POST https://dc01:39104/api/SessionManagement/SignIn   (FLAT body)
       {"User":..,"Password":..,"ApplicationKey":8,"ComputerName":..}
       -> 200 {"SessionId":"..","RefreshToken":".."}
  Send header "SessionId: <id>" on every request. ApplicationKeyDto ints:
  Server0 Erp1 Accounting2 Wages3 ItemManager4 PcCashDesk5 CashJournal6 Mobile7
  Api8 Bde9 Mde10 Shopware11 Shipping12 Production13 Crm14 ApiBackend15 ...
  /api/SessionManagement/LogIn is NOT usable here: its AppKey field is a String
  and every value gives 402 AppKeyInvalid.
  Data routes answer 424 until a tenant is active (204 = none selected).

Swagger 401s even with a session, so the GET catalog is read from the API's own
XML doc on the share:
  \\dc01\selectline$\Mobile Anwendungen\SelectLine API Backend\ERP.Net\
      SelectLine.Server.DataTransfer.xml
"""
from __future__ import annotations

import json
import logging
import ntpath
import os
import re
import ssl
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

BASE = os.environ.get("SL_API_BASE", "https://dc01:39104").rstrip("/")
SHARE = os.environ.get("SL_SHARE", r"\\dc01\selectline$")
ROUTES_XML = os.environ.get(
    "SL_ROUTES_XML",
    r"Mobile Anwendungen\SelectLine API Backend\ERP.Net\SelectLine.Server.DataTransfer.xml",
)
TLS_VERIFY = os.environ.get("SL_TLS_VERIFY", "0") == "1"
TIMEOUT = float(os.environ.get("SL_TIMEOUT", "30"))
MAX_BODY = int(os.environ.get("SL_MAX_BODY", "200000"))
MAX_ITEMS = int(os.environ.get("SL_MAX_ITEMS", "200"))
MAX_TEXT = int(os.environ.get("SL_MAX_TEXT", "20000"))
MAX_TOOLS = int(os.environ.get("SL_MAX_TOOLS", "60"))
SIGNIN_PATH = os.environ.get("SL_LOGIN_PATH", "/api/SessionManagement/SignIn")
AUTH_PATHS = {SIGNIN_PATH}
SESSION_HEADER = os.environ.get("SL_SESSION_HEADER", "SessionId")
APP_KEY = int(os.environ.get("SL_APP_KEY", "8"))
COMPUTER = os.environ.get("SL_COMPUTER", os.environ.get("COMPUTERNAME", "nb03"))
ALLOW_TENANT_SELECT = os.environ.get("SL_ALLOW_TENANT_SELECT", "0") == "1"
TENANT_PATH = "/api/SessionManagement/SessionInformation"

USER = os.environ.get("SL_USER", "")
PASSWORD = os.environ.get("SL_PASSWORD", "")

SWAGGER_PATHS = ("/swagger/v1/swagger.json", "/swagger.json", "/help/swagger.json")


def _load_secrets_file() -> None:
    global USER, PASSWORD, APP_KEY
    env_file = Path(__file__).with_name("secrets.env")
    if not env_file.exists():
        return
    for line in env_file.read_text(encoding="utf-8", errors="replace").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key, value = key.strip(), value.strip().strip('"').strip("'")
        if key == "SL_USER" and not USER:
            USER = value
        elif key == "SL_PASSWORD" and not PASSWORD:
            PASSWORD = value
        elif key == "SL_APP_KEY":
            try:
                APP_KEY = int(value)
            except ValueError:
                pass


def _ssl_context() -> ssl.SSLContext:
    ctx = ssl.create_default_context()
    if not TLS_VERIFY:
        # Domain-controller certificate is not in this box's trust store.
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
    return ctx


_session_id: str | None = None


def _headers() -> dict[str, str]:
    headers = {"Accept": "application/json", "Content-Type": "application/json"}
    if _session_id:
        headers[SESSION_HEADER] = _session_id
    return headers


def http(method: str, path: str, query: dict | None = None, body: dict | None = None,
         timeout: float | None = None) -> dict:
    """Issue a request. GET only, plus the login allowlist (+ tenant PUT if opted in)."""
    method = method.upper()
    clean = path if path.startswith("/") else "/" + path
    allowed = method == "GET" or clean in AUTH_PATHS
    if method == "PUT" and clean == TENANT_PATH and ALLOW_TENANT_SELECT:
        allowed = True
    if not allowed:
        raise ValueError(f"blocked: {method} {clean} is not read-only")
    url = BASE + clean
    if query:
        pairs = {k: v for k, v in query.items() if v is not None and v != ""}
        if pairs:
            url += "?" + urllib.parse.urlencode(pairs)
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(url, data=data, headers=_headers(), method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout or TIMEOUT, context=_ssl_context()) as resp:
            raw = resp.read(MAX_BODY + 1)
            return {"status": resp.status, "body": raw[:MAX_BODY].decode("utf-8", "replace"),
                    "truncated": len(raw) > MAX_BODY}
    except urllib.error.HTTPError as exc:
        try:
            detail = exc.read(4000).decode("utf-8", "replace")
        except Exception:  # noqa: BLE001
            detail = ""
        return {"status": exc.code, "body": detail, "error": True}
    except Exception as exc:  # noqa: BLE001
        return {"status": 0, "body": "", "error": True, "error_text": f"{type(exc).__name__}: {exc}"}


def login(force: bool = False) -> dict:
    """Session handshake: POST SignIn, flat body. Nothing else is ever posted."""
    global _session_id
    if _session_id and not force:
        return {"ok": True, "mode": "session", "cached": True}
    if not USER:
        return {"ok": False, "why": "no credentials configured (SL_USER / secrets.env)"}
    res = http("POST", SIGNIN_PATH,
               body={"User": USER, "Password": PASSWORD, "ApplicationKey": APP_KEY,
                     "ComputerName": COMPUTER})
    sid = ""
    force_pw = False
    try:
        data = json.loads(res.get("body", ""))
        if isinstance(data, dict):
            sid = str(data.get("SessionId") or data.get("sessionid") or "")
            force_pw = bool(data.get("ForcePasswordChange"))
    except json.JSONDecodeError:
        pass
    if res.get("status") == 200 and sid:
        _session_id = sid
        return {"ok": True, "mode": "session", "application_key": APP_KEY,
                "force_password_change": force_pw}
    return {"ok": False, "application_key": APP_KEY, "login_status": res.get("status"),
            "login_body": (res.get("body") or "")[:400],
            "hint": "401 -> credentials rejected; 402 -> SL_APP_KEY not licensed"}


# ---------------------------------------------------------------- API tools


def api_get(path: str, query: dict | None = None) -> dict:
    """Read-only GET with lazy login on 401."""
    res = http("GET", path, query=query)
    if res.get("status") == 401:
        login(force=True)
        res = http("GET", path, query=query)
    body = res.get("body", "")
    try:
        res["json"] = json.loads(body)
        res.pop("body", None)
    except json.JSONDecodeError:
        pass
    if res.get("status") == 424:
        res["hint"] = ("424: no active tenant. Read-only mode will not call PUT "
                       f"{TENANT_PATH}; set SL_ALLOW_TENANT_SELECT=1 to allow a "
                       "session-level tenant change, or select it in the SelectLine client.")
    return res


def tenants() -> dict:
    """GET SessionInformation: session + tenants (204 = none selected)."""
    res = api_get(TENANT_PATH)
    if res.get("status") == 204:
        res["hint"] = "204: no tenant selected in this session; switching is a mutation (blocked by default)"
    return res


def tenant_list() -> dict:
    """GET /api/Tenants-style routes that do not need an active tenant."""
    out = {}
    for path in ("/api/Accounting/Tenants", "/api/SampleTenants", "/api/CloudServices/Tenants"):
        res = api_get(path)
        out[path] = {"status": res.get("status"),
                     "data": str(res.get("json") if "json" in res else res.get("body", ""))[:1200]}
    return out


# ------------------------------------------------------------- share tools


def _share_path(path: str) -> str:
    r"""Resolve a share-relative path, refusing anything outside the share.

    Windows semantics (ntpath) on purpose: this runs on nb03 and the guard must
    not depend on the interpreter's host separators. A leading separator means
    rooted/UNC - refused, so another host cannot be mapped into this share.
    """
    root = ntpath.normpath(SHARE)
    raw = (path or "").replace("/", "\\")
    rel = raw.strip("\\")
    if rel and raw.startswith("\\"):
        raise ValueError(f"blocked: {path} is rooted/UNC, not share-relative")
    if rel and ":" in rel.split("\\")[0]:
        raise ValueError(f"blocked: {path} is absolute, not share-relative")
    full = ntpath.normpath(root + "\\" + rel) if rel else root
    root_l = root.lower().rstrip("\\")
    full_l = full.lower().rstrip("\\")
    if full_l != root_l and not full_l.startswith(root_l + "\\"):
        raise ValueError(f"blocked: {path} escapes the share root {SHARE}")
    return full


def share_list(path: str = "", limit: int = MAX_ITEMS) -> dict:
    """List a directory on the read-only share (no writes)."""
    target = _share_path(path)
    entries, truncated = [], False
    with os.scandir(target) as it:
        for entry in it:
            try:
                st = entry.stat()
                size, mtime = st.st_size, st.st_mtime
            except OSError:
                size, mtime = None, None
            entries.append({"name": entry.name, "is_dir": entry.is_dir(), "size": size, "modified": mtime})
            if len(entries) >= limit:
                truncated = True
                break
    entries.sort(key=lambda e: (not e["is_dir"], e["name"].lower()))
    return {"path": target, "count": len(entries), "truncated": truncated, "entries": entries}


def share_read_text(path: str, max_bytes: int = MAX_TEXT) -> dict:
    """Read a text file from the share. Read-only; never opens for writing."""
    target = _share_path(path)
    if os.path.isdir(target):
        raise ValueError(f"{path} is a directory - use selectline_share_list")
    with open(target, "rb") as fh:
        raw = fh.read(max_bytes + 1)
    return {"path": target, "text": raw[:max_bytes].decode("utf-8-sig", "replace"),
            "truncated": len(raw) > max_bytes}


# ------------------------------------------- GET catalog from the API XML doc

ROUTE_LINE = re.compile(rb"\b(GET)\s+(/api/[A-Za-z0-9_/{}.-]+)")
PLACEHOLDER = re.compile(r"\{([A-Za-z0-9_]+)\}")


def routes_from_share() -> list[dict]:
    """Unique GET operations, read from the API's XML doc on the share."""
    try:
        target = _share_path(ROUTES_XML)
        with open(target, "rb") as fh:
            data = fh.read(8_000_000)
    except OSError:
        return []
    seen: dict[str, dict] = {}
    for m in ROUTE_LINE.finditer(data):
        path = m.group(2).decode("ascii", "replace").rstrip("/")
        if path not in seen:
            seen[path] = {"path": path, "method": "get", "name": _safe_name("", path),
                          "summary": f"GET {path}",
                          "params": [{"name": p, "in": "path", "required": True, "type": "string"}
                                     for p in PLACEHOLDER.findall(path)]}
    return sorted(seen.values(), key=lambda o: o["path"])


def fetch_swagger() -> dict | None:
    for candidate in SWAGGER_PATHS:
        res = http("GET", candidate, timeout=8)
        if res.get("status") == 401:
            login(force=True)
            res = http("GET", candidate, timeout=8)
        if res.get("status") == 200 and res["body"].lstrip().startswith("{"):
            try:
                return json.loads(res["body"])
            except json.JSONDecodeError:
                continue
    return None


def api_help() -> dict:
    """Swagger if the server exposes it, else the XML-doc GET catalog."""
    doc = fetch_swagger()
    if doc:
        gets = [{"path": p, "operationId": op.get("operationId", "")}
                for p, item in (doc.get("paths") or {}).items()
                for m, op in (item or {}).items() if m.lower() == "get"]
        return {"ok": True, "source": "swagger", "title": (doc.get("info") or {}).get("title", ""),
                "version": (doc.get("info") or {}).get("version", ""),
                "get_operations": sorted(gets, key=lambda g: g["path"]), "get_count": len(gets)}
    ops = routes_from_share()
    return {"ok": bool(ops), "source": _share_path(ROUTES_XML), "get_count": len(ops),
            "get_operations": [{"path": o["path"], "operationId": o["name"]} for o in ops]}


def share_probe() -> dict:
    """Connectivity report: API root, auth, tenants, route count, share. No writes."""
    out: dict = {"api_base": BASE, "share": SHARE, "application_key": APP_KEY}
    out["root"] = http("GET", "/")
    out["auth"] = login(force=True)
    t = tenants()
    out["tenants"] = {"status": t.get("status"),
                      "data": str(t.get("json") if "json" in t else t.get("body", ""))[:1200],
                      "hint": t.get("hint")}
    ops = routes_from_share()
    out["routes"] = {"count": len(ops), "first": [o["path"] for o in ops[:20]]}
    try:
        listing = share_list("")
        out["share"] = {"ok": True, "count": listing["count"],
                        "names": [e["name"] for e in listing["entries"][:40]]}
    except Exception as exc:  # noqa: BLE001
        out["share"] = {"ok": False, "error": f"{type(exc).__name__}: {exc}"}
    return out


# ------------------------------------------------------------- MCP wiring


def _safe_name(operation_id: str, path: str) -> str:
    raw = operation_id or path
    slug = re.sub(r"[^a-z0-9]+", "_", raw.lower()).strip("_")
    slug = re.sub(r"^api_", "", slug)
    return f"sl_{slug}"[:60]


def swagger_get_operations(doc: dict) -> list[dict]:
    if not doc:
        return []
    ops = []
    for path, item in (doc.get("paths") or {}).items():
        for method, op in (item or {}).items():
            if method.lower() != "get":
                continue
            ops.append({"path": path, "method": "get",
                        "name": _safe_name(op.get("operationId", ""), path),
                        "summary": op.get("summary") or op.get("description") or f"GET {path}",
                        "params": [{"name": p.get("name", ""), "in": p.get("in"),
                                    "required": bool(p.get("required")),
                                    "type": (p.get("schema") or {}).get("type") or "string"}
                                   for p in (op.get("parameters") or [])
                                   if p.get("in") in ("query", "path")]})
    return sorted(ops, key=lambda o: o["path"])


def add_dynamic_tool(mcp, op: dict, annotations) -> bool:
    """Expose one GET operation as an MCP tool. Non-GET refused (fail-closed)."""
    if op.get("method", "get") != "get":
        return False
    template = op["path"]

    async def tool(path_params_json: str = "{}", query_json: str = "{}") -> dict:
        try:
            path_params = json.loads(path_params_json) if path_params_json else {}
            query = json.loads(query_json) if query_json else {}
        except json.JSONDecodeError as exc:
            raise ValueError(f"path_params_json/query_json must be JSON: {exc}") from exc
        if not isinstance(path_params, dict) or not isinstance(query, dict):
            raise ValueError("path_params_json and query_json must be JSON objects")
        filled = template
        for key, value in path_params.items():
            filled = filled.replace("{" + key + "}", urllib.parse.quote(str(value), safe=""))
        if "{" in filled:
            raise ValueError(f"missing path parameters for {template}")
        return api_get(filled, query)

    tool.__name__ = op["name"]
    tool.__doc__ = f"{op.get('summary', 'GET ' + template)} (read-only GET {template}; params {op.get('params')})"
    try:
        mcp.tool(name=op["name"], description=tool.__doc__, annotations=annotations)(tool)
        return True
    except Exception:  # noqa: BLE001
        return False


def register(mcp) -> dict:
    """Static read tools + one MCP tool per GET operation (swagger, else XML doc)."""
    from mcp.types import ToolAnnotations

    ro = ToolAnnotations(readOnlyHint=True, openWorldHint=True)

    @mcp.tool(annotations=ro)
    def selectline_probe() -> dict:
        """Connectivity report: API root, auth, tenants, route count, share listing."""
        return share_probe()

    @mcp.tool(annotations=ro)
    def selectline_api_help() -> dict:
        """Catalog of read-only GET operations (swagger, else the API XML doc)."""
        return api_help()

    @mcp.tool(annotations=ro)
    def selectline_api_get(path: str, query_json: str = "{}") -> dict:
        """Read-only GET on the mobile API, e.g. '/api/Accounting/Accounts'."""
        try:
            query = json.loads(query_json) if query_json else {}
        except json.JSONDecodeError as exc:
            raise ValueError(f"query_json is not valid JSON: {exc}") from exc
        if not isinstance(query, dict):
            raise ValueError("query_json must be a JSON object")
        return api_get(path, query)

    @mcp.tool(annotations=ro)
    def selectline_session() -> dict:
        """Current session info (GET SessionInformation; 204 = no tenant selected)."""
        return tenants()

    @mcp.tool(annotations=ro)
    def selectline_tenants() -> dict:
        """List tenants from tenant routes. Tenant switching is blocked - read-only."""
        return tenant_list()

    @mcp.tool(annotations=ro)
    def selectline_routes() -> dict:
        """List GET operations available on the mobile API."""
        ops = routes_from_share()
        return {"ok": bool(ops), "source": _share_path(ROUTES_XML), "get_count": len(ops),
                "get_operations": ops}

    @mcp.tool(annotations=ro)
    def selectline_share_list(path: str = "", limit: int = MAX_ITEMS) -> dict:
        r"""List a directory on \\dc01\selectline$ (read-only)."""
        return share_list(path, limit)

    @mcp.tool(annotations=ro)
    def selectline_share_read_text(path: str, max_bytes: int = MAX_TEXT) -> dict:
        r"""Read a text file from \\dc01\selectline$ (read-only)."""
        return share_read_text(path, max_bytes)

    ops = swagger_get_operations(fetch_swagger())
    source = "swagger"
    if not ops:
        ops, source = routes_from_share(), "xml-doc"
    kept = []
    for op in ops[:MAX_TOOLS]:
        if add_dynamic_tool(mcp, op, ro):
            kept.append(op["name"])
    return {"source": source,
            "static": ["selectline_probe", "selectline_api_help", "selectline_api_get",
                       "selectline_session", "selectline_tenants", "selectline_routes",
                       "selectline_share_list", "selectline_share_read_text"],
            "dynamic_kept": kept}


def main() -> None:
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument("--selftest", action="store_true", help="print a probe report, do not start MCP")
    args = ap.parse_args()

    _load_secrets_file()
    logging.basicConfig(level=os.environ.get("SL_MCP_LOG", "INFO"), stream=sys.stderr)
    log = logging.getLogger("selectline_mcp")

    if args.selftest:
        print(json.dumps(share_probe(), indent=2, ensure_ascii=False)[:4000])
        return

    from mcp.server.fastmcp import FastMCP

    mcp = FastMCP(
        "selectline",
        instructions=(
            "SelectLine ERP, READ-ONLY. Base https://dc01:39104, SessionId session auth. "
            "Tools are GET operations only; selectline_api_get is the generic read tool, "
            "selectline_routes lists them, selectline_session shows the session/tenant. "
            "selectline_share_list / selectline_share_read_text read \\dc01\\selectline$. "
            "Most data routes need an active tenant (424) - select it in the SelectLine "
            "client. Never write, post, delete, switch tenant, or change config."
        ),
    )
    report = register(mcp)
    log.info("selectline tools: %d static, %d dynamic (%s)",
             len(report["static"]), len(report["dynamic_kept"]), report["source"])
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
