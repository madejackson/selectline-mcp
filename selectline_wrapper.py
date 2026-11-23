"""Read-only MCP server for the SelectLine ERP (mobile API + file share).

Runs on nb03 (Windows): the Plurality container has no route to dc01, so this is
a LOCAL stdio MCP server in the Plurality client's mcp.json, like Outlook.

HARD RULE - READ ONLY. No writes, ever, in production.
  * HTTP: GET only, plus one allowlisted login POST (session handshake). Every
    other method is refused BEFORE the request is built.
  * Tenant selection (PUT /api/SessionManagement/SessionInformation) is NOT
    exposed - it is a session mutation. GETs that need a tenant report 424.
  * File share: listing/reading only; paths normalized, must stay in the share.
  * Tool registration is fail-closed: swagger GETs become tools; non-GET is
    dropped. No swagger (auth unavailable) -> only the static read tools.

Auth, discovered from the API's own metadata + probes:
  base  https://dc01:39104            (the /slmobileApi prefix 401s everything)
  POST  /api/SessionManagement/LogIn  body {"credentialsDto":{"User","Password","AppKey"}}
  session id returned in the "SessionId" header (WWW-Authenticate: SessionId)
  402 AppKeyInvalid -> SL_APP_KEY is not licensed for this user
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
TLS_VERIFY = os.environ.get("SL_TLS_VERIFY", "0") == "1"
TIMEOUT = float(os.environ.get("SL_TIMEOUT", "30"))
SWAGGER_TIMEOUT = float(os.environ.get("SL_SWAGGER_TIMEOUT", "8"))
MAX_BODY = int(os.environ.get("SL_MAX_BODY", "200000"))
MAX_ITEMS = int(os.environ.get("SL_MAX_ITEMS", "200"))
MAX_TEXT = int(os.environ.get("SL_MAX_TEXT", "20000"))
LOGIN_PATH = os.environ.get("SL_LOGIN_PATH", "/api/SessionManagement/LogIn")
AUTH_PATHS = {LOGIN_PATH}
SESSION_HEADER = os.environ.get("SL_SESSION_HEADER", "SessionId")
APP_KEY = os.environ.get("SL_APP_KEY", "Api")

USER = os.environ.get("SL_USER", "")
PASSWORD = os.environ.get("SL_PASSWORD", "")

SWAGGER_PATHS = (
    "/swagger/v1/swagger.json",
    "/swagger.json",
    "/api/swagger.json",
    "/help/swagger.json",
    "/openapi.json",
    "/api-docs",
)


def _load_secrets_file() -> None:
    """Fill SL_USER / SL_PASSWORD / SL_APP_KEY from secrets.env beside this script."""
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
        elif key == "SL_APP_KEY" and APP_KEY == "Api":
            APP_KEY = value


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
    """Issue a request. GET only, plus the login allowlist. Fail-closed."""
    method = method.upper()
    clean = path if path.startswith("/") else "/" + path
    if method != "GET" and clean not in AUTH_PATHS:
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
            out = {"status": resp.status,
                   "body": raw[:MAX_BODY].decode("utf-8", "replace"),
                   "truncated": len(raw) > MAX_BODY}
            sid = resp.headers.get(SESSION_HEADER)
            if sid:
                out["session_id"] = sid
            return out
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            detail = exc.read(4000).decode("utf-8", "replace")
        except Exception:  # noqa: BLE001
            pass
        return {"status": exc.code, "body": detail, "error": True}
    except Exception as exc:  # noqa: BLE001
        return {"status": 0, "body": "", "error": True, "error_text": f"{type(exc).__name__}: {exc}"}


def login(force: bool = False) -> dict:
    """Session handshake. The login POST is the only non-GET traffic ever sent."""
    global _session_id
    if _session_id and not force:
        return {"ok": True, "mode": "session", "cached": True}
    if not USER:
        return {"ok": False, "why": "no credentials configured (SL_USER / secrets.env)"}
    res = http("POST", LOGIN_PATH,
               body={"credentialsDto": {"User": USER, "Password": PASSWORD, "AppKey": APP_KEY}})
    sid = res.get("session_id")
    if not sid:
        try:
            data = json.loads(res.get("body", ""))
            if isinstance(data, dict):
                for key in ("SessionId", "PublicSessionId", "sessionId", "Token"):
                    if data.get(key):
                        sid = str(data[key])
                        break
        except json.JSONDecodeError:
            pass
    if res.get("status") == 200 and sid:
        _session_id = sid
        return {"ok": True, "mode": "session", "app_key": APP_KEY, "login_status": 200}
    out = {"ok": False, "app_key": APP_KEY, "login_status": res.get("status"),
           "login_body": (res.get("body") or "")[:500]}
    if res.get("status") == 402:
        out["hint"] = ("402 AppKeyInvalid: SL_APP_KEY is not licensed for this user. "
                       "Set SL_APP_KEY in secrets.env to a licensed application key "
                       "(ApplicationKeyDto: Api, ApiBackend, Mobile, Erp, ...).")
    elif res.get("status") == 400:
        out["hint"] = "400: body did not bind - shape must be {credentialsDto:{User,Password,AppKey}}"
    return out


# ---------------------------------------------------------------- API tools


def fetch_swagger() -> dict | None:
    for candidate in SWAGGER_PATHS:
        res = http("GET", candidate, timeout=SWAGGER_TIMEOUT)
        if res.get("status") == 401:
            login(force=True)
            res = http("GET", candidate, timeout=SWAGGER_TIMEOUT)
        if res.get("status") == 200 and res["body"].lstrip().startswith("{"):
            try:
                return json.loads(res["body"])
            except json.JSONDecodeError:
                continue
    return None


def api_help() -> dict:
    """Swagger document: title, version, read-only (GET) operations."""
    doc = fetch_swagger()
    if doc is None:
        return {"ok": False, "why": "swagger not readable (auth failed - see selectline_probe)",
                "tried": list(SWAGGER_PATHS), "auth": login()}
    gets = []
    for path, item in (doc.get("paths") or {}).items():
        for method, op in (item or {}).items():
            if method.lower() == "get":
                gets.append({"path": path, "operationId": op.get("operationId", "")})
    return {"ok": True, "title": (doc.get("info") or {}).get("title", ""),
            "version": (doc.get("info") or {}).get("version", ""),
            "get_operations": sorted(gets, key=lambda g: g["path"]),
            "get_count": len(gets)}


def api_get(path: str, query: dict | None = None) -> dict:
    """Generic read-only GET, with lazy login on 401."""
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
        res["hint"] = ("424: active tenant required. This tool is read-only and will not "
                       "call PUT /api/SessionManagement/SessionInformation; select the "
                       "tenant in the SelectLine client first, then retry.")
    return res


def tenants() -> dict:
    """GET /api/SessionManagement/SessionInformation -> tenants + session info."""
    return api_get("/api/SessionManagement/SessionInformation")


# ------------------------------------------------------------- share tools


def _share_path(path: str) -> str:
    r"""Resolve a share-relative path, refusing anything outside the share.

    Windows semantics (ntpath) on purpose: this server runs on nb03, and the
    guard must not depend on the interpreter's host separators.
    A leading separator means rooted/UNC - refused, so another host cannot be
    silently mapped into this share.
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
    entries = []
    truncated = False
    with os.scandir(target) as it:
        for entry in it:
            try:
                st = entry.stat()
                size, mtime = st.st_size, st.st_mtime
            except OSError:
                size, mtime = None, None
            entries.append({"name": entry.name, "is_dir": entry.is_dir(),
                            "size": size, "modified": mtime})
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


def share_probe() -> dict:
    """Connectivity report: API root, auth, swagger, tenants, share. No writes."""
    out: dict = {"api_base": BASE, "share": SHARE, "app_key": APP_KEY}
    out["root"] = http("GET", "/")
    out["auth"] = login(force=True)
    out["swagger"] = api_help()
    if out["auth"].get("ok"):
        t = tenants()
        data = t.get("json") if "json" in t else t.get("body", "")
        out["tenants"] = {"status": t.get("status"), "data": str(data)[:1500]}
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
    return f"sl_{slug}"[:60]


def swagger_get_operations(doc: dict) -> list[dict]:
    """Every GET operation in the swagger document, with its parameters."""
    ops = []
    for path, item in (doc.get("paths") or {}).items():
        for method, op in (item or {}).items():
            if method.lower() != "get":
                continue
            params = []
            for p in (op.get("parameters") or []):
                if p.get("in") in ("query", "path"):
                    params.append({"name": p.get("name", ""), "in": p.get("in"),
                                   "required": bool(p.get("required")),
                                   "type": (p.get("schema") or {}).get("type") or p.get("type", "string")})
            ops.append({"path": path, "method": "get",
                        "name": _safe_name(op.get("operationId", ""), path),
                        "summary": op.get("summary") or op.get("description") or f"GET {path}",
                        "params": params})
    return sorted(ops, key=lambda o: o["path"])


def add_dynamic_tool(mcp, op: dict, annotations) -> bool:
    """Expose one swagger GET as an MCP tool. Non-GET is refused (fail-closed)."""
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
    tool.__doc__ = f"{op['summary']} (read-only GET {op['path']}; parameters: {op['params']})"
    try:
        mcp.tool(name=op["name"], description=tool.__doc__, annotations=annotations)(tool)
        return True
    except Exception:  # noqa: BLE001
        return False


def register(mcp) -> dict:
    """Register static read tools, then one MCP tool per swagger GET."""
    from mcp.types import ToolAnnotations

    ro = ToolAnnotations(readOnlyHint=True, openWorldHint=True)

    @mcp.tool(annotations=ro)
    def selectline_probe() -> dict:
        """Connectivity report: API root, auth, swagger, tenants, share listing."""
        return share_probe()

    @mcp.tool(annotations=ro)
    def selectline_api_help() -> dict:
        """Swagger summary: title, version, every GET operation."""
        return api_help()

    @mcp.tool(annotations=ro)
    def selectline_api_get(path: str, query_json: str = "{}") -> dict:
        """Read-only GET on the mobile API, e.g. '/api/SessionManagement/SessionInformation'."""
        try:
            query = json.loads(query_json) if query_json else {}
        except json.JSONDecodeError as exc:
            raise ValueError(f"query_json is not valid JSON: {exc}") from exc
        if not isinstance(query, dict):
            raise ValueError("query_json must be a JSON object")
        return api_get(path, query)

    @mcp.tool(annotations=ro)
    def selectline_tenants() -> dict:
        """List tenants (GET SessionInformation). Tenant switching is not exposed - read-only."""
        return tenants()

    @mcp.tool(annotations=ro)
    def selectline_share_list(path: str = "", limit: int = MAX_ITEMS) -> dict:
        """List a directory on \\\\dc01\\selectline$ (read-only)."""
        return share_list(path, limit)

    @mcp.tool(annotations=ro)
    def selectline_share_read_text(path: str, max_bytes: int = MAX_TEXT) -> dict:
        """Read a text file from \\\\dc01\\selectline$ (read-only)."""
        return share_read_text(path, max_bytes)

    kept: list[str] = []
    dropped: list[str] = []
    doc = fetch_swagger()
    if doc:
        for op in swagger_get_operations(doc)[:80]:
            if add_dynamic_tool(mcp, op, ro):
                kept.append(op["name"])
            else:
                dropped.append(op["name"])
    return {"static": ["selectline_probe", "selectline_api_help", "selectline_api_get",
                       "selectline_tenants", "selectline_share_list", "selectline_share_read_text"],
            "dynamic_kept": kept, "dynamic_dropped": dropped}


def main() -> None:
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument("--selftest", action="store_true", help="print a probe report, do not start MCP")
    args = ap.parse_args()

    _load_secrets_file()
    logging.basicConfig(level=os.environ.get("SL_MCP_LOG", "INFO"), stream=sys.stderr)
    log = logging.getLogger("selectline_mcp")

    if args.selftest:
        report = share_probe()
        swagger = report.get("swagger") or {}
        print(json.dumps({
            "api_base": report["api_base"], "app_key": report["app_key"],
            "root_status": (report.get("root") or {}).get("status"),
            "auth": report.get("auth"),
            "swagger_ok": swagger.get("ok"), "swagger_title": swagger.get("title"),
            "get_count": swagger.get("get_count"),
            "first_gets": [g["path"] for g in (swagger.get("get_operations") or [])[:25]],
            "tenants": report.get("tenants"), "share": report.get("share"),
        }, indent=2, ensure_ascii=False))
        return

    from mcp.server.fastmcp import FastMCP

    mcp = FastMCP(
        "selectline",
        instructions=(
            "SelectLine ERP, READ-ONLY. API base https://dc01:39104, session auth "
            "(SessionId header); swagger-derived tools cover GET operations only. "
            "selectline_api_get is the generic read tool, selectline_tenants lists tenants. "
            "selectline_share_list / selectline_share_read_text read \\\\dc01\\selectline$. "
            "Never write, post, delete, select tenants, or change configuration - production data."
        ),
    )
    report = register(mcp)
    log.info("selectline tools: %d dynamic (kept), %d dropped, %d static",
             len(report["dynamic_kept"]), len(report["dynamic_dropped"]), len(report["static"]))
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
