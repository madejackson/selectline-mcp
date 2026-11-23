"""Read-only MCP server for the SelectLine ERP (mobile API + file share).

Runs on nb03 (Windows), because the Plurality container has no route to dc01.
Registered as a LOCAL stdio MCP server in the Plurality client's mcp.json,
exactly like the Outlook bridge.

HARD RULE - READ ONLY. No writes, ever, in production.
  * HTTP: only GET is permitted. The single exception is the auth handshake
    (login), which obtains a session token and touches no ERP data.
    Every other method is refused BEFORE the request is built.
  * File share \\\\dc01\\selectline$: listing and reading only. No create,
    write, rename, delete, move. Paths are normalised and must stay
    under the configured share root.
  * Tool registration is fail-closed: a swagger operation is exposed only when
    its method is GET. A non-GET operation is dropped, never exposed. If the
    swagger document cannot be read, the dynamic tools are absent and only the
    generic read tools remain.

Usage on Windows:
    python selectline_wrapper.py              # stdio, for the Plurality client
    python selectline_wrapper.py --selftest   # no MCP; prints a probe report
"""
from __future__ import annotations

import base64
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

BASE = os.environ.get("SL_API_BASE", "https://dc01:39104/slmobileApi").rstrip("/")
SHARE = os.environ.get("SL_SHARE", r"\\dc01\selectline$")
TLS_VERIFY = os.environ.get("SL_TLS_VERIFY", "0") == "1"
TIMEOUT = float(os.environ.get("SL_TIMEOUT", "30"))
SWAGGER_TIMEOUT = float(os.environ.get("SL_SWAGGER_TIMEOUT", "8"))
MAX_BODY = int(os.environ.get("SL_MAX_BODY", "200000"))
MAX_ITEMS = int(os.environ.get("SL_MAX_ITEMS", "200"))
MAX_TEXT = int(os.environ.get("SL_MAX_TEXT", "20000"))
LOGIN_PATH = os.environ.get("SL_LOGIN_PATH", "/api/auth/login")
AUTH_PATHS = {
    p.strip()
    for p in os.environ.get("SL_AUTH_PATHS", LOGIN_PATH).split(",")
    if p.strip()
}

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
    """Fill SL_USER / SL_PASSWORD from secrets.env next to this script.

    Environment wins; the file is the fallback so the mcp.json entry stays
    free of the password. Keep the file ACL-restricted to the current user.
    """
    global USER, PASSWORD
    if USER and PASSWORD:
        return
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


def _ssl_context() -> ssl.SSLContext:
    ctx = ssl.create_default_context()
    if not TLS_VERIFY:
        # Domain-controller certificate is not in this box's trust store.
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
    return ctx


_token: str | None = None


def _headers() -> dict[str, str]:
    headers = {"Accept": "application/json", "Content-Type": "application/json"}
    if _token:
        headers["Authorization"] = f"Bearer {_token}"
    elif USER:
        blob = base64.b64encode(f"{USER}:{PASSWORD}".encode()).decode()
        headers["Authorization"] = f"Basic {blob}"
    return headers


def http(method: str, path: str, query: dict | None = None, body: dict | None = None, timeout: float | None = None) -> dict:
    """Issue a request. GET only, plus the auth allowlist. Fail-closed."""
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
            return {
                "status": resp.status,
                "body": raw[:MAX_BODY].decode("utf-8", "replace"),
                "truncated": len(raw) > MAX_BODY,
            }
    except urllib.error.HTTPError as exc:
        return {"status": exc.code, "body": exc.read(4000).decode("utf-8", "replace"), "error": True}
    except Exception as exc:  # noqa: BLE001
        return {"status": 0, "body": "", "error": True, "error_text": f"{type(exc).__name__}: {exc}"}


def login() -> dict:
    """Obtain a session token. Falls back to HTTP Basic if no token endpoint."""
    global _token
    _token = None
    if not USER:
        return {"ok": False, "why": "no credentials configured (SL_USER / secrets.env)"}
    res = http("POST", LOGIN_PATH, body={"user": USER, "password": PASSWORD})
    token = ""
    if res.get("status") in (200, 201):
        try:
            data = json.loads(res["body"])
            for key in ("token", "Token", "accessToken", "access_token", "jwt", "sessionToken"):
                if isinstance(data, dict) and data.get(key):
                    token = str(data[key])
                    break
        except json.JSONDecodeError:
            token = res["body"].strip() if len(res["body"].strip()) < 2048 else ""
    if token:
        _token = token
        return {"ok": True, "mode": "token", "login_status": res["status"]}
    ping = http("GET", "/")
    return {
        "ok": ping.get("status") == 200,
        "mode": "basic",
        "login_status": res.get("status"),
        "login_body": (res.get("body") or "")[:600],
        "root_status": ping.get("status"),
    }


# ---------------------------------------------------------------- API tools


def fetch_swagger() -> dict | None:
    for candidate in SWAGGER_PATHS:
        res = http("GET", candidate, timeout=SWAGGER_TIMEOUT)
        if res.get("status") == 200 and res["body"].lstrip().startswith("{"):
            try:
                return json.loads(res["body"])
            except json.JSONDecodeError:
                continue
    return None


def api_help() -> dict:
    """Swagger document: title, version and the list of read-only (GET) operations."""
    doc = fetch_swagger()
    if doc is None:
        return {
            "ok": False,
            "why": "no swagger JSON found; the /help page is the UI, not the document",
            "tried": list(SWAGGER_PATHS),
        }
    gets = []
    for path, item in (doc.get("paths") or {}).items():
        for method, op in (item or {}).items():
            if method.lower() == "get":
                gets.append({"path": path, "operationId": op.get("operationId", "")})
    return {
        "ok": True,
        "title": (doc.get("info") or {}).get("title", ""),
        "version": (doc.get("info") or {}).get("version", ""),
        "get_operations": sorted(gets, key=lambda g: g["path"]),
        "get_count": len(gets),
    }


def api_get(path: str, query: dict | None = None) -> dict:
    """Generic read-only GET against the mobile API."""
    res = http("GET", path, query=query)
    body = res.get("body", "")
    try:
        res["json"] = json.loads(body)
        res.pop("body", None)
    except json.JSONDecodeError:
        pass
    return res


# ------------------------------------------------------------- share tools


def _share_path(path: str) -> str:
    """Resolve a share-relative path, refusing anything outside the share.

    Windows semantics (ntpath) on purpose: this server runs on nb03, and the
    guard must not depend on the interpreter's host separators.
    A leading separator means rooted/UNC (\\server\share, \Windows) - refused,
    so another host cannot be silently mapped into this share.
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
            entries.append(
                {"name": entry.name, "is_dir": entry.is_dir(), "size": size, "modified": mtime}
            )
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
    return {
        "path": target,
        "text": raw[:max_bytes].decode("utf-8-sig", "replace"),
        "truncated": len(raw) > max_bytes,
    }


def share_probe() -> dict:
    """Connectivity report: API, auth, swagger, share. No writes."""
    out = {"api_base": BASE, "share": SHARE}
    out["root"] = http("GET", "/")
    out["auth"] = login()
    out["swagger"] = api_help()
    try:
        listing = share_list("")
        out["share"] = {
            "ok": True,
            "count": listing["count"],
            "names": [e["name"] for e in listing["entries"][:40]],
        }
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
                    params.append(
                        {
                            "name": p.get("name", ""),
                            "in": p.get("in"),
                            "required": bool(p.get("required")),
                            "type": (p.get("schema") or {}).get("type") or p.get("type", "string"),
                        }
                    )
            ops.append(
                {
                    "path": path,
                    "method": "get",
                    "name": _safe_name(op.get("operationId", ""), path),
                    "summary": op.get("summary") or op.get("description") or f"GET {path}",
                    "params": params,
                }
            )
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
        """Connectivity report: API root, auth, swagger, share listing."""
        return share_probe()

    @mcp.tool(annotations=ro)
    def selectline_api_help() -> dict:
        """Swagger summary: title, version, every GET operation."""
        return api_help()

    @mcp.tool(annotations=ro)
    def selectline_api_get(path: str, query_json: str = "{}") -> dict:
        """Read-only GET on the mobile API. path e.g. '/api/kunden'. query_json is an object."""
        try:
            query = json.loads(query_json) if query_json else {}
        except json.JSONDecodeError as exc:
            raise ValueError(f"query_json is not valid JSON: {exc}") from exc
        if not isinstance(query, dict):
            raise ValueError("query_json must be a JSON object")
        return api_get(path, query)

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
    return {
        "static": [
            "selectline_probe",
            "selectline_api_help",
            "selectline_api_get",
            "selectline_share_list",
            "selectline_share_read_text",
        ],
        "dynamic_kept": kept,
        "dynamic_dropped": dropped,
    }


def main() -> None:
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument("--selftest", action="store_true", help="print a probe report, do not start MCP")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8081)
    ap.add_argument("--sse", action="store_true")
    args = ap.parse_args()

    _load_secrets_file()
    # stdio servers must never write to stdout - that is the JSON-RPC stream.
    logging.basicConfig(level=os.environ.get("SL_MCP_LOG", "INFO"), stream=sys.stderr)
    log = logging.getLogger("selectline_mcp")

    if args.selftest:
        report = share_probe()
        swagger = report.get("swagger") or {}
        print(
            json.dumps(
                {
                    "root_status": (report.get("root") or {}).get("status"),
                    "auth": report.get("auth"),
                    "swagger_ok": swagger.get("ok"),
                    "swagger_title": swagger.get("title"),
                    "get_count": swagger.get("get_count"),
                    "first_gets": [g["path"] for g in (swagger.get("get_operations") or [])[:25]],
                    "share": report.get("share"),
                },
                indent=2,
                ensure_ascii=False,
            )
        )
        return

    from mcp.server.fastmcp import FastMCP

    mcp = FastMCP(
        "selectline",
        instructions=(
            "SelectLine ERP, READ-ONLY. Tools are generated from the mobile API swagger "
            "and only cover GET operations. selectline_api_get is the generic read tool. "
            "selectline_share_list / selectline_share_read_text read \\\\dc01\\selectline$. "
            "Never write, post, delete, or change configuration - production data."
        ),
    )
    report = register(mcp)
    log.info(
        "selectline tools: %d dynamic (kept), %d dropped, %d static",
        len(report["dynamic_kept"]),
        len(report["dynamic_dropped"]),
        len(report["static"]),
    )

    if args.sse:
        mcp.settings.host = args.host
        mcp.settings.port = args.port
        mcp.run(transport="sse")
    else:
        mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
