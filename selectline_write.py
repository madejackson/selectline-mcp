r"""SelectLine MobileApi WRITE server (journal create/update/attach) - nb03 only.

Companion to selectline_wrapper.py (GET-only) and selectline_com.py (XFakt COM).
Probed against API25.2.2 Build1341813 on dc01:
  POST /Login {username,password,AppKey} -> {"AccessToken","TokenType":"LoginId"}
  header  Authorization: LoginId <AccessToken>
  GET  /Documents/{documentKey}/Journals                     200 (list)
  POST /Documents/{documentKey}/Journals?journalMod=<json>   create
  PUT  /Journals/{journalIdentifier}/Journals?journal=<json> update
  POST /Journals/{journalIdentifier}/Attachments             attach file
documentKey = KindFlag + Number (documents only: R110020, FAU563, UL001).
The MobileApi has NO address/CRM endpoints, so journals on addresses go
through selectline_com.py, not this server.

journalMod fields: CategoryId, ContactKindIdentifier, Cycle, Date,
IsPrivateContact, Label, StatusId, Text.

Every mutating tool requires confirm=true; without it nothing is sent.
"""
from __future__ import annotations

import json
import os
import ssl
import urllib.error
import urllib.parse
import urllib.request

from mcp.server.fastmcp import FastMCP
from mcp.types import ToolAnnotations

BASE = os.environ.get("SL_API_BASE", "https://dc01/slmobileApi")
CTX = ssl._create_unverified_context()
ALLOWED = {"CategoryId", "ContactKindIdentifier", "Cycle", "Date",
           "IsPrivateContact", "Label", "StatusId", "Text"}
_token = None


def _secrets() -> dict:
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "secrets.env")
    out = {}
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


def _login() -> str:
    global _token
    if _token:
        return _token
    s = _secrets()
    body = json.dumps({"username": s["SL_USER"], "password": s["SL_PASSWORD"],
                       "AppKey": s.get("SL_APP_KEY", "neo-API")}).encode()
    req = urllib.request.Request(BASE + "/Login", data=body,
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
        _token = json.loads(r.read())["AccessToken"]
    return _token


def _json(raw: str):
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return raw[:400]


def _call(method: str, path: str, query: dict | None = None,
          confirm: bool = False) -> dict:
    if method != "GET" and not confirm:
        raise ValueError(f"{method} {path} writes to SelectLine: pass confirm=true")
    url = BASE + path
    if query:
        url += "?" + urllib.parse.urlencode(query)
    req = urllib.request.Request(
        url, method=method, data=b"{}" if method == "POST" else None,
        headers={"Content-Type": "application/json",
                 "Authorization": f"LoginId {_login()}"})
    try:
        with urllib.request.urlopen(req, timeout=40, context=CTX) as r:
            return {"status": r.status, "body": _json(r.read().decode("utf-8", "replace"))}
    except urllib.error.HTTPError as exc:
        return {"status": exc.code, "body": _json(exc.read().decode("utf-8", "replace"))}


def _fields(fields_json: str) -> dict:
    try:
        fields = json.loads(fields_json)
    except json.JSONDecodeError as exc:
        raise ValueError(f"fields_json must be a JSON object: {exc}") from exc
    if not isinstance(fields, dict) or not fields:
        raise ValueError("fields_json must be a non-empty JSON object")
    bad = [k for k in fields if k not in ALLOWED]
    if bad:
        raise ValueError(f"unsupported field(s) {bad}; allowed {sorted(ALLOWED)}")
    return fields


mcp = FastMCP("selectline-write")
RO = ToolAnnotations(readOnlyHint=True, openWorldHint=True)
WO = ToolAnnotations(readOnlyHint=False, openWorldHint=True, idempotentHint=False)


@mcp.tool(annotations=RO)
def sl_whoami() -> dict:
    """Login check: API user and token length (read-only)."""
    s = _secrets()
    return {"user": s["SL_USER"], "token_len": len(_login())}


@mcp.tool(annotations=RO)
def sl_journal_list(document_key: str) -> dict:
    """Journals of a document (read-only). document_key = KindFlag+Number, e.g. R110020."""
    return _call("GET", f"/Documents/{urllib.parse.quote(document_key)}/Journals")


@mcp.tool(annotations=WO)
def sl_journal_create(document_key: str, fields_json: str, confirm: bool = False) -> dict:
    """Create a journal on a document.

    fields_json keys: CategoryId, ContactKindIdentifier, Cycle, Date,
    IsPrivateContact, Label, StatusId, Text. Example
    {"Text":"phone call, customer asked for quote","StatusId":1}.
    Requires confirm=true; without it nothing is written.
    """
    return _call("POST", f"/Documents/{urllib.parse.quote(document_key)}/Journals",
                 {"journalMod": json.dumps(_fields(fields_json))}, confirm)


@mcp.tool(annotations=WO)
def sl_journal_update(journal_identifier: str, fields_json: str,
                      confirm: bool = False) -> dict:
    """Update a journal by GUID identifier (from sl_journal_list). Requires confirm=true."""
    return _call("PUT", f"/Journals/{urllib.parse.quote(journal_identifier)}/Journals",
                 {"journal": json.dumps(_fields(fields_json))}, confirm)


@mcp.tool(annotations=WO)
def sl_journal_attach(journal_identifier: str, attachment_info_json: str,
                      confirm: bool = False) -> dict:
    """Attach a file to a journal. attachment_info_json follows the MobileApi
    attachment model (name + content). Requires confirm=true."""
    try:
        info = json.loads(attachment_info_json)
    except json.JSONDecodeError as exc:
        raise ValueError(f"attachment_info_json must be JSON: {exc}") from exc
    if not isinstance(info, dict):
        raise ValueError("attachment_info_json must be a JSON object")
    return _call("POST", f"/Journals/{urllib.parse.quote(journal_identifier)}/Attachments",
                 {"attachmentInfo": json.dumps(info)}, confirm)


if __name__ == "__main__":
    mcp.run()
