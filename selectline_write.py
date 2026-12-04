"""SelectLine MobileApi WRITE server (journal create/update/attach) - nb03 only.

Companion to selectline_wrapper.py (which is GET-only). Exposes the write verbs
SelectLine's MobileApi exposes for journals, behind an explicit confirm flag.

Transport facts (probed against API25.2.2 Build1341813 on dc01):
  POST /Login {username,password,AppKey} -> {"AccessToken","TokenType":"LoginId"}
  header:  Authorization: LoginId <AccessToken>
  POST /Documents/{documentKey}/Journals?journalMod=<json>   create
  PUT  /Journals/{journalIdentifier}/Journals?journal=<json> update
  POST /Journals/{journalIdentifier}/Attachments?attachmentInfo=<json>
  GET  /Documents/{documentKey}/Journals                     list
documentKey = KindFlag + Number (e.g. R110020, FAU563, UL001).
journalMod fields (catalog example): CategoryId, ContactKindIdentifier, Cycle,
Date, IsPrivateContact, Label, StatusId, Text.

Every mutating tool requires confirm=true. Nothing is executed without it.
"""
from __future__ import annotations

import json
import os
import ssl
import urllib.error
import urllib.parse
import urllib.request

from mcp.server.fastmcp import FastMCP
from mcp.server.fastmcp import ToolAnnotations

BASE = os.environ.get("SL_API_BASE", "https://dc01/slmobileApi")
CTX = ssl._create_unverified_context()
ALLOWED_FIELDS = {
    "CategoryId", "ContactKindIdentifier", "Cycle", "Date", "IsPrivateContact",
    "Label", "StatusId", "Text",
}


def _secrets() -> dict:
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "secrets.env")
    out = {}
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


_token: str | None = None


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


def _call(method: str, path: str, query: dict | None = None, confirm: bool = False) -> dict:
    if method != "GET" and not confirm:
        raise ValueError(f"{method} {path} is a WRITE: pass confirm=true to execute it")
    url = BASE + path
    if query:
        url += "?" + urllib.parse.urlencode(query)
    req = urllib.request.Request(url, data=b"{}" if method == "POST" else None,
                                 method=method,
                                 headers={"Content-Type": "application/json",
                                          "Authorization": f"LoginId {_login()}"})
    try:
        with urllib.request.urlopen(req, timeout=40, context=CTX) as r:
            raw = r.read().decode("utf-8", "replace")
            return {"status": r.status, "body": _try_json(raw)}
    except urllib.error.HTTPError as exc:
        raw = exc.read().decode("utf-8", "replace")
        return {"status": exc.code, "body": _try_json(raw)}


def _try_json(raw: str):
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return raw[:400]


def _clean(fields_json: str) -> dict:
    try:
        fields = json.loads(fields_json)
    except json.JSONDecodeError as exc:
        raise ValueError(f"fields_json must be a JSON object: {exc}") from exc
    if not isinstance(fields, dict):
        raise ValueError("fields_json must be a JSON object")
    bad = [k for k in fields if k not in ALLOWED_FIELDS]
    if bad:
        raise ValueError(f"unsupported journal field(s) {bad}; allowed: {sorted(ALLOWED_FIELDS)}")
    if not fields:
        raise ValueError("fields_json must contain at least one field")
    return fields


mcp = FastMCP("selectline-write")
WO = ToolAnnotations(readOnlyHint=False, openWorldHint=True, idempotentHint=False)
RO = ToolAnnotations(readOnlyHint=True, openWorldHint=True)


@mcp.tool(annotations=RO)
def sl_journal_list(document_key: str) -> dict:
    """List journals of a document (read-only). document_key = KindFlag+Number, e.g. R110020."""
    return _call("GET", f"/Documents/{urllib.parse.quote(document_key)}/Journals")


@mcp.tool(annotations=WO)
def sl_journal_create(document_key: str, fields_json: str, confirm: bool = False) -> dict:
    """Create a journal on a document.

    fields_json: JSON object, keys from CategoryId, ContactKindIdentifier, Cycle,
    Date, IsPrivateContact, Label, StatusId, Text (e.g. {"Text":"call","StatusId":1}).
    Requires confirm=true; without it nothing is written.
    """
    fields = _clean(fields_json)
    return _call("POST", f"/Documents/{urllib.parse.quote(document_key)}/Journals",
                 {"journalMod": json.dumps(fields)}, confirm)


@mcp.tool(annotations=WO)
def sl_journal_update(journal_identifier: str, fields_json: str, confirm: bool = False) -> dict:
    """Update an existing journal (GUID identifier from sl_journal_list). Requires confirm=true."""
    fields = _clean(fields_json)
    return _call("PUT", f"/Journals/{urllib.parse.quote(journal_identifier)}/Journals",
                 {"journal": json.dumps(fields)}, confirm)


@mcp.tool(annotations=WO)
def sl_journal_attach(journal_identifier: str, attachment_info_json: str, confirm: bool = False) -> dict:
    """Attach a file to a journal. attachment_info_json describes the attachment
    (name/content base64 per the MobileApi attachment model). Requires confirm=true."""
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
