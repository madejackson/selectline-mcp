"""Probe #25: read API backend config + XML docs + client DLL strings.

att_6: running API = \\dc01\selectline$\SL\Server\Backend (SelectLine.Server.Core.dll
+ SelectLine.Server.Core.xml 357KB docs; Api\httpenv.json). Client DLL:
SelectLine.Mobile.Api.Client.dll - its strings show exactly which headers the
official client sends on data routes. registry empty on nb03; tenant DB names
live in SERVER.INI at the share root.

1) httpenv.json + SERVER.INI mandant lines (SL_MASERA/TK/year names)
2) XML docs: SessionManagementController / SignIn / SessionInformation / tenant DTOs
3) DLL strings: header-ish names (Tenant/Year/Mandant/Jahr/LoginId/SessionId/X-*)
4) login + GET Accounts with every discovered header combo
"""
from __future__ import annotations

import json
import os
import re
import ssl
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET

SHARE = r"\\dc01\selectline$"
BACKEND = os.path.join(SHARE, "SL", "Server", "Backend")
XML_PATH = os.path.join(BACKEND, "SelectLine.Server.Core.xml")
CORE_DLL = os.path.join(BACKEND, "SelectLine.Server.Core.dll")
CLIENT_DLL = os.path.join(BACKEND, "SelectLine.Mobile.Api.Client.dll")
HTTPENV = os.path.join(BACKEND, "Api", "httpenv.json")
SERVER_INI = os.path.join(SHARE, "SERVER.INI")

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()


def call(method: str, path: str, body: dict | None = None, hdrs: dict | None = None,
         sid: str = "") -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    h.update(hdrs or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=20, context=CTX) as r:
            return {"status": r.status, "body": r.read(4000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def read_text(path: str, limit: int = 4000) -> str:
    try:
        return open(path, "r", encoding="utf-8", errors="replace").read()[:limit]
    except OSError as exc:
        return f"<{type(exc).__name__}: {exc}>"


def xml_docs() -> None:
    if not os.path.exists(XML_PATH):
        print("XML missing")
        return
    root = ET.parse(XML_PATH).getroot()
    names = [m.get("name") or "" for m in root.findall("member")]
    print(f"xml members={len(names)}")
    pat = re.compile(r"SessionManagement|SessionInformation|SignIn|TenantDatabaseName|LoginId", re.I)
    hits = [n for n in names if pat.search(n)]
    print(f"session-ish members={len(hits)}")
    for n in hits[:30]:
        mem = next(m for m in root.findall("member") if (m.get("name") or "") == n)
        lines = " ".join(p.text.strip() for p in mem.findall("summary") if p.text)[:180]
        print(f"  {n.split(':')[-1][:110]} :: {lines}")


def dll_strings(path: str, label: str) -> list[str]:
    if not os.path.exists(path):
        print(f"{label} missing")
        return []
    raw = open(path, "rb").read()
    strs = {s.decode("utf-8", "replace") for s in re.findall(rb"[ -~]{4,120}", raw)}
    pats = ("TenantDatabaseName", "YearDatabaseName", "LoginId", "SessionId",
            "Authorization", "Mandant", "MissingAuthentication", "ApplicationKey")
    out: list[str] = []
    for pat in pats:
        hits = sorted(s for s in strs if pat.lower() in s.lower())[:12]
        print(f"{label} {pat}: {hits}")
        out.extend(hits)
    hdr = sorted(s for s in strs if re.match(r"^(X-|[A-Z][a-z]+Id$|.*Header)", s))[:20]
    print(f"{label} header-ish: {hdr}")
    return out


def main() -> None:
    print("httpenv.json:", read_text(HTTPENV, 500))
    ini = read_text(SERVER_INI, 200000)
    mandant = [ln for ln in ini.splitlines()
               if re.search(r"MASERA|SL_M|TK|MANDANT|20\d\d|SQL|SERVER", ln, re.I)][:40]
    print("SERVER.INI hits:", " | ".join(mandant)[:1400])

    xml_docs()
    strings = dll_strings(CLIENT_DLL, "client") + dll_strings(CORE_DLL, "core")

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid = d["SessionId"]
    print(f"login sid={sid[:12]}")

    header_keys = [s for s in strings if 3 < len(s) < 40 and re.match(r"^[A-Za-z][A-Za-z0-9_-]*$", s)
                   and any(k in s for k in ("Tenant", "Year", "Mandant", "Login", "Jahr", "X-"))]
    seen: set[tuple] = set()
    for key in header_keys[:12]:
        for val in ("SL_MASERA", "SL_MASERA2026", "2026"):
            combo = (key, val)
            if combo in seen:
                continue
            seen.add(combo)
            r = call("GET", "/api/Accounting/Accounts", hdrs={key: val}, sid=sid)
            if r["status"] != 401:
                print(f"hdr {key}={val} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
    call("POST", "/api/SessionManagement/SignOut", sid=sid)
    print("done")


if __name__ == "__main__":
    main()
