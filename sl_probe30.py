"""Probe #30: server logs (denial reasons) + LogIn DTO fields + licence-key login.

Facts: SignIn Api(8) OK (session routes work: SessionInformation 204, SignOut 200).
ALL other routes (SessionUser, PermissionReason, PUT SessionInformation, tenant
routes, data routes) -> 401 MissingAuthentication. LogIn (API login) -> 402
AppKeyInvalid for ApplicationKey 0..20 and strings -> API login needs the
LICENCE key. SL\Lizenzen = OSS licenses only.

1) SL\Logs: newest API server logs -> grep MissingAuthentication/401/Berechtigung
   around our session ids (the server writes WHY).
2) Core DLL strings: CredentialsDto/MandantDatabaseName/ApplicationKey/LicenseKey
   backing fields -> LogInCredentialsDto property names.
3) XML: all LogInCredentialsDto + SessionUserUpdateDto member docs.
4) Try: ValidateCredentials (flat), ApplicationPermissions/8, LogIn with
   LicenseKey/Lizenzschluessel fields.
Read-only; signs out.
"""
from __future__ import annotations

import json
import os
import re
import ssl
import urllib.error
import urllib.request

SHARE = r"\\dc01\selectline$"
BACKEND = os.path.join(SHARE, "SL", "Server", "Backend")
XML_PATH = os.path.join(BACKEND, "SelectLine.Server.Core.xml")
CORE_DLL = os.path.join(BACKEND, "SelectLine.Server.Core.dll")
LOGS = os.path.join(SHARE, "SL", "Logs")
BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()
sid = ""


def call(method: str, path: str, body: dict | None = None, hdrs: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    h.update(hdrs or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(8000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def logs() -> None:
    try:
        entries = sorted(os.scandir(LOGS), key=lambda e: e.stat().st_mtime, reverse=True)
    except OSError as exc:
        print(f"LOGS: <{type(exc).__name__}>")
        return
    print("logs newest:", [e.name for e in entries[:6]])
    pat = re.compile(r"MissingAuthentication|Unauthorized|401|Berechtigung|Verboten|Forbidden|AI\b|Api\b", re.I)
    for e in entries[:3]:
        if not e.is_file():
            continue
        try:
            text = open(e.path, "r", encoding="utf-8", errors="replace").read()
        except OSError:
            continue
        hits = [ln for ln in text.splitlines() if pat.search(ln)][:25]
        print(f"--- {e.name} ({len(text)}B) hits={len(hits)} ---")
        for ln in hits[:15]:
            print("  ", ln[:220])


def dll_fields() -> None:
    if not os.path.exists(CORE_DLL):
        print("DLL missing")
        return
    raw = open(CORE_DLL, "rb").read()
    strs = {s.decode("utf-8", "replace") for s in re.findall(rb"[ -~]{4,140}", raw)}
    for pat in ("CredentialsDto", "MandantDatabaseName", "LicenseKey", "Lizenz",
                "ApplicationKeyDto", "SessionUserUpdateDto"):
        hits = sorted(s for s in strs if pat.lower() in s.lower())[:25]
        print(f"{pat}: {hits}")


def xml_members() -> None:
    import xml.etree.ElementTree as ET
    if not os.path.exists(XML_PATH):
        print("XML missing")
        return
    root = ET.parse(XML_PATH).getroot()
    pat = re.compile(r"LogInCredentialsDto|SessionUserUpdateDto|SignInCredentialsDto|ApplicationKeyDto", re.I)
    for m in root.findall(".//member"):
        name = m.get("name") or ""
        if pat.search(name):
            summ = " ".join((p.text or "").strip() for p in m.findall("summary"))[:150].replace("\n", " ")
            print(f"## {name.split(':')[-1][:120]} :: {summ}")


def main() -> None:
    global sid
    xml_members()
    dll_fields()
    logs()

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login sid={sid[:12]}")

    r = call("POST", "/api/SessionManagement/ValidateCredentials",
             {"User": USER, "Password": PASSWORD, "ApplicationKey": 8})
    print(f"ValidateCredentials flat -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
    for p in ("/api/SessionManagement/ApplicationPermissions/8",
              "/api/SessionManagement/ApplicationPermissions/Api",
              "/api/SessionInformation/ApplicationPermissions/8",
              "/api/SessionInformation/ApplicationPermissions/Api"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))

    for body in ({"User": USER, "Password": PASSWORD, "LicenseKey": "SL_MASERA"},
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": "SL_MASERA"},
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": "Api"},
                 {"User": USER, "Password": PASSWORD}):
        r = call("POST", "/api/SessionManagement/LogIn", body)
        print(f"LogIn {list(body)[2:]} -> {r['status']} :: {r['body'][:160]}".replace("\n", " "))
        if r["status"] == 200:
            d = json.loads(r["body"])
            print(f"  LOGIN OK keys={sorted(d.keys())}")
            sid = d.get("SessionId", sid)
            a = call("GET", "/api/Accounting/Accounts")
            print(f"  Accounts -> {a['status']} :: {a['body'][:250]}".replace("\n", " "))
            break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
