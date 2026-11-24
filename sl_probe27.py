"""Probe #27: exact DTO shapes from XML + MandantDatabaseName PUT + LogIn + PermissionReason.

att_8 XML facts:
- SessionManagementController.LogIn = "Anmeldung der SelectLine API am SelectLine Server"
- UpdateSessionInformation = "öffnet einen Mandanten für die laufende Sitzung"
- GetPermissionReason = "Prüft die Berechtigung eines einzelnen Rechts und gibt den Grund"
- RefreshTokenController.SignInByRefreshToken; AuthenticationTokenController.SignInByAuthenticationToken
- client DLL sends 'mandantDatabaseName' + Authorization header; core DTO has get_YearDatabaseName
  (no get_TenantDatabaseName string!) -> SessionUserUpdateDto field is likely MandantDatabaseName.

Steps:
1) XML: full summaries + params for LogIn, credentials DTO, SessionUserUpdateDto,
   UpdateSessionInformation, GetPermissionReason, SignIn DTOs, P: MandantDatabaseName.
2) PUT SessionInformation flat + wrapped with MandantDatabaseName (+Year) [the untested field]
3) POST LogIn variants (credentialsDto, keys UserName/Password/ApplicationKey/Mandant/Year)
4) GET PermissionReason?permission=... (learn the WHY)
5) GET Accounts after any successful bind. Read-only; signs out.
"""
from __future__ import annotations

import json
import os
import re
import ssl
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET

XML_PATH = r"\\dc01\selectline$\SL\Server\Backend\SelectLine.Server.Core.xml"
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
            return {"status": r.status, "body": r.read(12000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(350).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def dump_xml() -> None:
    if not os.path.exists(XML_PATH):
        print("XML missing")
        return
    root = ET.parse(XML_PATH).getroot()
    members = root.findall(".//member")
    pat = re.compile(
        r"LogIn|CredentialsDto|SessionUserUpdateDto|UpdateSessionInformation|PermissionReason"
        r"|MandantDatabaseName|SignInDto|HasSessionInformation|GetSessionUser", re.I)
    for m in members:
        name = m.get("name") or ""
        if not pat.search(name):
            continue
        short = name.split(":")[-1]
        summ = " ".join((p.text or "").strip() for p in m.findall("summary"))[:220].replace("\n", " ")
        params = [f"{p.get('name')}: {(p.text or '').strip()[:90]}" for p in m.findall("param")]
        print(f"## {short[:130]} :: {summ}")
        for p in params[:8]:
            print(f"     param {p}")


def main() -> None:
    global sid
    dump_xml()
    print("=" * 60)

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid = d["SessionId"]
    tok = d.get("RefreshToken", "")
    print(f"login sid={sid[:12]}")

    # 2) PUT with the German field name (flat + wrapped), the untested shape
    for body in (
        {"MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"},
        {"MandantDatabaseName": "SL_MASERA", "YearDatabaseName": None},
        {"sessionUserUpdateDto": {"MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"}},
        {"sessionUserUpdateDto": {"MandantDatabaseName": "SL_MASERA"}},
        {"mandantDatabaseName": "SL_MASERA", "yearDatabaseName": "SL_MASERA2026"},
    ):
        r = call("PUT", "/api/SessionManagement/SessionInformation", body)
        tag = "wrapped" if "sessionUserUpdateDto" in body else "flat"
        print(f"PUT {tag} MandantDatabaseName -> {r['status']} :: {r['body'][:150]}".replace("\n", " "))
        if r["status"] in (200, 204):
            a = call("GET", "/api/Accounting/Accounts")
            print(f"  Accounts -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))
            if a["status"] == 200:
                print("DATA OPEN")
                call("POST", "/api/SessionManagement/SignOut")
                return

    # 3) LogIn (the API-specific login) variants
    for body in (
        {"credentialsDto": {"UserName": USER, "Password": PASSWORD, "ApplicationKey": 8,
                            "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"}},
        {"credentialsDto": {"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
                            "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"}},
        {"credentialsDto": {"UserName": USER, "Password": PASSWORD, "ApplicationKey": 8}},
        {"UserName": USER, "Password": PASSWORD, "ApplicationKey": 8,
         "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"},
    ):
        r = call("POST", "/api/SessionManagement/LogIn", body)
        print(f"POST LogIn -> {r['status']} :: {r['body'][:180]}".replace("\n", " "))
        if r["status"] == 200:
            jd = json.loads(r["body"])
            sid2 = jd.get("SessionId", "")
            a = call("GET", "/api/Accounting/Accounts", hdrs={"SessionId": sid2})
            print(f"  Accounts(sid2) -> {a['status']} :: {a['body'][:250]}".replace("\n", " "))
            if a["status"] == 200:
                print("DATA OPEN via LogIn")
                call("POST", "/api/SessionManagement/SignOut", hdrs={"SessionId": sid2})
                return

    # 4) PermissionReason (why?)
    for perm in ("Api", "SelectLineApi", "WebApi", "Data", "Tenant"):
        for p in (f"/api/SessionManagement/PermissionReason/{perm}",
                  f"/api/SessionManagement/PermissionReason?permission={perm}"):
            r = call("GET", p)
            if r["status"] != 404:
                print(f"GET {p} -> {r['status']} :: {r['body'][:250]}".replace("\n", " "))
                break

    # 5) HasSessionInformation + SessionUser
    for p in ("/api/SessionManagement/HasSessionInformation",
              "/api/SessionManagement/SessionUser",
              "/api/SessionManagement/SessionUser?showAllTenants=true"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:250]}".replace("\n", " "))

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
