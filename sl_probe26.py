"""Probe #26: German field names + /api/Tenants routes (from DLL strings).

att_7 strings: client sends 'mandantDatabaseName' + SetAuthorization (Authorization
header); server has GetApplicationKeyFromHeader, SessionIdHeaderKey, routes
/api/Tenants/{tenantDatabaseName} and /api/Tenants/{tenantDatabaseName}/Years.
XML parse fixed to .//member (root is <doc><members>).

Steps:
1) login Api(8)
2) login variants WITH MandantDatabaseName / mandantDatabaseName (+ year)
3) GET /api/Tenants, /api/Tenants/SL_MASERA/Years (discover year DB names)
4) PUT SessionInformation tenant+year (flat + sessionUserUpdateDto wrapper)
5) GET Accounts with header combos: SessionId, Authorization bearer,
   ApplicationKey header, TenantDatabaseName/YearDatabaseName headers
Read-only data; session-scoped PUT; signs out.
"""
from __future__ import annotations

import base64
import json
import os
import re
import ssl
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET

BACKEND = r"\\dc01\selectline$\SL\Server\Backend"
XML_PATH = os.path.join(BACKEND, "SelectLine.Server.Core.xml")
BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()
sid = ""
tok = ""


def call(method: str, path: str, body: dict | None = None, hdrs: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    h.update(hdrs or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(400).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def xml_session_docs() -> None:
    if not os.path.exists(XML_PATH):
        print("XML missing")
        return
    root = ET.parse(XML_PATH).getroot()
    members = root.findall(".//member")
    print(f"xml members={len(members)}")
    pat = re.compile(r"SessionManagement|SignIn|SessionInformation|MandantDatabaseName|LoginInformation", re.I)
    hits = [m for m in members if pat.search(m.get("name") or "")]
    print(f"session-ish={len(hits)}")
    for m in hits[:25]:
        lines = " ".join(p.text.strip() for p in m.findall("summary") if p.text)[:200]
        print(f"  {(m.get('name') or '').split(':')[-1][:110]} :: {lines}")


def main() -> None:
    global sid, tok
    xml_session_docs()

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid, tok = d["SessionId"], d.get("RefreshToken", "")
    print(f"login sid={sid[:12]} tok={len(tok)}")

    # German-named tenant at login (client string 'mandantDatabaseName')
    for body in ({"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"},
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
                  "mandantDatabaseName": "SL_MASERA", "yearDatabaseName": "SL_MASERA2026"}):
        r = call("POST", "/api/SessionManagement/SignIn", body)
        print(f"login mandant variant -> {r['status']} :: {r['body'][:180]}".replace("\n", " "))
        if r["status"] == 200:
            jd = json.loads(r["body"])
            sid2 = jd["SessionId"]
            s = call("GET", "/api/SessionManagement/SessionInformation", hdrs={"SessionId": sid2})
            print(f"  session (new sid) -> {s['status']} :: {s['body'][:400]}".replace("\n", " "))
            a = call("GET", "/api/Accounting/Accounts", hdrs={"SessionId": sid2})
            print(f"  Accounts -> {a['status']} :: {a['body'][:250]}".replace("\n", " "))
            if a["status"] == 200:
                print("DATA OPEN via login mandant field")
            call("POST", "/api/SessionManagement/SignOut", hdrs={"SessionId": sid2})

    # Tenant/year discovery routes
    for p in ("/api/Tenants", "/api/Tenants/SL_MASERA", "/api/Tenants/SL_MASERA/Years",
              "/api/Tenants/SL_MTK/Years", "/api/CloudServices/Tenants/SL_MASERA/Years"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:250]}".replace("\n", " "))

    # PUT combos with discovered-looking years, flat and wrapped
    for tenant in ("SL_MASERA", "SL_MTK"):
        for year in (None, f"{tenant}2026", f"{tenant}2025"):
            for body in ({"TenantDatabaseName": tenant, "YearDatabaseName": year},
                         {"sessionUserUpdateDto": {"TenantDatabaseName": tenant,
                                                   "YearDatabaseName": year}}):
                r = call("PUT", "/api/SessionManagement/SessionInformation", body)
                if r["status"] not in (401,):
                    print(f"PUT {tenant}/{year} {'wrapped' if 'sessionUserUpdateDto' in body else 'flat'} -> {r['status']} :: {r['body'][:160]}".replace("\n", " "))

    # Header combos on a data route
    combos = {
        "SessionId": {},
        "bearer": {"Authorization": f"Bearer {tok}"},
        "appkey hdr": {"ApplicationKey": "8"},
        "tenant hdrs": {"TenantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"},
        "mandant hdr": {"MandantDatabaseName": "SL_MASERA"},
        "bearer+tenant": {"Authorization": f"Bearer {tok}", "TenantDatabaseName": "SL_MASERA"},
    }
    for label, hdrs in combos.items():
        if label == "bearer" and not tok:
            continue
        r = call("GET", "/api/Accounting/Accounts", hdrs=hdrs)
        print(f"Accounts [{label}] -> {r['status']} :: {r['body'][:160]}".replace("\n", " "))
        if r["status"] == 200:
            print("DATA OPEN via header combo")
            break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
