"""Probe #28: POST /api/SessionManagement/LogIn (the API login) with tenant SL_MASERA.

att_9 facts: LogIn = "Anmeldung der SelectLine API am SelectLine Server" ->
flat body, fields User + Password (400s name them: "The User field is required.").
User AI has Api-app rights with Mandant SL_MASERA preselected (Martin).
UpdateSessionInformation opens a Mandant for the session; GetPermissionReason
explains denials.

Flow: LogIn flat (field-name iteration on400) -> with that session:
SessionInformation, SessionUser?showAllTenants=true, /api/Tenants/SL_MASERA/Years
(real year DB names), GET Accounts; if needed PUT MandantDatabaseName+year from
Years; PermissionReason. READ-ONLY; signs out.
"""
from __future__ import annotations

import json
import ssl
import urllib.error
import urllib.request
from urllib.parse import urlencode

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
            return {"status": r.status, "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(400).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    global sid
    bodies = [
        {"User": USER, "Password": PASSWORD},
        {"User": USER, "Password": PASSWORD, "ApplicationKey": 8},
        {"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
         "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"},
        {"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
         "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2025"},
        {"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
         "MandantDatabaseName": "SL_MASERA"},
        {"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
         "ComputerName": "nb03", "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"},
    ]
    for body in bodies:
        r = call("POST", "/api/SessionManagement/LogIn", body)
        keys = list(body.keys())[2:]
        print(f"POST LogIn {keys} -> {r['status']} :: {r['body'][:160]}".replace("\n", " "))
        if r["status"] == 200:
            d = json.loads(r["body"])
            sid = d.get("SessionId", "")
            print(f"  LOGIN OK keys={sorted(d.keys())} sid={sid[:12]}")
            break
    if not sid:
        print("LogIn never succeeded")
        return

    for p in ("/api/SessionManagement/SessionInformation",
              "/api/SessionManagement/SessionUser?showAllTenants=true",
              "/api/Tenants", "/api/Tenants/SL_MASERA/Years", "/api/Tenants/SL_MTK/Years"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:400]}".replace("\n", " "))

    a = call("GET", "/api/Accounting/Accounts")
    print(f"GET Accounts -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))

    if a["status"] == 401:
        for tenant, year in (("SL_MASERA", "SL_MASERA2026"), ("SL_MASERA", "SL_MASERA2025"),
                             ("SL_MTK", "SL_MTK2026"), ("SL_MTK", "SL_MTK2025")):
            p = call("PUT", "/api/SessionManagement/SessionInformation",
                     {"MandantDatabaseName": tenant, "YearDatabaseName": year})
            print(f"PUT {tenant}/{year} -> {p['status']} :: {p['body'][:140]}".replace("\n", " "))
            if p["status"] in (200, 204):
                a = call("GET", "/api/Accounting/Accounts")
                print(f"  Accounts -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))
                if a["status"] == 200:
                    break

    for perm in ("Api", "SelectLineApi"):
        r = call("GET", f"/api/SessionManagement/PermissionReason/{perm}")
        print(f"GET PermissionReason/{perm} -> {r['status']} :: {r['body'][:250]}".replace("\n", " "))

    c = call("GET", "/api/Customer/Customers")
    print(f"GET Customers -> {c['status']} :: {c['body'][:300]}".replace("\n", " "))
    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
