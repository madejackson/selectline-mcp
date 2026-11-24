"""Probe #18: bind tenant AT LOGIN (SignIn carries TenantDatabaseName/YearDatabaseName).

att_17 documents the sign-in DTO with optional ApplicationKey, TenantDatabaseName,
YearDatabaseName (CloudServicesSignInDto), and a LoginId scheme. probe12-16 logged
in with no tenant and then PUT SessionInformation -> every call 401. Hypothesis:
the tenant must be supplied in the SignIn body.

Tenants: SL_MASERA (Asera), SL_MTK (Thermokon). Year DB names unknown -> guesses;
real names come from the registry/share scan in probe19.
"""
from __future__ import annotations

import json
import ssl
import urllib.error
import urllib.request

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()


def call(method: str, path: str, body: dict | None = None, sid: str = "") -> dict:
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        hdrs["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "sid": r.headers.get("SessionId", ""),
                    "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "sid": "", "body": e.read(500).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "sid": "", "body": f"{type(e).__name__}: {e}"}


TENANTS = ["SL_MASERA", "SL_MTK"]
YEARS = [None, "SL_MASERA2026", "SL_MASERA2025", "SL_MTK2026", "SL_MTK2025",
         "SL_MASERA2026J", "MASERA2026", "TK2026", "2026", "2025"]


def main() -> None:
    for tenant in TENANTS:
        for year in YEARS:
            body = {"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
                    "ComputerName": "nb03", "TenantDatabaseName": tenant,
                    "YearDatabaseName": year}
            r = call("POST", "/api/SessionManagement/SignIn", body)
            tag = f"login tenant={tenant} year={year}"
            if r["status"] != 200:
                print(f"{tag} -> {r['status']} :: {r['body'][:110]}".replace("\n", " "))
                continue
            sid = r["sid"] or json.loads(r["body"]).get("SessionId", "")
            print(f"{tag} -> 200 sid={sid[:12]}")
            s = call("GET", "/api/SessionManagement/SessionInformation", sid=sid)
            print(f"  session -> {s['status']} :: {s['body'][:300]}".replace("\n", " "))
            a = call("GET", "/api/Accounting/Accounts", sid=sid)
            print(f"  Accounts -> {a['status']} :: {a['body'][:400]}".replace("\n", " "))
            if a["status"] == 200:
                c = call("GET", "/api/Customer/Customers", sid=sid)
                print(f"  Customers -> {c['status']} :: {c['body'][:300]}".replace("\n", " "))
                call("POST", "/api/SessionManagement/SignOut", sid=sid)
                return
            call("POST", "/api/SessionManagement/SignOut", sid=sid)
    print("no tenant bound at login")


if __name__ == "__main__":
    main()
