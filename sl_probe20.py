"""Probe #20: LoginId query parameter on session routes (the 401 cause).

The API metadata lists LoginId as a parameter for GET/PUT
/api/SessionManagement/SessionInformation (same scheme as
/api/CloudServices/Tenants/{tenant}/User/ChangePassword?LoginId=).
Login (Api 8) returns LoginId. All prior probes sent the SessionId header only
-> every tenant-scoped call401 and SessionInformation204.

Flow: SignIn -> LoginId; GET SessionInformation?LoginId= (lists tenants+years);
PUT SessionInformation?LoginId= body {TenantDatabaseName:"SL_MASERA",
YearDatabaseName:...}; then GET a data route. READ-ONLY data; session-scoped
PUT; signs out at the end.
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
            return {"status": r.status, "body": r.read(30000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(600).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid = d.get("SessionId", "")
    lid = d.get("LoginId") or d.get("LoginID") or ""
    print(f"login keys={sorted(d.keys())} sid={sid[:12]} loginId={lid[:20]}")
    if not lid:
        print("no LoginId in response; body:", res["body"][:400])
        return

    q = urlencode({"LoginId": lid})
    s = call("GET", f"/api/SessionManagement/SessionInformation?{q}")
    print(f"GET session?LoginId -> {s['status']} :: {s['body'][:900]}".replace("\n", " "))

    for tenant in ("SL_MASERA", "SL_MTK"):
        for year in (None, "SL_MASERA2026", "SL_MASERA2025", "SL_MTK2026", "SL_MTK2025"):
            r = call("PUT", f"/api/SessionManagement/SessionInformation?{q}",
                     {"TenantDatabaseName": tenant, "YearDatabaseName": year})
            print(f"PUT {tenant} year={year!r}?LoginId -> {r['status']} :: {r['body'][:150]}".replace("\n", " "))
            if r["status"] in (200, 204):
                s2 = call("GET", f"/api/SessionManagement/SessionInformation?{q}")
                print(f"  session -> {s2['status']} :: {s2['body'][:600]}".replace("\n", " "))
                a = call("GET", "/api/Accounting/Accounts")
                print(f"  Accounts -> {a['status']} :: {a['body'][:500]}".replace("\n", " "))
                if a["status"] == 200:
                    c = call("GET", "/api/Customer/Customers")
                    print(f"  Customers -> {c['status']} :: {c['body'][:300]}".replace("\n", " "))
                call("POST", "/api/SessionManagement/SignOut")
                return
    call("POST", "/api/SessionManagement/SignOut")
    print("LoginId scheme did not open tenant data")


if __name__ == "__main__":
    main()
