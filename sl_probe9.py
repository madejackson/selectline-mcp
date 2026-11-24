"""Probe #9: tenant selection + what the Api app can read. READ-ONLY data, session-scoped PUT only.

att_15/att_16: SignIn Api(8) -> SessionId OK. SessionInformation -> 204 (no tenant
active). Every data route -> 401 MissingAuthentication, matching the XML doc's
"424 - select an active tenant by calling PUT /api/SessionManagement/SessionInformation first"
family. The API's own client does exactly this PUT; it changes the session's
tenant pointer, not ERP data.

Steps:
  1. login Api(8)
  2. GET SessionInformation (showAllTenants=true) -> list tenants of the session
  3. GET /api/Accounting/Tenants, /api/SampleTenants, ApplicationPermissions/Api
  4. PUT SessionInformation {TenantDatabaseName, YearDatabaseName} for the first tenant
  5. GET /api/Accounting/Accounts -> is data readable now?
  6. PUT back to no tenant (restore) + POST SignOut for our own session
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
sid = ""


def call(method: str, path: str, body: dict | None = None, sid: str = "") -> dict:
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        hdrs["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(30000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(900).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def show(label: str, method: str, path: str, body: dict | None = None, n: int = 300) -> dict:
    r = call(method, path, body, sid)
    print(f"{label} {method} {path} -> {r['status']} :: {r['body'][:n]}".replace("\n", " "))
    return r


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login OK sid={sid[:12]}")

    show("session", "GET", "/api/SessionManagement/SessionInformation")
    show("all tenants", "GET", "/api/SessionManagement/SessionInformation?showAllTenants=true")
    show("acct tenants", "GET", "/api/Accounting/Tenants")
    show("sample tenants", "GET", "/api/SampleTenants")
    show("app perms", "GET", "/api/SessionInformation/ApplicationPermissions/Api")
    show("connected", "GET", "/api/SessionManagement/ConnectedUsers")
    show("accounts (no tenant)", "GET", "/api/Accounting/Accounts")

    # Find a tenant database name from any listing that worked.
    picked = None
    for path in ("/api/Accounting/Tenants", "/api/SessionManagement/SessionInformation?showAllTenants=true",
                 "/api/SampleTenants"):
        r = call("GET", path, sid=sid)
        if r["status"] == 200:
            try:
                data = json.loads(r["body"])
            except json.JSONDecodeError:
                continue
            items = data if isinstance(data, list) else data.get("Items") or data.get("items") or []
            for it in items:
                name = it.get("DatabaseName") or it.get("TenantDatabaseName") if isinstance(it, dict) else None
                if name:
                    picked = (name, (it.get("Years") or [{}])[0].get("DatabaseName") if isinstance(it, dict) else None)
                    break
        if picked:
            break
    print(f"picked tenant: {picked}")
    if not picked:
        print("no tenant visible to the Api app")
        return

    tenant, year = picked
    put = show("tenant select", "PUT", "/api/SessionManagement/SessionInformation",
               {"TenantDatabaseName": tenant, "YearDatabaseName": year}, n=400)
    if put["status"] in (200, 204):
        show("accounts (tenant set)", "GET", "/api/Accounting/Accounts", n=600)
        show("customers", "GET", "/api/Customer/Customers", n=400)
        show("session now", "GET", "/api/SessionManagement/SessionInformation", n=400)
    show("restore", "PUT", "/api/SessionManagement/SessionInformation", {"TenantDatabaseName": None}, n=200)
    show("signout", "POST", "/api/SessionManagement/SignOut", n=200)


if __name__ == "__main__":
    main()
