"""Probe #14: wrapped tenant PUT (binder name sessionUserUpdateDto) + tenant/user info.

att_11 proved this API binds bodies by parameter name: LogIn needs
{"credentialsDto": {...}}. probe12's FLAT PUT therefore bound nothing -> the
server saw an empty SessionUserUpdateDto -> 401. This probe wraps it:
{"sessionUserUpdateDto": {"TenantDatabaseName": "ASERA", "YearDatabaseName": ...}}.

Tenants: ASERA (Asera AG), TK (Thermokon). Year DB names discovered via
/api/CloudServices/Tenants/{tenant} (AccountingTenantDto has Years[]).
GET only + the documented session PUT; restores tenant + signs out at the end.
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


def call(method: str, path: str, body: dict | None = None) -> dict:
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        hdrs["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(30000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(700).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def show(label: str, method: str, path: str, body: dict | None = None, n: int = 400) -> dict:
    r = call(method, path, body)
    print(f"{label} {method} {path} -> {r['status']} :: {r['body'][:n]}".replace("\n", " "))
    return r


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login OK sid={sid[:12]}")

    # Tenant metadata (GET) - may expose Years[] with real year DB names.
    show("tenants", "GET", "/api/CloudServices/Tenants", n=600)
    for t in ("ASERA", "TK"):
        show("tenant", "GET", f"/api/CloudServices/Tenants/{t}", n=900)
        show("user login info", "GET", f"/api/CloudServices/Tenants/{t}/User/LoginInformations", n=500)
    show("acct tenant ASERA", "GET", "/api/Accounting/Tenants/ASERA", n=600)

    # Wrapped PUT (binder name). Year: None first, then guesses.
    for tenant in ("ASERA", "TK"):
        for year in (None, f"{tenant}2026", f"{tenant}2025", f"{tenant}2024", "2026"):
            r = show("put wrapped", "PUT", "/api/SessionManagement/SessionInformation",
                     {"sessionUserUpdateDto": {"TenantDatabaseName": tenant,
                                               "YearDatabaseName": year}}, n=250)
            if r["status"] in (200, 204):
                show("accounts", "GET", "/api/Accounting/Accounts", n=700)
                show("session", "GET", "/api/SessionManagement/SessionInformation", n=600)
                show("restore", "PUT", "/api/SessionManagement/SessionInformation",
                     {"sessionUserUpdateDto": {"TenantDatabaseName": None}}, n=200)
                return

    # Also: wrapped LogIn-style variants for the IIS Webapi base (LoginId scheme).
    show("iis sessioninfo", "GET", "https://dc01/slmobileApi/api/SessionManagement/SessionInformation", n=250)
    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
