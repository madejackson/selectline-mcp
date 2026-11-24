"""Probe #13: is user AI assigned to tenants ASERA / TK? READ-ONLY GETs.

att_17: login Api(8) OK, every PUT SessionInformation (ASERA/TK, many year
variants) -> 401 MissingAuthentication. The API's own metadata shows per-tenant
login info routes; these show whether the user exists in the tenant.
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
        with urllib.request.urlopen(req, timeout=20, context=CTX) as r:
            return {"status": r.status, "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(600).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login OK sid={sid[:12]}")

    paths = [
        "/api/CloudServices/Tenants",
        "/api/CloudServices/Tenants/ASERA/LoginInformations",
        "/api/CloudServices/Tenants/TK/LoginInformations",
        "/api/CloudServices/Tenants/ASERA/User/LoginInformations",
        "/api/CloudServices/Tenants/TK/User/LoginInformations",
        "/api/Accounting/Tenants/ASERA",
        "/api/Accounting/Tenants/TK",
        "/api/SessionInformation/ApplicationPermissions/Api",
        "/api/SessionManagement/SessionInformation?showAllTenants=true",
    ]
    for p in paths:
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:300]}".replace("\n", " "))

    # PUT with camelCase + int-free body, in case binding is case-sensitive.
    for body in ({"tenantDatabaseName": "ASERA", "yearDatabaseName": None},
                 {"TenantDatabaseName": "ASERA"}):
        r = call("PUT", "/api/SessionManagement/SessionInformation", body)
        print(f"PUT {list(body)} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
    call("POST", "/api/SessionManagement/SignOut")


if __name__ == "__main__":
    main()
