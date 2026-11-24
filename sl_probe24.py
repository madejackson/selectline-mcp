"""Probe #24: SelectLine Webapi on IIS 443 (/slapi) — LoginId scheme.

The :39104 backend gives session routes (SessionManagement) 204/200, but every
tenant-scoped route401 (MissingAuthentication) for all auth shapes. The IIS site
"SelectLine Webapi" (physical C:\Program Files (x86)\SelectLine_Framework\Webapi)
listens on 443 and uses the documented LoginId flow. probe21's /slmobileApi was
404; try /slapi.

Flow: swagger.json (public?), SignIn ApplicationKey 8 -> LoginId/SessionId;
GET SessionInformation?LoginId=; PUT tenant SL_MASERA + year; GET Accounts.
GET/PUT-session only; signs out.
"""
from __future__ import annotations

import json
import ssl
import urllib.error
import urllib.request

BASES = ["https://dc01/slapi", "http://dc01/slapi", "https://dc01:443/slapi",
         "https://dc01/Webapi", "https://dc01:443/Webapi"]
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()


def call(base: str, method: str, path: str, body: dict | None = None,
         hdrs: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    h.update(hdrs or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(base + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(15000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    for base in BASES:
        sw = call(base, "GET", "/swagger/v1/swagger.json")
        print(f"{base}/swagger/v1/swagger.json -> {sw['status']} len={len(sw['body'])}")
        if sw["status"] != 200:
            continue
        try:
            spec = json.loads(sw["body"])
            sess = [p for p in spec.get("paths", {}) if "SessionManagement" in p]
            print("  session paths:", sess[:10])
        except json.JSONDecodeError:
            pass
        r = call(base, "POST", "/api/SessionManagement/SignIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
        print(f"  SignIn -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] != 200:
            continue
        d = json.loads(r["body"])
        sid = d.get("SessionId", "")
        lid = d.get("LoginId", "")
        hdrs = {"SessionId": sid} if sid else {}
        if lid:
            hdrs["LoginId"] = lid
        s = call(base, "GET", "/api/SessionManagement/SessionInformation",
                 hdrs={**hdrs, **({"LoginId": lid} if lid else {})})
        print(f"  SessionInformation -> {s['status']} :: {s['body'][:300]}".replace("\n", " "))
        p = call(base, "PUT", "/api/SessionManagement/SessionInformation",
                 {"TenantDatabaseName": "SL_MASERA", "YearDatabaseName": None}, hdrs=hdrs)
        print(f"  PUT tenant -> {p['status']} :: {p['body'][:160]}".replace("\n", " "))
        a = call(base, "GET", "/api/Accounting/Accounts", hdrs=hdrs)
        print(f"  Accounts -> {a['status']} :: {a['body'][:250]}".replace("\n", " "))
        if a["status"] == 200:
            call(base, "POST", "/api/SessionManagement/SignOut", hdrs=hdrs)
            print("WEBAPI DATA ACCESS WORKS")
            return
        call(base, "POST", "/api/SessionManagement/SignOut", hdrs=hdrs)
    print("no webapi data access")


if __name__ == "__main__":
    main()
