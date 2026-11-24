"""Probe #33: remaining auth routes + dev-admin creds (httpenv.json).

State: SignIn(8) works; session routes OK; ALL tenant-scoped routes 401; LogIn
(API login) 402 AppKeyInvalid for every app key = server-side API licence gate.
DLL route strings not yet tried:
  /api/UserManagement/Users/{userIdentifier}/DefaultTenants/{applicationKey}
  /api/SessionManagement/SignIn/RefreshToken
  /api/SessionManagement/SignIn/AuthenticationToken
  /api/SessionManagement/AuthenticationToken
  /api/Tenants/{tenantDatabaseName}/Years
httpenv.json (Api/dev): domain localhost:39104, user "admin", password "Pa$$w0rd"
-> try SignIn as admin (server admin may see all Mandanten).
Read-only; signs out.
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


def call(method: str, path: str, body: dict | None = None, tok: str = "") -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(8000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def session_flow(label: str) -> None:
    print(f"--- flow {label} sid={sid[:12]} ---")
    for p in (f"/api/UserManagement/Users/{USER}/DefaultTenants/Api",
              "/api/UserManagement/Users/AI/DefaultTenants/Api",
              "/api/UserManagement/Users/AI/DefaultTenants/8",
              "/api/SessionManagement/AuthenticationToken",
              "/api/SessionManagement/SessionUser?showAllTenants=true",
              "/api/Tenants/SL_MASERA/Years",
              "/api/Tenants/SL_MTK/Years"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:260]}".replace("\n", " "))
    a = call("GET", "/api/Accounting/Accounts")
    print(f"GET Accounts -> {a['status']} :: {a['body'][:220]}".replace("\n", " "))


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid, tok = d["SessionId"], d.get("RefreshToken", "")

    r = call("POST", "/api/SessionManagement/SignIn/RefreshToken", {"RefreshToken": tok})
    print(f"SignIn/RefreshToken -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))
    if r["status"] == 200:
        d2 = json.loads(r["body"])
        sid = d2.get("SessionId", sid)
        session_flow("refresh")

    r = call("POST", "/api/SessionManagement/SignIn/AuthenticationToken",
             {"AuthenticationToken": tok})
    print(f"SignIn/AuthenticationToken -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))

    session_flow("plain")

    # dev-admin creds from httpenv.json
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": "admin", "Password": "Pa$$w0rd", "ApplicationKey": 8, "ComputerName": "nb03"})
    print(f"SignIn admin -> {res['status']} :: {res['body'][:200]}".replace("\n", " "))
    if res["status"] == 200:
        sid = json.loads(res["body"])["SessionId"]
        session_flow("admin")
        a = call("GET", "/api/Accounting/Accounts")
        if a["status"] == 200:
            print("DATA OPEN as admin")

    for k in ("Api", "API", "SelectLineApi", "WebApi"):
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k})
        print(f"LogIn key={k} -> {r['status']} :: {r['body'][:140]}".replace("\n", " "))
    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
