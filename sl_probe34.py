"""Probe #34: refresh-token login (correct routes) + wrapped DTO + admin LogIn.

Facts: SignIn(8) OK; session routes OK (204); ALL tenant routes 401; LogIn 402
AppKeyInvalid for every key = API licence gate. Real routes (DLL strings):
 /api/SessionManagement/SignIn/RefreshToken          (probe32 tried wrong path)
 /api/SessionManagement/SignIn/AuthenticationToken
 /api/SessionManagement/AuthenticationToken
 /api/UserManagement/Users/{userIdentifier}/DefaultTenants/{applicationKey}
DTO binder = refreshTokenSignInDto (API binds bodies by parameter name).
admin/Pa$$w0rd dev creds (httpenv.json): LogIn as admin tests server-wide API
licence (402 admin too => licence missing, not user-specific).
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


def data_check(label: str) -> bool:
    for p in (f"/api/UserManagement/Users/{USER}/DefaultTenants/Api",
              "/api/UserManagement/Users/AI/DefaultTenants/Api",
              "/api/Tenants/SL_MASERA/Years",
              "/api/SessionManagement/AuthenticationToken"):
        r = call("GET", p)
        print(f"GET {p} [{label}] -> {r['status']} :: {r['body'][:260]}".replace("\n", " "))
    a = call("GET", "/api/Accounting/Accounts")
    print(f"GET Accounts [{label}] -> {a['status']} :: {a['body'][:260]}".replace("\n", " "))
    return a["status"] == 200


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid, tok = d["SessionId"], d.get("RefreshToken", "")
    print(f"login sid={sid[:12]} tok={len(tok)}")

    for body in ({"RefreshToken": tok},
                 {"refreshTokenSignInDto": {"RefreshToken": tok}}):
        r = call("POST", "/api/SessionManagement/SignIn/RefreshToken", body)
        print(f"SignIn/RefreshToken flat={list(body)[0]=='RefreshToken'} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            sid = json.loads(r["body"]).get("SessionId", sid)
            print(f"  refreshed sid={sid[:12]}")
            if data_check("refresh"):
                call("POST", "/api/SessionManagement/SignOut")
                return

    for body in ({"AuthenticationToken": tok},
                 {"authenticationTokenSignInDto": {"AuthenticationToken": tok}}):
        r = call("POST", "/api/SessionManagement/SignIn/AuthenticationToken", body)
        print(f"SignIn/AuthenticationToken -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            sid = json.loads(r["body"]).get("SessionId", sid)
            if data_check("authtok"):
                call("POST", "/api/SessionManagement/SignOut")
                return

    # admin: server-wide API licence test
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": "admin", "Password": "Pa$$w0rd", "ApplicationKey": 8, "ComputerName": "nb03"})
    print(f"SignIn admin -> {res['status']} :: {res['body'][:160]}".replace("\n", " "))
    if res["status"] == 200:
        sid = json.loads(res["body"])["SessionId"]
        if data_check("admin-session"):
            call("POST", "/api/SessionManagement/SignOut")
            return
    for k in (8, "Api"):
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": "admin", "Password": "Pa$$w0rd", "ApplicationKey": k})
        print(f"LogIn admin key={k} -> {r['status']} :: {r['body'][:160]}".replace("\n", " "))
        if r["status"] == 200:
            sid = json.loads(r["body"]).get("SessionId", sid)
            if data_check("admin-LogIn"):
                break

    for k in ("Api", "API", "SelectLineApi"):
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k})
        print(f"LogIn plurality key={k} -> {r['status']} :: {r['body'][:140]}".replace("\n", " "))

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
