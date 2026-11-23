"""Probe the SelectLine Mobile API bootstrap chain. READ-ONLY.

att_13 + d2a6ba4c proved:
  * base is https://dc01:39104 (NOT /slmobileApi)
  * POST /api/SessionManagement/LogIn binds the body as {"credentialsDto": {...}}
  * AppKey must be a JSON string; every enum NAME string -> 402 AppKeyInvalid

Next candidates, in order of likelihood:
  A. AppKey as a numeric STRING ("0".."22")
  B. bootstrap token chain:
       POST /api/SessionManagement/AuthenticationToken {"authenticationTokenRequestDto":{"ApplicationKey":...}}
       POST /api/SessionManagement/SignIn/AuthenticationToken {"authenticationTokenSignInDto":{"AuthenticationToken":...}}
  C. SignIn wrapped: {"signInCredentialsDto":{"User":...,"Password":...,"ApplicationKey":...,"ComputerName":...}}

Only the auth handshake is POSTed. ForceSignOutMyOtherApplicationSessions is
never sent. Data routes are GET only.
"""
from __future__ import annotations

import json
import os
import ssl
import urllib.error
import urllib.request

BASE = os.environ.get("SL_API_BASE", "https://dc01:39104")
USER = os.environ.get("SL_USER", "plurality")
PASSWORD = os.environ.get("SL_PASSWORD", "")
CTX = ssl._create_unverified_context()


def call(method: str, path: str, body: dict | None = None, headers: dict | None = None) -> dict:
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    hdrs.update(headers or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=30, context=CTX) as r:
            return {"status": r.status, "headers": dict(r.headers), "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "headers": dict(e.headers), "body": e.read(1200).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "headers": {}, "body": f"{type(e).__name__}: {e}"}


def find_token(res: dict) -> str:
    for k, v in res["headers"].items():
        if k.lower() == "sessionid":
            return v
    try:
        data = json.loads(res["body"])
        if isinstance(data, dict):
            for key in ("SessionId", "PublicSessionId", "sessionId", "Token", "AuthenticationToken", "LoginId"):
                if data.get(key):
                    return str(data[key])
        if isinstance(data, str) and len(data) < 300:
            return data
    except json.JSONDecodeError:
        pass
    return ""


def after_login(token: str) -> None:
    print(f"  SESSION OK token={token[:70]}")
    auth = {"SessionId": token}
    for path in ("/api/SessionManagement/SessionInformation",
                 "/api/SessionManagement/ApplicationPermissions",
                 "/swagger/v1/swagger.json", "/swagger.json", "/help"):
        r = call("GET", path, headers=auth)
        print(f"  GET {path} -> {r['status']} len={len(r['body'])}")
        if r["status"] == 200:
            print(f"    {r['body'][:800]}")


def main() -> None:
    names = ["Api", "ApiBackend", "Mobile", "Erp", "Accounting", "Server", "Wages",
             "ItemManager", "PcCashDesk", "CashJournal", "Bde", "Mde", "Shopware",
             "Shipping", "Production", "Crm", "ModuleService", "Shopify", "ComErp",
             "ComAccounting", "ComWages", "Dms", "Dashboard"]
    # d2a6ba4c: wrapped body binds (402 AppKeyInvalid = user/password OK, app key rejected).
    # Reflection: LogInCredentialsDto.AppKey is a String -> try every enum NAME as string.
    for name in names:
        res = call("POST", "/api/SessionManagement/LogIn",
                   {"credentialsDto": {"User": USER, "Password": PASSWORD, "AppKey": name}})
        print(f"LogIn AppKey='{name}' -> {res['status']} {res['body'][:120]}")
        if res["status"] == 200:
            after_login(find_token(res))
            return

    # Fallback: bootstrap token chain (no user license needed for ApiBackend key)
    for kv in ["ApiBackend", "Api", "Mobile", "Erp"]:
        res = call("POST", "/api/SessionManagement/AuthenticationToken",
                   {"authenticationTokenRequestDto": {"ApplicationKey": kv}})
        print(f"B AuthenticationToken '{kv}' -> {res['status']} {res['body'][:150]}")
        token = find_token(res)
        if res["status"] == 200 and token:
            res2 = call("POST", "/api/SessionManagement/SignIn/AuthenticationToken",
                        {"authenticationTokenSignInDto": {"AuthenticationToken": token}})
            print(f"B SignIn/AuthenticationToken -> {res2['status']} {res2['body'][:150]}")
            if res2["status"] == 200:
                after_login(find_token(res2))
                return

    print("no bootstrap succeeded")


if __name__ == "__main__":
    main()
