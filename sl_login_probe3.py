"""SelectLine Mobile API handshake probe #3. READ-ONLY (auth handshake + GETs only).

Established facts (att_13, d2a6ba4c, att_9):
  * base = https://dc01:39104  (the /slmobileApi prefix 401s on every route)
  * POST /api/SessionManagement/LogIn binds {"credentialsDto": {...}}; AppKey must
    be a JSON string (int is rejected by the binder)
  * every ApplicationKeyDto enum NAME as string -> 402 AppKeyInvalid
  * data routes need a tenant: PUT /api/SessionManagement/SessionInformation

Remaining hypotheses, tested here:
  A. AppKey as numeric STRING ("0".."22") - binder takes String, server parses enum
  B. bootstrap: POST /api/SessionManagement/AuthenticationToken
       -> POST /api/SessionManagement/SignIn/AuthenticationToken
  C. wrapped ValidateCredentials: proves the user/password pair alone is valid
Never sends ForceSignOutMyOtherApplicationSessions (kills other live sessions).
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
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "headers": dict(r.headers),
                    "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "headers": dict(e.headers), "body": e.read(900).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "headers": {}, "body": f"{type(e).__name__}: {e}"}


def token_of(res: dict) -> str:
    for k, v in res["headers"].items():
        if k.lower() == "sessionid":
            return v
    try:
        data = json.loads(res["body"])
        if isinstance(data, dict):
            for key in ("SessionId", "PublicSessionId", "sessionId", "Token",
                        "AuthenticationToken", "LoginId"):
                if data.get(key):
                    return str(data[key])
        if isinstance(data, str) and len(data) < 300:
            return data.strip('"')
    except json.JSONDecodeError:
        pass
    return ""


def after_login(token: str) -> None:
    print(f"SESSION OK token={token[:70]}")
    auth = {"SessionId": token}
    for path in ("/api/SessionManagement/SessionInformation",
                 "/api/SessionManagement/ApplicationPermissions",
                 "/swagger/v1/swagger.json", "/swagger.json", "/help"):
        r = call("GET", path, headers=auth)
        print(f"GET {path} -> {r['status']} len={len(r['body'])}")
        if r["status"] == 200:
            print(f"  {r['body'][:1200]}")


def main() -> None:
    # C first: is the credential pair valid at all? (cheapest signal, no session)
    for wrap in ("credentialsDto", "validationCredentialsDto"):
        res = call("POST", "/api/SessionManagement/ValidateCredentials",
                   {wrap: {"UserName": USER, "Password": PASSWORD}})
        print(f"C ValidateCredentials[{wrap}] -> {res['status']} {res['body'][:200]}")

    # A. numeric-string AppKey
    for n in range(0, 23):
        res = call("POST", "/api/SessionManagement/LogIn",
                   {"credentialsDto": {"User": USER, "Password": PASSWORD, "AppKey": str(n)}})
        if res["status"] == 200:
            print(f"A LogIn AppKey='{n}' -> 200")
            after_login(token_of(res))
            return
        if res["status"] != 402:
            print(f"A LogIn AppKey='{n}' -> {res['status']} {res['body'][:180]}")
    print("A: all numeric-string AppKeys -> 402 AppKeyInvalid")

    # B. bootstrap token chain (key as name and as numeric string)
    for kv in ("ApiBackend", "Api", "Mobile", "15", "8", "7"):
        res = call("POST", "/api/SessionManagement/AuthenticationToken",
                   {"authenticationTokenRequestDto": {"ApplicationKey": kv}})
        print(f"B AuthenticationToken '{kv}' -> {res['status']} {res['body'][:200]}")
        tok = token_of(res)
        if res["status"] == 200 and tok:
            res2 = call("POST", "/api/SessionManagement/SignIn/AuthenticationToken",
                        {"authenticationTokenSignInDto": {"AuthenticationToken": tok}})
            print(f"B SignIn/AuthenticationToken -> {res2['status']} {res2['body'][:200]}")
            if res2["status"] == 200:
                after_login(token_of(res2))
                return

    # D. SignOut to release our own session (clean-up only, no ERP data).
    print("D: no handshake succeeded")


if __name__ == "__main__":
    main()
