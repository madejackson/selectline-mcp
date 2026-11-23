"""Probe the SelectLine Mobile API session handshake. READ-ONLY.

The API answers `WWW-Authenticate: SessionId`. From its own metadata:
  POST /api/SessionManagement/LogIn   (LogInCredentialsDto: User, Password, AppKey)
  GET  /api/SessionManagement/SessionInformation  -> tenants (AccountingTenantDto)
  GET  /swagger/v1/swagger.json                   -> the API document

This script performs only the login handshake and GETs. It deliberately does
NOT send ForceSignOutMyOtherApplicationSessions (that would end other live
sessions) and does NOT call PUT/POST on any data route.

    python sl_login_probe.py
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
    url = BASE + path
    data = None if body is None else json.dumps(body).encode()
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    hdrs.update(headers or {})
    req = urllib.request.Request(url, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=30, context=CTX) as r:
            raw = r.read(200000)
            return {
                "status": r.status,
                "headers": dict(r.headers),
                "body": raw[:20000].decode("utf-8", "replace"),
            }
    except urllib.error.HTTPError as e:
        return {"status": e.code, "headers": dict(e.headers), "body": e.read(2000).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "headers": {}, "body": f"{type(e).__name__}: {e}"}


def brief(res: dict, label: str, show_body: int = 500) -> None:
    hdr = {k: v for k, v in res["headers"].items() if k.lower() in ("sessionid", "set-cookie", "www-authenticate", "content-type")}
    print(f"{label}: status={res['status']} headers={hdr}")
    print(f"  body[:{show_body}]: {res['body'][:show_body]}")


def main() -> None:
    app_keys = {"Server": 0, "Erp": 1, "Accounting": 2, "Wages": 3, "ItemManager": 4,
                "PcCashDesk": 5, "CashJournal": 6, "Mobile": 7, "Api": 8, "ApiBackend": 15}
    for name, key in app_keys.items():
        res = call("POST", "/api/SessionManagement/LogIn", {"User": USER, "Password": PASSWORD, "AppKey": key})
        print(f"LogIn AppKey={name}({key}) -> {res['status']}")
        if res["status"] == 200:
            brief(res, "  response", 1200)
            token = ""
            for k, v in res["headers"].items():
                if k.lower() == "sessionid":
                    token = v
            body = res["body"]
            try:
                data = json.loads(body)
                for k in ("SessionId", "PublicSessionId", "sessionId", "Token", "LoginId"):
                    if isinstance(data, dict) and data.get(k):
                        token = str(data[k])
                        print(f"  token from body field {k}")
            except json.JSONDecodeError:
                pass
            if token:
                print(f"  token: {token[:60]}")
                auth = {"SessionId": token}
                for p in ("/api/SessionManagement/SessionInformation",
                          "/api/SessionManagement/ApplicationPermissions",
                          "/swagger/v1/swagger.json", "/swagger.json", "/help"):
                    r2 = call("GET", p, headers=auth)
                    print(f"  GET {p} -> {r2['status']} len={len(r2['body'])}")
                    if r2["status"] == 200:
                        print(f"    {r2['body'][:700]}")
            return
        else:
            brief(res, "  detail", 300)

    # No login succeeded: probe swagger unauthenticated at both bases.
    for base in ("/swagger/v1/swagger.json", "/swagger.json", "/help"):
        print(f"unauth GET {base} -> {call('GET', base)['status']}")


if __name__ == "__main__":
    main()
