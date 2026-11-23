"""SelectLine handshake probe #6 - after login: tenants + a real GET. READ-ONLY.

att_15 cracked it: POST /api/SessionManagement/SignIn with FLAT body
{"User","Password","ApplicationKey":<int>,"ComputerName"} -> 200 {"SessionId":...}
SessionId header auth works; GET SessionInformation -> 204 (no tenant selected).

This probe lists tenants via GETs only and shows a sample data GET to confirm
the 424 tenant rule. No PUT, no tenant selection, no writes.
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


def call(method: str, path: str, body: dict | None = None, sid: str = "") -> dict:
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        hdrs["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            raw = r.read(30000)
            return {"status": r.status, "body": raw.decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(1200).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    if res["status"] != 200:
        print(f"login -> {res['status']} {res['body'][:200]}")
        return
    sid = json.loads(res["body"])["SessionId"]
    print(f"login OK sid={sid[:16]}")

    for path in ("/api/SessionManagement/SessionInformation",
                 "/api/Accounting/Tenants",
                 "/api/SampleTenants",
                 "/api/SessionManagement/ConnectedUsers",
                 "/api/SessionManagement/ApplicationPermissions",
                 "/api/SessionInformation/ApplicationPermissions/Api",
                 "/swagger/v1/swagger.json",
                 "/api/Accounting/Accounts",
                 "/api/Article/Articles"):
        r = call("GET", path, sid=sid)
        body = r["body"][:420].replace("\n", " ")
        print(f"GET {path} -> {r['status']} len={len(r['body'])} :: {body}")


if __name__ == "__main__":
    main()
