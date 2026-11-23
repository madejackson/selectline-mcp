"""Probe #7: which ApplicationKey grants data routes. READ-ONLY (GETs + logins).

att_15: SignIn Api(8) -> SessionId OK; SessionInformation 204; Accounting/Accounts
401 even with session. Hypothesis: data routes require a session for a licensed
application (Mobile/Erp), not Api. Log in per key, then GET two sample routes.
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
        with urllib.request.urlopen(req, timeout=20, context=CTX) as r:
            return {"status": r.status, "body": r.read(15000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(600).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    routes = ("/api/Accounting/Accounts", "/api/Article/Articles", "/api/Customer/Customers")
    for key in (7, 1, 2, 0, 15, 8):
        res = call("POST", "/api/SessionManagement/SignIn",
                   {"User": USER, "Password": PASSWORD, "ApplicationKey": key, "ComputerName": "nb03"})
        if res["status"] != 200:
            print(f"SignIn key={key} -> {res['status']} {res['body'][:120]}")
            continue
        sid = json.loads(res["body"])["SessionId"]
        print(f"SignIn key={key} OK sid={sid[:12]}")
        for path in routes:
            r = call("GET", path, sid=sid)
            print(f"  GET {path} -> {r['status']} :: {r['body'][:180]}")
        # tenant info with this session
        r = call("GET", "/api/SessionManagement/SessionInformation", sid=sid)
        print(f"  GET SessionInformation -> {r['status']} :: {r['body'][:250]}")


if __name__ == "__main__":
    main()
