"""Probe #8: what is the Api(8) session allowed to read? READ-ONLY (GETs).

probe7: only ApplicationKey 8 (Api) logs in; 7/1/2/0/15 -> 401
MissingApplicationPermission. With the Api session, session routes answer
(SessionInformation 204) but data routes 401 MissingAuthentication. This probe
reads the permission + tenant routes that need no active tenant, to show exactly
what the Api app may read and which tenants exist.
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


def call(method: str, path: str, sid: str = "") -> dict:
    hdrs = {"Accept": "application/json"}
    if sid:
        hdrs["SessionId"] = sid
    req = urllib.request.Request(BASE + path, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=20, context=CTX) as r:
            return {"status": r.status, "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(800).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    res = call("POST", "/api/SessionManagement/SignIn",
               sid="")  # POST below
    # login (allowlisted handshake only)
    data = json.dumps({"User": USER, "Password": PASSWORD, "ApplicationKey": 8,
                       "ComputerName": "nb03"}).encode()
    req = urllib.request.Request(BASE + "/api/SessionManagement/SignIn", data=data,
                                 headers={"Content-Type": "application/json"}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=20, context=CTX) as r:
            sid = json.loads(r.read())["SessionId"]
    except Exception as e:  # noqa: BLE001
        print(f"login failed: {e}")
        return
    print(f"login OK sid={sid[:12]}")

    paths = ("/api/SessionManagement/ApplicationPermissions",
             "/api/SessionInformation/ApplicationPermissions/Api",
             "/api/SessionManagement/ConnectedUsers",
             "/api/SessionManagement/IsSignOutQueued",
             "/api/CloudServices/Tenants",
             "/api/SampleTenants",
             "/api/Accounting/Tenants",
             "/api/Accounting/Accounts")
    for path in paths:
        r = call("GET", path, sid=sid)
        body = r["body"][:400].replace("\n", " ")
        print(f"GET {path} -> {r['status']} len={len(r['body'])} :: {body}")


if __name__ == "__main__":
    main()
