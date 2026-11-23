"""SelectLine handshake probe #4 - full 402 details + share license data. READ-ONLY.

att_13/att_14 established:
  * base https://dc01:39104 (no /slmobileApi prefix)
  * POST /api/SessionManagement/LogIn binds {"credentialsDto": {...}}
  * AppKey binder wants a JSON string; enum-name strings bind (402 AppKeyInvalid
    = server-side license check), numeric strings break deserialization (400)

This probe prints the FULL response body for every enum-name AppKey (the Detail
field may name the allowed keys), and never sends ForceSignOut... (kills sessions).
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
                    "body": r.read(40000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "headers": dict(e.headers), "body": e.read(4000).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "headers": {}, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    keys = ["Server", "Erp", "Accounting", "Wages", "ItemManager", "PcCashDesk",
            "CashJournal", "Mobile", "Api", "Bde", "Mde", "Shopware", "Shipping",
            "Production", "Crm", "ApiBackend", "ModuleService", "Shopify",
            "ComErp", "ComAccounting", "ComWages", "Dms", "Dashboard"]
    for key in keys:
        res = call("POST", "/api/SessionManagement/LogIn",
                   {"credentialsDto": {"User": USER, "Password": PASSWORD, "AppKey": key}})
        body = res["body"].replace("\n", " ")
        print(f"{key:14s} -> {res['status']} :: {body[:400]}")
        if res["status"] == 200:
            print("LOGIN OK - headers:", {k: v for k, v in res["headers"].items() if k.lower() in ("sessionid", "set-cookie")})
            token = ""
            for k, v in res["headers"].items():
                if k.lower() == "sessionid":
                    token = v
            try:
                data = json.loads(res["body"])
                token = token or str(data.get("SessionId") or data.get("sessionid") or data.get("Token") or data)
            except json.JSONDecodeError:
                token = token or res["body"][:200]
            print(f"token: {token[:120]}")
            for path in ("/api/SessionManagement/SessionInformation", "/swagger/v1/swagger.json", "/swagger.json"):
                r = call("GET", path, headers={"SessionId": token})
                print(f"GET {path} -> {r['status']} len={len(r['body'])}")
                if r["status"] == 200:
                    print(r["body"][:1500])
            return
    print("no AppKey produced 200")


if __name__ == "__main__":
    main()
