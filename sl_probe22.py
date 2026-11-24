"""Probe #22: use the RefreshToken JWT as Authorization bearer (probe19 bug).

probe19 looked for keys Jwt/JWT/Token -> jwt_len=0, so all Bearer combos were
skipped. SignIn actually returns {SessionId, RefreshToken, ForcePasswordChange};
the RefreshToken is a signed JWT (iss=selectline, unique_name=AI, app=Api).

Test on data routes: Bearer only, SessionId+Bearer, Bearer+TenantDatabaseName
header; and on session routes. Tenant binding PUT with bearer too.
READ-ONLY data; session-scoped PUT; signs out.
"""
from __future__ import annotations

import base64
import json
import ssl
import urllib.error
import urllib.request

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()
sid = ""
tok = ""


def call(method: str, path: str, body: dict | None = None, hdrs: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    h.update(hdrs or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(500).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    global sid, tok
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid, tok = d["SessionId"], d["RefreshToken"]
    try:
        claims = json.loads(base64.urlsafe_b64decode(tok.split(".")[1] + "=="))
        print(f"sid={sid[:12]} jwt claims={ {k: str(v)[:30] for k, v in claims.items()} }")
    except Exception as exc:  # noqa: BLE001
        print(f"sid={sid[:12]} tok_len={len(tok)} decode failed {type(exc).__name__}")

    bearer = {"Authorization": f"Bearer {tok}"}
    routes = ["/api/Accounting/Accounts", "/api/Customer/Customers", "/api/Article/Articles",
              "/api/SessionManagement/SessionInformation"]
    combos = {
        "Bearer only (no SessionId hdr)": {**bearer, "SessionId": ""},
        "Bearer + SessionId": bearer,
        "Bearer + tenant hdr": {**bearer, "TenantDatabaseName": "SL_MASERA"},
    }
    for label, hdrs in combos.items():
        clean = {k: v for k, v in hdrs.items() if v}
        for route in routes:
            r = call("GET", route, hdrs=clean)
            print(f"{label} GET {route} -> {r['status']} :: {r['body'][:180]}".replace("\n", " "))
            if r["status"] == 200:
                break
        if r["status"] == 200:
            break

    for tenant in ("SL_MASERA", "SL_MTK"):
        r = call("PUT", "/api/SessionManagement/SessionInformation",
                 {"TenantDatabaseName": tenant, "YearDatabaseName": None}, hdrs=bearer)
        print(f"PUT bearer {tenant} -> {r['status']} :: {r['body'][:160]}".replace("\n", " "))
        if r["status"] in (200, 204):
            a = call("GET", "/api/Accounting/Accounts", hdrs=bearer)
            print(f"  Accounts (bearer) -> {a['status']} :: {a['body'][:400]}".replace("\n", " "))
            if a["status"] == 200:
                c = call("GET", "/api/Customer/Customers", hdrs=bearer)
                print(f"  Customers -> {c['status']} :: {c['body'][:250]}".replace("\n", " "))
                break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
