"""Probe #21: LoginId == SessionId, passed as query param / header.

SignIn Api(8) -> {SessionId, RefreshToken, ForcePasswordChange}. No LoginId field,
yet the API metadata wants LoginId on GET/PUT SessionInformation. Hypothesis:
LoginId is the SessionId. Every data route401s with the SessionId header only.

Test: GET/PUT SessionInformation with ?LoginId=<sid> (+ header LoginId), tenant
SL_MASERA / SL_MTK, then GET a data route. Also the IIS base /slmobileApi.
READ-ONLY data; session-scoped PUT; signs out.
"""
from __future__ import annotations

import json
import ssl
import urllib.error
import urllib.request
from urllib.parse import urlencode

BASE = "https://dc01:39104"
IIS = "https://dc01/slmobileApi"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()
sid = ""


def call(base: str, method: str, path: str, body: dict | None = None,
         hdrs: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    h.update(hdrs or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(base + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(500).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def main() -> None:
    global sid
    res = call(BASE, "POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid = d["SessionId"]
    q = urlencode({"LoginId": sid})
    print(f"login sid={sid[:16]} (used as LoginId)")

    variants = [
        ("query only", BASE, f"/api/SessionManagement/SessionInformation?{q}", None),
        ("header LoginId", BASE, "/api/SessionManagement/SessionInformation", {"LoginId": sid}),
        ("query+LoginId hdr", BASE, f"/api/SessionManagement/SessionInformation?{q}", {"LoginId": sid}),
        ("IIS query", IIS, f"/api/SessionManagement/SessionInformation?{q}", None),
    ]
    for label, base, path, hdrs in variants:
        r = call(base, "GET", path, hdrs=hdrs)
        print(f"GET [{label}] -> {r['status']} :: {r['body'][:300]}".replace("\n", " "))

    for tenant in ("SL_MASERA", "SL_MTK"):
        for year in (None, "SL_MASERA2026", "SL_MTK2026"):
            r = call(BASE, "PUT", f"/api/SessionManagement/SessionInformation?{q}",
                     {"TenantDatabaseName": tenant, "YearDatabaseName": year},
                     hdrs={"LoginId": sid})
            print(f"PUT ?LoginId {tenant} year={year!r} -> {r['status']} :: {r['body'][:150]}".replace("\n", " "))
            if r["status"] in (200, 204):
                s = call(BASE, "GET", f"/api/SessionManagement/SessionInformation?{q}", hdrs={"LoginId": sid})
                print(f"  session -> {s['status']} :: {s['body'][:600]}".replace("\n", " "))
                a = call(BASE, "GET", "/api/Accounting/Accounts")
                print(f"  Accounts -> {a['status']} :: {a['body'][:400]}".replace("\n", " "))
                if a["status"] == 200:
                    c = call(BASE, "GET", "/api/Customer/Customers")
                    print(f"  Customers -> {c['status']} :: {c['body'][:250]}".replace("\n", " "))
                    call(BASE, "POST", "/api/SessionManagement/SignOut")
                    return
    call(BASE, "POST", "/api/SessionManagement/SignOut")
    print("LoginId-as-SessionId did not open tenant data")


if __name__ == "__main__":
    main()
