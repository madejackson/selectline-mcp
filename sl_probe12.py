"""Probe #12: select tenant ASERA / TK, then read a data route. READ-ONLY data; session PUT.

Known tenants (from Martin): ASERA (Asera AG), TK (Thermokon Sensortechnik Schweiz AG).
The API needs PUT /api/SessionManagement/SessionInformation {TenantDatabaseName,
YearDatabaseName} to bind a tenant to the session (SelectLine's own client does
exactly this; it is session-scoped, no ERP data is modified).

Year database names in SelectLine are usually "<tenant><year>" (e.g. ASERA2026);
this probe reads the share's SL\\Daten folders for real names, then tries
tenant/year combinations and a GET afterwards.
"""
from __future__ import annotations

import json
import os
import ssl
import urllib.error
import urllib.request

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
SHARE = r"\\dc01\selectline$"
CTX = ssl._create_unverified_context()
sid = ""


def call(method: str, path: str, body: dict | None = None) -> dict:
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        hdrs["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(20000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(700).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def dirs(base: str) -> list[str]:
    try:
        return sorted(e.name for e in os.scandir(base) if e.is_dir())
    except OSError as exc:
        return [f"<{exc.__class__.__name__}>"]


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login OK sid={sid[:12]}")

    print("SL dirs:", dirs(os.path.join(SHARE, "SL"))[:12])
    print("SL\\Daten dirs:", dirs(os.path.join(SHARE, "SL", "Daten"))[:20])
    for cand in ("Daten", "Mandanten", "SQL"):
        d = dirs(os.path.join(SHARE, "SL", cand))
        if d and not d[0].startswith("<"):
            print(f"SL\\{cand} dirs:", d[:20])

    tenants = ["ASERA", "TK", "asera", "tk", "Asera", "Thermokon", "THERMOKON"]
    years: list[str | None] = [None]
    for t in ("ASERA", "TK"):
        years += [f"{t}2026", f"{t}2025", f"{t}_2026", f"{t}.2026", "2026", "2025"]

    for tenant in tenants:
        for year in years:
            r = call("PUT", "/api/SessionManagement/SessionInformation",
                     {"TenantDatabaseName": tenant, "YearDatabaseName": year})
            note = f"tenant='{tenant}' year={year!r} -> {r['status']} :: {r['body'][:120]}".replace("\n", " ")
            if r["status"] in (200, 204):
                print("OK " + note)
                g = call("GET", "/api/Accounting/Accounts")
                print(f"  GET Accounts -> {g['status']} :: {g['body'][:350]}".replace("\n", " "))
                c = call("GET", "/api/Customer/Customers")
                print(f"  GET Customers -> {c['status']} :: {c['body'][:250]}".replace("\n", " "))
                s = call("GET", "/api/SessionManagement/SessionInformation")
                print(f"  session -> {s['status']} :: {s['body'][:400]}".replace("\n", " "))
                return
            if r["status"] not in (400, 404, 422):
                print("NO " + note)
        if tenant in ("TK", "tk"):
            break
    print("no tenant accepted")
    call("POST", "/api/SessionManagement/SignOut")


if __name__ == "__main__":
    main()
