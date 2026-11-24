"""Probe #16: bind tenant via the real DB name SL_MASERA (+ SL_MTK).

Martin: user has API permissions with tenant preselected as 'SL_MASERA' ->
SelectLine DB names are 'SL_M<tenant>'. probe12/15 used bare 'ASERA'/'TK',
which the server rejects (401).

Discovers real names from \\dc01\selectline$\SL\SQL (*.mdf), then PUTs
TenantDatabaseName/YearDatabaseName and GETs a data route. READ-ONLY data.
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
        return {"status": e.code, "body": e.read(600).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def scan() -> list[str]:
    found: list[str] = []
    for sub in ("SQL", "Daten", "", "Mandanten", "Datenbanken"):
        base = os.path.join(SHARE, "SL", sub) if sub else os.path.join(SHARE, "SL")
        try:
            entries = os.scandir(base)
        except OSError:
            continue
        with entries:
            for e in entries:
                n = e.name
                if e.is_file() and n.lower().endswith((".mdf", ".ldf", ".bak")):
                    found.append(n)
                elif e.is_dir() and ("SL_" in n.upper() or "MANDANT" in n.upper()):
                    found.append(f"[dir] {sub}/{n}")
        if sub == "SQL":
            break
    return sorted(set(found))[:60]


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login OK sid={sid[:12]}")

    print("share scan:", " | ".join(scan())[:900])

    tenants = ["SL_MASERA", "SL_MTK", "SL_MAsEra", "SL_M_TK", "SL_MASERA ", "MASERA", "SL_MTK "]
    years = [None, "SL_MASERA2026", "SL_MASERA2025", "SL_MASERA2024", "SL_MTK2026", "SL_MTK2025",
             "2026", "2025", "SL_MASERA2026 "]
    for tenant in tenants:
        for year in years:
            r = call("PUT", "/api/SessionManagement/SessionInformation",
                     {"TenantDatabaseName": tenant, "YearDatabaseName": year})
            line = f"PUT tenant={tenant!r} year={year!r} -> {r['status']} :: {r['body'][:120]}".replace("\n", " ")
            if r["status"] in (200, 204):
                print("SUCCESS " + line)
                g = call("GET", "/api/Accounting/Accounts")
                print(f"  Accounts -> {g['status']} :: {g['body'][:400]}".replace("\n", " "))
                c = call("GET", "/api/Customer/Customers")
                print(f"  Customers -> {c['status']} :: {c['body'][:250]}".replace("\n", " "))
                s = call("GET", "/api/SessionManagement/SessionInformation")
                print(f"  session -> {s['status']} :: {s['body'][:500]}".replace("\n", " "))
                call("POST", "/api/SessionManagement/SignOut")
                return
            print(line)
    call("POST", "/api/SessionManagement/SignOut")
    print("no tenant bound")


if __name__ == "__main__":
    main()
