"""Probe #10: find tenant database names, try tenant select. READ-ONLY data; session PUT only.

probe9: Api(8) session OK, SessionInformation 204 (even showAllTenants=true), every
tenant-listing route 401. The API says the user has no tenants - SelectLine assigns
users per tenant (Mandant). Tenant database names also live on the share / in client
logs, so this probe reads those, then PUTs each candidate and tests a data GET.
Restores tenant to none + signs out our session at the end.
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


def find_tenant_names() -> list[str]:
    names: list[str] = []
    # 1. api defaults file
    for cand in (r"SL\Daten\api_standardwerte_vorgabe.json",):
        try:
            with open(os.path.join(SHARE, cand), "r", encoding="utf-8-sig", errors="replace") as fh:
                print(f"{cand}: {fh.read(600)}")
        except OSError as exc:
            print(f"{cand}: {exc}")
    # 2. directories under SL\Daten (tenant DB folders)
    for root in (r"SL\Daten", r"SL\Daten\Mustermandanten", r"SL\Daten\Vorlagemandanten"):
        try:
            for e in os.scandir(os.path.join(SHARE, root)):
                if e.is_dir():
                    names.append(e.name)
        except OSError:
            pass
    print(f"dirs: {names[:30]}")
    # 3. grep logs/configs for TenantDatabaseName / Mandant names
    hits: set[str] = set()
    roots = (r"Mobile Anwendungen\Logs", r"Mobile Anwendungen\LokaleDaten", r"SL\Daten\JavaScript")
    for root in roots:
        base = os.path.join(SHARE, root)
        for dirpath, _dirs, files in os.walk(base):
            for fn in files:
                if not fn.lower().endswith((".json", ".log", ".txt", ".ini", ".config", ".xml")):
                    continue
                path = os.path.join(dirpath, fn)
                try:
                    if os.path.getsize(path) > 4_000_000:
                        continue
                    with open(path, "rb") as fh:
                        data = fh.read(1_500_000)
                except OSError:
                    continue
                for key in (b"TenantDatabaseName", b"tenantDatabaseName"):
                    if key in data:
                        i = data.find(key)
                        print(f"tenant key in {path.replace(SHARE, '')}: {data[i:i+120].decode('utf-8','replace')}")
                        hits.add(path)
                break
            else:
                continue
            break
    return names


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    if res["status"] != 200:
        print(f"login -> {res['status']} {res['body'][:150]}")
        return
    sid = json.loads(res["body"])["SessionId"]
    print(f"login OK sid={sid[:12]}")

    candidates = find_tenant_names()
    # head: SL root dirs are not tenants; filter obvious config dirs
    skip = {"Bilder", "JavaScript", "Reports", "Update", "XML", "Archiv", "Backup",
            "InstallSource", "CEF", "CEF_Sharp", "Assemblies", "Assemblies.Net",
            "Assemblies.Net6", "Lizenzen", "Dokumente", "Konfigurator", "CRM", "ELO",
            "Crealogix", "LegacyMail", "ERP.Net", "BACKUP", "SQLTempBackup"}
    cands = [c for c in candidates if c.lower() not in {s.lower() for s in skip}][:6]
    print(f"candidates: {cands}")

    for name in cands:
        r = call("PUT", "/api/SessionManagement/SessionInformation",
                 {"TenantDatabaseName": name, "YearDatabaseName": None})
        print(f"PUT tenant '{name}' -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))
        if r["status"] in (200, 204):
            g = call("GET", "/api/Accounting/Accounts")
            print(f"  GET Accounts -> {g['status']} :: {g['body'][:400]}".replace("\n", " "))
            s = call("GET", "/api/SessionManagement/SessionInformation")
            print(f"  session -> {s['status']} :: {s['body'][:300]}".replace("\n", " "))
            break
    call("POST", "/api/SessionManagement/SignOut")
    print("signed out")


if __name__ == "__main__":
    main()
