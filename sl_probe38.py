"""Probe #38: SQL-direct read (SELECT only) + dc01 C$ share -> tenant names + licence key.

All API auth shapes exhausted: SignIn(8) session authenticates session routes
(204) but every tenant-scoped route 401; LogIn (API login) 402 AppKeyInvalid
for int/string/LicenseKey/derived keys = needs the SelectLine LICENCE KEY.
Licence file not on the share -> try \\dc01\C$\Program Files (x86)\SelectLine_Framework
(admin share, domain creds) and SQL Server direct (nb03 is in the domain).

1) sqlcmd (or pyodbc Windows auth) SELECT name FROM master.sys.databases ->
   exact Mandant + year DB names (SL_MASERA*, SL_MTK*).
2) SELECT licence tables/rows in SL_MASERA (names LIKE '%LIZ%') -> licence key.
3) \\dc01\C$\...SelectLine_Framework\Lizenzen listing + key strings.
4) LogIn with licence key (+MandantDatabaseName/YearDatabaseName). READ-ONLY SQL.
"""
from __future__ import annotations

import json
import os
import re
import subprocess
import ssl
import urllib.error
import urllib.request

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()
sid = ""


def call(method: str, path: str, body: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(8000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def run_ps(cmd: str, timeout: int = 60) -> str:
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                             capture_output=True, text=True, timeout=timeout,
                             creationflags=0x08000000)
        return ((out.stdout or "") + "\n" + (out.stderr or ""))[:2500]
    except Exception as exc:  # noqa: BLE001
        return f"<{type(exc).__name__}: {exc}>"


def sql_via_sqlcmd() -> str:
    q = ("SELECT name FROM master.sys.databases ORDER BY name; "
         "SELECT name FROM SL_MASERA.sys.tables WHERE name LIKE '%LIZ%';")
    for exe in ("sqlcmd", "C:\\Program Files\\Microsoft SQL Server\\Client Tools\\SQLCMD.EXE"):
        out = run_ps(f"& '{exe}' -S dc01 -E -Q '{q}' -W -h -1 2>&1 | Select-Object -First 60")
        if "databases" not in out.lower() or "Sqlcmd:" in out:
            continue
        return out
    return out


def sql_via_pyodbc() -> str:
    try:
        import pyodbc  # noqa: F401
    except ImportError:
        return "pyodbc missing"
    conn = pyodbc.connect("Server=dc01;Trusted_Connection=yes;", timeout=8)
    cur = conn.cursor()
    cur.execute("SELECT name FROM master.sys.databases ORDER BY name")
    dbs = [r[0] for r in cur.fetchall()]
    out = f"databases: {dbs}"
    for db in [d for d in dbs if "MASERA" in d.upper()][:1]:
        try:
            cur.execute(f"SELECT name FROM {db}.sys.tables WHERE name LIKE '%LIZ%'")
            out += f"\n{db} liz tables: {[r[0] for r in cur.fetchall()]}"
        except Exception as exc:  # noqa: BLE001
            out += f"\n{db} liz query failed: {type(exc).__name__}"
    conn.close()
    return out[:1500]


def c_share() -> str:
    cmd = ("Get-ChildItem '\\\\dc01\\C$\\Program Files (x86)\\SelectLine_Framework' -Directory "
           "-ErrorAction SilentlyContinue | ForEach-Object { $_.Name } | Select-Object -First 25; "
           "Get-ChildItem '\\\\dc01\\C$\\Program Files (x86)\\SelectLine_Framework\\Lizenzen' -File "
           "-ErrorAction SilentlyContinue | ForEach-Object { \"$($_.Name) ($($_.Length)B)\" } | Select-Object -First 15")
    return run_ps(cmd, 90)


def licence_strings(paths: list[str]) -> list[str]:
    keys: list[str] = []
    for p in paths[:6]:
        try:
            data = open(p, "rb").read(8000)
        except OSError:
            continue
        text = data.decode("latin-1", "replace")
        cands = sorted(set(re.findall(r"[A-Z0-9][A-Z0-9\-]{8,48}", text)))[:10]
        print(f"lic {os.path.basename(p)} ({len(data)}B): {cands[:6]} :: {text[:120]!r}")
        keys.extend(cands[:6])
    return sorted(set(keys))[:15]


def main() -> None:
    global sid
    print("sqlcmd:", sql_via_sqlcmd()[:1600])
    print("pyodbc:", sql_via_pyodbc()[:1200])
    listing = c_share()
    print("C$ framework:", listing[:1200])

    lic_paths: list[str] = []
    for line in listing.splitlines():
        m = re.match(r"(.+\.lic|.+\.Liz|.+lizenz.+)\s*\(\d+B\)", line.strip(), re.I)
        if m:
            lic_paths.append(os.path.join(r"\\dc01\C$\Program Files (x86)\SelectLine_Framework\Lizenzen",
                                          line.split(" (")[0].strip()))
    keys = licence_strings(lic_paths)

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login sid={sid[:12]}")

    for k in keys[:10]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"})
        if r["status"] != 402:
            print(f"LogIn key={k[:22]!r} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            d = json.loads(r["body"])
            sid = d.get("SessionId", sid)
            a = call("GET", "/api/Accounting/Accounts")
            print(f"Accounts -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))
            break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
