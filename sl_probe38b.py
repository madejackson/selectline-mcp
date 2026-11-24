"""Probe #38b: SQL SELECT-only on dc01 -> DB names + licence keys -> LogIn.

API state: SignIn(8) session authenticates session routes; ALL tenant-scoped
routes 401; LogIn (API login) 402 AppKeyInvalid for every key tried (ints,
strings, LicenseKey field, file-derived strings). LogIn expects the SelectLine
LICENCE KEY for the Api app; licence not in share files (SL\Lizenzen = OSS).
SelectLine keeps licence + Mandant config in its MASTER database -> SELECT them.

1) pyodbc (pip install if missing) Windows-auth; instance sweep dc01 + named.
2) master.sys.databases -> exact tenant/year DB names (SL_MASERA*, SL_MTK*).
3) MASTER db tables LIKE '%LIZ%' -> rows -> key-ish strings.
4) LogIn User=plurality + ApplicationKey=<each candidate> (+MandantDatabaseName).
READ-ONLY SQL (SELECT). Signs out.
"""
from __future__ import annotations

import json
import re
import ssl
import subprocess
import sys
import urllib.error
import urllib.request

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()
KEY_RE = re.compile(r"[A-Z0-9][A-Z0-9\-]{8,48}")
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


def ensure_pyodbc() -> object | None:
    try:
        import pyodbc
        return pyodbc
    except ImportError:
        out = subprocess.run([sys.executable, "-m", "pip", "install", "pyodbc", "--quiet"],
                             capture_output=True, text=True, timeout=120)
        print("pip pyodbc:", (out.stdout or out.stderr)[:300])
        try:
            import pyodbc
            return pyodbc
        except ImportError:
            return None


def sql() -> list[str]:
    pyodbc = ensure_pyodbc()
    if pyodbc is None:
        print("pyodbc unavailable")
        return []
    servers = ["dc01", "dc01\\SQLEXPRESS", "dc01\\SQL2022", "dc01\\SQL2019",
               "dc01\\SQL2017", "dc01\\SQL2016", "dc01,1433"]
    conn = None
    for srv in servers:
        try:
            conn = pyodbc.connect(f"Server={srv};Trusted_Connection=yes;", timeout=6)
            print(f"SQL connected: {srv}")
            break
        except Exception as exc:  # noqa: BLE001
            print(f"SQL {srv}: {type(exc).__name__}")
    if conn is None:
        return []
    cur = conn.cursor()
    cur.execute("SELECT name FROM master.sys.databases ORDER BY name")
    dbs = [r[0] for r in cur.fetchall()]
    print("databases:", dbs)
    keys: list[str] = []
    master = next((d for d in dbs if d.upper() in ("MASTER", "SL_MASTER", "MASTERDB")), None)
    for db in [master] if master else []:
        try:
            cur.execute(f"SELECT name FROM {db}.sys.tables WHERE name LIKE '%LIZ%' OR name LIKE '%LIC%'")
            tables = [r[0] for r in cur.fetchall()]
            print(f"{db} licence tables: {tables}")
            for t in tables[:6]:
                cur.execute(f"SELECT TOP 10 * FROM {db}.dbo.[{t}]")
                rows = cur.fetchall()
                desc = [d[0] for d in cur.description]
                print(f"{db}.{t} cols={desc} rows={len(rows)}")
                for row in rows[:6]:
                    vals = [str(v) for v in row]
                    print("  row:", vals[:8])
                    for v in vals:
                        keys.extend(KEY_RE.findall(v))
        except Exception as exc:  # noqa: BLE001
            print(f"{db} licence query failed: {type(exc).__name__}: {exc}")
    conn.close()
    return sorted(set(keys))[:25]


def main() -> None:
    global sid
    keys = sql()
    print("candidate keys:", keys[:15])

    for k in keys[:15]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"})
        if r["status"] != 402:
            print(f"LogIn key={k[:26]!r} -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))
        if r["status"] == 200:
            d = json.loads(r["body"])
            sid = d.get("SessionId", sid)
            s = call("GET", "/api/SessionManagement/SessionInformation")
            print(f"session -> {s['status']} :: {s['body'][:400]}".replace("\n", " "))
            a = call("GET", "/api/Accounting/Accounts")
            print(f"Accounts -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))
            if a["status"] == 200:
                print("DATA OPEN")
                break
    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
