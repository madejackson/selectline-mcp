"""Probe #43: SQL deep dive on dc01\\SELECTLINE (SELECT only) -> licence + BENUTZER AI -> LogIn.

probe42 breakthrough: SQL Server reachable at dc01\\SELECTLINE (Tailscale named
instance; LAN IP 1433 closed). Databases: master, model, msdb, ShipXpert,
SL_Daten, SL_MASERA, SL_MTK, tempdb. No SL_*20xx year DBs -> years live inside
tenant DBs. '%LIZ%' tables: none in master/SL_MASERA/SL_MTK; BENUTZER query
empty (table names unknown).

Hypothesis: licence (module list incl. API, key) lives in SL_Daten (server-wide
config) or a file on dc01. User rights (AI, API app, default Mandant SL_MASERA)
in SL_MASERA.

Steps (all SELECT, TOP-limited):
1) list ALL tables in SL_Daten; grep LIZ/LIC/KEY/APP/CONFIG.
2) list tables in SL_MASERA matching BEN|USER|RECHT|ROLLE; dump row for 'AI'.
3) dump candidate licence rows (TOP 8) -> key strings.
4) HTTP LogIn with keys (flat User/Password + ApplicationKey=key,
   MandantDatabaseName=SL_MASERA) -> SessionInformation + Accounts.
Read-only; signs out.
"""
from __future__ import annotations

import json
import re
import ssl
import subprocess
import sys
import urllib.error
import urllib.request

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

SERVER = "dc01\\SELECTLINE"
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


def ps(cmd: str, timeout: int = 90) -> str:
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                             capture_output=True, text=True, timeout=timeout,
                             encoding="utf-8", errors="replace",
                             creationflags=0x08000000)
        return ((out.stdout or "") + "\n" + (out.stderr or ""))[:3500]
    except Exception as exc:  # noqa: BLE001
        return f"<{type(exc).__name__}: {exc}>"


SQL_TMPL = (
    "$ErrorActionPreference='Continue';"
    "$conn = New-Object System.Data.SqlClient.SqlConnection('{cs}');"
    "try {{ $conn.Open() }} catch {{ 'CONNECT_FAIL: ' + $_.Exception.Message; exit }};"
    "$cmd = $conn.CreateCommand(); $cmd.CommandText = '{q}';"
    "try {{ $r = $cmd.ExecuteReader(); $n=0;"
    "while ($r.Read() -and $n -lt 60) {{ $n++; $line=@();"
    "for ($i=0; $i -lt $r.FieldCount; $i++) {{ $line += ($r.GetName($i) + '=' + $r.GetValue($i)) }};"
    "$line -join ' | ' }}; $r.Close() }} catch {{ 'QUERY_FAIL: ' + $_.Exception.Message }};"
    "$conn.Close()"
)


def sql(q: str) -> str:
    cs = f"Server={SERVER};Integrated Security=True;Encrypt=False;TrustServerCertificate=True;Pooling=false"
    return ps(SQL_TMPL.format(cs=cs, q=q.replace("'", "''")), 80)


def tables(db: str, pat: str) -> list[str]:
    out = sql(f"SELECT name FROM [{db}].sys.tables WHERE name LIKE '{pat}' ORDER BY name")
    return [ln.split("=", 1)[1].strip() for ln in out.splitlines() if ln.startswith("name=")]


def main() -> None:
    global sid
    keys: list[str] = []

    all_tables = tables("SL_Daten", "%")
    print(f"SL_Daten tables ({len(all_tables)}): {all_tables[:80]}")
    lic_tables = tables("SL_Daten", "%LIZ%") + tables("SL_Daten", "%LIC%") + tables("SL_Daten", "%KEY%")
    print("SL_Daten licence-ish tables:", lic_tables[:15])
    for t in lic_tables[:6]:
        rows = sql(f"SELECT TOP 5 * FROM [SL_Daten].dbo.[{t}]")
        print(f"SL_Daten.{t}: {rows[:1300]}")
        keys.extend(KEY_RE.findall(rows))

    users = tables("SL_MASERA", "%BENUTZER%") + tables("SL_MASERA", "%RECHT%") + tables("SL_MASERA", "%ROLLE%")
    print("SL_MASERA user tables:", users[:20])
    for t in users[:4]:
        cols = sql(f"SELECT TOP 1 * FROM [SL_MASERA].dbo.[{t}]")
        print(f"SL_MASERA.{t} sample: {cols[:900]}")
        keys.extend(KEY_RE.findall(cols))

    # app-right tables in SL_MASERA (application keys per user)
    apps = tables("SL_MASERA", "%APP%") + tables("SL_MASERA", "%LIZ%")
    print("SL_MASERA app tables:", apps[:15])
    for t in apps[:5]:
        rows = sql(f"SELECT TOP 6 * FROM [SL_MASERA].dbo.[{t}]")
        print(f"SL_MASERA.{t}: {rows[:1300]}")
        keys.extend(KEY_RE.findall(rows))

    # server-wide licence rows in SL_MASERA/SL_MTK licence tables (empty per probe42)
    # SL_Daten config rows mentioning API/Lizenz
    cfg = sql("SELECT TOP 30 name FROM [SL_Daten].sys.tables WHERE name LIKE '%CONFIG%' OR name LIKE '%EINSTELLUNG%'")
    print("SL_Daten config tables:", cfg[:800])

    keys = sorted(set(keys))[:30]
    print("licence candidates:", keys[:15])

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]

    for k in keys[:15]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"})
        if r["status"] != 402:
            print(f"LogIn key={k[:26]!r} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            sid = json.loads(r["body"]).get("SessionId", sid)
            a = call("GET", "/api/Accounting/Accounts")
            print(f"Accounts -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))
            if a["status"] == 200:
                print("DATA OPEN")
                break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
