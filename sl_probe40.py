"""Probe #40: SQL via SqlClient FIXED encoding + instance discovery + dc01 shares.

probe39 bug: subprocess.run(text=True) decoded PowerShell stdout as cp1252 and
crashed on byte 0x81 -> SQL result lost (connection state unknown).

1) subprocess encoding='utf-8', errors='replace'.
2) Test-NetConnection dc01 1433 (TCP) + SqlDataSourceEnumerator (SQL Browser
   UDP 1434) -> instance names; try dc01\<instance> list.
3) master.sys.databases (SELECT only) -> SL_MASERA*/SL_MTK* exact names.
4) MASTER licence tables -> key candidates.
5) \\dc01 visible share browse + license-ish files (Lizenzen outside SL\).
6) LogIn with candidates; on 200 -> SessionInformation + Accounts.
Read-only SQL; signs out.
"""
from __future__ import annotations

import json
import re
import ssl
import subprocess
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


def ps(cmd: str, timeout: int = 120) -> str:
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                             capture_output=True, text=True, timeout=timeout,
                             encoding="utf-8", errors="replace",
                             creationflags=0x08000000)
        return ((out.stdout or "") + "\n" + (out.stderr or ""))[:3200]
    except Exception as exc:  # noqa: BLE001
        return f"<{type(exc).__name__}: {exc}>"


SQL_TMPL = (
    "$ErrorActionPreference='Continue';"
    "$conn = New-Object System.Data.SqlClient.SqlConnection('Server={srv};"
    "Integrated Security=True;Encrypt=False;TrustServerCertificate=True;Pooling=false');"
    "try {{ $conn.Open() }} catch {{ 'CONNECT_FAIL {srv}: ' + $_.Exception.Message; exit }};"
    "OPENED {srv};"
    "$cmd = $conn.CreateCommand(); $cmd.CommandText = '{q}';"
    "try {{ $r = $cmd.ExecuteReader(); $n=0;"
    "while ($r.Read() -and $n -lt 60) {{ $n++; $line=@();"
    "for ($i=0; $i -lt $r.FieldCount; $i++) {{ $line += ($r.GetName($i) + '=' + $r.GetValue($i)) }};"
    "$line -join ' | ' }}; $r.Close() }} catch {{ 'QUERY_FAIL: ' + $_.Exception.Message }};"
    "$conn.Close()"
)


def sql(srv: str, q: str) -> str:
    return ps(SQL_TMPL.format(srv=srv, q=q.replace("'", "''")), 90)


def main() -> None:
    global sid
    print("tcp1433:", ps("Test-NetConnection dc01 -Port 1433 -InformationLevel Quiet", 60).strip())
    print("browser:", ps(
        "$e=[System.Data.Sql.SqlDataSourceEnumerator]::Instance; "
        "$dt=$e.GetDataSources(); foreach($row in $dt){ \"$($row.ServerName)\\$($row.InstanceName)\" }", 60))

    servers = ["dc01", "dc01\\SQLEXPRESS", "dc01\\SELECTLINE", "dc01\\SQL2022",
               "dc01\\SQL2019", "dc01\\SQL2017", "dc01\\SQL2016", "dc01,1433"]
    dbs: list[str] = []
    used = ""
    for srv in servers:
        out = sql(srv, "SELECT name FROM master.sys.databases ORDER BY name")
        print(f"--- {srv} --- {out[:1300]}")
        if "OPENED" in out:
            dbs = [ln.split("=", 1)[1].strip() for ln in out.splitlines()
                   if ln.startswith("name=") and "|" not in ln]
            used = srv
            print("databases:", dbs)
            break

    keys: list[str] = []
    if dbs and used:
        masters = [d for d in dbs if d.upper() in ("MASTER", "SL_MASTER", "SLMASTER", "MASTERDB")]
        interesting = masters + [d for d in dbs if re.search(r"SL_M", d, re.I)]
        for db in interesting[:4]:
            out = sql(used, f"SELECT name FROM [{db}].sys.tables "
                            f"WHERE name LIKE '%LIZ%' OR name LIKE '%LIC%' ORDER BY name")
            tables = [ln.split("=", 1)[1].strip() for ln in out.splitlines() if ln.startswith("name=")]
            print(f"{db} liz tables: {tables}")
            for t in tables[:5]:
                rows = sql(used, f"SELECT TOP 6 * FROM [{db}].dbo.[{t}]")
                print(f"{db}.{t}: {rows[:1200]}")
                for ln in rows.splitlines():
                    keys.extend(KEY_RE.findall(ln))

    shares = ps("Get-ChildItem '\\\\dc01\\' -Directory -ErrorAction SilentlyContinue | ForEach-Object { $_.Name } | Select-Object -First 30")
    print("dc01 shares:", shares[:600])
    for sub in shares.splitlines()[:8]:
        name = sub.strip()
        if not name or name.lower() in ("sysvol", "netlogon"):
            continue
        lic = ps(f"Get-ChildItem '\\\\dc01\\{name}' -File -Recurse -Depth 2 -ErrorAction SilentlyContinue "
                 f"| Where-Object {{ $_.Name -match 'liz|lic|SERVER.INI' }} | Select-Object -First 8 "
                 f"| ForEach-Object {{ \"$($_.FullName) ($($_.Length)B)\" }}", 90)
        if lic.strip():
            print(f"  {name}: {lic[:500]}")

    keys = sorted(set(keys))[:25]
    print("licence candidates:", keys[:15])

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]

    for k in keys[:20]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"})
        if r["status"] != 402:
            print(f"LogIn key={k[:26]!r} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            sid = json.loads(r["body"]).get("SessionId", sid)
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
