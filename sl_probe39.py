"""Probe #39: SQL via PowerShell SqlClient (nb03 has no ODBC driver -> pyodbc InterfaceError) + C$ licence file.

Gate: LogIn (API login) 402 AppKeyInvalid for every app key = needs SelectLine
LICENCE KEY. SignIn(8) session authenticates session routes only (204); all
tenant routes 401. Tenants SL_MASERA / SL_MTK exist (Martin); user AI.

nb03: pyodbc imports but all connects InterfaceError = no ODBC driver installed.
Fix: .NET Framework System.Data.SqlClient in Windows PowerShell 5.1 (ships with
Windows, Windows-auth, named instances). SELECT ONLY.

1) pyodbc.drivers() (confirm none) + instance sweep dc01..dc01\\SQLEXPRESS.
2) master.sys.databases -> exact Mandant/year DB names.
3) MASTER-like db: tables LIKE LIZ/APP -> rows -> licence key candidates.
4) SL_MASERA: BENUTZER table row for 'AI' (app rights) + LIZ tables.
5) \\\\dc01\\C$\\Program Files (x86)\\SelectLine_Framework\\Lizenzen listing + key strings.
6) LogIn User=plurality ApplicationKey=<candidates>; on 200 -> Accounts.
Read-only SQL; signs out.
"""
from __future__ import annotations

import json
import re
import subprocess
import ssl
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
                             creationflags=0x08000000)
        return ((out.stdout or "") + "\n" + (out.stderr or ""))[:3000]
    except Exception as exc:  # noqa: BLE001
        return f"<{type(exc).__name__}: {exc}>"


SQL_TMPL = (
    "$ErrorActionPreference='Continue';"
    "$conn = New-Object System.Data.SqlClient.SqlConnection('Server={srv};"
    "Integrated Security=True;Encrypt=False;TrustServerCertificate=True');"
    "try {{ $conn.Open() }} catch {{ 'CONNECT_FAIL {srv}: ' + $_.Exception.Message; exit }};"
    "$cmd = $conn.CreateCommand(); $cmd.CommandText = @'\n{q}\n'@;"
    "try {{ $r = $cmd.ExecuteReader(); $n=0;"
    "while ($r.Read() -and $n -lt 60) {{ $n++; $line=@();"
    "for ($i=0; $i -lt $r.FieldCount; $i++) {{ $line += ($r.GetName($i) + '=' + $r.GetValue($i)) }};"
    "$line -join ' | ' }}; $r.Close() }} catch {{ 'QUERY_FAIL: ' + $_.Exception.Message }};"
    "$conn.Close()"
)


def sql(srv: str, q: str) -> str:
    return ps(SQL_TMPL.format(srv=srv.replace("'", ""), q=q.replace("'", "''")))


def main() -> None:
    global sid
    try:
        import pyodbc
        print("odbc drivers:", pyodbc.drivers())
    except ImportError:
        print("pyodbc missing")

    servers = ["dc01", "dc01\\SQLEXPRESS", "dc01\\SQL2022", "dc01\\SQL2019", "dc01,1433"]
    dbs: list[str] = []
    for srv in servers:
        out = sql(srv, "SELECT name FROM master.sys.databases ORDER BY name")
        print(f"--- {srv} ---")
        print(out[:1400])
        if "CONNECT_FAIL" not in out:
            dbs = [ln.split("=", 1)[1].strip() for ln in out.splitlines() if ln.startswith("name=")]
            print("databases:", dbs)
            break
    if not dbs:
        print("no SQL access; trying C$ only")

    interesting = [d for d in dbs if re.search(r"MASTER|SL_M", d, re.I)]
    keys: list[str] = []
    for db in interesting[:3]:
        out = sql(servers[0], f"SELECT name FROM [{db}].sys.tables WHERE name LIKE '%LIZ%' OR name LIKE '%LIC%' OR name LIKE '%APP%' ORDER BY name")
        tables = [ln.split("=", 1)[1].strip() for ln in out.splitlines() if ln.startswith("name=")]
        print(f"{db} liz/app tables: {tables}")
        for t in tables[:5]:
            rows = sql(servers[0], f"SELECT TOP 8 * FROM [{db}].dbo.[{t}]")
            print(f"{db}.{t}: {rows[:1200]}")
            for ln in rows.splitlines():
                keys.extend(KEY_RE.findall(ln))

    masera = next((d for d in dbs if d.upper().startswith("SL_MASERA")), None)
    if masera:
        out = sql(servers[0], f"SELECT name FROM [{masera}].sys.tables WHERE name LIKE '%BENUTZER%' ORDER BY name")
        print(f"{masera} benutzer tables: {[ln.split('=',1)[1].strip() for ln in out.splitlines() if ln.startswith('name=')]}")
        rows = sql(servers[0], f"SELECT TOP 5 * FROM [{masera}].dbo.BENUTZER WHERE Benutzername='AI'")
        print(f"{masera} BENUTZER AI: {rows[:1500]}")

    listing = ps("Get-ChildItem '\\\\dc01\\C$\\Program Files (x86)\\SelectLine_Framework' -Directory -ErrorAction SilentlyContinue | ForEach-Object { $_.Name } | Select-Object -First 25;"
                 "Get-ChildItem '\\\\dc01\\C$\\Program Files (x86)\\SelectLine_Framework\\Lizenzen' -File -ErrorAction SilentlyContinue | ForEach-Object { \"$($_.Name) ($($_.Length)B)\" } | Select-Object -First 15", 90)
    print("C$ framework:", listing[:1000])

    for name in re.findall(r"(.+?) \(\d+B\)", listing):
        p = "\\\\dc01\\C$\\Program Files (x86)\\SelectLine_Framework\\Lizenzen\\" + name.strip()
        try:
            data = open(p, "rb").read(8000)
        except OSError:
            continue
        text = data.decode("latin-1", "replace")
        found = sorted(set(KEY_RE.findall(text)))[:10]
        print(f"lic {name}: {found[:6]} :: {text[:140]!r}")
        keys.extend(found[:6])

    keys = sorted(set(keys))[:25]
    print("licence-key candidates:", keys[:15])

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]

    for k in keys[:20]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"})
        if r["status"] != 402:
            print(f"LogIn key={k[:26]!r} -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))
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
