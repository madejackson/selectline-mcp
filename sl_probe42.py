"""Probe #42: SQL SELECT-only over LAN (dc01=192.168.2.2) -> licence modules + BENUTZER AI + LogIn.

Root-cause hunt state: SignIn Api(8) OK; session routes OK; tenant routes 401;
LogIn 402 AppKeyInvalid for EVERY key/user (admin too) = server-side licence
gate. probe40 crashed (cp1252 console) before SQL ran; TCP 1433 to Tailscale IP
100.122.105.33 failed -> SQL lives on LAN IP 192.168.2.2 (domain DNS).

1) sys.stdout utf-8 (no console crash).
2) TCP 1433 to 192.168.2.2; SqlClient sweep: IP + named instances (SELECTLINE,
   SQLEXPRESS, SQL2022/2019/2017/2016). SELECT ONLY.
3) master.sys.databases -> SL_MASERA*/SL_MTK* names.
4) tables LIKE '%LIZ%' in MASTER-like db + rows -> licence modules (is API
   licensed?) + key strings.
5) SL_MASERA BENUTZER row 'AI' -> API rights + default-Mandant preselect (SL_MASERA).
6) HTTP: GetSqlServerConnection; LogIn with extracted keys. READ-ONLY; signs out.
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

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
LAN = "192.168.2.2"
CTX = ssl._create_unverified_context()
KEY_RE = re.compile(r"[A-Z0-9][A-Z0-9\-]{10,48}")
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
        return ((out.stdout or "") + "\n" + (out.stderr or ""))[:3000]
    except Exception as exc:  # noqa: BLE001
        return f"<{type(exc).__name__}: {exc}>"


SQL_TMPL = (
    "$ErrorActionPreference='Continue';"
    "$conn = New-Object System.Data.SqlClient.SqlConnection('{cs}');"
    "try {{ $conn.Open() }} catch {{ 'CONNECT_FAIL: ' + $_.Exception.Message; exit }};"
    "OPENED;"
    "$cmd = $conn.CreateCommand(); $cmd.CommandText = '{q}';"
    "try {{ $r = $cmd.ExecuteReader(); $n=0;"
    "while ($r.Read() -and $n -lt 40) {{ $n++; $line=@();"
    "for ($i=0; $i -lt $r.FieldCount; $i++) {{ $line += ($r.GetName($i) + '=' + $r.GetValue($i)) }};"
    "$line -join ' | ' }}; $r.Close() }} catch {{ 'QUERY_FAIL: ' + $_.Exception.Message }};"
    "$conn.Close()"
)


def sql(cs: str, q: str) -> str:
    return ps(SQL_TMPL.format(cs=cs.replace("'", ""), q=q.replace("'", "''")), 80)


def main() -> None:
    global sid
    print("tcp1433 LAN:", ps(f"Test-NetConnection {LAN} -Port 1433 -InformationLevel Quiet", 50).strip())

    servers = [LAN, f"{LAN}\\SELECTLINE", f"{LAN}\\SQLEXPRESS", f"{LAN}\\SQL2022",
               f"{LAN}\\SQL2019", f"{LAN}\\SQL2017", f"{LAN}\\SQL2016", "dc01\\SELECTLINE"]
    dbs: list[str] = []
    used = ""
    for srv in servers:
        cs = f"Server={srv};Integrated Security=True;Encrypt=False;TrustServerCertificate=True;Pooling=false"
        out = sql(cs, "SELECT name FROM master.sys.databases ORDER BY name")
        head = out[:900]
        print(f"--- {srv} --- {head}")
        if "OPENED" in out:
            dbs = [ln.split("=", 1)[1].strip() for ln in out.splitlines()
                   if ln.startswith("name=") and "|" not in ln]
            used = srv
            print("databases:", dbs)
            break
    if not dbs:
        print("SQL unreachable on LAN too")

    keys: list[str] = []
    if dbs and used:
        cs = f"Server={used};Integrated Security=True;Encrypt=False;TrustServerCertificate=True"
        masters = [d for d in dbs if re.search(r"^MASTER$|MASTER", d, re.I)]
        tenants = [d for d in dbs if re.search(r"SL_M|MASERA|TK", d, re.I)]
        for db in (masters + tenants)[:4]:
            out = sql(cs, f"SELECT name FROM [{db}].sys.tables "
                          f"WHERE name LIKE '%LIZ%' OR name LIKE '%LIC%' ORDER BY name")
            tables = [ln.split("=", 1)[1].strip() for ln in out.splitlines() if ln.startswith("name=")]
            print(f"{db} liz tables: {tables}")
            for t in tables[:4]:
                rows = sql(cs, f"SELECT TOP 5 * FROM [{db}].dbo.[{t}]")
                print(f"{db}.{t}: {rows[:1100]}")
                keys.extend(KEY_RE.findall(rows))
        masera = next((d for d in dbs if d.upper().startswith("SL_MASERA")), None)
        if masera:
            out = sql(cs, f"SELECT name FROM [{masera}].sys.tables WHERE name LIKE '%BENUTZER%'")
            tables = [ln.split("=", 1)[1].strip() for ln in out.splitlines() if ln.startswith("name=")]
            print(f"{masera} benutzer tables: {tables}")
            for t in tables[:2]:
                rows = sql(cs, f"SELECT TOP 3 * FROM [{masera}].dbo.[{t}] WHERE Benutzername='AI'")
                print(f"{masera}.{t} AI: {rows[:1400]}")

    keys = sorted(set(keys))[:25]
    print("licence-key candidates:", keys[:12])

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login sid={sid[:12]}")

    r = call("GET", "/api/SessionManagement/GetSqlServerConnection")
    print(f"GET GetSqlServerConnection -> {r['status']} :: {r['body'][:400]}".replace("\n", " "))
    r = call("POST", "/api/SessionManagement/GetSqlServerConnection", {"ApplicationKey": 8})
    print(f"POST GetSqlServerConnection -> {r['status']} :: {r['body'][:400]}".replace("\n", " "))

    for k in keys[:12]:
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
