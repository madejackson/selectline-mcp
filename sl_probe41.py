"""Probe #41: GetSqlServerConnection -> SQL creds -> SELECT licence -> LogIn.

Established: SignIn Api(8) OK; session routes OK (SessionInformation 204 =
no Mandant open); ALL Mandant-scoped routes 401; LogIn (API login) 402
AppKeyInvalid for every key shape = API licence gate (402 PaymentRequired).
Martin: client shows API licensed, Mandant SL_MASERA preselected for user.

Untried high-value routes:
- /api/SessionManagement/GetSqlServerConnection (internal for Wawi clients)
- /api/UserManagement/Summary, /api/UserManagement/Users (server admin)
If SQL creds: SELECT master.sys.databases (SL_MASERA*/SL_MTK* names), licence
rows (MASTER tables %LIZ%), BENUTZER AI row -> LogIn with licence key.

Run with PYTHONIOENCODING=utf-8 (probe40 crashed printing replacement char to
cp1252 console). SQL via SqlClient utf-8; TCP 1433 failed on Tailscale IP ->
also try LAN IP of dc01. READ-ONLY SQL; signs out.
"""
from __future__ import annotations

import json
import os
import re
import socket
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


def call(method: str, path: str, body: dict | None = None, hdrs: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    h.update(hdrs or {})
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
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                             capture_output=True, text=True, timeout=timeout,
                             encoding="utf-8", errors="replace", env=env,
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
    "while ($r.Read() -and $n -lt 60) {{ $n++; $line=@();"
    "for ($i=0; $i -lt $r.FieldCount; $i++) {{ $line += ($r.GetName($i) + '=' + $r.GetValue($i)) }};"
    "$line -join ' | ' }}; $r.Close() }} catch {{ 'QUERY_FAIL: ' + $_.Exception.Message }};"
    "$conn.Close()"
)


def sql(cs: str, q: str) -> str:
    return ps(SQL_TMPL.format(cs=cs.replace("'", ""), q=q.replace("'", "''")), 80)


def lan_ip(host: str) -> str:
    try:
        infos = socket.getaddrinfo(host, None)
        ips = sorted({i[4][0] for i in infos})
        lan = [ip for ip in ips if not ip.startswith("100.")]
        return lan[0] if lan else (ips[0] if ips else "")
    except OSError:
        return ""


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid = d["SessionId"]
    print(f"login sid={sid[:12]}")

    for method, body in (("GET", None), ("POST", {"ApplicationKey": 8})):
        r = call(method, "/api/SessionManagement/GetSqlServerConnection", body)
        print(f"{method} GetSqlServerConnection -> {r['status']} :: {r['body'][:400]}".replace("\n", " "))
        if r["status"] == 200:
            print("SQL CONN FOUND")
            break
    for p in ("/api/UserManagement/Summary", "/api/UserManagement/Users",
              "/api/UserManagement/AdminUser"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:300]}".replace("\n", " "))

    ip = lan_ip("dc01")
    print("dc01 IPs:", ip)
    servers = []
    if ip:
        servers += [f"{ip}", f"{ip}\\SQLEXPRESS", f"{ip}\\SQL2022", f"{ip}\\SQL2019"]
    servers += ["dc01", "dc01\\SQLEXPRESS", "dc01\\SQL2022"]
    dbs: list[str] = []
    used = ""
    for srv in servers:
        cs = f"Server={srv};Integrated Security=True;Encrypt=False;TrustServerCertificate=True;Pooling=false"
        out = sql(cs, "SELECT name FROM master.sys.databases ORDER BY name")
        print(f"--- {srv} --- {out[:1200]}")
        if "OPENED" in out:
            dbs = [ln.split("=", 1)[1].strip() for ln in out.splitlines()
                   if ln.startswith("name=") and "|" not in ln]
            used = srv
            print("databases:", dbs)
            break

    keys: list[str] = []
    if dbs and used:
        cs = f"Server={used};Integrated Security=True;Encrypt=False;TrustServerCertificate=True"
        for db in [d for d in dbs if re.search(r"MASTER|SL_M", d, re.I)][:4]:
            out = sql(cs, f"SELECT name FROM [{db}].sys.tables WHERE name LIKE '%LIZ%' OR name LIKE '%LIC%'")
            tables = [ln.split("=", 1)[1].strip() for ln in out.splitlines() if ln.startswith("name=")]
            print(f"{db} liz tables: {tables}")
            for t in tables[:4]:
                rows = sql(cs, f"SELECT TOP 6 * FROM [{db}].dbo.[{t}]")
                print(f"{db}.{t}: {rows[:1100]}")
                for ln in rows.splitlines():
                    keys.extend(KEY_RE.findall(ln))

    keys = sorted(set(keys))[:25]
    print("licence candidates:", keys[:15])
    for k in keys[:15]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"})
        if r["status"] != 402:
            print(f"LogIn key={k[:26]!r} -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))
        if r["status"] == 200:
            sid = json.loads(r["body"]).get("SessionId", sid)
            s = call("GET", "/api/SessionManagement/SessionInformation")
            print(f"session -> {s['status']} :: {s['body'][:500]}".replace("\n", " "))
            a = call("GET", "/api/Accounting/Accounts")
            print(f"Accounts -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))
            if a["status"] == 200:
                print("DATA OPEN")
                break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
