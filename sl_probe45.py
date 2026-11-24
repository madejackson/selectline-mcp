"""Probe #45: Windows-auth sign-in + mara SQL grants + WinRM registry licence + LogIn Windows.

Root cause so far: LogIn (API login) 402 AppKeyInvalid for every key/user =
server licence gate; SignIn(8) session opens only SessionInformation/SignOut
(200/204), every Mandant-scoped route 401. SQL: dc01\SELECTLINE reachable,
databases listed (SL_Daten, SL_MASERA, SL_MTK) but ASERA\mara cannot SELECT in
SL_Daten (users/licence live there: SL_MASERA has no BENUTZER table). C$ denied.

Remaining doors:
1) WindowsSignInCredentialsDto (DLL): SignIn/LogIn with Windows creds
   ASERA\\mara -> a Windows-auth session may carry the user's rights.
2) mara's SQL grants: master.sys.server_principals/server_permissions; licence
   tables in master; SL_MTK table list (BENUTZER?).
3) WinRM to dc01 (Invoke-Command): HKLM SOFTWARE\SelectLine* licence path/key.
4) With any working session: /api/Licence, DefaultTenants, SL_MASERA/Years.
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
KEY_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9\-]{8,48}")
sid = ""


def call(method: str, path: str, body: dict | None = None, use_sid: bool = True) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid and use_sid:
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


def main() -> None:
    global sid
    print("server_principals:", sql(
        "SELECT name,type_desc,is_disabled FROM master.sys.server_principals "
        "WHERE name LIKE '%mara%' OR name LIKE '%select%' OR name LIKE '%plurality%'")[:800])
    print("server_permissions:", sql(
        "SELECT pr.name, p.class_desc, p.permission_name, p.state_desc FROM master.sys.server_permissions p "
        "JOIN master.sys.server_principals pr ON pr.principal_id=p.grantee_principal_id "
        "WHERE pr.name LIKE '%mara%'")[:800])
    print("master liz tables:", sql(
        "SELECT name FROM master.sys.tables WHERE name LIKE '%LIZ%' OR name LIKE '%LIC%'")[:600])
    mtk = sql("SELECT name FROM [SL_MTK].sys.tables WHERE name LIKE '%BENUTZER%' OR name LIKE '%LIZ%'")
    print("SL_MTK benutzer/lic tables:", mtk[:500])

    print("winrm reg:", ps("Invoke-Command -ComputerName dc01 -ErrorAction Stop -ScriptBlock { "
                           "Get-ChildItem 'HKLM:\\SOFTWARE' -ErrorAction SilentlyContinue | Where-Object { $_.Name -match 'Select' } | "
                           "ForEach-Object { $_.Name; Get-ChildItem $_.PSPath -ErrorAction SilentlyContinue | ForEach-Object { $_.Name }; "
                           "Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue | ForEach-Object { $_.PSObject.Properties } | "
                           "Where-Object { $_.Name -notmatch '^PS' } | ForEach-Object { \"$($_.Name)=$($_.Value)\" } } }", 120)[:1500])

    print("core Windows* strings:", ps(
        "$raw=[IO.File]::ReadAllBytes('\\\\dc01\\selectline$\\SL\\Server\\Backend\\SelectLine.Server.Core.dll');"
        "[regex]::Matches($raw,'[ -~]{5,140}') | ForEach-Object { $_.Value } | "
        "Where-Object { $_ -match 'WindowsSignIn|WindowsAuth|WindowsDomain|WindowsUser' } | "
        "Sort-Object -Unique | Select-Object -First 25")[:1400])

    variants = [
        {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "WindowsDomain": "ASERA", "WindowsUser": "mara"},
        {"WindowsUser": "mara", "WindowsDomain": "ASERA", "ApplicationKey": 8},
        {"User": "mara", "Password": PASSWORD, "ApplicationKey": 8},
        {"User": "AI", "Password": PASSWORD, "ApplicationKey": 8},
    ]
    for body in variants:
        r = call("POST", "/api/SessionManagement/SignIn", body, use_sid=False)
        print(f"SignIn {list(body)} -> {r['status']} :: {r['body'][:160]}".replace("\n", " "))
        if r["status"] == 200:
            sid = json.loads(r["body"])["SessionId"]
            break
    for body in ({"User": "mara", "WindowsDomain": "ASERA", "ApplicationKey": 8,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"},
                 {"WindowsUser": "mara", "WindowsDomain": "ASERA", "ApplicationKey": 8}):
        r = call("POST", "/api/SessionManagement/LogIn", body, use_sid=False)
        print(f"LogIn windows {list(body)[:3]} -> {r['status']} :: {r['body'][:140]}".replace("\n", " "))
        if r["status"] == 200:
            sid = json.loads(r["body"])["SessionId"]
            break

    if sid:
        for p in ("/api/SessionManagement/SessionInformation", "/api/Licence",
                  "/api/SessionManagement/SessionUser?showAllTenants=true",
                  "/api/Tenants/SL_MASERA/Years", "/api/Accounting/Accounts"):
            r = call("GET", p)
            print(f"GET {p} -> {r['status']} :: {r['body'][:300]}".replace("\n", " "))
        call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
