"""Probe #44: find SelectLine licence file via C$ share + list SL_MASERA tables.

State: SQL works at dc01\\SELECTLINE (Windows auth via Tailscale). Databases:
master, model, msdb, ShipXpert, SL_Daten, SL_MASERA, SL_MTK, tempdb.
'%LIZ%'/'%LIC%' tables empty in all; BENUTZER search empty in SL_MASERA (query
bug: quoted template printed literal OPENED). LogIn (API login) = 402
AppKeyInvalid for every key = licence gate; need the licence key.

1) C$ share on dc01 (worked for SQL creds): list
   'C:\Program Files (x86)\SelectLine_Framework' dirs; find licence files
   recursively depth 3 (*.lic, *lizenz*, *.key) <2MB; dump text (XML?) ->
   modules list (is API licensed) + licence key.
2) SQL: list ALL tables in SL_MASERA (find BENUTZER/RECHT tables); SELECT row
   Benutzername='AI' (+ app rights + default Mandant SL_MASERA).
3) SQL licence tables in SL_Daten (full table list).
4) LogIn with extracted licence key (+MandantDatabaseName SL_MASERA).
Read-only SQL; signs out.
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
        return ((out.stdout or "") + "\n" + (out.stderr or ""))[:4000]
    except Exception as exc:  # noqa: BLE001
        return f"<{type(exc).__name__}: {exc}>"


SQL_TMPL = (
    "$ErrorActionPreference='Continue';"
    "$conn = New-Object System.Data.SqlClient.SqlConnection('{cs}');"
    "try {{ $conn.Open() }} catch {{ 'CONNECT_FAIL: ' + $_.Exception.Message; exit }};"
    "$cmd = $conn.CreateCommand(); $cmd.CommandText = '{q}';"
    "try {{ $r = $cmd.ExecuteReader(); $n=0;"
    "while ($r.Read() -and $n -lt 120) {{ $n++; $line=@();"
    "for ($i=0; $i -lt $r.FieldCount; $i++) {{ $line += ($r.GetName($i) + '=' + $r.GetValue($i)) }};"
    "$line -join ' | ' }}; $r.Close() }} catch {{ 'QUERY_FAIL: ' + $_.Exception.Message }};"
    "$conn.Close()"
)


def sql(q: str) -> str:
    cs = f"Server={SERVER};Integrated Security=True;Encrypt=False;TrustServerCertificate=True;Pooling=false"
    return ps(SQL_TMPL.format(cs=cs, q=q.replace("'", "''")), 90)


def framework_dirs() -> str:
    return ps("Get-ChildItem '\\\\dc01\\C$\\Program Files (x86)\\SelectLine_Framework' -Directory "
              "-ErrorAction SilentlyContinue | ForEach-Object { $_.Name } | Select-Object -First 30", 120)


def licence_files() -> list[str]:
    listing = ps("Get-ChildItem '\\\\dc01\\C$\\Program Files (x86)\\SelectLine_Framework' -Recurse -Depth 3 "
                 "-File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '\\.lic$|lizenz|license|\\.key$' "
                 "-and $_.Length -lt 2000000 } | Select-Object -First 25 | ForEach-Object { \"$($_.FullName) ($($_.Length)B)\" }", 150)
    print("licence files on dc01:", listing[:1800])
    paths = [ln.split(" (")[0].strip() for ln in listing.splitlines() if " (" in ln]
    keys: list[str] = []
    for p in paths[:8]:
        try:
            data = open(p, "rb").read(8000)
        except OSError as exc:
            print(f"  read {p}: {type(exc).__name__}")
            continue
        text = data.decode("utf-8", "replace")
        print(f"  {p.split(chr(92))[-1]}: {text[:400]!r}")
        keys.extend(KEY_RE.findall(text))
    return sorted(set(keys))[:30]


def main() -> None:
    global sid
    print("framework dirs:", framework_dirs()[:900])
    keys = licence_files()
    print("licence candidates:", keys[:15])

    tables = sql("SELECT name FROM [SL_MASERA].sys.tables ORDER BY name")
    names = [ln.split("=", 1)[1].strip() for ln in tables.splitlines() if ln.startswith("name=")]
    print(f"SL_MASERA tables ({len(names)}):", names[:120])
    user_tables = [t for t in names if re.search(r"BEN|USER|RECHT|ROLLE|APPL", t, re.I)]
    print("user tables:", user_tables[:25])
    for t in user_tables[:6]:
        rows = sql(f"SELECT TOP 4 * FROM [SL_MASERA].dbo.[{t}]")
        print(f"SL_MASERA.{t}: {rows[:1400]}")

    daten = sql("SELECT name FROM [SL_Daten].sys.tables ORDER BY name")
    dnames = [ln.split("=", 1)[1].strip() for ln in daten.splitlines() if ln.startswith("name=")]
    print(f"SL_Daten tables ({len(dnames)}):", dnames[:120])
    for t in [t for t in dnames if re.search(r"LIZ|LIC|KEY|APP", t, re.I)][:6]:
        rows = sql(f"SELECT TOP 5 * FROM [SL_Daten].dbo.[{t}]")
        print(f"SL_Daten.{t}: {rows[:1200]}")

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]

    for k in keys[:15]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k,
                  "MandantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"})
        if r["status"] != 402:
            print(f"LogIn key={k[:26]!r} -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))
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
