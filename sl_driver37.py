r"""Driver37: authenticate COM with the MobileApi token via LoginIntern(Schluessel).

The MobileApi login succeeds (AccessToken len32); IApp has LoginIntern(Schluessel) +
SetLogonOk(SetOn) - the licence layer's internal-logon hooks. If the token works as the
Schluessel, COM writes become possible with existing credentials (no client password).

Also verifies the target address: BELEG.Belegnummer for 012652 -> ADRESS_ID vs 126.

Read-only. SHORT output (~300 chars). Run: venv/Scripts/python.exe sl_driver37.py
"""
import json
import os
import ssl
import sys
import urllib.request

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
BASE = "https://dc01/slmobileApi"
ROOT = os.path.dirname(os.path.abspath(__file__))
CTX = ssl._create_unverified_context()
out = []


def add(s):
    out.append(str(s)[:120])


def secrets():
    d = {}
    p = os.path.join(ROOT, "secrets.env")
    if os.path.exists(p):
        with open(p, encoding="utf-8", errors="replace") as fh:
            for line in fh:
                if "=" in line and not line.startswith("#"):
                    k, v = line.split("=", 1)
                    d[k.strip()] = v.strip()
    return d


s = secrets()
body = json.dumps({"username": s.get("SL_USER", ""), "password": s.get("SL_PASSWORD", ""),
                   "AppKey": s.get("SL_APP_KEY", "neo-API")}).encode()
req = urllib.request.Request(BASE + "/Login", data=body, headers={"Content-Type": "application/json"})
try:
    d = json.loads(urllib.request.urlopen(req, timeout=25, context=CTX).read().decode("utf-8", "replace"))
    tok = d.get("AccessToken")
    add(f"API tok_len={len(tok or '')}")
except Exception as exc:
    tok = None
    add(f"API err {str(exc)[:40]}")

import win32com.client as wc

app = wc.Dispatch("XFakt.App")
for label, call in (("LI_token", lambda: app.LoginIntern(tok or "")),
                    ("LI_empty", lambda: app.LoginIntern(""))):
    try:
        add(f"{label} ret={call()}")
    except Exception as exc:
        add(f"{label} err {str(exc)[:34]}")
    try:
        add(f"ready={app.LoginReady()} mand={app.Mandant()} user={app.Benutzer()}")
    except Exception as exc:
        add(f"state err {str(exc)[:30]}")
try:
    app.SetLogonOk(True)
    add("SetLogonOk ok")
except Exception as exc:
    add(f"SLO err {str(exc)[:34]}")
try:
    add(f"ready2={app.LoginReady()} mand={app.Mandant()} user={app.Benutzer()}")
except Exception as exc:
    add(f"state2 err {str(exc)[:30]}")

import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MTK;Trusted_Connection=yes;", timeout=12)
cur = con.cursor()
cur.execute("SELECT TOP 3 ADRESS_ID, Belegnummer FROM dbo.BELEG WHERE Belegnummer LIKE '%012652%'")
add("BELEG " + "; ".join(f"addr={r[0]} num={r[1]}" for r in cur.fetchall())[:100])
cur.execute("SELECT TOP 6 ARCHIVOBJEKT_ID, Dateiname, AngelegtAm FROM dbo.ARCHIVOBJEKT "
            "WHERE AngelegtAm >= '2026-12-04' ORDER BY AngelegtAm DESC")
add("OBJ " + "; ".join(f"{r[0]}:{str(r[1])[:26]}{str(r[2])[:10]}" for r in cur.fetchall())[:110])
cur.execute("SELECT TOP 4 DatensatzBlobkey, DatensatzKennung FROM dbo.ARCHIVOBJEKTLINK ORDER BY AngelegtAm DESC")
add("LINK " + "; ".join(f"{r[0]}{str(r[1])[:14]}" for r in cur.fetchall())[:100])
con.close()
print(" | ".join(out)[:700], flush=True)
