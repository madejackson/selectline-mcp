r"""Probe the live journal store: API /Journale + BELEG rows for number 012652.

Read-only (licence `plurality` is read-only). Never prints secrets.
ASCII, incremental flush. Run: venv/Scripts/python.exe sl_api_probe.py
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


def say(s):
    print(str(s)[:230], flush=True)


def secrets():
    out = {}
    with open(os.path.join(ROOT, "secrets.env"), encoding="utf-8", errors="replace") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


s = secrets()
user = s.get("SL_USER", "")
body = json.dumps({"username": user, "password": s.get("SL_PASSWORD", ""),
                   "AppKey": s.get("SL_APP_KEY", "neo-API")}).encode()
req = urllib.request.Request(BASE + "/Login", data=body, headers={"Content-Type": "application/json"})
try:
    d = json.loads(urllib.request.urlopen(req, timeout=25, context=CTX).read().decode("utf-8", "replace"))
    tok = d.get("AccessToken")
    say(f"USER={user[:12]} tok_len={len(tok or '')}")
except Exception as exc:
    say(f"LOGIN err={str(exc)[:90]}")
    tok = None


def get(path):
    req = urllib.request.Request(BASE + path, headers={"Authorization": f"LoginId {tok}"})
    try:
        r = urllib.request.urlopen(req, timeout=25, context=CTX)
        return json.loads(r.read().decode("utf-8", "replace"))
    except Exception as exc:
        return {"err": str(exc)[:60]}


if tok:
    d = get("/Journale?number=012652-3")
    say("J_NUMBER " + json.dumps(d)[:220])
    d = get("/Journale?number=012652")
    say("J_NUM2 " + json.dumps(d)[:220])
    d = get("/Journalarten")
    say("ARTEN " + json.dumps(d)[:200])
    d = get("/Belegarten")
    say("BELEGARTEN " + json.dumps(d)[:200])

import pyodbc

for db in ("SL_MTK", "SL_MASERA"):
    con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                         f"Database={db};Trusted_Connection=yes;", timeout=10)
    cur = con.cursor()
    cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.BELEG') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    numc = next((c for c in cols if c.upper() in ("NUMMER", "BELEGNUMMER")), None)
    cur.execute("SELECT MAX(Datum) FROM dbo.BELEG")
    say(f"{db} BELEG cols({len(cols)}) num={numc} max_datum={cur.fetchone()[0]}")
    if numc:
        cur.execute("SELECT TOP 4 ADRESS_ID, " + numc + " FROM dbo.BELEG WHERE " + numc + " LIKE '012652%'")
        rows = cur.fetchall()
        say(f"  hit n={len(rows)} " + "; ".join(f"addr={r[0]} num={r[1]}" for r in rows)[:180])
    con.close()
