r"""Driver25: find the LIVE SelectLine server + probe the authenticated MobileApi.

- dump SelectLine.ini raw (28 bytes; mask anything password-like)
- dump Roaming sl-einstellungen.xml attributes (masked)
- SQL: sys.servers (linked servers), @@SERVERNAME, live-looking DB names
- API (login already proven): GET /Belegarten, GET /Adressen/126, journal docKeys for 012652

Never prints secret values. ASCII, incremental flush.
Run: venv/Scripts/python.exe sl_driver25.py
"""
import json
import os
import re
import ssl
import sys
import urllib.request

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
BASE = "https://dc01/slmobileApi"
ROOT = os.path.dirname(os.path.abspath(__file__))
CTX = ssl._create_unverified_context()


def say(s):
    print(str(s)[:220], flush=True)


def secrets():
    out = {}
    with open(os.path.join(ROOT, "secrets.env"), encoding="utf-8", errors="replace") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


ini = r"C:\Program Files (x86)\SelectLineSQL\SelectLine.ini"
try:
    raw = open(ini, encoding="utf-8", errors="replace").read()
    out = []
    for line in raw.splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            hide = bool(re.search(r"passw|schlu|code", k, re.I))
            out.append(f"{k.strip()}={'len' + str(len(v.strip())) if hide else v.strip()[:24]}")
        elif line.strip():
            out.append(line.strip()[:24])
    say("INI " + " | ".join(out)[:210])
except Exception as exc:
    say(f"INI err={str(exc)[:60]}")

xml = os.path.join(os.environ.get("APPDATA", ""), "SelectLine", "sl-einstellungen.xml")
if os.path.exists(xml):
    raw = open(xml, encoding="utf-8", errors="replace").read()
    say(f"XML size={len(raw)}")
    for m in re.finditer(r"<([A-Za-z0-9_.]+)([^>]*)>", raw):
        bits = []
        for k, v in re.findall(r'(\w+)="([^"]*)"', m.group(2)):
            hide = bool(re.search(r"passw|schlu|code|key", k, re.I))
            bits.append(f"{k}={'len' + str(len(v)) if hide else v[:16]}")
        if bits:
            say(f"  <{m.group(1)[:22]}> " + " ".join(bits)[:130])
else:
    say("XML missing")

import pyodbc

WIN = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Trusted_Connection=yes;"
try:
    con = pyodbc.connect(WIN, timeout=10)
    cur = con.cursor()
    say("SERVERNAME=" + str(cur.execute("SELECT @@SERVERNAME").fetchone()[0])[:40])
    try:
        cur.execute("SELECT name, product FROM sys.servers ORDER BY server_id")
        say("LINKED " + "; ".join(f"{r[0]}[{str(r[1])[:10]}]" for r in cur.fetchall())[:190])
    except Exception as exc:
        say(f"LINKED err={str(exc)[:50]}")
    cur.execute("SELECT name FROM sys.databases ORDER BY name")
    say("DBS " + ",".join(r[0] for r in cur.fetchall())[:190])
    for db in ("SL_MTK", "SL_MASERA"):
        cur.execute("SELECT MAX(Datum) FROM " + db + ".dbo.CRM_KONTAKTE")
        say(f"{db} latest_kontakt={cur.fetchone()[0]}")
    con.close()
except Exception as exc:
    say(f"SQL err={str(exc)[:110]}")

s = secrets()
body = json.dumps({"username": s.get("SL_USER", ""), "password": s.get("SL_PASSWORD", ""),
                   "AppKey": s.get("SL_APP_KEY", "neo-API")}).encode()
req = urllib.request.Request(BASE + "/Login", data=body, headers={"Content-Type": "application/json"})
try:
    d = json.loads(urllib.request.urlopen(req, timeout=25, context=CTX).read().decode("utf-8", "replace"))
    tok = d.get("AccessToken")
    say(f"API tok_len={len(tok or '')}")
except Exception as exc:
    say(f"API login err={str(exc)[:90]}")
    tok = None


def get(path):
    req = urllib.request.Request(BASE + path, headers={"Authorization": f"LoginId {tok}"})
    try:
        return json.loads(urllib.request.urlopen(req, timeout=25, context=CTX).read().decode("utf-8", "replace"))
    except Exception as exc:
        return {"err": str(exc)[:70]}


if tok:
    d = get("/Belegarten")
    say("BELEGARTEN " + json.dumps(d)[:210])
    d = get("/Adressen/126")
    say("ADR126 " + json.dumps(d)[:210])
    for key in ("B012652", "BO12652", "V012652", "Z012652", "A012652", "K012652", "R012652",
                "B12652", "BELEG012652"):
        d = get(f"/Documents/{key}/Journale")
        e = d.get("err") if isinstance(d, dict) else None
        say(f"J {key} {'err ' + str(e)[:50] if e else 'OK n=' + str(len(d) if isinstance(d, list) else 'obj')}")
        if not e:
            say("  " + json.dumps(d)[:200])
            break
