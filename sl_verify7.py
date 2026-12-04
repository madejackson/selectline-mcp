r"""Driver24: use the existing secrets.env creds (SL_USER/SL_PASSWORD/SL_APP_KEY).

1) MobileApi /Login with the right key names, then GET the journals of document 012652-3.
2) SQL auth (SQL login) into SL_Daten (Windows auth is rejected there) -> client user table.
3) COM Login(Mandant, SL_PASSWORD) with the SQL login -> does XFakt accept it?
4) Find document 012652-3 in BELEG and any journal rows referencing it.

Never prints secret values. ASCII, incremental flush.
Run: venv/Scripts/python.exe sl_verify7.py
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
    print(str(s)[:220], flush=True)


def secrets():
    out = {}
    p = os.path.join(ROOT, "secrets.env")
    with open(p, encoding="utf-8", errors="replace") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


s = secrets()
user, pw = s.get("SL_USER", ""), s.get("SL_PASSWORD", "")
appkey = s.get("SL_APP_KEY", "neo-API")
say(f"CFG user_len={len(user)} pw_len={len(pw)} appkey={appkey[:10]}")

body = json.dumps({"username": user, "password": pw, "AppKey": appkey}).encode()
req = urllib.request.Request(BASE + "/Login", data=body, headers={"Content-Type": "application/json"})
tok = None
try:
    d = json.loads(urllib.request.urlopen(req, timeout=25, context=CTX).read().decode("utf-8", "replace"))
    tok = d.get("AccessToken") or d.get("accessToken")
    say(f"API login ok keys={list(d)[:5]} tok_len={len(tok or '')}")
except Exception as exc:
    say(f"API login err={str(exc)[:110]}")

if tok:
    for key in ("B012652-3", "BO12652-3", "V012652-3", "012652-3", "A012652-3"):
        req = urllib.request.Request(BASE + f"/Documents/{key}/Journals",
                                     headers={"Authorization": f"LoginId {tok}"})
        try:
            d = json.loads(urllib.request.urlopen(req, timeout=25, context=CTX).read().decode("utf-8", "replace"))
        except Exception as exc:
            say(f"J {key} err={str(exc)[:80]}")
            continue
        rows = d if isinstance(d, list) else (d.get("items") or d.get("Journals") or [])
        say(f"J {key} n={len(rows) if isinstance(rows, list) else type(d).__name__}")
        if isinstance(rows, list) and rows:
            say("  " + json.dumps(rows[0])[:200])
            break

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
for db, auth in (("SL_Daten", "sql"), ("SL_MTK", "sql")):
    cs = (f"DRIVER={{ODBC Driver 17 for SQL Server}};SERVER=dc01\\SELECTLINE;Database={db};"
          f"Uid={user};Pwd={pw};")
    try:
        import pyodbc

        con = pyodbc.connect(cs, timeout=10)
        cur = con.cursor()
        cur.execute("SELECT name FROM sys.tables ORDER BY name")
        tabs = [r[0] for r in cur.fetchall()]
        say(f"SQL {db} auth=sql OK tables={len(tabs)} " + ",".join(tabs[:10])[:150])
        con.close()
    except Exception as exc:
        say(f"SQL {db} auth=sql err={str(exc)[:110]}")

try:
    import win32com.client as wc

    app = wc.Dispatch("XFakt.App")
    for mand in ("SL_MTK", "SL_MASERA"):
        try:
            say(f"COM Login({mand}) ret={app.Login(mand, pw)} ready={app.LoginReady()}")
        except Exception as exc:
            say(f"COM Login({mand}) threw {str(getattr(exc, 'description', exc))[:40]}")
except Exception as exc:
    say(f"COM err={str(exc)[:60]}")
