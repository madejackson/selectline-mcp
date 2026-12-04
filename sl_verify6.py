r"""Inspect journal stores: NOTIZ + *KONTAKT* tables in SL_MTK; secrets key names.

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_verify6.py
"""
import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
ROOT = os.path.dirname(os.path.abspath(__file__))


def say(s):
    print(str(s)[:215], flush=True)


p = os.path.join(ROOT, "secrets.env")
if os.path.exists(p):
    keys = [ln.split("=")[0].strip() for ln in open(p, encoding="utf-8", errors="replace")
            if "=" in ln and not ln.startswith("#")]
    say("SECRETS " + ",".join(keys)[:200])
else:
    say("SECRETS missing")

con = pyodbc.connect(DRV + "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%KONTAKT%' OR name LIKE '%NOTIZ%' ORDER BY name")
tabs = [r[0] for r in cur.fetchall()]
say("TABS " + ",".join(tabs[:16])[:200])

for t in tabs:
    cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    say(f"  {t} cols({len(cols)})=" + ",".join(cols[:14])[:190])
    try:
        cur.execute("SELECT COUNT(*) FROM dbo." + t)
        say(f"    rows={cur.fetchone()[0]}")
    except Exception as exc:
        say(f"    rows err={str(exc)[:50]}")
        continue
    datec = next((c for c in cols if c.upper() in ("DATUM", "ERSTELLTDATUM", "ANLAGEDATUM", "ERSTELLT")), None)
    sel = ",".join(cols[:12])
    q = "SELECT TOP 3 " + sel + " FROM dbo." + t
    if datec:
        q += " ORDER BY " + datec + " DESC"
    try:
        cur.execute(q)
        for r in cur.fetchall():
            say("    ROW " + " ".join(f"{c}={str(getattr(r, c))[:20]}" for c in cols[:12])[:200])
    except Exception as exc:
        say(f"    top err={str(exc)[:50]}")
    textc = next((c for c in cols if c.upper() in ("BEZEICHNUNG", "TEXT", "BESCHREIBUNG")), None)
    if textc:
        try:
            cur.execute("SELECT COUNT(*) FROM dbo." + t + " WHERE CAST(" + textc +
                        " AS NVARCHAR(400)) LIKE '%012652%'")
            say(f"    hit012652 n={cur.fetchone()[0]}")
        except Exception as exc:
            say(f"    hit err={str(exc)[:50]}")
con.close()
