r"""Locate where journals are stored + confirm the add-in's 012652-3 write.

- tables with JOURNAL/NOTIZ/DMS/TEXT in SL_MTK and SL_MASERA, with their latest rows
- the Bestellung 012652-3 document row and any journal rows referencing it

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_verify4.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"


def say(s):
    print(str(s)[:210], flush=True)


for db in ("SL_MTK", "SL_MASERA"):
    con = pyodbc.connect(DRV + f"Database={db};Trusted_Connection=yes;", timeout=10)
    cur = con.cursor()
    cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%JOURNAL%' OR name LIKE '%NOTIZ%' "
                "OR name LIKE '%DMS%' OR name LIKE '%TEXT%' OR name LIKE '%BELEG%' ORDER BY name")
    tabs = [r[0] for r in cur.fetchall()]
    say(f"DB {db} tabs={len(tabs)} " + ",".join(tabs[:14])[:200])
    for t in tabs:
        if "JOURNAL" not in t.upper() and "NOTIZ" not in t.upper():
            continue
        cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
        cols = [r[0] for r in cur.fetchall()]
        say(f"  {t} cols({len(cols)})=" + ",".join(cols[:12])[:180])
        try:
            cur.execute("SELECT COUNT(*) FROM dbo." + t)
            say(f"    rows={cur.fetchone()[0]}")
        except Exception as exc:
            say(f"    rows err={str(exc)[:40]}")
    con.close()

con = pyodbc.connect(DRV + "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
for t in ("BELEG", "AUFTRAG", "ANGEBOT"):
    try:
        cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
        cols = [r[0] for r in cur.fetchall()]
        numc = next((c for c in cols if c.upper() in ("NUMMER", "BELEGNUMMER")), None)
        if not numc:
            say(f"  {t} no-num cols=" + ",".join(cols[:8])[:120])
            continue
        cur.execute("SELECT TOP 3 ADRESS_ID, " + numc + " FROM dbo." + t + " WHERE " + numc + " LIKE '%012652%'")
        rows = cur.fetchall()
        say(f"  {t} 012652 n={len(rows)} " + "; ".join(f"addr={r[0]} num={r[1]}" for r in rows)[:150])
    except Exception as exc:
        say(f"  {t} err={str(exc)[:60]}")
con.close()
