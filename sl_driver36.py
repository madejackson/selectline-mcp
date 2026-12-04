r"""Driver36: locate document 012652-3 via BELEG.Belegnummer and its archive links.

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver36.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Database=SL_MTK;Trusted_Connection=yes;"


def say(s):
    print(str(s)[:230], flush=True)


con = pyodbc.connect(DRV, timeout=12)
cur = con.cursor()
cur.execute("SELECT TOP 5 ADRESS_ID, Belegnummer, Datum FROM dbo.BELEG WHERE Belegnummer LIKE '%012652%'")
rows = cur.fetchall()
say(f"BELEG n={len(rows)}")
kenn = []
for r in rows:
    say(f"  addr={r[0]} num={str(r[1])[:18]} dat={r[2]}")
    kenn.append(str(r[1]).strip())
for k in kenn[:3]:
    cur.execute("SELECT TOP 4 DatensatzBlobkey, DatensatzKennung, ArchivobjektID, AngelegtAm, "
                "AngelegtVon FROM dbo.ARCHIVOBJEKTLINK WHERE DatensatzKennung LIKE ?", ('%' + k,))
    for r in cur.fetchall():
        say(f"  LINK bk={str(r[0])[:6]} kennung={str(r[1])[:18]} obj={r[2]} am={r[3]} von={str(r[4])[:6]}")
cur.execute("SELECT TOP 10 a.ArchivobjektID, a.Dateiname, a.AngelegtAm, a.AngelegtVon, "
            "l.DatensatzBlobkey, l.DatensatzKennung FROM dbo.ARCHIVOBJEKT a "
            "LEFT JOIN dbo.ARCHIVOBJEKTLINK l ON l.ArchivobjektID=a.ArchivobjektID "
            "WHERE a.AngelegtAm >= '2026-12-04' ORDER BY a.AngelegtAm DESC")
say("TODAY rows:")
for r in cur.fetchall():
    say(f"  obj={r[0]} file={str(r[1])[:44]} am={r[2]} von={str(r[3])[:6]} "
        f"bk={str(r[4])[:6]} kennung={str(r[5])[:18]}")
con.close()
