r"""Find the add-in's journal row for 012652: scan CRM_KONTAKTE in every tenant.

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_verify3.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"


def say(s):
    print(str(s)[:210], flush=True)


cols = ("CRM_KONTAKTE_ID, CRM_AdressenID, CRM_KontaktartenID, CRM_StatusID, Bezeichnung, Datum, Text")
for db in ("SL_MASERA", "SL_MTK", "SL_Daten"):
    try:
        con = pyodbc.connect(DRV + f"Database={db};Trusted_Connection=yes;", timeout=10)
    except Exception as exc:
        say(f"DB {db} conn_err={str(exc)[:50]}")
        continue
    cur = con.cursor()
    try:
        cur.execute("SELECT COUNT(*) FROM dbo.CRM_KONTAKTE")
        n = cur.fetchone()[0]
        cur.execute("SELECT MAX(CRM_KONTAKTE_ID) FROM dbo.CRM_KONTAKTE")
        mx = cur.fetchone()[0]
        cur.execute("SELECT MAX(Datum) FROM dbo.CRM_KONTAKTE")
        last = cur.fetchone()[0]
        say(f"DB {db} rows={n} max_id={mx} latest_datum={last}")
        cur.execute("SELECT TOP 4 " + cols + " FROM dbo.CRM_KONTAKTE "
                    "WHERE Bezeichnung LIKE '%012652%' OR Text LIKE '%012652%' ORDER BY Datum DESC")
        rows = cur.fetchall()
        say(f"  hit012652 n={len(rows)}")
        for r in rows:
            say(f"    kid={r[0]} addr={r[1]} art={r[2]} stat={r[3]} bez={str(r[4])[:34]} "
                f"dat={r[5]} txt={str(r[6])[:40]}")
        cur.execute("SELECT TOP 3 " + cols + " FROM dbo.CRM_KONTAKTE ORDER BY CRM_KONTAKTE_ID DESC")
        for r in cur.fetchall():
            say(f"    TOP kid={r[0]} addr={r[1]} art={r[2]} bez={str(r[4])[:30]} dat={r[5]}")
    except Exception as exc:
        say(f"DB {db} err={str(exc)[:70]}")
    con.close()

con = pyodbc.connect(DRV + "Database=SL_MASERA;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT TOP 5 ADRESS_ID, Firma, Name, EMail, Ort FROM dbo.ADRESS "
            "WHERE LOWER(Firma) LIKE '%sauter%' OR LOWER(EMail) LIKE '%sauter-bc%'")
for r in cur.fetchall():
    say(f"MASERA_ADR id={r[0]} firma={str(r[1])[:30]} name={str(r[2])[:16]} "
        f"mail={str(r[3])[:28]} ort={str(r[4])[:14]}")
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.CRM_KONTAKTE') "
            "AND c.name LIKE '%art%'")
say("ARTCOLS=" + ",".join(r[0] for r in cur.fetchall())[:80])
con.close()
