r"""Driver35: resolve document '012652-3' and the mail archive link (final check).

- BELEG WHERE Belegnummer LIKE '%012652%' -> ADRESS_ID + Belegnummer + Kind
- ARCHIVOBJEKTLINK rows whose DatensatzKennung matches that document
- ARCHIVOBJEKT rows created today (von=ml/mr) with their .msg/.pdf filenames
- ADRESS 126 (Sauter) customer number

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver35.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Database=SL_MTK;Trusted_Connection=yes;"


def say(s):
    print(str(s)[:230], flush=True)


con = pyodbc.connect(DRV, timeout=12)
cur = con.cursor()
try:
    cur.execute("SELECT TOP 5 ADRESS_ID, Belegnummer, Belegart, Datum FROM dbo.BELEG "
                "WHERE Belegnummer LIKE '%012652%'")
    rows = cur.fetchall()
    say(f"BELEG 012652 n={len(rows)}")
    kenn = []
    for r in rows:
        say(f"  addr={r[0]} num={str(r[1])[:16]} art={str(r[2])[:10]} dat={r[3]}")
        kenn.append(str(r[1]))
except Exception as exc:
    say(f"BELEG err={str(exc)[:80]}")
    kenn = []
for k in kenn[:3]:
    try:
        cur.execute("SELECT TOP 3 DatensatzBlobkey, DatensatzKennung, ArchivobjektID, AngelegtAm, "
                    "AngelegtVon FROM dbo.ARCHIVOBJEKTLINK WHERE DatensatzKennung LIKE ?", ('%' + k,))
        for r in cur.fetchall():
            say(f"  LINK bk={r[0]} kennung={str(r[1])[:16]} obj={r[2]} am={r[3]} von={str(r[4])[:6]}")
    except Exception as exc:
        say(f"  LINK err={str(exc)[:50]}")
try:
    cur.execute("SELECT TOP 8 ArchivobjektID, Dateiname, AngelegtAm, AngelegtVon FROM dbo.ARCHIVOBJEKT "
                "WHERE AngelegtAm >= '2026-12-04' ORDER BY AngelegtAm DESC")
    for r in cur.fetchall():
        say(f"OBJ {r[0]} file={str(r[1])[:44]} am={r[2]} von={str(r[3])[:6]}")
except Exception as exc:
    say(f"OBJ err={str(exc)[:60]}")
try:
    cur.execute("SELECT TOP 2 ADRESS_ID, Firma, Strasse, PLZ, Ort, Land, Adresstyp, EMail "
                "FROM dbo.ADRESS WHERE ADRESS_ID=126")
    for r in cur.fetchall():
        say(f"A126 firma={str(r[1])[:40]} str={str(r[2])[:22]} plz={r[3]} ort={str(r[4])[:16]} "
            f"land={str(r[5])[:6]} typ={str(r[6])[:10]} email={r[7]}")
except Exception as exc:
    say(f"A126 err={str(exc)[:50]}")
con.close()
