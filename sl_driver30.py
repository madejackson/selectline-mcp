r"""Driver30: find the mail the add-in assigned today, in the DMS archive tables.

Filter on AngelegtAm (creation) for ARCHIVOBJEKT/ARCHIVOBJEKTLINK - the earlier probe
used ArchiviertAm and only saw April printouts. Look for today's rows and for
Bestellung 012652 / the Sauter address (DatensatzBlobkey='A', DatensatzKennung=126).

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver30.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Database=SL_MTK;Trusted_Connection=yes;"


def say(s):
    print(str(s)[:230], flush=True)


con = pyodbc.connect(DRV, timeout=10)
cur = con.cursor()
cur.execute("SELECT MAX(AngelegtAm) FROM dbo.ARCHIVOBJEKTLINK")
say("LINK max AngelegtAm=" + str(cur.fetchone()[0])[:24])
cur.execute("SELECT MAX(AngelegtAm) FROM dbo.ARCHIVOBJEKT")
say("OBJEKT max AngelegtAm=" + str(cur.fetchone()[0])[:24])
cur.execute("SELECT TOP 6 ARCHIVOBJEKTLINK_ID, DatensatzBlobkey, DatensatzKennung, ArchivobjektID, "
            "AngelegtAm, AngelegtVon FROM dbo.ARCHIVOBJEKTLINK ORDER BY AngelegtAm DESC")
for r in cur.fetchall():
    say(f"LINK id={r[0]} bk={str(r[1])[:6]} kennung={str(r[2])[:14]} obj={r[3]} am={r[4]} von={str(r[5])[:8]}")
cur.execute("SELECT TOP 6 ARCHIVOBJEKT_ID, QuelleBlobkey, QuelleKennung, Dateiname, Ablagepfad, "
            "AngelegtAm, AngelegtVon FROM dbo.ARCHIVOBJEKT ORDER BY AngelegtAm DESC")
for r in cur.fetchall():
    say(f"OBJ id={r[0]} qbk={str(r[1])[:6]} qkennung={str(r[2])[:12]} file={str(r[3])[:34]} "
        f"path={str(r[4])[:26]} am={r[5]} von={str(r[6])[:8]}")
for pat in ("%012652%", "%msg%", "%eml%", "%Sauter%", "%Bestellung%"):
    try:
        cur.execute("SELECT COUNT(*) FROM dbo.ARCHIVOBJEKT WHERE LOWER(Dateiname) LIKE '" + pat + "'")
        n = cur.fetchone()[0]
        say(f"hit Dateiname {pat} n={n}")
        if n:
            cur.execute("SELECT TOP 3 ARCHIVOBJEKT_ID, Dateiname, Ablagepfad, AngelegtAm, AngelegtVon "
                        "FROM dbo.ARCHIVOBJEKT WHERE LOWER(Dateiname) LIKE '" + pat + "' ORDER BY AngelegtAm DESC")
            for r in cur.fetchall():
                say(f"    id={r[0]} file={str(r[1])[:40]} path={str(r[2])[:26]} am={r[3]} von={str(r[4])[:8]}")
    except Exception as exc:
        say(f"hit {pat} err={str(exc)[:50]}")
cur.execute("SELECT COUNT(*) FROM dbo.ARCHIVOBJEKTLINK WHERE DatensatzBlobkey='A' AND DatensatzKennung='126'")
say("LINK addr126 n=" + str(cur.fetchone()[0]))
con.close()
