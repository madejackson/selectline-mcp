r"""Driver28: read the journal rows the add-in created today (ARCHIV / ARCHIVOBJEKT /
ARCHIVOBJEKTLINK) - these are the live journal store; CRM_KONTAKTE is legacy (2014).

- ARCHIV, ARCHIVOBJEKT, ARCHIVOBJEKTLINK columns + rows created 2026-12-04
- rows whose text/name mentions 012652 or Sauter/Frossard
- the linked address/document ids (so we know the target schema for a write)
- CRM_KONTAKTE rows created 2026-12-04 (confirm it is legacy)

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver28.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Database=SL_MTK;Trusted_Connection=yes;"


def say(s):
    print(str(s)[:230], flush=True)


con = pyodbc.connect(DRV, timeout=10)
cur = con.cursor()
for t in ("ARCHIV", "ARCHIVOBJEKT", "ARCHIVOBJEKTLINK"):
    cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    say(f"{t} cols({len(cols)})=" + ",".join(cols[:16])[:210])
    datec = next((c for c in cols if c in ("AngelegtAm", "ArchiviertAm", "Datum")), None)
    sel = ",".join(cols[:16])
    q = "SELECT TOP 4 " + sel + " FROM dbo." + t
    if datec:
        q += " WHERE " + datec + " >= '2026-12-04'"
    try:
        cur.execute(q)
        rows = cur.fetchall()
        say(f"  today n={len(rows)} (filter {datec})")
        for r in rows:
            say("  ROW " + " ".join(f"{c}={str(getattr(r, c))[:22]}" for c in cols[:16])[:220])
    except Exception as exc:
        say(f"  today err={str(exc)[:70]}")
for t, pat in (("ARCHIVOBJEKT", "%012652%"), ("ARCHIVOBJEKT", "%Sauter%")):
    cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    textc = [c for c in cols if c.upper() in ("BEZEICHNUNG", "TEXT", "Name", "BESCHREIBUNG", "Dateiname", "Titel")]
    for tc in textc[:2]:
        try:
            cur.execute("SELECT COUNT(*) FROM dbo." + t + " WHERE CAST(" + tc + " AS NVARCHAR(400)) LIKE '" + pat + "'")
            n = cur.fetchone()[0]
            say(f"  hit {t}.{tc} {pat} n={n}")
            if n:
                cur.execute("SELECT TOP 3 " + ",".join(cols[:12]) + " FROM dbo." + t
                            + " WHERE CAST(" + tc + " AS NVARCHAR(400)) LIKE '" + pat + "'")
                for r in cur.fetchall():
                    say("    " + " ".join(f"{c}={str(getattr(r, c))[:22]}" for c in cols[:12])[:220])
        except Exception as exc:
            say(f"  hit {t}.{tc} err={str(exc)[:50]}")
try:
    cur.execute("SELECT COUNT(*) FROM dbo.CRM_KONTAKTE WHERE Datum >= '2020-01-01'")
    say("CRM_KONTAKTE rows since2020=" + str(cur.fetchone()[0]))
except Exception as exc:
    say(f"CRM err={str(exc)[:50]}")
con.close()
