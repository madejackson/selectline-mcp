r"""Verify the add-in's journal row (subject 012652) + locate Sauter in SL_MTK.

Read-only. ASCII output, incremental flush. Run: venv/Scripts/python.exe sl_verify.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"


def say(s):
    print(str(s)[:200], flush=True)


for db in ("SL_MTK", "SL_MASERA"):
    try:
        con = pyodbc.connect(DRV + f"Database={db};Trusted_Connection=yes;", timeout=10)
    except Exception as exc:
        say(f"DB {db} conn_err={str(exc)[:60]}")
        continue
    cur = con.cursor()
    cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.CRM_KONTAKTE') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    say(f"DB {db} cols({len(cols)})=" + ",".join(cols[:18])[:200])
    sel = [c for c in cols if c in
           ("KontaktID", "Kontaktart", "KontaktDatum", "Betreff", "CRM_AdressenID",
            "KontaktStatus", "Text", "Notiz", "Bemerkung", "Richtung", "Benutzer")]
    selstr = ",".join(sel)
    try:
        cur.execute("SELECT TOP 4 " + selstr + " FROM dbo.CRM_KONTAKTE ORDER BY KontaktID DESC")
        for r in cur.fetchall():
            say("  NEW " + " ".join(f"{c}={str(getattr(r, c))[:30]}" for c in sel)[:190])
        cur.execute("SELECT " + selstr + " FROM dbo.CRM_KONTAKTE WHERE Betreff LIKE '%012652%'")
        for r in cur.fetchall():
            say("  HIT " + " ".join(f"{c}={str(getattr(r, c))[:44]}" for c in sel)[:190])
    except Exception as exc:
        say(f"  ROWS err={str(exc)[:70]}")
    try:
        cur.execute("SELECT KontaktartID, Kontaktart FROM dbo.CRM_KONTAKTARTEN")
        say("  ARTEN " + "; ".join(f"{r[0]}={str(r[1])[:16]}" for r in cur.fetchall())[:170])
    except Exception as exc:
        say(f"  ARTEN err={str(exc)[:50]}")
    for pat, label in (("%sauter%", "sauter"), ("%frossard%", "frossard"), ("%pre fleuri%", "street")):
        try:
            cur.execute("SELECT TOP 4 ADRESS_ID, Firma, Name, EMail, Ort FROM dbo.ADRESS "
                        "WHERE LOWER(Firma) LIKE '" + pat + "' OR LOWER(Name) LIKE '" + pat + "' "
                        "OR LOWER(EMail) LIKE '" + pat + "' OR LOWER(Strasse) LIKE '" + pat + "'")
            rows = cur.fetchall()
            say(f"  {label} n={len(rows)}")
            for r in rows:
                say(f"    id={r[0]} firma={str(r[1])[:28]} name={str(r[2])[:18]} "
                    f"mail={str(r[3])[:30]} ort={str(r[4])[:14]}")
        except Exception as exc:
            say(f"  {label} err={str(exc)[:60]}")
    con.close()
