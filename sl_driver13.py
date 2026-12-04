r"""Driver13: login via the running client, resolve the Sauter address in SL_MTK,
preview the journal write. Read-only (no writes). ASCII output only.

Run with the 32-bit venv: venv/Scripts/python.exe sl_driver13.py
"""
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc
import win32com.client as wc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
out = []

app = wc.Dispatch("XFakt.App")
app.Login("", "")
for meth in ("LoginReady", "Mandant", "Benutzer"):
    try:
        out.append(f"{meth}={str(getattr(app, meth)())[:24]}")
    except Exception as exc:
        out.append(f"{meth}=err {str(exc)[:30]}")

con = pyodbc.connect(DRV + "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
for pat, label in (("%sauter-bc%", "email"), ("%Sauter%", "name")):
    q = ("SELECT TOP 6 ADRESS_ID, Firma, Name, EMail, Ort FROM dbo.ADRESS WHERE "
         + ("EMail LIKE '" + pat + "'" if label == "email" else "Name LIKE '" + pat + "' OR Firma LIKE '" + pat + "'"))
    try:
        cur.execute(q)
        rows = cur.fetchall()
        out.append(f"Q {label} n={len(rows)}")
        for r in rows:
            out.append(f"  id={r[0]} firma={str(r[1])[:22]} name={str(r[2])[:20]} mail={str(r[3])[:30]} ort={str(r[4])[:14]}")
    except Exception as exc:
        out.append(f"Q {label} err={str(exc)[:60]}")

cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%ANGEBOT%'")
tabs = [r[0] for r in cur.fetchall()]
out.append("OFFERTABS=" + ",".join(tabs[:5])[:70])
for t in tabs[:2]:
    cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    numc = next((c for c in cols if c.upper() in ("NUMMER", "BELEGNUMMER")), None)
    aidc = next((c for c in cols if c.upper() in ("ADRESS_ID", "KUNDEN_ID")), None)
    out.append(f"  {t} n={len(cols)} num={numc} addr={aidc}")
    if numc and aidc:
        cur.execute("SELECT TOP 3 " + aidc + " FROM dbo." + t + " WHERE " + numc + " = '314302'")
        out.append("    offer314302_addr=" + ",".join(str(r[0]) for r in cur.fetchall())[:30])
con.close()

try:
    kl = app.KontaktStatusListe()
    out.append(f"KONTAKTSTATUS type={type(kl).__name__} count={getattr(kl, 'Count', None)}")
except Exception as exc:
    out.append(f"KONTAKTSTATUS err={str(exc)[:50]}")
adr = app.SucheAdresse("arnaud.frossard@sauter-bc.ch")
out.append(f"SUCHE={type(adr).__name__ if adr else 'None'}"
           + (f" id={adr.AdressID} name={str(adr.Name)[:22]}" if adr else ""))
print("\n".join(out[:22])[:1500])
