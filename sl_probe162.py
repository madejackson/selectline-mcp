import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
SQL = "SELECT TOP 3 ADRESS_ID, FIRMA FROM SL_MASERA.ADRESS WHERE FIRMA <> '' ORDER BY ADRESS_ID DESC"
con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute(SQL)
rows = cur.fetchall()
con.close()
print(f"mandant={app.Mandant!r} ready={app.LoginReady} rows={len(rows)} ids={[r[0] for r in rows]}")

if rows:
    try:
        adr = app.SucheAdresseUeberId(rows[0][0])
        if adr:
            mem = [m for m in dir(adr) if not m.startswith("_")]
            print(f"byid={type(adr).__name__} n={len(mem)} id={adr.AdressID} name={str(adr.Name)[:20]} bk={str(adr.AdressBK)[:16]}")
        else:
            print("byid=None")
    except Exception as exc:
        print(f"byid=FAIL {type(exc).__name__}:{str(exc)[:50]}")

try:
    kl = app.KontaktStatusListe()
    mem = [m for m in dir(kl) if not m.startswith("_")]
    print(f"kl={type(kl).__name__} n={len(mem)} first={','.join(mem[:14])[:70]}")
except Exception as exc:
    print(f"kl=FAIL {type(exc).__name__}:{str(exc)[:50]}")
