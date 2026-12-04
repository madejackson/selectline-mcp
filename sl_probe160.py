import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
SQL = ("SELECT TOP 1 KUNDEN_ID, FIRMA, EMAIL FROM SL_MASERA.ADRESS "
       "WHERE EMAIL IS NOT NULL AND EMAIL <> '' AND KUNDEN_ID > 0")
con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute(SQL)
row = cur.fetchone()
con.close()
email = row[2] if row else ""
print(f"mandant={app.Mandant!r} ready={app.LoginReady} email={email[:28]}")

try:
    adr = app.SucheAdresse(email)
    if adr:
        mem = [m for m in dir(adr) if not m.startswith("_")]
        print(f"adr={type(adr).__name__} n={len(mem)} id={adr.AdressID} name={str(adr.Name)[:22]}")
    else:
        print("adr=None")
except Exception as exc:
    print(f"adr=FAIL {type(exc).__name__}:{str(exc)[:60]}")

try:
    kl = app.KontaktStatusListe()
    mem = [m for m in dir(kl) if not m.startswith("_")]
    print(f"kl={type(kl).__name__} n={len(mem)} first={','.join(mem[:16])[:80]}")
except Exception as exc:
    print(f"kl=FAIL {type(exc).__name__}:{str(exc)[:60]}")
