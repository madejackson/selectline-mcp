r"""Driver17: reproduce driver12's working recipe, then resolve the Sauter address.

Recipe that worked in driver12: Dispatch("XFakt.App") -> read LoginReady()/
ApplicationReady() -> Mandant()/Benutzer()/SQLServer()/MandantLand() (they raise,
harmless) -> Login("", "") RETURNS TRUE -> session authenticated.

Read-only: no writes. ASCII output. Run: venv/Scripts/python.exe sl_driver17.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

out = []
app = wc.Dispatch("XFakt.App")

for name in ("LoginReady", "ApplicationReady", "Mandant", "Benutzer", "SQLServer", "MandantLand"):
    fn = getattr(app, name, None)
    try:
        out.append(f"w.{name}={str(fn() if callable(fn) else fn)[:26]}")
    except Exception as exc:
        out.append(f"w.{name}=err {str(exc)[:22]}")

try:
    r = app.Login("", "")
    out.append(f"LOGIN ret={r}")
except Exception as exc:
    out.append(f"LOGIN threw {str(getattr(exc, 'description', exc))[:40]}")

for name in ("LoginReady", "ApplicationReady", "Mandant", "Benutzer", "SQLServer"):
    fn = getattr(app, name, None)
    try:
        out.append(f"p.{name}={str(fn() if callable(fn) else fn)[:26]}")
    except Exception as exc:
        out.append(f"p.{name}=err {str(exc)[:22]}")

for arg in ("arnaud.frossard@sauter-bc.ch", "sauter-bc.ch", "Sauter", "SAUTER Schweiz"):
    try:
        adr = app.SucheAdresse(arg)
        if adr is not None:
            out.append(f"SA {arg[:20]} id={adr.AdressID} bk={adr.AdressBK} "
                       f"firma={str(adr.Firma)[:24]} name={str(adr.Name)[:18]}")
        else:
            out.append(f"SA {arg[:20]} None")
    except Exception as exc:
        out.append(f"SA {arg[:20]} err={str(exc)[:26]}")

try:
    kl = app.KontaktStatusListe()
    out.append(f"KS type={type(kl).__name__} n={getattr(kl, 'Count', None)} "
               f"mem={','.join(m for m in dir(kl) if not m.startswith('_'))[:60]}")
except Exception as exc:
    out.append(f"KS err={str(exc)[:40]}")

for meth in ("CreateFeldListe", "CreateOleFeldListe", "NeueFeldListe", "CreateOleAdress"):
    fn = getattr(app, meth, None)
    if fn is None:
        continue
    try:
        obj = fn()
        out.append(f"FL {meth} type={type(obj).__name__} "
                   f"mem={','.join(m for m in dir(obj) if not m.startswith('_'))[:70]}")
    except Exception as exc:
        out.append(f"FL {meth} err={str(exc)[:34]}")

import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT TOP 8 ADRESS_ID, Firma, Name, EMail, Ort FROM dbo.ADRESS "
            "WHERE EMail LIKE '%sauter-bc%' OR Firma LIKE '%Sauter%'")
for r in cur.fetchall():
    out.append(f"SQL id={r[0]} firma={str(r[1])[:26]} name={str(r[2])[:16]} "
               f"mail={str(r[3])[:26]} ort={str(r[4])[:14]}")
con.close()
print("\n".join(out[:26])[:1900])
