r"""Driver18: replicate driver12's recipe, printing incrementally (partial output survives).

Run: venv/Scripts/python.exe sl_driver18.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc


def say(s):
    print(s[:150], flush=True)


app = wc.Dispatch("XFakt.App")
for name in ("LoginReady", "ApplicationReady", "Mandant", "Benutzer", "SQLServer"):
    fn = getattr(app, name, None)
    try:
        say(f"w.{name}={str(fn() if callable(fn) else fn)[:26]}")
    except Exception as exc:
        say(f"w.{name}=err {str(exc)[:20]}")
try:
    say(f"LOGIN ret={app.Login('', '')}")
except Exception as exc:
    say(f"LOGIN threw {str(getattr(exc, 'description', exc))[:36]}")
for name in ("LoginReady", "Mandant", "Benutzer"):
    fn = getattr(app, name, None)
    try:
        say(f"p.{name}={str(fn() if callable(fn) else fn)[:26]}")
    except Exception as exc:
        say(f"p.{name}=err {str(exc)[:20]}")
for arg in ("arnaud.frossard@sauter-bc.ch", "sauter-bc.ch", "Sauter"):
    try:
        adr = app.SucheAdresse(arg)
        say(f"SA {arg[:20]}=" + (f"id={adr.AdressID} firma={str(adr.Firma)[:22]}" if adr else "None"))
    except Exception as exc:
        say(f"SA {arg[:20]} err={str(exc)[:24]}")
try:
    kl = app.KontaktStatusListe()
    say(f"KS type={type(kl).__name__} n={getattr(kl, 'Count', None)}")
except Exception as exc:
    say(f"KS err={str(exc)[:36]}")
for meth in ("CreateFeldListe", "CreateOleFeldListe", "CreateOleAdress"):
    fn = getattr(app, meth, None)
    if fn is None:
        continue
    try:
        obj = fn()
        say(f"FL {meth} type={type(obj).__name__} mem={','.join(m for m in dir(obj) if not m.startswith('_'))[:60]}")
    except Exception as exc:
        say(f"FL {meth} err={str(exc)[:30]}")
try:
    import pyodbc

    con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                         "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
    cur = con.cursor()
    cur.execute("SELECT TOP 8 ADRESS_ID, Firma, Name, EMail, Ort FROM dbo.ADRESS "
                "WHERE EMail LIKE '%sauter-bc%' OR Firma LIKE '%Sauter%'")
    for r in cur.fetchall():
        say(f"SQL id={r[0]} firma={str(r[1])[:26]} name={str(r[2])[:16]} mail={str(r[3])[:26]} ort={str(r[4])[:12]}")
    con.close()
except Exception as exc:
    say(f"SQL err={str(exc)[:90]}")
