r"""Driver16: get an authenticated XFakt session, resolve the Sauter address,
probe the FeldListe factory. Read-only; ASCII output only.

Run: venv/Scripts/python.exe sl_driver16.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []


def add(s):
    out.append(str(s)[:150])


# 1) ROT bind (running client registers as "!{clsid}")
CLSID = "2D5F94E0"
app = None
try:
    import pythoncom

    rot = pythoncom.GetRunningObjectTable()
    ctx = pythoncom.CreateBindCtx(0)
    entries = [(mk.GetDisplayName(ctx, None), mk) for mk in rot.EnumRunning()]
    add(f"ROT n={len(entries)} " + "; ".join(n[:40] for n, _ in entries[:5]))
    for name, mk in entries:
        if CLSID in name.upper():
            obj = rot.GetObject(mk)
            import win32com.client as wc

            app = wc.WrapPyIUnknown(obj)
            add(f"BOUND {name[:40]}")
            break
except Exception as exc:
    add(f"ROT err={type(exc).__name__} {str(exc)[:60]}")

import win32com.client as wc

if app is None:
    app = wc.Dispatch("XFakt.App")
    add("DISPATCH fresh")


def call(obj, name):
    fn = getattr(obj, name, None)
    if fn is None:
        return "no-member"
    try:
        return str(fn() if callable(fn) else fn)[:26]
    except Exception as exc:
        return "err " + str(exc)[:24]


for meth in ("LoginReady", "ApplicationReady", "Mandant", "Benutzer"):
    add(f"warm.{meth}={call(app, meth)}")
if call(app, "LoginReady") != "True":
    for args in (("", ""), ("SL_MTK", "")):
        try:
            r = app.Login(*args)
            add(f"login({args[0]}) ret={r} ready={call(app, 'LoginReady')} "
                f"mandant={call(app, 'Mandant')} user={call(app, 'Benutzer')}")
            if r:
                break
        except Exception as exc:
            add(f"login({args[0]}) err={str(getattr(exc, 'description', exc))[:40]}")

for arg in ("arnaud.frossard@sauter-bc.ch", "sauter-bc.ch", "Sauter"):
    try:
        adr = app.SucheAdresse(arg)
        add(f"SA {arg[:26]}=" + (f"id={adr.AdressID} firma={str(adr.Firma)[:22]}" if adr else "None"))
    except Exception as exc:
        add(f"SA {arg[:26]} err={str(exc)[:34]}")

try:
    kl = app.KontaktStatusListe()
    add(f"KS type={type(kl).__name__} n={getattr(kl, 'Count', None)}")
except Exception as exc:
    add(f"KS err={str(exc)[:44]}")

for meth in ("CreateFeldListe", "CreateOleFeldListe", "NeueFeldListe"):
    fn = getattr(app, meth, None)
    if fn is not None:
        try:
            fl = fn()
            add(f"FL {meth} type={type(fl).__name__} mem={','.join(m for m in dir(fl) if not m.startswith('_'))[:70]}")
            break
        except Exception as exc:
            add(f"FL {meth} err={str(exc)[:40]}")
for progid in ("XFakt.FeldListe", "XFakt.FieldList", "XFakt.KontaktListe"):
    try:
        fl = wc.Dispatch(progid)
        add(f"FL {progid} type={type(fl).__name__}")
        break
    except Exception as exc:
        add(f"FL {progid} err={str(exc)[:34]}")

import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT TOP 8 ADRESS_ID, Firma, Name, EMail, Ort FROM dbo.ADRESS "
            "WHERE EMail LIKE '%sauter-bc%' OR Firma LIKE '%Sauter%' OR Name LIKE '%Sauter%'")
for r in cur.fetchall():
    add(f"SQL id={r[0]} firma={str(r[1])[:24]} name={str(r[2])[:18]} mail={str(r[3])[:26]}")
cur.execute("SELECT COUNT(*) FROM dbo.CRM_KONTAKTE")
add(f"CRM rows={cur.fetchone()[0]}")
con.close()
print("\n".join(out[:22])[:1700])
