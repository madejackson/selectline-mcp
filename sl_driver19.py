r"""Driver19: exact driver12 order. Do NOT invoke Mandant/Benutzer/SQLServer before Login.

driver12 did: LoginReady() -> ApplicationReady() -> print Mandant/Benutzer as bound
methods (not called) -> SQLServer/MandantLand (raise) -> Login("", "") returned OK.
driver13/14/18 called Mandant() first -> Login then throws. So order matters.

Read-only. Incremental flush. Run: venv/Scripts/python.exe sl_driver19.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc


def say(s):
    print(str(s)[:150], flush=True)


app = wc.Dispatch("XFakt.App")
say(f"ready={app.LoginReady()} appready={app.ApplicationReady}")
say(f"mandant_ref={app.Mandant}")
say(f"benutzer_ref={app.Benutzer}")
for name in ("SQLServer", "MandantLand"):
    try:
        say(f"{name}={getattr(app, name)}")
    except Exception as exc:
        say(f"{name}=err {str(exc)[:20]}")
try:
    r = app.Login("", "")
    say(f"LOGIN ret={r}")
except Exception as exc:
    say(f"LOGIN threw {str(getattr(exc, 'description', exc))[:36]}")
try:
    say(f"after ready={app.LoginReady()} mandant={app.Mandant()} benutzer={app.Benutzer()}")
except Exception as exc:
    say(f"after err={str(exc)[:24]}")
for arg in ("arnaud.frossard@sauter-bc.ch", "sauter-bc.ch", "Sauter"):
    try:
        adr = app.SucheAdresse(arg)
        say(f"SA {arg[:22]}=" + (f"id={adr.AdressID} bk={adr.AdressBK} firma={str(adr.Firma)[:22]}"
                                if adr else "None"))
    except Exception as exc:
        say(f"SA {arg[:22]} err={str(exc)[:24]}")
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
        say(f"FL {meth} type={type(obj).__name__} mem={','.join(m for m in dir(obj) if not m.startswith('_'))[:64]}")
    except Exception as exc:
        say(f"FL {meth} err={str(exc)[:30]}")
