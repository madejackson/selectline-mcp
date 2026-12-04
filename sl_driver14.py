r"""Driver14: authenticated COM session via the running client, then resolve the address.

Working recipe (from driver12): Dispatch -> read LoginReady()/ApplicationReady()
(warm-up) -> Login("", "") returns True -> session usable.

Read-only. ASCII output only. Run: venv/Scripts/python.exe sl_driver14.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

out = []
app = wc.Dispatch("XFakt.App")


def call(name):
    fn = getattr(app, name, None)
    if fn is None:
        return "no-member"
    try:
        return str(fn() if callable(fn) else fn)[:26]
    except Exception as exc:
        return "err " + str(exc)[:26]


for name in ("LoginReady", "ApplicationReady", "Mandant", "Benutzer", "SQLServer"):
    out.append(f"warm.{name}={call(name)}")
try:
    r = app.Login("", "")
    out.append(f"login_ret={r} ready_after={call('LoginReady')} mandant={call('Mandant')} "
               f"user={call('Benutzer')}")
except Exception as exc:
    out.append(f"login=err {str(getattr(exc, 'description', exc))[:40]} ready_after={call('LoginReady')}")

if "True" in out[-1]:
    for arg in ("arnaud.frossard@sauter-bc.ch", "sauter-bc.ch", "Sauter"):
        try:
            adr = app.SucheAdresse(arg)
            if adr is not None:
                out.append(f"SA {arg} id={adr.AdressID} firma={str(adr.Firma)[:24]} "
                           f"name={str(adr.Name)[:20]} mail={str(adr.EMailAdresse)[:32]}")
            else:
                out.append(f"SA {arg}=None")
        except Exception as exc:
            out.append(f"SA {arg}=err {str(exc)[:34]}")
    try:
        kl = app.KontaktStatusListe()
        out.append(f"KS type={type(kl).__name__} n={getattr(kl, 'Count', None)} "
                   f"mem={','.join(m for m in dir(kl) if not m.startswith('_'))[:70]}")
    except Exception as exc:
        out.append(f"KS err={str(exc)[:40]}")
print("\n".join(out[:16])[:1400])
