r"""Probe Windows-integrated auth path on XFakt.App (read-only)."""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
for name in ("Benutzer", "SQLServer", "MandantLand", "IntCH101", "ApplicationReady"):
    try:
        v = getattr(app, name)
        v = v() if callable(v) else v
        print(f"P{name}=" + str(v)[:40])
    except Exception as exc:
        print(f"P{name}=err " + str(exc)[:38])
try:
    print(f"PSetLogonOk=" + str(app.SetLogonOk()))
except Exception as exc:
    print(f"PSetLogonOk=err " + str(exc)[:38])
try:
    print(f"Pready_after=" + str(app.LoginReady()))
    print(f"Pmandant_after=" + str(app.Mandant())[:30])
except Exception as exc:
    print(f"Pmandant_after=err " + str(exc)[:38])
