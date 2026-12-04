r"""Driver8: Login arg matrix. In SelectLine the login dialog is Mandant+Benutzer+Passwort,
so Login(Name,Passwort) likely wants (Mandant, Passwort) or (Benutzer, Passwort).

Run: py -3.12 sl_driver8.py   (ASCII output only)
"""
import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

u = os.environ.get("USERNAME", "")
combos = [("SL_MASERA", ""), ("SL_MASERA", u), ("SL_MTK", ""), (u, ""),
          (f"{os.environ.get('USERDOMAIN', '')}\\{u}", ""), ("SA", ""), ("", "")]
app = wc.Dispatch("XFakt.App")
ok = False
for i, (name, pw) in enumerate(combos):
    try:
        app.Login(name, pw)
        ok = True
        print(f"C{i} {name[:12]}=OK ready={app.LoginReady()} mandant={app.Mandant} benutzer={app.Benutzer}")
        break
    except Exception as exc:
        args = getattr(exc, "args", ())
        desc = str(args[1])[:24] if len(args) > 1 else str(exc)[:24]
        inner = ""
        if len(args) > 2 and isinstance(args[2], tuple):
            inner = str(args[2][3] if len(args[2]) > 3 else "")[:70]
        print(f"C{i} {name[:12]}=err {desc} {inner}")
print(f"LAST={str(app.LetzterFehler)[:140] if ok else 'see above'}")
