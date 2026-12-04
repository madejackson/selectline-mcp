import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

g = wc.gencache.EnsureDispatch("XFakt.App")
mem = [m for m in dir(g) if not m.startswith("_")]
print("N n=" + str(len(mem)))
for name in ("Login", "LoginIntern", "LoginReady", "Mandant", "EMailKontaktAnlegen",
             "KontaktadresseAnlegen", "KontaktStatusListe", "SucheAdresse", "GetMandant"):
    d = getattr(g, name).__doc__
    print(f"D {name}={str(d)[:80]}")
