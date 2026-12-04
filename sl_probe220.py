import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

g = wc.gencache.EnsureDispatch("XFakt.App")
out = []
for name in ("Login", "LoginIntern", "LoginReady", "Mandant", "EMailKontaktAnlegen",
             "KontaktadresseAnlegen", "KontaktStatusListe", "SucheAdresseUeberId"):
    doc = getattr(g, name).__doc__ or ""
    m = re.search(r"def [^(]+\(([^)]*)\)", doc)
    out.append(f"{name}({(m.group(1) if m else doc[:60])})")
print("N=" + str(len(out)))
print("A " + out[0][:110])
print("B " + out[1][:110])
print("C " + out[2][:110])
print("D " + out[3][:110])
