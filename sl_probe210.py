import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

wc.gencache.EnsureDispatch("XFakt.App")
mod = [m for m in sys.modules if m.endswith(".IApp")]
txt = open(sys.modules[mod[0]].__file__, encoding="utf-8").read()
want = ("Login", "LoginIntern", "LoginReady", "GetMandant", "KontaktStatusListe",
        "KontaktadresseAnlegen", "EMailKontaktAnlegen", "SucheAdresseUeberId")
out = []
for name in want:
    for ln in txt.splitlines():
        if ln.strip().startswith("def " + name + "("):
            out.append(ln.strip()[:86])
            break
print("N=" + str(len(out)))
for i, ln in enumerate(out[:4]):
    print(f"S{i} {ln}")
