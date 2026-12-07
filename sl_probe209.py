import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

wc.gencache.EnsureDispatch("XFakt.App")
mod = [m for m in sys.modules if m.endswith(".IApp")]
path = sys.modules[mod[0]].__file__
txt = open(path, encoding="utf-8").read()
want = ("Login", "LoginIntern", "LoginReady", "GetMandant", "Mandant", "KontaktStatusListe",
        "KontaktadresseAnlegen", "EMailKontaktAnlegen", "KontaktadresseAnzeigen", "SucheAdresseUeberId")
lines = []
for name in want:
    m = re.search(r"def " + name + r"\(self[^)]*\)", txt)
    if m:
        lines.append(f"{name}({m.group()[len('def ' + name + '(self'):])}"[:88])
print("N=" + str(len(lines)))
for i, ln in enumerate(lines[:4]):
    print(f"S{i} {ln}")
