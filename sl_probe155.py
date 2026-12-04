import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
names = sorted(n for n in dir(app) if not n.startswith("_"))
sel = [n for n in names if re.search(r"Adress|Kontakt|Journal|Login|Mandant|Positiv", n, re.I)]
print("SEL=" + ",".join(sel))
