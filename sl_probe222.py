import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

wc.gencache.EnsureDispatch("XFakt.App")
path = None
for m, mod in sys.modules.items():
    f = getattr(mod, "__file__", "") or ""
    if f.endswith("IApp.py"):
        path = f
        break
print("P0 file_found=" + str(path is not None))
lines = []
for ln in open(path, encoding="utf-8"):
    t = ln.strip()
    if t.startswith("def Login(") or t.startswith("def EMailKontaktAnlegen("):
        lines.append(t[:115])
print("P1 n=" + str(len(lines)))
print("P2 " + lines[0][:115])
