import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

g = wc.gencache.EnsureDispatch("XFakt.App")
pkg = [m for m in sys.modules if "gen_py" in m and "XFakt" in m]
txt = ""
for m in pkg:
    try:
        txt = open(sys.modules[m].__file__, encoding="utf-8").read()
        if "def Login(" in txt:
            break
    except Exception:
        pass
sig = ""
for ln in txt.splitlines():
    t = ln.strip()
    if t.startswith("def Login("):
        sig = t
        break
print("L0 " + sig[:110])
fl = None
for m in pkg:
    fl = getattr(sys.modules[m], "FeldListe", None)
    if fl:
        break
if fl is None:
    print("L1 FeldListe=missing")
else:
    mem = [n for n in dir(fl) if not n.startswith("_") and "Feld" in n]
    print(f"L1 FeldListe n={len(mem)} " + ",".join(mem[:8])[:110])
