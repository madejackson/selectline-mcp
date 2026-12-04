import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

wc.gencache.EnsureDispatch("XFakt.App")
mod = None
for m, obj in sys.modules.items():
    if "gen_py" in m and getattr(obj, "__file__", "") and "XFakt" in m:
        mod = obj
        break
names = [n for n in dir(mod) if n[0].isupper()]
feld = [n for n in names if "Feld" in n]
print("A feld=" + ",".join(feld[:6])[:80])
co = [n for n in names if n.endswith("Class")]
print("B classes=" + ",".join(co[:8])[:80])
