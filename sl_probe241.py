import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import selectline_com as c
import win32com.client as wc

g = wc.gencache.EnsureDispatch("XFakt.App")
names = [n for n in dir(g) if "Feld" in n or "Liste" in n]
print("A feld_app=" + ",".join(names[:8])[:100])
fl = [n for n in dir(g) if n.startswith("Kontakt") or n.startswith("EMail")]
print("B kontakt=" + ",".join(fl[:8])[:100])
print(f"C import=com_ok tools_ok={hasattr(c, 'sl_com_create_kontakt')}")
