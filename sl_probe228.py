import os
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

wc.gencache.EnsureDispatch("XFakt.App")
path = None
for mod in sys.modules.values():
    f = getattr(mod, "__file__", "") or ""
    if os.path.basename(f) == "IApp.py":
        path = f
        break
sigs = []
for ln in open(path, encoding="utf-8"):
    t = ln.strip()
    for name in ("LoginIntern", "KontaktadresseAnlegen", "GetMandant", "Mandant"):
        if t.startswith("def " + name + "("):
            sigs.append(t.replace("defaultNamedNotOptArg", "REQ").replace("defaultNamedOptArg", "OPT")[:110])
open("sig2.txt", "w", encoding="utf-8").write("\n".join(sigs))
out = subprocess.run(["reg", "query", "HKCR", "/f", "XFakt.", "/k", "/s"],
                     capture_output=True, text=True, timeout=60).stdout
progs = sorted({ln.strip().split("\\")[-1] for ln in out.splitlines()
                if ln.strip().startswith("HKEY") and "XFakt." in ln})
open("progs2.txt", "w", encoding="utf-8").write(",".join(progs))
print(f"W sigs={len(sigs)} progs={len(progs)}")
