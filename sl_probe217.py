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
sig = []
if path:
    for ln in open(path, encoding="utf-8"):
        t = ln.strip()
        if t.startswith("def Login") or t.startswith("def EMailKontaktAnlegen"):
            sig.append(t.replace("defaultNamedNotOptArg", "REQ").replace("defaultNamedOptArg", "OPT")[:120])
open("sig.txt", "w", encoding="utf-8").write("\n".join(sig))
out = subprocess.run(["reg", "query", "HKCR\\XFakt"], capture_output=True, text=True, timeout=40).stdout
progs = [ln.strip().split("\\")[-1] for ln in out.splitlines() if ln.strip().startswith("HKEY")]
open("progs.txt", "w", encoding="utf-8").write(",".join(progs))
print(f"W sig={len(sig)} progs={len(progs)}")
