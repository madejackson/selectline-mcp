r"""Disassemble the Outlook add-in IL and extract the XFakt login call sequence."""
import os
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
DLL = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM\SelectLine.OutlookAddIn.WawiCRMIntern.dll"
ild = None
for root, dirs, files in os.walk(r"C:\Program Files (x86)\Microsoft SDKs\Windows"):
    for f in files:
        if f.lower() == "ildasm.exe":
            ild = os.path.join(root, f)
            break
    if ild:
        break
if not ild:
    print("E no ildasm")
    sys.exit(0)
p = subprocess.run([ild, "/text", "/items", DLL], capture_output=True, text=True, timeout=120)
il = p.stdout
open("il.txt", "w", encoding="utf-8").write(il)
print(f"I il_bytes={len(il)}")
lines = il.splitlines()
idx = [i for i, ln in enumerate(lines) if "callvirt" in ln and "Login" in ln]
print(f"J login_sites={len(idx)}")
for i in idx[:2]:
    seg = " ".join(x.strip() for x in lines[max(0, i - 12):i + 3])
    print(f"K {seg[:250]}")
