r"""Disassemble WawiCRMIntern.dll IL; extract XFakt Login/LoginIntern call sequence."""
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
out = []
if not ild:
    out.append("E no ildasm")
else:
    p = subprocess.run([ild, "/text", DLL], capture_output=True, text=True, timeout=180)
    il = p.stdout
    open("il_intern.txt", "w", encoding="utf-8").write(il)
    lines = il.splitlines()
    idx = [i for i, ln in enumerate(lines) if "callvirt" in ln and ("Login" in ln or "Kontakt" in ln)]
    out.append(f"IL bytes={len(il)} sites={len(idx)}")
    for i in idx[:3]:
        seg = " ".join(x.strip()[:30] for x in lines[max(0, i - 8):i + 2])
        out.append(f"CALL {seg[:230]}")
print("\n".join(out[:5]))
