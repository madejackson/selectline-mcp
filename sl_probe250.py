r"""Search registry for SelectLine licence/Freischaltcode (masked) + disassemble main add-in."""
import os
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []
for hive in ("HKLM\\SOFTWARE\\WOW6432Node\\SelectLine", "HKCU\\Software\\SelectLine",
             "HKLM\\SOFTWARE\\SelectLine"):
    r = subprocess.run(["reg", "query", hive, "/s"], capture_output=True, text=True, timeout=45)
    lines = [ln.strip() for ln in r.stdout.splitlines() if ln.strip()]
    out.append(f"REG {hive.split(chr(92))[-1]} n={len(lines)}")
    for ln in lines[:8]:
        parts = ln.split(None, 2)
        if len(parts) >= 2 and "REG" in parts[1]:
            v = parts[2] if len(parts) > 2 else ""
            out.append(f"V {parts[0][:22]}={v[:5]}..len{len(v)}")
r = subprocess.run(["reg", "query", "HKLM\\SOFTWARE\\WOW6432Node", "/f", "Freischaltcode", "/s"],
                   capture_output=True, text=True, timeout=90)
hits = [ln.strip() for ln in r.stdout.splitlines() if ln.strip().startswith("HKEY")]
out.append(f"FS n={len(hits)} " + "; ".join(h[:70] for h in hits[:3])[:110])

DLL = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM\SelectLine.OutlookAddIn.WawiCRM.dll"
ild = None
for root, dirs, files in os.walk(r"C:\Program Files (x86)\Microsoft SDKs\Windows"):
    for f in files:
        if f.lower() == "ildasm.exe":
            ild = os.path.join(root, f)
            break
    if ild:
        break
if ild:
    p = subprocess.run([ild, "/text", DLL], capture_output=True, text=True, timeout=150)
    il = p.stdout
    open("il_main.txt", "w", encoding="utf-8").write(il)
    lines = il.splitlines()
    idx = [i for i, ln in enumerate(lines) if "Login" in ln and "callvirt" in ln]
    out.append(f"IL bytes={len(il)} login_sites={len(idx)}")
    for i in idx[:2]:
        seg = " ".join(x.strip()[:34] for x in lines[max(0, i - 10):i + 2])
        out.append(f"CALL {seg[:230]}")
else:
    out.append("IL no ildasm")
print("\n".join(out))
