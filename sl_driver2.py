r"""One-shot: IL decompile of add-in + SelectLine.ini + licence strings (nb03, read-only)."""
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
PAT = re.compile(rb"[\x20-\x7e]{4,64}")
out = []

# 1) SelectLine.ini full content
ini = r"C:\Program Files (x86)\SelectLineSQL\SelectLine.ini"
try:
    raw = open(ini, encoding="utf-8", errors="replace").read()
    out.append(f"INI[{raw.replace(chr(13), ' ').replace(chr(10), ' ').strip()[:110]}]")
except Exception as exc:
    out.append(f"INI err={str(exc)[:40]}")

# 2) licence strings
dll = r"C:\Program Files (x86)\SelectLineSQL\SelectLine.Lizenz.Client.dll"
try:
    data = open(dll, "rb").read()
    hits = sorted({m.group().decode("ascii", "replace") for m in PAT.finditer(data)
                   if re.search(rb"Freischalt|Schluessel|Login|Mandant", m.group())})
    out.append(f"LIC n={len(hits)} " + "; ".join(hits[:5])[:110])
except Exception as exc:
    out.append(f"LIC err={str(exc)[:40]}")

# 3) IL of the add-in: Login call sites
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
    out.append("IL no ildasm")
else:
    p = subprocess.run([ild, "/text", "/utf8", DLL], capture_output=True, text=True, timeout=180)
    il = p.stdout or ""
    open("il2.txt", "w", encoding="utf-8").write(il)
    lines = il.splitlines()
    n = sum(1 for ln in lines if "Login" in ln)
    out.append(f"IL bytes={len(il)} lines={len(lines)} login_lines={n}")
    for i, ln in enumerate(lines):
        if "callvirt" in ln and "Login" in ln:
            seg = lines[max(0, i - 16):i + 2]
            strs = [m.group(1) for s in seg for m in re.finditer(r'ldstr\s+"([^"]*)"', s)]
            meths = [m.group(1) for s in seg for m in re.finditer(r"::([A-Za-z_][A-Za-z0-9_]*)", s)]
            out.append(f"CALL ldstr={strs[:6]} meth={meths[-6:]}")
            break
print("\n".join(out[:6])[:900])
