import os
import subprocess

CFG = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM\SelectLine.OutlookAddIn.WawiCRM.dll.config"
raw = open(CFG, encoding="utf-8", errors="replace").read()
reg = ""
for hive in ("HKCU\\Software\\SelectLine", "HKLM\\SOFTWARE\\WOW6432Node\\SelectLine"):
    r = subprocess.run(["reg", "query", hive, "/s"], capture_output=True, text=True, timeout=45)
    reg += r.stdout
open("cfgreg.txt", "w", encoding="utf-8").write(raw + "\n#REG#\n" + reg)
print(f"N cfg={len(raw)} reg={len(reg)}")
