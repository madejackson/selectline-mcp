import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
ADDIN = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM"
PAT = re.compile(rb"[\x20-\x7e]{5,90}")
data = open(os.path.join(ADDIN, "SelectLine.OutlookAddIn.WawiCRMIntern.dll"), "rb").read()
NEEDLES = ["Login", "FeldListe", "Mandant", "Kontakt", "AdressBK", "BlobKey",
           "KontaktArt", "KontaktStatus", "EMailKontakt", "Anlegen", "XFakt"]
lines = []
for n in NEEDLES:
    hits = [m.group().decode("ascii", "replace") for m in PAT.finditer(data) if n in m.group()]
    lines.append(f"{n}={len(hits)}:{hits[0][:44] if hits else ''}")
open("needles.txt", "w", encoding="utf-8").write("\n".join(lines))
print("W n=" + str(len(lines)))
