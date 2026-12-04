import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
ADDIN = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM"
PAT = re.compile(rb"[\x20-\x7e]{6,120}")
NEEDLES = ["Login", "FeldListe", "FieldList", "Mandant", "Kontakt", "AdressBK",
           "BlobKey", "HauptNummer", "dc01", "http", "Server", "SL_MASERA",
           "Auftrag", "XFakt", "CreateKontakt", "Kontaktart"]

for f in ("SelectLine.OutlookAddIn.WawiCRMIntern.dll", "SelectLine.OutlookAddIn.WawiCRM.dll.config"):
    p = os.path.join(ADDIN, f)
    data = open(p, "rb").read()
    lines = []
    for n in NEEDLES:
        ex = []
        for m in PAT.finditer(data):
            s = m.group().decode("ascii", "replace")
            if n in s:
                ex.append(s[:70])
                if len(ex) >= 2:
                    break
        if ex:
            lines.append(f"{n}::" + " || ".join(ex))
    open("wawi_strings.txt", "w", encoding="utf-8").write("\n".join(lines))
    print(f"{f} hits={len(lines)} bytes={len(data)}")
