r"""Decompile SelectLine.Lizenz.* to find the Schluessel/Freischaltcode source, and dump
the IL from the MAIN add-in (WawiCRM.dll) for LoginIntern/SetLogonOk/Freischaltcode."""
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
PAT = re.compile(rb"[\x20-\x7e]{3,40}")


def ildasm(dll, name):
    ild = None
    for root, dirs, files in os.walk(r"C:\Program Files (x86)\Microsoft SDKs\Windows"):
        for f in files:
            if f.lower() == "ildasm.exe":
                ild = os.path.join(root, f)
                break
        if ild:
            break
    if not ild:
        return None
    p = subprocess.run([ild, "/text", dll], capture_output=True, text=True, timeout=200)
    txt = p.stdout or ""
    open(name, "w", encoding="utf-8").write(txt)
    return txt


out = []
MAIN = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM\SelectLine.OutlookAddIn.WawiCRM.dll"
txt = ildasm(MAIN, "il_main.txt")
if txt:
    for tok in ("LoginIntern", "SetLogonOk", "ComFreischaltcode", "::Login", "Schluessel", "Benutzer"):
        n = txt.count(tok)
        if n:
            i = txt.find(tok)
            ctx = re.sub(r"\s+", " ", txt[max(0, i - 160):i + 60])
            out.append(f"I {tok}={n} ctx={ctx[:150]}")
    out.append(f"I bytes={len(txt)}")

for dll in (r"C:\Program Files (x86)\SelectLineSQL\Assemblies.Net\SelectLine.Lizenz.Client.dll",
            r"C:\Program Files (x86)\SelectLineSQL\Assemblies.Net\SelectLine.Lizenz.Core.dll"):
    if not os.path.exists(dll):
        continue
    data = open(dll, "rb").read()
    hits = sorted({m.group().decode("ascii", "replace") for m in PAT.finditer(data)
                   if re.search(rb"Freischalt|Schluessel|Registry|Lizenz", m.group())})
    out.append(f"D {os.path.basename(dll)} n={len(hits)} " + "; ".join(hits[:6])[:120])
print("\n".join(out[:10])[:1400])
