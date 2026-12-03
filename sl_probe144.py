r"""Probe 144: what transport does the SelectLine Outlook add-in use - COM, ERP.Net
(SignalR), or the REST mobile API? Determines whether Plurality can replicate it.

Cheap by design (nb03 stalls on recursive HKLM\Classes walks):
1) top-level file list of the add-in dir (no recursion) + any Interop/SignalR DLL.
2) targeted reg.exe queries only: HKCU\Software\SelectLine, HKLM WOW6432Node\SelectLine,
   Office\Outlook\Addins, and specific ProgID probes (no Classes enumeration).
3) byte string-scan of the add-in's own assemblies for: ProgIDs, CoCreateInstance /
   Dispatch / GetActiveObject, "signalr", "slmobileApi", "LoginId", "SessionId",
   AddressManagement / Journal route strings, and Interop namespace names.
4) %LOCALAPPDATA% config files for the add-in (mandant/server/user config location).
Read-only.
"""
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ADDIN = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM"


def reg(args):
    try:
        p = subprocess.run(["reg", "query", *args], capture_output=True, timeout=20)
        return (p.stdout or b"").decode("utf-8", "replace")
    except Exception as exc:
        return f"ERR {type(exc).__name__}: {exc}"


print("=== 1) add-in dir (top level) ===")
if os.path.isdir(ADDIN):
    for f in sorted(os.listdir(ADDIN)):
        p = os.path.join(ADDIN, f)
        kind = "DIR" if os.path.isdir(p) else str(os.path.getsize(p))
        print(f"  {f} {kind}")
else:
    print("  MISSING", ADDIN)

print("\n=== 2) targeted registry ===")
for key in (r"HKCU\Software\SelectLine", r"HKLM\SOFTWARE\WOW6432Node\SelectLine",
            r"HKLM\SOFTWARE\SelectLine"):
    out = reg([key, "/s"])
    print(f"--- {key} ---\n{out[:2200]}")
for key in (r"HKCU\Software\Microsoft\Office\Outlook\Addins",
            r"HKLM\SOFTWARE\Microsoft\Office\Outlook\Addins",
            r"HKLM\SOFTWARE\Wow6432Node\Microsoft\Office\Outlook\Addins"):
    out = reg([key, "/s"])
    print(f"--- {key} ---\n{out[:2000]}")

print("\n=== 2b) ProgID probes (exact keys, no enumeration) ===")
CANDS = ["SelectLine.Application", "SelectLine.SLServer", "SelectLine.Server",
         "SelectLineCOM.Application", "SLCom.Application", "SelectLine.Automation",
         "SelectLine.ERP", "SelectLine.ERPNet", "SLMobileApi.Client",
         "SelectLine.OutlookAddIn", "SelectLineAuftragCRM", "SelectLine.CRM"]
for pid in CANDS:
    out = reg(["HKLM\\SOFTWARE\\Classes\\" + pid])
    ok = "ERROR" not in out.upper() and out.strip()
    out2 = reg(["HKLM\\SOFTWARE\\Classes\\WOW6432Node\\" + pid])
    ok2 = "ERROR" not in out2.upper() and out2.strip()
    print(f"  {pid:28s} cls={bool(ok)} wow={bool(ok2)}")
    if ok:
        print("     " + out.replace("\n", " ")[:200])

print("\n=== 3) assembly string scan ===")
PAT = re.compile(rb"[\x20-\x7e]{6,200}")
NEEDLES = ("SelectLine.", "signalr", "slmobileApi", "LoginId", "SessionId",
           "AddressManagement", "/api/", "CoCreateInstance", "GetActiveObject",
           "Interop", "System.Runtime.InteropServices", "Dispatch",
           "Outlook.Application", "Office.Interop")
for root in (ADDIN,):
    if not os.path.isdir(root):
        continue
    for f in sorted(os.listdir(root)):
        if not f.lower().endswith((".dll", ".exe")):
            continue
        p = os.path.join(root, f)
        try:
            if os.path.getsize(p) > 40 * 1024 * 1024:
                continue
            data = open(p, "rb").read()
        except Exception:
            continue
        hits = {}
        for m in PAT.finditer(data):
            s = m.group().decode("ascii", "replace")
            for n in NEEDLES:
                if n in s:
                    hits.setdefault(n, []).append(s[:150])
        print(f"\n  ## {f} ({os.path.getsize(p)})")
        for n in NEEDLES:
            if n in hits:
                uniq = sorted(set(hits[n]))[:6]
                print(f"     {n}: {len(hits[n])}")
                for u in uniq:
                    print(f"        {u}")

print("\n=== 4) local config ===")
for base in (os.environ.get("LOCALAPPDATA", ""), os.environ.get("APPDATA", "")):
    cand = os.path.join(base, "SelectLine")
    if os.path.isdir(cand):
        print(f"  {cand}")
        for f in sorted(os.listdir(cand))[:25]:
            fp = os.path.join(cand, f)
            print(f"    {f} {'DIR' if os.path.isdir(fp) else os.path.getsize(fp)}")
            if os.path.isfile(fp) and f.lower().endswith((".json", ".xml", ".config", ".ini")):
                try:
                    txt = open(fp, encoding="utf-8", errors="replace").read()[:900]
                    print("      " + txt.replace("\n", " ")[:800])
                except Exception:
                    pass
print("done")
