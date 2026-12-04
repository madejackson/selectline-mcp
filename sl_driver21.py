r"""Driver21: last auth leads — DDE with the running client, more ProgIDs, add-in COM config.

- dump EinstellungWawiCOMStart from the LOCAL sl-einstellungen.xml
- enumerate XFakt/SelectLine ProgIDs and their LocalServer32
- DDE (dde.dll): try service/topic "AuftragCHSQL" / "XFakt"
- GetActiveObject on extra ProgIDs

Read-only. Incremental flush. Run: venv/Scripts/python.exe sl_driver21.py
"""
import ctypes
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def sh(cmd):
    r = subprocess.run(cmd, capture_output=True, timeout=60)
    return ((r.stdout or b"") + (r.stderr or b"")).decode("utf-8", "replace")


def say(s):
    print(str(s)[:190], flush=True)


p = os.path.join(os.environ.get("LOCALAPPDATA", ""), "SelectLine", "sl-einstellungen.xml")
if os.path.exists(p):
    raw = open(p, encoding="utf-8", errors="replace").read()
    say(f"XML local size={len(raw)}")
    for tag in ("EinstellungWawiCOMStart", "AddInEinstellungen", "KontaktStatusListe"):
        m = re.search("<" + tag + r".{0,240}", raw, re.S)
        if m:
            say(f"  <{tag[:22]}> " + re.sub(r"\s+", " ", m.group(0))[:150])
else:
    say("XML local MISSING")

for hive in ("HKLM\\SOFTWARE\\Classes\\CLSID", "HKLM\\SOFTWARE\\Classes\\WOW6432Node\\CLSID"):
    tag = "64" if "WOW6432Node" not in hive else "32"
    r = sh(["reg", "query", hive, "/f", "XFakt", "/k", "/s"])
    keys = [ln.strip() for ln in r.splitlines() if ln.strip().startswith("HKEY")]
    say(f"REG{tag} xfakt_keys={len(keys)}")
    for k in keys[:5]:
        val = sh(["reg", "query", k + "\\LocalServer32"])
        line = [ln for ln in val.splitlines() if "REG_SZ" in ln]
        tail = k.split("CLSID\\")[-1][:38]
        say(f"  {tail} -> " + (line[0].split("REG_SZ")[-1].strip()[:70] if line else "no LSP"))

for progid in ("XFakt.App", "AuftragCHSQL.App", "SelectLineCRM.App", "WawiCRM.App",
               "XFakt.CRM", "AuftragCHSQL", "XFakt"):
    r = sh(["reg", "query", "HKLM\\SOFTWARE\\Classes\\WOW6432Node\\CLSID", "/f", progid, "/k", "/s"])
    n = len([ln for ln in r.splitlines() if ln.strip().startswith("HKEY")])
    say(f"PROGID {progid} keys={n}")

import win32com.client as wc

for progid in ("AuftragCHSQL.App", "SelectLineCRM.App", "XFakt.CRM", "WawiCRM.App"):
    try:
        obj = wc.GetActiveObject(progid)
        say(f"GAO {progid}=OK type={type(obj).__name__}")
    except Exception as exc:
        say(f"GAO {progid}=err {str(exc)[:44]}")

# DDE: legacy SelectLine integration
try:
    dde = ctypes.CDLL("dde.dll")
    HINST = ctypes.c_ulong
    dde.DdeInitializeA.restype = HINST
    inst = ctypes.c_ulong(0)
    h = dde.DdeInitializeA(ctypes.byref(inst), ctypes.c_void_p(0), 0, 0)
    say(f"DDE init h={h}")
    if h == 0:
        svc = ctypes.create_string_buffer(b"AuftragCHSQL")
        topic = ctypes.create_string_buffer(b"System")
        hsvc = dde.DdeNameAddA(inst, svc)
        say(f"DDE name_add={hsvc}")
        hconv = dde.DdeConnectA(inst, svc, topic, ctypes.c_void_p(0))
        say(f"DDE connect AuftragCHSQL/System conv={hconv}")
        if hconv:
            dde.DdeDisconnect(hconv)
except Exception as exc:
    say(f"DDE err={type(exc).__name__} {str(exc)[:70]}")
