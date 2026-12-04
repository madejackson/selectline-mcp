r"""Driver20: how the add-in starts/authenticates the client (config + registry + IL).

- dump add-in settings element (EinstellungWawiCOMStart) from sl-einstellungen.xml
- list every XFakt/SelectLine ProgID registered (HKCR + WOW6432Node)
- LocalServer32 for each (which exe serves it)
- IL: how the add-in obtains the App object (CreateInstance/Activator/AppObject)

Read-only. Run: venv/Scripts/python.exe sl_driver20.py
"""
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def sh(cmd):
    r = subprocess.run(cmd, capture_output=True, timeout=60)
    return ((r.stdout or b"") + (r.stderr or b"")).decode("utf-8", "replace")


def say(s):
    print(str(s)[:170], flush=True)


for base in (os.environ.get("APPDATA", ""), os.environ.get("LOCALAPPDATA", "")):
    p = os.path.join(base, "SelectLine", "sl-einstellungen.xml")
    if not os.path.exists(p):
        say(f"XML {base.split(chr(92))[-2]} MISSING")
        continue
    raw = open(p, encoding="utf-8", errors="replace").read()
    say(f"XML {base.split(chr(92))[-2]} size={len(raw)}")
    for tag in ("EinstellungWawiCOMStart", "AddInEinstellungen", "KontaktStatusListe",
                "EinstellungAutomatischeZuordnung"):
        m = re.search("<" + tag + r".{0,260}", raw, re.S)
        if m:
            say(f"  <{tag[:22]}> " + re.sub(r"\s+", " ", m.group(0))[:150])

for hive in ("HKCR\\CLSID", "HKLM\\SOFTWARE\\Classes\\WOW6432Node\\CLSID"):
    r = sh(["reg", "query", hive, "/f", "XFakt", "/k", "/s"])
    keys = [ln.strip() for ln in r.splitlines() if ln.strip().startswith("HKEY")]
    say(f"REG {hive.split(chr(92))[2]} xfakt_keys={len(keys)}")
    for k in keys[:4]:
        val = sh(["reg", "query", k + "\\LocalServer32"])
        line = [ln for ln in val.splitlines() if "REG_SZ" in ln]
        say("  " + k.split("CLSID\\")[-1][:40] + " -> " +
            (line[0].split("REG_SZ")[-1].strip()[:60] if line else "no LSP"))

DLLDIR = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM"
if os.path.isdir(DLLDIR):
    dlls = [f for f in os.listdir(DLLDIR) if f.lower().endswith(".dll")]
    say("ADDIN dlls=" + ",".join(dlls[:6])[:130])

il = ""
for f in ("il_intern.txt", "il_main.txt", "il2.txt"):
    if os.path.exists(f):
        il = open(f, encoding="utf-8", errors="replace").read()
        break
if not il:
    say("IL no dump")
else:
    for tok in ("CreateInstance", "Activator", "AppObject", "GetApp", "CreateApp",
                "LizenzClient", "LoginIntern", "SetLogonOk", "ComFreischaltcodeAnmelden"):
        n = il.count(tok)
        if n:
            i = il.find(tok)
            say(f"IL {tok}={n} " + re.sub(r"\s+", " ", il[max(0, i - 120):i + 60])[:140])
