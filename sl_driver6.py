r"""Driver6: full Login exception detail + client settings (masked) + licence probe. ASCII only.

Run: py -3.12 sl_driver6.py
"""
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []

for img in ("SelectLineClient.exe", "AuftragCHSQL.exe"):
    r = subprocess.run(["tasklist", "/fi", f"IMAGENAME eq {img}"], capture_output=True,
                       text=True, timeout=40).stdout
    out.append(f"PROC {img}={'yes' if img.split('.')[0] in r else 'no'}")

for p in (os.path.join(os.environ.get("APPDATA", ""), "SelectLine", "sl-einstellungen.xml"),
          os.path.join(os.environ.get("LOCALAPPDATA", ""), "SelectLine", "sl-einstellungen.xml")):
    if not os.path.exists(p):
        continue
    raw = open(p, encoding="utf-8", errors="replace").read()
    out.append(f"XML {p.split(chr(92))[-3]} size={len(raw)}")
    for line in raw.splitlines():
        t = line.strip()
        if not t.startswith("<"):
            continue
        for k, v in re.findall(r'(\w+)="([^"]*)"', t):
            if re.search(r"schlu|passw|code|key", k, re.I):
                t = t.replace(f'"{v}"', f'"len{len(v)}"')
        out.append("  " + t[:95])

import win32com.client as wc

app = wc.Dispatch("XFakt.App")
u = os.environ.get("USERNAME", "")
for tag, args in (("Lwin", (u, "")), ("Ldom", (os.environ.get("USERDOMAIN", "") + "\\" + u, ""))):
    try:
        app.Login(*args)
        out.append(f"{tag}=OK ready={app.LoginReady()} mandant={app.Mandant}")
        break
    except Exception as exc:
        a = getattr(exc, "args", ())
        parts = []
        for x in a:
            if isinstance(x, tuple):
                parts.append("|".join(str(y)[:60] for y in x))
            else:
                parts.append(str(x)[:60])
        out.append(f"{tag}=err " + " :: ".join(parts)[:260])
try:
    out.append(f"letzter={str(app.LetzterFehler)[:120]}")
except Exception as exc:
    out.append("letzter err=" + str(getattr(exc, "description", exc))[:60])
print("\n".join(out[:22])[:1700])
