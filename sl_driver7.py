r"""Driver7: sl-einstellungen.xml (masked), tasklist bytes-safe, Login exception detail.

Run: py -3.12 sl_driver7.py   (ASCII output only)
"""
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []


def sh(cmd):
    r = subprocess.run(cmd, capture_output=True, timeout=45)
    return (r.stdout or b"").decode("utf-8", "replace") + (r.stderr or b"").decode("utf-8", "replace")


out.append("PROC " + " ".join(x.strip() for x in
           sh(["tasklist", "/fi", "IMAGENAME eq SelectLineClient.exe"]).splitlines()[:3])[:110])
for p in (os.path.join(os.environ.get("APPDATA", ""), "SelectLine", "sl-einstellungen.xml"),
          os.path.join(os.environ.get("LOCALAPPDATA", ""), "SelectLine", "sl-einstellungen.xml")):
    if not os.path.exists(p):
        out.append(f"XML {p.split(chr(92))[-3]} MISSING")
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
try:
    app.Login(os.environ.get("USERNAME", ""), "")
    out.append("L=OK")
except Exception as exc:
    args = getattr(exc, "args", ())
    flat = " :: ".join("|".join(str(y)[:40] for y in x) if isinstance(x, tuple) else str(x)[:40]
                       for x in args)
    out.append("LERR " + flat[:280])
print("\n".join(out[:20])[:1600])
