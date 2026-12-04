r"""Client config + running-object table + licence code locations (masked). nb03 read-only."""
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []

# 1) client settings xml (server/tenant)
for p in (os.path.join(os.environ.get("APPDATA", ""), "SelectLine", "sl-einstellungen.xml"),
          os.path.join(os.environ.get("LOCALAPPDATA", ""), "SelectLine", "sl-einstellungen.xml")):
    if not os.path.exists(p):
        continue
    raw = open(p, encoding="utf-8", errors="replace").read()
    out.append(f"X {p.split(chr(92))[-3]} size={len(raw)}")
    for m in re.finditer(r"<([A-Za-z0-9_.]+)([^>]*)>([^<]*)", raw):
        tag, attrs, text = m.group(1), m.group(2), m.group(3).strip()
        bits = []
        for k, v in re.findall(r'(\w+)="([^"]*)"', attrs):
            hide = bool(re.search(r"schlu|passw|code", k, re.I))
            bits.append(f"{k}={'..len' + str(len(v)) if hide else v[:12]}")
        if text:
            hide = bool(re.search(r"schlu|passw|code", tag, re.I))
            bits.append(f"txt={'..len' + str(len(text)) if hide else text[:12]}")
        if bits:
            out.append(f"  <{tag[:20]}> " + " ".join(bits)[:100])

# 2) running object table
try:
    import pythoncom

    rot = pythoncom.GetRunningObjectTable()
    ctx = pythoncom.CreateBindCtx(0)
    n = 0
    for mk in rot.EnumRunning():
        name = mk.GetDisplayName(ctx, None)
        n += 1
        if n <= 6:
            out.append(f"ROT {name[:90]}")
    out.append(f"ROT total={n}")
except Exception as exc:
    out.append(f"ROT err={str(exc)[:60]}")

# 3) licence/Freischaltcode locations
for hive in ("HKLM\\SOFTWARE\\WOW6432Node\\SelectLine", "HKCU\\Software\\SelectLine"):
    r = subprocess.run(["reg", "query", hive, "/v", "Freischaltcode"], capture_output=True,
                       text=True, timeout=40)
    v = [ln for ln in r.stdout.splitlines() if "Freischaltcode" in ln]
    out.append(f"REG {hive.split(chr(92))[-1]}Freischaltcode={'yes' if v else 'no'}")
lic = r"C:\Program Files (x86)\SelectLineSQL\Lizenz"
try:
    ent = os.listdir(lic)
    out.append(f"LIZ dir n={len(ent)} " + "; ".join(ent[:5])[:70])
except Exception as exc:
    out.append(f"LIZ dir err={str(exc)[:45]}")

# 4) COM activation-code registration behaviour
try:
    import win32com.client as wc

    app = wc.Dispatch("XFakt.App")
    try:
        app.ComFreischaltcodeAnmelden("")
        out.append("CFCA empty=OK")
    except Exception as exc:
        out.append("CFCA empty desc=" + str(getattr(exc, "description", exc))[:90])
except Exception as exc:
    out.append(f"CFCA err={str(exc)[:50]}")
print("\n".join(out[:26])[:1700])
