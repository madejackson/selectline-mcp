r"""Read the SelectLine client licence: key names + masked values (no secrets printed)."""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
BASE = r"C:\Program Files (x86)\SelectLineSQL"
cands = []
for root, dirs, files in os.walk(BASE):
    for f in files:
        lf = f.lower()
        if lf.endswith(".ini") or lf.endswith(".cfg") or lf.endswith(".config") or "lizenz" in lf:
            cands.append(os.path.join(root, f))
    if len(cands) > 12:
        break
out = []
for p in cands[:12]:
    try:
        sz = os.path.getsize(p)
        if sz > 200000:
            out.append(f"SKIP {os.path.basename(p)} size={sz}")
            continue
        raw = open(p, encoding="utf-8", errors="replace").read()
        out.append(f"FILE {os.path.relpath(p, BASE)} size={sz}")
        for ln in raw.splitlines():
            if "=" not in ln:
                continue
            k, v = ln.split("=", 1)
            k = k.strip()
            v = v.strip()
            if re.search(r"server|mandant|datenbank|instanz|schluessel|freischalt|benutzer|user", k, re.I):
                masked = v[:3] + "..len" + str(len(v)) if len(v) > 6 else v
                out.append(f"  {k} = {masked}")
    except Exception as exc:
        out.append(f"ERR {os.path.basename(p)} {str(exc)[:40]}")
print("\n".join(out[:22])[:1400])
