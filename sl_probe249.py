r"""Locate SelectLine config/licence across nb03; masked values; registry keys."""
import os
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []
roots = [r"C:\Program Files (x86)\SelectLineSQL", r"C:\Program Files (x86)\SelectLine",
         os.path.join(os.environ.get("APPDATA", ""), "SelectLine"),
         os.path.join(os.environ.get("LOCALAPPDATA", ""), "SelectLine"),
         r"C:\ProgramData\SelectLine"]
files = []
for r in roots:
    if not os.path.isdir(r):
        continue
    for root, dirs, fs in os.walk(r):
        for f in fs:
            lf = f.lower()
            if lf.endswith(".ini") or "freischalt" in lf or "lizenz" in lf or "licen" in lf:
                files.append(os.path.join(root, f))
        if len(files) > 15:
            break
out.append(f"FILES n={len(files)} " + "; ".join(os.path.basename(f) for f in files[:6])[:80])
for p in files[:6]:
    try:
        raw = open(p, encoding="utf-8", errors="replace").read()
        keys = [ln.strip()[:34] for ln in raw.splitlines()
                if "=" in ln and any(k in ln.lower() for k in ("server", "mandant", "datenbank", "user"))]
        out.append(f"K {os.path.basename(p)} bytes={len(raw)} " + " | ".join(keys[:3])[:90])
    except Exception as exc:
        out.append(f"K {os.path.basename(p)} err={str(exc)[:40]}")
r = subprocess.run(["reg", "query", "HKLM\\SOFTWARE\\WOW6432Node\\SelectLine", "/s"],
                   capture_output=True, text=True, timeout=45)
lines = [ln.strip() for ln in r.stdout.splitlines() if ln.strip()]
out.append(f"REG n={len(lines)} " + "; ".join(l.replace("HKEY_LOCAL_MACHINE\\SOFTWARE\\WOW6432Node\\SelectLine", "")[:34] for l in lines[:6])[:100])
print("\n".join(out))
