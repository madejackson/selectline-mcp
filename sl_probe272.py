import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
base = os.path.join(os.environ["APPDATA"], "SelectLine")
print("DIR " + base + " exists=" + str(os.path.isdir(base)), flush=True)
p = os.path.join(base, "sl-einstellungen.xml")
if not os.path.exists(p):
    print("MISSING", flush=True)
    sys.exit(0)
raw = open(p, encoding="utf-8", errors="replace").read()
print("SIZE=" + str(len(raw)), flush=True)
for m in re.finditer(r"<([A-Za-z0-9_.]+)([^>]*)(/>|>([^<]*))", raw):
    tag, attrs, text = m.group(1), m.group(2), (m.group(4) or "").strip()
    bits = []
    for k, v in re.findall(r'(\w+)="([^"]*)"', attrs):
        hide = bool(re.search(r"passw|schlu|code", k, re.I))
        bits.append(f"{k}={'len' + str(len(v)) if hide else v[:18]}")
    if text:
        hide = bool(re.search(r"passw|schlu|code", tag, re.I))
        bits.append(f"txt={'len' + str(len(text)) if hide else text[:18]}")
    print(f"<{tag[:26]}> " + " ".join(bits)[:120], flush=True)
