import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
p = os.path.join(os.environ["APPDATA"], "SelectLine", "sl-einstellungen.xml")
raw = open(p, encoding="utf-8", errors="replace").read()
out = []
m = re.search(r"<EinstellungWawiCOMStart.*?</EinstellungWawiCOMStart>", raw, re.S)
out.append("COMSTART " + (re.sub(r"\s+", " ", m.group(0))[:220] if m else "none"))
for el in ("AddInEinstellungen", "KontaktStati", "EinstellungKontaktStatus", "Region"):
    mm = re.search(r"<" + el + r"[^>]*>(.{0,140})", raw, re.S)
    if mm:
        out.append(f"{el[:16]} " + re.sub(r"\s+", " ", mm.group(1))[:120])
print("\n".join(out)[:900])
