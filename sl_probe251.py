r"""Print SelectLine.ini fully (28 bytes) + licence file inventory on nb03."""
import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []
p = r"C:\Program Files (x86)\SelectLineSQL\SelectLine.ini"
try:
    raw = open(p, encoding="utf-8", errors="replace").read()
    out.append("INI[" + raw.replace("\r", " ").replace("\n", " ").strip()[:120] + "]")
except Exception as exc:
    out.append(f"INI err={str(exc)[:40]}")
for root in (r"C:\Program Files (x86)\SelectLineSQL", r"C:\Program Files (x86)\SelectLine"):
    if not os.path.isdir(root):
        continue
    for f in sorted(os.listdir(root)):
        lf = f.lower()
        if "lizenz" in lf or "freischalt" in lf or lf.endswith(".lic") or lf.endswith(".ini"):
            fp = os.path.join(root, f)
            sz = os.path.getsize(fp)
            out.append(f"F {f} size={sz}")
            if sz < 4000:
                t = open(fp, encoding="utf-8", errors="replace").read()
                out.append(f"T {f}[" + t.replace("\r", " ").replace("\n", " ").strip()[:120] + "]")
print("\n".join(out[:8]))
