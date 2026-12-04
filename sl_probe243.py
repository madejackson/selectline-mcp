import os
import subprocess

SHARE = r"\\dc01\selectline$"
lines = []
try:
    top = os.listdir(SHARE)
    lines.append(f"TOP n={len(top)} " + ",".join(top[:12])[:90])
except Exception as exc:
    lines.append(f"TOP err={str(exc)[:60]}")
hits = []
for root, dirs, files in os.walk(SHARE):
    depth = root[len(SHARE):].count(os.sep)
    if depth > 3:
        dirs[:] = []
        continue
    for f in files:
        lf = f.lower()
        if any(k in lf for k in ("licen", "login", "schluessel", "key", "config")):
            hits.append(root[len(SHARE):] + "\\" + f)
    if len(hits) > 25:
        break
open("sharehits.txt", "w", encoding="utf-8").write("\n".join(hits[:25]))
lines.append(f"HITS n={len(hits)} " + "; ".join(hits[:4])[:90])
open("share.txt", "w", encoding="utf-8").write("\n".join(lines))
print(lines[-1][:110])
