r"""Extract method NAME + full IL body for each IApp::Login call in the add-in dump."""
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
txt = open("il_intern.txt", encoding="utf-8", errors="replace").read()
if not txt:
    print("E no il_intern.txt")
    sys.exit(0)
lines = txt.splitlines()
sig = re.compile(r"^\s*\.method.*name::(\S+)")
name_at = {}
cur = "?"
for i, ln in enumerate(lines):
    m = sig.search(ln)
    if m:
        cur = m.group(1)
    name_at[i] = cur
targets = [i for i, ln in enumerate(lines) if "callvirt" in ln and re.search(r"::\s*Login", ln)]
print(f"N login_sites={len(targets)} meths={len(set(name_at[i] for i in targets))}")
seen = set()
for i in targets:
    nm = name_at[i]
    if nm in seen:
        continue
    seen.add(nm)
    j = i
    for k in range(i, max(0, i - 60), -1):
        if sig.search(lines[k]):
            j = k
            break
    body = " ".join(x.strip()[:38] for x in lines[j:i + 2])
    body = re.sub(r"\s+", " ", body)
    strs = [m.group(1) for x in lines[j:i + 2] for m in re.finditer(r'ldstr\s+"([^"]*)"', x)]
    print(f"M {nm[:34]} ldstr={strs[:8]}")
    print(f"B {body[:240]}")
    if len(seen) >= 3:
        break
