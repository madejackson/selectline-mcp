r"""Probe 131: full route table + data-class codes from the deployed API assemblies.

probe130 skipped \\dc01\selectline$\Mobile Anwendungen\SelectLine API Backend\
SelectLine.API.Backend.exe (109 MB) on a size cap - that is the /slmobileApi app.
Scan it (and its Assemblies.Net siblings) with no size cap and dump:

  * every permission key 'Daten.<CODE>.<Verb>'  -> the full data-class code list.
    If Adresse has its own code (AD/KR/CR) distinct from KU/IN/LI, address
    permissions exist as a class and the 403s prove only KU/IN/LI were granted.
  * every route template: strings containing '{' and '/', filtered to
    Journal / Address / Person, plus a count of all templates.
Read-only.
"""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

DIRS = [r"\\dc01\selectline$\Mobile Anwendungen\SelectLine API Backend",
        r"\\dc01\selectline$\Mobile Anwendungen\SelectLine API Backend\Assemblies.Net",
        r"\\dc01\selectline$\SL\Server\Backend"]
STR_RE = re.compile(rb"[\x20-\x7e]{5,220}")
KEY_RE = re.compile(rb"Daten\.[A-Za-z0-9]{2,12}\.[A-Za-z]+")
TEMPLATE_RE = re.compile(r"[A-Za-z0-9_/.{}-]*\{[A-Za-z][A-Za-z0-9_]*\}[A-Za-z0-9_/.{}-]*")
WORDS = ("journal", "address", "person", "contact")


def strings(data: bytes) -> list[str]:
    return [m.group().decode("ascii", "replace") for m in STR_RE.finditer(data)]


def scan(p: str) -> None:
    try:
        size = os.path.getsize(p)
        data = open(p, "rb").read()
    except Exception as exc:
        print(f"  fail {p}: {type(exc).__name__}: {exc}")
        return
    keys = sorted({k.decode() for k in KEY_RE.findall(data)})
    s = strings(data)
    templates = sorted({t for t in s if TEMPLATE_RE.search(t)})
    hit = sorted({t for t in templates if any(w in t.lower() for w in WORDS)})
    plain = sorted({x for x in s if x.startswith("/") and len(x) < 120
                    and any(w in x.lower() for w in WORDS)})
    print(f"\n### {os.path.basename(p)} ({size} B)")
    print(f"  keys={len(keys)}  templates={len(templates)}  journal/address templates={len(hit)}")
    if keys:
        print("  ALL permission keys:", ", ".join(keys[:200]))
    for t in hit[:90]:
        print("   route:", t[:160])
    for u in plain[:40]:
        print("   path:", u[:150])


for d in DIRS:
    if not os.path.isdir(d):
        print(f"skip dir {d}")
        continue
    files = [f for f in sorted(os.listdir(d)) if f.lower().endswith((".dll", ".exe"))]
    sel = [f for f in files if re.search(r"selectline|mobile|api", f, re.I)]
    print(f"\n== dir {d}: {len(files)} dll/exe, {len(sel)} selected")
    for f in sel[:14]:
        scan(os.path.join(d, f))
print("done")
