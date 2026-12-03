r"""Probe 130: locate the mobile-API assemblies and dump route + permission keys.

probe129 scanned only *api*-named dlls under \\dc01\selectline$\SL\Server\Backend
and found nothing. The /slmobileApi app is a separate web app (IIS), so:

 1) list the share tree (depth 3) for every dll/exe whose name contains
    'Mobile', 'WebApi', 'Api' -> candidate assembly set;
 2) scan SelectLine.Server.Core.dll + candidates for
    - permission keys 'Daten.<CODE>.<Verb>'  (which data classes exist at all,
      e.g. KU/IN/LI/MW/AD/ART/BELEG)
    - route templates mentioning Journal / Address / ContactPerson
    - [RoutePrefix]/Controller names
Read-only.
"""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOTS = [r"\\dc01\selectline$", r"\\dc01\C$\inetpub"]
NAME_RE = re.compile(r"(mobile|webapi|api)", re.I)
KEY_RE = re.compile(rb"Daten\.[A-Za-z0-9]{2,12}\.[A-Za-z]+")
STR_RE = re.compile(rb"[\x20-\x7e]{6,200}")
WORDS = ("journal", "address", "contactperson", "adress", "person")
MAX = 20 * 1024 * 1024


def collect(root: str, depth: int = 4) -> list[str]:
    out: list[str] = []
    if not os.path.isdir(root):
        return out
    base = root.rstrip("\\")
    for dirpath, dirnames, filenames in os.walk(base):
        if dirpath[len(base):].count(os.sep) > depth:
            dirnames[:] = []
            continue
        for f in filenames:
            if f.lower().endswith((".dll", ".exe")) and NAME_RE.search(f):
                out.append(os.path.join(dirpath, f))
    return out


def scan(path: str, label: str) -> None:
    try:
        size = os.path.getsize(path)
        if size > MAX:
            print(f"  skip {path} size={size}")
            return
        data = open(path, "rb").read()
    except Exception as exc:
        print(f"  fail {path}: {type(exc).__name__}")
        return
    keys = sorted({k.decode() for k in KEY_RE.findall(data)})
    s = strings_of(data)
    routes = sorted({x for x in s if any(w in x.lower() for w in WORDS)
                     and ("{" in x or "/" in x or "Journal" in x)})
    prefixes = sorted({x for x in s if "RoutePrefix" in x or x.endswith("Controller")})
    print(f"### {label} {path} ({size}B) keys={len(keys)} routes={len(routes)} prefixes={len(prefixes)}")
    if keys:
        print("  keys:", ", ".join(keys[:80]))
    for r in routes[:70]:
        print("   route:", r[:150])
    for p in prefixes[:40]:
        print("   ctrl:", p[:110])


def strings_of(data: bytes) -> list[str]:
    return [m.group().decode("ascii", "replace") for m in STR_RE.finditer(data)]


targets: list[str] = []
for root in ROOTS:
    found = collect(root)
    print(f"\n## root {root} -> {len(found)} candidates")
    for p in found[:12]:
        print("   ", p)
    targets += found[:12]

core = r"\\dc01\selectline$\SL\Server\Backend\SelectLine.Server.Core.dll"
if os.path.isfile(core):
    targets.insert(0, core)

print("\n=== scanning ===")
for t in targets[:10]:
    scan(t, "cand")
print("done")
