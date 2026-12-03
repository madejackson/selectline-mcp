"""Probe 129: authoritative route + permission-key table from the deployed API binary.

Everything address-shaped answers 404 on https://dc01/slmobileApi, so enumerate
what is actually registered: read the deployed WebApi assemblies (via \\dc01\C$
inetpub, else \\dc01\selectline$\SL\Server) and extract

  * route templates containing 'Journal' / 'Address' / 'ContactPerson'
  * permission keys of the form 'Daten.XX.'  (data-class codes: KU/IN/LI/MW/AD/...)
  * Controller/RoutePrefix strings

Read-only: bytes are read, nothing is written on dc01.
"""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

SHARES = [r"\\dc01\C$\inetpub", r"\\dc01\selectline$\SL\Server"]
MAX_BYTES = 12 * 1024 * 1024
STR_RE = re.compile(rb"[\x20-\x7e]{6,160}")
KEY_RE = re.compile(rb"Daten\.[A-Za-z]{2,10}\.[A-Za-z]+")
ROUTE_WORDS = ("journal", "address", "contactperson", "adress")


def strings(data: bytes) -> list[str]:
    return [m.group().decode("ascii", "replace") for m in STR_RE.finditer(data)]


def dlls(root: str, depth: int = 4) -> list[str]:
    out: list[str] = []
    base = root
    for dirpath, dirnames, filenames in os.walk(base):
        d = dirpath[len(base):].count(os.sep)
        if d > depth:
            dirnames[:] = []
            continue
        for f in filenames:
            if f.lower().endswith((".dll", ".exe")) and "api" in f.lower():
                out.append(os.path.join(dirpath, f))
    return out[:40]


def scan(path: str) -> None:
    try:
        size = os.path.getsize(path)
        if size > MAX_BYTES:
            print(f"  skip (size {size}) {path}")
            return
        with open(path, "rb") as fh:
            data = fh.read()
    except Exception as exc:
        print(f"  read fail {path}: {type(exc).__name__}: {exc}")
        return
    s = strings(data)
    keys = sorted({k.decode() for k in KEY_RE.findall(data)})
    routes = [x for x in s if any(w in x.lower() for w in ROUTE_WORDS)]
    routes = sorted({r for r in routes if "{" in r or "/" in r or "Journal" in r})
    print(f"=== {path} ({size} bytes) keys={len(keys)} route-strings={len(routes)}")
    print("  permission keys:", ", ".join(keys[:60]) if keys else "-")
    for r in routes[:80]:
        print("   route:", r[:140])


for root in SHARES:
    print(f"\n### share {root}")
    if not os.path.isdir(root):
        print("  not reachable")
        continue
    found = dlls(root)
    print(f"  api dlls: {len(found)}")
    for p in found[:8]:
        scan(p)
print("done")
