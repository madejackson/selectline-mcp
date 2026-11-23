"""Extract API routes and login payload fields from the SelectLine backend binaries.

READ-ONLY: opens files with 'rb', never writes, never contacts the API.

The API answers `WWW-Authenticate: SessionId`, and Swagger is behind auth, so the
login route + its field names are read out of the compiled binary's metadata
strings (XML doc comments embed route names like "POST /api/CloudServices/ConfirmLogin").

    python sl_routes.py <file...>
"""
from __future__ import annotations

import os
import re
import sys

STRINGS = re.compile(rb"[ -~]{5,200}")
ROUTE = re.compile(rb"(?:GET|POST|PUT|DELETE|PATCH)\s+/[A-Za-z0-9_/{}.-]+")
INTEREST = re.compile(
    rb"(sessionid|login|anmeld|logon|credential|passwort|password|loginname|benutzer"
    rb"|user|mandant|tenant|publicsession|signout|logout|signout)",
    re.I,
)


def scan(path: str, limit: int = 250_000_000) -> None:
    try:
        with open(path, "rb") as fh:
            data = fh.read(limit)
    except OSError as exc:
        print(f"!! {path}: {exc}")
        return
    routes: set[bytes] = set()
    names: set[bytes] = set()
    for m in ROUTE.finditer(data):
        routes.add(m.group(0))
    for s in STRINGS.finditer(data):
        if INTEREST.search(s.group(0)):
            names.add(s.group(0))
    print(f"### {os.path.basename(path)}  size={len(data)}  routes={len(routes)}  names={len(names)}")
    for r in sorted(routes)[:80]:
        print("ROUTE " + r.decode("ascii", "replace"))
    keep = [n for n in sorted(names) if len(n) <= 90]
    for n in keep[:220]:
        print("NAME " + n.decode("ascii", "replace"))


def main() -> int:
    args = sys.argv[1:]
    if not args:
        print("usage: python sl_routes.py <file...>")
        return 2
    for path in args:
        scan(path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
