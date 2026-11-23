"""Discover the SelectLine Mobile API auth handshake from the API's own binaries.

READ-ONLY: opens files with 'rb' only, never writes, never calls the API.

Scans the API backend folders on \\\\dc01\\selectline$ for string literals that
reveal login routes, the SessionId handshake, and swagger paths, so the MCP
wrapper can authenticate correctly.

    python discover_auth.py [--root "\\\\dc01\\selectline$\\Mobile Anwendungen"]
"""
from __future__ import annotations

import os
import re
import sys

KEYS = (
    b"SessionId",
    b"sessionid",
    b"login",
    b"Login",
    b"Anmelden",
    b"anmelden",
    b"sign",
    b"Sign",
    b"password",
    b"Password",
    b"Passwort",
    b"swagger",
    b"Swagger",
    b"openapi",
)
ROUTE = re.compile(rb"(?:GET|POST|PUT|DELETE)?\s*/[A-Za-z0-9_{}./-]{2,60}")
STRING = re.compile(rb"[ -~]{6,120}")
NAME_PAT = re.compile(r"(selectline|mobile|api|webapi|backend)", re.I)


def strings(data: bytes) -> list[bytes]:
    return STRING.findall(data)


def scan_file(path: str, limit_bytes: int = 12_000_000) -> list[str]:
    hits: list[str] = []
    try:
        size = os.path.getsize(path)
        with open(path, "rb") as fh:
            data = fh.read(min(size, limit_bytes))
    except OSError as exc:
        return [f"  ! {exc}"]
    for s in strings(data):
        if any(k in s for k in KEYS):
            hits.append("  " + s.decode("ascii", "replace"))
        elif s.startswith(b"/api") or s.startswith(b"/swagger") or s.startswith(b"/help"):
            hits.append("  route: " + s.decode("ascii", "replace"))
    return hits[:60]


def main() -> int:
    root = sys.argv[sys.argv.index("--root") + 1] if "--root" in sys.argv else r"\\dc01\selectline$\Mobile Anwendungen"
    targets: list[str] = []
    for base, dirs, files in os.walk(root):
        dirs[:] = [d for d in dirs if d.lower() not in ("assemblies.net", "assemblies.net6", "cef", "cef_sharp")]
        for name in files:
            if not NAME_PAT.search(name):
                continue
            if not name.lower().endswith((".dll", ".exe", ".json", ".config", ".ini", ".xml", ".txt", ".md", ".pdb")):
                continue
            if name.lower().startswith(("devexpress", "microsoft", "newtonsoft", "azure", "entityframework")):
                continue
            targets.append(os.path.join(base, name))
    print(f"targets: {len(targets)}")
    seen: set[str] = set()
    for path in sorted(targets):
        rel = path.replace(root, "")
        hits = scan_file(path)
        new = [h for h in hits if h not in seen]
        if not new:
            continue
        for h in new[:25]:
            seen.add(h)
            print(f"{rel}\n{h}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
