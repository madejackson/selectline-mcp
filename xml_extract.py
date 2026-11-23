"""Extract DTO shapes + route summaries from SelectLine's XML doc file.

READ-ONLY: opens the XML with 'rb' only. No writes, no API calls.

    python xml_extract.py <xml-path> [--only Login|Session|Tenant|Credential]
"""
from __future__ import annotations

import re
import sys

MEMBER = re.compile(rb'<member name="([TPM]):SelectLine\.Server\.DataTransfer\.([A-Za-z0-9_.]+)">')
SUMMARY = re.compile(rb"<summary>(.*?)</summary>", re.S)

INTEREST = re.compile(
    r"(LogInCredentialsDto|SignInCredentialsDto|AuthenticationTokenRequestDto|ValidationCredentialsDto"
    r"|WindowsSignInCredentialsDto|UserTagSignInCredentialsDto|SessionUserUpdateDto"
    r"|TenantDto|SessionInformationDto|TenantSystemDto|LoginResponse|SignInResponse|SessionDto)",
)


def main() -> int:
    path = sys.argv[1]
    only = sys.argv[sys.argv.index("--only") + 1] if "--only" in sys.argv else ""
    rx = INTEREST if not only else re.compile(only, re.I)
    data = open(path, "rb").read()
    hits = []
    for m in MEMBER.finditer(data):
        kind, name = m.group(1).decode(), m.group(2).decode()
        tail = data[m.end(): m.end() + 700]
        s = SUMMARY.search(tail)
        summary = s.group(1).decode("utf-8", "replace").strip() if s else ""
        base = name.split(".")[0]
        if rx.search(base) or rx.search(name):
            hits.append((kind, name, summary[:180]))
    # class definitions (T:) first, then their properties (P:), then methods (M:)
    order = {"T": 0, "P": 1, "M": 2}
    for kind, name, summary in sorted(hits, key=lambda h: (h[1].split(".")[0], order.get(h[0], 3), h[1])):
        print(f"{kind} {name}" + (f"  :: {summary}" if summary else ""))
    print(f"total: {len(hits)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
