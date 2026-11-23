"""Register the selectline MCP server in the Plurality client's mcp.json.

Idempotent. Runs via python because PowerShell quoting mangles JSON (memory #196).
Writes UTF-8 without BOM - the client refuses a BOM. Paths built with ntpath so
the JSON contains backslashes, not "C:\\Code\\Selectline/venv/...".

    python register_mcp.py            # add/update the entry
    python register_mcp.py --check    # report only, write nothing
"""
from __future__ import annotations

import json
import ntpath
import os
import sys
from pathlib import Path

SERVER_NAME = "selectline"
ROOT = ntpath.normpath(os.environ.get("SL_INSTALL_DIR", r"C:\Code\Selectline"))
PY = ntpath.join(ROOT, "venv", "Scripts", "python.exe")
WRAPPER = ntpath.join(ROOT, "selectline_wrapper.py")
SECRETS = ntpath.join(ROOT, "secrets.env")


def mcp_json_path() -> Path:
    return Path(os.environ["APPDATA"]) / "com.beyond" / "plurality" / "mcp.json"


def entry() -> dict:
    return {
        "command": PY,
        "args": [WRAPPER],
        "description": (
            "SelectLine ERP (READ-ONLY): API https://dc01:39104 (SessionId session auth, "
            "ApplicationKey 8=Api) + share \\\\dc01\\selectline$. 68 tools, GET only; the "
            "wrapper refuses every write, tenant switch, sign-out. Data routes 401 until the "
            "plurality user gets an ERP application license (Api-only today). Credentials in "
            f"{SECRETS}. Probe: {PY} {WRAPPER} --selftest"
        ),
    }


def main() -> int:
    check_only = "--check" in sys.argv
    path = mcp_json_path()
    if not path.exists():
        print(f"MISSING {path}")
        return 2
    raw = path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        print("NOTE file has a BOM; it will be stripped")
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except json.JSONDecodeError as exc:
        print(f"UNPARSEABLE {path}: {exc}")
        return 2

    servers = data.setdefault("mcpServers", {})
    before = sorted(servers)
    servers[SERVER_NAME] = entry()
    payload = json.dumps(data, indent=2, ensure_ascii=False).encode("utf-8")

    if check_only:
        print(f"would write {path}")
        print(f"servers before: {before}")
        print(f"servers after:  {sorted(servers)}")
        print(json.dumps(entry(), indent=2, ensure_ascii=False))
        return 0

    path.write_bytes(payload)
    written = path.read_bytes()
    bom = written[:3] == b"\xef\xbb\xbf"
    reload = json.loads(written.decode("utf-8"))
    ok = SERVER_NAME in reload.get("mcpServers", {})
    print(f"wrote {path} ({len(payload)} bytes, bom={bom})")
    print(f"servers: {sorted(reload.get('mcpServers', {}))}")
    print(f"selectline present: {ok}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
