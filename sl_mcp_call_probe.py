"""End-to-end MCP stdio probe: initialize, tools/list, tools/call. READ-ONLY.

Reads stdout line-by-line as replies arrive (killing the child drops buffered
output, which hid the tool results last time).

    python sl_mcp_call_probe.py [wrapper.py]
"""
from __future__ import annotations

import json
import subprocess
import sys
import threading
import time

WRAP = sys.argv[1] if len(sys.argv) > 1 else "selectline_wrapper.py"
PY = sys.executable

p = subprocess.Popen([PY, WRAP], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                     stderr=subprocess.PIPE, text=True, encoding="utf-8")

lines: list[str] = []


def reader() -> None:
    for line in p.stdout:
        lines.append(line)


threading.Thread(target=reader, daemon=True).start()


def send(obj: dict) -> None:
    p.stdin.write(json.dumps(obj) + "\n")
    p.stdin.flush()


send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
      "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                 "clientInfo": {"name": "probe", "version": "1"}}})
send({"jsonrpc": "2.0", "method": "notifications/initialized"})
send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
for rid, name, args in (
    (3, "selectline_session", {}),
    (4, "selectline_api_get", {"path": "/api/Accounting/Accounts"}),
    (5, "selectline_share_list", {"path": "SL", "limit": 6}),
    (6, "selectline_api_get", {"path": "/api/SessionManagement/SignOut"}),
):
    send({"jsonrpc": "2.0", "id": rid, "method": "tools/call",
          "params": {"name": name, "arguments": args}})

time.sleep(30)
p.kill()

for line in lines:
    try:
        d = json.loads(line)
    except Exception:
        continue
    rid = d.get("id")
    if rid == 1:
        print("initialize:", d.get("result", {}).get("serverInfo"))
    elif rid == 2:
        tools = d.get("result", {}).get("tools", [])
        ro = sum(1 for t in tools if (t.get("annotations") or {}).get("readOnlyHint"))
        print(f"tools/list: {len(tools)} tools, {ro} readOnlyHint, first {[t['name'] for t in tools][:10]}")
    elif rid is not None:
        res = d.get("result", {})
        text = "".join(c.get("text", "") for c in res.get("content", [])[:1])
        print(f"call id={rid}: isError={res.get('isError')} :: {text[:300]}")

print("--- stderr tail ---")
print("\n".join(p.stderr.read().splitlines()[-6:]))
