"""End-to-end MCP stdio probe: initialize, tools/list, tools/call. READ-ONLY.

Calls the wrapper over stdio exactly as the Plurality client does, then invokes
read tools and prints the results. Run with the venv python:

    python sl_mcp_call_probe.py
"""
from __future__ import annotations

import json
import subprocess
import sys
import time

WRAP = sys.argv[1] if len(sys.argv) > 1 else "selectline_wrapper.py"
PY = sys.executable

p = subprocess.Popen([PY, WRAP], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                     stderr=subprocess.PIPE, text=True)


def send(obj: dict) -> None:
    p.stdin.write(json.dumps(obj) + "\n")
    p.stdin.flush()


send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
      "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                 "clientInfo": {"name": "probe", "version": "1"}}})
send({"jsonrpc": "2.0", "method": "notifications/initialized"})
send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
send({"jsonrpc": "2.0", "id": 3, "method": "tools/call",
      "params": {"name": "selectline_session", "arguments": {}}})
send({"jsonrpc": "2.0", "id": 4, "method": "tools/call",
      "params": {"name": "selectline_api_get",
                 "arguments": {"path": "/api/Accounting/Accounts"}}})
send({"jsonrpc": "2.0", "id": 5, "method": "tools/call",
      "params": {"name": "selectline_share_list", "arguments": {"path": "SL", "limit": 8}}})
send({"jsonrpc": "2.0", "id": 6, "method": "tools/call",
      "params": {"name": "selectline_api_get",
                 "arguments": {"path": "/api/SessionManagement/SignOut"}}})
time.sleep(25)
p.kill()
err = p.stderr.read()

for line in p.stdout.read().splitlines():
    try:
        d = json.loads(line)
    except Exception:
        continue
    rid = d.get("id")
    if rid == 1:
        print("initialize:", d.get("result", {}).get("serverInfo"))
    if rid == 2:
        tools = d.get("result", {}).get("tools", [])
        ro = sum(1 for t in tools if (t.get("annotations") or {}).get("readOnlyHint"))
        print(f"tools/list: {len(tools)} tools, {ro} readOnlyHint, {[t['name'] for t in tools][:12]}")
    if rid in (3, 4, 5, 6):
        res = d.get("result", {})
        text = ""
        for c in res.get("content", [])[:1]:
            text = c.get("text", "")
        print(f"tools/call id={rid}: isError={res.get('isError')} :: {text[:420]}")
print("--- stderr tail ---")
print("\n".join(err.splitlines()[-8:]))
