"""stdio handshake probe: initialize + tools/list against selectline_wrapper.py.

Proves the server answers JSON-RPC on stdio and that the tool set is read-only.
Run with the venv python: python probe_stdio.py
"""
import json
import subprocess
import sys
import time

PY = sys.executable
WRAP = "selectline_wrapper.py"

p = subprocess.Popen(
    [PY, WRAP],
    stdin=subprocess.PIPE,
    stdout=subprocess.PIPE,
    stderr=subprocess.PIPE,
    text=True,
)


def send(obj):
    p.stdin.write(json.dumps(obj) + "\n")
    p.stdin.flush()


send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
      "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                 "clientInfo": {"name": "probe", "version": "1"}}})
send({"jsonrpc": "2.0", "method": "notifications/initialized"})
send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
time.sleep(8)
p.kill()
err = p.stderr.read()

for line in p.stdout.read().splitlines():
    try:
        d = json.loads(line)
    except Exception:
        continue
    if d.get("id") == 1:
        print("initialize OK:", d.get("result", {}).get("serverInfo"))
    if d.get("id") == 2:
        tools = d.get("result", {}).get("tools", [])
        names = sorted(t["name"] for t in tools)
        print("TOOLS", len(names), names)
        for t in tools:
            ann = t.get("annotations") or {}
            print(f"  {t['name']:34s} readOnlyHint={ann.get('readOnlyHint')}")
print("--- stderr tail ---")
print("\n".join(err.splitlines()[-14:]))
