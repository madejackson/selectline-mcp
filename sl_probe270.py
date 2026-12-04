r"""Validate selectline_com.py as an MCP stdio server: initialize + tools/list.

Launches `py -3.12 selectline_com.py`, speaks JSON-RPC over stdio, prints tool names.
Read-only: no SelectLine calls are made.
"""
import json
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
PY = r"C:\Users\mara\AppData\Local\Programs\Python\Python312\python.exe"
p = subprocess.Popen([PY, r"C:\Code\Selectline\selectline_com.py"], cwd=r"C:\Code\Selectline",
                     stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                     text=True, encoding="utf-8", bufsize=1)


def send(obj):
    p.stdin.write(json.dumps(obj) + "\n")
    p.stdin.flush()


send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
      "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                 "clientInfo": {"name": "probe", "version": "1"}}})
line = p.stdout.readline()
print("INIT " + line[:150].strip())
send({"jsonrpc": "2.0", "method": "notifications/initialized"})
send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
line = p.stdout.readline()
try:
    names = [t["name"] for t in json.loads(line)["result"]["tools"]]
    print("TOOLS n=" + str(len(names)) + " " + ",".join(names))
except Exception as exc:
    print("TOOLS err=" + str(exc)[:60] + " raw=" + line[:120])
p.kill()
err = (p.stderr.read() or "")[:200]
print("STDERR " + err.replace("\r", " ").replace("\n", " ")[:180])
