r"""Set up the 64-bit interpreter for selectline_com.py and register it in the client MCP config.

- installs pywin32 into the 64-bit Python 3.12 (the venv is 32-bit: XFakt.App's
  real LocalServer32 is C:\Program Files\SelectLine\SelectLineClient.exe, 64-bit)
- adds/updates mcpServers["selectline-com"] in %APPDATA%\com.beyond\plurality\mcp.json
  to run `py -3.12 selectline_com.py` from C:\Code\Selectline
Writes JSON as UTF-8 without BOM. Idempotent.
"""
import json
import os
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
PY = r"C:\Users\mara\AppData\Local\Programs\Python\Python312\python.exe"
SRC = r"C:\Code\Selectline\selectline_com.py"
CFG = os.path.join(os.environ["APPDATA"], "com.beyond", "plurality", "mcp.json")

r = subprocess.run([PY, "-c", "import struct,sys;print(struct.calcsize('P')*8, sys.version.split()[0])"],
                   capture_output=True, timeout=60)
print("PY " + (r.stdout or b"").decode("utf-8", "replace").strip()[:60])

r = subprocess.run([PY, "-m", "pip", "install", "-q", "pywin32", "mcp"], capture_output=True, timeout=400)
print("PIP rc=" + str(r.returncode) + " " + (r.stderr or b"").decode("utf-8", "replace")[-140:]
      .replace("\r", " ").replace("\n", " "))

r = subprocess.run([PY, "-c", "import selectline_com;print('IMPORT_OK')"],
                   capture_output=True, cwd=r"C:\Code\Selectline", timeout=120)
print("IMP " + (r.stdout or b"").decode("utf-8", "replace").strip()[:60] + "|"
      + (r.stderr or b"").decode("utf-8", "replace")[-90:].replace("\r", " ").replace("\n", " "))

with open(CFG, encoding="utf-8-sig") as fh:
    cfg = json.load(fh)
servers = cfg.setdefault("mcpServers", {})
servers["selectline-com"] = {"command": PY, "args": [SRC], "cwd": r"C:\Code\Selectline"}
with open(CFG, "w", encoding="utf-8") as fh:
    json.dump(cfg, fh, indent=2)
print("CFG servers=" + ",".join(sorted(servers)))
