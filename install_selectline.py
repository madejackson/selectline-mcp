"""One-shot installer for the SelectLine MCP bridge, run ON nb03 with system python.

    python install_selectline.py                 # install + probe + register
    python install_selectline.py --no-register   # skip the mcp.json write
    python install_selectline.py --check         # report only, change nothing

Creates C:\\Code\\Selectline, a venv with mcp<2, secrets.env (user + password),
runs the offline guard suite and the API/share selftest, then registers the
server in the Plurality client's mcp.json. Read-only with respect to the ERP:
it never POSTs anything except the login handshake during the probe.
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(os.environ.get("SL_INSTALL_DIR", r"C:\Code\Selectline"))
PY = ROOT / "venv" / "Scripts" / "python.exe"
USER = os.environ.get("SL_USER", "")
PASSWORD = os.environ.get("SL_PASSWORD", "")
HERE = Path(__file__).resolve().parent


def run(cmd: list[str], cwd: Path | None = None, timeout: int = 300) -> tuple[int, str]:
    p = subprocess.run(cmd, cwd=cwd, capture_output=True, text=True, timeout=timeout)
    out = (p.stdout or "") + (("\n" + p.stderr) if p.stderr else "")
    return p.returncode, out.strip()


def main() -> int:
    check_only = "--check" in sys.argv
    register = "--no-register" not in sys.argv

    print(f"ROOT={ROOT}  python={sys.executable}")
    print(f"files present: {sorted(p.name for p in HERE.iterdir() if p.suffix == '.py')}")

    if check_only:
        print("check only: nothing written")
        return 0

    (ROOT / "ship").mkdir(parents=True, exist_ok=True)

    if not PY.exists():
        rc, out = run([sys.executable, "-m", "venv", str(ROOT / "venv")])
        print(f"venv rc={rc}\n{out[-400:]}")
        rc, out = run([str(PY), "-m", "pip", "install", "-q", "--upgrade", "pip"], timeout=420)
        print(f"pip upgrade rc={rc}")
        rc, out = run([str(PY), "-m", "pip", "install", "-q", "mcp<2"], timeout=420)
        print(f"pip install mcp<2 rc={rc}\n{out[-400:]}")
    else:
        print("venv already present")

    if USER:
        secrets = ROOT / "secrets.env"
        secrets.write_text(f"SL_USER={USER}\nSL_PASSWORD={PASSWORD}\n", encoding="utf-8")
        home = Path(os.environ["USERPROFILE"])
        os.chmod(secrets, 0o600)
        run(["icacls", str(secrets), "/inheritance:r", "/grant:r", f"{os.environ['USERNAME']}:F"], timeout=90)
        print(f"secrets.env written (owner-only, {home})")

    src = HERE / "selectline_wrapper.py"
    if src.exists():
        (ROOT / "selectline_wrapper.py").write_bytes(src.read_bytes())

    rc, out = run([str(PY), str(HERE / "test_guards.py")], cwd=HERE, timeout=120)
    print(f"guard suite rc={rc}\n{out[-700:]}")

    rc, out = run([str(PY), str(ROOT / "selectline_wrapper.py"), "--selftest"], cwd=ROOT, timeout=180)
    print(f"selftest rc={rc}\n{out[-1600:]}")

    if register:
        rc, out = run([str(PY), str(HERE / "register_mcp.py")], cwd=HERE, timeout=90)
        print(f"register rc={rc}\n{out[-600:]}")

    print("DONE")
    return 0


if __name__ == "__main__":
    sys.exit(main())
