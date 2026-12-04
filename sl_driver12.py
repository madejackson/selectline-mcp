r"""Driver12: bind the RUNNING 32-bit client (AuftragCHSQL.exe) via its WOW6432Node CLSID.

Run with the 32-bit venv: venv/Scripts/python.exe sl_driver12.py
ASCII output only. Read-only.
"""
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []


def sh(cmd):
    r = subprocess.run(cmd, capture_output=True, timeout=45)
    return ((r.stdout or b"") + (r.stderr or b"")).decode("utf-8", "replace")


clsid = "{2D5F94E3-E945-11D3-939F-0080C8FA308C}"
for hive in ("HKLM\\SOFTWARE\\Classes\\CLSID", "HKLM\\SOFTWARE\\Classes\\WOW6432Node\\CLSID"):
    r = sh(["reg", "query", hive + "\\" + clsid + "\\LocalServer32"])
    line = [ln.strip() for ln in r.splitlines() if "REG_SZ" in ln]
    out.append(f"LSP {hive.split(chr(92))[3]}=" + (line[0].split("REG_SZ")[-1].strip()[:70] if line else "none"))

import win32com.client as wc

app = wc.Dispatch("XFakt.App")
for attr in ("LoginReady", "ApplicationReady"):
    try:
        v = getattr(app, attr)
        out.append(f"{attr}={v() if callable(v) else v}")
    except Exception as exc:
        out.append(f"{attr}=err {str(exc)[:30]}")
for attr in ("Mandant", "Benutzer", "SQLServer", "MandantLand"):
    try:
        out.append(f"{attr}={str(getattr(app, attr))[:24]}")
    except Exception as exc:
        out.append(f"{attr}=err {str(exc)[:30]}")
try:
    app.Login("", "")
    out.append("LOGIN=OK")
except Exception as exc:
    out.append("LOGIN=err " + str(getattr(exc, "description", exc))[:40])
for attr in ("Mandant", "Benutzer", "LoginReady"):
    try:
        out.append(f"post.{attr}={str(getattr(app, attr))[:24]}")
    except Exception as exc:
        out.append(f"post.{attr}=err {str(exc)[:30]}")
print("\n".join(out[:14])[:1200])
