"""Probe how to get one XFakt.App instance per tenant on nb03.

Read-only w.r.t. SelectLine: it lists running SelectLine processes, activates
XFakt.App and reports its Mandant/Benutzer, and looks for a tenant command-line
switch in the client binaries so a second instance can be started for the other
tenant. Nothing is written to the database.

  python probe_multi.py            # processes + live Mandant + binary switches
  python probe_multi.py --launch TK   # start a client for TK, then probe
"""
import os
import re
import subprocess
import sys
import time

import win32com.client as wc

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

INSTALL_DIRS = [r"C:\Program Files (x86)\SelectLine", r"C:\Program Files\SelectLine"]
CLIENT_EXES = ("SelectLineClient.exe", "AuftragCHSQL.exe", "AuftragDACHSQL.exe",
               "AuftragsCHSQL.exe")


def _safe(app, name):
    try:
        return getattr(app, name)()
    except Exception:
        return None


def processes() -> list:
    out = []
    try:
        import psutil
        for p in psutil.process_iter(["pid", "name", "exe", "cmdline"]):
            n = (p.info["name"] or "").lower()
            if "selectline" in n or "auftrag" in n or "xfakt" in n:
                out.append((p.info["pid"], p.info["name"], p.info["exe"],
                            " ".join(p.info["cmdline"] or [])))
    except Exception as e:
        print("psutil unavailable:", str(e)[:120])
    return out


def live_apps(n: int = 3):
    res = []
    for i in range(n):
        try:
            app = wc.Dispatch("XFakt.App")
        except Exception as e:
            res.append(("Dispatch fehlgeschlagen", str(e)[:160]))
            continue
        ready = False
        for _ in range(12):
            if _safe(app, "ApplicationReady"):
                ready = True
                break
            time.sleep(1.5)
        res.append((("Mandant=%s Benutzer=%s ready=%s" %
                     (_safe(app, "Mandant"), _safe(app, "Benutzer"), ready)), ""))
    return res


def switches() -> list:
    """Command-line switches mentioning Mandant/Tenant in the client binaries."""
    found = []
    pat = re.compile(rb"[/-]{1,2}[A-Za-z]*([Mm]andant|[Tt]enant)[A-Za-z=]*")
    for base in INSTALL_DIRS:
        if not os.path.isdir(base):
            continue
        for root, _dirs, files in os.walk(base):
            for f in files:
                if f.lower() not in [e.lower() for e in CLIENT_EXES]:
                    continue
                path = os.path.join(root, f)
                try:
                    data = open(path, "rb").read()
                except Exception:
                    continue
                hits = sorted({m.group(0).decode("latin-1", "replace")
                               for m in pat.finditer(data)})[:12]
                if hits:
                    found.append((path, hits))
    return found


def tenant_config_files() -> list:
    out = []
    for p in (os.path.expandvars(r"%APPDATA%\SelectLine\sl-einstellungen.xml"),
              os.path.expandvars(r"%LOCALAPPDATA%\SelectLine")):
        out.append((p, "EXISTS" if os.path.exists(p) else "missing"))
    return out


def launch(want: str) -> str:
    for base in INSTALL_DIRS:
        exe = os.path.join(base, "SelectLineClient.exe")
        if os.path.isfile(exe):
            try:
                subprocess.Popen([exe])
                return "started %s (tenant %s chosen in the login dialog)" % (exe, want)
            except Exception as e:
                return "start failed: %s" % str(e)[:160]
    return "SelectLineClient.exe not found in %s" % INSTALL_DIRS


if __name__ == "__main__":
    if "--launch" in sys.argv:
        want = sys.argv[sys.argv.index("--launch") + 1]
        print(launch(want))
    print("-- SelectLine processes")
    for pid, name, exe, cmd in processes():
        print("  pid=%s %s | %s | %s" % (pid, name, (exe or "")[:70], cmd[:80]))
    print("-- live XFakt.App activations")
    for line, err in live_apps(2):
        print("  %s %s" % (line, err))
    print("-- tenant switches in binaries")
    hits = switches()
    if not hits:
        print("  none found (tenant is chosen in the login dialog)")
    for path, found in hits:
        print("  %s -> %s" % (path[:70], found))
    print("-- tenant config files")
    for p, state in tenant_config_files():
        print("  %s %s" % (state, p))
