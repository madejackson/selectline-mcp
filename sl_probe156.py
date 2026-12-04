import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")


def get(name):
    try:
        return f"{name}={getattr(app, name)!r}"
    except Exception as exc:
        return f"{name}=ERR {type(exc).__name__}:{str(exc)[:50]}"


out = [get("LoginReady"), get("Mandant"), get("MandantLand")]
try:
    out.append(f"GetMandant()={app.GetMandant()!r}")
except Exception as exc:
    out.append(f"GetMandant=ERR {type(exc).__name__}:{str(exc)[:50]}")
procs = subprocess.run(["tasklist", "/FI", "IMAGENAME eq AuftragCHSQL.exe"],
                       capture_output=True, text=True).stdout.count("AuftragCHSQL")
out.append(f"procs={procs}")
print(" ".join(out)[:280])
