import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

for progid in ("XFakt.App", "XFakt.Application"):
    try:
        app = wc.GetActiveObject(progid)
        print(f"ROT {progid}: OK type={type(app).__name__}")
        print("MEMBERS " + ",".join(sorted(dir(app))[:60]))
        break
    except Exception as exc:
        print(f"ROT {progid}: FAIL {type(exc).__name__} {str(exc)[:120]}")
try:
    app = wc.Dispatch("XFakt.App")
    print(f"DISPATCH XFakt.App: OK type={type(app).__name__}")
except Exception as exc:
    print(f"DISPATCH XFakt.App: FAIL {type(exc).__name__} {str(exc)[:120]}")
