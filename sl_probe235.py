import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
try:
    import selectline_com as c
    print("A import=OK tools=" + ",".join(n for n in dir(c) if n.startswith("sl_com")))
except Exception as exc:
    print(f"A import_err={type(exc).__name__} {str(exc)[:70]}")
try:
    import win32com.client as wc

    app = wc.Dispatch("XFakt.App")
    print(f"B dispatch=OK ready={app.LoginReady()}")
except Exception as exc:
    print(f"B dispatch_err={str(exc)[:70]}")
