r"""64-bit Python: spawn the real SelectLine client via COM and try Windows-integrated login."""
import os
import struct
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
print(f"B bits={struct.calcsize('P') * 8} py={sys.version.split()[0]} exe={sys.executable[:60]}")
try:
    import win32com.client as wc

    app = wc.Dispatch("XFakt.App")
    print("D dispatch=OK")
    for tag, args in (("L1", (os.environ.get("USERNAME", ""), "")),
                      ("L2", (os.environ.get("USERNAME", "").lower(), ""))):
        try:
            app.Login(*args)
            print(f"{tag}=OK ready={app.LoginReady()} benutzer={app.Benutzer} mandant={app.Mandant}")
            break
        except Exception as exc:
            d = str(getattr(exc, "description", exc))
            print(f"{tag}=err {d[:70]}")
    try:
        print(f"S server={app.SQLServer} ready={app.LoginReady()}")
    except Exception as exc:
        print(f"S err={str(getattr(exc, 'description', exc))[:60]}")
except Exception as exc:
    print(f"D err={type(exc).__name__} {str(exc)[:70]}")
