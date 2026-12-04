import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

u = os.environ.get("USERNAME", "")
ud = f"{os.environ.get('USERDOMAIN', '')}\\{u}"
app = wc.Dispatch("XFakt.App")
for tag, args in (("T1", (u, "")), ("T2", (ud, "")), ("T3", (u, u))):
    try:
        app.Login(*args)
        print(f"{tag}=ok ready={app.LoginReady()} mandant={str(app.Mandant())[:18]}")
        break
    except Exception as exc:
        print(f"{tag}=err {str(exc)[:40]}")
