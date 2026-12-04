import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
fl = wc.Dispatch("XFakt.FieldList")
mem = [m for m in dir(fl) if not m.startswith("_")]
print("M " + ",".join(mem[:12])[:130])
try:
    app.Login("SL_MASERA", fl)
    print("A login=OK")
except Exception as exc:
    print(f"A login_err={str(exc)[:120]}")
print("B ready=" + str(app.LoginReady()))
try:
    print("C mandant=" + str(app.Mandant())[:40])
except Exception as exc:
    print(f"C mandant_err={str(exc)[:120]}")
