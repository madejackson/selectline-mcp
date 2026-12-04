import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

secrets = {}
for line in open(os.path.expanduser("secrets.env"), encoding="utf-8"):
    if "=" in line:
        k, v = line.split("=", 1)
        secrets[k.strip()] = v.strip()

app = wc.Dispatch("XFakt.App")
try:
    app.Login(secrets["SL_USER"], secrets["SL_PASSWORD"])
    print("A login=OK")
except Exception as exc:
    print(f"A login_err={str(exc)[:70]}")
try:
    print("B ready=" + str(app.LoginReady()))
    print("C mandant=" + str(app.Mandant())[:30])
except Exception as exc:
    print(f"C state_err={str(exc)[:70]}")
try:
    kl = app.KontaktStatusListe()
    print(f"D kl={type(kl).__name__} count={kl.Count}")
except Exception as exc:
    print(f"D kl_err={str(exc)[:70]}")
