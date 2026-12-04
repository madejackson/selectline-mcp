import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
try:
    app.Login()
    print("A login=OK")
except Exception as exc:
    print(f"A login_err={str(exc)[:110]}")
print("B ready=" + str(app.LoginReady()))
try:
    print("C mandant=" + str(app.Mandant())[:36])
except Exception as exc:
    print(f"C mandant_err={str(exc)[:110]}")
try:
    kl = app.KontaktStatusListe()
    print(f"D kl={type(kl).__name__} count={kl.Count}")
except Exception as exc:
    print(f"D kl_err={str(exc)[:110]}")
