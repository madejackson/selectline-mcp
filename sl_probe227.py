import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
try:
    app.LoginIntern()
    print("A loginintern=OK")
except Exception as exc:
    print(f"A loginintern_err={str(exc)[:70]}")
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
