import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
try:
    print("A loginready=" + str(app.LoginReady()))
except Exception as exc:
    print(f"A loginready_err={str(exc)[:80]}")
try:
    print("B mandant=" + str(app.Mandant())[:36])
except Exception as exc:
    print(f"B mandant_err={str(exc)[:80]}")
try:
    kl = app.KontaktStatusListe()
    print(f"C kl={type(kl).__name__} count={kl.Count}")
except Exception as exc:
    print(f"C kl_err={str(exc)[:80]}")
try:
    a = app.SucheAdresseUeberId(11091)
    print(f"D adr={type(a).__name__ if a else 'None'} id={getattr(a, 'AdressID', None)} name={str(getattr(a, 'Name', ''))[:24]}")
except Exception as exc:
    print(f"D adr_err={str(exc)[:80]}")
