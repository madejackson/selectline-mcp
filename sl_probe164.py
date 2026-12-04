import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
print(f"mandant={app.Mandant!r} ready={app.LoginReady}")
try:
    kl = app.KontaktStatusListe()
    mem = [m for m in dir(kl) if not m.startswith("_")]
    print(f"kl={type(kl).__name__} n={len(mem)} first={','.join(mem[:14])[:70]}")
except Exception as exc:
    print(f"kl=FAIL {type(exc).__name__}:{str(exc)[:60]}")
try:
    adr = app.CreateOleAdress()
    mem = [m for m in dir(adr) if not m.startswith("_")]
    print(f"adr={type(adr).__name__} n={len(mem)} first={','.join(mem[:14])[:70]}")
except Exception as exc:
    print(f"adr=FAIL {type(exc).__name__}:{str(exc)[:60]}")
