import json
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
    print("login_sig=" + str(wc.gencache.EnsureDispatch("XFakt.App").Login.__doc__[:110]))
except Exception as exc:
    print("login_sig=ERR")

for name in ("CreateOleAdress", "KontaktStatusListe"):
    try:
        getattr(app, name)()
        print(f"{name}=OK")
    except Exception as exc:
        msg = str(exc).replace("\n", " ")
        print(f"{name}=ERR {msg[:120]}")

try:
    app.Login(secrets.get("SL_USER", ""), secrets.get("SL_PASSWORD", ""))
    print("login=OK")
    adr = app.CreateOleAdress()
    print(f"after_login_CreateOleAdress={type(adr).__name__}")
except Exception as exc:
    print(f"login=ERR {str(exc).replace(chr(10), ' ')[:120]}")
