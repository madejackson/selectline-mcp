r"""Driver22: read IApp.py from Temp\gen_py (path from the d13 traceback) and print the
exact Login/LoginIntern signatures, then test Login with a non-empty password to tell
"server cannot start" (E_UNEXPECTED) apart from "credential refused" (returns False).

Read-only. Incremental flush. Run: venv/Scripts/python.exe sl_driver22.py
"""
import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def say(s):
    print(str(s)[:190], flush=True)


base = os.path.join(os.environ["LOCALAPPDATA"], "Temp", "gen_py")
found = []
for root, dirs, files in os.walk(base):
    if "IApp.py" in files:
        found.append(os.path.join(root, f"IApp.py"))
say(f"CACHE n={len(found)} " + "; ".join(os.path.basename(os.path.dirname(f))[:30] for f in found[:3])[:120])
if found:
    txt = open(found[0], encoding="utf-8", errors="replace").read()
    want = ("def Login(", "def LoginIntern(", "def LoginReady(", "def LogoutIntern(",
            "def Mandant(", "def Benutzer(", "def SQLServer(", "def SetLogonOk(",
            "def SucheAdresse(", "def SucheAdresseUeberId(", "def EMailKontaktAnlegen(",
            "def KontaktadresseAnlegen(", "def MandantLand(", "def HasLizenz(")
    for ln in txt.splitlines():
        t = ln.strip().replace("defaultNamedNotOptArg", "REQ").replace("defaultNamedOptArg", "OPT")
        if t.startswith(want):
            say(t[:180])

import win32com.client as wc

app = wc.Dispatch("XFakt.App")
for name, args in (("Login_empty", ("SL_MTK", "")), ("Login_pw", ("SL_MTK", "x")),
                   ("Login_mara", ("mara", "x"))):
    try:
        say(f"{name} ret={app.Login(*args)}")
    except Exception as exc:
        say(f"{name} threw code={str(exc)[:60]}")
try:
    app.LoginIntern("")
    say("LoginIntern ret=OK")
except Exception as exc:
    say(f"LoginIntern threw {str(exc)[:70]}")
