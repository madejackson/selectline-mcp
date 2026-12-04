import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import glob
import os

import win32com.client as wc

wc.gencache.EnsureDispatch("XFakt.App")
cands = []
for root, dirs, files in os.walk(os.path.join(os.environ["LOCALAPPDATA"], "Python")):
    for f in files:
        if f == "IApp.py":
            cands.append(os.path.join(root, f))
if not cands:
    cands = glob.glob(os.path.join(os.environ["LOCALAPPDATA"], "Python", "**", "IApp.py"), recursive=True)
if not cands:
    print("E no IApp.py", flush=True)
    sys.exit(0)
txt = open(cands[0], encoding="utf-8", errors="replace").read()
want = ("def Login(", "def LoginIntern(", "def LoginReady(", "def Mandant(", "def Benutzer(",
        "def SQLServer(", "def SetLogonOk(", "def SucheAdresse(", "def EMailKontaktAnlegen(",
        "def KontaktadresseAnlegen(", "def MandantLand(")
for ln in txt.splitlines():
    t = ln.strip().replace("defaultNamedNotOptArg", "REQ").replace("defaultNamedOptArg", "OPT")
    if t.startswith(want):
        print(t[:170], flush=True)
