"""Find every method/property the SelectLine Outlook add-in COM surface exposes.

Read-only: registry + cached wrapper source + type library. Run on nb03:
  py -3.12 probe2.py
"""
import os
import sys
import warnings

warnings.filterwarnings("ignore")

import pythoncom
import win32api
import win32com.client
import win32con
from win32com.client import gencache

PROGID = "SelectLineOutlookAddIn.IntegrationManager"
HKCR = win32con.HKEY_CLASSES_ROOT

def reg(value):
    try:
        return win32api.RegQueryValue(HKCR, value)
    except OSError:
        return None

clsid = reg(f"{PROGID}\\CLSID")
ver = reg(f"CLSID\\{clsid}\\Version")
print("CLSID", clsid, "ver", ver)
for key in (f"CLSID\\{clsid}\\{ver}", f"CLSID\\{clsid}\\InprocServer32"):
    print(" ", key, "->", reg(key))

# 1. Cached gen_py wrapper for this ProgID.
gen_root = gencache.GetGeneratePath()
print("gen_py root:", gen_root)
for dirpath, _dirs, files in os.walk(gen_root):
    for fn in files:
        if fn.endswith(".py"):
            full = os.path.join(dirpath, fn)
            try:
                txt = open(full, encoding="utf-8", errors="ignore").read()
            except OSError:
                continue
            if PROGID.lower() in txt.lower() or clsid.lower() in txt.lower():
                print("\n=== wrapper file", full, "===")
                for line in txt.splitlines():
                    s = line.strip()
                    if s.startswith("def ") or "_methods_" in s or "_propMap_" in s or "class " in s:
                        print("   ", s[:160])

# 2. Enumerate registered type libraries for the module.
app = win32com.client.Dispatch(PROGID)
print("\nMandant:", app.Mandant())
ole = app._oleobj_
print("typeinfo:", ole.GetTypeInfoCount())
for i in range(ole.GetTypeInfoCount()):
    ti = ole.GetTypeInfo(i)
    print("  typeinfo", i, ti.GetName())
    attr = ti.GetTypeAttr()
    print("   kind", attr.typekind, "funcs", attr.funccount, "vars", attr.varcount)
    for f in range(attr.funccount):
        fd = ti.GetFuncDesc(f)
        try:
            nm = ti.GetNames(fd.memid)[0]
        except Exception:
            nm = "?"
        print(f"    func {nm} memid={fd.memid} invkind={fd.invkind} args={fd.argcount}")
    for v in range(attr.varcount):
        vd = ti.GetVarDesc(v)
        try:
            nm = ti.GetNames(vd.memid)[0]
        except Exception:
            nm = "?"
        print(f"    var  {nm} memid={vd.memid}")

# 3. Registered type libraries pointing at the add-in DLL.
import win32com.client.pywin32com as pw
key = f"SOFTWARE\\Classes\\Typelib\\{clsid}"
try:
    k = win32api.OpenKey(HKCR, key, 0)
    i = 0
    while True:
        try:
            name, val, _t = win32api.EnumValue(k, i)
            print("typelib", name, "->", val)
            i += 1
        except OSError:
            break
except OSError as exc:
    print("typelib key:", repr(exc)[:120])
