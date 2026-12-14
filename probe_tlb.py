"""Dump the Outlook-Add-In COM type library: interfaces, methods, properties.

Read-only introspection of the registered COM server (no CRM writes).
Run on nb03:  py -3.12 probe_tlb.py
"""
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


def tlb_path():
    clsid = win32api.RegQueryValue(HKCR, f"{PROGID}\\CLSID")
    ver = win32api.RegQueryValue(HKCR, f"CLSID\\{clsid}\\Version") or ""
    path = None
    if ver:
        try:
            path = win32api.RegQueryValue(HKCR, f"CLSID\\{clsid}\\{ver}")
        except OSError:
            path = None
    if not path:
        try:
            path = win32api.RegQueryValue(HKCR, f"CLSID\\{clsid}\\InprocServer32")
        except OSError:
            path = None
    return clsid, ver, path


def dump():
    clsid, ver, path = tlb_path()
    print("CLSID:", clsid, "version:", ver, "tlb:", path)
    app = win32com.client.Dispatch(PROGID)
    print("Mandant:", app.Mandant())
    if not path:
        print("no type library path found")
        return
    try:
        tlib = pythoncom.LoadTypeLib(path)
    except Exception as exc:
        print("LoadTypeLib failed:", repr(exc)[:200])
        return
    print("library:", tlib.GetName(), "types:", tlib.GetTypeCount())
    for i in range(tlib.GetTypeCount()):
        ti = tlib.GetTypeInfo(i)
        try:
            name = ti.GetName()
        except Exception:
            name = "?"
        try:
            kind = ti.GetTypeKind()
        except Exception:
            kind = "?"
        print(f"\n[{i}] {name} kind={kind}")
        try:
            funcs = ti.GetFuncCount()
        except Exception:
            funcs = 0
        for f in range(funcs):
            fd = ti.GetFuncDesc(f)
            try:
                fname = ti.GetNames(fd.memid)[0]
            except Exception:
                fname = "?"
            print(f"    func {fname} memid={fd.memid} invkind={fd.invkind} args={fd.argcount}")
        try:
            vars_ = ti.GetVarCount()
        except Exception:
            vars_ = 0
        for x in range(vars_):
            vd = ti.GetVarDesc(x)
            try:
                vname = ti.GetNames(vd.memid)[0]
            except Exception:
                vname = "?"
            print(f"    var  {vname} memid={vd.memid}")


info = None
try:
    info = gencache.GetGeneratedInfo(PROGID)
except Exception as exc:
    print("GetGeneratedInfo:", repr(exc)[:120])
if info:
    module, CLSID, itfs = info
    print("generated module:", module, "CLSID:", CLSID, "interfaces:", itfs)
    mod = sys.modules.get(module)
    if mod is None:
        try:
            mod = __import__(module)
        except Exception as exc:
            print("module import failed:", repr(exc)[:200])
            mod = None
    if mod:
        for cname in dir(mod):
            if cname.startswith("_"):
                continue
            attr = getattr(mod, cname)
            ms = getattr(attr, "_methods_", None)
            pm = getattr(attr, "_propMap_", None)
            if ms or pm:
                print(f"\n--- {cname} ---")
                if ms:
                    print("  methods:", [m[0] for m in ms])
                if pm:
                    print("  propMap:", dict(pm))
print()
dump()
