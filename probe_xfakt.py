"""Dump the XFakt.App COM surface: interfaces, methods, properties.

Read-only. Run on nb03:  py -3.12 probe_xfakt.py
"""
import warnings

warnings.filterwarnings("ignore")

import win32com.client as wc

PROGID = "XFakt.App"


def safe(app, name):
    try:
        return getattr(app, name)()
    except Exception as exc:
        return f"ERR {type(exc).__name__}: {str(exc)[:90]}"


app = wc.Dispatch(PROGID)
print("Mandant:", safe(app, "Mandant"), "Benutzer:", safe(app, "Benutzer"))

ole = app._oleobj_
seen = set()


def walk(ti, depth=0):
    attr = ti.GetTypeAttr()
    guid = str(attr.guid)
    if guid in seen:
        return
    seen.add(guid)
    pad = "  " * depth
    print(f"{pad}[{attr.typekind}] {ti.GetName()} guid={guid} funcs={attr.funccount} vars={attr.varcount}")
    for f in range(attr.funccount):
        fd = ti.GetFuncDesc(f)
        try:
            nm = ti.GetNames(fd.memid)[0]
        except Exception:
            nm = "?"
        print(f"{pad}    func {nm} memid={fd.memid} invkind={fd.invkind} args={fd.argcount}")
    for v in range(attr.varcount):
        vd = ti.GetVarDesc(v)
        try:
            nm = ti.GetNames(vd.memid)[0]
        except Exception:
            nm = "?"
        print(f"{pad}    var  {nm} memid={vd.memid}")
    for i in range(attr.impltypecount):
        try:
            walk(ti.GetImplTypeInfo(i), depth + 1)
        except Exception:
            pass


for i in range(ole.GetTypeInfoCount()):
    walk(ole.GetTypeInfo(i))
