"""Dump the XFakt.App COM type surface. No method calls (session may be stale).

Read-only. Run on nb03:  py -3.12 probe_xfakt2.py
"""
import warnings

warnings.filterwarnings("ignore")

import win32com.client as wc

PROGID = "XFakt.App"

app = wc.Dispatch(PROGID)
ole = app._oleobj_
seen = set()


def walk(ti, depth=0):
    attr = ti.GetTypeAttr()
    key = (attr.typekind, attr.funccount, attr.varcount, ti.GetName())
    if key in seen:
        return
    seen.add(key)
    pad = "  " * depth
    print(f"{pad}[{attr.typekind}] {ti.GetName()} funcs={attr.funccount} vars={attr.varcount} impl={attr.impltypecount}")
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
