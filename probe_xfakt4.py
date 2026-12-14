"""Dump the XFakt.App COM type surface (pywin32 attribute names: cFuncs, GetNames).

Read-only. Run on nb03:  py -3.12 probe_xfakt4.py
"""
import warnings

warnings.filterwarnings("ignore")

import win32com.client as wc

PROGID = "XFakt.App"

app = wc.Dispatch(PROGID)
ole = app._oleobj_
seen = set()


def names(ti, memid):
    try:
        return ti.GetNames(memid)[0]
    except Exception:
        return "?"


def walk(ti, depth=0):
    attr = ti.GetTypeAttr()
    kind = attr.typekind
    key = (kind, str(attr.iid))
    if key in seen:
        return
    seen.add(key)
    pad = "  " * depth
    print(f"{pad}[{kind}] iid={attr.iid} funcs={attr.cFuncs} vars={attr.cVars} impl={attr.cImplTypes}")
    for f in range(attr.cFuncs):
        fd = ti.GetFuncDesc(f)
        args = len(getattr(fd, "args", []) or [])
        print(f"{pad}    func {names(ti, fd.memid)} memid={fd.memid} invkind={fd.invkind} params={args}")
    for v in range(attr.cVars):
        vd = ti.GetVarDesc(v)
        print(f"{pad}    var  {names(ti, vd.memid)} memid={vd.memid}")
    for i in range(attr.cImplTypes):
        try:
            ref = ti.GetRefTypeOfImplType(i)
            impl = ti.GetRefTypeInfo(ref)
        except Exception:
            continue
        walk(impl, depth + 1)


for i in range(ole.GetTypeInfoCount()):
    walk(ole.GetTypeInfo(i))
