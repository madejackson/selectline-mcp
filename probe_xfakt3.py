"""Dump the XFakt.App COM type surface (attribute names discovered at runtime).

Read-only. Run on nb03:  py -3.12 probe_xfakt3.py
"""
import warnings

warnings.filterwarnings("ignore")

import win32com.client as wc

PROGID = "XFakt.App"

app = wc.Dispatch(PROGID)
ole = app._oleobj_
seen = set()

ti0 = ole.GetTypeInfo(0)
attr0 = ti0.GetTypeAttr()
print("TYPEATTR attrs:", [a for a in dir(attr0) if not a.startswith("__")])
print("TYPEINFO attrs:", [a for a in dir(ti0) if not a.startswith("__")])
fd0 = ti0.GetFuncDesc(0)
print("FUNCDESC attrs:", [a for a in dir(fd0) if not a.startswith("__")])


def pick(obj, names, default=None):
    for n in names:
        if hasattr(obj, n):
            return getattr(obj, n)
    return default


def walk(ti, depth=0):
    attr = ti.GetTypeAttr()
    funcs = pick(attr, ["funccount", "memcount", "typecount"], 0)
    name = ti.GetName()
    kind = pick(attr, ["typekind"], "?")
    key = (kind, funcs, name)
    if key in seen:
        return
    seen.add(key)
    pad = "  " * depth
    print(f"{pad}[{kind}] {name} funcs={funcs}")
    for f in range(funcs):
        fd = ti.GetFuncDesc(f)
        try:
            nm = ti.GetNames(fd.memid)[0]
        except Exception:
            nm = "?"
        invkind = pick(fd, ["invkind"], "?")
        argc = pick(fd, ["argcount"], "?")
        print(f"{pad}    func {nm} memid={fd.memid} invkind={invkind} args={argc}")


for i in range(ole.GetTypeInfoCount()):
    walk(ole.GetTypeInfo(i))
