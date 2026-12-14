"""List the full COM surface of SelectLineOutlookAddIn.IntegrationManager.

Read-only: walks ITypeInfo for every implemented interface, plus the cached
gen_py wrapper source. Run on nb03:  py -3.12 probe3.py
"""
import os
import warnings

warnings.filterwarnings("ignore")

import win32com.client
from win32com.client import gencache

PROGID = "SelectLineOutlookAddIn.IntegrationManager"

app = win32com.client.Dispatch(PROGID)
print("Mandant:", app.Mandant())

ole = app._oleobj_
count = ole.GetTypeInfoCount()
print("typeinfo count:", count)
seen = set()


def walk(ti, depth=0):
    name = ti.GetName()
    attr = ti.GetTypeAttr()
    guid = str(attr.guid)
    if guid in seen:
        return
    seen.add(guid)
    pad = "  " * depth
    print(f"{pad}[{attr.typekind}] {name} guid={guid} funcs={attr.funccount} vars={attr.varcount}")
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
            impl = ti.GetImplTypeInfo(i)
        except Exception:
            continue
        walk(impl, depth + 1)


for i in range(count):
    walk(ole.GetTypeInfo(i))

print("\n=== gen_py wrapper sources mentioning the add-in ===")
gen_root = gencache.GetGeneratePath()
print("gen_py root:", gen_root)
hits = 0
for dirpath, _dirs, files in os.walk(gen_root):
    for fn in files:
        if not fn.endswith(".py"):
            continue
        full = os.path.join(dirpath, fn)
        try:
            txt = open(full, encoding="utf-8", errors="ignore").read()
        except OSError:
            continue
        if "SelectLineOutlookAddIn" in txt:
            hits += 1
            print("\n---", full)
            for line in txt.splitlines():
                s = line.strip()
                if s.startswith("def ") or s.startswith("class ") or "_methods_" in s or "_propMap_" in s:
                    print("   ", s[:170])
print("wrapper files:", hits)
