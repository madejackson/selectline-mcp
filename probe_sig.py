"""Signature (parameter names) of the tenant-related XFakt.App methods.

Read-only. Run on nb03:  py -3.12 probe_sig.py
"""
import warnings

warnings.filterwarnings("ignore")

import win32com.client as wc

PROGID = "XFakt.App"
WANTED = ["GetMandant", "Mandant", "Login", "LoginIntern", "LogoutIntern",
          "LoginReady", "ApplicationReady", "SetLogonOk", "GetMandField",
          "MandantLand", "SQLServer", "ComFreischaltcodeAnmelden"]

app = wc.Dispatch(PROGID)
ti = app._oleobj_.GetTypeInfo(0)
attr = ti.GetTypeAttr()

for f in range(attr.cFuncs):
    fd = ti.GetFuncDesc(f)
    try:
        all_names = ti.GetNames(fd.memid)
    except Exception:
        continue
    if not all_names:
        continue
    nm = all_names[0]
    if nm in WANTED:
        params = all_names[1:]
        ret = "?"
        try:
            ret = fd.rettype
        except Exception:
            pass
        print(f"{nm} memid={fd.memid} invkind={fd.invkind} params={list(params)} ret={ret}")
