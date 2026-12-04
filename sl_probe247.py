r"""Probe Windows-integrated auth: config keys, full login attempts, user tables."""
import configparser
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
SL = r"C:\Program Files (x86)\SelectLineSQL"
out = []

p = os.path.join(SL, "SelectLine.ini")
try:
    raw = open(p, encoding="utf-8", errors="replace").read()
    out.append(f"INI bytes={len(raw)}")
    cp = configparser.ConfigParser()
    cp.read(p, encoding="utf-8", errors="replace")
    for sec in cp.sections():
        keys = list(cp[sec].keys())
        out.append(f"SEC {sec} " + ",".join(keys[:6])[:70])
        for k in keys:
            v = cp[sec][k]
            if re.search(r"schlu|licen|key|passw|code", k, re.I):
                out.append(f"MASK {sec}.{k}={v[:3]}..len{len(v)}")
except Exception as exc:
    out.append(f"INI err={str(exc)[:50]}")

import win32com.client as wc

u = os.environ.get("USERNAME", "")
ud = f"{os.environ.get('USERDOMAIN', '')}\\{u}"
app = wc.Dispatch("XFakt.App")
for tag, args in (("L1", (u, "")), ("L2", (ud, "")), ("L3", (u, u)), ("L4", (u.lower(), u.lower()))):
    try:
        app.Login(*args)
        out.append(f"{tag}=OK ready={app.LoginReady()} mandant={str(app.Mandant())[:16]}")
        break
    except Exception as exc:
        out.append(f"{tag}=err {str(exc)[:44]}")
out.append(f"USER={u[:12]} DOMAIN={os.environ.get('USERDOMAIN', '')[:12]}")

try:
    import pyodbc

    con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                         "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
    cur = con.cursor()
    cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%BENUTZER%' OR name LIKE '%RECHT%' OR name LIKE '%GRUPPE%'")
    out.append("TABS=" + ",".join(str(r[0])[:16] for r in cur.fetchall())[:90])
    con.close()
except Exception as exc:
    out.append(f"TABS err={str(exc)[:50]}")

print("\n".join(out))
