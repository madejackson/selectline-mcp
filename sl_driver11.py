r"""Driver11: real ADRESS columns; how the add-in obtains the App object; address lookup.

Run: py -3.12 sl_driver11.py   (ASCII output only)
"""
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
out = []

import pyodbc

con = pyodbc.connect(DRV + "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.ADRESS') ORDER BY c.column_id")
cols = [r[0] for r in cur.fetchall()]
out.append(f"ADRESS n={len(cols)} " + ",".join(cols[:26])[:220])
mail = [c for c in cols if re.search(r"MAIL", c, re.I)]
name = [c for c in cols if re.search(r"^NAME", c, re.I)]
bk = [c for c in cols if re.search(r"BK|KUNDENNUMMER|ADRESSNUMMER", c, re.I)]
out.append(f"KEYS mail={mail[:3]} name={name[:3]} bk={bk[:3]}")
if mail and name:
    q = "SELECT TOP 6 ADRESS_ID, " + name[0] + ", " + mail[0] + " FROM dbo.ADRESS WHERE " + mail[0] + " LIKE '%sauter-bc%'"
    try:
        cur.execute(q)
        for r in cur.fetchall():
            out.append(f"ADR id={r[0]} name={str(r[1])[:26]} mail={str(r[2])[:32]}")
    except Exception as exc:
        out.append("ADR err=" + str(exc)[:70])
con.close()

# how the add-in gets its App object
il = ""
for f in ("il_intern.txt", "il_main.txt", "il2.txt"):
    if os.path.exists(f):
        il = open(f, encoding="utf-8", errors="replace").read()
        break
if il:
    for tok in ("CreateInstance", "XFakt", "Activator", "AppObject", "CreateApp", "GetApp", "OleApp"):
        n = il.count(tok)
        if n:
            i = il.find(tok)
            out.append(f"IL {tok}={n} ctx=" + re.sub(r"\s+", " ", il[max(0, i - 130):i + 50])[:130])
else:
    out.append("IL no dump")
print("\n".join(out[:16])[:1500])
