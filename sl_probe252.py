r"""Find SelectLine licence/Freischaltcode in SQL (masked) + licence DLL strings."""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

PAT = re.compile(rb"[\x20-\x7e]{4,64}")
out = []
con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%LIZEN%' OR name LIKE '%LICEN%' "
            "OR name LIKE '%FREISCHALT%' OR name LIKE '%SCHLUESSEL%' OR name LIKE '%MANDANT%'")
tabs = [r[0] for r in cur.fetchall()]
out.append(f"TABS={len(tabs)} " + ",".join(tabs[:6])[:90])
for t in tabs[:3]:
    cur.execute(f"SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.{t}') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    out.append(f"C {t} " + ",".join(cols[:6])[:80])
    keyc = next((c for c in cols if re.search(r"schlu|code|key|lizenz", c, re.I)), None)
    if keyc:
        cur.execute(f"SELECT TOP 2 {keyc} FROM dbo.{t}")
        for r in cur.fetchall():
            v = str(r[0] or "")
            out.append(f"K {t}.{keyc}={v[:4]}..len{len(v)}")
con.close()

DLL = r"C:\Program Files (x86)\SelectLineSQL\SelectLine.Lizenz.Client.dll"
if os.path.exists(DLL):
    data = open(DLL, "rb").read()
    needles = [m.group().decode("ascii", "replace") for m in PAT.finditer(data)
               if re.search(r"Freischalt|Schluessel|Login|Lizenz", m.group())]
    uniq = sorted(set(needles))
    out.append(f"DLL n={len(uniq)} " + "; ".join(uniq[:4])[:110])
print("\n".join(out[:10]))
