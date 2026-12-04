r"""Dump distinct Login-related IL call tokens + enclosing method; SL_Daten user tables."""
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
txt = open("il_intern.txt", encoding="utf-8", errors="replace").read()
if txt:
    lines = txt.splitlines()
    tok = re.compile(r"::\s*(\w*Login\w*)\s*\(")
    sig = re.compile(r"\.method.*name::(\S+)")
    cur, name_at, hits = "?", {}, []
    for i, ln in enumerate(lines):
        m = sig.search(ln)
        if m:
            cur = m.group(1)
        name_at[i] = cur
        if tok.search(ln):
            hits.append(i)
    print(f"N login_tokens={len(hits)}")
    seen = set()
    for i in hits[:5]:
        meth = tok.search(lines[i]).group(1)
        key = (meth, name_at[i])
        if key in seen:
            continue
        seen.add(key)
        seg = lines[max(0, i - 12):i + 1]
        strs = [x.group(1) for s in seg for x in re.finditer(r'ldstr\s+"([^"]*)"', s)]
        print(f"A {meth[:22]} in {name_at[i][:24]} ldstr={strs[:4]}")
else:
    print("N no il file")

import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_Daten;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%BENUTZER%' OR name LIKE '%USER%' "
            "OR name LIKE '%MANDANT%' OR name LIKE '%LIZEN%'")
tabs = [r[0] for r in cur.fetchall()]
print(f"T SL_Daten n={len(tabs)} " + ",".join(tabs[:8])[:90])
for t in tabs[:2]:
    cur.execute(f"SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.{t}') ORDER BY c.column_id")
    print(f"C {t}=" + ",".join(r[0] for r in cur.fetchall())[:85])
con.close()
