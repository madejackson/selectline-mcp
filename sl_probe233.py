import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%BENUTZER%' OR name LIKE '%USER%' OR name LIKE '%LOGIN%'")
tabs = [r[0] for r in cur.fetchall()]
print(f"A tabs={len(tabs)} {','.join(tabs[:5])[:80]}")
lines = []
for t in tabs[:2]:
    cur.execute(f"SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.{t}') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    lines.append(f"B {t}=" + ",".join(cols[:8])[:70])
    namecol = next((c for c in cols if c.upper() in ("NAME", "BENUTZER", "LOGIN", "KURZNAME")), None)
    if namecol:
        cur.execute(f"SELECT TOP 5 {namecol} FROM dbo.{t}")
        lines.append(f"C {t} users=" + ",".join(str(r[0])[:12] for r in cur.fetchall())[:70])
con.close()
open("users.txt", "w", encoding="utf-8").write("\n".join(lines))
print(f"D lines={len(lines)}")
