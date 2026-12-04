r"""SelectLine instance databases + client user table in master DB (read-only)."""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT name FROM sys.databases ORDER BY name")
dbs = [r[0] for r in cur.fetchall()]
print("DBS=" + ",".join(dbs[:8])[:100])
for db in dbs:
    if "MASTER" in db.upper() or "MASTEDB" in db.upper():
        q = f"SELECT name FROM {db}.sys.tables WHERE name LIKE '%BENUTZER%' OR name LIKE '%USER%'"
        try:
            cur.execute(q)
            tabs = [r[0] for r in cur.fetchall()]
            print(f"T {db}=" + ",".join(tabs[:6])[:90])
            if tabs:
                t = tabs[0]
                cur.execute(f"SELECT TOP 6 c.name FROM {db}.sys.columns c "
                            f"WHERE c.object_id=OBJECT_ID('{db}.dbo.{t}') ORDER BY c.column_id")
                print(f"C {t}=" + ",".join(r[0] for r in cur.fetchall())[:80])
                cols = [r[0] for r in cur.fetchall()]
                namec = next((c for c in cols if c.upper() in ("NAME", "BENUTZER", "KURZNAME")), None)
                if namec:
                    cur.execute(f"SELECT TOP 6 {namec} FROM {db}.dbo.{t}")
                    print(f"U {t}=" + ",".join(str(r[0])[:12] for r in cur.fetchall())[:80])
        except Exception as exc:
            print(f"T {db} err={str(exc)[:50]}")
con.close()
