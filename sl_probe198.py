import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.ADRESS') ORDER BY c.column_id")
cols = [r[0] for r in cur.fetchall()]
con.close()
ids = [c for c in cols if "ID" in c.upper()]
nums = [c for c in cols if "NUM" in c.upper()]
print("I " + ",".join(ids[:5])[:95])
print("N " + ",".join(nums[:5])[:95])
