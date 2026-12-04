import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.ADRESS') ORDER BY c.column_id")
cols = [r[0] for r in cur.fetchall()]
con.close()
s = ",".join(cols)
print("P1 " + s[:95])
print("P2 " + s[95:190])
