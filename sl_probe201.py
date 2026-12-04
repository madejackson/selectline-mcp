import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.ADRESS') ORDER BY c.column_id")
cols = [r[0] for r in cur.fetchall()]
con.close()
s = ",".join(cols)
n = len(s)
for i in range(0, n, 80):
    print(f"Q{i // 80} " + s[i:i + 80])
