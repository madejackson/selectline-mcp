import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT TOP 4 CRM_KONTAKTARTEN_ID, Kontaktart FROM dbo.CRM_KONTAKTARTEN ORDER BY CRM_KONTAKTARTEN_ID")
print("A " + "; ".join(f"{r[0]}={str(r[1])[:10]}" for r in cur.fetchall())[:88])
cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%STATUS%' OR name LIKE '%KONTAKT%'")
print("B " + ",".join(str(r[0])[:16] for r in cur.fetchall())[:88])
con.close()
