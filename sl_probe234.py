import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.CRM_KONTAKTARTEN') ORDER BY c.column_id")
cols = [r[0] for r in cur.fetchall()]
print("A " + ",".join(cols[:6])[:90])
idc = next((c for c in cols if c.upper().endswith("ID")), None)
namc = next((c for c in cols if c.upper() == "BEZEICHNUNG"), None)
if idc and namc:
    cur.execute(f"SELECT TOP 4 {idc}, {namc} FROM dbo.CRM_KONTAKTARTEN ORDER BY {idc}")
    print("B " + "; ".join(f"{r[0]}={str(r[1])[:12]}" for r in cur.fetchall())[:90])
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.CRM_KONTAKTSTATUS') ORDER BY c.column_id")
st = [r[0] for r in cur.fetchall()]
print("C " + ",".join(st[:6])[:90])
con.close()
