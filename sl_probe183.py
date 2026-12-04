import os

import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()


def cols(table):
    cur.execute(f"SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.{table}') ORDER BY c.column_id")
    return [r[0] for r in cur.fetchall()]


a = cols("ADRESS")
print(f"L1 adress_n={len(a)} first={','.join(a[:6])[:60]}")
num = [c for c in a if any(k in c.upper() for k in ("NUM", "KDNR", "NR"))]
print(f"L2 adress_num={','.join(num[:6])[:60]}")
ka = cols("CRM_ADRESSEN")
print(f"L3 crmadr={','.join(ka[:8])[:60]}")
kt = cols("CRM_KONTAKTE")
print(f"L4 kontakt={','.join(kt[:8])[:60]}")
con.close()
