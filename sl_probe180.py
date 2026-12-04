import os

import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()


def cols(table, like):
    cur.execute(f"SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.{table}') AND c.name LIKE '{like}'")
    return [r[0] for r in cur.fetchall()]


print(f"A_adress={','.join(cols('ADRESS', '%KDN%') + cols('ADRESS', '%LIEF%') + cols('ADRESS', 'NUMMER'))[:70]}")
print(f"B_crmadr={','.join(cols('CRM_ADRESSEN', '%ADRESS%') + cols('CRM_ADRESSEN', '%KUNDEN%') + cols('CRM_ADRESSEN', '%ID'))[:70]}")
print(f"C_kontakt={','.join(cols('CRM_KONTAKTE', '%ID') + cols('CRM_KONTAKTE', '%DAT%'))[:70]}")
con.close()
