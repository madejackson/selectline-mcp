r"""Resolve SelectLine offer 314302 in tenant SL_MTK -> its address (read-only SQL).

Prints: offer table/columns, the matching offer row, and its address (id, BK, name, e-mail).
ASCII output only.
"""
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
con = pyodbc.connect(DRV + "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%ANGEBOT%' OR name LIKE '%DEVIS%' "
            "OR name LIKE '%BELEG%' ORDER BY name")
tabs = [r[0] for r in cur.fetchall()]
print("TABS=" + ",".join(tabs[:10])[:110])

off = next((t for t in tabs if t.upper().startswith("ANGEBOT")), None)
if off:
    cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + off + "') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    numc = next((c for c in cols if c.upper() in ("NUMMER", "BELEGNUMMER")), None)
    addrc = next((c for c in cols if c.upper() in ("ADRESS_ID", "ADRESSE_ID", "KUNDEN_ID")), None)
    print(f"COLS {off} n={len(cols)} num={numc} addr={addrc}")
    print("COLS_FIRST=" + ",".join(cols[:12])[:110])
    if numc:
        q = "SELECT TOP 5 * FROM dbo." + off + " WHERE " + numc + " = '314302'"
        try:
            cur.execute(q)
            rows = cur.fetchall()
            print("ROWS=" + str(len(rows)))
            if rows and addrc:
                aid = rows[0].getby_name(addrc) if hasattr(rows[0], "getby_name") else None
                print("ADDRID=" + str(aid))
        except Exception as exc:
            print("Q err=" + str(exc)[:70])
cur.execute("SELECT TOP 5 ADRESS_ID, ADRESS_BK, NAME1, EMAILADRESSE FROM dbo.ADRESS WHERE NAME1 LIKE '%HUG%'")
try:
    for r in cur.fetchall():
        print(f"ADR {r[0]} BK={str(r[1])[:10]} NAME={str(r[2])[:28]} EMAIL={str(r[3])[:34]}")
except Exception as exc:
    print("ADR err=" + str(exc)[:70])
con.close()
