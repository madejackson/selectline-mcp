import json
import os

import pyodbc

d = json.load(open(os.path.expanduser("api_postman.json"), encoding="utf-8"))
paths = []


def walk(node):
    if isinstance(node, dict):
        req = node.get("request")
        if req and req.get("url"):
            url = req["url"]
            raw = url.get("raw", "") if isinstance(url, dict) else str(url)
            paths.append((req.get("method", "GET"), raw.split("?")[0].split("slmobileApi")[-1]))
        for v in node.values():
            walk(v)
    elif isinstance(node, list):
        for v in node:
            walk(v)


walk(d)
JP = sorted({f"{m} {p}" for m, p in paths if "journal" in p.lower()})
AP = sorted({f"{m} {p}" for m, p in paths if "adress" in p.lower()})
open("paths_journal.txt", "w", encoding="utf-8").write("\n".join(JP))
open("paths_adress.txt", "w", encoding="utf-8").write("\n".join(AP))

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='ADRESS' ORDER BY ORDINAL_POSITION")
cols = [r[0] for r in cur.fetchall()]
open("adress_cols.txt", "w", encoding="utf-8").write(",".join(cols))
cur.execute("SELECT TOP 2 ADRESS_ID, NUMMER, FIRMA FROM SL_MASERA.ADRESS WHERE NUMMER > 0")
rows = cur.fetchall()
con.close()
print(f"jpaths={len(JP)} apaths={len(AP)} cols={len(cols)} rows={rows}")
