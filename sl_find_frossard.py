r"""Find every row containing 'frossard' across all text columns of a SelectLine DB.

Read-only (SELECT only), time-budgeted. Prints table + matching column + value.
Run: venv/Scripts/python.exe sl_find_frossard.py [DB]   (default both SL_MTK, SL_MASERA)
"""
import sys
import time

import pyodbc

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

TERM = "frossard"
DRV = "DRIVER={ODBC Driver 17 for SQL Server}"
INST = "dc01\\SELECTLINE"
TEXT_TYPES = ("char", "varchar", "nchar", "nvarchar", "text", "ntext")
BUDGET = 45.0


def say(s):
    print(str(s)[:160], flush=True)


def scan(db):
    t0 = time.time()
    con = pyodbc.connect(f"{DRV};SERVER={INST};Database={db};Trusted_Connection=yes;",
                         timeout=15)
    cur = con.cursor()
    tabs = [r[0] for r in cur.execute(
        "SELECT TABLE_NAME FROM information_schema.tables WHERE TABLE_TYPE='BASE TABLE' "
        "ORDER BY TABLE_NAME")]
    say(f"{db}: tables={len(tabs)}")
    hits = 0
    for t in tabs:
        if time.time() - t0 > BUDGET:
            say(f"{db}: budget stop after {t}")
            break
        cols = [r[0] for r in cur.execute(
            "SELECT COLUMN_NAME FROM information_schema.columns WHERE TABLE_NAME=? "
            "AND DATA_TYPE IN ('char','varchar','nchar','nvarchar','text','ntext')", t)]
        if not cols:
            continue
        pred = " OR ".join(f"[{c}] LIKE ?" for c in cols)
        try:
            rows = list(cur.execute(
                f"SELECT TOP 2 * FROM dbo.[{t}] WHERE {pred}", *([f"%{TERM}%"] * len(cols))))
        except Exception:
            continue
        for r in rows:
            vals = [f"{c}={str(r[i])[:32]}" for i, c in enumerate(cols)
                    if r[i] and TERM in str(r[i]).lower()]
            if vals:
                say(f"{db} {t} pk={str(r[0])[:22]} " + "; ".join(vals[:4]))
                hits += 1
        if hits >= 20:
            break
    say(f"{db}: hits={hits} secs={int(time.time() - t0)}")
    con.close()


dbs = sys.argv[1:] or ["SL_MTK", "SL_MASERA"]
root = pyodbc.connect(f"{DRV};SERVER={INST};Trusted_Connection=yes;", timeout=15)
avail = [r[0] for r in root.cursor().execute(
    "SELECT name FROM sys.databases WHERE name NOT IN "
    "('master','model','msdb','tempdb') ORDER BY name")]
root.close()
say(f"DBS {avail}")
for db in [d for d in dbs if d in avail]:
    scan(db)
