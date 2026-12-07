r"""Find the person behind a sender e-mail across EVERY database on dc01\SELECTLINE.

Read-only (SELECT only). Short output. Run: venv/Scripts/python.exe sl_find_person.py
"""
import sys

import pyodbc

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

EMAIL = "arnaud.frossard@sauter-bc.ch"
DOMAIN = "sauter-bc.ch"
NAME = "frossard"
INST = "dc01\\SELECTLINE"
DRV = "DRIVER={ODBC Driver 17 for SQL Server}"


def say(s):
    print(str(s)[:150], flush=True)


root = pyodbc.connect(f"{DRV};SERVER={INST};Trusted_Connection=yes;", timeout=15)
rc = root.cursor()
dbs = [r[0] for r in rc.execute(
    "SELECT name FROM sys.databases WHERE name NOT IN "
    "('master','model','msdb','tempdb') AND has_access = 1 ORDER BY name")]
say(f"DBS {len(dbs)}: {','.join(dbs)[:130]}")

for db in dbs:
    try:
        con = pyodbc.connect(f"{DRV};SERVER={INST};Database={db};Trusted_Connection=yes;",
                             timeout=15)
        cur = con.cursor()
    except Exception as exc:
        say(f"{db}: CONNECT {str(exc)[:50]}")
        continue
    cols = list(cur.execute(
        "SELECT TABLE_NAME, COLUMN_NAME FROM information_schema.columns "
        "WHERE COLUMN_NAME LIKE '%MAIL%' ORDER BY TABLE_NAME"))
    hits = []
    for tbl, col in cols:
        try:
            rows = list(cur.execute(
                f"SELECT TOP 3 {col} FROM dbo.[{tbl}] WHERE {col} LIKE ?",
                f"%{DOMAIN}%"))
            if rows:
                hits.append(f"{tbl}.{col}={str(rows[0][0])[:40]} n={len(rows)}")
        except Exception:
            pass
    # address rows in this DB matching domain / name / sender
    adr = []
    if any(t == "ADRESS" for t, _ in cols):
        for r in cur.execute(
            "SELECT TOP 8 ADRESS_ID, Firma, Name, Vorname, PLZ, Ort, Land, EMail FROM dbo.ADRESS "
            "WHERE EMail LIKE ? OR Name LIKE ? OR Firma LIKE ? ORDER BY ADRESS_ID",
            f"%{DOMAIN}%", f"%{NAME}%", "%sauter%"):
            adr.append(f"id={r[0]} {str(r[1])[:22]}|{str(r[2])[:10]}|{str(r[3])[:10]}"
                       f"|{r[4]}|{str(r[5])[:10]}|{str(r[7])[:30]}")
    say(f"{db}: mailcols={len(cols)} hits={len(hits)} adr={len(adr)}")
    for h in hits[:6]:
        say(f"  HIT {h}")
    for a in adr[:8]:
        say(f"  ADR {a}")
    # CRM tables in this DB
    crm = [t for t, _ in cols if t.startswith("CRM")]
    if crm:
        say(f"  CRM_TABLES {','.join(crm)[:120]}")
    con.close()
root.close()
