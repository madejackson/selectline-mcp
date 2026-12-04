r"""One-shot: find the logged-in SelectLine client process + bind it, then resolve the
target address for offer 314302 / sauter-bc.ch in tenant SL_MTK. ASCII output only.

Run: py -3.12 sl_driver10.py
"""
import os
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"


def sh(cmd):
    r = subprocess.run(cmd, capture_output=True, timeout=60)
    return ((r.stdout or b"") + (r.stderr or b"")).decode("utf-8", "replace")


out = []
tl = sh(["tasklist", "/fo", "csv", "/nh"])
procs = [ln.split(",")[0].strip('"') for ln in tl.splitlines() if ln.strip()]
sl = [p for p in procs if any(k in p.lower() for k in ("auftrag", "selectline", "sl_", "wawi"))]
out.append(f"PROCS n={len(procs)} selectline={','.join(sl[:6])[:80]} outlook={'OUTLOOK.EXE' in procs}")

import win32com.client as wc

for progid in ("XFakt.App", "XFakt.App.1", "AuftragCHSQL.App", "SelectLine.App", "XFakt.Application"):
    try:
        obj = wc.GetActiveObject(progid)
        ready = obj.LoginReady()
        out.append(f"GAO {progid}=OK ready={ready}")
        break
    except Exception as exc:
        out.append(f"GAO {progid}=err {str(exc)[:34]}")

try:
    import pyodbc

    con = pyodbc.connect(DRV + "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
    cur = con.cursor()
    cur.execute("SELECT ADRESS_ID, ADRESS_BK, NAME1, NAME2, EMAILADRESSE FROM dbo.ADRESS "
                "WHERE EMAILADRESSE LIKE '%sauter-bc.ch%'")
    for r in cur.fetchall():
        out.append(f"ADR id={r[0]} bk={str(r[1])[:10]} name={str(r[2])[:26]} email={str(r[4])[:32]}")
    cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%ANGEBOT%'")
    tabs = [r[0] for r in cur.fetchall()]
    out.append("OFFERTABS=" + ",".join(tabs[:4])[:70])
    off = next((t for t in tabs if t.upper().startswith("ANGEBOT")), None)
    if off:
        cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + off + "') ORDER BY c.column_id")
        cols = [r[0] for r in cur.fetchall()]
        numc = next((c for c in cols if c.upper() in ("NUMMER", "BELEGNUMMER")), None)
        aidc = next((c for c in cols if c.upper() in ("ADRESS_ID", "KUNDEN_ID")), None)
        out.append(f"OFFER {off} num={numc} addr={aidc}")
        if numc and aidc:
            cur.execute("SELECT TOP 5 " + aidc + " FROM dbo." + off + " WHERE " + numc + " = '314302'")
            out.append("OFFERADDR=" + ",".join(str(r[0]) for r in cur.fetchall())[:40])
    con.close()
except Exception as exc:
    out.append("SQL err=" + str(exc)[:90])
print("\n".join(out[:20])[:1400])
