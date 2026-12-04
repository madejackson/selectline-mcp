r"""Driver31: find where today's journal assignment landed.

Scan every SL_MTK table whose max date column is >=2026-12-04 and which has a text
column; search that text column (and any filename/bezeichnung column) for '012652'
and 'Sauter'. Report every hit with the row's key + date + author.

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver31.py
"""
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Database=SL_MTK;Trusted_Connection=yes;"
TEXTISH = re.compile(r"bezeichnung|text|beschreibung|notiz|name|dateiname|titel|inhalt|kommentar", re.I)


def say(s):
    print(str(s)[:230], flush=True)


con = pyodbc.connect(DRV, timeout=12)
cur = con.cursor()
cur.execute("SELECT t.name FROM sys.tables t ORDER BY t.name")
tabs = [r[0] for r in cur.fetchall()]
say(f"tables={len(tabs)}")
hits = []
for t in tabs:
    cur.execute("SELECT c.name, c.system_type_id FROM sys.columns c "
                "WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
    cols = [(n, s) for n, s in cur.fetchall()]
    dcols = [n for n, s in cols if s in (61, 60) and re.search(r"datum|am$", n, re.I)]
    if not dcols:
        continue
    try:
        cur.execute("SELECT MAX(" + dcols[0] + ") FROM dbo." + t)
        mx = cur.fetchone()[0]
    except Exception:
        continue
    if not mx or str(mx) < "2026-12-04":
        continue
    tcols = [n for n, s in cols if s in (23, 16, 9, 17, 18) and TEXTISH.search(n)]
    if not tcols:
        say(f"SKIP {t} max={str(mx)[:19]} no-text")
        continue
    for tc in tcols[:3]:
        for pat in ("%012652%", "%Sauter%"):
            try:
                cur.execute("SELECT COUNT(*) FROM dbo." + t + " WHERE CAST(" + tc +
                            " AS NVARCHAR(500)) LIKE '" + pat + "'")
                n = cur.fetchone()[0]
            except Exception:
                continue
            if n:
                hits.append((t, tc, pat, n))
                say(f"HIT {t}.{tc} {pat} n={n} (table max {str(mx)[:19]})")
say("TOTAL hits=" + str(len(hits)))
for t, tc, pat, n in hits[:8]:
    idc = next((r[0] for r in cur.execute(
        "SELECT TOP 1 c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + t +
        "') AND c.name LIKE '%_ID' ORDER BY c.column_id").fetchall()), None)
    try:
        q = "SELECT TOP 3 * FROM dbo." + t + " WHERE CAST(" + tc + " AS NVARCHAR(500)) LIKE '" + pat + "'"
        cur.execute(q)
        for r in cur.fetchall():
            vals = r._asdict() if hasattr(r, "_asdict") else {}
            say("  " + " ".join(f"{k}={str(v)[:18]}" for k, v in list(vals.items())[:12])[:220])
    except Exception as exc:
        say(f"  detail err={str(exc)[:50]}")
con.close()
