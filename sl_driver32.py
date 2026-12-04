r"""Driver32: name-based search for the mail-assignment store + list tables created today.

- tables whose name matches %MAIL% %OUTLOOK% %KONVERSATION% %CRM% %JOURNAL% %DMS% %ARCHIV%
- for each: row count + max date column
- rows in those tables created/updated 2026-12-04 (key + text + author)

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver32.py
"""
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Database=SL_MTK;Trusted_Connection=yes;"
PAT = re.compile(r"mail|outlook|konversation|crm|journal|notiz|archiv", re.I)


def say(s):
    print(str(s)[:230], flush=True)


con = pyodbc.connect(DRV, timeout=12)
cur = con.cursor()
cur.execute("SELECT t.name FROM sys.tables t WHERE "
            "t.name LIKE '%MAIL%' OR t.name LIKE '%OUTLOOK%' OR t.name LIKE '%KONVERSATION%' "
            "OR t.name LIKE '%CRM%' OR t.name LIKE '%JOURNAL%' OR t.name LIKE '%NOTIZ%' "
            "OR t.name LIKE '%ARCHIV%' ORDER BY t.name")
tabs = [r[0] for r in cur.fetchall()]
say("TABS n=" + str(len(tabs)) + " " + ",".join(tabs[:20])[:220])
for t in tabs:
    cur.execute("SELECT c.name, c.system_type_id FROM sys.columns c "
                "WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
    cols = [(n, s) for n, s in cur.fetchall()]
    names = [n for n, s in cols]
    dcols = [n for n, s in cols if s in (61, 60) and re.search(r"datum|am$", n, re.I)]
    try:
        cur.execute("SELECT COUNT(*) FROM dbo." + t)
        n = cur.fetchone()[0]
        mx = None
        if dcols:
            cur.execute("SELECT MAX(" + dcols[0] + ") FROM dbo." + t)
            mx = str(cur.fetchone()[0])[:19]
        say(f"{t} rows={n} max({dcols[0] if dcols else '-'})={mx} cols=" + ",".join(names[:10])[:150])
        if mx and mx >= "2026-12-04":
            sel = ",".join(names[:12])
            cur.execute("SELECT TOP 3 " + sel + " FROM dbo." + t + " WHERE " + dcols[0] +
                        " >= '2026-12-04' ORDER BY " + dcols[0] + " DESC")
            for r in cur.fetchall():
                say("  TODAY " + " ".join(f"{c}={str(getattr(r, c))[:20]}" for c in names[:12])[:220])
    except Exception as exc:
        say(f"{t} err={str(exc)[:60]}")
con.close()
