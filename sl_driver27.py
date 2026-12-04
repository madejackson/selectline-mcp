r"""Driver27: find the LIVE tenant + the journal table the add-in writes to.

SL_MTK/SL_MASERA CRM_KONTAKTE latest = 2014, so today's journal write is elsewhere.
- list every table in SL_MTK + SL_MASERA; for each, MAX() of any date-like column;
  report tables whose max date is >= 2020 (the live data)
- read the 64-bit client config: C:\Program Files\SelectLine\SelectLine.ini (+ any ini/xml
  under that dir), and AppData Roaming/Local sl-einstellungen.xml (masked values)

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver27.py
"""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Trusted_Connection=yes;"


def say(s):
    print(str(s)[:230], flush=True)


for db in ("SL_MTK", "SL_MASERA"):
    con = pyodbc.connect(DRV + f"Database={db};", timeout=10)
    cur = con.cursor()
    cur.execute("SELECT t.name FROM sys.tables t ORDER BY t.name")
    tabs = [r[0] for r in cur.fetchall()]
    say(f"DB {db} tables={len(tabs)}")
    live = []
    for t in tabs:
        cur.execute("SELECT c.name, c.system_type_id FROM sys.columns c "
                    "WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
        cols = [(n, s) for n, s in cur.fetchall()]
        dcols = [n for n, s in cols if s in (61, 60, 40, 41) and
                 re.search(r"datum|zeit|date|am$", n, re.I)]
        if not dcols:
            continue
        try:
            cur.execute("SELECT MAX(" + dcols[0] + ") FROM dbo." + t)
            mx = cur.fetchone()[0]
        except Exception:
            continue
        if mx and str(mx) >= "2020":
            live.append((t, dcols[0], str(mx)[:19]))
    say(f"  LIVE(tables w/ max date>=2020) n={len(live)}")
    for t, c, mx in live[:16]:
        say(f"    {t} {c} max={mx}")
    con.close()

for p in (r"C:\Program Files\SelectLine\SelectLine.ini",
          os.path.join(os.environ.get("APPDATA", ""), "SelectLine", "sl-einstellungen.xml"),
          os.path.join(os.environ.get("LOCALAPPDATA", ""), "SelectLine", "sl-einstellungen.xml")):
    if not os.path.exists(p):
        say(f"CFG {p.split(chr(92))[-2]}\\{os.path.basename(p)} MISSING")
        continue
    raw = open(p, encoding="utf-8", errors="replace").read()
    keys = []
    for line in raw.splitlines():
        for k, v in re.findall(r'(\w+)\s*=\s*"([^"]*)"', line) + re.findall(r"(\w+)\s*=\s*(\S+)", line):
            if re.search(r"server|datenbank|instanz|mandant|passw|schlu|benutzer", k, re.I):
                hide = bool(re.search(r"passw|schlu", k, re.I))
                keys.append(f"{k}={'len' + str(len(v)) if hide else v[:22]}")
    say(f"CFG {p.split(chr(92))[-2]}\\{os.path.basename(p)} size={len(raw)} keys={len(keys)}")
    for k in keys[:10]:
        say(f"  {k[:120]}")
