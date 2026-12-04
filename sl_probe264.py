r"""Locate the client's real config (AppData) + SL_Daten registry, fully guarded."""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
out = []
roots = [os.path.join(os.environ.get("APPDATA", ""), "SelectLine"),
         os.path.join(os.environ.get("LOCALAPPDATA", ""), "SelectLine"),
         os.path.join(os.environ.get("APPDATA", ""), "Auftrag"),
         r"C:\ProgramData\SelectLine"]
for r in roots:
    if not os.path.isdir(r):
        continue
    files = []
    for root, dirs, fs in os.walk(r):
        files += [os.path.join(root, f) for f in fs]
    out.append(f"DIR {r} files={len(files)} " + "; ".join(os.path.basename(f) for f in files[:5])[:80])
    for p in files[:6]:
        try:
            sz = os.path.getsize(p)
            if sz > 20000:
                continue
            raw = open(p, encoding="utf-8", errors="replace").read()
            keys = [ln.strip()[:40] for ln in raw.splitlines()
                    if "=" in ln and re.search(r"server|mandant|datenbank|schlu|benutzer|instanz", ln, re.I)]
            out.append(f"  {os.path.basename(p)} size={sz} keys={len(keys)} " + "; ".join(keys[:4])[:90])
        except Exception as exc:
            out.append(f"  {os.path.basename(p)} err={str(exc)[:34]}")

import pyodbc

for db in ("SL_Daten", "SL_MASERA"):
    try:
        con = pyodbc.connect(DRV + "Database=" + db + ";Trusted_Connection=yes;", timeout=8)
        cur = con.cursor()
        cur.execute("SELECT name FROM sys.tables")
        tabs = [r[0] for r in cur.fetchall()]
        hits = [t for t in tabs if re.search(r"mandant|benutzer|lizen|freischalt", t, re.I)]
        out.append(f"DB {db} tables={len(tabs)} hits={len(hits)} " + ",".join(hits[:6])[:90])
        for t in hits[:2]:
            cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo." + t + "') ORDER BY c.column_id")
            out.append(f"  C {t}=" + ",".join(r[0] for r in cur.fetchall())[:85])
        con.close()
    except Exception as exc:
        out.append(f"DB {db} err={str(exc)[:60]}")
print("\n".join(out[:16])[:1500])
