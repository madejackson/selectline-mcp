r"""Driver26: find the LIVE SelectLine tenant. The named instance dc01\\SELECTLINE is
legacy (CRM_KONTAKTE latest 2014-05-28); Martin's journal write today went elsewhere.

- SQL browser (UDP 1434) to enumerate instances on dc01
- connect dc01 (default instance) and each discovered instance, list databases
- for every SL_* DB, MAX(Datum) of CRM_KONTAKTE + BELEG, and BELEG number like 012652%

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver26.py
"""
import socket
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc


def say(s):
    print(str(s)[:230], flush=True)


DRV = "DRIVER={ODBC Driver 17 for SQL Server};"
try:
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    s.settimeout(6)
    s.sendto(b"\x02", ("dc01", 1434))
    data, _ = s.recvfrom(4096)
    txt = data.decode("utf-8", "replace")
    names = [p.split(";")[1] for p in txt.split(";;") if ";" in p]
    say("INSTANCES " + ",".join(names[:10])[:200])
except Exception as exc:
    say(f"BROWSER err={str(exc)[:70]}")
    names = []

servers = ["dc01", "dc01\\SELECTLINE"] + [f"dc01\\{n}" for n in names if n.upper() != "SELECTLINE"]
seen = set()
for srv in servers:
    if srv in seen:
        continue
    seen.add(srv)
    cs = DRV + f"SERVER={srv};Trusted_Connection=yes;"
    try:
        con = pyodbc.connect(cs, timeout=8)
        cur = con.cursor()
        cur.execute("SELECT name FROM sys.databases ORDER BY name")
        dbs = [r[0] for r in cur.fetchall()]
        say(f"SRV {srv} dbs={len(dbs)} " + ",".join(dbs[:12])[:190])
        for db in dbs:
            if not db.upper().startswith("SL"):
                continue
            try:
                cur.execute(f"SELECT MAX(Datum) FROM {db}.dbo.CRM_KONTAKTE")
                mx = cur.fetchone()[0]
                cur.execute(f"SELECT COUNT(*) FROM {db}.dbo.CRM_KONTAKTE")
                n = cur.fetchone()[0]
                say(f"  {db} CRM rows={n} latest={mx}")
                cur.execute(f"SELECT TOP 3 CRM_AdressenID, Bezeichnung, Datum FROM {db}.dbo.CRM_KONTAKTE "
                            "ORDER BY Datum DESC")
                for r in cur.fetchall():
                    say(f"    addr={r[0]} bez={str(r[1])[:34]} dat={r[2]}")
            except Exception as exc:
                say(f"  {db} err={str(exc)[:60]}")
        con.close()
    except Exception as exc:
        say(f"SRV {srv} err={str(exc)[:90]}")
