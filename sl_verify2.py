r"""Verify the add-in journal row in SL_MTK (real schema) + find client launch switches.

- CRM_KONTAKTE: all 27 columns; newest rows; the row whose Bezeichnung has 012652
- ADRESS 126 (Sauter Building Control) full detail
- AuftragCHSQL.exe strings: command-line switches (mandant/benutzer/passwort/sqlserver)

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_verify2.py
"""
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
DB = "SL_MTK"


def say(s):
    print(str(s)[:210], flush=True)


con = pyodbc.connect(DRV + f"Database={DB};Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.CRM_KONTAKTE') ORDER BY c.column_id")
cols = [r[0] for r in cur.fetchall()]
say("COLS=" + ",".join(cols))
sel = ",".join(cols)
for label, q in (("NEW", "SELECT TOP 3 " + sel + " FROM dbo.CRM_KONTAKTE ORDER BY Datum DESC"),
                 ("HIT", "SELECT TOP 3 " + sel + " FROM dbo.CRM_KONTAKTE WHERE Bezeichnung LIKE '%012652%'"),
                 ("HITS", "SELECT TOP 3 " + sel + " FROM dbo.CRM_KONTAKTE WHERE Text LIKE '%012652%'")):
    try:
        cur.execute(q)
        rows = cur.fetchall()
        say(f"{label} n={len(rows)}")
        for r in rows:
            say(f"  " + " ".join(f"{c}={str(getattr(r, c))[:26]}" for c in cols)[:205])
    except Exception as exc:
        say(f"{label} err={str(exc)[:70]}")
try:
    cur.execute("SELECT ID, Kontaktart, Bezeichnung FROM dbo.CRM_KONTAKTARTEN")
    say("ARTEN " + "; ".join(f"{r[0]}:{str(r[2])[:16]}" for r in cur.fetchall())[:200])
except Exception as exc:
    say(f"ARTEN err={str(exc)[:60]}")
cur.execute("SELECT ADRESS_ID, Firma, Name, Strasse, PLZ, Ort, Land, EMail, Adresstyp FROM dbo.ADRESS WHERE ADRESS_ID=126")
for r in cur.fetchall():
    say(f"A126 firma={str(r[1])[:40]} name={str(r[2])[:22]} str={str(r[3])[:26]} "
        f"plz={r[4]} ort={str(r[5])[:18]} land={str(r[6])[:10]} typ={r[8]}")
con.close()

PAT = re.compile(rb"[\x20-\x7e]{4,48}")
exe = r"C:\Program Files (x86)\SelectLine\AuftragCHSQL.exe"
try:
    data = open(exe, "rb").read()
    hits = sorted({m.group().decode("ascii", "replace") for m in PAT.finditer(data)
                   if re.match(rb"^[/\-]", m.group()) and len(m.group()) <= 24})
    say("SW n=" + str(len(hits)) + " " + "; ".join(hits[:22])[:200])
    sw2 = sorted({m.group().decode("ascii", "replace") for m in PAT.finditer(data)
                  if re.search(rb"mandant|benutzer|passwort|sqlserver|datenbank|silent", m.group(), re.I)})
    say("KEY n=" + str(len(sw2)) + " " + "; ".join(sw2[:14])[:200])
except Exception as exc:
    say(f"EXE err={str(exc)[:60]}")
