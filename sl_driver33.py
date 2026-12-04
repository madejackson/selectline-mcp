r"""Driver33: find the assigned mail in SL_MASERA (Thermokon tenant) - ARCHIVOBJEKT .msg files.

The add-in archives mail as .msg into \\DC01\selectline$\SL\SYST... (older hits: id=513
'Daniel Kübler Bestellung', AngelegtVon=mr). Search SL_MASERA and SL_MTK for .msg rows
created today and for '012652' / 'Sauter', plus ARCHIVOBJEKTLINK targets.

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver33.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Trusted_Connection=yes;"


def say(s):
    print(str(s)[:230], flush=True)


for db in ("SL_MASERA", "SL_MTK"):
    con = pyodbc.connect(DRV + f"Database={db};", timeout=12)
    cur = con.cursor()
    for t in ("ARCHIVOBJEKT", "ARCHIVOBJEKTLINK", "ARCHIV", "CRM_KONTAKTE"):
        try:
            cur.execute("SELECT MAX(AngelegtAm) FROM dbo." + t)
            mx = cur.fetchone()[0]
        except Exception:
            try:
                cur.execute("SELECT MAX(Datum) FROM dbo." + t)
                mx = cur.fetchone()[0]
            except Exception as exc:
                say(f"{db}.{t} err={str(exc)[:50]}")
                continue
        say(f"{db}.{t} max={str(mx)[:19]}")
        for pat in ("%012652%", "%Sauter%", "%msg%"):
            for col in ("Dateiname", "Bezeichnung", "Text"):
                try:
                    cur.execute("SELECT COUNT(*) FROM dbo." + t + " WHERE CAST(" + col +
                                " AS NVARCHAR(500)) LIKE '%" + pat + "%'")
                    n = cur.fetchone()[0]
                except Exception:
                    continue
                if n:
                    say(f"  HIT {t}.{col} '{pat}' n={n}")
                    cur.execute("SELECT TOP 3 * FROM dbo." + t + " WHERE CAST(" + col +
                                " AS NVARCHAR(500)) LIKE '%" + pat + "%'")
                    for r in cur.fetchall():
                        vals = list(r)[:12]
                        names = [d[0] for d in cur.description][:12]
                        say("    " + " ".join(f"{k}={str(v)[:20]}" for k, v in zip(names, vals))[:220])
    con.close()
