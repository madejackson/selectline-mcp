r"""Driver15: confirm COM session, resolve the Sauter address, list its journal entries.

Read-only. ASCII output only. Run: venv/Scripts/python.exe sl_driver15.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc
import win32com.client as wc

DRV = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
out = []


def call(app, name):
    fn = getattr(app, name, None)
    if fn is None:
        return "no-member"
    try:
        return str(fn() if callable(fn) else fn)[:28]
    except Exception as exc:
        return "err " + str(exc)[:28]


app = wc.Dispatch("XFakt.App")
out.append(f"warm ready={call(app, 'LoginReady')} app={call(app, 'ApplicationReady')}")
for args in (("", ""), ("SL_MTK", ""), ("SL_MTK", "mara")):
    try:
        r = app.Login(*args)
        out.append(f"login{args[0]!r}/{args[1]!r} ret={r} ready={call(app, 'LoginReady')} "
                   f"mandant={call(app, 'Mandant')} user={call(app, 'Benutzer')}")
        if "True" in str(r):
            break
    except Exception as exc:
        out.append(f"login{args[0]!r} err={str(getattr(exc, 'description', exc))[:34]}")

for arg in ("arnaud.frossard@sauter-bc.ch", "sauter-bc.ch", "Sauter"):
    try:
        adr = app.SucheAdresse(arg)
        out.append(f"SA {arg[:26]}=" + (f"id={adr.AdressID} firma={str(adr.Firma)[:22]} "
                                       f"bk={adr.AdressBK}" if adr else "None"))
    except Exception as exc:
        out.append(f"SA {arg[:26]}=err {str(exc)[:32]}")

con = pyodbc.connect(DRV + "Database=SL_MTK;Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT TOP 8 ADRESS_ID, Firma, Name, EMail, Ort FROM dbo.ADRESS "
            "WHERE EMail LIKE '%sauter-bc%' OR Firma LIKE '%Sauter%' OR Name LIKE '%Sauter%'")
for r in cur.fetchall():
    out.append(f"SQL id={r[0]} firma={str(r[1])[:24]} name={str(r[2])[:18]} mail={str(r[3])[:28]}")
try:
    cur.execute("SELECT TOP 4 KontaktID, Kontaktart, KontaktDatum, Betreff FROM dbo.CRM_KONTAKTE "
                "ORDER BY KontaktDatum DESC")
    out.append("KRM n=" + str(len(cur.fetchall())))
except Exception as exc:
    out.append("CRM err=" + str(exc)[:60])
con.close()
print("\n".join(out[:20])[:1500])
