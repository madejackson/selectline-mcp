import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pyodbc
import win32com.client as wc

app = wc.Dispatch("XFakt.App")


def surface(obj):
    return type(obj).__name__ + ":" + ",".join(sorted(m for m in dir(obj) if not m.startswith("_"))[:40])


out = []
con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("
            "WHERE EMAIL IS NOT NULL AND EMAIL <> '' AND KUNDEN_ID > 0")
row = cur.fetchone()
out.append(f"sql_row={tuple(str(c)[:30] for c in row) if row else None}")
con.close()

if row:
    email = row[2]
    try:
        adr = app.SucheAdresse(email)
        out.append(f"SucheAdresse({email}) -> {surface(adr) if adr else 'None'}")
        if adr:
            for p in ("AdressID", "Name", "EMailAdresse", "AdressBK"):
                try:
                    out.append(f"adr.{p}={getattr(adr, p)!r}"[:70])
                except Exception as exc:
                    out.append(f"adr.{p}=ERR {type(exc).__name__}")
    except Exception as exc:
        out.append(f"SucheAdresse=FAIL {type(exc).__name__}:{str(exc)[:80]}")

try:
    kl = app.KontaktStatusListe()
    out.append(f"KontaktStatusListe -> {surface(kl)}")
except Exception as exc:
    out.append(f"KontaktStatusListe=FAIL {type(exc).__name__}:{str(exc)[:80]}")

open("xfakt_surface.txt", "w", encoding="utf-8").write("\n".join(out))
print("written=" + str(len(out)))
