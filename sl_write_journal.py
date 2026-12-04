r"""Write the Outlook mail journal into SelectLine (address-level Kontakt) via XFakt COM.

Usage:
  venv/Scripts/python.exe sl_write_journal.py                    # preview
  venv/Scripts/python.exe sl_write_journal.py --confirm          # write
  venv/Scripts/python.exe sl_write_journal.py --address-id 126 --confirm

Credentials: secrets.env SL_COM_MANDANT / SL_COM_PASSWORD (SelectLine CLIENT user;
the read-only MobileApi licence 'plurality' cannot authenticate COM).

Address resolution: --address-id wins, then ADRESS_ID_MAP[subject token], then
SucheAdresse(email). Many SelectLine addresses have EMail NULL (Sauter ADRESS_ID 126
has none), so e-mail lookup alone is not enough.
"""
import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

MAIL = {
    "email": "arnaud.frossard@sauter-bc.ch",
    "subject": "RE: Offre OF314302 - Demande de prix HUG",
    "richtung": 1,  # incoming
}
# offer token -> SL_MTK ADRESS_ID (these ADRESS rows have EMail NULL)
ADRESS_ID_MAP = {"314302": 126, "OF314302": 126}
ROOT = os.path.dirname(os.path.abspath(__file__))


def secrets():
    out = {}
    p = os.path.join(ROOT, "secrets.env")
    if os.path.exists(p):
        with open(p, encoding="utf-8", errors="replace") as fh:
            for line in fh:
                if "=" in line and not line.startswith("#"):
                    k, v = line.split("=", 1)
                    out[k.strip()] = v.strip()
    return out


def say(s):
    print(str(s)[:220], flush=True)


args = sys.argv[1:]
confirm = "--confirm" in args
aid_arg = int(args[args.index("--address-id") + 1]) if "--address-id" in args else None

s = secrets()
mandant = s.get("SL_COM_MANDANT", "SL_MTK")
pw = s.get("SL_COM_PASSWORD", "")
say(f"CFG mandant={mandant} pw_len={len(pw)} confirm={confirm} address_id={aid_arg}")
if not pw:
    say("STOP set SL_COM_MANDANT and SL_COM_PASSWORD in secrets.env (client user)")
    sys.exit(2)

import win32com.client as wc

app = wc.Dispatch("XFakt.App")
if not app.Login(mandant, pw):
    say(f"STOP Login(mandant={mandant}) returned False - needs a SelectLine client user")
    sys.exit(3)
say(f"LOGIN ok ready={app.LoginReady()} mandant={app.Mandant()} user={app.Benutzer()}")

aid = aid_arg
if aid is None:
    for tok, mapped in ADRESS_ID_MAP.items():
        if tok in MAIL["subject"]:
            aid = mapped
            say(f"MAP subject token {tok} -> ADRESS_ID {aid}")
            break
adr = app.SucheAdresseUeberId(aid) if aid else app.SucheAdresse(MAIL["email"])
if adr is None:
    say(f"STOP address not found (id={aid} email={MAIL['email']})")
    sys.exit(4)
aid = adr.AdressID
say(f"ADDR id={aid} firma={str(adr.Firma)[:34]} name={str(adr.Name)[:20]} "
    f"bk={getattr(adr, 'AdressBK', None)}")

if not confirm:
    say(f"PREVIEW EMailKontaktAnlegen({aid}, {MAIL['email']!r}, {MAIL['subject']!r}, "
        f"{MAIL['richtung']}) - add --confirm to write")
    sys.exit(0)

app.EMailKontaktAnlegen(aid, MAIL["email"], MAIL["subject"], MAIL["richtung"])
say("WRITE EMailKontaktAnlegen called")

import pyodbc

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     f"Database={mandant};Trusted_Connection=yes;", timeout=12)
cur = con.cursor()
cur.execute("SELECT TOP 5 ArchivobjektID, Dateiname, Ablagepfad, AngelegtAm, AngelegtVon "
            "FROM dbo.ARCHIVOBJEKT ORDER BY AngelegtAm DESC")
for r in cur.fetchall():
    say(f"VER obj={r[0]} file={str(r[1])[:40]} path={str(r[2])[:26]} am={r[3]} von={str(r[4])[:6]}")
cur.execute("SELECT TOP 3 DatensatzBlobkey, DatensatzKennung, ArchivobjektID, AngelegtAm "
            "FROM dbo.ARCHIVOBJEKTLINK ORDER BY AngelegtAm DESC")
for r in cur.fetchall():
    say(f"VER link bk={str(r[0])[:6]} kennung={str(r[1])[:16]} obj={r[2]} am={r[3]}")
con.close()
