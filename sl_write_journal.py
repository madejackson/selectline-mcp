r"""Write the Outlook mail journal into SelectLine SL_MTK (address-level Kontakt).

Requires secrets.env keys SL_COM_MANDANT / SL_COM_PASSWORD (client user with CRM rights).
Run: venv/Scripts/python.exe sl_write_journal.py --confirm

Reads the mail details from constants below, resolves the address by e-mail,
creates the journal via EMailKontaktAnlegen, then verifies through SQL read.
"""
import os
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

MAIL = {
    "email": "arnaud.frossard@sauter-bc.ch",
    "subject": "RE: Offre OF314302 - Demande de prix HUG",
    "richtung": 1,  # incoming
}
DRIVER = "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"


def secrets():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "secrets.env")
    out = {}
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


def say(s):
    print(str(s)[:200], flush=True)


confirm = "--confirm" in sys.argv
s = secrets()
mandant = s.get("SL_COM_MANDANT", "SL_MTK")
pw = s.get("SL_COM_PASSWORD", "")
say(f"CFG mandant={mandant} pw_len={len(pw)} confirm={confirm}")
if not pw:
    say("STOP set SL_COM_PASSWORD in secrets.env")
    sys.exit(2)

import win32com.client as wc

app = wc.Dispatch("XFakt.App")
ret = app.Login(mandant, pw)
say(f"LOGIN ret={ret} ready={app.LoginReady()} mandant={app.Mandant()} user={app.Benutzer()}")
if not ret:
    say("STOP login refused")
    sys.exit(3)

adr = app.SucheAdresse(MAIL["email"])
if adr is None:
    say("STOP address not found by e-mail")
    sys.exit(4)
aid = adr.AdressID
say(f"ADDR id={aid} bk={adr.AdressBK} firma={str(adr.Firma)[:30]} name={str(adr.Name)[:20]}")

if not confirm:
    say("PREVIEW only (add --confirm to write)")
    sys.exit(0)

app.EMailKontaktAnlegen(aid, MAIL["email"], MAIL["subject"], MAIL["richtung"])
say("WRITE EMailKontaktAnlegen called")

import pyodbc

con = pyodbc.connect(DRIVER + f"Database={mandant};Trusted_Connection=yes;", timeout=10)
cur = con.cursor()
cur.execute("SELECT TOP 5 KontaktID, Kontaktart, KontaktDatum, Betreff FROM dbo.CRM_KONTAKTE "
            "ORDER BY KontaktID DESC")
for r in cur.fetchall():
    say(f"VER id={r[0]} art={r[1]} datum={r[2]} betreff={str(r[3])[:46]}")
con.close()
