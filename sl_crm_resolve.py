r"""Resolve a sender e-mail to its SelectLine CRM person + company + journal rows (READ-ONLY).

Chain: CRM_ADRESSEN (person; Homepage/Zusatz carry the e-mail) -> parent company
CRM_ADRESSEN row -> ADRESS row -> DMS journal (ARCHIVOBJEKTLINK on the company blobkey).
Prints everything needed for the COM write:
  KontaktadresseAnlegen(HauptBlobkey, HauptNummer, AdressID, FieldList)
  EMailKontaktAnlegen(IdAdresse, EMail, Betreff, Richtung)

Run: venv/Scripts/python.exe sl_crm_resolve.py [email]
"""
import sys

import pyodbc

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

EMAIL = sys.argv[1] if len(sys.argv) > 1 else "arnaud.frossard@sauter-bc.ch"
DOMAIN = EMAIL.split("@")[-1]
CONN = ("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
        "Database=SL_MTK;Trusted_Connection=yes;")


def say(s):
    print(str(s)[:170], flush=True)


con = pyodbc.connect(CONN, timeout=15)
cur = con.cursor()

cols = [r[0] for r in cur.execute(
    "SELECT name FROM sys.columns WHERE object_id=OBJECT_ID('dbo.CRM_ADRESSEN') ORDER BY column_id")]
say(f"CRM_ADRESSEN cols: {','.join(cols)[:160]}")

person = list(cur.execute(
    "SELECT TOP 3 * FROM dbo.CRM_ADRESSEN WHERE Homepage LIKE ? OR Zusatz LIKE ? "
    "OR Zusatz LIKE ?", f"%{EMAIL}%", f"%{EMAIL.split('@')[0]}%", f"%{DOMAIN}%"))
if not person:
    say("NO person row")
    sys.exit(1)
p = person[0]
pc = {c: p[i] for i, c in enumerate(cols)}
pid = pc.get("CRM_ADRESSEN_ID") or pc.get("ID")
say(f"PERSON pk={pid} " + "; ".join(f"{k}={str(v)[:24]}" for k, v in pc.items()
                                    if k in ("Name", "Vorname", "Firma", "Ort", "PLZ", "Land",
                                             "Homepage", "Zusatz", "AdressenID", "ID")))
# parent link: any column whose name suggests company/address link
parent_id = None
for k, v in pc.items():
    if v and k not in ("CRM_ADRESSEN_ID", "ID") and "id" in k.lower():
        try:
            n = cur.execute(f"SELECT COUNT(*) FROM dbo.ADRESS WHERE ADRESS_ID={int(v)}").getvalue()
            if n:
                parent_id = int(v)
                say(f"LINK {k} -> ADRESS_ID {parent_id}")
                break
        except Exception:
            pass
if parent_id is None:
    say("LINK no direct ADRESS fk on person row; searching company ADRESS by name")
    firm = str(pc.get("Firma") or "")[:18]
    rows = list(cur.execute(
        "SELECT TOP 4 ADRESS_ID, Firma, Ort, HomePage, EMail FROM dbo.ADRESS "
        "WHERE Firma LIKE ? ORDER BY ADRESS_ID", f"%{firm.split(' Building')[0].strip() or 'sauter'}%"))
    for r in rows:
        say(f"COMPANY id={r[0]} {str(r[1])[:26]} {str(r[2])[:12]} hk={str(r[3])[:20]} em={str(r[4])[:20]}")
    parent_id = rows[0][0] if rows else None

if parent_id:
    adr = cur.execute("SELECT TOP 1 BlobKey, Belegnummer FROM dbo.ADRESS WHERE ADRESS_ID=?",
                      parent_id).fetchone() if False else None
    ac = [r[0] for r in cur.execute(
        "SELECT name FROM sys.columns WHERE object_id=OBJECT_ID('dbo.ADRESS') "
        "AND (name LIKE '%BLOB%' OR name LIKE '%KENNUNG%' OR name LIKE '%NUMMER%')")]
    say(f"ADRESS linkcols: {','.join(ac)[:80]}")
    if ac:
        sel = ", ".join(ac)
        r = cur.execute(f"SELECT {sel} FROM dbo.ADRESS WHERE ADRESS_ID=?", parent_id).fetchone()
        say(f"BK parent={parent_id} " + "; ".join(f"{c}={str(v)[:24]}" for c, v in zip(ac, r)))
    jr = list(cur.execute(
        "SELECT TOP 5 CRM_KONTAKTE_ID, Bezeichnung, Datum, Text, Privatkontakt "
        "FROM dbo.CRM_KONTAKTE WHERE CRM_AdressenID=? ORDER BY Datum DESC", pid))
    jr2 = list(cur.execute(
        "SELECT TOP 5 CRM_KONTAKTE_ID, Bezeichnung, Datum, Privatkontakt "
        "FROM dbo.CRM_KONTAKTE WHERE CRM_AdressenID=? ORDER BY Datum DESC", parent_id)) if parent_id else []
    say(f"KONTAKTE person={len(jr)} company={len(jr2)}")
    for r in jr[:3]:
        say(f"  kp={r[0]} {str(r[1])[:30]} {r[2]} {str(r[3])[:40]}")
    for r in jr2[:3]:
        say(f"  kc={r[0]} {str(r[1])[:30]} {r[2]}")
    dk = list(cur.execute(
        "SELECT TOP 3 JOURNAL_ID, Zustaendig, AngelegtAm FROM dbo.JOURNAL "
        "WHERE Zustaendig LIKE ? ORDER BY AngelegtAm DESC", f"%{DOMAIN}%"))
    for r in dk:
        say(f"  JOURNAL id={r[0]} am={r[2]} {str(r[1])[:60]}")
con.close()
