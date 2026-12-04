r"""SelectLine XFakt COM server - creates journals (Kontakte) on existing addresses.

Runs on nb03 only (device MCP). Reverse-engineered from the SelectLine Outlook
add-in (Interop.XFakt.dll, registered ProgID XFakt.App -> LocalServer32
C:\Program Files (x86)\SelectLineSQL\AuftragCHSQL.exe).

Sequence the add-in uses:
  app = Dispatch("XFakt.App")          # spawns its own AuftraagCHSQL instance
  app.Login(Name, Passwort)            # client credentials, NOT the MobileApi user
  app.LoginReady() -> True ; app.Mandant() -> tenant
  adr = app.SucheAdresseUeberId(AdressID) / app.SucheAdresse(email)
  app.EMailKontaktAnlegen(IdAdresse, EMailAdresse, Betreff, Richtung, KontaktArtId,
                         KontaktStatusId, KontaktText)          # journal on address
  app.KontaktadresseAnlegen(HauptBlobKey, HauptNummer, AdressID, FieldList)
  app.KontaktStatusListe()                                        # journal list

Write tools require confirm=true; without it nothing is sent.
Credentials come from secrets.env keys SL_COM_USER / SL_COM_PASSWORD.
"""
from __future__ import annotations

import json
import os
import sys

from mcp.server.fastmcp import FastMCP, ToolAnnotations

ALLOWED = {"Betreff", "Text", "Richtung", "KontaktArtId", "KontaktStatusId",
           "KontaktDatum", "IsPrivateContact", "Label", "StatusId"}
_app = None


def _secrets() -> dict:
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "secrets.env")
    out = {}
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


def _app_instance():
    global _app
    if _app is not None:
        return _app
    import win32com.client as wc  # device-only dependency

    s = _secrets()
    app = wc.Dispatch("XFakt.App")
    app.Login(s["SL_COM_USER"], s["SL_COM_PASSWORD"])
    if not app.LoginReady():
        raise RuntimeError("XFakt.App login did not complete (LoginReady=False)")
    _app = app
    return _app


def _addr_fields(adr) -> dict:
    out = {}
    for name in ("AdressID", "AdressBK", "Name", "EMailAdresse", "EMailAdresse2"):
        try:
            out[name] = getattr(adr, name)
        except Exception:
            out[name] = None
    return out


mcp = FastMCP("selectline-com")
RO = ToolAnnotations(readOnlyHint=True, openWorldHint=True)
WO = ToolAnnotations(readOnlyHint=False, openWorldHint=True, idempotentHint=False)


@mcp.tool(annotations=RO)
def sl_com_status() -> dict:
    """XFakt COM session state: tenant, readiness (read-only). Logs in on first call."""
    app = _app_instance()
    return {"login": "ok", "ready": bool(app.LoginReady()), "mandant": str(app.Mandant())}


@mcp.tool(annotations=RO)
def sl_com_find_address(email: str) -> dict:
    """Look up an address by e-mail (read-only). Returns AdressID/BK/Name."""
    app = _app_instance()
    adr = app.SucheAdresse(email)
    return {"found": adr is not None, "address": _addr_fields(adr) if adr else None}


@mcp.tool(annotations=RO)
def sl_com_address_by_id(adress_id: int) -> dict:
    """Look up an address by AdressID (read-only)."""
    app = _app_instance()
    adr = app.SucheAdresseUeberId(adress_id)
    return {"found": adr is not None, "address": _addr_fields(adr) if adr else None}


@mcp.tool(annotations=RO)
def sl_com_journal_list() -> dict:
    """Journal (Kontakt) status list (read-only)."""
    app = _app_instance()
    kl = app.KontaktStatusListe()
    mem = [m for m in dir(kl) if not m.startswith("_")]
    count = None
    try:
        count = kl.Count
    except Exception:
        pass
    return {"type": type(kl).__name__, "count": count, "members": mem[:25]}


@mcp.tool(annotations=WO)
def sl_com_create_email_journal(adress_id: int, email: str, betreff: str,
                                text: str, richtung: int = 1,
                                kontakt_art_id: int = 1, kontakt_status_id: int = 1,
                                confirm: bool = False) -> dict:
    """Create a journal (Kontakt) on an EXISTING address via XFakt COM.

    adress_id/email/betreff/text are required; richtung 1=incoming/2=outgoing;
    kontakt_art_id from CRM_KONTAKTARTEN; kontakt_status_id from statuses.
    Requires confirm=true; without it nothing is written.
    """
    if not confirm:
        return {"refused": True, "reason": "write not confirmed; pass confirm=true",
                "target": {"adress_id": adress_id, "email": email, "betreff": betreff}}
    app = _app_instance()
    app.EMailKontaktAnlegen(adress_id, email, betreff, richtung,
                            kontakt_art_id, kontakt_status_id, text)
    return {"created": True, "adress_id": adress_id, "betreff": betreff}


@mcp.tool(annotations=WO)
def sl_com_create_kontakt(haupt_blob_key: str, haupt_nummer: str, adress_id: int,
                          fields_json: str, confirm: bool = False) -> dict:
    """Create a journal via KontaktadresseAnlegen(HauptBlobKey, HauptNummer,
    AdressID, FieldList). fields_json keys: Betreff, Text, Richtung, KontaktArtId,
    KontaktStatusId, KontaktDatum, IsPrivateContact, Label, StatusId.
    Requires confirm=true; without it nothing is written.
    """
    if not confirm:
        return {"refused": True, "reason": "write not confirmed; pass confirm=true",
                "target": {"haupt_blob_key": haupt_blob_key, "haupt_nummer": haupt_nummer,
                           "adress_id": adress_id}}
    try:
        fields = json.loads(fields_json)
    except json.JSONDecodeError as exc:
        raise ValueError(f"fields_json must be JSON: {exc}") from exc
    if not isinstance(fields, dict) or not fields:
        raise ValueError("fields_json must be a non-empty JSON object")
    bad = [k for k in fields if k not in ALLOWED]
    if bad:
        raise ValueError(f"unsupported field(s) {bad}; allowed {sorted(ALLOWED)}")
    import win32com.client as wc

    app = _app_instance()
    fl = wc.Dispatch("XFakt.FeldListe")
    for k, v in fields.items():
        fl.AddFeld(k, v)
    app.KontaktadresseAnlegen(haupt_blob_key, haupt_nummer, adress_id, fl)
    return {"created": True, "adress_id": adress_id, "fields": fields}


if __name__ == "__main__":
    mcp.run()
