r"""SelectLine XFakt COM server - journals (Kontakte) on EXISTING addresses.

nb03, 32-bit venv Python: ProgID XFakt.App -> CLSID {2D5F94E3-E945-11D3-939F-0080C8FA308C}
-> LocalServer32 (WOW6432Node) C:\Program Files (x86)\SelectLineSQL\AuftragCHSQL.exe.

Auth reality (measured): a spawned instance starts unauthenticated (LoginReady=False,
every property -> 0x8000FFFF) and Login() fails for every arg combo, because nb03 has no
tenant configured (no AppData\Roaming\SelectLine\sl-einstellungen.xml; registry has only
'Installation'). The already-running logged-in client registers NOTHING in the ROT (only
Outlook.Application is registered), so there is nothing to bind to. The Outlook add-in
works because it runs in-process.

Credentials: secrets.env SL_COM_MANDANT / SL_COM_PASSWORD must be a SelectLine CLIENT
user. (The MobileApi licence 'plurality' is SQL-auth-rejected and read-only, so it cannot
authenticate COM.) Writes require confirm=true.

Journal storage note: live journals are DMS archive objects (ARCHIV / ARCHIVOBJEKT /
ARCHIVOBJEKTLINK -> \\dc01\selectline$\Archiv\); CRM_KONTAKTE is legacy (latest 2014).
"""
from __future__ import annotations

import json
import os

from mcp.server.fastmcp import FastMCP
from mcp.types import ToolAnnotations

_app = None
ALLOWED = {"Betreff", "Text", "Richtung", "KontaktArtId", "KontaktStatusId",
           "KontaktDatum", "IsPrivateContact", "Label"}
SECRETS_KEYS = ("SL_COM_MANDANT", "SL_COM_USER", "SL_COM_PASSWORD")


def _secrets() -> dict:
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "secrets.env")
    out = {}
    if not os.path.exists(path):
        return out
    with open(path, encoding="utf-8", errors="replace") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


def _safe_ready(app):
    try:
        return bool(app.LoginReady())
    except Exception:
        return None


def _state(app) -> dict:
    def get(name):
        fn = getattr(app, name, None)
        try:
            return str(fn() if callable(fn) else fn)[:40]
        except Exception:
            return None
    return {"ready": _safe_ready(app), "mandant": get("Mandant"),
            "benutzer": get("Benutzer"), "sqlserver": get("SQLServer")}


def _bind_running():
    """Bind a running, logged-in SelectLine COM object from the Running Object Table."""
    global _app
    import pythoncom

    rot = pythoncom.GetRunningObjectTable()
    ctx = pythoncom.CreateBindCtx(0)
    for mk in rot.EnumRunning():
        name = mk.GetDisplayName(ctx, None)
        if "2D5F94E" not in name.upper():
            continue
        obj = rot.GetObject(mk)
        if obj is not None and _safe_ready(obj):
            import win32com.client as wc

            _app = wc.WrapPyIUnknown(obj)
            return _app
    raise RuntimeError(
        "no logged-in SelectLine COM object in the ROT (the client registers nothing "
        "there today) - use sl_com_login with a SelectLine client user instead")


def _app_instance():
    global _app
    if _app is not None:
        return _app
    try:
        return _bind_running()
    except Exception:
        pass
    s = _secrets()
    pw = s.get("SL_COM_PASSWORD", "")
    if not pw:
        raise RuntimeError(
            "not authenticated and no credentials configured - set SL_COM_MANDANT and "
            "SL_COM_PASSWORD in secrets.env (a SelectLine client user with CRM rights). "
            "The read-only MobileApi licence user cannot authenticate COM.")
    import win32com.client as wc

    app = wc.Dispatch("XFakt.App")
    if not app.Login(s.get("SL_COM_MANDANT", ""), pw):
        raise RuntimeError("Login() refused (returned False) for the configured mandant")
    _app = app
    return app


def _feldliste(app):
    import win32com.client as wc

    for meth in ("CreateFeldListe", "CreateOleFeldListe", "NeueFeldListe"):
        fn = getattr(app, meth, None)
        if fn is not None:
            try:
                return fn()
            except Exception:
                continue
    for progid in ("XFakt.FeldListe", "XFakt.FieldList"):
        try:
            return wc.Dispatch(progid)
        except Exception:
            continue
    raise RuntimeError("no FeldListe factory on XFakt.App")


def _addr(adr) -> dict:
    out = {}
    for name in ("AdressID", "AdressBK", "Firma", "Name", "EMailAdresse"):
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
    """XFakt session state (read-only) + which credential keys exist in secrets.env."""
    st = _state(_app_instance())
    s = _secrets()
    st["secrets_present"] = [k for k in SECRETS_KEYS if s.get(k)]
    return st


@mcp.tool(annotations=RO)
def sl_com_rot() -> dict:
    """List Running Object Table entries (read-only) - shows what can be bound to."""
    import pythoncom

    rot = pythoncom.GetRunningObjectTable()
    ctx = pythoncom.CreateBindCtx(0)
    names = [mk.GetDisplayName(ctx, None)[:80] for mk in rot.EnumRunning()]
    return {"n": len(names), "names": names[:10]}


@mcp.tool(annotations=WO)
def sl_com_bind_running(confirm: bool = False) -> dict:
    """Bind a running logged-in SelectLine COM object (the add-in's approach).
    Read-only; confirm acknowledges it changes the server's session."""
    if not confirm:
        return {"refused": True, "reason": "pass confirm=true to bind to the running client"}
    return {"bound": True, "state": _state(_bind_running())}


@mcp.tool(annotations=WO)
def sl_com_login(mandant: str, password: str, confirm: bool = False) -> dict:
    """Login a spawned XFakt instance via Login(Mandant, Passwort). Requires confirm=true.
    Needs a SelectLine CLIENT user - the read-only MobileApi licence cannot authenticate."""
    if not confirm:
        return {"refused": True, "reason": "write/credential op; pass confirm=true",
                "target": {"mandant": mandant}}
    import win32com.client as wc

    app = wc.Dispatch("XFakt.App")
    ok = app.Login(mandant, password)
    global _app
    _app = app
    return {"logged_in": bool(ok), "state": _state(app)}


@mcp.tool(annotations=RO)
def sl_com_find_address(email: str) -> dict:
    """Find an address by e-mail (read-only). Note: many SelectLine addresses have
    EMail NULL (e.g. Sauter Building Control ADRESS_ID 126), so prefer
    sl_com_address_by_id."""
    adr = _app_instance().SucheAdresse(email)
    return {"found": adr is not None, "address": _addr(adr) if adr else None}


@mcp.tool(annotations=RO)
def sl_com_address_by_id(adress_id: int) -> dict:
    """Find an address by AdressID (read-only)."""
    adr = _app_instance().SucheAdresseUeberId(adress_id)
    return {"found": adr is not None, "address": _addr(adr) if adr else None}


@mcp.tool(annotations=RO)
def sl_com_journal_list() -> dict:
    """Kontakt status list (read-only)."""
    kl = _app_instance().KontaktStatusListe()
    try:
        count = kl.Count
    except Exception:
        count = None
    return {"type": type(kl).__name__, "count": count,
            "members": [m for m in dir(kl) if not m.startswith("_")][:25]}


@mcp.tool(annotations=WO)
def sl_com_create_email_journal(adress_id: int, email: str, betreff: str,
                                richtung: int = 1, confirm: bool = False) -> dict:
    """Create a journal (Kontakt) on an EXISTING address from an e-mail:
    EMailKontaktAnlegen(IdAdresse, EMailAdresse, Betreff, Richtung); the journal text
    is the e-mail body. richtung 1=incoming, 2=outgoing. Requires confirm=true."""
    if not confirm:
        return {"refused": True, "reason": "write not confirmed; pass confirm=true",
                "target": {"adress_id": adress_id, "email": email, "betreff": betreff}}
    _app_instance().EMailKontaktAnlegen(adress_id, email, betreff, richtung)
    return {"created": True, "adress_id": adress_id, "betreff": betreff}


@mcp.tool(annotations=WO)
def sl_com_create_kontakt(haupt_blob_key: str, haupt_nummer: str, adress_id: int,
                          fields_json: str, confirm: bool = False) -> dict:
    """Create a journal via KontaktadresseAnlegen(HauptBlobKey, HauptNummer,
    AdressID, FeldListe). fields_json keys: Betreff, Text, Richtung, KontaktArtId,
    KontaktStatusId, KontaktDatum, IsPrivateContact, Label.
    Kontaktart ids (CRM_KONTAKTARTEN): 1=Vermerk, 2/3=Telefonat, 4=Termin.
    Requires confirm=true."""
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
    app = _app_instance()
    fl = _feldliste(app)
    added = []
    for k, v in fields.items():
        for meth in ("AddFeld", "Add", "AddField"):
            fn = getattr(fl, meth, None)
            if fn is not None:
                try:
                    fn(k, v)
                    added.append(f"{meth}({k})")
                    break
                except Exception:
                    continue
    app.KontaktadresseAnlegen(haupt_blob_key, haupt_nummer, adress_id, fl)
    return {"created": True, "adress_id": adress_id, "added": added, "fields": fields}


if __name__ == "__main__":
    mcp.run()
