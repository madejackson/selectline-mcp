"""SelectLine Outlook add-in with multi-tenant journal routing.

Mirrors the official SelectLine Outlook add-in: the ribbon button writes the
selected mail(s) as a Kontaktjournal onto the CRM address resolved from the
sender's e-mail, through the SelectLine COM connector (XFakt.App).

Multi-tenant routing: the mailbox an e-mail was received in selects the tenant
(sl_addin_tenant.json: @asera.ch -> ASERA, @thermokon.ch -> TK). If the
SelectLine client sits in another tenant, the add-in asks COM to switch; when
that is impossible it refuses to write - journaling into the wrong tenant would
corrupt CRM data.

Implemented as a Python COM server (pywin32) with IDTExtensibility2 +
IRibbonExtensibility.

  python sl_outlook_addin.py --config      # write sl_addin_tenant.json
  python sl_outlook_addin.py --probe       # Mandant/Benutzer + COM tenant methods
  python sl_outlook_addin.py --register    # register COM + Outlook add-in key
  python sl_outlook_addin.py --unregister

Register with the Python bitness that matches Outlook (usually 64-bit).
"""
import datetime as dt
import json
import os
import sys

import pythoncom
import win32com.client as wc

PROGID = "SelectLine.JournalAddin"
CLSID = "{D6E3B7C4-52A8-4E46-9C1E-7A55B7D34B0A}"
DESC = "SelectLine Kontaktjournal (multi-tenant)"

IID_IDTExtensibility2 = "{0C6EF240-30E5-11D1-AD27-00C04FB8AC8B}"
IID_IRibbonExtensibility = "{000C0064-0000-0000-C000-000000000046}"

ADDIN_KEY = r"Software\Microsoft\Office\Outlook\Addins\%s" % PROGID

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(HERE, "sl_addin_tenant.json")

DEFAULT_CONFIG = {
    "tenants": {"asera.ch": "ASERA", "thermokon.ch": "TK"},
    "default_tenant": "TK",
    "id_status": 2,            # 0-based index in KontaktStatusListe -> 'aufgenommen'
    "richtung_in": "E",        # E-Mail Kontaktart Eingang
    "richtung_out": "A",       # Ausgang
    "save_msg": True,          # save the .msg and hand its path to SelectLine (Pfad)
    "msg_dir": os.path.join(os.environ.get("LOCALAPPDATA", HERE), "SelectLineJournal"),
    "privat_kontakt": 0,
    "confirm": True,           # ask before every write
}

RIBBON_XML = """<?xml version="1.0"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/06/customui" onLoad="OnRibbonLoad">
  <tabs>
    <tab id="slTab" label="SelectLine">
      <group id="slGroup" label="Kontaktjournal">
        <button id="slJournal" label="Als Journal ablegen" size="large"
                onAction="OnJournal" getEnabled="GetEnabled"/>
        <button id="slStatus" label="Mandant / Status" size="large" onAction="OnStatus"/>
      </group>
    </tab>
  </tabs>
</customUI>"""


def _cfg() -> dict:
    cfg = dict(DEFAULT_CONFIG)
    try:
        with open(CONFIG_PATH, encoding="utf-8") as fh:
            cfg.update(json.load(fh))
    except Exception:
        pass
    return cfg


def _msg(title: str, text: str, yes: bool = False) -> bool:
    import win32gui
    MB_OK, MB_OKCANCEL, MB_TOPMOST, MB_ICONINFO, MB_ICONWARNING = 0, 2, 0x40000, 0x40, 0x30
    flags = (MB_OKCANCEL if yes else MB_OK) | MB_TOPMOST | (MB_ICONWARNING if yes else MB_ICONINFO)
    return win32gui.MessageBox(0, text[:2500], title, flags) == 6


def _safe(app, name):
    try:
        return getattr(app, name)()
    except Exception:
        return None


def _com_names(app) -> list:
    names = []
    try:
        ti = app._oleobj_.GetTypeInfo()
        for i in range(ti.GetTypeAttr()[5]):
            names.append(ti.GetNames(ti.GetFuncDesc(i)[0])[0])
    except Exception:
        pass
    return names


PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
PR_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x0E28001E"


def _smtp_of(recipient) -> str:
    try:
        v = recipient.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
        if v:
            return str(v).strip()
    except Exception:
        pass
    try:
        return str(recipient.AddressEntry.Address or "").strip()
    except Exception:
        return ""


def _account_domains(mail) -> dict:
    """Set of configured account SMTP addresses (lowercase)."""
    out = {}
    try:
        for a in mail.Application.Session.Accounts:
            addr = str(a.SmtpAddress or "").strip().lower()
            if addr:
                out[addr] = addr
    except Exception:
        pass
    return out


def _mailbox_domain(mail) -> str:
    """Domain of the mailbox this mail arrived in (recipient that is an own account)."""
    accounts = _account_domains(mail)
    try:
        for i in range(1, mail.Recipients.Count + 1):
            addr = _smtp_of(mail.Recipients.Item(i)).lower()
            if addr in accounts:
                return addr.split("@")[-1]
    except Exception:
        pass
    for addr in accounts.values():
        return addr.split("@")[-1]
    return ""


def _tenant_for(domain: str, cfg: dict) -> str:
    return cfg["tenants"].get((domain or "").lower(), cfg["default_tenant"])


def _switch_tenant(app, want: str) -> bool:
    """Try the COM tenant-switch surface; True when the client shows `want`."""
    if str(_safe(app, "Mandant") or "").upper() == want.upper():
        return True
    names = _com_names(app)
    exact = [n for n in names if n.lower() in (
        "mandantwechseln", "mandantsetzen", "mandantwaehlen", "setmandant",
        "changetenant", "settenant", "waehlemandant")]
    loose = [n for n in names if "mandant" in n.lower() and n.lower() != "mandant"]
    for name in exact + loose:
        try:
            getattr(app, name)(want)
            if str(_safe(app, "Mandant") or "").upper() == want.upper():
                return True
        except Exception:
            continue
    return str(_safe(app, "Mandant") or "").upper() == want.upper()


def _find_address(app, email: str, name: str):
    """CRM address id via SucheAdresse, sender e-mail first then display name."""
    for needle in (email, name):
        if not needle:
            continue
        try:
            lst = app.SucheAdresse(needle)
            ids = [lst.AdressID(i) for i in range(lst.Count)]
            if ids:
                return int(ids[0]), needle
        except Exception:
            continue
    return None, None


def _utc_naive(local_dt: dt.datetime) -> dt.datetime:
    """COM dates are naive local time; SelectLine stores journal Datum as UTC."""
    try:
        offset = dt.datetime.now().astimezone().utcoffset() or dt.timedelta(0)
    except Exception:
        offset = dt.timedelta(0)
    return local_dt - offset


def _is_incoming(mail) -> bool:
    accounts = _account_domains(mail)
    try:
        for i in range(1, mail.Recipients.Count + 1):
            if _smtp_of(mail.Recipients.Item(i)).lower() in accounts:
                return True
    except Exception:
        pass
    return False


def _save_msg(mail, cfg) -> str:
    try:
        d = os.path.join(cfg["msg_dir"], dt.datetime.now().strftime("%Y-%m"))
        os.makedirs(d, exist_ok=True)
        safe = "".join(c for c in str(mail.Subject)[:60] if c.isalnum() or c in "-_ ").strip()
        path = os.path.join(d, "%s-%s.msg" % (dt.datetime.now().strftime("%Y%m%d"), safe))
        mail.SaveAs(path, 9)  # olMSG
        return path
    except Exception:
        return ""


class SelectLineJournalAddin:
    _reg_clsid_ = CLSID
    _reg_progid_ = PROGID
    _reg_desc_ = DESC
    _com_interfaces_ = [pythoncom.IID_IDispatch, IID_IDTExtensibility2,
                        IID_IRibbonExtensibility]
    _public_methods_ = ["OnConnection", "OnDisconnection", "OnStartupComplete",
                        "OnAddInsUpdate", "OnShutdown", "GetCustomUI", "OnRibbonLoad",
                        "OnJournal", "OnStatus", "GetEnabled"]

    def __init__(self):
        self.application = None
        self.ribbon = None

    # ---- IDTExtensibility2 -------------------------------------------------
    def OnConnection(self, application, connectMode, addinInst, custom):
        self.application = application

    def OnDisconnection(self, removeMode, disconnectSummary):
        self.application = None

    def OnStartupComplete(self, custom):
        pass

    def OnAddInsUpdate(self, custom):
        pass

    def OnShutdown(self):
        pass

    # ---- IRibbonExtensibility ---------------------------------------------
    def GetCustomUI(self, resourceID):
        return RIBBON_XML

    def OnRibbonLoad(self, ribbon):
        self.ribbon = ribbon

    def GetEnabled(self, control):
        return True

    # ---- Ribbon actions ----------------------------------------------------
    def OnStatus(self, control):
        cfg = _cfg()
        try:
            app = wc.Dispatch("XFakt.App")
            _msg("SelectLine",
                 "Mandant: %s\nBenutzer: %s\nApplicationReady: %s\nLoginReady: %s\n\n"
                 "Mailbox -> Mandant:\n%s"
                 % (_safe(app, "Mandant"), _safe(app, "Benutzer"),
                    _safe(app, "ApplicationReady"), _safe(app, "LoginReady"),
                    "\n".join("@%s -> %s" % (d, t) for d, t in cfg["tenants"].items())))
        except Exception as e:
            _msg("SelectLine", "SelectLine-Client nicht erreichbar: %s" % str(e)[:300])

    def OnJournal(self, control):
        cfg = _cfg()
        try:
            sel = list(self.application.ActiveExplorer().Selection)
        except Exception as e:
            _msg("SelectLine", "Keine Auswahl: %s" % str(e)[:200])
            return
        mails = [m for m in sel if m.Class == 43]
        if not mails:
            _msg("SelectLine", "Keine E-Mail ausgewählt.")
            return
        try:
            app = wc.Dispatch("XFakt.App")
        except Exception as e:
            _msg("SelectLine", "XFakt.App nicht erreichbar: %s" % str(e)[:200])
            return
        if not _safe(app, "ApplicationReady"):
            _msg("SelectLine", "SelectLine-Client nicht bereit - Client starten und "
                               "in einen Mandant einloggen.")
            return
        done, skipped = [], []
        for mail in mails:
            ok, line = self._journal_one(app, mail, cfg)
            (done if ok else skipped).append(line)
        text = "Abgelegt: %d\n%s" % (len(done), "\n".join(done[:15]))
        if skipped:
            text += "\n\nÜbersprungen: %d\n%s" % (len(skipped), "\n".join(skipped[:15]))
        _msg("SelectLine Kontaktjournal", text)

    def _journal_one(self, app, mail, cfg):
        subject = str(mail.Subject or "")[:60]
        sender, name = str(mail.SenderEmailAddress or ""), str(mail.SenderName or "")
        try:
            sender = str(mail.PropertyAccessor.GetProperty(PR_SENDER_SMTP)) or sender
        except Exception:
            pass
        incoming = _is_incoming(mail)
        want = _tenant_for(_mailbox_domain(mail), cfg)
        if not _switch_tenant(app, want):
            return False, "%s: Mandant %s nicht aktiv - SelectLine auf %s setzen" % (
                subject, want, want)
        adress_id, matched = _find_address(app, sender, name)
        if adress_id is None:
            return False, "%s: keine CRM-Adresse für %s" % (subject, sender or name)
        richtung = cfg["richtung_in"] if incoming else cfg["richtung_out"]
        stamp = mail.ReceivedTime if incoming else mail.SentOn
        datum = _utc_naive(stamp)
        body = str(mail.Body or "")[:8000]
        pfad = _save_msg(mail, cfg) if cfg["save_msg"] else ""
        if cfg["confirm"]:
            if not _msg("Journal anlegen",
                        "Mandant: %s\nCRM-Adresse: %s (via %s)\nBetreff: %s\nRichtung: %s\n"
                        "Datum (UTC): %s\nDatei: %s\n\nAblegen?"
                        % (want, adress_id, matched, subject, richtung,
                           datum.strftime("%Y-%m-%d %H:%M"), pfad or "-"), yes=True):
                return False, "%s: abgebrochen" % subject
        try:
            guid = app.EMailKontaktAnlegen(int(adress_id), sender, str(mail.Subject)[:160],
                                           richtung, body, int(cfg["id_status"]),
                                           int(cfg["privat_kontakt"]), pfad, datum, False)
        except Exception as e:
            return False, "%s: COM-Fehler %s" % (subject, str(e)[:160])
        if not guid:
            return False, "%s: EMailKontaktAnlegen ohne GUID" % subject
        return True, "%s -> Adresse %s, Mandant %s, %s" % (subject, adress_id, want, guid)


# ---- registration helpers --------------------------------------------------
def _register_addin_key() -> None:
    import win32api
    import win32con
    key = win32api.RegCreateKey(win32con.HKEY_CURRENT_USER, ADDIN_KEY)
    try:
        win32api.RegSetValueEx(key, "Load", 0, win32con.REG_DWORD, 3)
        win32api.RegSetValueEx(key, "Enabled", 0, win32con.REG_DWORD, 1)
        win32api.RegSetValueEx(key, "FriendlyName", 0, win32con.REG_SZ, DESC)
        win32api.RegSetValueEx(key, "Description", 0, win32con.REG_SZ,
                               "Legt E-Mails als Kontaktjournal im passenden Mandant ab.")
    finally:
        win32api.RegCloseKey(key)


def _unregister_addin_key() -> None:
    import win32api
    import win32con
    try:
        win32api.RegDeleteKey(win32con.HKEY_CURRENT_USER, ADDIN_KEY)
    except Exception:
        pass


def _outlook_bitness() -> str:
    """Bitness of the running Outlook, used to pick the matching Python."""
    try:
        import win32com.client  # noqa: F401
        import psutil
        for p in psutil.process_iter(["name", "exe"]):
            if (p.info["name"] or "").lower() == "outlook.exe":
                return "32" if "Program Files (x86)" in (p.info["exe"] or "") else "64"
    except Exception:
        pass
    return "unknown (assume 64)"


if __name__ == "__main__":
    if "--register" in sys.argv:
        import win32com.server.register as reg
        reg.UseCommandLine(SelectLineJournalAddin)
        _register_addin_key()
        print("registered %s (%s); Outlook bitness: %s" % (PROGID, CLSID, _outlook_bitness()))
        print("restart Outlook to load the add-in")
    elif "--unregister" in sys.argv:
        import win32com.server.register as reg
        reg.UseCommandLine(SelectLineJournalAddin, unregister=True)
        _unregister_addin_key()
        print("unregistered %s" % PROGID)
    elif "--probe" in sys.argv:
        app = wc.Dispatch("XFakt.App")
        print("Mandant:", _safe(app, "Mandant"), "| Benutzer:", _safe(app, "Benutzer"),
              "| ready:", _safe(app, "ApplicationReady"))
        print("tenant methods:", [n for n in _com_names(app)
                                  if "mandant" in n.lower() or "tenant" in n.lower()][:25])
    elif "--config" in sys.argv:
        with open(CONFIG_PATH, "w", encoding="utf-8") as fh:
            json.dump(_cfg(), fh, indent=2, ensure_ascii=False)
        print("wrote", CONFIG_PATH)
    else:
        print(__doc__)
