"""SelectLine Outlook add-in, multi-tenant via one COM instance per tenant.

Mirrors the official SelectLine Outlook add-in: the ribbon button writes the
selected mail(s) as a Kontaktjournal onto the CRM address resolved from the
sender's e-mail, through the SelectLine COM connector (XFakt.App).

Multi-tenant design (no tenant switching in COM - the typelib exposes only
Mandant/Benutzer/ApplicationReady/LoginReady):
  * one XFakt.App COM instance per tenant, each logged in separately
  * the mailbox an e-mail was received in selects the tenant
    (sl_addin_tenant.json: @asera.ch -> ASERA, @thermokon.ch -> TK)
  * the add-in keeps both instances alive inside the Outlook process and
    writes each mail through the instance whose Mandant() matches

If an instance cannot reach its tenant, the mail is skipped with an explicit
reason - journaling into the wrong tenant would corrupt CRM data.

  python sl_outlook_addin.py --config      # write sl_addin_tenant.json
  python sl_outlook_addin.py --probe       # show both instances + tenant
  python sl_outlook_addin.py --register    # register COM + Outlook add-in key
  python sl_outlook_addin.py --unregister

Register with the Python bitness that matches Outlook.
"""
import datetime as dt
import json
import os
import sys
import time

# When hosted inside Office (Click-to-Run), pythoncom/win32com are not on the
# embedded interpreter's sys.path. Register them before import.
if "win32com" not in sys.modules:
    for _extra in (
        os.path.join(os.environ.get("LOCALAPPDATA", ""),
                     "Programs", "Python", "Python312", "Lib", "site-packages"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""),
                     "Programs", "Python", "Python312"),
    ):
        if _extra and os.path.isdir(_extra) and _extra not in sys.path:
            sys.path.insert(0, _extra)

import pythoncom
import win32com.client as wc
try:
    import sl_journal_dedup as _dedup
except Exception:      # missing module -> no dedup, journaling still works
    _dedup = None

PROGID = "SelectLine.JournalAddin"
CLSID = "{D6E3B7C4-52A8-4E46-9C1E-7A55B7D34B0A}"
DESC = "SelectLine Kontaktjournal (multi-tenant)"

IID_IDTExtensibility2 = "{0C6EF240-30E5-11D1-AD27-00C04FB8AC8B}"
IID_IRibbonExtensibility = "{000C0064-0000-0000-C000-000000000046}"

ADDIN_KEY = r"Software\Microsoft\Office\Outlook\Addins\%s" % PROGID

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)   # sl_journal_dedup, tenants.json live next to this file
CONFIG_PATH = os.path.join(HERE, "sl_addin_tenant.json")
SECRETS_PATH = os.path.join(HERE, "secrets.env")

DEFAULT_CONFIG = {
    "tenants": {"asera.ch": "ASERA", "thermokon.ch": "TK"},
    "default_tenant": "TK",
    "tenant_login": {
        "ASERA": {"user_env": "ASERA_USER", "password_env": "ASERA_PASSWORD",
                  "fallback_user_env": "SL_USER", "fallback_password_env": "SL_PASSWORD"},
        "TK": {"user_env": "TK_USER", "password_env": "TK_PASSWORD",
               "fallback_user_env": "SL_USER", "fallback_password_env": "SL_PASSWORD"},
    },
    "ready_timeout_s": 20,
    "auto_takeover": True,       # close other tenants' clients to reach this one
    "spool_drain_seconds": 300,  # work queued rows through, tenant by tenant
    "id_status": 2,            # 0-based index in KontaktStatusListe -> 'aufgenommen'
    "richtung_in": "E",        # E-Mail Kontaktart Eingang
    "richtung_out": "A",       # Ausgang
    "save_msg": True,          # save the .msg and hand its path to SelectLine (Pfad)
    "msg_dir": os.path.join(os.environ.get("LOCALAPPDATA", HERE), "SelectLineJournal"),
    "privat_kontakt": 0,
    "confirm": False,          # write without asking
    "auto_read": True,         # journal a mail when it is opened/read
    "spool_dir": os.path.join(os.environ.get("LOCALAPPDATA", HERE), "SelectLineJournal"),
}

RIBBON_XML = """<?xml version="1.0"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/06/customui" onLoad="OnRibbonLoad">
  <tabs>
    <tab id="slTab" label="SelectLine">
      <group id="slGroup" label="Kontaktjournal">
        <button id="slJournal" label="Als Journal ablegen" size="large"
                onAction="OnJournal" getEnabled="GetEnabled"/>
        <button id="slInstances" label="Instanzen starten" size="large"
                onAction="OnStartInstances" getEnabled="GetEnabled"/>
        <button id="slStatus" label="Mandant / Status" size="large" onAction="OnStatus"/>
      </group>
    </tab>
  </tabs>
</customUI>"""

# tenant -> live XFakt.App instance (kept alive for the Outlook session)
INSTANCES: dict = {}


def _cfg() -> dict:
    cfg = dict(DEFAULT_CONFIG)
    try:
        with open(CONFIG_PATH, encoding="utf-8") as fh:
            cfg.update(json.load(fh))
    except Exception:
        pass
    # Portable paths: config may use %LOCALAPPDATA% so one file works on any
    # client. Expandvars leaves concrete paths (nb03) untouched.
    for k, v in cfg.items():
        if isinstance(v, str):
            cfg[k] = os.path.expandvars(v)
    return cfg


def _secrets() -> dict:
    out = {}
    try:
        with open(SECRETS_PATH, encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip().strip('"').strip("'")
    except Exception:
        pass
    for k, v in os.environ.items():
        out.setdefault(k, v)
    return out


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


PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
PR_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x0E28001E"
PR_STORE_ENTRYID = "http://schemas.microsoft.com/mapi/proptag/0x0FFA0102"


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


def _store_smtp(mail) -> str:
    """SMTP address of the store the mail physically lives in, if resolvable."""
    try:
        entry = mail.PropertyAccessor.GetProperty(PR_STORE_ENTRYID)
        store = mail.Application.Session.GetStoreFromEntryID(entry)
        try:
            addr = str(store.ExchangeAccount.SmtpAddress or "")
        except Exception:
            addr = ""
        if not addr:
            addr = str(store.DisplayName or "")
        return addr.strip().lower()
    except Exception:
        return ""


def _folder_root_name(obj) -> str:
    """Name of the store root folder an item lives in (its SMTP address)."""
    def _parent(f):
        try:
            return f.GetParent()
        except Exception:
            try:
                return f.Parent
            except Exception:
                return None

    folder = None
    for getter in ("Folder", "Parent"):
        try:
            folder = getattr(obj, getter)
            if folder is not None:
                break
        except Exception:
            folder = None
    seen = 0
    while folder is not None and seen < 40:
        parent = _parent(folder)
        if parent is None:
            try:
                return str(folder.Name).strip()
            except Exception:
                return ""
        if _parent(parent) is None:
            # parent is the MAPI root ('Outlook'); folder is the store root.
            try:
                return str(folder.Name).strip()
            except Exception:
                return ""
        folder = parent
        seen += 1
    return ""


def _mailbox_domain(mail) -> str:
    """Domain of the mailbox this mail arrived in.

    Order: item's store root folder (its name is the SMTP address), a recipient
    that is an own account, the store entry id, then any configured account.
    """
    accounts = _account_domains(mail)
    root = _folder_root_name(mail)
    if "@" in root:
        low = root.lower()
        if not accounts or low in accounts:
            return low.split("@")[-1]
    try:
        for i in range(1, mail.Recipients.Count + 1):
            r = _smtp_of(mail.Recipients.Item(i)).lower()
            if r in accounts:
                return r.split("@")[-1]
    except Exception:
        pass
    addr = _store_smtp(mail)
    if addr and "@" in addr:
        return addr.split("@")[-1]
    for a in accounts.values():
        if "@" in a:
            return a.split("@")[-1]
    return ""


def _tenant_for(domain: str, cfg: dict) -> str:
    return cfg["tenants"].get((domain or "").lower(), cfg["default_tenant"])


def _is_incoming(mail) -> bool:
    accounts = _account_domains(mail)
    try:
        for i in range(1, mail.Recipients.Count + 1):
            if _smtp_of(mail.Recipients.Item(i)).lower() in accounts:
                return True
    except Exception:
        pass
    return False


def _utc_naive(local_dt: dt.datetime) -> dt.datetime:
    """COM dates are naive local time; SelectLine stores journal Datum as UTC."""
    try:
        offset = dt.datetime.now().astimezone().utcoffset() or dt.timedelta(0)
    except Exception:
        offset = dt.timedelta(0)
    return local_dt - offset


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


def _entry_id(mail) -> str:
    """Outlook EntryID - stable identity of the mail, the dedup key."""
    try:
        return str(mail.EntryID)
    except Exception:
        return ""


def _spool_dir(cfg: dict) -> str:
    return cfg.get("spool_dir") or cfg["msg_dir"]


def _spool_path(cfg: dict, tenant: str) -> str:
    d = _spool_dir(cfg)
    return os.path.join(d, "journal_spool_%s.jsonl" % (tenant or "?").upper())


def _spool_append(cfg: dict, tenant: str, row: dict) -> str:
    """Queue a journal for a tenant whose client is not active."""
    path = _spool_path(cfg, tenant)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "a", encoding="utf-8") as fh:
        fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    return path


def _spool_flush(cfg: dict, tenant: str, app, addin) -> list:
    """Write queued rows for the tenant that is now active. Ledger-checked, so
    a row already journaled is dropped, never duplicated."""
    path = _spool_path(cfg, tenant)
    if not os.path.exists(path):
        return []
    rows, kept = [], []
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if line:
                try:
                    rows.append(json.loads(line))
                except ValueError:
                    pass
    if not rows:
        return []
    out, survivors = [], []
    for row in rows:
        ok, line = addin._journal_payload(row, cfg, app)
        (out if ok else survivors).append(line)
    try:
        with open(path, "w", encoding="utf-8") as fh:
            for row in survivors:
                fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    except OSError:
        pass
    return out


def _journal_payload(row: dict, cfg: dict, app):
    """Write one prepared journal request (from the spool) through COM."""
    subject = str(row.get("subject") or "")[:60]
    try:
        datum = dt.datetime.fromisoformat(row["datum"])
    except Exception:
        datum = _utc_naive(dt.datetime.now())
    if _dedup is not None and _dedup.seen_ledger(cfg, row["tenant"], row.get("entry_id", ""),
                                                 row["richtung"]):
        return True, "%s: bereits abgelegt (Spool)" % subject
    if not row.get("adress_id"):
        adress_id, _ = _find_address(app, str(row.get("email") or ""), str(row.get("name") or ""))
        if adress_id is None:
            return False, "%s: keine CRM-Adresse für %s" % (subject, row.get("email"))
        row["adress_id"] = adress_id
    existing = _dedup.seen_db(row["tenant"], row.get("adress_id"), str(row.get("subject") or ""), datum)
    if existing:
        return True, "%s: Journal existiert schon (%s)" % (subject, existing)
    try:
        guid = app.EMailKontaktAnlegen(int(row["adress_id"]), str(row.get("email") or ""),
                                       str(row.get("subject") or "")[:160], row["richtung"],
                                       str(row.get("body") or "")[:8000], int(cfg["id_status"]),
                                       int(cfg["privat_kontakt"]), str(row.get("pfad") or ""),
                                       datum, False)
    except Exception as e:
        return False, "%s: COM-Fehler %s" % (subject, str(e)[:160])
    if not guid:
        return False, "%s: EMailKontaktAnlegen ohne GUID" % subject
    _dedup.record(cfg, row["tenant"], row.get("entry_id", ""), row["richtung"], guid,
                  row["adress_id"], str(row.get("subject") or ""))
    return True, "%s -> Adresse %s, Mandant %s, %s" % (subject, row["adress_id"], row["tenant"], guid)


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


# ---- instances: one XFakt.App per tenant -----------------------------------
def _login_credentials(cfg: dict, want: str, sec: dict):
    spec = cfg["tenant_login"].get(want.upper(), {})
    user = sec.get(spec.get("user_env", "")) or sec.get(spec.get("fallback_user_env", ""))
    pw = sec.get(spec.get("password_env", "")) or sec.get(
        spec.get("fallback_password_env", ""))
    return user, pw


CLIENT_EXE = "AuftragCHSQL.exe"
CLIENT_DIR = r"C:\Program Files (x86)\SelectLineSQL"
_NO_WINDOW = getattr(__import__("subprocess"), "CREATE_NO_WINDOW", 0)
TAKEOVER_COOLDOWN = 120.0
_takeover_fail: dict = {}


def _log(text: str) -> None:
    """Append to the add-in log. No console, no child process - Outlook owns
    the desktop; a spawned shell would flash a terminal window."""
    d = DEFAULT_CONFIG["msg_dir"]
    try:
        os.makedirs(d, exist_ok=True)
        with open(os.path.join(d, "addin.log"), "a", encoding="utf-8") as fh:
            fh.write("%s %s\n" % (dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), text))
    except OSError:
        pass


def _client_processes() -> list:
    """[(pid, tenant_alias)] for running SelectLine clients.

    tasklist gives the processes; the tenant comes from the client window title
    ('Auftrag Asera AG [ASERA]', 'Auftrag - Thermokon ... [TK]'), which is also
    proof the login finished. Alias '' means 'running, no titled window yet'
    (starting up) - such processes are never killed by a takeover.
    """
    import ctypes
    import ctypes.wintypes
    import re
    import subprocess
    try:
        res = subprocess.run(["tasklist", "/FI", "IMAGENAME eq %s" % CLIENT_EXE,
                              "/FO", "CSV", "/NH"], capture_output=True, text=True,
                             timeout=25, creationflags=_NO_WINDOW)
    except Exception as e:
        _log("client prozesse: %s" % str(e)[:120])
        return []
    pids = []
    for line in res.stdout.splitlines():
        parts = line.split('","')
        if len(parts) >= 2 and parts[0].strip('"') == CLIENT_EXE \
                and parts[1].strip().isdigit():
            pids.append(int(parts[1].strip()))
    if not pids:
        return []
    tenants = {}
    try:
        user32 = ctypes.windll.user32
        EnumWindows = user32.EnumWindows
        EnumWindows.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        EnumWindows.restype = ctypes.c_bool
        cb_type = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_int, ctypes.c_void_p)

        def visit(hwnd, _ctx):
            buf = ctypes.create_unicode_buffer(256)
            user32.GetWindowTextW(hwnd, buf, 256)
            m = re.search(r"\[([A-Za-z0-9_]+)\]\s*$", buf.value or "")
            if m:
                pid = ctypes.wintypes.DWORD()
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                tenants[pid.value] = m.group(1).upper()
            return True

        EnumWindows(cb_type(visit), 0)
    except Exception as e:
        _log("client fenstertitel: %s" % str(e)[:120])
    return [(pid, tenants.get(pid, "")) for pid in pids]


def _kill_client(pid: int) -> bool:
    import subprocess
    try:
        subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                       text=True, timeout=25, creationflags=_NO_WINDOW)
        return True
    except Exception as e:
        _log("client kill %d: %s" % (pid, str(e)[:120]))
        return False


def _launch_client(alias: str) -> bool:
    """Start the client for one tenant (no window from our process, detached)."""
    import subprocess
    exe = os.path.join(CLIENT_DIR, CLIENT_EXE)
    if not os.path.exists(exe):
        _log("client exe fehlt: %s" % exe)
        return False
    try:
        subprocess.Popen([exe, "M:%s" % alias], cwd=CLIENT_DIR,
                         creationflags=subprocess.DETACHED_PROCESS
                         | subprocess.CREATE_NEW_PROCESS_GROUP)
        _log("client gestartet: M:%s" % alias)
        return True
    except Exception as e:
        _log("client start M:%s: %s" % (alias, str(e)[:120]))
        return False


def _known_aliases(cfg: dict) -> set:
    """Tenant codes the config knows - the only titles a takeover may act on."""
    return {t.upper() for t in set(cfg["tenants"].values()) | {cfg["default_tenant"]}}


def _make_tenant_active(want: str, cfg: dict):
    """Ensure the ONLY running client serves `want`, so COM activation binds to
    it. Returns the aliases of clients we closed (for restoration later).

    One client process registers one COM session, and Dispatch('XFakt.App')
    cannot choose which one - with two tenants running, one is unreachable.
    Making the wanted tenant the single client is what makes the station
    genuinely multi-tenant; the closed clients are restarted afterwards.
    """
    want = want.upper()
    known = _known_aliases(cfg)
    procs = _client_processes()
    # Only clients we can positively identify as a configured tenant are
    # closed; a client whose window is still untitled ('starting') is left alone.
    others = [(pid, alias) for pid, alias in procs
              if alias in known and alias != want]
    mine = [pid for pid, alias in procs if alias == want]
    closed = []
    for pid, alias in others:
        if _kill_client(pid):
            closed.append(alias)
            _log("client geschlossen: %s (pid %d) fuer Mandant %s" % (alias, pid, want))
    if not mine:
        _launch_client(want)
    return closed


def _restore_clients(aliases: list) -> None:
    """Restart clients the takeover closed, so the user keeps their sessions."""
    for alias in sorted(set(a for a in aliases if a)):
        _launch_client(alias)


def _attach(want: str, cfg: dict):
    """Activate XFakt.App, wait ready, log in, verify Mandant == want."""
    sec = _secrets()
    try:
        app = wc.Dispatch("XFakt.App")
    except Exception as e:
        return None, "Dispatch XFakt.App fehlgeschlagen: %s" % str(e)[:160]
    deadline = time.time() + cfg["ready_timeout_s"]
    ready = False
    while time.time() < deadline:
        if _safe(app, "ApplicationReady") is True:
            ready = True
            break
        time.sleep(1.5)
    if not ready:
        return None, ("SelectLine-Client nicht bereit innerhalb %ds (laufende Clients: %s)"
                      % (cfg["ready_timeout_s"], _client_processes() or "keine"))
    mandant = str(_safe(app, "Mandant") or "").strip().upper()
    if mandant != want.upper():
        return None, ("COM-Sitzung dient Mandant %s, nicht %s" % (mandant or "?", want))
    user, pw = _login_credentials(cfg, want, sec)
    if _safe(app, "LoginReady") is True:
        return app, None
    if not user:
        return None, "Keine Zugangsdaten fuer Mandant %s (secrets.env)" % want
    forms = [(user, pw), ("%s\\%s" % (want, user), pw), (user.lower(), pw)]
    for args in forms:
        try:
            ok = app.Login(*args)
        except Exception:
            ok = False
        if ok and str(_safe(app, "Mandant") or "").strip().upper() == want.upper():
            return app, None
    if str(_safe(app, "Mandant") or "").strip().upper() == want.upper():
        return app, None
    return None, ("Login fuer Mandant %s fehlgeschlagen (Client zeigt %s)"
                  % (want, str(_safe(app, "Mandant") or "?")))


def _spawn(want: str, cfg: dict):
    """Kept for callers: plain attach without touching other tenants' clients."""
    return _attach(want, cfg)


def _warm_instance(want: str, cfg: dict) -> None:
    app, err, _closed = _instance_for(want, cfg)
    _log("%s: %s" % (want, err or "online (Benutzer %s)" % _safe(app, "Benutzer")))


def _instance_for(want: str, cfg: dict, takeover: bool = False):
    """Live instance for one tenant.

    Returns (app, error, closed_aliases). takeover=True closes other tenants'
    clients (and restarts them after the caller is done) so the wanted tenant
    becomes reachable - the live journal path uses takeover=False and spools.
    """
    want = want.upper()
    app = INSTANCES.get(want)
    if app is not None and _safe(app, "ApplicationReady") is True \
            and str(_safe(app, "Mandant") or "").strip().upper() == want:
        return app, None, []
    INSTANCES.pop(want, None)
    app, err = _attach(want, cfg)
    if app is not None:
        INSTANCES[want] = app
        return app, None, []
    closed = []
    if takeover:
        stamp, msg = _takeover_fail.get(want, (0.0, ""))
        if time.time() - stamp < TAKEOVER_COOLDOWN:
            return None, "Takeover-Cooldown: %s" % msg, []
        closed = _make_tenant_active(want, cfg)
        deadline = time.time() + cfg["ready_timeout_s"]
        while time.time() < deadline:
            app, err = _attach(want, cfg)
            if app is not None:
                break
            time.sleep(2.0)
        if app is None:
            _takeover_fail[want] = (time.time(), err or "?")
            return None, err, closed
        INSTANCES[want] = app
        _takeover_fail.pop(want, None)
        return app, None, closed
    return None, err, []


def drain_spools(cfg: dict, addin) -> list:
    """Journal queued rows for every tenant that has them.

    Each tenant's spool is worked while that tenant is the only client running
    (takeover), then the other tenants' clients are restarted. Ledger/SELECT
    dedup keeps this idempotent, so a failed run leaves the rows queued.
    """
    out = []
    for want in sorted(set(cfg["tenants"].values()) | {cfg["default_tenant"]}):
        path = _spool_path(cfg, want)
        if not os.path.exists(path):
            continue
        with open(path, encoding="utf-8") as fh:
            n = sum(1 for line in fh if line.strip())
        if not n:
            continue
        app, err, closed = _instance_for(want, cfg, takeover=True)
        if app is None:
            out.append("Spool %s: %s (%d Zeilen)" % (want, err, n))
            _restore_clients(closed)
            continue
        flushed = _spool_flush(cfg, want, app, addin)
        out.append("Spool %s: %d abgelegt" % (want, len(flushed)))
        _restore_clients(closed)
    return out


def _status_lines(cfg: dict) -> str:
    lines = []
    for want in sorted(set(cfg["tenants"].values()) | {cfg["default_tenant"]}):
        app = INSTANCES.get(want.upper())
        if app is None:
            lines.append("%s: keine Instanz" % want)
        else:
            lines.append("%s: Mandant=%s Benutzer=%s ready=%s" %
                         (want, _safe(app, "Mandant"), _safe(app, "Benutzer"),
                          _safe(app, "ApplicationReady")))
    procs = _client_processes()
    lines.append("Clients: %s" % (", ".join("pid%s=%s" % (pid, alias or "?")
                                            for pid, alias in procs) or "keine"))
    for tenant in sorted(set(cfg["tenants"].values()) | {cfg["default_tenant"]}):
        try:
            with open(_spool_path(cfg, tenant), encoding="utf-8") as fh:
                n = sum(1 for line in fh if line.strip())
        except OSError:
            n = 0
        lines.append("Spool %s: %d" % (tenant, n))
    return "\n".join(lines)


class SelectLineJournalAddin:
    _reg_clsid_ = CLSID
    _reg_progid_ = PROGID
    _reg_desc_ = DESC
    _com_interfaces_ = [pythoncom.IID_IDispatch, IID_IDTExtensibility2,
                        IID_IRibbonExtensibility]
    _public_methods_ = ["OnConnection", "OnDisconnection", "OnStartupComplete",
                        "OnAddInsUpdate", "OnShutdown", "GetCustomUI", "OnRibbonLoad",
                        "OnJournal", "OnStatus", "OnStartInstances", "GetEnabled"]

    def __init__(self):
        self.application = None
        self.ribbon = None

    # ---- IDTExtensibility2 -------------------------------------------------
    def OnConnection(self, application, connectMode, addinInst, custom):
        self.application = application
        _log("OnConnection mode=%s addin=%s" % (connectMode, addinInst))

    def OnDisconnection(self, removeMode, disconnectSummary):
        self.application = None
        INSTANCES.clear()

    def OnStartupComplete(self, custom):
        """Warm the default tenant's connection when Outlook starts.

        One-shot, in a worker thread so Outlook's startup is never blocked.
        Exactly one tenant can own the COM session (activating the other closes
        its client), so this primes tenants.json 'default' only. Journaling a
        mail of a foreign tenant establishes that connection at that moment.
        """
        import threading

        cfg = _cfg()
        want = cfg["default_tenant"]
        _log("OnStartupComplete: priming %s" % want)
        threading.Thread(target=_warm_instance, args=(want, cfg),
                         daemon=True).start()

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
    def OnStartInstances(self, control):
        cfg = _cfg()
        report = []
        for want in sorted(set(cfg["tenants"].values())):
            app, err, _closed = _instance_for(want, cfg)
            report.append("%s: %s" % (want, err or "online (Benutzer %s)" %
                                      _safe(app, "Benutzer")))
        _msg("SelectLine Instanzen", "\n".join(report))

    def OnStatus(self, control):
        cfg = _cfg()
        text = _status_lines(cfg) + "\n\nMailbox -> Mandant:\n" + \
            "\n".join("@%s -> %s" % (d, t) for d, t in cfg["tenants"].items())
        _msg("SelectLine", text)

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
        done, skipped = [], []
        for mail in mails:
            ok, line = self._journal_one(mail, cfg)
            (done if ok else skipped).append(line)
        text = "Abgelegt: %d\n%s" % (len(done), "\n".join(done[:15]))
        if skipped:
            text += "\n\nÜbersprungen: %d\n%s" % (len(skipped), "\n".join(skipped[:15]))
        _msg("SelectLine Kontaktjournal", text)

    def _journal_one(self, mail, cfg):
        subject = str(mail.Subject or "")[:60]
        sender, name = str(mail.SenderEmailAddress or ""), str(mail.SenderName or "")
        try:
            sender = str(mail.PropertyAccessor.GetProperty(PR_SENDER_SMTP)) or sender
        except Exception:
            pass
        want = _tenant_for(_mailbox_domain(mail), cfg)
        incoming = _is_incoming(mail)
        richtung = cfg["richtung_in"] if incoming else cfg["richtung_out"]
        stamp = mail.ReceivedTime if incoming else mail.SentOn
        datum = _utc_naive(stamp)
        entry = _entry_id(mail)
        if _dedup is not None and entry:
            hit = _dedup.seen_ledger(cfg, want, entry, richtung)
            if hit:
                return True, "%s: bereits abgelegt (%s, %s)" % (
                    subject, hit.get("guid") or "?", hit.get("ts", "")[:10])
        app, err, closed = _instance_for(want, cfg, takeover=cfg.get("auto_takeover", True))
        if app is None:
            # Tenant client not active (and takeover did not yield it): queue it.
            if closed:
                _restore_clients(closed)
                closed = []
            row = {"tenant": want, "entry_id": entry, "richtung": richtung,
                   "subject": str(mail.Subject or "")[:160], "email": sender,
                   "body": str(mail.Body or "")[:8000], "datum": datum.isoformat(),
                   "pfad": _save_msg(mail, cfg) if cfg["save_msg"] else "",
                   "adress_id": None}
            path = _spool_append(cfg, want, row)
            return True, "%s: vorgemerkt für %s (%s)" % (subject, want, path)
        flushed = _spool_flush(cfg, want, app, self)
        adress_id, matched = _find_address(app, sender, name)
        if adress_id is None:
            return False, "%s: keine CRM-Adresse für %s (Mandant %s)" % (
                subject, sender or name, want)
        if _dedup is not None:
            existing = _dedup.seen_db(want, adress_id, str(mail.Subject or ""), datum)
            if existing:
                return True, "%s: Journal existiert schon (JOURNAL_ID %s)" % (subject, existing)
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
            if closed:
                _restore_clients(closed)
            return False, "%s: COM-Fehler %s" % (subject, str(e)[:160])
        if not guid:
            if closed:
                _restore_clients(closed)
            return False, "%s: EMailKontaktAnlegen ohne GUID" % subject
        if _dedup is not None:
            _dedup.record(cfg, want, entry, richtung, guid, adress_id, str(mail.Subject or ""))
        line = "%s -> Adresse %s, Mandant %s, %s" % (subject, adress_id, want, guid)
        if flushed:
            line += "\n+ Spool %s: %s" % (want, "; ".join(flushed[:6]))
        if closed:
            _restore_clients(closed)
        return True, line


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


if __name__ == "__main__":
    if "--register" in sys.argv:
        import win32com.server.register as reg
        reg.UseCommandLine(SelectLineJournalAddin)
        _register_addin_key()
        print("registered %s (%s)" % (PROGID, CLSID))
        print("restart Outlook to load the add-in")
    elif "--unregister" in sys.argv:
        import win32com.server.register as reg
        reg.UseCommandLine(SelectLineJournalAddin, unregister=True)
        _unregister_addin_key()
        print("unregistered %s" % PROGID)
    elif "--probe" in sys.argv:
        cfg = _cfg()
        for want in sorted(set(cfg["tenants"].values())):
            app, err = _instance_for(want, cfg)
            print("%s: %s" % (want, err or "ready, Benutzer=%s" % _safe(app, "Benutzer")))
        print(_status_lines(cfg))
    elif "--config" in sys.argv:
        with open(CONFIG_PATH, "w", encoding="utf-8") as fh:
            json.dump(_cfg(), fh, indent=2, ensure_ascii=False)
        print("wrote", CONFIG_PATH)
    else:
        print(__doc__)
