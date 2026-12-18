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
import re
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
    "auto_takeover": False,      # killing clients does NOT rebind the session
    "auto_switch": True,         # drain switches the Mandant with GetMandant
    "switch_timeout_s": 90,      # how long to wait for the switch to settle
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


def _dead_letter(cfg: dict, row: dict, why: str) -> None:
    """Move a row that can never be journaled (no CRM address for the sender)
    out of the spool. Keeping it would keep the tray icon orange forever and
    the queue would grow on every drain."""
    path = os.path.join(cfg["spool_dir"], "journal_dead.jsonl")
    entry = dict(row)
    entry["why"] = str(why)[:200]
    entry["ts"] = dt.datetime.now(dt.timezone.utc).isoformat()
    try:
        with open(path, "a", encoding="utf-8") as fh:
            fh.write(json.dumps(entry, ensure_ascii=False) + "\n")
    except OSError:
        pass


def _spool_purge_junk(cfg: dict, tenant: str) -> int:
    """Rewrite a spool keeping only parseable rows; dead-letter the rest.

    The old bug wrote human messages back into the spool, so the file held
    lines like '"AW: x: keine CRM-Adresse fur y"' that can never be journaled
    and kept the tray counter amber forever. Runs in drain_spools, i.e. even
    when the session serves another tenant and no flush happens."""
    path = _spool_path(cfg, tenant)
    if not os.path.exists(path):
        return 0
    keep, junk = [], 0
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                row = json.loads(line)
            except ValueError:
                junk += 1
                continue
            if isinstance(row, dict):
                keep.append(row)
            else:
                junk += 1
    if junk:
        _dead_letter(cfg, {"tenant": tenant}, "%d unlesbare Zeilen" % junk)
        _log("spool %s: %d unlesbare Zeilen verworfen" % (tenant, junk))
        with open(path, "w", encoding="utf-8") as fh:
            for row in keep:
                fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    return junk


def _spool_flush(cfg: dict, tenant: str, app, addin) -> list:
    """Write queued rows for the tenant that is now active. Ledger-checked, so
    a row already journaled is dropped, never duplicated. Rows whose sender has
    no CRM address go to journal_dead.jsonl - they are unresolvable, retrying
    them keeps the queue and the tray warning alive."""
    path = _spool_path(cfg, tenant)
    if not os.path.exists(path):
        return []
    rows = []
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                row = json.loads(line)
            except ValueError:
                continue
            if isinstance(row, dict):
                rows.append(row)
    if not rows:
        return []
    out, survivors = [], []
    for row in rows:
        ok, line = _journal_payload(row, cfg, app)
        if ok:
            out.append(line)
        elif "keine CRM-Adresse" in line:
            _dead_letter(cfg, row, line)
            out.append("%s: unverlaufbar, nach journal_dead.jsonl" % line[:80])
        else:
            survivors.append(row)
    try:
        with open(path, "w", encoding="utf-8") as fh:
            for row in survivors:
                fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    except OSError:
        pass
    return out


NOISE_SENDERS = ("notifications@stripe.com", "no.reply@resi.cc", "mailer-daemon",
                 "postmaster")
NOISE_DN = "/O=EXCHANGELABS", "/o=ExchangeLabs"


def _is_noise(email: str) -> bool:
    """Exchange internal DN senders and system newsletters are not contacts."""
    e = (email or "").strip()
    if not e:
        return True
    low = e.lower()
    if low.startswith(NOISE_DN):
        return True
    return any(n in low for n in NOISE_SENDERS)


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


# ---- tenant sessions: reuse the proven sl_com_mcp / sl_tenants machinery ----
# ---- tenant sessions: the sl_com_mcp / sl_tenants machinery -----------------
CLIENT_EXE = "AuftragCHSQL.exe"
_TENANTS = None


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


def _tenant_libs():
    """sl_tenants (client/tenant facts) + sl_com_mcp._connect (session binding).

    Proven on nb03: one COM session is registered by the SelectLine add-in with
    the client that is logged in, and it serves exactly one Mandant. Killing
    other tenants' client processes does NOT move it (verified 2026-12-17:
    session kept reporting Mandant=TK with only ASERA clients running), so a
    station must never force it - it binds what exists and queues the rest.
    """
    global _TENANTS
    if _TENANTS is None:
        if HERE not in sys.path:
            sys.path.insert(0, HERE)
        import sl_com_mcp
        import sl_tenants
        _TENANTS = (sl_tenants, sl_com_mcp._connect)
    return _TENANTS


def _tasklist_pids(exe: str) -> list:
    """PIDs of `exe` from tasklist CSV - no pywin32/tenant-lib dependency, so a
    broken sl_tenants import can never look like 'no client is running'."""
    import csv
    import subprocess
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq %s" % exe,
                              "/FO", "CSV", "/NH"],
                             capture_output=True, text=True, timeout=15,
                             creationflags=_NO_WINDOW)
        rows = list(csv.reader(out.stdout.splitlines()))
        return [int(r[1]) for r in rows if len(r) > 1 and r[0].lower() == exe.lower()]
    except Exception as e:
        _log("tasklist %s: %s" % (exe, str(e)[:120]))
        return []


def _window_tenants() -> dict:
    """{pid: alias} from client window titles ('Auftrag - Asera AG [ASERA]')."""
    import ctypes
    import ctypes.wintypes as wt
    user32 = ctypes.windll.user32
    CB = ctypes.WINFUNCTYPE(ctypes.c_bool, wt.HWND, wt.LPARAM)
    found = {}

    def cb(hwnd, _lparam):
        try:
            pid = wt.DWORD()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            text = ctypes.create_unicode_buffer(256)
            user32.GetWindowTextW(hwnd, text, 256)
            title = text.value or ""
            if "Auftrag" in title:
                m = re.search(r"\[([A-Za-z0-9_]+)\]\s*$", title)
                if m:
                    found[pid.value] = m.group(1).upper()
        except Exception:
            pass
        return True

    try:
        user32.EnumWindows.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        user32.EnumWindows.restype = ctypes.c_bool
        user32.EnumWindows(CB, 0)
    except Exception as e:
        _log("fenstertitel: %s" % str(e)[:120])
    return found


def _client_processes() -> list:
    """[(pid, tenant_alias)] of running clients. Never empty on an internal
    error: tasklist is the floor, the tenant lib and window titles only add the
    alias. A false 'no client running' made the station launch extra clients."""
    pids = _tasklist_pids(CLIENT_EXE)
    if not pids:
        return []
    alias_by_pid = {}
    try:
        t, _connect = _tenant_libs()
        for c in t.running_clients(CLIENT_EXE):
            a = (c.get("mandant_arg") or "").upper()
            if a:
                alias_by_pid[c["pid"]] = a
    except Exception as e:
        _log("client prozesse: %s" % str(e)[:120])
    alias_by_pid.update(_window_tenants())
    return [(pid, alias_by_pid.get(pid, "")) for pid in pids]


def _attach(want: str, cfg: dict):
    """Bind the COM session serving `want`; launches that tenant's client if
    no client is running at all. Raises nothing - returns (app, error)."""
    _t, connect = _tenant_libs()
    try:
        return connect(want, timeout=int(cfg["ready_timeout_s"]), take_over=False), None
    except Exception as e:
        return None, str(e)[:220]


def _spawn(want: str, cfg: dict):
    """Kept for callers of the old signature."""
    return _attach(want, cfg)


def _warm_instance(want: str, cfg: dict) -> None:
    app, err = _attach(want, cfg)
    _log("%s: %s" % (want, err or "online (Benutzer %s)" % _safe(app, "Benutzer")))


def _instance_for(want: str, cfg: dict):
    """Live instance for one tenant: (app, error, tenant_the_session_serves).

    The error for a foreign tenant names the Mandant the session DOES serve -
    that is what the spool row and the tray status show, so the queue is
    self-explanatory instead of a silent 'client not active'.
    """
    want = want.upper()
    app = INSTANCES.get(want)
    if app is not None and _safe(app, "ApplicationReady") is True \
            and str(_safe(app, "Mandant") or "").strip().upper() == want:
        return app, None, want
    INSTANCES.pop(want, None)
    app, err = _attach(want, cfg)
    if app is not None:
        INSTANCES[want] = app
        return app, None, want
    serving = ""
    try:
        t, _connect = _tenant_libs()
        serving = t.Pool(_tenant_cfg(), _secrets()).active()
    except Exception:
        pass
    return None, err, serving


def _tenant_cfg() -> dict:
    try:
        t, _connect = _tenant_libs()
        return t.load()
    except Exception:
        return {}


def _spool_drop_noise(cfg: dict, tenant: str) -> int:
    """Drop queued rows whose sender is a system address (Exchange DN, Stripe,
    newsletters). They are not CRM contacts, so keeping them would make the
    queue grow forever. Returns the number of dropped rows."""
    path = _spool_path(cfg, tenant)
    if not os.path.exists(path):
        return 0
    rows, keep = [], []
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                row = json.loads(line)
            except ValueError:
                continue
            if isinstance(row, dict):
                rows.append(row)
    for row in rows:
        if not isinstance(row, dict):
            continue
        if _is_noise(str(row.get("email") or "")):
            continue
        keep.append(row)
    dropped = len(rows) - len(keep)
    if dropped:
        with open(path, "w", encoding="utf-8") as fh:
            for row in keep:
                fh.write(json.dumps(row, ensure_ascii=False) + "\n")
        _log("spool %s: %d Systemabsender verworfen" % (tenant, dropped))
    return dropped


def drain_spools(cfg: dict, addin) -> list:
    """Journal queued rows for every tenant, switching the session on demand.

    A tenant whose rows are queued gets the silent Mandant switch
    (`GetMandant`, no user interaction); rows for the tenant the session served
    before are left queued and the queue drains on the next run. Nothing here
    kills a client.
    """
    out = []
    tenants = sorted(set(cfg["tenants"].values()) | {cfg["default_tenant"]})
    for want in tenants:
        path = _spool_path(cfg, want)
        if not os.path.exists(path):
            continue
        with open(path, encoding="utf-8") as fh:
            n = sum(1 for line in fh if line.strip())
        if not n:
            continue
        junk = _spool_purge_junk(cfg, want)
        if junk:
            out.append("Spool %s: %d unlesbare Zeilen verworfen" % (want, junk))
            with open(path, encoding="utf-8") as fh:
                n = sum(1 for line in fh if line.strip())
            if not n:
                continue
        dropped = _spool_drop_noise(cfg, want)
        if dropped:
            out.append("Spool %s: %d Systemabsender verworfen" % (want, dropped))
            with open(path, encoding="utf-8") as fh:
                n = sum(1 for line in fh if line.strip())
            if not n:
                continue
        app, err, serving = _instance_for(want, cfg)
        if app is None and cfg.get("auto_switch", True):
            served, msg = _switch_session(want, cfg)
            _log("drain switch %s: %s" % (want, msg))
            out.append("Sitzungswechsel: %s" % msg)
            app, err, serving = _instance_for(want, cfg)
        if app is None:
            out.append("Spool %s: %d Zeilen warten (Sitzung dient %s)"
                       % (want, n, serving or "?"))
            continue
        flushed = _spool_flush(cfg, want, app, addin)
        out.append("Spool %s: %d abgelegt" % (want, len(flushed)))
    return out


MODULE_SERVICE = "SelectLine.ModuleService.exe"
CLIENT_DIR = r"C:\Program Files (x86)\SelectLineSQL"
_NO_WINDOW = getattr(__import__("subprocess"), "CREATE_NO_WINDOW", 0)
SWITCH_TIMEOUT_SECONDS = 90


_SESSION_APP = None


def _session_mandant() -> str:
    """Mandant the COM session serves right now.

    NEVER Dispatch("XFakt.App") here: its CLSID is registered as a LocalServer
    (the client exe), so a fresh Dispatch launches a client process - polling it
    per second spawned a pile of SelectLine clients (the 'loading window' the
    user reported). This reuses the one connection the tenant lib established,
    and Pool.attach() refuses Dispatch while NO client process runs, so a poll
    can never spawn a window."""
    global _SESSION_APP
    for app in INSTANCES.values():
        m = str(_safe(app, "Mandant") or "").strip().upper()
        if m:
            return m
    if _SESSION_APP is None:
        try:
            _t, connect = _tenant_libs()
            _SESSION_APP = connect("", timeout=20, take_over=False)
        except Exception as e:
            _log("session-app: %s" % str(e)[:140])
            return ""
    return str(_safe(_SESSION_APP, "Mandant") or "").strip().upper()


def _get_mandant_blocking(want: str, cfg: dict) -> None:
    """Call GetMandant on the calling thread. It is modal and blocks until the
    Mandant selection completes, so it runs on its own STA thread."""
    import pythoncom
    pythoncom.CoInitialize()
    try:
        app = _tenant_libs()[1]("", timeout=int(cfg["ready_timeout_s"]), take_over=False)
        app.GetMandant(want, 1)
    finally:
        pythoncom.CoUninitialize()


def _kill(pid: int) -> None:
    try:
        import subprocess
        subprocess.run(["taskkill", "/PID", str(pid), "/F"],
                       capture_output=True, timeout=20, creationflags=_NO_WINDOW)
    except Exception as e:
        _log("taskkill %s: %s" % (pid, str(e)[:120]))


_LAST_SWITCH = {}          # alias -> unix ts, cooldown against switch spam
SWITCH_COOLDOWN_S = 600    # a tenant that cannot be served is not retried per drain


def _switch_session(want: str, cfg: dict) -> tuple:
    """Move the COM session to one Mandant WITHOUT touching the user's windows.

    Rules (user, 2026-12-18): running SelectLine windows are DETECTED and the
    COM session is bound to them; a client is launched ONLY when no window for
    that tenant exists; NOTHING is ever killed. The silent lever proven on nb03
    is `GetMandant(want, 1)` - it moves the session by itself (measured:
    'Start/Stop VerbindeMandant' per tenant, modal per call, no dialog).

    The old takeover killed foreign clients and the ModuleService proxy: that
    closed the user's ERP windows and spawned fresh login/loading windows, and
    the session still did not move. Removed.

    Returns (served, message). Runs on the station's STA action thread.
    """
    want = want.upper()
    now = _session_mandant()
    if now == want:
        return want, "%s ist bereits aktiv" % want
    last = _LAST_SWITCH.get(want, 0.0)
    if time.time() - last < SWITCH_COOLDOWN_S:
        return (now or ""), ("Wechsel nach %s in Pause (letzter Versuch %ds her; "
                             "Sitzung dient %s)"
                             % (want, int(time.time() - last), now or "?"))
    _LAST_SWITCH[want] = time.time()
    global _SESSION_APP
    _SESSION_APP = None
    msgs = []

    # 1) A window for the tenant already runs: bind COM to it, no launching.
    app, err, serving = _instance_for(want, cfg)
    if app is not None:
        _SESSION_APP = app
        msgs.append("%s: Fenster verbunden (Benutzer %s)"
                    % (want, _safe(app, "Benutzer")))
        return want, " | ".join(msgs)

    # 2) No window for the tenant: start one (own window, user's untouched).
    if not any(a == want for _p, a in _client_processes()):
        if _launch_visible(want):
            msgs.append("Client %s gestartet (kein Fenster vorhanden)" % want)
            deadline = time.time() + float(cfg.get("switch_timeout_s",
                                                   SWITCH_TIMEOUT_SECONDS))
            while time.time() < deadline:
                app, err, serving = _instance_for(want, cfg)
                if app is not None:
                    _SESSION_APP = app
                    msgs.append("Sitzung dient jetzt %s" % want)
                    return want, " | ".join(msgs)
                time.sleep(2.0)
            msgs.append("Client %s gestartet, nicht verbunden (%s)"
                        % (want, (err or "?")[:120]))
            return (_session_mandant() or ""), " | ".join(msgs)
        msgs.append("Client %s nicht gestartet (Cooldown oder Fenster ohne Mandant)"
                    % want)

    # 3) A window exists but the session serves another tenant: move it
    #    silently with GetMandant. It is modal, so run it on its own STA thread.
    try:
        _get_mandant_blocking(want, cfg)
        msgs.append("GetMandant(%s) ausgefuehrt" % want)
    except Exception as e:
        msgs.append("GetMandant %s fehlgeschlagen: %s" % (want, str(e)[:140]))
    deadline = time.time() + float(cfg.get("switch_timeout_s", SWITCH_TIMEOUT_SECONDS))
    while time.time() < deadline:
        served = _session_mandant()
        if served == want:
            msgs.append("Sitzung dient jetzt %s" % want)
            return want, " | ".join(msgs)
        time.sleep(3.0)
    msgs.append("Wechsel nach %s nicht bestaetigt (Sitzung dient %s)"
                % (want, _session_mandant() or "?"))
    return (_session_mandant() or ""), " | ".join(msgs)


def _known_aliases(cfg: dict) -> set:
    """Tenant codes the config knows - the only clients a switch may close."""
    return {t.upper() for t in set(cfg["tenants"].values()) | {cfg["default_tenant"]}}


_LAST_LAUNCH = {}          # alias -> unix ts, cooldown against duplicate clients
LAUNCH_COOLDOWN_S = 120


def _launch_visible(alias: str) -> bool:
    """CreateProcessW with lpDesktop='winsta0\\Default' so the client gets the
    interactive desktop (a detached spawn from a service session shows no UI -
    that is why earlier M:ASERA launches looked like 'no client')."""
    import ctypes
    exe = os.path.join(CLIENT_DIR, CLIENT_EXE)
    if not os.path.exists(exe):
        _log("client exe fehlt: %s" % exe)
        return False

    # Only ever launch a client that is not running already. tasklist is the
    # authority; an alias we cannot read is treated as 'running' so a scan
    # failure never produces a duplicate client.
    procs = _client_processes()
    for pid, a in procs:
        if a == alias.upper():
            _log("client %s laeuft bereits (pid %s) - kein Start" % (alias, pid))
            return False
        if not a:
            _log("client pid %s ohne Mandant-Titel - kein Start von %s" % (pid, alias))
            return False
    now = time.time()
    if now - _LAST_LAUNCH.get(alias.upper(), 0) < LAUNCH_COOLDOWN_S:
        _log("client %s:Cooldown %ds - kein Start" % (alias, LAUNCH_COOLDOWN_S))
        return False
    _LAST_LAUNCH[alias.upper()] = now

    class SI(ctypes.Structure):
        _fields_ = [("cb", ctypes.c_ulong), ("lpReserved", ctypes.c_wchar_p),
                    ("lpDesktop", ctypes.c_wchar_p), ("lpTitle", ctypes.c_wchar_p),
                    ("dwX", ctypes.c_ulong), ("dwY", ctypes.c_ulong),
                    ("dwXSize", ctypes.c_ulong), ("dwYSize", ctypes.c_ulong),
                    ("dwXCountChars", ctypes.c_ulong), ("dwYCountChars", ctypes.c_ulong),
                    ("dwFillAttribute", ctypes.c_ulong), ("dwFlags", ctypes.c_ulong),
                    ("wShowWindow", ctypes.c_ushort), ("cbReserved2", ctypes.c_ushort),
                    ("lpReserved2", ctypes.c_void_p), ("hStdInput", ctypes.c_void_p),
                    ("hStdOutput", ctypes.c_void_p), ("hStdError", ctypes.c_void_p)]

    class PI(ctypes.Structure):
        _fields_ = [("hProcess", ctypes.c_void_p), ("hThread", ctypes.c_void_p),
                    ("dwProcessId", ctypes.c_ulong), ("dwThreadId", ctypes.c_ulong)]

    si = SI()
    si.cb = ctypes.sizeof(SI)
    si.lpDesktop = "winsta0\\Default"
    si.dwFlags = 0x1
    si.wShowWindow = 1
    pi = PI()
    ok = ctypes.windll.kernel32.CreateProcessW(
        None, '"%s" M:%s' % (exe, alias), None, None, False, 0, None, CLIENT_DIR,
        ctypes.byref(si), ctypes.byref(pi))
    _log("client sichtbar gestartet: M:%s ok=%s pid=%s" % (alias, bool(ok), pi.dwProcessId))
    return bool(ok)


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
            app, err, _serving = _instance_for(want, cfg)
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
        app, err, serving = _instance_for(want, cfg)
        if app is None:
            if _is_noise(sender):
                return True, "%s: Systemabsender, nicht abgelegt" % subject
            # The COM session serves another Mandant: queue it with the reason,
            # and drain_spools writes it when that session becomes available.
            row = {"tenant": want, "entry_id": entry, "richtung": richtung,
                   "subject": str(mail.Subject or "")[:160], "email": sender,
                   "body": str(mail.Body or "")[:8000], "datum": datum.isoformat(),
                   "pfad": _save_msg(mail, cfg) if cfg["save_msg"] else "",
                   "adress_id": None, "waiting_for": want,
                   "session_serves": serving or "?"}
            path = _spool_append(cfg, want, row)
            return True, "%s: vorgemerkt fuer %s (Sitzung dient %s) - %s" % (
                subject, want, serving or "?", path)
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
            return False, "%s: COM-Fehler %s" % (subject, str(e)[:160])
        if not guid:
            return False, "%s: EMailKontaktAnlegen ohne GUID" % subject
        if _dedup is not None:
            _dedup.record(cfg, want, entry, richtung, guid, adress_id, str(mail.Subject or ""))
        line = "%s -> Adresse %s, Mandant %s, %s" % (subject, adress_id, want, guid)
        if flushed:
            line += "\n+ Spool %s: %s" % (want, "; ".join(flushed[:6]))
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
