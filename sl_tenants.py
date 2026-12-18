r"""SelectLine tenant layer: one Mandant per client process, spool for the rest.

Verified on nb03 (2026-12-11/14): XFakt.App is a LocalServer32 COM server and
COM activation always binds the FIRST registered client process - two running
clients both report Mandant() = TK. There is no API to pick an instance, and
IApp has no tenant switch (Login(Name,Passwort), LoginReady(), Mandant(),
Benutzer(), SQLServer only). So a COM session can serve exactly one tenant: the
one the client process is logged into.

Consequences for this MCP server:
  - Detect the ACTIVE tenant from app.Mandant(); never assume it.
  - Route SQL to that tenant's own database (SL_MTK / SL_MASERA).
  - A mail whose mailbox belongs to a different tenant must NOT be journalized
    here - CRM data would land in the wrong Mandant. It is spooled as JSONL and
    flushed when that tenant's client is the active one.

Mailbox -> tenant mapping mirrors the vendor add-in config
(\\dc01\selectline$\SL\SYSTEM\<MANDANT>\Outlookmara.ini), see tenants.json.

Hard rule unchanged: SELECT-only SQL; all writes go through COM.
"""
from __future__ import annotations

import json
import os
import subprocess
import time

HERE = os.path.dirname(os.path.abspath(__file__))
TENANTS_FILE = os.path.join(HERE, "tenants.json")

CLIENT_EXE = os.environ.get(
    "SL_CLIENT_EXE", r"C:\Program Files (x86)\SelectLineSQL\AuftragChSQL.exe"
)
CLIENT_EXE_NAME = "AuftragChSQL.exe"

DEFAULT_SQL = (
    "DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
    "Database={db};Trusted_Connection=yes;"
)
DB_PLACEHOLDER = "{db}"


class TenantNotActive(Exception):
    """Requested tenant is not the client's logged-in tenant.

    Carries the tenant that IS active, so the caller can spool instead of
    writing into the wrong Mandant.
    """

    def __init__(self, want: str, active: str, detail: str = ""):
        super().__init__(
            "mandant %r is not active (client session is %r)%s"
            % (want, active, " - " + detail if detail else "")
        )
        self.want = want
        self.active = active


def load() -> dict:
    """tenants.json. Missing/broken file -> single-tenant fallback (compatible)."""
    try:
        with open(TENANTS_FILE, encoding="utf-8-sig") as fh:
            cfg = json.load(fh)
    except (OSError, ValueError):
        cfg = {}
    cfg.setdefault("default", "")
    cfg.setdefault("sql_template", DEFAULT_SQL)
    cfg.setdefault("tenants", {})
    cfg.setdefault("accounts", {})
    cfg.setdefault("spool_dir", os.path.join(HERE, "spool"))
    return cfg


def aliases(cfg: dict) -> list[str]:
    return list(cfg["tenants"].keys())


def resolve(cfg: dict, alias: str = "") -> str:
    """Alias, '' -> default, case-insensitive; also accepts com_aliases."""
    alias = (alias or "").strip()
    if not alias:
        alias = cfg.get("default") or ""
    if not alias:
        return ""
    tenants = cfg["tenants"]
    if alias in tenants:
        return alias
    for key, spec in tenants.items():
        if key.lower() == alias.lower():
            return key
        for a in spec.get("com_aliases") or []:
            if a.lower() == alias.lower():
                return key
    raise ValueError("unknown mandant %r - configured: %s"
                     % (alias, ", ".join(tenants) or "none"))


def matches(cfg: dict, alias: str, mandant_value: str) -> bool:
    """True if the client's Mandant() string belongs to tenant alias.

    Empty alias means 'no tenant requested' -> always True.
    """
    alias = (alias or "").strip()
    if not alias:
        return True
    alias = resolve(cfg, alias)
    got = (mandant_value or "").strip().lower()
    spec = cfg["tenants"].get(alias) or {}
    names = [alias] + list(spec.get("com_aliases") or [])
    return got in [n.strip().lower() for n in names]


def sql_connect(cfg: dict, alias: str) -> str:
    """ODBC string for the tenant's own database; '' -> caller falls back."""
    spec = cfg["tenants"].get(resolve(cfg, alias)) or {}
    db = spec.get("db")
    if not db:
        return ""
    return cfg["sql_template"].replace(DB_PLACEHOLDER, db)


def tenant_for_email(cfg: dict, email: str) -> str:
    """Tenant of a mailbox address (longest match wins: full address > domain)."""
    e = (email or "").strip().lower()
    if "@" not in e:
        return ""
    domain = e.split("@", 1)[1]
    best = ""
    best_len = -1
    for pat, alias in cfg["accounts"].items():
        p = pat.strip().lower()
        if p == e:
            return alias
        key = p[1:] if p.startswith("@") else p
        if key == domain and len(p) > best_len:
            best, best_len = alias, len(p)
    return best


class SessionStale(RuntimeError):
    """COM session is dead: dc01 answers 'HTTP 401 - Die SessionId ist nicht
    vorhanden oder ungültig' (PUT /api/SessionManagement/SessionInformation/
    ComLicences). Verified nb03 2026-12-14: after closing the client that owned
    the session, Dispatch('XFakt.App') returns an object whose Mandant() raises
    this, and launching a fresh client does NOT revive it. The add-in registers
    the session with the logged-in client, so restarting Outlook recovers it."""


def _is_stale_session(exc: Exception) -> bool:
    text = str(exc)
    return "SessionId" in text or "ComLicences" in text


def spool_path(cfg: dict, tenant: str) -> str:
    d = cfg.get("spool_dir") or os.path.join(HERE, "spool")
    return os.path.join(d, "journal_spool_%s.jsonl" % (tenant or "?").upper())


def spool_append(cfg: dict, tenant: str, row: dict) -> str:
    """Park a mail journal request for a tenant that is not active."""
    path = spool_path(cfg, tenant)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "a", encoding="utf-8") as fh:
        fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    return path


def spool_read(cfg: dict, tenant: str) -> list:
    path = spool_path(cfg, tenant)
    if not os.path.exists(path):
        return []
    rows = []
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if line:
                try:
                    rows.append(json.loads(line))
                except ValueError:
                    pass
    return rows


def spool_take(cfg: dict, tenant: str) -> list:
    """Pop all queued rows (truncate the file). Call right before flushing."""
    rows = spool_read(cfg, tenant)
    path = spool_path(cfg, tenant)
    if rows and os.path.exists(path):
        os.remove(path)
    return rows


def com_server_path() -> str:
    """The exe COM activation launches for 'XFakt.App' (HKCR Clsid -> CLSID\\
    LocalServer32). Verified nb03: 'C:\\PROGRA~2\\SELECT~1\\AUFTRA~1.EXE' - the
    client itself. Consequence: Dispatch('XFakt.App') can spawn a client with no
    M: argument, which opens the login dialog and blocks activation. Never call
    Dispatch when no logged-in client is registered."""
    try:
        import winreg
    except ImportError:
        return ""          # not Windows (CI): nothing to report

    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "XFakt.App\\Clsid") as k:
            clsid = winreg.QueryValue(k, None)
    except OSError:
        return ""
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for sub in (r"SOFTWARE\Classes\CLSID\%s\LocalServer32" % clsid,
                    r"SOFTWARE\Wow6432Node\Classes\CLSID\%s\LocalServer32" % clsid):
            try:
                with winreg.OpenKey(root, sub) as k:
                    return winreg.QueryValue(k, None)
            except OSError:
                continue
    return ""


def window_tenants() -> dict[int, str]:
    """pid -> tenant, read from the client window title.

    Verified nb03 2026-12-14: the client window is
    'Auftrag - Asera AG [ASERA]' / 'Auftrag - Thermokon Sensortechnik Schweiz
    AG [TK]' - the bracketed code is the tenant AND proof of a finished login.
    Stronger than the launch argument (an argless client is classified too).
    """
    import ctypes
    import ctypes.wintypes
    import re

    user32 = ctypes.windll.user32
    found: dict[int, str] = {}
    cb_type = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_int, ctypes.c_void_p)

    def cb(hwnd, _ctx):
        buf = ctypes.create_unicode_buffer(256)
        user32.GetWindowTextW(hwnd, buf, 256)
        m = re.search(r"\[([A-Za-z0-9_]+)\]\s*$", buf.value or "")
        if m:
            pid = ctypes.wintypes.DWORD()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if pid.value:
                found[pid.value] = m.group(1).upper()
        return True

    try:
        user32.EnumWindows(cb_type(cb), 0)
    except Exception:
        return {}          # non-interactive station / headless: titles unusable
    return found


def _no_window() -> int:
    """CREATE_NO_WINDOW, 0 on non-Windows. Stops console children (tasklist,
    powershell, taskkill) from flashing a terminal window when this module
    runs under pythonw."""
    return getattr(subprocess, "CREATE_NO_WINDOW", 0)


def running_clients(exe_name: str = CLIENT_EXE_NAME) -> list[dict]:
    """Running client processes with their tenant (launch arg, else window title).

    Evidence nb03 2026-12-14: the vendor launches a tenant client with the
    argument `M:<MANDANT>` ('AuftragChSQL.exe M:ASERA'); a client launched
    without it picks the tenant in the login dialog, so its tenant comes from
    the window title.
    """
    out = subprocess.run(
        ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command",
         'Get-CimInstance Win32_Process -Filter "Name=\'%s\'" | '
         'ForEach-Object { "$($_.ProcessId)|$($_.CommandLine)" }' % exe_name],
        capture_output=True, text=True, creationflags=_no_window()).stdout
    titles = window_tenants()
    procs = []
    for line in out.splitlines():
        pid, _, cmd = line.partition("|")
        cmd = cmd.strip()
        if not cmd:
            continue
        pid_i = int(pid.strip() or 0)
        arg = ""
        for tok in cmd.split()[1:]:
            if tok.upper().startswith("M:"):
                arg = tok[2:]
        procs.append({"pid": pid_i, "mandant_arg": arg,
                      "title_mandant": titles.get(pid_i, ""),
                      "mandant": arg.upper() or titles.get(pid_i, ""),
                      "cmd": cmd[:200]})
    return procs


def client_pids(exe_name: str = CLIENT_EXE_NAME) -> list[int]:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq %s" % exe_name,
                          "/FO", "CSV", "/NH"],
                         capture_output=True, text=True,
                         creationflags=_no_window()).stdout
    pids = []
    for line in out.splitlines():
        parts = line.split('","')
        if len(parts) >= 2:
            try:
                pids.append(int(parts[1]))
            except ValueError:
                pass
    return pids


def launch(cfg: dict, alias: str) -> dict:
    """Start a client for a tenant. Needs tenants.json launch_args; without them
    the client opens its login dialog and the user picks the tenant.

    The vendor switch is `M:<MANDANT>` (verified nb03: the ASERA client runs as
    'AuftragChSQL.exe M:ASERA'), so launch_args normally are ["M:<alias>"].
    """
    alias = resolve(cfg, alias)
    spec = cfg["tenants"].get(alias) or {}
    args = list(spec.get("launch_args") or ["M:%s" % alias])
    env = dict(os.environ)
    env.update(spec.get("env") or {})
    subprocess.Popen([CLIENT_EXE] + args, cwd=os.path.dirname(CLIENT_EXE), env=env)
    return {"started": True, "mandant": alias, "args": args}


def kill_pid(pid: int) -> bool:
    out = subprocess.run(["taskkill", "/PID", str(int(pid)), "/F"],
                         capture_output=True, text=True,
                         creationflags=_no_window())
    return out.returncode == 0


def wait_for_client(alias: str, timeout: int = 40) -> dict:
    """Poll until a client process with M:<alias> is running."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        for p in running_clients():
            if p["mandant_arg"].upper() == alias.upper():
                return p
        time.sleep(1.5)
    raise RuntimeError("no client process with M:%s appeared within %ds "
                       "(login dialog blocked? license? network?)" % (alias, timeout))


def discover_args(cfg: dict) -> dict:
    """Running clients with their `M:<MANDANT>` argument + the exe path.

    The vendor switch was verified on nb03 (2026-12-14):
    'AuftragChSQL.exe M:ASERA' starts the ASERA tenant client; without the
    argument the client opens its login dialog.
    """
    return {"running": running_clients(cfg.get("exe_name", CLIENT_EXE_NAME)),
            "exe": CLIENT_EXE, "exists": os.path.exists(CLIENT_EXE),
            "launch_template": ["M:<ALIAS>"]}


def _safe(app, name):
    try:
        return bool(getattr(app, name)())
    except Exception:
        return None


def _str(app, name):
    try:
        return str(getattr(app, name)())[:40]
    except Exception:
        return None


class Pool:
    """COM sessions keyed by the tenant the client is logged into.

    COM activation cannot select an instance, so `connect(alias)` verifies the
    binding and raises TenantNotActive when the client sits in another tenant.
    `active()` reports the tenant that IS reachable right now.
    """

    def __init__(self, cfg: dict, secrets: dict, connect_timeout: int = 25):
        self.cfg = cfg
        self.secrets = secrets
        self.timeout = connect_timeout
        self.apps: dict[str, object] = {}
        self.login_ok: dict[str, bool] = {}
        self.failure: dict[str, tuple[float, str]] = {}

    def _dispatch(self):
        import win32com.client as wc

        return wc.Dispatch("XFakt.App")

    def _no_client(self) -> bool:
        """True when NO client process runs.

        XFakt.App is registered as LocalServer32 (the client exe), so a
        Dispatch with no client running LAUNCHES one - a visible login window
        that blocks modally. Polling paths (active(), _session_mandant()) hit
        this every cycle and piled up client windows on nb03 (user report
        2026-12-18). Spawning is only ever allowed through launch()/
        ensure_launch(), an explicit call with an alias.
        """
        try:
            if running_clients():
                return False
        except Exception:
            pass
        try:
            return not client_pids()
        except Exception:
            return False

    def _wait_ready(self, app) -> bool:
        deadline = time.time() + self.timeout
        while time.time() < deadline:
            if _safe(app, "ApplicationReady") is True:
                return True
            time.sleep(1.0)
        return False

    def _login(self, app) -> bool:
        if _safe(app, "LoginReady") is True:
            # Already authenticated. Login() would open a modal dialog that
            # freezes the client UI (and the device channel).
            return True
        try:
            return bool(app.Login(self.secrets.get("SL_USER", ""),
                                  self.secrets.get("SL_PASSWORD", "")))
        except Exception as exc:
            raise RuntimeError("Login failed: %s" % str(exc)[:200]) from exc

    def attach(self):
        """Attach + log in to whatever client is registered. Cached per tenant.

        Mandant() is called unprotected: it proxies to dc01 with the COM
        SessionId, so its 401 is the live proof that the session is dead.
        """
        if self._no_client():
            raise RuntimeError(
                "no SelectLine client is running - the COM session cannot be "
                "attached. A client is NOT started here (Dispatch would open a "
                "login window): call sl_start_client/sl_ensure_mandant with the "
                "tenant alias to start one explicitly.")
        app = self._dispatch()
        if not self._wait_ready(app):
            running = client_pids()
            raise RuntimeError(
                "XFakt.App did not become ApplicationReady within %ds "
                "(client processes running: %s). Start the client and log into a "
                "tenant." % (self.timeout, running or "none"))
        if not self._login(app):
            raise RuntimeError("Login refused by the client session")
        try:
            tenant = str(app.Mandant()).strip()
        except Exception as exc:
            if _is_stale_session(exc):
                raise SessionStale(
                    "COM session is dead (dc01: SessionId invalid). Clients of "
                    "tenants: %s. The session is registered by the Outlook add-in "
                    "with the logged-in client - restart Outlook to re-register "
                    "it." % [(p["pid"], p["mandant"] or "?")
                             for p in running_clients()]) from exc
            raise
        self.apps[tenant.upper()] = app
        self.login_ok[tenant.upper()] = True
        return app, tenant

    def active(self) -> str:
        """Tenant alias the current COM session serves, '' if none reachable."""
        app, mandant = self.attach()
        try:
            return resolve(self.cfg, mandant)
        except ValueError:
            return mandant

    def connect(self, alias: str = "", enforce: bool = True):
        """COM session for a tenant.

        alias='' means 'whatever the client is logged into' - no enforcement,
        used when the caller does not know the tenant. With an alias the binding
        is verified: a client on another tenant raises TenantNotActive so the
        caller spools instead of writing into the wrong Mandant.
        """
        if not alias:
            app, _ = self.attach()
            return app
        alias = resolve(self.cfg, alias)
        cached = self.apps.get(alias.upper())
        if cached is not None and self.login_ok.get(alias.upper()):
            return cached
        stamp, msg = self.failure.get(alias, (0.0, ""))
        if time.time() - stamp < 45:
            raise RuntimeError(msg)
        try:
            app, mandant = self.attach()
        except SessionStale:
            # a dead session is not a tenant mismatch: report it, do not cool down
            self.apps.pop(alias.upper(), None)
            self.login_ok.pop(alias.upper(), None)
            raise
        except Exception as exc:
            self.failure[alias] = (time.time(), str(exc)[:400])
            self.apps.pop(alias.upper(), None)
            self.login_ok.pop(alias.upper(), None)
            raise
        if enforce and not matches(self.cfg, alias, mandant):
            self.failure[alias] = (time.time(),
                                   "mandant %s not active (client is %s)" % (alias, mandant))
            raise TenantNotActive(alias, mandant)
        self.apps[alias.upper()] = app
        self.login_ok[alias.upper()] = True
        self.failure.pop(alias, None)
        return app

    def is_logged_in(self, app) -> bool:
        """True when this session authenticated against its own tenant."""
        tenant = (_str(app, "Mandant") or "").strip().upper()
        return bool(self.login_ok.get(tenant))

    def plan_for(self, alias: str) -> dict:
        """What it takes to bind COM to `alias`, without doing anything.

        COM activation binds the FIRST registered client, so binding the target
        tenant means: its client runs (launch `M:<alias>` if not) and no other
        tenant client is running (kill them if so).
        """
        alias = resolve(self.cfg, alias)
        procs = running_clients()
        # tenant = launch arg, else window title '[TK]'; only a client with
        # neither has an unknown tenant.
        target = [p for p in procs if matches(self.cfg, alias, p["mandant"])]
        unknown = [p for p in procs if not p["mandant"]]
        others = [p for p in procs
                  if p["mandant"] and not matches(self.cfg, alias, p["mandant"])]
        return {"mandant": alias, "target_clients": target,
                "unknown_clients": unknown, "other_clients": others,
                "need_launch": not target and not unknown,
                "need_kill": bool(others) or bool(unknown)}

    def ensure_launch(self, alias: str, spawn_timeout: int = 40) -> dict:
        """Make sure a client process for `alias` exists (non-destructive).

        Launching a client only adds a process - it never closes the user's UI,
        so no confirmation is needed. If a foreign tenant is already registered
        COM still binds that one; use ensure() to take over.
        """
        alias = resolve(self.cfg, alias)
        plan = self.plan_for(alias)
        if plan["need_launch"]:
            launch(self.cfg, alias)
            plan["launched"] = wait_for_client(alias, spawn_timeout)
        plan["mandant"] = alias
        return plan

    def ensure(self, alias: str, confirm: bool = False, spawn_timeout: int = 40):
        """COM session bound to `alias`, spawning clients as needed.

        Auto-launches the tenant's client when NO window for it runs.

        It NEVER closes anything. Killing foreign clients (the old takeover,
        confirm=true) closed the user's ERP windows and restarted the
        ModuleService proxy - and the session still did not move (nb03,
        2026-12-17/18). The proven silent lever is GetMandant(want, 1); see
        sl_outlook_addin_v2._switch_session and sl_ensure_mandant. confirm is
        accepted and ignored.
        """
        alias = resolve(self.cfg, alias)
        plan = self.ensure_launch(alias, spawn_timeout)
        foreign = plan["other_clients"] + plan["unknown_clients"]
        try:
            return self.connect(alias)
        except TenantNotActive:
            if foreign:
                raise TenantNotActive(
                    alias, plan["other_clients"][0]["mandant"]
                    if plan["other_clients"] else "unknown",
                    "the COM session serves another tenant (client pids %s). "
                    "Nothing was closed - the user's windows stay open. Move "
                    "the session silently with GetMandant (sl_ensure_mandant), "
                    "or pick the tenant in the client."
                    % [p["pid"] for p in foreign]) from None
            raise

    def state(self) -> dict:
        out = {"default": self.cfg.get("default"),
               "tenants": [], "accounts": self.cfg.get("accounts"),
               "spool": {}, "client_processes": client_pids()}
        for a in aliases(self.cfg):
            spec = self.cfg["tenants"][a]
            app = self.apps.get(a.upper())
            out["tenants"].append({
                "tenant": a, "label": spec.get("label"), "db": spec.get("db"),
                "connected": app is not None,
                "mandant_actual": _str(app, "Mandant") if app else None,
                "benutzer": _str(app, "Benutzer") if app else None,
                "application_ready": _safe(app, "ApplicationReady") if app else None,
                "login_ready": _safe(app, "LoginReady") if app else None,
                "launch_args": spec.get("launch_args") or []})
            out["spool"][a] = len(spool_read(self.cfg, a))
        return out

    def forget(self) -> None:
        self.apps.clear()
        self.login_ok.clear()
        self.failure.clear()
