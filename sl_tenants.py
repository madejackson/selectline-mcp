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


def client_pids(exe_name: str = CLIENT_EXE_NAME) -> list[int]:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq %s" % exe_name,
                          "/FO", "CSV", "/NH"],
                         capture_output=True, text=True).stdout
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
    the client opens its login dialog and the user picks the tenant."""
    alias = resolve(cfg, alias)
    spec = cfg["tenants"].get(alias) or {}
    args = list(spec.get("launch_args") or [])
    env = dict(os.environ)
    env.update(spec.get("env") or {})
    if not args:
        return {"started": False, "mandant": alias, "reason":
                "no launch_args for mandant %s - start the client manually and "
                "log into that tenant, then use sl_discover_args" % alias}
    subprocess.Popen([CLIENT_EXE] + args, cwd=os.path.dirname(CLIENT_EXE), env=env)
    return {"started": True, "mandant": alias, "args": args}


def discover_args(cfg: dict) -> dict:
    """Command lines of running clients + candidate CLI switches (fill launch_args)."""
    out = subprocess.run(
        ["powershell", "-NoProfile", "-Command",
         'Get-CimInstance Win32_Process -Filter "Name=\'AuftragChSQL.exe\'" | '
         'ForEach-Object { "$($_.ProcessId)|$($_.CommandLine)" }'],
        capture_output=True, text=True).stdout
    running = []
    for line in out.splitlines():
        pid, _, cmd = line.partition("|")
        cmd = cmd.strip()
        if cmd:
            running.append({"pid": pid.strip(),
                            "args": cmd.split()[1:],
                            "cmd": cmd[:200]})
    return {"running": running, "client_pids": client_pids(),
            "exe": CLIENT_EXE, "exists": os.path.exists(CLIENT_EXE)}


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
        """Attach + log in to whatever client is registered. Cached per tenant."""
        app = self._dispatch()
        if not self._wait_ready(app):
            running = client_pids()
            raise RuntimeError(
                "XFakt.App did not become ApplicationReady within %ds "
                "(client processes running: %s). Start the client and log into a "
                "tenant." % (self.timeout, running or "none"))
        if not self._login(app):
            raise RuntimeError("Login refused by the client session")
        tenant = _str(app, "Mandant") or ""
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
