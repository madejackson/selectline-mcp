"""Multi-tenant patch for sl_com_mcp.py (nb03). Run:

    py -3.12 apply_patch.py C:\\Code\\Selectline --check   # anchors only, writes nothing
    py -3.12 apply_patch.py C:\\Code\\Selectline           # backup + patch + copy files

Anchors are asserted against the ORIGINAL file; a drifted source aborts before
writing. Files ship in repo madejackson/selectline-mcp; nb03 downloads them
pinned to a commit SHA (raw 'main' is CDN-cached).

Tenant model (verified on nb03, 2026-12-11/14):
  XFakt.App is LocalServer32 = the client exe, and COM activation binds the FIRST
  registered client process. IApp has no tenant switch, so one live session ==
  one Mandant. Clients start with `M:<MANDANT>`; no argument = interactive login
  (which defaults to TK). The SessionId used by Mandant()/Benutzer() is
  registered by the Outlook add-in at dc01 and dies with its client - switching
  tenants therefore needs an Outlook restart, not just a client restart.
  So: detect the active Mandant, launch missing tenant clients, route SQL to the
  tenant's database, and SPOOL journal requests of a tenant that cannot own the
  session instead of writing into the wrong CRM.
"""
from __future__ import annotations

import os
import shutil
import sys

SRC = "sl_com_mcp.py"
FILES = ("sl_tenants.py", "tenants.json", "test_sl_tenants.py")

CONNECT_BODY = '''def _connect(mandant: str = "", timeout: int = 25, take_over: bool = False):
    """Attach the COM session serving the requested Mandant, auto-starting its
    client when needed.

    Flow for a requested tenant:
      1. bind it if a live session already serves it.
      2. TenantNotActive -> launch the tenant's client ('AuftragChSQL.exe
         M:<alias>'), non-destructive, and retry.
      3. SessionStale -> the SessionId is dead (dc01 401); clients cannot fix
         that, Outlook must re-register it. Raised, not spooled.
      4. a foreign tenant owns the session -> take_over=True closes those clients
         (closes the user's ERP windows AND the session) and binds the target.
    """
    global _app, _login_ok
    alias = sl_tenants.resolve(CFG, mandant) if mandant else ""
    _pool.secrets = _secrets()
    _pool.timeout = timeout

    def bind(app):
        global _app, _login_ok
        _app = app
        _login_ok = _pool.is_logged_in(app)
        return app

    try:
        return bind(_pool.connect(alias))
    except sl_tenants.SessionStale:
        raise
    except sl_tenants.TenantNotActive:
        if not alias:
            raise
        # Only spawn when the session is provably NOT already serving the
        # target (an argless client may already serve it - title/COM decide).
        session = ""
        try:
            session = _pool.active()
        except sl_tenants.SessionStale:
            raise
        except Exception:
            pass
        if session != alias:
            _pool.ensure_launch(alias)      # start the tenant client if absent
        _pool.failure.pop(alias, None)      # retry now, not after the cooldown
        try:
            return bind(_pool.connect(alias))
        except sl_tenants.SessionStale:
            raise
        except sl_tenants.TenantNotActive:
            if take_over:
                _pool.failure.pop(alias, None)
                return bind(_pool.ensure(alias, confirm=True))
            raise
    except Exception as exc:
        running = _client_running()
        text = _exc_text(exc)
        if running:
            raise RuntimeError(
                "SelectLine client IS running (%s) but XFakt.App did not attach: "
                "%s. Its tenant session is stale - log into the tenant again in "
                "the client (or restart it) and retry." % (running, text)) from exc
        raise RuntimeError(
            "SelectLine client is not running - start it and log into mandant %s, "
            "then retry. Last COM error: %s" % (alias, text)) from exc


'''

SQL_BODY = '''def _sql(sql: str, limit: int = 200, mandant: str = "") -> list[dict]:
    """Guarded read-only SQL, routed to the tenant's own database.

    Single SELECT/WITH only. Empty mandant uses tenants.json['default']; a
    tenant without a db mapping falls back to SL_SQL_CONNECT rather than
    querying a wrong database silently.
    """
    text = sql.strip().rstrip(";").strip()
    if ";" in text:
        raise ValueError("only a single statement is allowed")
    if not re.match(r"^(select|with)\\b", text, re.I):
        raise ValueError("only SELECT/WITH statements are allowed")
    m = _WRITE_WORDS.search(text)
    if m:
        raise ValueError("write keyword refused: %s" % m.group(0))
    alias = sl_tenants.resolve(CFG, mandant)
    conn_str = sl_tenants.sql_connect(CFG, alias) or SQL_CONNECT
    with pyodbc.connect(conn_str) as conn:
        cur = conn.cursor()
        cur.execute(text)
        cols = [d[0] for d in cur.description]
        rows = []
        for i, row in enumerate(cur):
            if i >= limit:
                break
            rows.append({c: (str(v) if not isinstance(v, (int, float, type(None))) else v)
                         for c, v in zip(cols, row)})
    return rows


'''

SPOOL_GUARD = '''    try:
        app = _connect(mandant, take_over=take_over)
    except sl_tenants.SessionStale as exc:
        return {"spooled": False, "mandant": mandant, "session_stale": True,
                "error": str(exc)[:400],
                "hint": "restart Outlook (the add-in re-registers the COM session), "
                        "then retry - nothing was written"}
    except sl_tenants.TenantNotActive as exc:
        path = sl_tenants.spool_append(CFG, exc.want, {
            "mandant": exc.want, "adress_id": adress_id, "email": email,
            "betreff": betreff, "text": text, "richtung": richtung,
            "id_status": id_status, "privat_kontakt": privat_kontakt,
            "pfad": pfad, "datum": datum, "automatik": automatik,
            "queued_at": datetime.utcnow().isoformat() + "Z"})
        return {"spooled": True, "mandant": exc.want, "active_mandant": exc.active,
                "path": path,
                "hint": "client session is on %s; journal queued for %s - run "
                        "sl_ensure_mandant(mandant=%r, take_over=true) to bind "
                        "the session (closes other tenants' clients), then "
                        "sl_flush_spool" % (exc.active, exc.want, exc.want)}

'''

DT_HELPER = '''def _parse_dt(value: str) -> datetime:
    """ISO string -> datetime for COM Datum (UTC-stored, like the add-in)."""
    text = (value or "").strip().replace("Z", "")
    if not text:
        return datetime.utcnow()
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        return datetime.strptime(text[:19], "%Y-%m-%dT%H:%M:%S")


'''

NEW_TOOLS = '''# ------------------------------- tenant tools -------------------------------

@mcp.tool(annotations=RO)
def sl_tenants_list() -> dict:
    """Configured Mandanten, their databases, COM session state, spool counts,
    running client processes (tenant from launch arg / window title) and the
    mailbox mapping. Call before choosing a mandant argument."""
    _pool.secrets = _secrets()
    out = _pool.state()
    out["com_server"] = sl_tenants.com_server_path()
    return out


@mcp.tool(annotations=RO)
def sl_active_mandant() -> dict:
    """Which Mandant the running client session serves right now. Raises
    sl_tenants.SessionStale when dc01 rejects the SessionId (needs Outlook
    restart)."""
    _pool.secrets = _secrets()
    try:
        return {"mandant": _pool.active(),
                "clients": sl_tenants.running_clients()}
    except sl_tenants.SessionStale as exc:
        return {"mandant": None, "session_stale": True,
                "error": str(exc)[:400],
                "clients": sl_tenants.running_clients(),
                "hint": "restart Outlook so the add-in re-registers the COM session"}
    except Exception as exc:
        return {"mandant": None, "error": _exc_text(exc)[:300]}


@mcp.tool(annotations=RO)
def sl_route_mail(mailbox: str) -> dict:
    """Which Mandant a mailbox belongs to (tenants.json 'accounts' mapping).

    Pass the mailbox the mail sits in (the Outlook account), not the sender.
    Unmapped returns '' - ask the user, do not guess.
    """
    alias = sl_tenants.tenant_for_email(CFG, mailbox)
    db = (CFG["tenants"].get(alias) or {}).get("db") if alias else None
    return {"mailbox": mailbox, "mandant": alias, "db": db, "unmapped": not alias,
            "queued": len(sl_tenants.spool_read(CFG, alias)) if alias else 0,
            "hint": ("ask the user which tenant this mailbox belongs to"
                     if not alias else "pass mandant=%s to the other tools" % alias)}


@mcp.tool(annotations=WO)
def sl_ensure_mandant(mandant: str, take_over: bool = False) -> dict:
    """Make the COM session serve one Mandant, auto-starting its client.

    Non-destructive part (no take_over): launches 'AuftragChSQL.exe M:<alias>'
    if the tenant's client is not running. Destructive part (take_over=true):
    closes client processes of OTHER tenants - the user's ERP windows, and with
    them the COM SessionId, so Outlook must be restarted afterwards. Ask the
    user before take_over; report session_stale to them.
    """
    _pool.secrets = _secrets()
    alias = sl_tenants.resolve(CFG, mandant)
    plan = _pool.plan_for(alias)
    if not take_over:
        out = _pool.ensure_launch(alias)
        out["com_bound"] = None
        try:
            out["com_bound"] = _pool.active()
        except sl_tenants.SessionStale as exc:
            out["session_stale"] = True
            out["error"] = str(exc)[:300]
            out["hint"] = "COM session is dead - restart Outlook, then retry"
            return out
        except Exception as exc:
            out["com_error"] = _exc_text(exc)[:200]
        out["hint"] = ("session bound" if out.get("com_bound") == alias else
                       "client ready; a foreign client owns the session - "
                       "ask the user, then call again with take_over=true")
        return out
    try:
        app = _pool.ensure(alias, confirm=True)
        _pool.failure.pop(alias, None)
        return {"mandant": alias, "com_bound": _pool.active(),
                "app_ready": True, "clients": sl_tenants.running_clients()}
    except sl_tenants.SessionStale as exc:
        return {"mandant": alias, "session_stale": True,
                "error": str(exc)[:300],
                "hint": "clients closed; restart Outlook to re-register the "
                        "session against the %s client, then sl_flush_spool"
                        % alias,
                "clients": sl_tenants.running_clients()}
    except Exception as exc:
        return {"mandant": alias, "error": _exc_text(exc)[:300],
                "clients": sl_tenants.running_clients()}


@mcp.tool(annotations=WO)
def sl_flush_spool(mandant: str, confirm: bool = False,
                   take_over: bool = False) -> dict:
    """Journal the queued mails of one Mandant now that its client is active.

    Pops the tenants.json spool rows and replays them through COM
    EMailKontaktAnlegen. Refused without confirm=true; refuses when the client
    is not logged into that Mandant (same guard as sl_attach_email; use
    sl_ensure_mandant first). Rows that fail stay queued.
    """
    alias = sl_tenants.resolve(CFG, mandant)
    rows = sl_tenants.spool_read(CFG, alias)
    if not confirm:
        return {"flushed": 0, "queued": len(rows), "mandant": alias,
                "hint": "set confirm=true to journal %d queued mail(s) into %s"
                        % (len(rows), alias)}
    try:
        app = _connect(alias, take_over=take_over)
    except sl_tenants.SessionStale as exc:
        return {"flushed": 0, "queued": len(rows), "mandant": alias,
                "session_stale": True,
                "error": str(exc)[:400],
                "hint": "restart Outlook (re-registers the COM session), then flush"}
    except sl_tenants.TenantNotActive as exc:
        return {"flushed": 0, "queued": len(rows), "mandant": alias,
                "active_mandant": exc.active,
                "error": "client is on %s, spool is for %s - run "
                         "sl_ensure_mandant(mandant=%r, take_over=true) first"
                         % (exc.active, alias, alias)}
    out, done = [], 0
    for row in rows:
        try:
            guid = app.EMailKontaktAnlegen(int(row["adress_id"]), row["email"],
                                          row["betreff"], row["richtung"], row["text"],
                                          int(row.get("id_status", 1)),
                                          int(row.get("privat_kontakt", 0)),
                                          row.get("pfad", ""),
                                          _parse_dt(row["datum"]),
                                          bool(row.get("automatik", False)))
            done += 1
            out.append({"betreff": row["betreff"], "guid": guid})
        except Exception as exc:
            out.append({"betreff": row.get("betreff"), "error": _exc_text(exc)[:200]})
    if done:
        sl_tenants.spool_take(CFG, alias)
        for row in sl_tenants.spool_read(CFG, alias):
            sl_tenants.spool_append(CFG, alias, row)
    return {"flushed": done, "queued_left": len(sl_tenants.spool_read(CFG, alias)),
            "mandant": alias, "results": out}


@mcp.tool(annotations=RO)
def sl_discover_args() -> dict:
    """Running clients + their tenant (launch arg 'M:<MANDANT>' or window title
    '[TK]') and the COM server exe. No launch argument = interactive login, which
    defaults to TK."""
    out = sl_tenants.discover_args(CFG)
    out["com_server"] = sl_tenants.com_server_path()
    return out


@mcp.tool(annotations=WO)
def sl_start_client(mandant: str, confirm: bool = False) -> dict:
    """Start a SelectLine client process for one Mandant ('M:<alias>').

    Launching does not close anything; sl_ensure_mandant uses it internally.
    Refused without confirm=true so the model never spawns processes silently.
    Never leave the system with zero logged-in clients: Dispatch('XFakt.App')
    then launches a client itself (LocalServer32) and blocks on its login dialog.
    """
    alias = sl_tenants.resolve(CFG, mandant)
    if not confirm:
        return {"started": False, "preview": sl_tenants.launch(CFG, alias),
                "hint": "set confirm=true to start the client for %s" % alias}
    return sl_tenants.launch(CFG, alias)


'''

RULES: list[tuple[str, str, int]] = [
    ("import pyodbc\nimport win32com.client as wc\n",
     "import pyodbc\nimport win32com.client as wc\n\nimport sl_tenants\n", 1),
    ("_app = None\n_login_ok = False\n",
     "# Tenant model: one client process == one Mandant (see sl_tenants.py).\n"
     "# Tenants + mailbox -> tenant mapping live in tenants.json next to this file.\n"
     "CFG = sl_tenants.load()\n"
     "_pool = sl_tenants.Pool(CFG, {})\n"
     "_app = None\n_login_ok = False\n", 1),
    ("def _connect(timeout: int = 25):",
     "def _connect(mandant: str = \"\", timeout: int = 25, take_over: bool = False):", 1),
    ("app = _connect(", "app = _connect(mandant", 5),
    ("def sl_status() -> dict:", "def sl_status(mandant: str = \"\") -> dict:", 1),
    ("def sl_select(sql: str, limit: int = 200) -> dict:",
     "def sl_select(sql: str, limit: int = 200, mandant: str = \"\") -> dict:", 1),
    ("def sl_find_address(email: str, com_probe: bool = False) -> dict:",
     "def sl_find_address(email: str, com_probe: bool = False, mandant: str = \"\") -> dict:", 1),
    ("def sl_address_journals(adress_id: int, limit: int = 10) -> dict:",
     "def sl_address_journals(adress_id: int, limit: int = 10, mandant: str = \"\") -> dict:", 1),
    ("def sl_journal_by_id(journal_guid: str) -> dict:",
     "def sl_journal_by_id(journal_guid: str, mandant: str = \"\") -> dict:", 1),
    ("def sl_contact_statuses() -> dict:",
     "def sl_contact_statuses(mandant: str = \"\") -> dict:", 1),
    ("                    automatik: bool = False, confirm: bool = False) -> dict:",
     "                    automatik: bool = False, confirm: bool = False,\n"
     "                    mandant: str = \"\", take_over: bool = False) -> dict:", 1),
    ("                                  value_list: list[str], confirm: bool = False) -> dict:",
     "                                  value_list: list[str], confirm: bool = False,\n"
     "                                  mandant: str = \"\") -> dict:", 1),
    ('return {"rows": _sql(sql, limit)}',
     'return {"rows": _sql(sql, limit, mandant)}', 1),
    ("ORDER BY Adresstyp DESC, CRM_ADRESSEN_ID\"\n        % (like, like, like, like, like), limit=12)",
     "ORDER BY Adresstyp DESC, CRM_ADRESSEN_ID\"\n        % (like, like, like, like, like), "
     "limit=12, mandant=mandant)", 1),
    ("FROM CRM_ADRESSEN WHERE CRM_ADRESSEN_ID = %d\" % int(hid), limit=1)",
     "FROM CRM_ADRESSEN WHERE CRM_ADRESSEN_ID = %d\" % int(hid), limit=1, mandant=mandant)", 1),
    ("ORDER BY j.JOURNAL_ID DESC\"\n        % (int(limit), int(adress_id)))",
     "ORDER BY j.JOURNAL_ID DESC\"\n        % (int(limit), int(adress_id)), mandant=mandant)", 1),
    ("FROM JOURNAL WHERE ID = '%s'\" % gid)",
     "FROM JOURNAL WHERE ID = '%s'\" % gid, mandant=mandant)", 1),
    ("FROM JOURNALLINK WHERE JournalID = '%s'\" % gid)",
     "FROM JOURNALLINK WHERE JournalID = '%s'\" % gid, mandant=mandant)", 1),
]

SLICES = [
    ("def _connect(mandant: str = \"\", timeout: int = 25, take_over: bool = False):",
     "def _state(app) -> dict:", CONNECT_BODY, "_connect"),
    ("def _sql(sql: str, limit: int = 200) -> list[dict]:", "# --- PART2 ---",
     SQL_BODY + "# --- PART2 ---\n\n", "_sql"),
]


def _fn_range(text: str, sig: str) -> tuple[int, int]:
    """Range of a tool function from its def line to the next module-level def,
    decorator or __main__ guard. Raises if the signature is not unique."""
    if text.count(sig) != 1:
        raise SystemExit("signature %r occurs %d times" % (sig[:60], text.count(sig)))
    start = text.find(sig)
    ends = [i for i in (text.find("\n@mcp.tool", start + len(sig)),
                        text.find("\ndef ", start + len(sig)),
                        text.find('\nif __name__', start + len(sig))) if i >= 0]
    return start, min(ends)


def _check(text: str, here: str) -> list[str]:
    problems = []
    for old, _new, count in RULES:
        found = text.count(old)
        if found != count:
            problems.append("anchor %r: expected %d, found %d" % (old[:70], count, found))
    post = text
    for old, new, _count in RULES:
        post = post.replace(old, new)
    for start, end, _new, label in SLICES:
        i, j = post.find(start), post.find(end)
        if i < 0:
            problems.append("slice %s: start %r missing" % (label, start[:70]))
        elif j < 0:
            problems.append("slice %s: end %r missing" % (label, end[:70]))
        elif j <= i:
            problems.append("slice %s: end before start" % label)
    sig = "def sl_attach_email("
    if sig not in post:
        problems.append("sl_attach_email: function not found")
    else:
        a, b = _fn_range(post, sig)
        n = post[a:b].count("app = _connect(mandant")
        if n != 1:
            problems.append("sl_attach_email: expected 1 connect call in body, found %d" % n)
    for name in FILES:
        if not os.path.exists(os.path.join(here, name)):
            problems.append("payload file missing: %s" % name)
    return problems


def _apply(text: str) -> str:
    for old, new, _count in RULES:
        text = text.replace(old, new)
    for start, end, new, _label in SLICES:
        i, j = text.find(start), text.find(end)
        text = text[:i] + new + text[j:]
    a, b = _fn_range(text, "def sl_attach_email(")
    body = text[a:b]
    text = text[:a] + body.replace("    app = _connect(mandant)\n", SPOOL_GUARD, 1) + text[b:]
    tools = DT_HELPER + NEW_TOOLS
    anchor = 'if __name__ == "__main__":'
    if anchor in text:
        return text.replace(anchor, tools + anchor, 1)
    if "mcp.run()" in text:
        return text.replace("mcp.run()", tools + "mcp.run()", 1)
    raise SystemExit("no main anchor found - add tenant tools manually")


def main(target_dir: str, check_only: bool) -> None:
    path = os.path.join(target_dir, SRC)
    here = os.path.dirname(os.path.abspath(__file__))
    text = open(path, encoding="utf-8").read()
    problems = _check(text, here)
    if problems:
        print("ANCHOR PROBLEMS (nothing written):")
        for p in problems:
            print("  - " + p)
        raise SystemExit(1)
    print("anchors ok (%d rules, %d slices)" % (len(RULES), len(SLICES)))
    if check_only:
        return
    if "sl_tenants" in text:
        print("source already patched; skipping source edits")
    else:
        shutil.copyfile(path, path + ".bak")
        open(path, "w", encoding="utf-8").write(_apply(text))
        print("patched %s (backup %s.bak)" % (path, path))
    for name in FILES:
        src = os.path.join(here, name)
        dst = os.path.join(target_dir, name)
        if os.path.abspath(src) == os.path.abspath(dst):
            continue                      # already in place (patch run in-tree)
        shutil.copyfile(src, dst)
        print("copied", name)
    print("next: py -3.12 -m py_compile sl_com_mcp.py && py -3.12 test_sl_tenants.py")


if __name__ == "__main__":
    args = [a for a in sys.argv[1:]]
    main(args[0] if args and not args[0].startswith("--") else ".", "--check" in args)
