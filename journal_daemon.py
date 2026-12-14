"""SelectLine journal daemon: per-tenant spool flusher with client auto-start.

The Outlook add-in journals an e-mail into the CRM of the Mandant whose client
owns the COM session. Because one client process == one Mandant, mail for an
inactive tenant is queued in that tenant's spool file. This daemon drains the
spools: for every tenant with queued mail it ensures that tenant's client is
running - starting it when absent (sl_com_mcp._connect -> sl_tenants.ensure_launch,
'AuftragChSQL.exe M:<alias>') - and replays the queue through COM
EMailKontaktAnlegen.

Tenants are served SEQUENTIALLY: the COM session is exclusive, so activating
tenant B closes tenant A's client. Takeovers outside the configured window are
skipped and logged; the queue stays intact.

  py -3.12 journal_daemon.py --once            # preview: report, never write
  py -3.12 journal_daemon.py --once --flush    # journal the queued mail for real
  py -3.12 journal_daemon.py --loop            # run forever (autostart target)

Configuration lives in tenants.json under "daemon" (DEFAULTS below).
"""
import argparse
import datetime as dt
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

LOG_DIR = os.path.join(os.path.expandvars(r"%LOCALAPPDATA%"), "SelectLineJournal")
LOG_PATH = os.path.join(LOG_DIR, "daemon.log")
LOG_MAX = 1 * 1024 * 1024
LOCK_NAME = "Local\\SelectLineJournalDaemon"

DEFAULTS = {
    "interval_seconds": 60,
    # Local hours in which the daemon may close a foreign tenant's client to
    # activate the tenant it must journal into. "" = always allowed.
    "takeover_window": "18:30-07:30",
    "auto_takeover": True,
    # Tenants kept warm by launching their client without queued mail. Keep
    # empty: launching one tenant closes the other.
    "eager_mandanten": [],
    "max_failures": 3,
    "cooldown_seconds": 900,
}


def log(msg: str) -> None:
    os.makedirs(LOG_DIR, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = "%s %s\n" % (stamp, msg)
    try:
        if os.path.exists(LOG_PATH) and os.path.getsize(LOG_PATH) > LOG_MAX:
            os.replace(LOG_PATH, LOG_PATH + ".1")
        with open(LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(line)
    except OSError:
        pass
    # pythonw has no stdout; the log file is the durable channel.
    try:
        if sys.stdout:
            print(line.rstrip())
    except Exception:
        pass


def acquire_lock() -> bool:
    """One daemon per session. Returns False when another instance holds it."""
    try:
        import win32api
        import win32event

        win32event.CreateMutex(None, False, LOCK_NAME)
        return win32api.GetLastError() == 0
    except Exception as exc:
        log("lock check failed (%s) - continuing unprotected" % type(exc).__name__)
        return True


def cfg_value(cfg: dict, key: str):
    d = cfg.get("daemon") or {}
    return d.get(key, DEFAULTS[key])


def in_window(spec: str, now: dt.datetime) -> bool:
    """'18:30-07:30' spans midnight. Empty spec = always inside."""
    spec = (spec or "").strip()
    if not spec:
        return True
    try:
        start_s, end_s = spec.split("-", 1)
        sh, sm = (int(x) for x in start_s.strip().split(":"))
        eh, em = (int(x) for x in end_s.strip().split(":"))
    except ValueError:
        return True
    minutes = now.hour * 60 + now.minute
    start, end = sh * 60 + sm, eh * 60 + em
    if start <= end:
        return start <= minutes < end
    return minutes >= start or minutes < end


def tenant_states(sl_tenants, cfg: dict) -> list:
    """One record per configured tenant: alias, queue length, running clients.

    Tenant keys live in cfg["tenants"] (tenants.json), as sl_tenants.resolve uses.
    """
    running = {}
    for info in sl_tenants.discover_args(cfg).get("running", []):
        alias = (info.get("mandant") or "").upper()
        if alias:
            running.setdefault(alias, []).append(info)
    out = []
    for alias, tenant in cfg.get("tenants", {}).items():
        out.append({
            "alias": alias,
            "queued": len(sl_tenants.spool_read(cfg, alias)),
            "running": running.get(alias, []),
            "db": (tenant or {}).get("db", ""),
            "label": (tenant or {}).get("label", alias),
        })
    return out


def note_failure(failures: dict, cfg: dict, alias: str, reason: str,
                 cooldown: bool = True) -> None:
    rec = failures.setdefault(alias, {"count": 0, "until": 0})
    rec["count"] = int(rec.get("count", 0)) + 1
    log("%s: %s (failure %d)" % (alias, reason, rec["count"]))
    if cooldown and rec["count"] >= int(cfg_value(cfg, "max_failures")):
        secs = int(cfg_value(cfg, "cooldown_seconds"))
        rec["until"] = time.time() + secs
        rec["count"] = 0
        log("%s: cooling down %ds" % (alias, secs))


def preview(sl_com, cfg: dict, alias: str, queued: int) -> None:
    """Report what a flush would do. confirm=False returns before any COM call."""
    try:
        res = sl_com.sl_flush_spool(alias, confirm=False)
        log("PREVIEW %s: queued=%s -> %s" % (alias, queued, res.get("hint", "")))
    except Exception as exc:
        log("PREVIEW %s: queued=%d, check failed: %s" % (alias, queued, str(exc)[:140]))


def pass_once(sl_com, sl_tenants, cfg: dict, flush: bool, failures: dict) -> int:
    """One scheduling pass. Returns the number of journalled mails.

    Client startup is delegated to sl_com_mcp._connect -> sl_tenants.ensure_launch,
    which launches 'AuftragChSQL.exe M:<alias>' when no client serves the tenant.
    """
    now = dt.datetime.now()
    states = tenant_states(sl_tenants, cfg)
    eager = cfg_value(cfg, "eager_mandanten") or []
    work = [s for s in states if s["queued"] or s["alias"] in eager]
    if not work:
        return 0

    window = cfg_value(cfg, "takeover_window")
    auto = bool(cfg_value(cfg, "auto_takeover"))
    inside = in_window(window, now)
    done = 0
    for state in work:
        alias = state["alias"]
        cooldown_until = failures.get(alias, {}).get("until", 0)
        if cooldown_until and time.time() < cooldown_until:
            continue
        take_over = auto and inside
        clients = ", ".join("pid%s" % c.get("pid") for c in state["running"]) or "none"

        if not flush:
            log("PREVIEW %s: %d queued, client running=%s, launch needed=%s, "
                "take_over=%s (window %s %s)"
                % (alias, state["queued"], clients, not state["running"],
                   take_over, window, "open" if inside else "closed"))
            preview(sl_com, cfg, alias, state["queued"])
            continue

        log("%s: %d queued, client running=%s -> activating (take_over=%s, "
            "window %s %s)" % (alias, state["queued"], clients, take_over, window,
                               "open" if inside else "closed"))
        try:
            res = sl_com.sl_flush_spool(alias, confirm=True, take_over=take_over)
        except Exception as exc:
            note_failure(failures, cfg, alias, "flush: %s" % str(exc)[:160])
            continue

        flushed = int(res.get("flushed", 0))
        done += flushed
        if flushed:
            failures.pop(alias, None)
            log("%s: journalled %d, %d left in queue"
                % (alias, flushed, res.get("queued_left", 0)))
        elif res.get("session_stale"):
            note_failure(failures, cfg, alias,
                         "session stale, Outlook must re-register: %s"
                         % str(res.get("error"))[:140], cooldown=False)
        elif res.get("active_mandant"):
            note_failure(failures, cfg, alias,
                         "session on %s, takeover %s (window %s)"
                         % (res["active_mandant"],
                            "not allowed" if not take_over else "failed",
                            "open" if inside else "closed"))
        elif res.get("error"):
            note_failure(failures, cfg, alias, str(res["error"])[:160])
    return done


def main() -> int:
    ap = argparse.ArgumentParser(description="SelectLine journal spool daemon")
    ap.add_argument("--once", action="store_true", help="single pass then exit")
    ap.add_argument("--flush", action="store_true",
                    help="journal for real; without it nothing is written")
    ap.add_argument("--loop", action="store_true", help="run forever")
    ap.add_argument("--interval", type=int, default=None, help="seconds between passes")
    args = ap.parse_args()

    if not acquire_lock():
        log("another journal daemon is already running - exiting")
        return 0

    import sl_com_mcp as sl_com
    import sl_tenants

    cfg = sl_com.CFG
    interval = args.interval or int(cfg_value(cfg, "interval_seconds"))
    failures: dict = {}

    log("daemon start pid=%d flush=%s interval=%ds window=%r auto_takeover=%s"
        % (os.getpid(), args.flush, interval, cfg_value(cfg, "takeover_window"),
           cfg_value(cfg, "auto_takeover")))
    try:
        while True:
            try:
                pass_once(sl_com, sl_tenants, cfg, args.flush, failures)
            except Exception as exc:
                log("pass failed: %s: %s" % (type(exc).__name__, str(exc)[:200]))
            if args.once:
                break
            time.sleep(max(10, interval))
    except KeyboardInterrupt:
        log("daemon stopped")
    return 0


if __name__ == "__main__":
    sys.exit(main())
