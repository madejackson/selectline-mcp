"""Offline tests for sl_tenants v2 (no COM, no DB). Mirrors nb03 reality:
COM binds the first registered client; tenants without an active client spool.
"""
import json
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(__file__))
import sl_tenants as T

TMP = tempfile.mkdtemp(prefix="sltenants_test_")

CFG = {
    "default": "TK",
    "sql_template": T.DEFAULT_SQL,
    "spool_dir": TMP,
    "tenants": {
        "TK": {"db": "SL_MTK", "label": "Thermokon", "com_aliases": ["TK"],
               "launch_args": []},
        "ASERA": {"db": "SL_MASERA", "label": "Asera",
                  "com_aliases": ["ASERA", "MASERA", "MA"], "launch_args": []},
    },
    "accounts": {"asera.ch": "ASERA", "thermokon.ch": "TK",
                 "martin.raschle@doz.abbts.ch": "ASERA"},
}


def test_resolve():
    assert T.resolve(CFG, "") == "TK"
    assert T.resolve(CFG, "asera") == "ASERA"
    assert T.resolve(CFG, "MA") == "ASERA"          # com_alias
    assert T.resolve(CFG, "tk") == "TK"
    try:
        T.resolve(CFG, "XX")
        raise AssertionError("expected ValueError")
    except ValueError as e:
        assert "TK, ASERA" in str(e)


def test_matches():
    assert T.matches(CFG, "ASERA", "ASERA")
    assert T.matches(CFG, "ASERA", "MA")
    assert T.matches(CFG, "TK", "TK")
    assert not T.matches(CFG, "ASERA", "TK")
    assert T.matches(CFG, "", "anything")          # no request -> always ok


def test_sql_connect():
    assert "Database=SL_MTK" in T.sql_connect(CFG, "TK")
    assert "Database=SL_MASERA" in T.sql_connect(CFG, "asera")
    # '' -> default tenant (TK) -> its own database, never a silent wrong DB
    assert "Database=SL_MTK" in T.sql_connect(CFG, "")
    cfg2 = dict(CFG)
    cfg2["tenants"] = {"ZZ": {"label": "x"}}      # tenant without db mapping
    assert T.sql_connect(cfg2, "ZZ") == ""        # caller falls back to env string


def test_tenant_for_email():
    assert T.tenant_for_email(CFG, "sales@asera.ch") == "ASERA"
    assert T.tenant_for_email(CFG, "INFO@THERMOKON.CH") == "TK"
    assert T.tenant_for_email(CFG, "martin.raschle@doz.abbts.ch") == "ASERA"
    assert T.tenant_for_email(CFG, "no-at-sign") == ""
    assert T.tenant_for_email(CFG, "x@unknown.test") == ""


def test_spool_roundtrip():
    row = {"mandant": "ASERA", "adress_id": 16210, "betreff": "b", "text": "t",
           "richtung": "E", "id_status": 1, "datum": "2026-12-14T10:00:00"}
    p = T.spool_append(CFG, "ASERA", row)
    assert p.endswith("journal_spool_ASERA.jsonl")
    assert T.spool_read(CFG, "ASERA") == [row]
    T.spool_append(CFG, "ASERA", row)
    assert len(T.spool_read(CFG, "ASERA")) == 2
    taken = T.spool_take(CFG, "ASERA")
    assert len(taken) == 2 and T.spool_read(CFG, "ASERA") == []


def test_pool_spools_inactive_tenant():
    class FakeApp:
        def ApplicationReady(self):
            return True
        def Mandant(self):
            return "TK"
        def Benutzer(self):
            return "mr"
        def LoginReady(self):
            return True

    pool = T.Pool(CFG, {}, connect_timeout=1)
    pool._dispatch = lambda: FakeApp()
    app = pool.connect("TK")
    assert app is not None
    try:
        pool.connect("ASERA")
        raise AssertionError("expected TenantNotActive")
    except T.TenantNotActive as e:
        assert e.want == "ASERA" and e.active == "TK"
    assert pool.active() == "TK"


def test_pool_failure_cooldown():
    pool = T.Pool(CFG, {}, connect_timeout=1)

    def boom():
        raise OSError("client not running")

    pool._dispatch = boom
    try:
        pool.connect("TK")
        raise AssertionError("expected OSError")
    except OSError:
        pass
    try:
        pool.connect("TK")
        raise AssertionError("expected cached RuntimeError")
    except RuntimeError as e:
        assert str(e) == "client not running"


def test_launch_defaults_to_M_switch():
    # vendor switch verified on nb03: 'AuftragChSQL.exe M:ASERA'
    saved = T.subprocess.Popen
    T.subprocess.Popen = lambda *a, **k: None
    try:
        r = T.launch(CFG, "ASERA")
        assert r["started"] is True and r["args"] == ["M:ASERA"]
    finally:
        T.subprocess.Popen = saved


def test_plan_for():
    pool = T.Pool(CFG, {})
    saved = T.running_clients
    T.running_clients = lambda *a, **k: [
        {"pid": 1, "mandant_arg": "TK", "title_mandant": "TK", "mandant": "TK", "cmd": "x"},
        {"pid": 2, "mandant_arg": "ASERA", "title_mandant": "ASERA",
         "mandant": "ASERA", "cmd": "x M:ASERA"}]
    try:
        plan = pool.plan_for("ASERA")
        assert plan["need_launch"] is False
        assert [p["pid"] for p in plan["other_clients"]] == [1]
        assert plan["need_kill"] is True
        plan = pool.plan_for("TK")
        assert [p["pid"] for p in plan["other_clients"]] == [2]
        T.running_clients = lambda *a, **k: []
        plan = pool.plan_for("ASERA")
        assert plan["need_launch"] is True and plan["need_kill"] is False
    finally:
        T.running_clients = saved


def test_plan_for_argless_client_is_unknown():
    """A client started without M:<MANDANT> has an unknown tenant (login dialog
    picked it) - it must NOT trigger a duplicate launch; COM decides it."""
    pool = T.Pool(CFG, {})
    saved = T.running_clients
    T.running_clients = lambda *a, **k: [
        {"pid": 1, "mandant_arg": "", "title_mandant": "", "mandant": "", "cmd": "x"}]
    try:
        plan = pool.plan_for("ASERA")
        assert plan["need_launch"] is False          # no duplicate client
        assert [p["pid"] for p in plan["unknown_clients"]] == [1]
        assert plan["need_kill"] is True             # must take over to bind ASERA
    finally:
        T.running_clients = saved


def test_ensure_launch_starts_missing_client():
    pool = T.Pool(CFG, {})
    launched = []
    saved_p, saved_w, saved_r = T.subprocess.Popen, T.wait_for_client, T.running_clients
    T.subprocess.Popen = lambda *a, **k: launched.append(a[0])
    T.wait_for_client = lambda alias, timeout=40: {"pid": 42, "mandant_arg": alias}
    T.running_clients = lambda *a, **k: []
    try:
        plan = pool.ensure_launch("ASERA")
        assert launched and launched[0][1] == "M:ASERA"
        assert plan["launched"]["pid"] == 42
    finally:
        T.subprocess.Popen, T.wait_for_client, T.running_clients = saved_p, saved_w, saved_r


def test_ensure_never_closes_foreign_clients():
    """2026-12-18 user rule: a switch must NOT close the user's ERP windows.
    ensure() launches a client when the tenant has none, binds a window that
    exists, and raises TenantNotActive when the session serves another tenant -
    killing foreign clients (the old confirm=true takeover) is gone."""
    pool = T.Pool(CFG, {}, connect_timeout=1)

    class AppTK:
        def ApplicationReady(self):
            return True
        def Mandant(self):
            return "TK"
        def LoginReady(self):
            return True

    saved = T.running_clients, T.subprocess.Popen, T.wait_for_client, T.kill_pid
    state = {"procs": [{"pid": 7, "mandant_arg": "TK", "title_mandant": "TK",
                        "mandant": "TK", "cmd": "x"}]}
    T.running_clients = lambda *a, **k: list(state["procs"])
    T.subprocess.Popen = lambda *a, **k: None
    T.wait_for_client = lambda alias, timeout=40: {"pid": 9, "mandant_arg": alias}
    pool._dispatch = lambda: AppTK()
    T.client_pids = lambda *a, **k: [p["pid"] for p in state["procs"]]
    killed = []
    T.kill_pid = lambda pid: killed.append(pid)
    try:
        try:
            pool.ensure("ASERA")
            raise AssertionError("expected TenantNotActive")
        except T.TenantNotActive as e:
            assert "Nothing was closed" in str(e) and e.active == "TK"
        # confirm=true no longer kills anything (clear the connect cooldown
        # first - the station's own switch cooldown is what stops spam)
        pool.failure.clear()
        try:
            pool.ensure("ASERA", confirm=True)
            raise AssertionError("expected TenantNotActive")
        except T.TenantNotActive as e:
            assert "Nothing was closed" in str(e)
        assert killed == [], "ensure() must never taskkill a client"
    finally:
        (T.running_clients, T.subprocess.Popen, T.wait_for_client,
         T.kill_pid) = saved


def test_attach_refuses_to_spawn_a_client():
    """Dispatch('XFakt.App') is LocalServer32: with no client running it LAUNCHES
    one, i.e. a visible login window. Polling paths did exactly that on nb03
    (pile of client windows). attach() refuses; only launch() spawns."""
    pool = T.Pool(CFG, {}, connect_timeout=1)
    saved = T.running_clients, T.client_pids
    T.running_clients = lambda *a, **k: []
    T.client_pids = lambda *a, **k: []
    spawned = []
    pool._dispatch = lambda: spawned.append("dispatched")
    try:
        try:
            pool.attach()
            raise AssertionError("expected RuntimeError")
        except RuntimeError as e:
            assert "NOT started here" in str(e)
        assert spawned == [], "attach() must not Dispatch when no client runs"
    finally:
        T.running_clients, T.client_pids = saved


def test_stale_session_detected_and_not_cooled_down():
    """dc01 401 'SessionId' = dead session: raise SessionStale, no cooldown,
    and no spool-worthy TenantNotActive."""
    pool = T.Pool(CFG, {}, connect_timeout=1)

    class DeadApp:
        def ApplicationReady(self):
            return True
        def LoginReady(self):
            return True
        def Mandant(self):
            raise RuntimeError('HTTP 401 - Die SessionId ist nicht vorhanden '
                               'oder ungültig. - PUT /api/SessionManagement/'
                               'SessionInformation/ComLicences')

    pool._dispatch = lambda: DeadApp()
    saved = T.running_clients
    T.running_clients = lambda *a, **k: []
    try:
        try:
            pool.connect("ASERA")
            raise AssertionError("expected SessionStale")
        except T.SessionStale as e:
            assert "restart Outlook" in str(e)
        assert "ASERA" not in pool.failure      # not cooled down
    finally:
        T.running_clients = saved


def test_com_server_path_is_the_client_exe():
    """HKCR\\XFakt.App\\Clsid -> CLSID\\LocalServer32 points at the client exe
    (nb03: C:\\PROGRA~2\\SELECT~1\\AUFTRA~1.EXE), i.e. Dispatch can launch a
    client itself - never dispatch with zero logged-in clients."""
    path = T.com_server_path()
    if not path:                      # non-Windows CI
        return
    assert "Auftra" in path.title() or "SELECT" in path.upper()


def test_load_missing_file_defaults():
    T.TENANTS_FILE = os.path.join(TMP, "nope.json")
    cfg = T.load()
    assert cfg["tenants"] == {} and cfg["default"] == ""
    shutil.rmtree(TMP, ignore_errors=True)


def test_tenants_json_ships_mapping():
    here = os.path.dirname(__file__)
    path = os.path.join(here, "tenants.json")
    if not os.path.exists(path):
        return
    cfg = json.load(open(path, encoding="utf-8-sig"))
    assert cfg["accounts"]["asera.ch"] == "ASERA"
    assert cfg["accounts"]["thermokon.ch"] == "TK"
    assert cfg["tenants"]["ASERA"]["db"] == "SL_MASERA"
    assert cfg["tenants"]["TK"]["db"] == "SL_MTK"


if __name__ == "__main__":
    fails = []
    for _name in sorted(dir()):
        if _name.startswith("test_"):
            try:
                globals()[_name]()
                print("ok", _name)
            except Exception as exc:
                print("FAIL", _name, str(exc)[:200])
                fails.append(_name)
    print("ALL PASS" if not fails else "FAILURES: %s" % ", ".join(fails))
    sys.exit(1 if fails else 0)
