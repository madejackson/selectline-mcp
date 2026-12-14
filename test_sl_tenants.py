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


def test_launch_without_args_is_safe():
    r = T.launch(CFG, "ASERA")
    assert r["started"] is False and "launch_args" in r["reason"]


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
