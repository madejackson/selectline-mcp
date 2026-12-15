r"""Duplicate protection for SelectLine mail journals.

Two layers, both read-only:
  1. local ledger (`journal_ledger.jsonl`) keyed by tenant + Outlook EntryID +
     direction. Fast, works offline, survives SelectLine client restarts.
  2. SQL check against JOURNAL/JOURNALLINK. Durable source of truth: it also
     catches journals the SelectLine client or a colleague wrote.

HARD RULE: SELECT only. Every write goes through the COM connector, never SQL.

    python sl_journal_dedup.py --seen TK <entryid> E     # ledger + DB probe
"""
from __future__ import annotations

import datetime as dt
import json
import os

LEDGER_NAME = "journal_ledger.jsonl"
TENANTS_FILE = "tenants.json"
FALLBACK_DB = {"TK": "SL_MTK", "ASERA": "SL_MASERA"}
SQL_TEMPLATE = ("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                "Database={db};Trusted_Connection=yes;")

CHECK_SQL = (
    "SELECT TOP 1 j.JOURNAL_ID, j.Datum, j.AngelegtVon FROM dbo.JOURNAL j "
    "JOIN dbo.JOURNALLINK l ON l.JOURNAL_ID = j.JOURNAL_ID "
    "WHERE l.SchluesselID = ? AND l.Blobkey = 'CR' AND j.Bezeichnung = ? "
    "AND j.Datum >= ? AND j.Datum <= ?"
)


def key(tenant: str, entry_id: str, richtung: str) -> str:
    return "%s|%s|%s" % ((tenant or "?").upper(), entry_id or "", richtung or "")


def ledger_path(cfg: dict) -> str:
    base = cfg.get("spool_dir") or cfg.get("msg_dir") or os.getcwd()
    return os.path.join(base, LEDGER_NAME)


def seen_ledger(cfg: dict, tenant: str, entry_id: str, richtung: str):
    """Ledger row for this mail, or None. Full scan: file stays small (append
    only, one line per journal) and this needs no index bookkeeping."""
    path = ledger_path(cfg)
    if not entry_id or not os.path.exists(path):
        return None
    want = key(tenant, entry_id, richtung)
    try:
        with open(path, encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if not line:
                    continue
                try:
                    row = json.loads(line)
                except ValueError:
                    continue
                if row.get("key") == want:
                    return row
    except OSError:
        return None
    return None


def record(cfg: dict, tenant: str, entry_id: str, richtung: str, guid: str,
           adress_id, subject: str) -> None:
    row = {"key": key(tenant, entry_id, richtung), "tenant": tenant.upper(),
           "entry_id": entry_id, "richtung": richtung, "guid": guid,
           "adress_id": adress_id, "subject": subject[:120],
           "ts": dt.datetime.now(dt.timezone.utc).isoformat()}
    path = ledger_path(cfg)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "a", encoding="utf-8") as fh:
        fh.write(json.dumps(row, ensure_ascii=False) + "\n")


def _db_for(alias: str) -> str:
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), TENANTS_FILE)
    try:
        with open(path, encoding="utf-8-sig") as fh:
            cfg = json.load(fh)
        db = (cfg.get("tenants", {}).get(alias, {}) or {}).get("db")
        if db:
            return db
    except Exception:
        pass
    return FALLBACK_DB.get(alias.upper(), "")


def seen_db(tenant: str, adress_id, subject: str, datum: dt.datetime):
    """SELECT-only probe: same CRM address + same subject within +-6 h.

    Returns the existing JOURNAL_ID, or None. Any failure (no pyodbc, dc01
    unreachable, dc01 write-protected) returns None so a mail is never lost
    because the check could not run; the ledger still covers repeats.
    """
    if adress_id is None:
        return None
    try:
        import pyodbc
    except Exception:
        return None
    db = _db_for(tenant)
    if not db:
        return None
    conn = SQL_TEMPLATE.replace("{db}", db)
    lo, hi = datum - dt.timedelta(hours=6), datum + dt.timedelta(hours=6)
    try:
        con = pyodbc.connect(conn, timeout=8)
        try:
            row = con.cursor().execute(CHECK_SQL, int(adress_id), str(subject)[:160],
                                       lo, hi).fetchone()
        finally:
            con.close()
        return str(row[0]) if row else None
    except Exception:
        return None


def main() -> int:
    import sys
    args = sys.argv[1:]
    if "--seen" in args and len(args) >= 4:
        tenant, entry_id, richtung = args[1], args[2], args[3]
        cfg = {"spool_dir": os.path.dirname(os.path.abspath(__file__))}
        print("ledger:", seen_ledger(cfg, tenant, entry_id, richtung))
        print("db:", seen_db(tenant, args[4] if len(args) > 4 else None,
                             args[5] if len(args) > 5 else "",
                             dt.datetime.now(dt.timezone.utc)))
        return 0
    print(__doc__)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
