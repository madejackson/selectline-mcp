"""
Read-only probe: where does an e-mail live in SelectLine, and what does a
JOURNAL row reference? Prints column lists, the CRM person, the mail journal
row(s), and candidate FK links. SELECT only.

  python sl_journal_probe.py --email arnaud.frossard@sauter-bc.ch --crm-pk 19886 --journal-pk 122606
"""
import argparse, sys
import pyodbc

SERVER = r"dc01\SELECTLINE"
DB = "SL_MTK"

TEXT_TYPES = {"-1", "1", "2", "3", "12", "93", "127", "231"}   # char/varchar/nvarchar/text/n...


def connect():
    for drv in ("ODBC Driver 17 for SQL Server", "ODBC Driver 18 for SQL Server"):
        try:
            return pyodbc.connect(f"DRIVER={{{drv}}};SERVER={SERVER};DATABASE={DB};Trusted_Connection=yes;")
        except pyodbc.Error:
            pass
    return pyodbc.connect(f"SERVER={SERVER};DATABASE={DB};Trusted_Connection=yes;")


def cols(cur, table):
    cur.execute("SELECT COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS "
                "WHERE TABLE_NAME=? ORDER BY ORDINAL_POSITION", table)
    return [(r[0], r[1]) for r in cur.fetchall()]


def show_row(label, table, pk):
    cur = conn.cursor()
    cs = cols(cur, table)
    cur.execute(f"SELECT * FROM dbo.{table} WHERE {cs[0][0]}=?", pk)
    row = cur.fetchone()
    if not row:
        print(f"{label} {table} pk={pk} -> no row")
        return {}
    print(f"--- {label} {table} pk={pk} ---")
    d = {}
    for name, _t, val in zip([c for c, _ in cs], [t for _, t in cs], row):
        s = str(val) if val is not None else "NULL"
        d[name] = s
        print(f"{name} = {s[:80]}")
    return d


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--email", default="arnaud.frossard@sauter-bc.ch")
    ap.add_argument("--crm-pk", type=int, default=19886)
    ap.add_argument("--journal-pk", type=int, default=122606)
    ap.add_argument("--limit", type=int, default=3)
    a = ap.parse_args()

    global conn
    conn = connect()
    cur = conn.cursor()

    jc = cols(cur, "JOURNAL")
    print(f"JOURNAL columns ({len(jc)}):")
    print("  " + ", ".join(f"{n}:{t}" for n, t in jc))

    # search every text column for the sender / the reference number
    needles = ("frossard", "314302", "sauter")
    text_cols = [n for n, t in jc if t.lower() in ("char", "varchar", "nchar", "nvarchar", "text", "ntext")]
    print(f"JOURNAL text columns: {text_cols}")
    hits = []
    for col in text_cols:
        for needle in needles:
            q = (f"SELECT TOP {a.limit} * FROM dbo.JOURNAL "
                 f"WHERE CAST({col} AS NVARCHAR(4000)) LIKE ? ORDER BY 1 DESC")
            try:
                cur.execute(q, f"%{needle}%")
                for r in cur.fetchall():
                    hits.append((col, needle, r))
            except pyodbc.Error as e:
                print(f"  {col}/{needle} ERR {e}")
    print(f"JOURNAL needle hits = {len(hits)}")
    seen = set()
    for col, needle, r in hits[:4]:
        pk = r[0]
        if pk in seen:
            continue
        seen.add(pk)
        print(f"--- JOURNAL hit via {col} ~ '{needle}' ---")
        for name, val in zip([n for n, _ in jc], r):
            print(f"{name} = {str(val)[:80] if val is not None else 'NULL'}")

    cur.execute("SELECT COUNT(*) FROM dbo.JOURNAL")
    print(f"JOURNAL rows = {cur.fetchone()[0]}")
    dates = [n for n, t in jc if t.lower() in ("datetime", "date", "datetime2", "smalldatetime", "timestamp")]
    if dates:
        d = dates[0]
        cur.execute(f"SELECT TOP {a.limit} * FROM dbo.JOURNAL ORDER BY {d} DESC")
        print(f"--- newest {a.limit} JOURNAL (by {d}) ---")
        for r in cur.fetchall():
            print(" | ".join(f"{n}={str(v)[:24]}" for n, v in zip([n for n, _ in jc], r)))

    show_row("CRM person", "CRM_ADRESSEN", a.crm_pk)
    show_row("mail journal", "JOURNAL", a.journal_pk)

    # parent company of the CRM person
    cur.execute("SELECT COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS "
                "WHERE TABLE_NAME='CRM_LINKS' ORDER BY ORDINAL_POSITION")
    print("CRM_LINKS columns:", ", ".join(f"{r[0]}:{r[1]}" for r in cur.fetchall()))
    for link_table in ("CRM_LINKS", "CRM_ADRESSEN"):
        cs = [n for n, _ in cols(cur, link_table)]
        cands = [c for c in cs if "ADRESS" in c.upper() and c.upper() != "ADRESSE"]
        for c in cands:
            try:
                cur.execute(f"SELECT DISTINCT {c} FROM dbo.{link_table} WHERE {cs[0]}=? AND {c} IS NOT NULL",
                            a.crm_pk)
                vals = [r[0] for r in cur.fetchall()]
                if vals:
                    print(f"link {link_table}.{c} for pk={a.crm_pk}: {vals[:8]}")
            except pyodbc.Error:
                pass
    cur.execute("SELECT TOP 1 * FROM dbo.ADRESS WHERE ADRESS_ID=126")
    hdr = [d[0] for d in cur.description]
    row = cur.fetchone()
    print("ADRESS 126 interesting columns:")
    for name, val in zip(hdr, row or []):
        u = name.upper()
        if any(k in u for k in ("BLOB", "KENNUNG", "NUMMER", "ADRESS_ID", "Firma", "Email", "Ort", "Land")):
            print(f"{name} = {str(val)[:80] if val is not None else 'NULL'}")
    conn.close()


if __name__ == "__main__":
    main()
