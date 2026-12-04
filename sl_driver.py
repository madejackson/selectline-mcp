r"""One-shot driver: remaining SelectLine COM probes (nb03, read-only)."""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
SL = r"C:\Program Files (x86)\SelectLineSQL"
GEN = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Python", "Python312", "Lib",
                   "site-packages", "win32com", "gen_py")
out = []


def say(tag, txt):
    out.append(f"{tag}=" + str(txt)[:110])


# 255 client install listing (find config/licence)
try:
    names = sorted(os.listdir(SL))
    cfg = [n for n in names if n.lower().endswith((".ini", ".cfg", ".config", ".xml", ".json", ".lic"))]
    say("P255", f"n={len(names)} cfg={','.join(cfg[:6])[:80]}")
    open("sllist.txt", "w", encoding="utf-8").write("\n".join(names))
except Exception as exc:
    say("P255", f"err {str(exc)[:60]}")

# 264 config keys (auth)
try:
    keys = []
    for n in ("AuftragCHSQL.exe.cfg", "AuftragCHSQL.exe.config", "config.ini", "SelectLine.ini"):
        p = os.path.join(SL, n)
        if os.path.exists(p):
            raw = open(p, encoding="utf-8", errors="replace").read()
            ks = sorted({m.group(1) for m in re.finditer(r'<add key="([^"]+)"', raw)})
            keys.append(f"{n}:{','.join(ks)[:55]}")
    say("P264", " | ".join(keys)[:105] or "nocfgkeys")
except Exception as exc:
    say("P264", f"err {type(exc).__name__}")

# 243 share scan for licence/key files
try:
    share = r"\\dc01\selectline$"
    hits = []
    for root, dirs, files in os.walk(share):
        if root[len(share):].count(os.sep) > 2:
            dirs[:] = []
            continue
        for f in files:
            lf = f.lower()
            if any(k in lf for k in ("licen", "schluessel", "login", "key")):
                hits.append(root[len(share):] + "\\" + f)
        if len(hits) > 20:
            break
    say("P243", f"n={len(hits)} " + "; ".join(hits[:3])[:85])
    open("sharehits.txt", "w", encoding="utf-8").write("\n".join(hits[:20]))
except Exception as exc:
    say("P243", f"err {str(exc)[:60]}")

# 261 IApp methods (write + journal)
try:
    import win32com.client as wc

    app = wc.gencache.EnsureDispatch("XFakt.App")
    mem = [m for m in dir(app) if not m.startswith("_")]
    open("imethods.txt", "w", encoding="utf-8").write("\n".join(mem))
    jw = [m for m in mem if re.search(r"(Anlegen|Speichern|Create|Neu|Setzen)", m)]
    say("P261", f"n={len(mem)} write={len(jw)} " + ",".join(jw[:8])[:80])
except Exception as exc:
    say("P261", f"err {str(exc)[:60]}")

# 246 running-instance binding via GetActiveObject
try:
    act = wc.GetActiveObject("XFakt.App")
    say("P246", f"active=OK ready={act.LoginReady()} mandant={str(act.Mandant())[:20]}")
except Exception as exc:
    say("P246", f"active_err {str(exc)[:50]}")

# 265 client user tables
try:
    import pyodbc

    con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                         "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
    cur = con.cursor()
    cur.execute("SELECT name FROM sys.tables WHERE name LIKE '%BENUTZER%' OR name LIKE '%RECHT%' "
                "OR name LIKE '%GRUPPE%'")
    tabs = [r[0] for r in cur.fetchall()]
    say("P265", f"tabs={len(tabs)} " + ",".join(tabs[:4])[:85])
    con.close()
except Exception as exc:
    say("P265", f"err {str(exc)[:60]}")

# 257 CRM_KONTAKTE columns
try:
    con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                         "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
    cur = con.cursor()
    cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.CRM_KONTAKTE') ORDER BY c.column_id")
    cols = [r[0] for r in cur.fetchall()]
    say("P257", f"n={len(cols)} " + ",".join(cols[:8])[:90])
    con.close()
except Exception as exc:
    say("P257", f"err {str(exc)[:60]}")

# 239 FeldListe CLSID from gen_py
try:
    hit = "nohit"
    for root, dirs, files in os.walk(GEN):
        for f in files:
            try:
                txt = open(os.path.join(root, f), encoding="utf-8", errors="replace").read()
            except Exception:
                continue
            if "FeldListe" in txt:
                hit = next((ln.strip()[:60] for ln in txt.splitlines() if "FeldListe" in ln), "line-none")
                break
        if hit != "nohit":
            break
    say("P239", hit)
except Exception as exc:
    say("P239", f"err {type(exc).__name__}")

print("\n".join(out))
