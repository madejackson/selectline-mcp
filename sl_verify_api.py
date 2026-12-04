r"""Read journals for document 012652-3 (Bestellung) via MobileApi GET (read-only licence).

docKey = KindFlag + Number. Try the plausible prefixes for a Bestellung, then list the
journal rows the add-in created (that is the template for the mail-journal flow).

Run: venv/Scripts/python.exe sl_verify_api.py
"""
import json
import os
import sys
import urllib.request

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
BASE = "https://dc01/slmobileApi"


def secrets():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "secrets.env")
    out = {}
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip()
    return out


def say(s):
    print(str(s)[:220], flush=True)


s = secrets()
body = json.dumps({"username": s.get("SL_API_USER", "plurality"),
                   "password": s.get("SL_API_PASSWORD", ""), "AppKey": "neo-API"}).encode()
req = urllib.request.Request(BASE + "/Login", data=body,
                             headers={"Content-Type": "application/json"})
try:
    tok = json.loads(urllib.request.urlopen(req, timeout=20, context=__import__("ssl")._create_unverified_context()))
    tok = tok.get("AccessToken") or tok.get("accessToken")
    say(f"LOGIN ok tok_len={len(tok or '')}")
except Exception as exc:
    say(f"LOGIN err={str(exc)[:120]}")
    sys.exit(1)
if not tok:
    say("NO TOKEN")
    sys.exit(2)


def get(path):
    req = urllib.request.Request(BASE + path, headers={"Authorization": f"LoginId {tok}"})
    try:
        r = urllib.request.urlopen(req, timeout=25, context=__import__("ssl")._create_unverified_context())
        return json.loads(r.read().decode("utf-8", "replace"))
    except Exception as exc:
        return {"err": str(exc)[:90]}


for key in ("B012652-3", "BO12652-3", "V012652-3", "A012652-3", "R012652-3", "012652-3"):
    d = get(f"/Documents/{key}/Journals")
    if "err" in d:
        say(f"J {key} {d['err'][:70]}")
        continue
    rows = d if isinstance(d, list) else d.get("items", d.get("Journals", []))
    say(f"J {key} n={len(rows) if isinstance(rows, list) else 'obj'}")
    if isinstance(rows, list) and rows:
        for r in rows[:3]:
            say("  " + json.dumps(r)[:200])
        break
d = get("/Documents/012652-3")
say("DOC " + json.dumps(d)[:220])
