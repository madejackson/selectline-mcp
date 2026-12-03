r"""Probe 137: fetch the Swagger-Net spec at <rootUrl>/swagger/docs/v1 and dump
every registered route. rootUrl='https://dc01/slmobileApi', discovery path
'swagger/docs/v1' (probe136 read them; the arrayFrom() split was mis-parsed).

Prints: total path count, address/journal/person routes, then ALL paths. This is
the server's own registry - the definitive answer on whether address/person
journal writes exist in the deployed build. Read-only GETs.
"""
import json
import re
import ssl
import sys
import urllib.error
import urllib.request

sys.path.insert(0, r"C:\Code\Selectline")
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import selectline_wrapper as w

w._load_secrets_file()
CTX = ssl.create_default_context()
CTX.check_hostname = False
CTX.verify_mode = ssl.CERT_NONE


def raw(path, accept="application/json"):
    req = urllib.request.Request(path if path.startswith("http") else w.BASE + path,
                                 headers={"Accept": accept, "Authorization": tok})
    try:
        with urllib.request.urlopen(req, timeout=60, context=CTX) as r:
            return r.status, r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read(400).decode("utf-8", "replace")
    except Exception as exc:
        return 0, f"{type(exc).__name__}: {exc}"


req = urllib.request.Request(w.BASE + "/Login",
                             data=json.dumps({"username": w.USER, "password": w.PASSWORD,
                                              "AppKey": w.APP_KEY}).encode(),
                             headers={"Content-Type": "application/json"}, method="POST")
with urllib.request.urlopen(req, timeout=30, context=CTX) as r:
    tok = "LoginId " + json.loads(r.read())["AccessToken"]
print("login ok")

CAND = ["https://dc01/slmobileApi/swagger/docs/v1",
        "/slmobileApi/swagger/docs/v1",
        "https://dc01/slmobileApi/swagger/docs/1.0",
        "/swagger/docs/v1",
        "https://dc01/slmobileApi/swagger/docs/v2"]
spec = None
for u in CAND:
    st, txt = raw(u)
    ok = txt.lstrip().startswith("{")
    print(f"GET {u} -> {st} json={ok} len={len(txt)} :: {txt[:90].replace(chr(10), ' ')}")
    if ok:
        spec = json.loads(txt)
        print("  SPEC OK from", u)
        break

if not spec:
    print("no spec")
    sys.exit(0)

paths = spec.get("paths") or {}
info = spec.get("info") or {}
print(f"\nSPEC: {info.get('title')} v{info.get('version')} — {len(paths)} paths")

words = ("journal", "address", "person", "contact", "prospect", "customer", "supplier", "employee")
print("\n=== address/journal/person routes ===")
for p, item in sorted(paths.items()):
    if any(wd in p.lower() for wd in words):
        methods = sorted(k.upper() for k in (item or {}) if k.lower() in
                         ("get", "put", "post", "delete", "patch"))
        print(f"  {','.join(methods):20s} {p}")

print("\n=== ALL routes ===")
for p in sorted(paths):
    methods = sorted(k.upper() for k in (paths[p] or {}) if k.lower() in
                     ("get", "put", "post", "delete", "patch"))
    print(f"  {','.join(methods):20s} {p}")
print("done")
