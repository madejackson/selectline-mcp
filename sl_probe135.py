r"""Probe 135: read Swagger-Net config from /swagger, fetch the real spec, dump
every registered path/method - filtered to Journal/Address/Person/CRM - plus the
full list, so 'the API has no address write route' is provable, not inferred.

Swagger-Net serves: UI at /swagger, spec at the URL in its JS config (usually
/swagger/v1/swagger.json per-assembly, and /swagger/{version}/swagger.json).
probe133 printed only the first 3600 chars and never showed the config lines.
Here: print the tail of the HTML (the config block), extract every *.json URL,
fetch each, and enumerate paths.
Read-only GETs.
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
tok = None


def raw(path, accept="application/json"):
    h = {"Accept": accept}
    if tok:
        h["Authorization"] = tok
    req = urllib.request.Request(w.BASE + path, headers=h)
    try:
        with urllib.request.urlopen(req, timeout=45, context=CTX) as r:
            return r.status, r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read(400).decode("utf-8", "replace")
    except Exception as exc:
        return 0, f"{type(exc).__name__}: {exc}"


st, b = raw("/Login")
print("plain GET /Login ->", st, b[:120])

st, body = raw("/swagger", accept="text/html")
print("\n=== /swagger config block (tail) ===")
tail = body[3000:]
print(re.sub(r"\n{2,}", "\n", tail))

urls = sorted(set(re.findall(r'["\']([^"\']*\.(?:json|yaml))["\']', body)))
print("\n=== candidate spec urls in HTML ===", urls)
cfg = re.findall(r'config\s*=\s*\{[^}]*\}', body, re.S)
for c in cfg:
    print("cfg:", c[:700])
for m in re.finditer(r'(routes|spec|url|basePath|version)\s*[:=]\s*["\']([^"\']+)["\']', body):
    print(f"  {m.group(1)} = {m.group(2)}")

print("\n=== login (POST) ===")
req = urllib.request.Request(w.BASE + "/Login",
                             data=json.dumps({"username": w.USER, "password": w.PASSWORD,
                                              "AppKey": w.APP_KEY}).encode(),
                             headers={"Content-Type": "application/json"}, method="POST")
with urllib.request.urlopen(req, timeout=30, context=CTX) as r:
    tok = "LoginId " + json.loads(r.read())["AccessToken"]
print("ok")

CAND = ["/swagger/v1/swagger.json", "/swagger/1.0/swagger.json", "/swagger.json",
        "/swagger/spec", "/swagger/1.0/Swagger.json", "/swagger/v1/Swagger.json",
        "/swagger/Documentation", "/help/api/swagger.json", "/swagger/v1/openapi.json"]
seen = {}
for p in CAND:
    st, r = raw(p)
    ok = r.lstrip().startswith("{")
    print(f"GET {p} -> {st} json={ok} len={len(r)} :: {r[:80].replace(chr(10), ' ')}")
    if ok:
        seen[p] = r

print("\n=== enumerate spec paths ===")
for p, txt in seen.items():
    try:
        spec = json.loads(txt)
    except Exception as exc:
        print(f"  {p}: parse fail {exc}")
        continue
    paths = spec.get("paths") or spec.get("PathItems") or {}
    print(f"  {p}: {len(paths)} paths, title={spec.get('info', {}).get('title')}")
    words = ("journal", "address", "person", "contact", "prospect", "customer", "supplier")
    for path, item in sorted(paths.items()):
        methods = [m for m in (item if isinstance(item, dict) else {}) if m.isupper() or m.lower() in
                   ("get", "put", "post", "delete", "patch")]
        if any(wd in path.lower() for wd in words):
            print(f"    {','.join(sorted(methods))} {path}")
print("done")
