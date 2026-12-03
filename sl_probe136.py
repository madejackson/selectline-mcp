r"""Probe 136: extract swashbuckleConfig rootUrl + discoveryPaths, fetch spec, list routes.

probe135 dumped the UI JS but the config VALUES are assigned earlier in the HTML
(var swashbuckleConfig = { rootUrl: ..., discoveryPaths: ... }). Grep them,
fetch rootUrl + each discoveryPath, then enumerate every registered path/method.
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


def raw(path, accept="application/json", tok=None):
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


st, html = raw("/swagger", accept="text/html")
print("swagger html", st, "len", len(html))

for key in ("rootUrl", "discoveryPaths", "CustomScripts", "SchemaStandalonePresetPath",
            "OAuth2RedirectUrl", "MessageSelector", "validatorUrl"):
    m = re.search(rf"{key}\s*[:=]\s*([^,\n;]+)", html)
    print(f"  {key} = {m.group(1).strip()[:160] if m else '-'}")

root = None
m = re.search(r"rootUrl\s*[:=]\s*['\"]([^'\"]+)['\"]", html)
if m:
    root = m.group(1)
disc = []
m = re.search(r"discoveryPaths\s*[:=]\s*\[([^\]]*)\]", html)
if m:
    disc = re.findall(r"['\"]([^'\"]+)['\"]", m.group(1))
print("rootUrl:", root, "discoveryPaths:", disc)

req = urllib.request.Request(w.BASE + "/Login",
                             data=json.dumps({"username": w.USER, "password": w.PASSWORD,
                                              "AppKey": w.APP_KEY}).encode(),
                             headers={"Content-Type": "application/json"}, method="POST")
with urllib.request.urlopen(req, timeout=30, context=CTX) as r:
    tok = "LoginId " + json.loads(r.read())["AccessToken"]
print("login ok")

urls = []
if root:
    urls.append(root if root.startswith("http") else root)
for d in disc:
    base = root if root else "/swagger"
    urls.append(f"{base.rstrip('/')}/{d}")
urls += ["/swagger/v1/swagger.json", "/swagger/1.0/swagger.json"]

print("\n=== fetch specs ===")
for u in urls:
    st, txt = raw(u, tok=tok)
    ok = txt.lstrip().startswith("{")
    print(f"GET {u} -> {st} json={ok} len={len(txt)} :: {txt[:90].replace(chr(10), ' ')}")
    if ok:
        spec = json.loads(txt)
        paths = spec.get("paths") or {}
        print(f"  PATHS={len(paths)} title={spec.get('info', {}).get('title')} ver={spec.get('info', {}).get('version')}")
        words = ("journal", "address", "person", "contact", "prospect", "customer", "supplier", "employee")
        print("  --- address/journal/person routes ---")
        for p, item in sorted(paths.items()):
            if any(wd in p.lower() for wd in words):
                methods = sorted(k.upper() for k in (item or {}) if k.lower() in
                                 ("get", "put", "post", "delete", "patch"))
                print(f"    {','.join(methods):18s} {p}")
        print("  --- ALL paths ---")
        for p in sorted(paths):
            methods = sorted(k.upper() for k in (paths[p] or {}) if k.lower() in
                             ("get", "put", "post", "delete", "patch"))
            print(f"    {','.join(methods):18s} {p}")
        break
print("done")
