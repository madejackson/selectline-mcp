r"""Probe 133: enumerate the LIVE route registry (swagger spec + /help pages).

Guessing paths is exhausted. Ask the server what it registered:

1) /swagger (Swashbuckle UI, 200) -> dump raw HTML, extract the spec URL.
2) try every common spec path under https://dc01/slmobileApi.
3) /help (200) -> dump raw HTML, list every href/page, fetch the per-controller
   help pages and the 'Update Helper' page (lists new/changed/deleted routes).
4) If a spec JSON is found: print every path + method, filtered to
   Journal/Address/Person/CRM, plus the full path count.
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


def raw(method, path, data=None, accept="application/json"):
    h = {"Accept": accept}
    if data is not None:
        h["Content-Type"] = "application/json"
    if tok:
        h["Authorization"] = tok
    req = urllib.request.Request(w.BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=40, context=CTX) as r:
            return r.status, r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read(400).decode("utf-8", "replace")
    except Exception as exc:
        return 0, f"{type(exc).__name__}: {exc}"


st, b = raw("POST", "/Login", data=json.dumps(
    {"username": w.USER, "password": w.PASSWORD, "AppKey": w.APP_KEY}).encode())
if st == 200 and "AccessToken" in b:
    tok = "LoginId " + json.loads(b)["AccessToken"]
print("login", st)

print("\n=== 1) /swagger raw ===")
st, html = raw("GET", "/swagger", accept="text/html")
print("status", st, "len", len(html))
for m in re.finditer(r'(url|spec|SwaggerUIBundle|window\.location|\.json|\.yaml)', html):
    pass
print(html[:3600])

print("\n=== 2) spec path candidates ===")
SPECS = ["/swagger/v1/swagger.json", "/swagger/v1/openapi.json", "/swagger/1.0/swagger.json",
         "/swagger.json", "/swagger/index.json", "/openapi.json", "/api/swagger.json",
         "/slmobileApi/swagger/v1/swagger.json", "/swagger/v1/Swagger.json",
         "/swagger/documentation.json", "/help/swagger.json"]
found = None
for p in SPECS:
    st, b = raw("GET", p)
    print(f"GET {p} -> {st} len={len(b)} :: {b[:90].replace(chr(10), ' ')}")
    if st == 200 and b.lstrip().startswith("{"):
        found = (p, b)
print("spec found:", found[0] if found else "none")

print("\n=== 3) /help raw (links + pages) ===")
st, html = raw("GET", "/help", accept="text/html")
print("status", st, "len", len(html))
hrefs = sorted(set(re.findall(r'href=["\']([^"\']+)["\']', html)))
print("hrefs:", hrefs)
print("\n=== 3b) help subpages ===")
for p in ["/help/Api", "/help/Help", "/help/UpdateHelper", "/help/Updates",
          "/help/api", "/help/Help/Index", "/help/Home/Index", "/help/Routes"]:
    st, b2 = raw("GET", p, accept="text/html")
    txt = re.sub(r"<[^>]+>", " ", b2)
    txt = re.sub(r"\s+", " ", txt)
    print(f"GET {p} -> {st} len={len(b2)} :: {txt[:160]}")
print("done")
