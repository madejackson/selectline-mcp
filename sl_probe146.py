r"""Probe 146: the app server's own route registry on :39104 - HTTP only, NO SMB.

SMB greps are what wedged nb03's UI isolate (client/lib/api/shell_run.dart:
workingDirectory/path on a sleeping share blocks Process.start). This probe
touches only TCP 39104 + local C:\Code\Selectline files.

On IIS the mobile API served Swagger-Net at /swagger/docs/v1 WITHOUT auth
(probe137: 224 paths). The Kestrel app server on :39104 is the full backend; if
it exposes the same path we get the complete registry, including
/api/AddressManagement/* and the SignIn payload schema - no licence, no SQL.

1) GET https://dc01:39104/swagger/docs/v1 (+ /swagger, /help, /api/swagger.json)
2) If spec: every path + method; LogInCredentialsDto/SignIn schema fields.
3) SignIn handshake using the documented fields; then GET /api/AddressManagement/*
   with the SessionId header.
4) Local grep of auth_scan.txt for LogInCredentialsDto member names (no SMB).
Read-only GETs + one SignIn POST. Sign out.
"""
import json
import re
import ssl
import sys
import urllib.error
import urllib.request

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
BASE = "https://dc01:39104"
USER, PW = "plurality", "zGH45TknjtT5jZ!"
CTX = ssl._create_unverified_context()
sid = ""


def call(method, path, body=None, hdr=None):
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if hdr:
        h.update(hdr)
    if sid and "SessionId" not in h:
        h["SessionId"] = sid
    data = None if body is None else (body if isinstance(body, bytes) else json.dumps(body).encode())
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=30, context=CTX) as r:
            return r.status, r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read(600).decode("utf-8", "replace")
    except Exception as exc:
        return 0, f"{type(exc).__name__}: {exc}"


print("=== 1) app server swagger ===")
spec = None
for p in ("/swagger/docs/v1", "/swagger", "/swagger/v1/swagger.json", "/api/swagger.json",
          "/help", "/swagger/v1/openapi.json", "/api/help"):
    st, txt = call("GET", p, hdr={"Accept": "text/html, application/json"})
    ok = txt.lstrip().startswith("{")
    print(f"GET {p} -> {st} json={ok} len={len(txt)} :: {txt[:100].replace(chr(10), ' ')}")
    if ok and not spec:
        spec = json.loads(txt)
        print("   SPEC OK from", p)

if spec:
    paths = spec.get("paths") or {}
    print(f"\nAPP-SERVER REGISTRY: {len(paths)} paths title={spec.get('info', {}).get('title')}")
    print("=== AddressManagement / Journal / SignIn / licence routes ===")
    for p, item in sorted(paths.items()):
        verbs = sorted(k.upper() for k in (item or {}) if k.lower() in
                       ("get", "put", "post", "delete", "patch"))
        if any(x in p.lower() for x in ("address", "journal", "signin", "login",
                                        "session", "lizenz", "license", "user")):
            print(f"  {','.join(verbs):18s} {p}")
    defs = spec.get("definitions") or {}
    print("\n=== Login/Session DTO schemas ===")
    for name, d in sorted(defs.items()):
        if re.search(r"(LogIn|SignIn|Session|Credential)", name, re.I):
            props = list((d.get("properties") or {}).keys())
            print(f"  {name} required={d.get('required')} fields={props}")
    for p, item in paths.items():
        if "signin" in p.lower() or "login" in p.lower():
            for verb, op in (item or {}).items():
                for prm in (op or {}).get("parameters") or []:
                    ref = (prm.get("schema") or {}).get("$ref", "")
                    if ref:
                        print(f"  body of {verb.upper()} {p} -> {ref.split('/')[-1]}")
else:
    print("no spec on :39104")

print("\n=== 2) SignIn handshake (documented DTO field names) ===")
BODIES = [
    {"LoginName": USER, "Passwort": PW},
    {"LoginName": USER, "Password": PW},
    {"username": USER, "password": PW},
    {"LoginName": USER, "Passwort": PW, "Mandant": "SL_MASERA"},
    {"LoginName": USER, "Passwort": PW, "ForceSignOutMyOtherApplicationSessions": False},
    {"LoginName": USER, "Passwort": PW, "IsSqlServerWindowsLogin": True},
]
for b in BODIES:
    for path in ("/api/SignIn", "/api/Signin", "/api/Login", "/api/Session/SignIn"):
        st, r = call("POST", path, b, hdr={"SessionId": "plurality-probe-1"})
        m = re.search(r'"SessionId"\s*:\s*"([^"]+)"', r)
        label = {k: v for k, v in b.items() if k != "Passwort" and k != "Password" and k != "password"}
        print(f"  POST {path} {label} -> {st} :: {r[:140].replace(chr(10), ' ')}")
        if m:
            sid = m.group(1)
            print("   SESSION OK")
            break
    if sid:
        break

print("\n=== 3) AddressManagement with session ===")
if sid:
    for p in ("/api/AddressManagement/Addresses?top=3", "/api/AddressManagement/Addresses/10000",
              "/api/AddressManagement/Addresses/10000/Journals",
              "/api/AddressManagement/Prospects/2/Customer",
              "/api/Lizenz", "/api/UserManagement/Users/plurality/Permissions"):
        st, r = call("GET", p)
        print(f"  GET {p} -> {st} :: {r[:220].replace(chr(10), ' ')}")
    call("POST", "/api/SignOut")
else:
    print("  no session")

print("\n=== 4) local grep (no SMB) ===")
for f in (r"C:\Code\Selectline\auth_scan.txt", r"C:\Code\Selectline\routes.txt"):
    try:
        txt = open(f, encoding="utf-8", errors="replace").read()
    except Exception as exc:
        print(f"  {f}: {exc}")
        continue
    hits = [ln.strip()[:170] for ln in txt.splitlines()
            if re.search(r"LogInCredentialsDto|PublicSessionId|/api/AddressManagement|SignIN|SignOut", ln, re.I)]
    print(f"  {f}: {len(hits)} hits")
    for h in hits[:40]:
        print("    " + h)
print("done")
