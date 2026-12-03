r"""Probe 134: the OTHER API — SelectLine Backend Manager on dc01:39104.

probe130 string-dumped the deployed assemblies and found route templates that do
NOT exist on /slmobileApi:

   /api/AddressManagement/Prospects/{prospectNumber}/Customer
   /api/AddressManagement/Customers/ConvertProspect

plus journal-link internals (OrmJournalLink.IORMJournalLink,
Mail.Model.Interfaces.TJournalLink, JournalZuordnung...) — i.e. an
AddressManagement controller lives on the *Backend Manager* app, not on the
mobile API. probe110's SignIn got 401 for every App value, so get the handshake
right first (probe31/35 used /api/SignIn + SessionId header and got real data).

Steps:
1) /api/SignIn variants (User/Password/ClientType/App/Tenant/ComputerName) ->
   find one that returns a SessionId.
2) With a session: GET /api/AddressManagement/Addresses, /AddressManagement/*
   candidates, /api/Lizenz* / /api/Licence* (module list: is CRM/API licensed?),
   /api/UserManagement/Users/<user>/Permissions (which rights the API user has).
3) Enumerate AddressManagement controllers found in the assemblies.
Read-only GETs only; sign out at the end.
"""
import json
import os
import re
import ssl
import sys
import urllib.error
import urllib.request

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

BASE = "https://dc01:39104"
USER = os.environ.get("SL_USER", "plurality")
PASSWORD = os.environ.get("SL_PASSWORD", "zGH45TknjtT5jZ!")
CTX = ssl._create_unverified_context()
sid = ""


def call(method, path, body=None):
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return r.status, r.read(8000).decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read(300).decode("utf-8", "replace")
    except Exception as exc:
        return 0, f"{type(exc).__name__}: {exc}"


BODIES = [
    {"User": USER, "Password": PASSWORD},
    {"User": USER, "Password": PASSWORD, "App": "Api"},
    {"User": USER, "Password": PASSWORD, "ClientType": "Api"},
    {"User": USER, "Password": PASSWORD, "App": "BackendManager"},
    {"username": USER, "password": PASSWORD},
    {"User": USER, "Password": PASSWORD, "App": "Backend", "Tenant": "SL_MASERA"},
]
print("=== SignIn variants ===")
for b in BODIES:
    st, r = call("POST", "/api/SignIn", b)
    label = {k: v for k, v in b.items() if k != "Password"}
    print(f"  {label} -> {st} :: {r[:150].replace(chr(10), ' ')}")
    m = re.search(r'"SessionId"\s*:\s*"([^"]+)"', r)
    if m:
        sid = m.group(1)
        print("  SESSION OK")
        break

print("\n=== AddressManagement + licence + permissions (GET) ===")
PATHS = [
    "/api/AddressManagement/Addresses",
    "/api/AddressManagement/Addresses?top=2",
    "/api/AddressManagement/AddressPersons",
    "/api/AddressManagement/Persons",
    "/api/AddressManagement/AddressCategories",
    "/api/AddressManagement/AddressTypes",
    "/api/AddressManagement/Journals",
    "/api/AddressManagement/AddressJournals",
    "/api/AddressManagement/Addresses/10000",
    "/api/AddressManagement/Addresses/10000/Journals",
    "/api/AddressManagement/ContactKinds",
    "/api/AddressManagement/JournalKinds",
    "/api/Lizenz", "/api/Licence", "/api/Lizenzen", "/api/License",
    "/api/Tenants", "/api/UserManagement/Users",
    "/api/UserManagement/Users/plurality",
    "/api/UserManagement/Users/AI",
    "/api/UserManagement/Users/plurality/Permissions",
    "/api/UserManagement/Users/AI/Permissions",
    "/api/UserManagement/Permissions",
]
for p in PATHS:
    st, r = call("GET", p)
    print(f"GET {p} -> {st} :: {r[:220].replace(chr(10), ' ')}")

print("\n=== AddressManagement route templates inside the assemblies ===")
DIRS = [r"\\dc01\selectline$\Mobile Anwendungen\SelectLine API Backend\Assemblies.Net",
        r"\\dc01\selectline$\SL\Server\Backend",
        r"\\dc01\selectline$\Mobile Anwendungen\Manager"]
STR = re.compile(rb"[\x20-\x7e]{6,220}")
for d in DIRS[:2]:
    if not os.path.isdir(d):
        continue
    for f in sorted(os.listdir(d)):
        if not f.lower().endswith((".dll", ".exe")):
            continue
        p = os.path.join(d, f)
        try:
            if os.path.getsize(p) > 60 * 1024 * 1024:
                continue
            data = open(p, "rb").read()
        except Exception:
            continue
        hits = [m.group().decode("ascii", "replace") for m in STR.finditer(data)
                if b"/api/AddressManagement" in m.group() or b"/api/Journal" in m.group()]
        if hits:
            print(f"  ## {f}")
            for h in sorted(set(hits))[:40]:
                print("     ", h[:160])

try:
    call("POST", "/api/SignOut")
except Exception:
    pass
print("done")
