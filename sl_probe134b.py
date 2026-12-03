r"""Probe 134b: Backend Manager :39104 handshake + AddressManagement/licence/
permissions GETs ONLY (no SMB scan - probe134's share walk stalls the client).

probe130 found route templates that do not exist on /slmobileApi:
   /api/AddressManagement/Prospects/{prospectNumber}/Customer
   /api/AddressManagement/Customers/ConvertProspect
so an AddressManagement controller exists on the Backend Manager app. Find the
SignIn handshake, then read: AddressManagement routes, licence/module list,
and the API user's permission set. Read-only GETs; sign out.
"""
import json
import re
import ssl
import sys
import urllib.error
import urllib.request

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "zGH45TknjtT5jZ!"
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


print("=== SignIn variants ===")
BODIES = [
    {"User": USER, "Password": PASSWORD},
    {"User": USER, "Password": PASSWORD, "App": "Api"},
    {"User": USER, "Password": PASSWORD, "ClientType": "Api"},
    {"User": USER, "Password": PASSWORD, "App": "BackendManager"},
    {"username": USER, "password": PASSWORD},
    {"User": USER, "Password": PASSWORD, "App": "Backend", "Tenant": "SL_MASERA"},
    {"User": USER, "Password": PASSWORD, "Tenant": "SL_MASERA"},
]
for b in BODIES:
    st, r = call("POST", "/api/SignIn", b)
    label = {k: v for k, v in b.items() if k != "Password"}
    print(f"  {label} -> {st} :: {r[:170].replace(chr(10), ' ')}")
    m = re.search(r'"SessionId"\s*:\s*"([^"]+)"', r)
    if m:
        sid = m.group(1)
        print("  SESSION OK")
        break

print("\n=== AddressManagement / licence / permissions ===")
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
    "/api/Lizenz", "/api/Licenz", "/api/Licence", "/api/Lizenzen",
    "/api/Tenants",
    "/api/UserManagement/Users",
    "/api/UserManagement/Users/plurality",
    "/api/UserManagement/Users/AI",
    "/api/UserManagement/Users/plurality/Permissions",
    "/api/UserManagement/Users/AI/Permissions",
    "/api/UserManagement/Permissions",
    "/api/UserManagement/Users/plurality/DefaultTenants/Api",
]
for p in PATHS:
    st, r = call("GET", p)
    print(f"GET {p} -> {st} :: {r[:240].replace(chr(10), ' ')}")

try:
    call("POST", "/api/SignOut")
except Exception:
    pass
print("done")
