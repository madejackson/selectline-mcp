"""Probe 128: address-class (Daten.AD) route discovery + permission keys.

Goal: journals attach to *addresses*, and Adresse is its own data class
(JOURNALTABELLEN Blobkey CR -> TabellenName 'Adresse'), distinct from Kunde
(KU) / Interessent (IN) / Lieferant (LI). Enumerate every candidate address
route on the live API and report status + permission key, so we can tell
'registered route, missing right' (403) from 'route not registered' (405/404).

Uses invalid '{}' payloads: validation runs before the write, so nothing is
persisted.
"""
import json, ssl, sys, time, urllib.request

sys.path.insert(0, r"C:\Code\Selectline")
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import selectline_wrapper as w

w._load_secrets_file()
ctx = ssl.create_default_context()
ctx.check_hostname = False
ctx.verify_mode = ssl.CERT_NONE
tok = None


def raw(method, path, data=None):
    h = {"Accept": "application/json"}
    if data is not None:
        h["Content-Type"] = "application/json"
    if tok:
        h["Authorization"] = tok
    req = urllib.request.Request(w.BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=40, context=ctx) as r:
            return r.status, r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read(400).decode("utf-8", "replace")


for i in range(4):
    st, b = raw("POST", "/Login", data=json.dumps(
        {"username": w.USER, "password": w.PASSWORD, "AppKey": w.APP_KEY}).encode())
    if st == 200 and "AccessToken" in b:
        break
    print(f"login retry {i} -> {st} {b[:120]}")
    time.sleep(5)
tok = "LoginId " + json.loads(b)["AccessToken"]
print("login", st)


def probe(method, path, payload=b"{}"):
    st, bb = raw(method, path, data=payload)
    try:
        j = json.loads(bb)
        tag = f"{j.get('StatusCode')} {j.get('ResponseIdDescription', '')} detail={j.get('Details')}"
        n = len(j) if isinstance(j, list) else ""
    except Exception:
        tag = bb[:60].replace("\n", " ")
        n = ""
    print(f"{method:5s} {path:56s} -> {st} {tag} {n}")


GETS = [
    "/Addresses", "/Addresses/10000", "/Addresses?limit=2",
    "/Adressen", "/Adressen/10000",
    "/Address", "/Address/10000",
    "/AddressManagement/Addresses", "/AddressManagement/Addresses?top=2",
    "/AddressManagement/Addresses/10000", "/AddressManagement/AddressPersons",
    "/AddressManagement/AddressPersons?top=2", "/AddressManagement/Persons",
    "/AddressManagement/AddressTypes", "/AddressManagement/AddressCategories",
    "/AddressManagement/AddressCategories/1/Journals",
    "/AddressManagement/AddressGroups", "/AddressManagement/AddressFields",
    "/AddressManagement/AddressContactKinds", "/AddressManagement/ContactKinds",
    "/AddressManagement/Journals", "/AddressManagement/AddressJournals",
    "/AddressManagement/Address/10000/Journals",
    "/Addresses/10000/Journals", "/Address/10000/Journals",
    "/CRM/Addresses", "/CRM/Addresses/10000", "/CRM/Addresses/10000/Journals",
    "/Contacts", "/Contacts/10000", "/Contacts/11984/Journals",
    "/ContactPersons/11984", "/ContactPersons/11984/Journals",
    "/Persons", "/Persons/11984", "/Persons/11984/Journals",
]
print("=== GET candidates ===")
for p in GETS:
    probe("GET", p)

print("=== write candidates (invalid {} payload) ===")
WRITES = [
    ("POST", "/Addresses"), ("PUT", "/Addresses/10000"),
    ("POST", "/Addresses/10000/Journals"), ("PUT", "/Addresses/10000/Journals"),
    ("POST", "/AddressManagement/Addresses"),
    ("PUT", "/AddressManagement/Addresses/10000"),
    ("POST", "/AddressManagement/Addresses/10000/Journals"),
    ("POST", "/AddressManagement/AddressJournals"),
    ("POST", "/AddressManagement/LinkJournal"),
    ("POST", "/AddressManagement/Journals"),
    ("POST", "/CRM/Addresses/10000/Journals"),
    ("POST", "/Contacts/11984/Journals"),
    ("PUT", "/Journals/620641e3-1a29-4898-9281-e831da97f814"),
]
for m, p in WRITES:
    probe(m, p)
print("done")
