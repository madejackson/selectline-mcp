r"""Probe 138: definitive answer from the live spec + the address-write route it has.

probe137 got the registry: https://dc01/slmobileApi/swagger/docs/v1 ->
"SelectLine.Erp.WebApi.WebHost" v1, 224 paths.

Key facts to nail down:
1) full path list (probe137 truncated at 160 lines) + explicit check for
   AddressManagement / OpportunityManagement / CampaignManagement / PUT Journals.
2) journal routes: which verbs each has (POST on addresses? none?).
3) the registered address-write routes and their permission keys:
   POST /Prospects/{n}/Customer  (ConvertProspect = the AddressManagement route
   the assemblies expose as /api/AddressManagement/Prospects/{n}/Customer).
   POST/PUT ContactPersons. Probe with '{}' -> validation/permission answer, no writes.
4) schema for POST /Customers/{n}/ContactPersons and POST /Customers (fields needed
   once rights exist) + POST /Documents/{key}/Journals (journal shape).
Read-only GETs + invalid '{}' probes.
"""
import json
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


def raw(method, path, data=None):
    h = {"Accept": "application/json"}
    if data is not None:
        h["Content-Type"] = "application/json"
    if tok:
        h["Authorization"] = tok
    url = path if path.startswith("http") else w.BASE + path
    req = urllib.request.Request(url, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=60, context=CTX) as r:
            return r.status, r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read(400).decode("utf-8", "replace")
    except Exception as exc:
        return 0, f"{type(exc).__name__}: {exc}"


st, b = raw("POST", "/Login", data=json.dumps(
    {"username": w.USER, "password": w.PASSWORD, "AppKey": w.APP_KEY}).encode())
tok = "LoginId " + json.loads(b)["AccessToken"]
print("login", st)

st, txt = raw("GET", "https://dc01/slmobileApi/swagger/docs/v1")
spec = json.loads(txt)
paths = spec.get("paths") or {}
open(r"C:\Code\Selectline\api_spec_v1.json", "w", encoding="utf-8").write(txt)
print(f"spec paths={len(paths)} title={spec['info'].get('title')} saved api_spec_v1.json")

print("\n=== module presence in the deployed registry ===")
for mod in ("AddressManagement", "OpportunityManagement", "CampaignManagement",
            "Addresses", "ContactPersons", "Employees", "Journals"):
    hits = [p for p in paths if mod.lower() in p.lower()]
    print(f"  {mod:20s} {len(hits):3d}  {hits[:6]}")

print("\n=== every route with POST/PUT/DELETE on business-partner + journals ===")
for p, item in sorted(paths.items()):
    verbs = sorted(k.upper() for k in (item or {}) if k.lower() in
                   ("get", "put", "post", "delete", "patch"))
    if "POST" in verbs or "PUT" in verbs or "DELETE" in verbs:
        if any(x in p.lower() for x in ("journal", "customer", "prospect",
                                        "supplier", "employee", "contact")):
            print(f"  {','.join(verbs):20s} {p}")

print("\n=== journal verb map ===")
for p, item in sorted(paths.items()):
    if "journal" in p.lower():
        verbs = sorted(k.upper() for k in (item or {}) if k.lower() in
                       ("get", "put", "post", "delete", "patch"))
        print(f"  {','.join(verbs):20s} {p}")

def probe(method, path):
    st, bb = raw(method, path, data=b"{}")
    try:
        j = json.loads(bb)
        tag = f"{j.get('StatusCode')} {j.get('ResponseIdDescription', '')} detail={j.get('Details')}"
    except Exception:
        tag = bb[:70].replace("\n", " ")
    print(f"  {method:4s} {path:52s} -> {st} {tag}")

print("\n=== address-write route probes (invalid {} = no writes) ===")
probe("POST", "/Prospects/2/Customer")
probe("POST", "/Customers/10000/ContactPersons")
probe("PUT", "/Customers/10000/ContactPersons/11984")
probe("POST", "/Prospects/2/ContactPersons")
probe("POST", "/Suppliers/70001/ContactPersons")
probe("POST", "/Customers")
probe("PUT", "/Customers/10000")
probe("POST", "/Documents/R110020/Journals")
probe("POST", "/Customers/10000/Journals")
probe("PUT", "/Journals/620641e3-1a29-4898-9281-e831da97f814")

print("\n=== schemas ===")
defs = spec.get("definitions") or {}


def schema_for(method, path):
    item = paths.get(path) or {}
    op = item.get(method.lower()) or {}
    params = op.get("parameters") or []
    out = []
    for prm in params:
        sch = prm.get("schema") or {}
        ref = sch.get("$ref", "")
        if ref:
            name = ref.split("/")[-1]
            d = defs.get(name, {})
            out.append((prm.get("name"), name, d.get("required"), list((d.get("properties") or {}).keys())[:30]))
    return out


for method, path in (("post", "/Customers/{customerNumber}/ContactPersons"),
                     ("post", "/Customers"),
                     ("post", "/Documents/{documentKey}/Journals")):
    print(f"\n  {method.upper()} {path}")
    for name, ref, req, props in schema_for(method, path):
        print(f"    body param={name} model={ref} required={req}")
        print(f"    fields: {props}")
print("done")
