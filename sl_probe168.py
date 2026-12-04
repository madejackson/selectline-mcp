import json
import os
import ssl
import urllib.request

secrets = {}
for line in open(os.path.expanduser("secrets.env"), encoding="utf-8"):
    if "=" in line:
        k, v = line.split("=", 1)
        secrets[k.strip()] = v.strip()

BASE = "https://dc01/slmobileApi"
CTX = ssl._create_unverified_context()
tok = json.loads(urllib.request.urlopen(
    urllib.request.Request(BASE + "/Login",
                           data=json.dumps({"username": secrets["SL_USER"],
                                            "password": secrets["SL_PASSWORD"],
                                            "AppKey": secrets["SL_APP_KEY"]}).encode(),
                           headers={"Content-Type": "application/json"}),
    timeout=25, context=CTX).read())["AccessToken"]
H = {"Content-Type": "application/json", "Authorization": f"LoginId {tok}"}


def call(method, path, body=None):
    data = json.dumps(body).encode() if body is not None else None
    req = urllib.request.Request(BASE + path, data=data, method=method, headers=H)
    try:
        r = urllib.request.urlopen(req, timeout=25, context=CTX)
        return f"{r.status}"
    except urllib.error.HTTPError as e:
        return f"{e.code}"
    except Exception as e:
        return f"ERR {type(e).__name__}"


print("GET_addr=" + call("GET", "/AddressManagement/Adresse?email=a@b.ch"))
print("POST_addr_empty=" + call("POST", "/AddressManagement/Adresse", {}))
print("POST_adress_empty=" + call("POST", "/AddressManagement/Adress", {}))
print("POST_journal_empty=" + call("POST", "/Journal", {}))
print("POST_kontakt_empty=" + call("POST", "/Kontakt", {}))
print("GET_offene_posten=" + call("GET", "/Accounting/OffenePosten"))
