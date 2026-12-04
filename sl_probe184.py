import json
import os
import ssl
import urllib.request

secrets = {}
for line in open(os.path.expanduser("secrets.env"), encoding="utf-8"):
    if "=" in line:
        k, v = line.split("=", 1)
        secrets[k.strip()] = v.strip()

CTX = ssl._create_unverified_context()
BASE = "https://dc01/slmobileApi"
tok = json.loads(urllib.request.urlopen(
    urllib.request.Request(BASE + "/Login",
                           data=json.dumps({"username": secrets["SL_USER"], "password": secrets["SL_PASSWORD"],
                                            "AppKey": secrets["SL_APP_KEY"]}).encode(),
                           headers={"Content-Type": "application/json"}),
    timeout=25, context=CTX).read())["AccessToken"]
H = {"Content-Type": "application/json", "Authorization": f"LoginId {tok}"}


def get(path):
    try:
        r = urllib.request.urlopen(urllib.request.Request(BASE + path, headers=H), timeout=30, context=CTX)
        return r.read()
    except urllib.error.HTTPError as e:
        return f"HTTP{e.code}".encode()
    except Exception as e:
        return f"ERR {type(e).__name__}".encode()


spec = get("/swagger/docs/v1")
print(f"L1 spec_len={len(spec)}")
try:
    d = json.loads(spec)
    open("swagger_v1.json", "w", encoding="utf-8").write(json.dumps(d))
    paths = [p for p in d.get("paths", {}) if "journal" in p.lower()]
    print(f"L2 paths={len(d.get('paths', {}))} journal_paths={len(paths)} first={paths[0] if paths else ''}")
except Exception as e:
    print(f"L2 parse_fail {type(e).__name__} raw={spec[:80].decode('utf-8', 'replace')}")
