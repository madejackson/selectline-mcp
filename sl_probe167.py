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


def call(method, path, body=None):
    data = json.dumps(body).encode() if body is not None else b"{}"
    req = urllib.request.Request(BASE + path, data=data, method=method,
                                 headers={"Content-Type": "application/json"})
    try:
        r = urllib.request.urlopen(req, timeout=25, context=CTX)
        return r.status, r.read(200).decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read(200).decode("utf-8", "replace")
    except Exception as e:
        return None, f"{type(e).__name__} {str(e)[:100]}"


st, tok = call("POST", "/Login", {"username": secrets["SL_USER"], "password": secrets["SL_PASSWORD"],
                                  "AppKey": secrets["SL_APP_KEY"]})
print(f"login={st} raw={tok[:120]}")
