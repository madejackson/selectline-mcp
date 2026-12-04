import json
import os
import ssl
import urllib.request

import pyodbc

secrets = {}
for line in open(os.path.expanduser("secrets.env"), encoding="utf-8"):
    if "=" in line:
        k, v = line.split("=", 1)
        secrets[k.strip()] = v.strip()

CTX = ssl._create_unverified_context()
BASE = "https://dc01/slmobileApi"


def sql(q):
    con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;Trusted_Connection=yes;", timeout=8)
    try:
        cur = con.cursor()
        cur.execute(q)
        return cur.fetchall()
    except Exception as exc:
        return f"SQLERR {type(exc).__name__}"
    finally:
        con.close()


cols = sql("SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='ADRESS' AND TABLE_SCHEMA='SL_MASERA'")
if isinstance(cols, str):
    print(cols)
else:
    names = [r[0] for r in cols]
    keycols = [c for c in names if "NUMMER" in c.upper()][:4]
    print(f"keycols={','.join(keycols)} totalcols={len(names)}")
    rows = sql("SELECT TOP 3 NUMMER FROM SL_MASERA.ADRESS WHERE NUMMER > 0")
    print(f"nums={rows if isinstance(rows, str) else [r[0] for r in rows]}")

kat = sql("SELECT TOP 3 ID, BEZEICHNUNG FROM SL_MASERA.CRM_KONTAKTARTEN")
print(f"arten={kat if isinstance(kat, str) else [(r[0], str(r[1])[:12]) for r in kat]}")

tok = json.loads(urllib.request.urlopen(
    urllib.request.Request(BASE + "/Login",
                           data=json.dumps({"username": secrets["SL_USER"], "password": secrets["SL_PASSWORD"],
                                            "AppKey": secrets["SL_APP_KEY"]}).encode(),
                           headers={"Content-Type": "application/json"}),
    timeout=25, context=CTX).read())["AccessToken"]
H = {"Content-Type": "application/json", "Authorization": f"LoginId {tok}"}


def get(path):
    try:
        r = urllib.request.urlopen(urllib.request.Request(BASE + path, headers=H), timeout=20, context=CTX)
        return str(r.status)
    except urllib.error.HTTPError as e:
        return str(e.code)
    except Exception:
        return "ERR"


print("addr_keys=" + " ".join(f"{k}:{get('/AddressManagement/' + k)}" for k in ("A110020", "K110020", "L110020")))
