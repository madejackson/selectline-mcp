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

con = pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\\SELECTLINE;"
                     "Database=SL_MASERA;Trusted_Connection=yes;", timeout=8)
cur = con.cursor()
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.ADRESS') AND c.name LIKE '%NUM%'")
numcols = [r[0] for r in cur.fetchall()]
nums = []
if numcols:
    cur.execute(f"SELECT TOP 2 {numcols[0]} FROM dbo.ADRESS WHERE {numcols[0]} > 0")
    nums = [r[0] for r in cur.fetchall()]
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.CRM_KONTAKTE') AND c.name LIKE '%ADRESS%'")
kt = [r[0] for r in cur.fetchall()]
con.close()
print(f"L1 nc={','.join(numcols[:3])[:60]} nums={nums[:2]}")
print(f"L2 kta_adr={','.join(kt[:4])[:60]}")

CTX = ssl._create_unverified_context()
tok = json.loads(urllib.request.urlopen(
    urllib.request.Request("https://dc01/slmobileApi/Login",
                           data=json.dumps({"username": secrets["SL_USER"], "password": secrets["SL_PASSWORD"],
                                            "AppKey": secrets["SL_APP_KEY"]}).encode(),
                           headers={"Content-Type": "application/json"}),
    timeout=25, context=CTX).read())["AccessToken"]
H = {"Content-Type": "application/json", "Authorization": f"LoginId {tok}"}


def get(path):
    try:
        r = urllib.request.urlopen(urllib.request.Request("https://dc01/slmobileApi" + path, headers=H),
                                   timeout=20, context=CTX)
        return str(r.status)
    except urllib.error.HTTPError as e:
        return str(e.code)
    except Exception:
        return "E"


if nums:
    n = nums[0]
    print("L3 " + " ".join(f"{p}{n}={get('/Documents/' + p + str(n) + '/Journals')}" for p in ("K", "A", "L")))
