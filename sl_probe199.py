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
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.ADRESS') ORDER BY c.column_id")
cols = [r[0] for r in cur.fetchall()]
numcol = next((c for c in cols if c.upper() == "NUMMER"), None)
idcol = next((c for c in cols if c.upper().endswith("ID") and "ADRESS" in c.upper()),
             next((c for c in cols if c.upper().endswith("ID")), None))
print(f"A idcol={idcol} numcol={numcol}")
if numcol:
    cur.execute(f"SELECT TOP 2 {numcol} FROM dbo.ADRESS WHERE {numcol} > 0")
    nums = [r[0] for r in cur.fetchall()]
else:
    nums = []
con.close()
print(f"B nums={nums[:2]}")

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
    print("C " + " ".join(f"{p}{n}={get('/Documents/' + p + str(n) + '/Journals')}" for p in ("K", "A", "L")))
