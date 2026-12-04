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
cur.execute("SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.ADRESS') "
            "AND UPPER(c.name) LIKE '%NUM%' ORDER BY c.column_id")
numc = [r[0] for r in cur.fetchall()]
print("A numcols=" + ",".join(numc[:5])[:80])
if numc:
    nc = numc[0]
    cur.execute(f"SELECT TOP 2 ADRESS_ID, {nc} FROM dbo.ADRESS WHERE {nc} > 0 ORDER BY ADRESS_ID DESC")
    rows = cur.fetchall()
    print("B rows=" + str([(r[0], r[1]) for r in rows][:2])[:80])
else:
    rows = []
con.close()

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


if rows:
    n = rows[0][1]
    print("C " + " ".join(f"{p}{n}={get('/Documents/' + p + str(n) + '/Journals')}" for p in ("K", "A", "L"))[:80])
print("D known=" + " ".join(f"{k}={get('/Documents/' + k + '/Journals')}" for k in ("R110020", "FAU563"))[:80])
