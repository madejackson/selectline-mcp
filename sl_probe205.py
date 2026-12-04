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
cur.execute("SELECT TOP 2 KUNDEN_ID, Nummer FROM dbo.DEBITOREN WHERE Nummer > 0 ORDER BY KUNDEN_ID DESC")
rows = cur.fetchall()
print("A deb=" + str([(r[0], r[1]) for r in rows][:2])[:80])
cur.execute("SELECT TOP 2 BELEG_ID, Nummer FROM dbo.BELEG WHERE Nummer > 0 ORDER BY BELEG_ID DESC")
b = cur.fetchall()
print("B beleg=" + str([(r[0], r[1]) for r in b][:2])[:80])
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
    print("C " + " ".join(f"{p}{n}={get('/Documents/' + p + str(n) + '/Journals')}" for p in ("K", "A"))[:80])
if b:
    m = b[0][1]
    print("D " + " ".join(f"{p}{m}={get('/Documents/' + p + str(m) + '/Journals')}" for p in ("R", "FAU"))[:80])
