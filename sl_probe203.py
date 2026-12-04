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


def cols(table, frag):
    cur.execute(f"SELECT c.name FROM sys.columns c WHERE c.object_id=OBJECT_ID('dbo.{table}') "
                f"AND UPPER(c.name) LIKE '%{frag}%' ORDER BY c.column_id")
    return [r[0] for r in cur.fetchall()]


print("A adr=" + ",".join(cols("ADRESS", "KD") + cols("ADRESS", "NUMMER"))[:85])
print("B deb=" + ",".join(cols("DEBITOREN", "NUMMER") + cols("DEBITOREN", "ID"))[:85])
cur.execute("SELECT TOP 2 a.ADRESS_ID, d.KUNDEN_ID FROM dbo.ADRESS a JOIN dbo.DEBITOREN d "
            "ON a.ADRESS_ID = d.KUNDEN_ID WHERE d.KUNDEN_ID > 0")
rows = cur.fetchall()
con.close()
print("C rows=" + str([(r[0], r[1]) for r in rows][:2])[:85])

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
    print("D " + " ".join(f"{p}{n}={get('/Documents/' + p + str(n) + '/Journals')}" for p in ("K", "A", "L"))[:85])
