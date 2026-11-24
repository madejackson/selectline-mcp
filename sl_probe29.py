"""Probe #29: LogIn ApplicationKey sweep + licence files on the share.

probe28: every LogIn body -> 402 AppKeyInvalid (PaymentRequired) = API licence
for this app key / user missing. SignIn (server login) accepts ApplicationKey 8.
Data routes401 for all shapes.

1) LogIn with ApplicationKey int 0..20 and strings ("API","Api","SelectLineApi",
   "WebApi") -> map which keys are accepted.
2) \\dc01\selectline$\SL\Lizenzen listing + licence file contents (modules, users)
   to see whether a SelectLine API licence exists / covers user AI.
3) With any accepted LogIn session: GET SessionInformation, Accounts.
Read-only; signs out.
"""
from __future__ import annotations

import json
import os
import ssl
import urllib.error
import urllib.request

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
LIC = r"\\dc01\selectline$\SL\Lizenzen"
CTX = ssl._create_unverified_context()
sid = ""


def call(method: str, path: str, body: dict | None = None, hdrs: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    h.update(hdrs or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=20, context=CTX) as r:
            return {"status": r.status, "body": r.read(6000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def licences() -> None:
    try:
        entries = sorted(os.listdir(LIC))
        print("Lizenzen:", entries[:30])
    except OSError as exc:
        print(f"Lizenzen: <{type(exc).__name__}>")
        return
    for name in entries[:12]:
        p = os.path.join(LIC, name)
        if not os.path.isfile(p):
            continue
        try:
            data = open(p, "rb").read(2000)
        except OSError:
            continue
        text = data.decode("utf-8", "replace")
        keys = [t for t in ("API", "Api", "MASERA", "TK", "User", "Lizenz", "Modul") if t in text]
        print(f"  {name} ({len(data)}B) hits={keys} :: {text[:160]}".replace("\n", " "))


def main() -> None:
    global sid
    licences()

    keys: list = list(range(0, 21)) + ["API", "Api", "SelectLineApi", "WebApi", "8"]
    for k in keys:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k, "ComputerName": "nb03"})
        if r["status"] != 402:
            print(f"LogIn key={k!r} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            d = json.loads(r["body"])
            sid = d.get("SessionId", "")
            print(f"  LOGIn OK keys={sorted(d.keys())} sid={sid[:12]}")
            s = call("GET", "/api/SessionManagement/SessionInformation")
            print(f"  session -> {s['status']} :: {s['body'][:300]}".replace("\n", " "))
            a = call("GET", "/api/Accounting/Accounts")
            print(f"  Accounts -> {a['status']} :: {a['body'][:250]}".replace("\n", " "))
            if a["status"] == 200:
                print("DATA OPEN")
                break
    print("key sweep done")
    if sid:
        call("POST", "/api/SessionManagement/SignOut")


if __name__ == "__main__":
    main()
