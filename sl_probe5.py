"""SelectLine handshake probe #5 - FLAT body + IIS variants. READ-ONLY.

Binding analysis from att_13/att_14:
  * wrapped {"credentialsDto": {...}} binds top-level -> User/Password missing (400)
  * wrapped + enum-NAME AppKey -> 402 AppKeyInvalid (license check short-circuits first)
  * unwrapped + int AppKey -> binder error (AppKey is String in the DTO)
Untested: FLAT body {"User":...,"Password":...,"AppKey":"<enum name>"} - the
canonical LogInCredentialsDto shape. Also probe the IIS Webapi (the /slmobileApi
prefix the user quoted) - it uses the LoginId scheme from web.config.
Never sends ForceSignOutMyOtherApplicationSessions.
"""
from __future__ import annotations

import json
import ssl
import urllib.error
import urllib.request

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()


def call(method: str, url: str, body: dict | None = None, headers: dict | None = None) -> dict:
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    hdrs.update(headers or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(url, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=20, context=CTX) as r:
            return {"status": r.status, "headers": dict(r.headers),
                    "body": r.read(30000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "headers": dict(e.headers), "body": e.read(1500).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "headers": {}, "body": f"{type(e).__name__}: {e}"}


def after_login(res: dict) -> None:
    token = ""
    for k, v in res["headers"].items():
        if k.lower() == "sessionid":
            token = v
    try:
        d = json.loads(res["body"])
        token = token or str(d.get("SessionId") or d.get("PublicSessionId") or d)
    except json.JSONDecodeError:
        pass
    print(f"LOGIN OK: token={token[:80]}")
    print("full body:", res["body"][:1200])
    for path in ("/api/SessionManagement/SessionInformation", "/swagger/v1/swagger.json"):
        r = call("GET", BASE + path, headers={"SessionId": token})
        print(f"GET {path} -> {r['status']} len={len(r['body'])}")
        if r["status"] == 200:
            print(r["body"][:1200])


def main() -> None:
    names = ["Api", "ApiBackend", "Mobile", "Erp", "Accounting", "Server", "Wages",
             "ItemManager", "PcCashDesk", "CashJournal", "Bde", "Mde", "Shopware",
             "Shipping", "Production", "Crm", "ModuleService", "Shopify", "ComErp",
             "ComAccounting", "ComWages", "Dms", "Dashboard"]

    print("=== FLAT LogIn: User/Password/AppKey at top level ===")
    for name in names:
        res = call("POST", BASE + "/api/SessionManagement/LogIn",
                   {"User": USER, "Password": PASSWORD, "AppKey": name})
        print(f"flat AppKey='{name}' -> {res['status']} :: {res['body'][:300]}")
        if res["status"] == 200:
            after_login(res)
            return

    print("=== FLAT SignIn: ApplicationKey as int ===")
    for key in (8, 15, 7, 1, 2, 0):
        res = call("POST", BASE + "/api/SessionManagement/SignIn",
                   {"User": USER, "Password": PASSWORD, "ApplicationKey": key,
                    "ComputerName": "nb03"})
        print(f"flat SignIn key={key} -> {res['status']} :: {res['body'][:300]}")
        if res["status"] == 200:
            after_login(res)
            return

    print("=== IIS Webapi (LoginId scheme, the /slmobileApi prefix) ===")
    for url in ("https://dc01/slmobileApi/help", "https://dc01:443/slmobileApi/help",
                BASE + "/slmobileApi/swagger/v1/swagger.json",
                "https://dc01/slmobileApi/api/SessionManagement/LogIn"):
        res = call("GET", url)
        print(f"GET {url} -> {res['status']} :: {res['body'][:200]}")

    print("=== IIS Webapi login (LoginId) ===")
    for body in ({"LoginName": USER, "Passwort": PASSWORD},
                 {"loginName": USER, "password": PASSWORD}):
        res = call("POST", "https://dc01/slmobileApi/api/SessionManagement/LogIn", body)
        print(f"IIS LogIn {list(body)} -> {res['status']} :: {res['body'][:250]}")
        if res["status"] == 200:
            print("IIS LOGIN OK", res["body"][:800])
            return


if __name__ == "__main__":
    main()
