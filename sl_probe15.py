"""Probe #15: why does PUT SessionInformation 401? Wrapped body + per-tenant user info.

Facts: SignIn Api(8) -> SessionId OK (JWT user "AI", app "Api").
SessionInformation -> 204 (no tenant, even showAllTenants=true).
Data routes + PUT SessionInformation -> 401 MissingAuthentication.

Two hypotheses:
  H1 body shape: this API binds bodies by parameter name (login needed
     {"credentialsDto":{...}}), so a FLAT tenant PUT binds nothing -> empty update.
     Try {"sessionUserUpdateDto": {...}} and other binder names.
  H2 user assignment: login "plurality" = SelectLine user "AI", which may not be
     assigned to tenants ASERA / TK (SelectLine assigns users per Mandant).
     GET /api/CloudServices/Tenants/{t}/User/LoginInformations answers that.
Also lists real year-DB names via GET /api/CloudServices/Tenants/{t} (Years[]).
GETs + session-scoped PUT only; signs out at the end.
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
sid = ""


def call(method: str, path: str, body: dict | None = None) -> dict:
    hdrs = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        hdrs["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(30000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(700).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def show(label: str, method: str, path: str, body: dict | None = None, n: int = 350) -> dict:
    r = call(method, path, body)
    print(f"{label} {method} {path} -> {r['status']} :: {r['body'][:n]}".replace("\n", " "))
    return r


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login OK sid={sid[:12]}")

    # H2: does user AI exist in the tenants? What licenses/years are visible?
    show("tenants", "GET", "/api/CloudServices/Tenants", n=600)
    years: dict[str, list[str]] = {}
    for t in ("ASERA", "TK"):
        r = show("tenant", "GET", f"/api/CloudServices/Tenants/{t}", n=900)
        if r["status"] == 200:
            try:
                d = json.loads(r["body"])
                years[t] = [y.get("DatabaseName") for y in (d.get("Years") or []) if isinstance(y, dict)]
                print(f"   years[{t}] = {years[t]}")
            except json.JSONDecodeError:
                pass
        show("user login info", "GET", f"/api/CloudServices/Tenants/{t}/User/LoginInformations", n=400)
        show("login info", "GET", f"/api/CloudServices/Tenants/{t}/LoginInformations", n=400)
    show("app perms Api", "GET", "/api/SessionInformation/ApplicationPermissions/Api", n=500)
    show("acct tenant", "GET", "/api/Accounting/Tenants/ASERA", n=400)

    # H1: wrapped bodies, binder-name variants, with discovered years.
    year_of = {t: (years.get(t) or [None])[0] for t in ("ASERA", "TK")}
    combos: list[tuple[str, dict]] = []
    for t in ("ASERA", "TK"):
        y = year_of[t]
        for cand in (y, f"{t}2026", f"{t}2025"):
            combos.append((f"{t}/{cand}",
                           {"sessionUserUpdateDto": {"TenantDatabaseName": t, "YearDatabaseName": cand}}))
    combos.append(("ASERA alt binder", {"sessionInformationUpdateDto": {"TenantDatabaseName": "ASERA"}}))
    for label, body in combos:
        r = show("PUT wrapped", "PUT", "/api/SessionManagement/SessionInformation", body, n=250)
        if r["status"] in (200, 204):
            show("accounts", "GET", "/api/Accounting/Accounts", n=500)
            show("session", "GET", "/api/SessionManagement/SessionInformation", n=500)
            break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
