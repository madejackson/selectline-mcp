"""Probe #19: auth-header variants on data routes + registry tenant DB names.

Established: SignIn Api(8) -> 200 with SessionId (and a Jwt). Session routes
(SessionInformation -> 204, SignOut -> 200) accept the SessionId header, so the
session is authenticated. Every tenant-scoped data route -> 401
MissingAuthentication, and tenant binding (PUT, and tenant fields in SignIn,
incl. SL_MASERA/SL_MTK) is ignored.

Hypothesis: data routes authenticate via Authorization: Bearer <Jwt> (the login
response carries one) rather than the SessionId header, and/or need LoginId.
This probe prints the login response keys and tries header combos on two data
routes. Also scans the SelectLine registry keys for the real tenant/year DB
names (SL_MASERA, SL_MTK).
"""
from __future__ import annotations

import json
import ssl
import subprocess
import urllib.error
import urllib.request

BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()


def raw_call(method: str, path: str, headers: dict, body: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json", **headers}
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=20, context=CTX) as r:
            return {"status": r.status, "body": r.read(3000).decode("utf-8", "replace"),
                    "hdrs": dict(r.headers)}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace"), "hdrs": {}}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}", "hdrs": {}}


def registry() -> None:
    cmd = ("Get-ChildItem 'HKLM:\\SOFTWARE\\SelectLine','HKCU:\\SOFTWARE\\SelectLine',"
           "'HKLM:\\SOFTWARE\\WOW6432Node\\SelectLine' -Recurse -ErrorAction SilentlyContinue | "
           "ForEach-Object { $p=$_; Get-ItemProperty $p.PSPath -ErrorAction SilentlyContinue | "
           "ForEach-Object { $_.PSObject.Properties } | Where-Object { $_.Name -notmatch '^PS' -and "
           "$_.Value -match 'SL_|Mandant|20[0-9]{2}' } | ForEach-Object { \"$($p.Name)::$($_.Name)=$($_.Value)\" } | "
           "Select-Object -First 60 }")
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                             capture_output=True, text=True, timeout=60,
                             creationflags=0x08000000)
        print("REG:", (out.stdout or out.stderr)[:1800])
    except Exception as exc:  # noqa: BLE001
        print(f"REG failed: {type(exc).__name__}: {exc}")


def main() -> None:
    r = raw_call("POST", "/api/SessionManagement/SignIn", {},
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    print(f"login -> {r['status']}")
    try:
        d = json.loads(r["body"])
    except json.JSONDecodeError:
        print("login body (truncated, not JSON):", r["body"][:200])
        return
    print("login keys:", sorted(d.keys()))
    sid = d.get("SessionId", "")
    jwt = d.get("Jwt") or d.get("JWT") or d.get("Token") or ""
    lid = d.get("LoginId") or ""
    print(f"sid={sid[:16]} jwt={len(jwt)} loginId={lid[:16]}")

    combos = {
        "SessionId only": {"SessionId": sid},
        "Bearer only": {"Authorization": f"Bearer {jwt}"} if jwt else {},
        "SessionId+Bearer": {"SessionId": sid, "Authorization": f"Bearer {jwt}"} if jwt else {"SessionId": sid},
        "LoginId header": {"LoginId": lid} if lid else {},
        "SessionId+LoginId": {**{"SessionId": sid}, **({"LoginId": lid} if lid else {})},
        "SessionId+Tenant hdr": {"SessionId": sid, "TenantDatabaseName": "SL_MASERA"},
    }
    routes = ["/api/Accounting/Accounts", "/api/Customer/Customers", "/api/Article/Articles"]
    for label, hdrs in combos.items():
        if not hdrs:
            continue
        for route in routes[:2]:
            res = raw_call("GET", route, hdrs)
            print(f"{label} GET {route} -> {res['status']} :: {res['body'][:160]}".replace("\n", " "))
            if res["status"] == 200:
                break
        if res["status"] == 200:
            break

    registry()
    raw_call("POST", "/api/SessionManagement/SignOut", {"SessionId": sid})
    print("done")


if __name__ == "__main__":
    main()
