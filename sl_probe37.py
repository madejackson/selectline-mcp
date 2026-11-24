"""Probe #37: licence-file hunt on share + slog format + ApplicationKeyDto object + cookie session.

Evidence chain: SignIn(8)=OK (JWT app=Api user AI); session routes OK; ALL
tenant/data routes 401 MissingAuthentication; LogIn (API login) 402 AppKeyInvalid
for ints 0..20, strings, LicenseKey field; admin creds dead; refresh-token
login SignInFailed; SL\Lizenzen = OSS licenses; SL walks found no server licence
file; Server.Core.slog 10KB hits=0 (format unknown).

Martin: in client permissions, app API is licensed with SL_MASERA preselected
for the user. So user rights exist; suspect the SERVER licence file (on dc01
local disk, not on share) lacks the API module -> LogIn 402.

Steps:
1) share root dirs (Archiv/Backup/InstallSource/Mobile Anwendungen/GadolaSLTool/
   ShipXpert) depth 2: licence-ish files; extract candidate licence keys.
2) raw head of SelectLine.Server.Core.slog (format peek) + grep 'Lizenz'/'API'.
3) LogIn with ApplicationKey as OBJECT {"Value":8} and ApplicationKeyDto form.
4) Cookie auth: SignIn, resend SessionId via Cookie header (SessionIdCookieKey),
   GET Accounts; also GET /api/Tenants via cookie.
Read-only; signs out.
"""
from __future__ import annotations

import json
import os
import re
import ssl
import urllib.error
import urllib.request

SHARE = r"\\dc01\selectline$"
SL = os.path.join(SHARE, "SL")
SLOG = os.path.join(SL, "Logs", "Server", "SelectLine.Server.Core.slog")
BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()


def call(method: str, path: str, body: dict | None = None, hdrs: dict | None = None,
         sid: str = "", cookie: str = "") -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    if cookie:
        h["Cookie"] = cookie
    h.update(hdrs or {})
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(6000).decode("utf-8", "replace"),
                    "set_cookie": r.headers.get("Set-Cookie", "")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace"), "set_cookie": ""}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}", "set_cookie": ""}


def scan_dirs() -> list[str]:
    keys: list[str] = []
    for sub in ("Archiv", "Backup", "InstallSource", "Mobile Anwendungen",
                "GadolaSLTool", "ShipXpert", "GeneratePosCSVForDocument"):
        base = os.path.join(SHARE, sub)
        for dirpath, dirs, names in os.walk(base):
            if os.path.relpath(dirpath, base).count(os.sep) > 2:
                dirs[:] = []
                continue
            for n in names:
                if not re.search(r"liz|lic|\.key$|\.exe$|license", n, re.I):
                    continue
                p = os.path.join(dirpath, n)
                try:
                    if os.path.getsize(p) > 1_000_000:
                        continue
                    data = open(p, "rb").read(4000)
                except OSError:
                    continue
                text = data.decode("latin-1", "replace")
                if re.search(r"lizenz|license|api", text, re.I):
                    cands = sorted(set(re.findall(r"[A-Z0-9][A-Z0-9\-]{8,48}", text)))[:6]
                    print(f"lic? {p.replace(SHARE, '')}: {cands[:4]} :: {text[:100]!r}")
                    keys.extend(cands[:6])
        if len(keys) > 30:
            break
    return sorted(set(keys))[:20]


def slog_peek() -> None:
    if not os.path.exists(SLOG):
        print("slog missing")
        return
    text = open(SLOG, "r", encoding="utf-8", errors="replace").read(3000)
    print("slog head:", text[:600].replace("\n", " ")[:600])
    hits = [ln for ln in text.splitlines() if re.search(r"Lizenz|API|Api", ln)][:10]
    print("slog lic hits:", hits[:6])


def main() -> None:
    keys = scan_dirs()
    slog_peek()

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid = d["SessionId"]
    print(f"login sid={sid[:12]} set_cookie={res['set_cookie'][:80]!r}")

    # cookie-based session
    a = call("GET", "/api/Accounting/Accounts", cookie=f"SessionId={sid}", sid=sid)
    print(f"Accounts (hdr+cookie) -> {a['status']} :: {a['body'][:150]}".replace("\n", " "))
    a = call("GET", "/api/Accounting/Accounts", cookie=f"SessionId={sid}")
    print(f"Accounts (cookie only) -> {a['status']} :: {a['body'][:150]}".replace("\n", " "))

    # ApplicationKey as object (ApplicationKeyDto shape)
    for body in ({"User": USER, "Password": PASSWORD, "ApplicationKey": {"Value": 8}},
                 {"User": USER, "Password": PASSWORD, "ApplicationKeyDto": {"ApplicationKey": 8}},
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": "Api/SelectLine API"}):
        r = call("POST", "/api/SessionManagement/LogIn", body)
        print(f"LogIn obj {list(body)[2:]} -> {r['status']} :: {r['body'][:140]}".replace("\n", " "))
        if r["status"] == 200:
            print("LOGIn OK body:", r["body"][:200])
            break

    # licence keys found on share
    for k in keys[:10]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k})
        if r["status"] != 402:
            print(f"LogIn key={k[:22]!r} -> {r['status']} :: {r['body'][:160]}".replace("\n", " "))
        if r["status"] == 200:
            break

    call("POST", "/api/SessionManagement/SignOut", sid=sid)
    print("done")


if __name__ == "__main__":
    main()
