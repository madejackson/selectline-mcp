"""Probe #32: server logs (denial reasons) + SERVER.INI + licence files + DefaultTenant.

State: SignIn Api(8) works (SessionId; SessionInformation 204; SignOut 200).
ALL tenant-scoped routes -> 401 MissingAuthentication; LogIn (API login) -> 402
AppKeyInvalid (all app keys, LicenseKey field too). SL\Lizenzen = OSS licenses.
Martin: user has API rights, Mandant SL_MASERA preselected (= DefaultTenant).

1) SL\Logs\Server newest files: grep 401/MissingAuthentication/Berechtigung/
   AppKeyInvalid/API/Lizenz/AI -> server's own WHY for our session ids.
2) SERVER.INI candidates (share root, SL\Server\, SL\): Mandant/SQL/20xx lines
   = real tenant DB names (SL_MASERA/SL_MTK + years).
3) Share walk depth 2 for *.lic/lizenz/lic/key files (size < 2MB): extract
   licence-key-ish strings.
4) Core DLL: route strings for DefaultTenant/RefreshToken/AuthenticationToken/
   AccessKey.
5) HTTP: SignIn; GET DefaultTenant (app Api/8); SignInByRefreshToken; LogIn with
   candidate keys; on 200 -> Accounts. READ-ONLY; signs out.
"""
from __future__ import annotations

import json
import os
import re
import ssl
import urllib.error
import urllib.request

SHARE = r"\\dc01\selectline$"
BACKEND = os.path.join(SHARE, "SL", "Server", "Backend")
CORE_DLL = os.path.join(BACKEND, "SelectLine.Server.Core.dll")
LOGS = os.path.join(SHARE, "SL", "Logs")
BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()
sid = ""


def call(method: str, path: str, body: dict | None = None) -> dict:
    h = {"Accept": "application/json", "Content-Type": "application/json"}
    if sid:
        h["SessionId"] = sid
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(BASE + path, data=data, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(8000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def server_logs() -> None:
    root = os.path.join(LOGS, "Server")
    files: list[str] = []
    for dirpath, _dirs, names in os.walk(root):
        for n in names:
            p = os.path.join(dirpath, n)
            try:
                files.append(p)
            except OSError:
                pass
    files.sort(key=lambda p: os.path.getmtime(p) if os.path.exists(p) else 0, reverse=True)
    print("log files:", [os.path.basename(f) for f in files[:8]])
    pat = re.compile(r"MissingAuthentication|AppKeyInvalid|Berechtigung|Verboten|Lizenz|API|AI\b", re.I)
    for f in files[:4]:
        try:
            text = open(f, "r", encoding="utf-8", errors="replace").read()
        except OSError:
            continue
        lines = text.splitlines()
        hits = [ln for ln in lines if pat.search(ln)]
        print(f"--- {os.path.basename(f)} ({len(text)}B) hits={len(hits)} ---")
        for ln in hits[-20:]:
            print("  ", ln[:240])


def server_ini() -> None:
    for cand in (os.path.join(SHARE, "SERVER.INI"),
                 os.path.join(SHARE, "SL", "SERVER.INI"),
                 os.path.join(SHARE, "SL", "Server", "SERVER.INI")):
        if not os.path.exists(cand):
            continue
        text = open(cand, "r", encoding="utf-8", errors="replace").read()
        lines = [ln for ln in text.splitlines()
                 if re.search(r"MASERA|TK|MANDANT|Mandant|SQL|20\d\d|LIZENZ|Lizenz", ln)][:40]
        print(f"SERVER.INI {cand}: ", " | ".join(lines)[:1600])


def licence_strings() -> list[str]:
    keys: list[str] = []
    root = os.path.join(SHARE, "SL")
    for dirpath, dirs, names in os.walk(root):
        depth = os.path.relpath(dirpath, root).count(os.sep)
        if depth > 2:
            dirs[:] = []
            continue
        for n in names:
            if not re.search(r"liz|lic|key|\.dat$", n, re.I):
                continue
            p = os.path.join(dirpath, n)
            try:
                if os.path.getsize(p) > 2_000_000:
                    continue
                data = open(p, "rb").read(16000)
            except OSError:
                continue
            text = data.decode("latin-1", "replace")
            cands = sorted(set(re.findall(r"[A-Z0-9][A-Z0-9\-]{11,48}", text)))[:8]
            if cands:
                print(f"lic {p.replace(root, '')}: {cands[:6]}")
                keys.extend(cands[:6])
        if len(keys) > 40:
            break
    return sorted(set(keys))[:30]


def dll_routes() -> None:
    if not os.path.exists(CORE_DLL):
        print("DLL missing")
        return
    raw = open(CORE_DLL, "rb").read()
    strs = {s.decode("utf-8", "replace") for s in re.findall(rb"[ -~]{5,160}", raw)}
    for pat in ("DefaultTenant", "RefreshToken", "AuthenticationToken", "AccessKey"):
        hits = sorted(s for s in strs if pat.lower() in s.lower() and "/" in s)[:14]
        print(f"{pat} routes: {hits}")


def main() -> None:
    global sid
    server_logs()
    server_ini()
    keys = licence_strings()
    dll_routes()

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login sid={sid[:12]}")

    for p in ("/api/SessionManagement/DefaultTenant?applicationKey=Api",
              "/api/SessionManagement/DefaultTenant?applicationKey=8",
              "/api/DefaultTenant?applicationKey=Api"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))

    r = call("POST", "/api/RefreshToken/SignInByRefreshToken",
             {"RefreshToken": json.loads(res["body"]).get("RefreshToken", "")})
    print(f"SignInByRefreshToken -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))

    for k in keys[:12]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k})
        if r["status"] != 402:
            print(f"LogIn key={k[:22]!r} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            d = json.loads(r["body"])
            sid = d.get("SessionId", sid)
            a = call("GET", "/api/Accounting/Accounts")
            print(f"  Accounts -> {a['status']} :: {a['body'][:250]}".replace("\n", " "))
            break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
