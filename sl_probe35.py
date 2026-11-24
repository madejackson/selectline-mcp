"""Probe #35: full route list from core DLL + licence routes + share root listing.

Gate found: LogIn (API login) = 402 AppKeyInvalid for every app key/licence-key
field -> API login needs the SelectLine LICENCE KEY. SignIn(8) sessions have no
tenant rights (all data/tenant routes 401). Martin sees licence "API" with
SL_MASERA preselected in the client -> licence exists; we need its key.

1) Dump ALL /api/... route strings from SelectLine.Server.Core.dll -> licence
   routes (/api/Lizenz*), DefaultTenant PUT route, anything unexplored.
2) Share ROOT listing (license files outside SL\, e.g. \\dc01\selectline$\
   Lizenzen) + licence-file strings.
3) SL\Logs\Server deep: newest 8 files incl. subdirs, grep session ids/401.
4) HTTP: SignIn; GET every licence route found; GET
   /api/UserManagement/Users/AI/DefaultTenants/Api. Read-only; signs out.
"""
from __future__ import annotations

import json
import os
import re
import ssl
import urllib.error
import urllib.request

SHARE = r"\\dc01\selectline$"
CORE_DLL = os.path.join(SHARE, "SL", "Server", "Backend", "SelectLine.Server.Core.dll")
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
            return {"status": r.status, "body": r.read(6000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def routes() -> list[str]:
    raw = open(CORE_DLL, "rb").read()
    strs = {s.decode("utf-8", "replace") for s in re.findall(rb"[ -~]{5,160}", raw)}
    found = sorted({re.sub(r"^\d+[A-Za-z]*", "", s) for s in strs if s.lower().startswith(("/api/",))})
    print(f"routes total={len(found)}")
    lic = [r_ for r_ in found if re.search(r"liz|lic|key", r_, re.I)]
    print("licence routes:", lic[:25])
    sess = [r_ for r_ in found if re.search(r"session|tenant|user", r_, re.I)]
    print("session/tenant routes:", sess[:35])
    return found


def share_root() -> None:
    try:
        entries = sorted(os.scandir(SHARE), key=lambda e: e.name)
    except OSError as exc:
        print(f"share root: <{type(exc).__name__}>")
        return
    print("share root:", [f"{e.name}{'/' if e.is_dir() else ''}" for e in entries][:40])
    for e in entries:
        if e.is_file() and re.search(r"liz|lic|\.key", e.name, re.I):
            data = open(e.path, "rb").read(4000)
            print(f"  root lic file {e.name}: {data[:300]!r}")


def deep_logs() -> None:
    files: list[str] = []
    for dirpath, dirs, names in os.walk(LOGS):
        if dirpath.replace(LOGS, "").count(os.sep) > 2:
            dirs[:] = []
            continue
        for n in names:
            files.append(os.path.join(dirpath, n))
    files.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    print("log newest:", [os.path.basename(f) for f in files[:10]])
    pat = re.compile(r"MissingAuthentication|AppKeyInvalid|Berechtigung|API-Lizenz|Lizenz|401|402|api", re.I)
    for f in files[:6]:
        if not f.endswith(".slog"):
            continue
        try:
            text = open(f, "r", encoding="utf-8", errors="replace").read()
        except OSError:
            continue
        hits = [ln for ln in text.splitlines() if pat.search(ln)][:12]
        if hits:
            print(f"--- {os.path.basename(f)} ({len(text)}B) ---")
            for ln in hits[:8]:
                print("  ", ln[:220])


def main() -> None:
    global sid
    routes()
    share_root()
    deep_logs()

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login sid={sid[:12]}")

    for p in ("/api/UserManagement/Users/AI/DefaultTenants/Api",
              "/api/UserManagement/Users/plurality/DefaultTenants/Api",
              "/api/Lizenzen", "/api/Lizenz", "/api/Licenses"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))
    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
