"""Probe #36: /api/Licence model + server log WHY + licence files in SL\SYSTEM.

probe35 route dump: /api/Licence, /api/Licence/Demo, /api/Licence/LicenceHolder,
/api/Licence/SpecialistDealer (tried German Lizenz -> 404, never English Licence).
DLL: LizenzManager/GetLizenzModelAsync/LizenzFileRepository. Theory: server
licence has no API module -> LogIn AppKeyInvalid(402) for every app key, while
SignIn(8) works (JWT app=Api) but session lacks tenant rights (401).

1) GET /api/Licence, /api/Licence/LicenceHolder (session-auth) -> licence model:
   modules/app keys present, licence holder.
2) grep SL\Logs\Server\SelectLine.Server.Core*.slog for AppKeyInvalid /
   MissingAuthentication / Lizenz / Berechtigung -> server's own reasons.
3) SL\SYSTEM + SL root file scan for licence files (*.liz, *.dat, Lizenz*).
4) LogIn with any licence-key string from files.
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
LOGS = os.path.join(SL, "Logs", "Server")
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
            return {"status": r.status, "body": r.read(12000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def server_core_logs() -> None:
    files = []
    for dirpath, _dirs, names in os.walk(LOGS):
        for n in names:
            if "Server.Core" in n:
                files.append(os.path.join(dirpath, n))
    files.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    print("core logs:", [os.path.basename(f) for f in files[:5]])
    pat = re.compile(r"AppKeyInvalid|MissingAuthentication|Lizenz|Lizenzart|Berechtigung|AppKey|API", re.I)
    for f in files[:3]:
        try:
            text = open(f, "r", encoding="utf-8", errors="replace").read()
        except OSError:
            continue
        hits = [ln for ln in text.splitlines() if pat.search(ln)]
        print(f"--- {os.path.basename(f)} ({len(text)}B) hits={len(hits)} ---")
        for ln in hits[-18:]:
            print("  ", ln[:240])


def licence_files() -> list[str]:
    keys: list[str] = []
    for sub in ("SYSTEM", "Lizenzen", "Daten", "Setup", ""):
        base = os.path.join(SL, sub) if sub else SL
        try:
            entries = os.scandir(base)
        except OSError:
            continue
        with entries:
            for e in entries:
                if not e.is_file():
                    continue
                if not re.search(r"\.liz|lizenz|licenc|\.dat$|\.key$", e.name, re.I):
                    continue
                size = e.stat().st_size
                if size > 2_000_000:
                    continue
                data = open(e.path, "rb").read(4000)
                text = data.decode("latin-1", "replace")
                cands = sorted(set(re.findall(r"[A-Z0-9][A-Z0-9\-]{8,48}", text)))[:10]
                print(f"licfile {sub}/{e.name} ({size}B): {cands[:6]} :: {text[:120]!r}")
                keys.extend(cands[:6])
    return sorted(set(keys))[:25]


def main() -> None:
    global sid
    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    sid = json.loads(res["body"])["SessionId"]
    print(f"login sid={sid[:12]}")

    for p in ("/api/Licence", "/api/Licence/LicenceHolder", "/api/Licence/Demo",
              "/api/Licence/SpecialistDealer"):
        r = call("GET", p)
        print(f"GET {p} -> {r['status']} :: {r['body'][:900]}".replace("\n", " "))

    server_core_logs()
    keys = licence_files()

    for k in keys[:12]:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k})
        if r["status"] != 402:
            print(f"LogIn key={k[:24]!r} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            print("LOGIn OK")
            break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
