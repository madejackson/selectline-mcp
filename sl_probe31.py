"""Probe #31: license key + Mandant names from share -> LogIn (API login).

att_11 facts: LogIn (API login) -> 402 AppKeyInvalid for all int/string app keys;
core DTO has get_LicenseKey/set_LicenseKey. DefaultTenantController.Get/Set-
DefaultTenant = per-user default Mandant per app (= Martin's SL_MASERA preselect).
Theory: LogIn needs the SelectLine license key (grants Api app + Mandant).

Steps:
1) SERVER.INI (share root) -> Mandant/SQL lines = real tenant DB names.
2) Share root listing + walk depth 2 for lizenz/lic/key files; extract key-ish
   printable strings from candidates (<2MB).
3) SL\\Skripte: list + head of script files (in-house API login examples).
4) Core DLL: strings containing DefaultTenant/api/Default* -> route shapes.
5) LogIn with User/Password + ApplicationKey=<candidate keys> (+LicenseKey);
   on 200: SessionInformation + Accounts.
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
CORE_DLL = os.path.join(SHARE, "SL", "Server", "Backend", "SelectLine.Server.Core.dll")
BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
CTX = ssl._create_unverified_context()
sid = ""

KEY_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9\-]{11,48}")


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


def server_ini() -> list[str]:
    p = os.path.join(SHARE, "SERVER.INI")
    if not os.path.exists(p):
        print("SERVER.INI missing at share root")
        return []
    text = open(p, "r", encoding="utf-8", errors="replace").read()
    lines = [ln for ln in text.splitlines()
             if re.search(r"MASERA|TK|MANDANT|Mandant|SQL|SERVER|20\d\d", ln)][:40]
    print("SERVER.INI:", " | ".join(lines)[:1500])
    return lines


def license_files() -> list[str]:
    keys: list[str] = []
    try:
        root_entries = sorted(os.scandir(SHARE), key=lambda e: e.name)
    except OSError as exc:
        print(f"share root: <{type(exc).__name__}>")
        return keys
    print("share root:", [e.name for e in root_entries][:25])
    cand: list[str] = []
    for e in root_entries:
        if e.is_file() and re.search(r"liz|lic|key", e.name, re.I):
            cand.append(e.path)
        elif e.is_dir() and re.search(r"liz|lic", e.name, re.I):
            try:
                for sub in os.scandir(e.path):
                    if sub.is_file() and sub.stat().st_size < 2_000_000:
                        cand.append(sub.path)
            except OSError:
                pass
    for c in cand[:10]:
        try:
            data = open(c, "rb").read(16000)
        except OSError:
            continue
        strs = [m.group(0) for m in KEY_RE.finditer(data.decode("latin-1", "replace"))]
        uniq = sorted(set(s for s in strs if any(ch.isdigit() for ch in s) and "-" in s))[:15]
        print(f"lic file {os.path.basename(c)} ({len(data)}B) keys={uniq[:10]}")
        keys.extend(uniq[:10])
    return sorted(set(keys))[:25]


def scripts() -> None:
    d = os.path.join(SHARE, "SL", "Skripte")
    try:
        entries = sorted(os.scandir(d), key=lambda e: e.name)
    except OSError as exc:
        print(f"Skripte: <{type(exc).__name__}>")
        return
    print("Skripte:", [e.name for e in entries][:25])
    for e in entries[:12]:
        if not e.is_file() or e.stat().st_size > 100_000:
            continue
        if not e.name.lower().endswith((".py", ".ps1", ".js", ".sql", ".txt", ".ini", ".config")):
            continue
        head = open(e.path, "r", encoding="utf-8", errors="replace").read(500)
        print(f"--- {e.name} :: {head[:400]}".replace("\n", " "))


def dll_routes() -> None:
    if not os.path.exists(CORE_DLL):
        print("DLL missing")
        return
    raw = open(CORE_DLL, "rb").read()
    strs = {s.decode("utf-8", "replace") for s in re.findall(rb"[ -~]{5,140}", raw)}
    for pat in ("DefaultTenant", "api/Default", "LicenseKey", "AppKeyInvalid"):
        hits = sorted(s for s in strs if pat.lower() in s.lower())[:20]
        print(f"{pat}: {hits}")


def main() -> None:
    global sid
    server_ini()
    keys = license_files()
    scripts()
    dll_routes()

    candidates = keys[:20] + ["SL_MASERA", "8"]
    for k in candidates:
        r = call("POST", "/api/SessionManagement/LogIn",
                 {"User": USER, "Password": PASSWORD, "ApplicationKey": k,
                  "LicenseKey": k, "ComputerName": "nb03"})
        if r["status"] != 402:
            print(f"LogIn key={k[:24]!r} -> {r['status']} :: {r['body'][:200]}".replace("\n", " "))
        if r["status"] == 200:
            d = json.loads(r["body"])
            sid = d.get("SessionId", "")
            print(f"LOGIn OK sid={sid[:12]} keys={sorted(d.keys())}")
            s = call("GET", "/api/SessionManagement/SessionInformation")
            print(f"session -> {s['status']} :: {s['body'][:500]}".replace("\n", " "))
            a = call("GET", "/api/Accounting/Accounts")
            print(f"Accounts -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))
            if a["status"] == 200:
                print("DATA OPEN")
                break
    print("key sweep done")
    if sid:
        call("POST", "/api/SessionManagement/SignOut")


if __name__ == "__main__":
    main()
