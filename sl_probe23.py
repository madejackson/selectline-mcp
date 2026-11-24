"""Probe #23: token/refresh endpoints in the API catalog + refresh flow.

Login (Api 8) returns {SessionId, RefreshToken(JWT iss=selectline,
unique_name=AI, app=Api, session=...), ForcePasswordChange}. JWT has no tenant
claim. Session routes accept the SessionId header (204); ALL tenant-scoped data
routes401 for every auth combo (SessionId, bearer, LoginId, tenant header).
Hypothesis: data routes require an ACCESS token obtained from the RefreshToken,
and that access token carries the tenant (SL_MASERA).

Step 1: list catalog members mentioning Token/Refresh/Jwt/SessionInformation
from the API doc XML. Step 2: call any refresh/token endpoint found with the
RefreshToken, then GET data routes with bearer + SessionId.
"""
from __future__ import annotations

import json
import os
import re
import ssl
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET

XML_PATH = r"\\dc01\selectline$\SL\Mobile Anwendungen\SelectLine API Backend\ERP.Net\SelectLine.Server.DataTransfer.xml"
DLL_PATH = r"\\dc01\selectline$\SL\Assemblies.Net6\SelectLine.Server.dll"
BASE = "https://dc01:39104"
USER = "plurality"
PASSWORD = "REDACTED"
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
        with urllib.request.urlopen(req, timeout=25, context=CTX) as r:
            return {"status": r.status, "body": r.read(4000).decode("utf-8", "replace")}
    except urllib.error.HTTPError as e:
        return {"status": e.code, "body": e.read(300).decode("utf-8", "replace")}
    except Exception as e:  # noqa: BLE001
        return {"status": 0, "body": f"{type(e).__name__}: {e}"}


def catalog() -> list[str]:
    if not os.path.exists(XML_PATH):
        print("XML missing")
        return []
    root = ET.parse(XML_PATH).getroot()
    names = [m.get("name") or "" for m in root.findall("member")]
    keys = [n for n in names if re.search(r"token|refresh|jwt|authe", n, re.I)]
    print(f"members total={len(names)} token-ish={len(keys)}")
    for n in keys[:40]:
        print("  ", n.split(":")[-1][:120])
    sess = [n for n in names if "SessionManagementController" in n]
    print("SessionManagement members:")
    for n in sess[:30]:
        print("  ", n.split(":")[-1][:120])
    return keys


def dll_strings() -> None:
    if not os.path.exists(DLL_PATH):
        print("DLL missing")
        return
    raw = open(DLL_PATH, "rb").read()
    strs = {s.decode("utf-8", "replace") for s in re.findall(rb"[ -~]{5,120}", raw)}
    for pat in ("RefreshToken", "AccessToken", "Token", "TenantDatabaseName"):
        hits = sorted(s for s in strs if pat.lower() in s.lower())[:20]
        print(f"{pat}: {hits}")


def main() -> None:
    global sid
    catalog()
    dll_strings()

    res = call("POST", "/api/SessionManagement/SignIn",
               {"User": USER, "Password": PASSWORD, "ApplicationKey": 8, "ComputerName": "nb03"})
    d = json.loads(res["body"])
    sid, tok = d["SessionId"], d["RefreshToken"]
    print(f"sid={sid[:12]} tok_len={len(tok)}")

    candidates = [
        ("POST", "/api/SessionManagement/RefreshToken", {"RefreshToken": tok}),
        ("POST", "/api/SessionManagement/Refresh", {"RefreshToken": tok}),
        ("POST", "/api/Token/Refresh", {"RefreshToken": tok}),
        ("POST", "/api/SessionManagement/SignInRefresh", {"RefreshToken": tok}),
        ("POST", "/api/SessionManagement/RefreshToken", {"refreshToken": tok}),
        ("PUT", "/api/SessionManagement/SessionInformation",
         {"TenantDatabaseName": "SL_MASERA", "YearDatabaseName": "SL_MASERA2026"}),
    ]
    for method, path, body in candidates:
        r = call(method, path, body)
        print(f"{method} {path} -> {r['status']} :: {r['body'][:220]}".replace("\n", " "))
        if r["status"] == 200:
            try:
                jd = json.loads(r["body"])
            except json.JSONDecodeError:
                continue
            at = jd.get("AccessToken") or jd.get("accessToken") or jd.get("Jwt") or ""
            if at:
                print(f"  access token len={len(at)}")
                a = call("GET", "/api/Accounting/Accounts", hdrs={"Authorization": f"Bearer {at}"})
                print(f"  Accounts bearer -> {a['status']} :: {a['body'][:300]}".replace("\n", " "))
                if a["status"] == 200:
                    break

    call("POST", "/api/SessionManagement/SignOut")
    print("done")


if __name__ == "__main__":
    main()
