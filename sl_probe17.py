"""Probe #17: exact DTO property names for session/tenant binding (metadata only).

All data routes 401 right after a valid Api login, and every PUT
SessionInformation (flat/wrapped, ASERA/TK/SL_MASERA/SL_MTK) 401. Suspect the
update needs more than tenant/year (credentials? LoginId? ApplicationKey?).
This reads the API's own documented DTO property lists from the share XML
(...\ERP.Net\SelectLine.Server.DataTransfer.xml) + DLL strings, and prints
property names for session/tenant/login DTOs.
"""
from __future__ import annotations

import os
import re
import xml.etree.ElementTree as ET

XML_PATH = r"\\dc01\selectline$\SL\Mobile Anwendungen\SelectLine API Backend\ERP.Net\SelectLine.Server.DataTransfer.xml"
DLL_PATH = r"\\dc01\selectline$\SL\Assemblies.Net6\SelectLine.Server.dll"
INTEREST = ("SessionUserUpdateDto", "SessionInformation", "LoginInformations",
            "TenantDatabaseName", "YearDatabaseName", "LoginId", "SignIn",
            "ApplicationPermission", "Tenant", "UserUpdate")


def dump_xml() -> None:
    if not os.path.exists(XML_PATH):
        print("XML not found")
        return
    root = ET.parse(XML_PATH).getroot()
    hits = 0
    for mem in root.findall("member"):
        name = mem.get("name") or ""
        if not any(k.lower() in name.lower() for k in INTEREST):
            continue
        prop = name.split(":")[-1]
        lines = [p.text.strip() for p in mem.findall("summary") if p.text]
        text = " ".join(lines)[:200]
        print(f"{prop} :: {text}")
        hits += 1
        if hits > 140:
            print("... (truncated)")
            return
    print(f"xml hits={hits}")


def dump_dll() -> None:
    if not os.path.exists(DLL_PATH):
        print("DLL not found")
        return
    raw = open(DLL_PATH, "rb").read()
    strs = {s.decode("utf-8", "replace")
            for s in re.findall(rb"[ -~]{6,120}", raw)}
    print("--- property-like strings ---")
    for pat in ("TenantDatabaseName", "YearDatabaseName", "LoginId", "SessionUserUpdate",
                "ApplicationKey", "SessionInformation", "LoginInformations", "TenantName"):
        hits = sorted(s for s in strs if pat.lower() in s.lower())[:14]
        print(f"{pat}: {hits}")


def main() -> None:
    dump_xml()
    print("=" * 60)
    dump_dll()


if __name__ == "__main__":
    main()
