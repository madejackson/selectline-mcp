"""Probe #11: read the share's own API scripts for login + tenant names. READ-ONLY.

\\dc01\selectline$\GeneratePosCSVForDocument\*.ps1 is an in-house SelectLine tool
script. If it calls the mobile API it contains the working login + tenant
selection, including real TenantDatabaseName/YearDatabaseName values.
"""
from __future__ import annotations

import os
import re
import sys

SHARE = r"\\dc01\selectline$"
DIRS = ["GeneratePosCSVForDocument", r"SL\Daten", r"Mobile Anwendungen\LokaleDaten",
        r"Mobile Anwendungen\Logs", r"SL\ERP.Net"]
PAT = re.compile(rb"(TenantDatabaseName|tenantDatabaseName|YearDatabaseName|yearDatabaseName"
                 rb"|SessionId|SessionManagement|slmobileApi|39104|ApplicationKey"
                 rb"|api/SessionManagement|LogIn|SignIn|Invoke-RestMethod|Invoke-WebRequest)")


def main() -> None:
    for d in DIRS:
        base = os.path.join(SHARE, d)
        if not os.path.isdir(base):
            print(f"-- {d}: missing")
            continue
        for dirpath, _dirs, files in os.walk(base):
            for fn in files:
                if not fn.lower().endswith((".ps1", ".psm1", ".json", ".ini", ".xml", ".txt", ".config", ".log", ".csv")):
                    continue
                path = os.path.join(dirpath, fn)
                try:
                    size = os.path.getsize(path)
                    if size > 3_000_000:
                        continue
                    with open(path, "rb") as fh:
                        data = fh.read(1_200_000)
                except OSError:
                    continue
                hits = PAT.findall(data)
                if not hits:
                    continue
                rel = path.replace(SHARE, "")
                print(f"== {rel} ({size}) hits={len(set(hits))}: {sorted(set(hits))[:8]}")
                text = data.decode("utf-8-sig", "replace")
                for line in text.splitlines():
                    if PAT.search(line.encode("utf-8", "replace")):
                        print("   " + line.strip()[:240])
    print("-- SL\\Daten dirs --")
    try:
        for e in os.scandir(os.path.join(SHARE, "SL", "Daten")):
            print("   DIR" if e.is_dir() else "   file", e.name)
    except OSError as exc:
        print("   ", exc)


if __name__ == "__main__":
    sys.setrecursionlimit(10000)
    main()
