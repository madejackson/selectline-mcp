r"""Probe 147: add-in transport confirmation, LOCAL ONLY (no SMB, no API).

String-scan the installed add-in assemblies for the app-server RPC stack:
- SignalR client traces (hub names, /hubs paths, "signalr")
- ERP.Net / Server.DataTransfer namespaces (= the RPC DTO layer)
- dc01 / 39104 / ApplicationServerUrl
- login method names (SignIn, PostLogIn, LogInCredentials)
- Interop/COM traces (CoCreateInstance, ProgIDs) to positively exclude COM
Read-only file reads.
"""
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
ADDIN = r"C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM"
PAT = re.compile(rb"[\x20-\x7e]{7,200}")
NEEDLES = ["signalr", "SignalR", "hub", "Hubs", "/hubs", "39104", "dc01",
           "ApplicationServerUrl", "ERP.Net", "DataTransfer", "PostLogIn",
           "LogInCredentials", "SignIn", "SessionId", "PublicSessionId",
           "CoCreateInstance", "GetActiveObject", "InteropServices",
           "Microsoft.Office.Interop", "AddressManagement", "Journal"]

if not os.path.isdir(ADDIN):
    print("MISSING", ADDIN)
    sys.exit(0)
for f in sorted(os.listdir(ADDIN)):
    p = os.path.join(ADDIN, f)
    if not os.path.isfile(p) or not f.lower().endswith((".dll", ".exe", ".json", ".config")):
        print(f"  {f} ({os.path.getsize(p)})")
        continue
    try:
        data = open(p, "rb").read()
    except Exception as exc:
        print(f"  {f}: {exc}")
        continue
    hits = {}
    for m in PAT.finditer(data):
        s = m.group().decode("ascii", "replace")
        for n in NEEDLES:
            if n in s:
                hits.setdefault(n, []).append(s[:150])
    print(f"\n## {f} ({os.path.getsize(p)})")
    for n in NEEDLES:
        if n in hits:
            uniq = sorted(set(hits[n]))[:5]
            print(f"   {n}: {len(hits[n])}")
            for u in uniq:
                print(f"      {u}")
print("done")
