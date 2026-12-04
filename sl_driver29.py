r"""Driver29: resolve the COM server exe (8.3 name) and dump its CLI switches.

LocalServer32 = C:\PROGRA~2\SELECT~1\AUFTRA~1.EXE. The earlier probe of
'C:\Program Files (x86)\SelectLine\AuftragCHSQL.exe' said MISSING, so SELECT~1 is a
different directory. Resolve it and extract command-line switches, so a spawned
instance can be started pre-authenticated (tenant/user/password) instead of
throwing E_UNEXPECTED from Login().

Read-only. ASCII, incremental flush. Run: venv/Scripts/python.exe sl_driver29.py
"""
import ctypes
import os
import re
import subprocess
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def say(s):
    print(str(s)[:230], flush=True)


get_long = ctypes.windll.kernel32.GetLongPathNameW
buf = ctypes.create_unicode_buffer(260)
short = r"C:\PROGRA~2\SELECT~1\AUFTRA~1.EXE"
n = get_long(short, buf, 260)
say(f"LONGPATH rc={n} path={buf.value if n else short}")

exe = buf.value if n else short
for cand in (exe, r"C:\Program Files (x86)\SelectLineSQL\AuftragCHSQL.exe",
             r"C:\Program Files (x86)\SelectLine\AuftragCHSQL.exe",
             r"C:\Program Files\SelectLine\SelectLineClient.exe"):
    if not os.path.exists(cand):
        say(f"MISS {cand}")
        continue
    data = open(cand, "rb").read()
    pat = re.compile(rb"[\x20-\x7e]{3,32}")
    sw = sorted({m.group().decode("ascii", "replace") for m in pat.finditer(data)
                 if re.match(rb"^[/\-][A-Za-z]{2,16}$", m.group())})
    say(f"EXE {cand} size={len(data)} switches={len(sw)} " + "; ".join(sw[:26])[:200])
    key = sorted({m.group().decode("ascii", "replace") for m in pat.finditer(data)
                  if re.search(rb"mandant|benutzer|passwort|sqlserver|datenbank|silent|com", m.group(), re.I)})
    say(f"  KEY n={len(key)} " + "; ".join(key[:14])[:200])

r = subprocess.run(["wmic", "process", "where", "name='AuftragCHSQL.exe'",
                    "get", "ExecutablePath,CommandLine", "/format:list"],
                   capture_output=True, timeout=60)
txt = ((r.stdout or b"") + (r.stderr or b"")).decode("utf-8", "replace")
for ln in txt.splitlines():
    if ln.strip().startswith(("CommandLine=", "ExecutablePath=")):
        say("PROC " + ln.strip()[:220])
