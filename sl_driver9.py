r"""Driver9: locate sl-einstellungen.xml (recursive), dump structure, DPAPI-decrypt candidates.

The add-in reuses the client's stored credentials; the client keeps them in
sl-einstellungen.xml protected by per-user DPAPI. This decrypts locally with the
user's own token and prints ONLY masked results (never secrets).

Run: py -3.12 sl_driver9.py
"""
import base64
import ctypes
import ctypes.wintypes as wt
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
out = []
roots = [os.path.join(os.environ.get("APPDATA", ""), "SelectLine"),
         os.path.join(os.environ.get("LOCALAPPDATA", ""), "SelectLine")]
paths = []
for r in roots:
    if not os.path.isdir(r):
        continue
    for root, dirs, fs in os.walk(r):
        for f in fs:
            paths.append(os.path.join(root, f))
out.append(f"FILES n={len(paths)} " + "; ".join(os.path.relpath(p, roots[0])[:26] for p in paths[:5])[:90])

BLOB = re.compile(r"^[A-Za-z0-9+/=]{16,}$")
CRYPT32 = ctypes.CDLL("crypt32.dll")


def dpapi(data):
    class BUF(ctypes.Structure):
        _fields_ = [("cb", wt.DWORD), ("pb", ctypes.c_void_p)]

    inb = BUF(len(data), ctypes.c_void_p(ctypes.addressof(ctypes.create_string_buffer(data))))
    outb = BUF()
    if CRYPT32.CryptUnprotectData(ctypes.byref(inb), None, None, None, None, 0, ctypes.byref(outb)):
        return ctypes.string_at(outb.pb, outb.cb)
    return None


for p in paths[:4]:
    try:
        raw = open(p, encoding="utf-8", errors="replace").read()
    except Exception as exc:
        out.append(f"E {os.path.basename(p)} {str(exc)[:30]}")
        continue
    out.append(f"F {os.path.basename(p)} size={len(raw)}")
    tags = re.findall(r"<([A-Za-z0-9_.]+)[^>]*>([^<]*)", raw)
    names = sorted({t for t, v in tags})
    out.append("  tags=" + ",".join(names[:14])[:120])
    for tag, val in tags:
        val = val.strip()
        if not val:
            continue
        if re.search(r"schlu|passw|code|key|user|benutzer|login", tag, re.I):
            out.append(f"  T {tag[:18]} len={len(val)}")
            cand = None
            if BLOB.match(val):
                try:
                    cand = base64.b64decode(val)
                except Exception:
                    cand = None
            if cand:
                dec = dpapi(cand)
                out.append(f"    b64=yes dpapi={'ok len' + str(len(dec)) if dec else 'no'}")
print("\n".join(out[:24])[:1500])
