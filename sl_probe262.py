r"""Capture the FULL exception text from XFakt Login attempts (why auth fails)."""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
for tag, args in (("A", ("mara", "")), ("B", ("mara", "mara"))):
    try:
        app.Login(*args)
        print(f"{tag}=OK ready={app.LoginReady()} mandant={str(app.Mandant())[:16]}")
        break
    except Exception as exc:
        d = getattr(exc, "description", "") or str(exc)
        s = getattr(exc, "source", "") or ""
        print(f"{tag} desc=" + str(d)[:88])
        print(f"{tag} src=" + str(s)[:70])
try:
    app.LoginIntern("")
except Exception as exc:
    print("C li_desc=" + str(getattr(exc, "description", exc))[:88])
