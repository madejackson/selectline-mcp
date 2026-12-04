r"""Bind to every Running Object Table entry and report SelectLine session state.

The running COM server registers itself as "!{<clsid>}" (Office-style), so the
display name has no program name - bind by moniker and test the interface.
Read-only. ASCII output.
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import pythoncom

rot = pythoncom.GetRunningObjectTable()
ctx = pythoncom.CreateBindCtx(0)
for mk in rot.EnumRunning():
    name = mk.GetDisplayName(ctx, None)
    try:
        obj = rot.GetObject(mk)
    except Exception as exc:
        print(f"O {name[:50]} getobj_err={str(exc)[:40]}")
        continue
    tn = type(obj).__name__
    ready = mandant = ben = None
    errs = []
    for attr in ("LoginReady", "Mandant", "Benutzer", "SQLServer", "ApplicationReady"):
        try:
            v = getattr(obj, attr)
            v = v() if callable(v) else v
            if attr == "LoginReady":
                ready = bool(v)
            elif attr == "Mandant":
                mandant = str(v)[:20]
            elif attr == "Benutzer":
                ben = str(v)[:20]
        except Exception as exc:
            errs.append(attr)
    print(f"O {name[:44]} type={tn[:16]} ready={ready} mandant={mandant} benutzer={ben} "
          f"throw={','.join(errs[:5])[:40]}")
