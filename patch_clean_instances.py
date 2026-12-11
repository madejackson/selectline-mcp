"""Edit sl_outlook_addin_v2.py: drop the no-op typelib touch in _instance_for."""
import sys

PATH = r"C:\Code\Selectline\sl_outlook_addin_v2.py"
OLD = '''    if app is not None:
        INSTANCES[want] = app
        try:  # keep the COM object registered for the Outlook session
            pythoncom.AddTypelibCache  # noqa: B018 (no-op touch, no side effects)
        except Exception:
            pass
    return app, err'''
NEW = '''    if app is not None:
        INSTANCES[want] = app
    return app, err'''

src = open(PATH, encoding="utf-8").read()
if OLD not in src:
    print("already clean / target missing")
    sys.exit(0)
open(PATH, "w", encoding="utf-8").write(src.replace(OLD, NEW, 1))
print("cleaned _instance_for")
