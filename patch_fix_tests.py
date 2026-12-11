"""Fix test_multi_tenant.py: two test-side bugs (not add-in bugs).

1. 'store root name' asserted endswith('asera') for 'martin.raschle@asera.ch'
   - the string ends with '.ch'. Assert the full '@tenant.ch' suffix.
2. The 'refuses wrong tenant' case let _instance_for fall through to _spawn,
   which activated the REAL XFakt.App during the test. Stub _spawn so the
   offline suite never touches COM.
"""
import sys

PATH = r"C:\Code\Selectline\test_multi_tenant.py"

src = open(PATH, encoding="utf-8").read()
if "_spawn = lambda" in src:
    print("already fixed")
    sys.exit(0)

n = 0

OLD = '''    check("store root name", A._folder_root_name(m).endswith(expect.lower() + ""))'''
NEW = '''    check("store root name", A._folder_root_name(m).lower().endswith(
        "@" + expect.lower() + ".ch"))'''
if OLD in src:
    src = src.replace(OLD, NEW)
    n += 1

OLD2 = '''    # only the other tenant live -> refuse, do not write into the wrong tenant
    A.INSTANCES.clear()'''
NEW2 = '''    # only the other tenant live -> refuse, do not write into the wrong tenant.
    # Stub _spawn: the offline suite must never activate the real XFakt.App.
    A._spawn = lambda want, cfg: (None, "stub: no instance for %s" % want)
    A.INSTANCES.clear()'''
if OLD2 in src:
    src = src.replace(OLD2, NEW2)
    n += 1

open(PATH, "w", encoding="utf-8").write(src)
print("fixed %d spot(s)" % n)
