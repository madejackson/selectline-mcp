"""Fix test assertion: dom already includes '.ch' -> endswith('@' + dom)."""
import sys

PATH = "/usr/plurality/work/selectline/test_multi_tenant.py"
src = open(PATH, encoding="utf-8").read()
old = 'endswith("@" + dom + ".ch")'
new = 'endswith("@" + dom)'
if old in src:
    open(PATH, "w", encoding="utf-8").write(src.replace(old, new))
    print("fixed")
else:
    print("already clean")
    sys.exit(0)
