"""Fix the 'store root name' assertion: compare against the MAILBOX DOMAIN,
not the tenant name (tenant 'TK' != domain 'thermokon.ch').
"""
import sys

PATH = r"C:\Code\Selectline\test_multi_tenant.py"
src = open(PATH, encoding="utf-8").read()
if 'endswith("@" + dom + ".ch")' in src:
    print("already fixed")
    sys.exit(0)
OLD = '''    check("store root name", A._folder_root_name(m).lower().endswith(
        "@" + expect.lower() + ".ch"))'''
NEW = '''    check("store root name", A._folder_root_name(m).lower().endswith("@" + dom + ".ch"),
          A._folder_root_name(m))'''
if OLD not in src:
    print("TARGET NOT FOUND")
    sys.exit(1)
open(PATH, "w", encoding="utf-8").write(src.replace(OLD, NEW, 1))
print("fixed store-root assertion")
