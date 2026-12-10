"""Patch: _folder_root_name must stop at the STORE root, not the MAPI root.

The MAPI root ('Outlook') is the parent of every store root, so stop when the
parent has no parent of its own.
"""
import sys

PATH = r"C:\Code\Selectline\sl_outlook_addin.py"

OLD = '''    seen = 0
    while folder is not None and seen < 40:
        try:
            parent = folder.GetParent()
        except Exception:
            try:
                parent = folder.Parent
            except Exception:
                parent = None
        if parent is None:
            try:
                return str(folder.Name).strip()
            except Exception:
                return ""
        folder = parent
        seen += 1
    return ""'''

NEW = '''    def _parent(f):
        try:
            return f.GetParent()
        except Exception:
            try:
                return f.Parent
            except Exception:
                return None

    seen = 0
    while folder is not None and seen < 40:
        parent = _parent(folder)
        if parent is None:
            # Already the topmost folder - this is the store root.
            try:
                return str(folder.Name).strip()
            except Exception:
                return ""
        if _parent(parent) is None:
            # `parent` is the MAPI root ('Outlook'); `folder` is the store root.
            try:
                return str(folder.Name).strip()
            except Exception:
                return ""
        folder = parent
        seen += 1
    return ""'''

src = open(PATH, encoding="utf-8").read()
if "_parent(parent) is None" in src:
    print("already patched")
    sys.exit(0)
if OLD not in src:
    print("TARGET NOT FOUND - file unchanged")
    sys.exit(1)
open(PATH, "w", encoding="utf-8").write(src.replace(OLD, NEW, 1))
print("patched: store root detection stops one level below the MAPI root")
