"""Patch: detect the mailbox by walking the folder chain to its root.

On this machine PR_STORE_ENTRYID -> GetStoreFromEntryID yields nothing and the
generated Outlook wrappers are unusable, so the reliable source is the folder
tree: the root folder of every item is named with its SMTP address
(e.g. 'martin.raschle@asera.ch'), which maps directly to a tenant.

Order: folder root -> recipient that is an own account -> store SMTP -> account.
"""
import sys

PATH = r"C:\Code\Selectline\sl_outlook_addin.py"

OLD_MARK = "def _mailbox_domain(mail) -> str:"

NEW_HELPERS = '''def _folder_root_name(obj) -> str:
    """Name of the store root folder an item lives in (its SMTP address)."""
    folder = None
    for getter in ("Folder", "Parent"):
        try:
            folder = getattr(obj, getter)
            if folder is not None:
                break
        except Exception:
            folder = None
    seen = 0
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
    return ""


'''

OLD_BODY = '''def _mailbox_domain(mail) -> str:
    """Domain of the mailbox this mail arrived in.

    Order: the store entry id (exact), then a recipient that is an own account,
    then any configured account. Works without the generated Outlook wrappers.
    """
    addr = _store_smtp(mail)
    if addr and "@" in addr:
        return addr.split("@")[-1]
    accounts = _account_domains(mail)
    try:
        for i in range(1, mail.Recipients.Count + 1):
            r = _smtp_of(mail.Recipients.Item(i)).lower()
            if r in accounts:
                return r.split("@")[-1]
    except Exception:
        pass
    for a in accounts.values():
        if "@" in a:
            return a.split("@")[-1]
    return ""'''

NEW_BODY = '''def _mailbox_domain(mail) -> str:
    """Domain of the mailbox this mail arrived in.

    Order: the item's store root folder (its name is the SMTP address), then a
    recipient that is an own account, then the store entry id, then any
    configured account. Needs no generated Outlook wrappers.
    """
    accounts = _account_domains(mail)
    root = _folder_root_name(mail)
    if "@" in root:
        low = root.lower()
        if not accounts or low in accounts:
            return low.split("@")[-1]
    try:
        for i in range(1, mail.Recipients.Count + 1):
            r = _smtp_of(mail.Recipients.Item(i)).lower()
            if r in accounts:
                return r.split("@")[-1]
    except Exception:
        pass
    addr = _store_smtp(mail)
    if addr and "@" in addr:
        return addr.split("@")[-1]
    for a in accounts.values():
        if "@" in a:
            return a.split("@")[-1]
    return ""'''

src = open(PATH, encoding="utf-8").read()
if "_folder_root_name" in src:
    print("already patched")
    sys.exit(0)
if OLD_BODY not in src:
    print("TARGET NOT FOUND - file unchanged")
    sys.exit(1)
out = src.replace(OLD_BODY, NEW_HELPERS + NEW_BODY, 1)
open(PATH, "w", encoding="utf-8").write(out)
print("patched: mailbox detected from the folder root")
