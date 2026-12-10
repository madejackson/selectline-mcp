"""Patch: store-based mailbox detection + drop the broken Outlook gen_py cache.

`win32com.client.gencache` generated a partial Outlook 16 wrapper set, which
breaks dynamic dispatch (Stores/Account members go missing). The add-in must
never depend on generated wrappers, so the store of a mail is read from its
PR_STORE_ENTRYID property and resolved through Session.GetStoreFromEntryID.
"""
import shutil
import sys

PATH = r"C:\Code\Selectline\sl_outlook_addin.py"

OLD = '''def _mailbox_domain(mail) -> str:
    """Domain of the mailbox this mail arrived in (recipient that is an own account)."""
    accounts = _account_domains(mail)
    try:
        for i in range(1, mail.Recipients.Count + 1):
            addr = _smtp_of(mail.Recipients.Item(i)).lower()
            if addr in accounts:
                return addr.split("@")[-1]
    except Exception:
        pass
    for addr in accounts.values():
        return addr.split("@")[-1]
    return ""'''

NEW = '''PR_STORE_ENTRYID = "http://schemas.microsoft.com/mapi/proptag/0x0FFA0102"


def _store_smtp(mail) -> str:
    """SMTP address of the store the mail physically lives in (authoritative)."""
    try:
        entry = mail.PropertyAccessor.GetProperty(PR_STORE_ENTRYID)
        store = mail.Application.Session.GetStoreFromEntryID(entry)
        try:
            acct = store.ExchangeAccount
            addr = str(acct.SmtpAddress or "")
        except Exception:
            addr = ""
        if not addr:
            addr = str(store.DisplayName or "")
        return addr.strip().lower()
    except Exception:
        return ""


def _mailbox_domain(mail) -> str:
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

src = open(PATH, encoding="utf-8").read()
if "PR_STORE_ENTRYID" in src:
    print("already patched")
else:
    if OLD not in src:
        print("TARGET NOT FOUND - file unchanged")
        sys.exit(1)
    open(PATH, "w", encoding="utf-8").write(src.replace(OLD, NEW, 1))
    print("patched: _mailbox_domain uses PR_STORE_ENTRYID")

import win32com
gen = win32com.__gen_path__
try:
    shutil.rmtree(gen, ignore_errors=True)
    print("removed gen_py cache:", gen)
except Exception as e:
    print("gen_py removal failed:", str(e)[:120])
