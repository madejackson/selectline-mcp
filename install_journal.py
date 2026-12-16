"""One-shot installer for the SelectLine Kontaktjournal station.

Run on any Windows client that has Outlook, the SelectLine client and Python
3.12 with pywin32:

    py -3.12 install_journal.py

It downloads the station files into %LOCALAPPDATA%\\SelectLineJournal\\bin,
creates the autostart shortcut (Start Menu folder = interactive desktop, so
the station runs after login) and writes a secrets.env template.

Files come from github.com/madejackson/selectline-mcp pinned to SHA_ONE, so a
re-run never silently changes behaviour.
"""
import json
import os
import sys
import urllib.request

SHA_ONE = "7a3bafd125fd3470ddad031853f81e92997fb7de"
REPO = "madejackson/selectline-mcp"
FILES = [
    "sl_journal_hotkey.pyw",
    "sl_outlook_addin_v2.py",
    "sl_journal_dedup.py",
    "sl_addin_tenant.json",
    "tenants.json",
    "SelectLineJournalAddin.cs",
    "register_addin.ps1",
    "SelectLineJournal.bas",
    "install_vba.py",
]
BASE = os.path.join(os.environ.get("LOCALAPPDATA", os.getcwd()), "SelectLineJournal")
DEST = os.path.join(BASE, "bin")
STARTUP = os.path.join(os.environ.get("APPDATA", ""),
                       "Microsoft", "Windows", "Start Menu", "Programs", "Startup")
SECRETS = os.path.join(DEST, "secrets.env")


def download(name: str) -> str:
    url = ("https://raw.githubusercontent.com/%s/%s/%s" % (REPO, SHA_ONE, name))
    with urllib.request.urlopen(url, timeout=60) as fh:
        data = fh.read()
    path = os.path.join(DEST, name)
    with open(path, "wb") as fh:
        fh.write(data)
    return "%s (%d B)" % (name, len(data))


def startup_shortcut() -> str:
    import win32com.client
    py = sys.executable
    pyw = py.replace("python.exe", "pythonw.exe")
    if not os.path.exists(pyw):
        pyw = py
    lnk = os.path.join(STARTUP, "SelectLineJournal.lnk")
    sh = win32com.client.Dispatch("WScript.Shell")
    sc = sh.CreateShortCut(lnk)
    sc.TargetPath = pyw
    sc.Arguments = '"%s"' % os.path.join(DEST, "sl_journal_hotkey.pyw")
    sc.WorkingDirectory = DEST
    sc.save()
    return lnk


def main() -> int:
    os.makedirs(DEST, exist_ok=True)
    os.makedirs(BASE, exist_ok=True)
    got = [download(n) for n in FILES]
    print("downloaded into %s:" % DEST)
    for g in got:
        print("  " + g)

    if not os.path.exists(SECRETS):
        with open(SECRETS, "w", encoding="utf-8") as fh:
            fh.write("# SelectLine login used for the COM journal write.\n"
                     "# Add per-tenant overrides as SL_USER_<TENANT>/SL_PASSWORD_<TENANT>.\n"
                     "SL_USER=\nSL_PASSWORD=\n")
        print("wrote %s - fill in the SelectLine user/password" % SECRETS)
    else:
        print("kept existing %s" % SECRETS)

    try:
        print("autostart: %s" % startup_shortcut())
    except Exception as e:
        print("autostart shortcut failed (%s) - create it manually" % str(e)[:120])

    print("\nnext steps")
    print("  1. put the SelectLine user/password into %s" % SECRETS)
    print('  2. Outlook-Add-In registrieren (Ribbon-Button "SL ablegen"):')
    print('     powershell -NoProfile -ExecutionPolicy Bypass -File "%s\register_addin.ps1"' % DEST)
    print('     danach Outlook neu starten. VBA-Notloesung: py -3.12 -X utf8 "%s\install_vba.py"' % DEST)
    print("     (sets AccessVBOM; restart Outlook, run it again, then add the")
    print("      macro SelectLineJournal.SelectLineAblegen to the ribbon)")
    print("  3. check sl_addin_tenant.json (auto_mailboxes, tenants)")
    print("  4. sign out/in, or start it now:")
    print("     start \"\"%s\" \"%s\\sl_journal_hotkey.pyw\"" % (
        sys.executable.replace("python.exe", "pythonw.exe"), DEST))
    print('  5. probe: py -3.12 "%s\\sl_journal_hotkey.pyw" --test' % DEST)
    return 0


if __name__ == "__main__":
    sys.exit(main())
