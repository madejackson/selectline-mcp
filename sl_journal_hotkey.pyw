"""SelectLine Kontaktjournal -- Hotkey-Client fuer Outlook.

Strg+Alt+J journalt die aktuell in Outlook ausgewaehlte(n) E-Mail(s) in den
passenden Mandanten. Kein COM-Add-in (Outlook C2R ladt Pywin32-In-Proc nicht),
kein Admin, kein Terminal-Fenster (pythonw).

    pythonw sl_journal_hotkey.pyw            # Hotkey-Listener (Blockiert in Windows-Messages)
    python  sl_journal_hotkey.pyw --test     # journalt die aktuelle Auswahl einmal
"""

import sys
import ctypes
import ctypes.wintypes as wt

MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
VK_J = 0x4A
HOTKEY_ID = 0xBEEF

WM_HOTKEY = 0x0400
WM_DESTROY = 0x0002
HKID = 0xBEEF


def _journal_selection(addin, outlook):
    cfg = addin._cfg()
    try:
        sel = list(outlook.ActiveExplorer().Selection)
    except Exception as e:
        return ["Keine Auswahl: %s" % str(e)[:200]], []
    mails = [m for m in sel if m.Class == 43]
    if not mails:
        return [], ["Keine E-Mail ausgewaehlt."]
    done, skipped = [], []
    for mail in mails:
        ok, line = addin._journal_one(mail, cfg)
        (done if ok else skipped).append(line)
    return done, skipped


def _toast(title, text):
    try:
        import win32gui
        win32gui.BalloonTipIcon_Info = 0
        # Shell_NotifyIcon balloon needs a NOTIFYICON struct; use MessageBox fallback.
        import win32api
        win32api.MessageBox(0, text[:3000], title, 0x40)
    except Exception:
        pass


def main_test():
    sys.path.insert(0, __file__.rsplit("\\", 1)[0] if "\\" in __file__ else ".")
    import sl_outlook_addin_v2 as A
    import win32com.client as wc
    outlook = wc.GetObject("Outlook.Application")
    addin = A.SelectLineJournalAddin()
    addin.application = outlook
    done, skipped = _journal_selection(addin, outlook)
    text = "Abgelegt: %d\n%s" % (len(done), "\n".join(done[:15]))
    if skipped:
        text += "\n\nUebersprungen: %d\n%s" % (len(skipped), "\n".join(skipped[:15]))
    print(text)


def main_hotkey():
    sys.path.insert(0, __file__.rsplit("\\", 1)[0] if "\\" in __file__ else ".")
    import sl_outlook_addin_v2 as A
    import win32com.client as wc
    import win32gui

    class Ctx:
        outlook = None
        addin = None

    def ensure():
        if Ctx.outlook is None:
            Ctx.outlook = wc.GetObject("Outlook.Application")
            Ctx.addin = A.SelectLineJournalAddin()
            Ctx.addin.application = Ctx.outlook

    hwnd = win32gui.CreateWindowEx(0, "Message", "SelectLineJournalHotkey", 0,
                                   0, 0, 0, 0, 0, 0, 0, 0)
    if not ctypes.windll.user32.RegisterHotKey(hwnd, HOTKEY_ID,
                                               MOD_CONTROL | MOD_ALT, VK_J):
        raise SystemExit("RegisterHotKey fehlgeschlagen")

    def wnd_proc(hwnd, msg, wparam, lparam):
        if msg == WM_HOTKEY:
            try:
                ensure()
                done, skipped = _journal_selection(Ctx.addin, Ctx.outlook)
                text = "Abgelegt: %d\n%s" % (len(done), "\n".join(done[:15]))
                if skipped:
                    text += "\n\nUebersprungen: %d\n%s" % (len(skipped), "\n".join(skipped[:15]))
                _toast("SelectLine Kontaktjournal", text)
            except Exception as e:
                _toast("SelectLine Kontaktjournal", "Fehler: %s" % str(e)[:500])
            return 0
        if msg == WM_DESTROY:
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    wc.GetActiveObject  # noqa
    win32gui.SetWindowLong(hwnd, win32gui.GWL_WNDPROC, wnd_proc)
    msg = wt.MSG()
    while win32gui.GetMessage(msg, 0, 0, 0) > 0:
        win32gui.TranslateMessage(msg)
        win32gui.DispatchMessage(msg)


def main_run():
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import sl_outlook_addin_v2 as A
    import win32com.client as wc
    import win32api
    outlook = wc.GetObject("Outlook.Application")
    addin = A.SelectLineJournalAddin()
    addin.application = outlook
    done, skipped = _journal_selection(addin, outlook)
    text = "Abgelegt: %d\n%s" % (len(done), "\n".join(done[:15]))
    if skipped:
        text += "\n\nUebersprungen: %d\n%s" % (len(skipped), "\n".join(skipped[:15]))
    win32api.MessageBox(0, text[:3000], "SelectLine Kontaktjournal", 0x40)


def main_prime():
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import sl_outlook_addin_v2 as A
    cfg = A._cfg()
    A._instance_for(cfg["default_tenant"], cfg)


if __name__ == "__main__":
    import os
    if "--test" in sys.argv:
        main_test()
    elif "--run" in sys.argv:
        main_run()
    elif "--prime" in sys.argv:
        main_prime()
    else:
        main_hotkey()
