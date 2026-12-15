"""SelectLine Kontaktjournal -- Hotkey-Client fuer Outlook.

Kein COM-Add-in: Outlook (Click-to-Run) ladt Pywin32-In-Proc nicht, und der
SelectLine-Server ist nicht erreichbar. Dieser Client laeuft als pythonw
(kein Konsolenfenster, kein Polling) und wartet blockierend auf Windows-
Messages.

    Strg+Alt+J   journalt die in Outlook ausgewaehlte(n) E-Mail(s)
    Strg+Alt+K   Status der Mandant-Instanzen

Falls Strg+Alt+J/K von einer anderen Anwendung belegt sind, werden Fallbacks
registriert (Strg+Alt+F9 / F11); der Start-Dialog nennt den aktiven Hotkey.

    pythonw sl_journal_hotkey.pyw        # Hotkey-Listener
    python  sl_journal_hotkey.pyw --test # einmal auf die aktuelle Auswahl
    python  sl_journal_hotkey.pyw --run  # einmal, Ergebnis als Dialog
"""

import os
import sys
import time
import ctypes
import threading
import win32gui

HK_JOURNAL = 1
HK_STATUS = 2
MOD_CONTROL = 0x0002
MOD_ALT = 0x0001
MOD_NOREPEAT = 0x4000
VK_J = 0x4A
VK_K = 0x4B
WM_HOTKEY = 0x0400
WM_DESTROY = 0x0002

# RegisterHotKey fails when another process owns the combination, so try
# fallbacks in order; the first free one wins and is named in the toast.
JOURNAL_COMBOS = [(VK_J, "Strg+Alt+J"), (0x78, "Strg+Alt+F9"), (0x79, "Strg+Alt+F10")]
STATUS_COMBOS = [(VK_K, "Strg+Alt+K"), (0x7A, "Strg+Alt+F11")]


def _here():
    return os.path.dirname(os.path.abspath(__file__))


def _module():
    if _here() not in sys.path:
        sys.path.insert(0, _here())
    import sl_outlook_addin_v2 as A
    return A


def _outlook():
    import win32com.client as wc
    from win32com.client import gencache
    obj = wc.GetActiveObject("Outlook.Application")
    try:
        # Early binding: late-bound Explorer/Folder expose no properties.
        return gencache.EnsureDispatch(obj)
    except Exception:
        return obj


def _log_dir():
    d = os.path.join(os.path.expanduser("~"), "AppData", "Local", "SelectLineJournal")
    os.makedirs(d, exist_ok=True)
    return d


def _trace(text: str) -> None:
    """Receipt trail in hotkey.log - proves whether WM_HOTKEY reached this
    process. Without it a silent key is indistinguishable from a dead listener."""
    try:
        with open(os.path.join(_log_dir(), "hotkey.log"), "a", encoding="utf-8") as f:
            f.write("%s %s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), text))
            f.flush()
    except OSError:
        pass


WS_POPUP = 0x80000000
WS_VISIBLE = 0x10000000
WS_EX_TOPMOST = 0x00000008
WS_EX_TOOLWINDOW = 0x00000080
WM_PAINT = 0x000F
WM_ERASEBKGND = 0x0014
WM_TIMER = 0x0113
WM_DESTROY = 0x0002
WM_CLOSE = 0x0010
DT_TOP, DT_LEFT, DT_WORDBREAK = 0x0000, 0x0000, 0x0010
TOAST_MS = 6000


def _proto():
    u, g = ctypes.windll.user32, ctypes.windll.gdi32
    VP = ctypes.c_void_p
    u.GetDC.restype = VP
    u.GetDC.argtypes = [VP]
    u.ReleaseDC.argtypes = [VP, VP]
    u.FillRect.argtypes = [VP, ctypes.c_void_p, VP]
    u.DrawTextW.restype = ctypes.c_int
    u.DrawTextW.argtypes = [VP, ctypes.c_wchar_p, ctypes.c_int, ctypes.c_void_p, ctypes.c_uint]
    g.SetBkMode.argtypes = [VP, ctypes.c_int]
    g.SetTextColor.argtypes = [VP, ctypes.c_uint]
    g.CreateFontW.restype = VP
    g.SelectObject.restype = VP
    g.SelectObject.argtypes = [VP, VP]
    g.DeleteObject.argtypes = [VP]
    g.GetStockObject.restype = VP
    g.GetStockObject.argtypes = [ctypes.c_int]


_proto()

def _toast_window(title, text):
    """Small topmost box near the tray, auto-closes. No dialog, no click."""
    gdi = ctypes.windll.gdi32
    user = ctypes.windll.user32
    work = ctypes.wintypes.RECT() if hasattr(ctypes, "wintypes") else None
    area = [0, 0, 1280, 1024]
    try:
        import ctypes.wintypes as wt
        r = wt.RECT()
        user.SystemParametersInfoW(0x0030, 0, ctypes.byref(r), 0)
        area = [r.left, r.top, r.right, r.bottom]
    except Exception:
        pass
    w, h = 460, 150
    left, top = area[2] - w - 24, area[3] - h - 24
    lines = [title] + str(text).splitlines()
    body = "\n".join(lines)[:1500]

    def wnd_proc(hwnd, msg, wparam, lparam):
        if msg == WM_PAINT:
            hdc = user.GetDC(hwnd)
            r = ctypes.wintypes.RECT()
            user.GetClientRect(hwnd, ctypes.byref(r))
            user.FillRect(hdc, ctypes.byref(r), gdi.GetStockObject(0))
            gdi.SetBkMode(hdc, 1)          # TRANSPARENT
            font = gdi.CreateFontW(16, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, "Segoe UI")
            gdi.SelectObject(hdc, font)
            gdi.SetTextColor(hdc, ctypes.c_uint(0x00202020))
            user.DrawTextW(hdc, body, -1, ctypes.byref(r), DT_TOP | DT_LEFT | DT_WORDBREAK)
            gdi.SelectObject(hdc, gdi.GetStockObject(0))   # reset font roughly
            gdi.DeleteObject(font)
            user.ReleaseDC(hwnd, hdc)
            user.ValidateRect(hwnd, 0)
            return 0
        if msg == WM_TIMER:
            user.KillTimer(hwnd, 1)
            win32gui.DestroyWindow(hwnd)
            return 0
        if msg == WM_CLOSE:
            win32gui.DestroyWindow(hwnd)
            return 0
        if msg == WM_DESTROY:
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    def show():
        cls = "SLToast"
        hinst = ctypes.windll.kernel32.GetModuleHandleW(0)
        try:
            wc = win32gui.WNDCLASS()
            wc.lpfnWndProc = wnd_proc
            wc.hInstance = hinst
            wc.lpszClassName = cls
            wc.hbrBackground = gdi.GetStockObject(0)   # WHITE_BRUSH
            wc.hCursor = user.LoadCursorW(0, 0)
            win32gui.RegisterClass(wc)
        except Exception:
            pass
        hwnd = win32gui.CreateWindowEx(WS_EX_TOPMOST | WS_EX_TOOLWINDOW, cls,
                                        "SelectLine", WS_POPUP | WS_VISIBLE,
                                        left, top, w, h, 0, 0, hinst, None)
        user.SetTimer(hwnd, 1, TOAST_MS, 0)
        user.ShowWindow(hwnd, 5)
        user.UpdateWindow(hwnd)
        msg = ctypes.wintypes.MSG()
        while user.GetMessageW(ctypes.byref(msg), 0, 0, 0) > 0:
            user.TranslateMessage(ctypes.byref(msg))
            user.DispatchMessageW(ctypes.byref(msg))

    threading.Thread(target=show, daemon=True).start()


def _toast(title, text, warning=False):
    """Notification, not a dialog: nothing to click, disappears on its own."""
    _trace("notify: %s | %s" % (title, str(text)[:200]))
    try:
        _toast_window(title + (" !" if warning else ""), text)
    except Exception as e:
        _trace("notify failed: %s" % str(e)[:200])


def _journal_selection(mod, outlook):
    cfg = mod._cfg()
    addin = mod.SelectLineJournalAddin()
    try:
        sel = list(outlook.ActiveExplorer().Selection)
    except Exception as e:
        return [], ["Keine Auswahl: %s" % str(e)[:200]]
    mails = [m for m in sel if m.Class == 43]
    if not mails:
        return [], ["Keine E-Mail ausgewaehlt."]
    _trace("Auswahl: %d Mail(s), %s" % (len(mails), "; ".join(str(m.Subject)[:40] for m in mails)))
    done, skipped = [], []
    for mail in mails:
        _trace("journalisiere %s" % str(mail.Subject)[:60])
        ok, line = addin._journal_one(mail, cfg)
        (done if ok else skipped).append(line)
        _trace("ergebnis: %s" % line[:200])
    return done, skipped


def _report(done, skipped):
    text = "Abgelegt: %d\n%s" % (len(done), "\n".join(done[:15]))
    if skipped:
        text += "\n\nUebersprungen: %d\n%s" % (len(skipped), "\n".join(skipped[:15]))
    return text


def _work(fn, title, ctx):
    """Journal/COM work runs off the pump thread. SelectLine login and the
    confirm box can block for minutes; blocking wnd_proc would freeze the
    message pump and swallow every later hotkey."""
    global BUSY
    if BUSY:
        _toast(title, "Letzter Vorgang laeuft noch - bitte warten.")
        return
    BUSY = True

    def run():
        try:
            text = fn(ctx)
        except Exception as e:
            _trace("fehler: %s" % str(e)[:400])
            text = "Fehler: %s" % str(e)[:500]
        finally:
            BUSY = False
        _toast(title, text)

    threading.Thread(target=run, daemon=True).start()


def _do_journal(ctx):
    _work(_journal_task, "SelectLine Kontaktjournal", ctx)


def _journal_task(ctx):
    if ctx.mod is None:
        ctx.mod = _module()
    if ctx.outlook is None:
        ctx.outlook = _outlook()
    done, skipped = _journal_selection(ctx.mod, ctx.outlook)
    return _report(done, skipped)


def _do_status(ctx):
    _work(_status_task, "SelectLine Status", ctx)


def _status_task(ctx):
    if ctx.mod is None:
        ctx.mod = _module()
    return ctx.mod._status_lines(ctx.mod._cfg())


def main_test():
    done, skipped = _journal_selection(_module(), _outlook())
    print(_report(done, skipped))


def main_run():
    done, skipped = _journal_selection(_module(), _outlook())
    _toast("SelectLine Kontaktjournal", _report(done, skipped))


class Ctx:
    mod = None
    outlook = None
    id = None


BUSY = False


def main_hotkey():
    import win32gui

    def wnd_proc(hwnd, msg, wparam, lparam):
        if msg == WM_HOTKEY:
            Ctx.id = wparam
            try:
                if wparam == HK_JOURNAL:
                    _do_journal(Ctx)
                elif wparam == HK_STATUS:
                    _do_status(Ctx)
                else:
                    _trace("WM_HOTKEY unbekannt id=%s" % wparam)
            except Exception as e:
                _trace("fehler: %s" % str(e)[:400])
                _toast("SelectLine Kontaktjournal", "Fehler: %s" % str(e)[:500])
            return 0
        if msg == WM_DESTROY:
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    wc = win32gui.WNDCLASS()
    wc.lpfnWndProc = wnd_proc
    wc.lpszClassName = "SelectLineJournalHotkey"
    win32gui.RegisterClass(wc)
    hwnd = win32gui.CreateWindow(wc.lpszClassName, "SelectLine", 0, 0, 0, 0, 0, 0, 0, None, None)
    u = ctypes.windll.user32

    def bind(hk_id, combos, label):
        for vk, name in combos:
            if u.RegisterHotKey(hwnd, hk_id, MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, vk):
                _trace("%s registriert: %s (hwnd=%s pid=%s)" % (label, name, hwnd, os.getpid()))
                return name
            _trace("%s: %s belegt (errno %s)" % (label, name, ctypes.GetLastError()))
        _trace("%s: kein Hotkey frei" % label)
        return None

    j = bind(HK_JOURNAL, JOURNAL_COMBOS, "Journal")
    k = bind(HK_STATUS, STATUS_COMBOS, "Status")
    if not j:
        raise SystemExit("Kein Hotkey fuer Journal verfuegbar")
    _toast("SelectLine Kontaktjournal",
           "Hotkey aktiv: %s journalisiert die markierte Mail%s.\n\nListener pid=%s"
           % (j, ", %s = Mandanten-Status" % k if k else "", os.getpid()))
    win32gui.PumpMessages()


if __name__ == "__main__":
    if "--test" in sys.argv:
        main_test()
    elif "--run" in sys.argv:
        main_run()
    else:
        main_hotkey()
