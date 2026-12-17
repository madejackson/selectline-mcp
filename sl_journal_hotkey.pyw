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
import queue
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
    """Attach to the RUNNING Outlook. Never launch one.

    Dispatch('Outlook.Application') starts a new Outlook process when nothing is
    registered. At logon the station autostarts before Outlook, so that used to
    spawn a windowless Outlook on the startup desktop - Outlook then looked
    'dead' to the user (their own launch said 'already running'). GetActiveObject
    only: no Outlook -> caller retries later.
    """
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


# ---- ribbon trigger ---------------------------------------------------------
# Outlook (Click-to-Run) cannot load an in-proc Python add-in, so the ribbon
# button is a VBA macro (SelectLineJournal.bas) that drops the selected
# EntryIDs into this file. The watcher below journals them. One window per
# click, no dialog: Strg+Alt+J stays as a global hotkey.
TRIGGER_NAME = "journal_trigger.json"


def _trigger_path(cfg):
    return os.path.join(cfg.get("spool_dir") or cfg.get("msg_dir"), TRIGGER_NAME)


def _trigger_watcher(ctx, stop):
    """Poll the trigger file; journal whatever the macro listed."""
    import json
    import pythoncom
    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
    global OPENED
    # This thread has its own COM apartment: ctx.outlook (created on the main
    # thread) cannot be used here, GetItemFromID would fail across apartments.
    app = None
    try:
        app = _outlook()
    except Exception:
        _trace("trigger-watcher: Outlook laeuft noch nicht - warte darauf")
    seen_ts = 0
    # A trigger file from a previous run must not be replayed on restart.
    try:
        with open(_trigger_path(ctx.mod._cfg()), encoding="utf-8") as fh:
            seen_ts = float(json.load(fh).get("ts") or 0)
        _trace("trigger seed: ts %s als bekannt markiert" % seen_ts)
    except Exception:
        pass
    _trace("trigger-watcher start")
    while not stop.is_set():
        path = _trigger_path(ctx.mod._cfg())
        try:
            with open(path, encoding="utf-8") as fh:
                row = json.load(fh)
        except Exception as e:
            _trace("trigger lesen: %s" % str(e)[:160])
            time.sleep(TRIGGER_POLL_SECONDS)
            continue
        ts = float(row.get("ts") or 0)
        if ts <= seen_ts:
            time.sleep(TRIGGER_POLL_SECONDS)
            continue
        seen_ts = ts
        ids = [str(x) for x in row.get("ids", [])]
        _trace("trigger: %s %s" % (row.get("source", "?"), str(row)[:120]))
        try:
            if app is None:
                app = _outlook()
            done, skipped = _journal_ids(ctx.mod, app, set(ids))
            _trace("trigger-ergebnis: %d abgelegt, %d uebersprungen" % (len(done), len(skipped)))
            _toast("SelectLine Kontaktjournal", _report(done, skipped))
        except Exception as e:
            _trace("trigger: %s" % str(e)[:300])
        time.sleep(TRIGGER_POLL_SECONDS)


TRIGGER_POLL_SECONDS = 1.0

# ---- auto journal on read ---------------------------------------------------
# ItemEvents gives an instant trigger. The Outlook object model is apartment
# affine: COM calls from this listener's thread raise RPC_E_CHANGED_MODE, so
# events only flag the EntryID and the journal runs on a dedicated STA worker
# thread (CoInitialize(STA) in its own thread = the apartment Outlook is in).
READ_POLL_SECONDS = 25
OPENED = set()
READ_EVENT = None          # threading.Event, set by ItemRead
READ_STATE_PATH = os.path.join(_log_dir(), "read_state.json")


def _read_state_load():
    try:
        import json
        with open(READ_STATE_PATH, encoding="utf-8") as fh:
            return set(json.load(fh))
    except Exception:
        return set()


def _read_state_save(ids):
    try:
        import json
        os.makedirs(os.path.dirname(READ_STATE_PATH), exist_ok=True)
        with open(READ_STATE_PATH, "w", encoding="utf-8") as fh:
            json.dump(sorted(ids)[-4000:], fh)
    except Exception as e:
        _trace("read_state save: %s" % str(e)[:120])


def _auto_mailboxes(cfg) -> list:
    """Store SMTP addresses that journal automatically. Empty list = every store."""
    return [str(x).strip().lower() for x in cfg.get("auto_mailboxes", []) if str(x).strip()]


def _store_is_auto(root_name: str, auto: list) -> bool:
    """A store's root folder is named with its SMTP address (e.g.
    'sales@thermokon.ch'), which is what the tenant map keys on."""
    if not auto:
        return True
    low = str(root_name).strip().lower()
    return low in auto


ATTACHED_EVENTS = []      # WithEvents sinks are dropped by GC if unreferenced


def _attach_events(outlook):
    """Subscribe to read events on the configured inboxes. No polling for the trigger."""
    import win32com.client
    auto = _auto_mailboxes(_module()._cfg())

    class MailEvents:
        _evlist_ = ["ItemRead"]

        def ItemRead(self, item):
            try:
                OPENED.add(str(item.EntryID))
                _trace("gelesen: %s" % str(item.Subject)[:60])
                if READ_EVENT is not None:
                    READ_EVENT.set()       # wake the worker: no polling
            except Exception as e:
                _trace("ItemRead: %s" % str(e)[:160])

    attached = []
    try:
        stores = list(outlook.Session.Stores)
    except Exception as e:
        _trace("Stores: %s" % str(e)[:160])
        return []
    for store in stores:
        try:
            root = store.GetRootFolder()
            store_name = str(root.Name)
        except Exception as e:
            _trace("store root: %s" % str(e)[:120])
            continue
        if not _store_is_auto(store_name, auto):
            _trace("events uebersprungen: %s (nicht in auto_mailboxes)" % store_name[:40])
            continue
        stack = [root]
        while stack:
            fld = stack.pop()
            try:
                name = str(fld.Name)
            except Exception:
                continue
            if name.lower() in ("posteingang", "inbox"):
                try:
                    ev = win32com.client.WithEvents(fld.Items, MailEvents)
                    ATTACHED_EVENTS.append(ev)   # keep alive: GC drops the sink
                    attached.append(str(fld.FolderPath))
                except Exception as e:
                    _trace("WithEvents %s: %s" % (name, str(e)[:120]))
            else:
                try:
                    for sub in fld.Folders:
                        stack.append(sub)
                except Exception:
                    pass
    _trace("Events an %d Inbox(en) angehaengt" % len(attached))
    return attached


def _journal_ids(mod, outlook, ids):
    """Journal the mails with these EntryIDs, on the caller's (STA) thread."""
    cfg = mod._cfg()
    addin = mod.SelectLineJournalAddin()
    done, skipped = [], []
    for mid in list(ids):
        ids.discard(mid)
        try:
            mail = outlook.Session.GetItemFromID(mid)
        except Exception:
            continue                      # deleted / moved mail
        if mail.Class != 43:
            continue
        _trace("auto-journal %s" % str(mail.Subject)[:60])
        ok, line = addin._journal_one(mail, cfg)
        (done if ok else skipped).append(line)
        _trace("ergebnis: %s" % line[:200])
    return done, skipped


def _read_worker(ctx):
    """STA worker. Blocked on READ_EVENT, so nothing polls: ItemRead wakes it,
    journals, and it blocks again. One bounded catch-up at start for reads that
    happened while this station was down."""
    import pythoncom
    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
    global READ_SEEN, OPENED
    _trace("read-worker start")
    # The catch-up sweep reads up to 300 items per folder; Outlook's object model
    # is apartment-affine, so that flood delays the ItemRead sinks. Attach first,
    # sweep later.
    time.sleep(12)
    try:
        ctx.mod = _module()
        ctx.outlook = _outlook()
        catchup = _sweep_unread(ctx, seed=not os.path.exists(READ_STATE_PATH))
        if catchup:
            OPENED |= catchup
        _read_state_save(READ_SEEN)
    except Exception as e:
        _trace("catchup: %s" % str(e)[:200])
    while True:
        # Timeout = periodic sweep: ItemRead only fires when Outlook opens an
        # item, so reads done by rules/markers (or by code) need the sweep.
        fired = READ_EVENT.wait(READ_POLL_SECONDS)
        READ_EVENT.clear()
        try:
            if ctx.outlook is None:
                ctx.outlook = _outlook()
            if not fired:
                fresh = _sweep_unread(ctx)
                if fresh:
                    OPENED |= fresh
            if not OPENED:
                continue
            done, skipped = _journal_ids(ctx.mod, ctx.outlook, OPENED)
            if done:
                _toast("SelectLine Kontaktjournal",
                       "Beim Gelesen abgelegt: %d\n%s" % (len(done), "\n".join(done[:6])))
            if skipped:
                _toast("SelectLine Kontaktjournal",
                       "Beim Gelesen: %d uebersprungen\n%s"
                       % (len(skipped), "\n".join(skipped[:6])), warning=True)
            _read_state_save(READ_SEEN)
        except Exception as e:
            _trace("read worker: %s" % str(e)[:400])


READ_SEEN = set()
SWEEP_LIMIT = 40


def _sweep_unread(ctx, seed=False):
    """Read mails this station never journaled (it started after the read).

    seed=True marks them as known without journaling - the first run must not
    push the whole mailbox into SelectLine. Unread mail is never touched.
    """
    global READ_SEEN
    cfg = ctx.mod._cfg()
    auto = _auto_mailboxes(cfg)
    ids = set()
    try:
        for store in ctx.outlook.Session.Stores:
            root = store.GetRootFolder()
            if not _store_is_auto(str(root.Name), auto):
                continue
            stack = [root]
            while stack:
                fld = stack.pop()
                try:
                    name = str(fld.Name)
                except Exception:
                    continue
                if name.lower() in ("posteingang", "inbox"):
                    try:
                        items = fld.Items
                        n = min(items.Count, 300)
                        for i in range(1, n + 1):
                            m = items.Item(i)
                            try:
                                if m.Class == 43 and not m.UnRead:
                                    eid = str(m.EntryID)
                                    if eid not in READ_SEEN:
                                        ids.add(eid)
                            except Exception:
                                continue
                    except Exception:
                        continue
                else:
                    stack.extend(list(fld.Folders))
            if len(ids) > SWEEP_LIMIT:
                break
    except Exception as e:
        _trace("sweep: %s" % str(e)[:200])
    fresh = ids - READ_SEEN
    READ_SEEN |= ids
    if seed:
        _trace("seed: %d gelesene Mail(s) als bekannt markiert, keine abgelegt" % len(ids))
        return set()
    return set(list(fresh)[:SWEEP_LIMIT])


def _selected_ids(outlook):
    """EntryIDs of the current Explorer selection, as strings."""
    try:
        sel = list(outlook.ActiveExplorer().Selection)
    except Exception:
        return []
    return [str(m.EntryID) for m in sel if m.Class == 43]


def _journal_ids_async(ids) -> int:
    """Hand EntryIDs to the STA read worker (it owns the COM apartment). The
    manual button uses this, so no COM call happens on the UI thread."""
    n = 0
    for eid in ids:
        if eid and eid not in OPENED:
            OPENED.add(eid)
            n += 1
    if n and READ_EVENT is not None:
        READ_EVENT.set()
    return n


def _journal_selection(mod, outlook, mails=None):
    cfg = mod._cfg()
    addin = mod.SelectLineJournalAddin()
    if mails is None:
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


# ---- manual panel -----------------------------------------------------------
# A small always-on-top window: one button journals whatever is selected in
# Outlook, from ANY mailbox (personal inbox included). The read-trigger stays
# restricted to cfg["auto_mailboxes"]; manual is deliberately unrestricted.
# Tk owns the main thread. COM work runs on ONE STA action thread so the panel
# never blocks while a SelectLine client logs in.

PANEL_REFRESH_MS = 20000
ACTION_Q = queue.Queue()


def _action_thread_target():
    """Single STA worker for panel actions (status text, selection, journals).
    Own Outlook object: the object model is apartment-affine."""
    import pythoncom
    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
    _trace("action-thread start")
    try:
        Ctx.outlook = _outlook()
    except Exception as e:
        _trace("action-thread outlook: %s" % str(e)[:200])
    while True:
        fn = ACTION_Q.get()
        try:
            fn()
        except Exception as e:
            _trace("panel-action: %s" % str(e)[:300])
            _panel_state["text"] = "Fehler: %s" % str(e)[:300]


def _pump_thread(fn):
    """Thread with its own Win32 message pump (RegisterHotKey / WithEvents are
    per-thread and need dispatching). Every step is traced: pythonw has no
    console, and a thread that dies silently is invisible."""
    def run():
        try:
            import pythoncom
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
            _trace("pump-thread %s start" % getattr(fn, "__name__", "?"))
            fn()
            _trace("pump-thread %s bereit" % getattr(fn, "__name__", "?"))
        except Exception as e:
            _trace("pump-thread %s: %s" % (getattr(fn, "__name__", "?"), str(e)[:300]))
            return
        msg = ctypes.wintypes.MSG()
        u = ctypes.windll.user32
        while u.GetMessageW(ctypes.byref(msg), 0, 0, 0) > 0:
            u.TranslateMessage(ctypes.byref(msg))
            u.DispatchMessageW(ctypes.byref(msg))
    t = threading.Thread(target=run, daemon=True)
    t.start()
    return t


def _hotkey_window(ctx, label_cb):
    """Runs on a pumping thread: window + hotkeys, reports the bound combo."""
    import win32gui
    u = ctypes.windll.user32

    def wnd_proc(hwnd, msg, wparam, lparam):
        if msg == WM_HOTKEY:
            if wparam == HK_JOURNAL:
                _do_journal(ctx)
            elif wparam == HK_STATUS:
                _do_status(ctx)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    wc = win32gui.WNDCLASS()
    wc.lpfnWndProc = wnd_proc
    wc.lpszClassName = "SelectLineJournalHotkey"
    win32gui.RegisterClass(wc)
    hwnd = win32gui.CreateWindow(wc.lpszClassName, "SelectLine", 0, 0, 0, 0, 0, 0, 0, None, None)
    ctx.hwnd = hwnd
    bound = []
    for hk_id, combos in ((HK_JOURNAL, JOURNAL_COMBOS), (HK_STATUS, STATUS_COMBOS)):
        for vk, name in combos:
            if u.RegisterHotKey(hwnd, hk_id, MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, vk):
                _trace("%s registriert (panel pid=%s)" % (name, os.getpid()))
                bound.append((hk_id, name))
                break
            _trace("%s belegt (errno %s)" % (name, ctypes.GetLastError()))
    label_cb(bound)


def _panel_manual(ctx):
    """Button press (on the STA action thread): journal Outlook's selection."""
    if ctx.outlook is None:
        ctx.outlook = _outlook()
    ids = _selected_ids(ctx.outlook)
    _trace("panel: manuell ablegen %d Mail(s)" % len(ids))
    if not ids:
        _panel_state["text"] = "Keine Mail in Outlook ausgewaehlt."
        return
    done, skipped = _journal_selection(ctx.mod, ctx.outlook)
    _panel_state["text"] = _report(done, skipped)


def _local_status(cfg):
    """Panel status WITHOUT COM: tenant map, auto mailboxes, spool depth.

    `_status_lines` probes live XFakt instances, and a COM activation spawns a
    SelectLine client process - far too heavy for a 20 s refresh. Use Strg+Alt+K
    (or the MCP tools) when live client state is wanted.
    """
    d = cfg.get("spool_dir") or cfg.get("msg_dir")
    lines = ["Mandanten: %s" % ", ".join(
        "%s->%s" % (dom, ten) for dom, ten in sorted(cfg["tenants"].items())),
        "Auto bei Gelesen: %s" % (", ".join(_auto_mailboxes(cfg)) or "alle Mailboxen")]
    for tenant in sorted(set(cfg["tenants"].values()) | {cfg["default_tenant"]}):
        path = os.path.join(d, "journal_spool_%s.jsonl" % tenant)
        try:
            with open(path, encoding="utf-8") as fh:
                n = sum(1 for line in fh if line.strip())
            lines.append("Spool %s: %d" % (tenant, n))
        except OSError:
            lines.append("Spool %s: 0" % tenant)
    try:
        with open(os.path.join(d, "journal_ledger.jsonl"), encoding="utf-8") as fh:
            lines.append("Journalisiert: %d" % sum(1 for line in fh if line.strip()))
    except OSError:
        pass
    return "\n".join(lines)


def _panel_status(ctx):
    """Status + current selection (on the STA action thread, own Outlook object)."""
    if ctx.outlook is None:
        ctx.outlook = _outlook()          # created IN this apartment
    text = _local_status(ctx.mod._cfg())
    try:
        sel = len(_selected_ids(ctx.outlook))
        text += "\n\nOutlook-Auswahl: %d Mail(s)" % sel if sel else ""
    except Exception as e:
        text += "\n(Outlook nicht erreichbar: %s)" % str(e)[:80]
    _panel_state["text"] = text


def main_panel():
    """Startup entry: panel + hotkeys + auto-read in one process."""
    import tkinter as tk
    ctx = Ctx()
    ctx.mod = _module()
    cfg = ctx.mod._cfg()

    threading.Thread(target=_action_thread_target, daemon=True).start()
    stop = threading.Event()
    threading.Thread(target=_trigger_watcher, args=(ctx, stop), daemon=True).start()

    def events():
        """ItemRead sinks must live in their own apartment: an Outlook object
        created on the Tk thread cannot be used from this thread."""
        try:
            _attach_events(_outlook())
        except Exception as e:
            _trace("events attach: %s" % str(e)[:300])
    _pump_thread(events)
    global READ_SEEN, READ_EVENT
    READ_SEEN |= _read_state_load()
    READ_EVENT = threading.Event()
    threading.Thread(target=_read_worker, args=(ctx,), daemon=True).start()
    _trace("auto-journal beim Gelesen aktiv (Events + %ds Sweep, Mailboxen: %s)"
           % (READ_POLL_SECONDS, ", ".join(_auto_mailboxes(cfg)) or "alle"))

    root = tk.Tk()
    root.title("SelectLine Kontaktjournal")
    root.attributes("-topmost", True)
    root.geometry("+900+120")
    root.resizable(False, False)

    status = tk.Label(root, text="laeuft (pid %s)" % os.getpid(),
                      font=("Segoe UI", 9), justify="left", anchor="w")
    status.pack(fill="x", padx=10, pady=(8, 2))

    def press():
        ACTION_Q.put(lambda: _panel_manual(ctx))

    tk.Button(root, text="Markierte Mail(s) ablegen", command=press,
              font=("Segoe UI", 11, "bold"), relief="raised", padx=12, pady=6).pack(
        fill="x", padx=10, pady=6)

    hotkey_label = tk.Label(root, text="", font=("Segoe UI", 8), fg="#555")
    hotkey_label.pack(fill="x", padx=10, pady=(0, 6))

    def tick():
        ACTION_Q.put(lambda: _panel_status(ctx))
        status.config(text=_panel_state.get("text", ""))
        root.after(PANEL_REFRESH_MS, tick)

    root.after(1500, tick)

    def label_cb(bound):
        combo = next((n for i, n in bound if i == HK_JOURNAL), "keinen")
        root.after(0, lambda: hotkey_label.config(
            text="Hotkey %s = markierte Mail ablegen (wie der Button)" % combo))
    _pump_thread(lambda: _hotkey_window(ctx, label_cb))

    _toast("SelectLine Kontaktjournal",
           "Panel aktiv. Button oder Strg+Alt+J legt die markierte Mail ab "
           "(jedes Postfach, auch privat). Automatisch bei Gelesen: %s. pid=%s"
           % (", ".join(_auto_mailboxes(cfg)) or "alle Mailboxen", os.getpid()))
    root.mainloop()


_panel_state = {"text": ""}


class Ctx:
    mod = None
    outlook = None
    id = None


BUSY = False


# ---- tray icon (status + manual journal) ------------------------------------
TRAY_SIZE = 32
TRAY_REFRESH_MS = 20000
WM_TRAY = 0x0800
NIF_MESSAGE, NIF_ICON, NIF_TIP = 0x1, 0x2, 0x4
NIM_ADD, NIM_MODIFY, NIM_DELETE = 0, 1, 2
MF_STRING, MF_SEPARATOR = 0x0, 0x1
TPM_RIGHTBUTTON = 0x2
ID_TRAY_JOURNAL, ID_TRAY_STATUS, ID_TRAY_QUIT, ID_TRAY_DRAIN = 1, 2, 3, 4
SWITCH_IDS = {}          # menu command id -> tenant alias


def _tray_icon_path(kind: str) -> str:
    return os.path.join(_log_dir(), "tray_%s.ico" % kind)


def _draw_tray_icons() -> None:
    """Two status icons drawn with PIL (green = idle, orange = spool waiting)."""
    from PIL import Image, ImageDraw
    for kind, rgb in (("ok", (46, 125, 50)), ("warn", (239, 108, 0))):
        img = Image.new("RGBA", (TRAY_SIZE, TRAY_SIZE), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.ellipse((1, 1, TRAY_SIZE - 2, TRAY_SIZE - 2), fill=rgb + (255,),
                  outline=(255, 255, 255, 255))
        d.text((9, 9), "SL", fill=(255, 255, 255, 255))
        img.save(_tray_icon_path(kind), "ICO")


def _load_tray_icon(kind: str):
    import win32con
    import win32gui
    path = _tray_icon_path(kind)
    if not os.path.exists(path):
        _draw_tray_icons()
    return win32gui.LoadImage(0, path, win32con.IMAGE_ICON, 0, 0,
                              win32con.LR_LOADFROMFILE | win32con.LR_DEFAULTSIZE)


def _spool_total(cfg) -> int:
    d = cfg.get("spool_dir") or cfg.get("msg_dir")
    n = 0
    for tenant in set(cfg["tenants"].values()) | {cfg["default_tenant"]}:
        try:
            with open(os.path.join(d, "journal_spool_%s.jsonl" % tenant),
                      encoding="utf-8") as fh:
                n += sum(1 for line in fh if line.strip())
        except OSError:
            pass
    return n


def _tray_tip(cfg) -> str:
    """Tooltip: auto mailboxes, spool depth, journal count. No COM - a status
    probe must not spawn a SelectLine client."""
    d = cfg.get("spool_dir") or cfg.get("msg_dir")
    try:
        with open(os.path.join(d, "journal_ledger.jsonl"), encoding="utf-8") as fh:
            done = sum(1 for line in fh if line.strip())
    except OSError:
        done = 0
    spool = _spool_total(cfg)
    return ("SelectLine Kontaktjournal (pid %s)\nAuto bei Gelesen: %s\n"
            "Spool: %d   Journalisiert: %d\nRechtsklick: ablegen / Status / beenden"
            % (os.getpid(), ", ".join(_auto_mailboxes(cfg)) or "alle Mailboxen",
               spool, done))


SPool_DRAIN_MIN = 300


def _drain_task(ctx):
    """Work the queued spools on the STA action thread (COM + takeover here)."""
    cfg = ctx.mod._cfg()
    addin = ctx.mod.SelectLineJournalAddin()
    _trace("spool-drain start")
    try:
        out = ctx.mod.drain_spools(cfg, addin)
    except Exception as e:
        _trace("spool-drain: %s" % str(e)[:300])
        out = ["Fehler: %s" % str(e)[:200]]
    text = "\n".join(out) or "Keine Warteaufnahmen."
    _trace("spool-drain: %s" % text.replace("\n", " | ")[:400])
    _toast("SelectLine Spool", text)


def _drain_worker(ctx, stop):
    """Periodic spool drain. The station, not the user, empties the queues:
    each tenant gets a takeover window, writes its rows, then the other
    tenants' clients are restarted."""
    while not stop.is_set():
        interval = ctx.mod._cfg().get("spool_drain_seconds", SPool_DRAIN_MIN)
        if stop.wait(max(60, int(interval))):
            return
        cfg = ctx.mod._cfg()
        pending = _spool_pending(cfg)
        if pending:
            _trace("spool-drain faellig: %s" % pending)
            ACTION_Q.put(lambda: _drain_task(ctx))


def _tenant_aliases(cfg) -> set:
    return {t.upper() for t in set(cfg["tenants"].values()) | {cfg["default_tenant"]}}


def _spool_pending(cfg) -> str:
    d = cfg.get("spool_dir") or cfg.get("msg_dir")
    parts = []
    for tenant in sorted(set(cfg["tenants"].values()) | {cfg["default_tenant"]}):
        try:
            with open(os.path.join(d, "journal_spool_%s.jsonl" % tenant),
                      encoding="utf-8") as fh:
                n = sum(1 for line in fh if line.strip())
            if n:
                parts.append("%s=%d" % (tenant, n))
        except OSError:
            pass
    return ", ".join(parts)


def _msg(title, text, yes=False):
    """Modal message on the station thread. Returns True for 'Ja/OK'. The
    switch flow needs a real confirmation: it closes the other tenant's
    client and ends the SelectLine session proxy."""
    import win32con
    import win32gui
    flags = (win32con.MB_OKCANCEL if yes else win32con.MB_OK) | win32con.MB_TOPMOST
    if yes:
        flags |= win32con.MB_ICONWARNING
    return win32gui.MessageBox(0, text[:2500], title, flags) == win32con.IDOK


def _switch_task(ctx, want):
    """Explicit, user-clicked session switch (closes the other tenant's client
    + the ModuleService session proxy, starts the wanted client visibly)."""
    cfg = ctx.mod._cfg()
    if not _msg("SelectLine Sitzungswechsel",
                "Mandant %s soll die COM-Sitzung uebernehmen.\n\n"
                "Dafuer werden der Client des anderen Mandanten und der "
                "SelectLine ModuleService (Sitzung-Proxy) beendet und der "
                "Client %s gestartet.\n\nFortfahren?" % (want, want), yes=True):
        _trace("switch %s abgebrochen" % want)
        return
    text = ctx.mod._switch_session(want, cfg)
    _trace("switch %s: %s" % (want, text.replace("\n", " | ")[:400]))
    _toast("SelectLine Sitzungswechsel %s" % want, text)


def _tray_manual(ctx):
    """Menu action on the STA action thread (its own Outlook object)."""
    if ctx.outlook is None:
        ctx.outlook = _outlook()
    done, skipped = _journal_selection(ctx.mod, ctx.outlook)
    _toast("SelectLine Kontaktjournal", _report(done, skipped))


def _session_status(mod):
    """Which Mandant the COM session serves right now (one attach, no spawn
    while any client runs). Explains a non-empty spool: rows for a tenant the
    session does not serve stay queued."""
    try:
        _t, connect = mod._tenant_libs()
        app = connect("", timeout=10, take_over=False)
        return "Sitzung dient: %s (Benutzer %s)" % (mod._safe(app, "Mandant"),
                                                    mod._safe(app, "Benutzer"))
    except Exception as e:
        return "Sitzung: nicht erreichbar (%s)" % str(e)[:90]


def _tray_status(ctx):
    _toast("SelectLine Kontaktjournal",
           _local_status(ctx.mod._cfg()) + "\n" + _session_status(ctx.mod))


def _tray(ctx, stop, main_hwnd):
    """Notification-area icon. Left click = status, right click = menu."""
    import pythoncom
    import win32con
    import win32gui
    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)

    cfg = ctx.mod._cfg()
    hicon = _load_tray_icon("warn" if _spool_total(cfg) > 0 else "ok")

    def wnd_proc(hwnd, msg, wparam, lparam):
        if msg == WM_TRAY:
            if lparam in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK):
                ACTION_Q.put(lambda: _tray_status(ctx))
                return 0
            if lparam == win32con.WM_RBUTTONUP:
                menu = win32gui.CreatePopupMenu()
                win32gui.AppendMenu(menu, MF_STRING, ID_TRAY_JOURNAL,
                                    "SL ablegen (Outlook-Auswahl)")
                win32gui.AppendMenu(menu, MF_STRING, ID_TRAY_STATUS,
                                    "Status anzeigen")
                win32gui.AppendMenu(menu, MF_STRING, ID_TRAY_DRAIN,
                                    "Spool jetzt abarbeiten")
                win32gui.AppendMenu(menu, MF_SEPARATOR, 0, "")
                SWITCH_IDS.clear()
                for alias in sorted(_tenant_aliases(cfg)):
                    cmd = 100 + len(SWITCH_IDS)
                    SWITCH_IDS[cmd] = alias
                    win32gui.AppendMenu(menu, MF_STRING, cmd,
                                        "Sitzung auf %s wechseln" % alias)
                win32gui.AppendMenu(menu, MF_SEPARATOR, 0, "")
                win32gui.AppendMenu(menu, MF_STRING, ID_TRAY_QUIT,
                                    "Station beenden")
                win32gui.SetForegroundWindow(hwnd)
                x, y = win32gui.GetCursorPos()
                cmd = win32gui.TrackPopupMenu(menu, TPM_RIGHTBUTTON, x, y, 0, hwnd, None)
                win32gui.DestroyMenu(menu)
                if cmd == ID_TRAY_JOURNAL:
                    ACTION_Q.put(lambda: _tray_manual(ctx))
                elif cmd == ID_TRAY_STATUS:
                    ACTION_Q.put(lambda: _tray_status(ctx))
                elif cmd == ID_TRAY_DRAIN:
                    ACTION_Q.put(lambda: _drain_task(ctx))
                elif cmd in SWITCH_IDS:
                    want = SWITCH_IDS[cmd]
                    ACTION_Q.put(lambda: _switch_task(ctx, want))
                elif cmd == ID_TRAY_QUIT:
                    stop.set()
                    win32gui.PostMessage(main_hwnd, WM_CLOSE, 0, 0)
                return 0
        if msg == WM_TIMER:
            c = ctx.mod._cfg()
            nid.hIcon = _load_tray_icon("warn" if _spool_total(c) > 0 else "ok")
            nid.szTip = _tray_tip(c)
            shell32.Shell_NotifyIconW(NIM_MODIFY, ctypes.byref(nid))
            return 0
        if msg == WM_DESTROY:
            shell32.Shell_NotifyIconW(NIM_DELETE, ctypes.byref(nid))
            win32gui.DestroyIcon(hicon)
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    wc = win32gui.WNDCLASS()
    wc.lpfnWndProc = wnd_proc
    wc.lpszClassName = "SelectLineJournalTray"
    win32gui.RegisterClass(wc)
    hwnd = win32gui.CreateWindow(wc.lpszClassName, "SelectLineTray", 0, 0, 0, 0, 0, 0, 0, None, None)

    class NID(ctypes.Structure):
        _fields_ = [("cbSize", ctypes.c_uint32), ("hWnd", ctypes.c_void_p),
                    ("uID", ctypes.c_uint32), ("uFlags", ctypes.c_uint32),
                    ("uCallbackMessage", ctypes.c_uint32),
                    ("hIcon", ctypes.c_void_p),
                    ("szTip", ctypes.c_wchar * 64)]

    nid = NID()
    nid.cbSize = ctypes.sizeof(NID)
    nid.hWnd = hwnd
    nid.uID = 1
    nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
    nid.uCallbackMessage = WM_TRAY
    nid.hIcon = hicon
    nid.szTip = _tray_tip(cfg)[:63]
    shell32 = ctypes.windll.shell32
    shell32.Shell_NotifyIconW(NIM_ADD, ctypes.byref(nid))
    ctypes.windll.user32.SetTimer(hwnd, 1, TRAY_REFRESH_MS, 0)
    _trace("tray-icon aktiv (pid=%s, tip=%s)" % (os.getpid(), _tray_tip(cfg).splitlines()[0]))


def main_listener():
    """Window-less station: ribbon trigger + hotkeys + auto-read.

    The ribbon button lives in Outlook's own menu (VBA macro), so there is no
    extra window to keep on screen. Strg+Alt+J still works globally.
    """
    global READ_SEEN, READ_EVENT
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
    ctx = Ctx()
    ctx.mod = _module()
    cfg = ctx.mod._cfg()
    READ_EVENT = threading.Event()
    stop = threading.Event()
    threading.Thread(target=_trigger_watcher, args=(ctx, stop), daemon=True).start()
    threading.Thread(target=_action_thread_target, daemon=True).start()
    threading.Thread(target=_drain_worker, args=(ctx, stop), daemon=True).start()
    _pump_thread(lambda: _tray(ctx, stop, hwnd))
    if cfg.get("auto_read", True):
        READ_SEEN |= _read_state_load()
        threading.Thread(target=_read_worker, args=(ctx,), daemon=True).start()

        def events():
            """ItemRead sinks live in their own apartment. Outlook may start
            AFTER this station (autostart order), so wait for it."""
            app = None
            while app is None and not stop.is_set():
                try:
                    app = _outlook()
                except Exception:
                    time.sleep(10)
            _trace("Events an %d Inbox(en) angehaengt" % len(_attach_events(app)))
        _pump_thread(events)
        _trace("auto-journal beim Gelesen aktiv (Events + %ds Sweep, Mailboxen: %s)"
               % (READ_POLL_SECONDS, ", ".join(_auto_mailboxes(cfg)) or "alle"))
    _toast("SelectLine Kontaktjournal",
           "Station laeuft (pid %s).\nTray-Icon: Linksklick = Status, "
           "Rechtsklick = ablegen / Status / beenden.\nHotkey %s.\n"
           "Auto bei Gelesen: %s"
           % (os.getpid(), j, ", ".join(_auto_mailboxes(cfg)) or "alle Mailboxen"))
    win32gui.PumpMessages()


main_hotkey = main_listener


def _crash_log(exc):
    """pythonw has no console: a startup exception must reach hotkey.log."""
    import traceback
    try:
        with open(os.path.join(_log_dir(), "hotkey.log"), "a", encoding="utf-8") as f:
            f.write("CRASH pid=%s\n%s\n" % (os.getpid(),
                    traceback.format_exc()[:2000]))
    except OSError:
        pass


if __name__ == "__main__":
    if "--test" in sys.argv:
        main_test()
    elif "--run" in sys.argv:
        main_run()
    elif "--panel" in sys.argv:
        main_panel()
    elif "--hotkey" in sys.argv:
        main_hotkey()
    elif "--panel" in sys.argv:
        main_panel()
    else:
        try:
            main_listener()
        except SystemExit:
            raise
        except Exception as e:
            _crash_log(e)
            raise
