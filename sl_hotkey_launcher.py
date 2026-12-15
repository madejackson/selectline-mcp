"""Start the journal hotkey listener on the INTERACTIVE desktop.

Processes spawned from a service/automation shell inherit that shell's
desktop, where MessageBoxes are invisible to the user - the hotkey fires and
looks dead. STARTUPINFOW.lpDesktop pins the child to winsta0\\Default.
"""

import os
import subprocess
import sys

TARGET = "sl_journal_hotkey.pyw"


def interactive() -> int:
    import ctypes

    class SI(ctypes.Structure):
        _fields_ = [("cb", ctypes.c_ulong), ("lpReserved", ctypes.c_wchar_p),
                    ("lpDesktop", ctypes.c_wchar_p), ("lpTitle", ctypes.c_wchar_p),
                    ("dwX", ctypes.c_ulong), ("dwY", ctypes.c_ulong),
                    ("dwXSize", ctypes.c_ulong), ("dwYSize", ctypes.c_ulong),
                    ("dwXCountChars", ctypes.c_ulong), ("dwYCountChars", ctypes.c_ulong),
                    ("dwFillAttribute", ctypes.c_ulong), ("dwFlags", ctypes.c_ulong),
                    ("wShowWindow", ctypes.c_ushort), ("cbReserved2", ctypes.c_ushort),
                    ("lpReserved2", ctypes.c_void_p),
                    ("hStdInput", ctypes.c_void_p), ("hStdOutput", ctypes.c_void_p),
                    ("hStdError", ctypes.c_void_p)]

    si = SI()
    si.cb = ctypes.sizeof(SI)
    si.lpDesktop = "winsta0\\Default"
    si.dwFlags = 0x0001  # STARTF_USESHOWWINDOW
    si.wShowWindow = 0   # SW_HIDE

    pi = ctypes.c_void_p * 4
    handles = pi()

    class PI(ctypes.Structure):
        _fields_ = [("hProcess", ctypes.c_void_p), ("hThread", ctypes.c_void_p),
                    ("dwProcessId", ctypes.c_ulong), ("dwThreadId", ctypes.c_ulong)]

    info = PI()
    here = os.path.dirname(os.path.abspath(__file__))
    pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if not os.path.exists(pythonw):
        pythonw = sys.executable
    cmd = '"%s" "%s"' % (pythonw, os.path.join(here, TARGET))

    k32 = ctypes.windll.kernel32
    ok = k32.CreateProcessW(None, cmd, None, None, False, 0, None, here,
                            ctypes.byref(si), ctypes.byref(info))
    if not ok:
        print("CreateProcessW failed errno=%s" % ctypes.GetLastError())
        return 1
    print("started pid=%s on winsta0\\Default" % info.dwProcessId)
    k32.CloseHandle(info.hProcess)
    k32.CloseHandle(info.hThread)
    return 0


if __name__ == "__main__":
    sys.exit(interactive())
