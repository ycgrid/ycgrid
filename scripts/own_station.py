# SPDX-License-Identifier: Apache-2.0
"""A window station of the script's own: Windows' clipboard as YCGrid really uses it, without the person's.

Windows keeps one clipboard for each window station. WinSta0 is the station a person works in, and its clipboard is theirs:
no test touches it, so a hidden YCGrid there keeps a clipboard of its own, inside its process, and nothing that crosses
Windows' clipboard was ever run by a tool: a copy pasted into another YCGrid window (every workbook is a process), text
from another program, text given to one, a program that holds the clipboard.

enter() makes a new station with a desktop nobody sees and moves this process there. Every YCGrid started afterwards
(hidden, as always) is there too, finds that it isn't on WinSta0 and uses Windows' clipboard: that station's, which is
nobody's. The functions below are then "another program" on the same clipboard. Each refuses to run on WinSta0.

Windows gives a logon session one such station (only an administrator may name another), so two scripts that enter it
share its clipboard: enter() waits until the script that came first has ended.
"""
from __future__ import annotations

import ctypes
import ctypes.wintypes as w
import threading
import time

_u = ctypes.WinDLL("user32", use_last_error=True)
_k = ctypes.WinDLL("kernel32", use_last_error=True)
_u.CreateWindowStationW.restype = ctypes.c_void_p
_u.CreateWindowStationW.argtypes = [w.LPCWSTR, w.DWORD, w.DWORD, ctypes.c_void_p]
_u.CreateDesktopW.restype = ctypes.c_void_p
_u.CreateDesktopW.argtypes = [w.LPCWSTR, w.LPCWSTR, ctypes.c_void_p, w.DWORD, w.DWORD, ctypes.c_void_p]
_u.GetProcessWindowStation.restype = ctypes.c_void_p
_u.SetProcessWindowStation.argtypes = [ctypes.c_void_p]
_u.SetThreadDesktop.argtypes = [ctypes.c_void_p]
_u.GetThreadDesktop.restype = ctypes.c_void_p
_u.GetThreadDesktop.argtypes = [w.DWORD]
_u.GetUserObjectInformationW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p, w.DWORD, ctypes.POINTER(w.DWORD)]
_u.OpenClipboard.argtypes = [ctypes.c_void_p]
_u.GetClipboardData.restype = ctypes.c_void_p
_u.GetClipboardData.argtypes = [w.UINT]
_u.SetClipboardData.restype = ctypes.c_void_p
_u.SetClipboardData.argtypes = [w.UINT, ctypes.c_void_p]
_u.EnumClipboardFormats.argtypes = [w.UINT]
_u.GetClipboardFormatNameW.argtypes = [w.UINT, w.LPWSTR, ctypes.c_int]
_u.IsClipboardFormatAvailable.argtypes = [w.UINT]
_u.RegisterClipboardFormatW.argtypes = [w.LPCWSTR]
_k.GlobalAlloc.restype = ctypes.c_void_p
_k.GlobalAlloc.argtypes = [w.UINT, ctypes.c_size_t]
_k.GlobalLock.restype = ctypes.c_void_p
_k.GlobalLock.argtypes = [ctypes.c_void_p]
_k.GlobalUnlock.argtypes = [ctypes.c_void_p]
_k.GlobalSize.restype = ctypes.c_size_t
_k.GlobalSize.argtypes = [ctypes.c_void_p]
_k.GlobalFree.argtypes = [ctypes.c_void_p]
_k.CreateMutexW.restype = ctypes.c_void_p
_k.CreateMutexW.argtypes = [ctypes.c_void_p, w.BOOL, w.LPCWSTR]
_k.WaitForSingleObject.argtypes = [ctypes.c_void_p, w.DWORD]

CF_UNICODETEXT = 13
_MAXIMUM_ALLOWED = 0x02000000
_GMEM_MOVEABLE = 2
_desk = None  # the station's desktop: a thread that isn't the one enter() ran on joins it before it uses the clipboard
_turn = None  # held until this process ends: the station's clipboard is one script's at a time


def name() -> str:
    """The window station this process is on ("WinSta0": the person's)."""
    buf = ctypes.create_unicode_buffer(256)
    n = w.DWORD(0)
    _u.GetUserObjectInformationW(_u.GetProcessWindowStation(), 2, buf, 512, ctypes.byref(n))
    return buf.value


def own() -> bool:
    return name().lower() != "winsta0"


def enter() -> str:
    """Move this process to a window station of its own (once); returns its name. Call it before anything starts a
    YCGrid: a process is on the station its parent was on when it started."""
    global _desk, _turn
    if _turn is None:
        _turn = _k.CreateMutexW(None, False, "Local\\ycgrid.own_station")
        if _k.WaitForSingleObject(_turn, 3600 * 1000) not in (0, 0x80):  # (0x80: the script before ended without letting go)
            raise OSError("another script kept the window station's clipboard for an hour")
    if not own():
        station = _u.CreateWindowStationW(None, 0, _MAXIMUM_ALLOWED, None)
        if not station or not _u.SetProcessWindowStation(station):
            raise OSError(ctypes.get_last_error(), "a window station couldn't be made")
        desk = _u.CreateDesktopW("yc", None, None, 0, _MAXIMUM_ALLOWED, None)
        if not desk or not _u.SetThreadDesktop(desk):
            raise OSError(ctypes.get_last_error(), "the window station's desktop couldn't be made")
        if not own():
            raise OSError("still on WinSta0")
    _desk = _u.GetThreadDesktop(_k.GetCurrentThreadId())
    return name()


def _mine():
    if not own():
        raise RuntimeError("this is WinSta0, whose clipboard is the person's: call own_station.enter() first")


def _open(tries: int = 200):
    for _ in range(tries):
        if _u.OpenClipboard(None):
            return
        time.sleep(0.01)
    raise OSError("the clipboard stayed with another program")


def sequence() -> int:
    """Windows' count of the clipboard's changes."""
    _mine()
    return int(_u.GetClipboardSequenceNumber())


def formats() -> list[str]:
    """The names of what is on the clipboard, in order ("CF_13" for a format Windows numbers)."""
    _mine()
    _open()
    try:
        out, f = [], 0
        while True:
            f = _u.EnumClipboardFormats(f)
            if not f:
                return out
            buf = ctypes.create_unicode_buffer(128)
            out.append(buf.value if _u.GetClipboardFormatNameW(f, buf, 128) else f"CF_{f}")
    finally:
        _u.CloseClipboard()


def get_text() -> str | None:
    """The clipboard's text, as a program that pastes text asks for it; None when it holds none."""
    _mine()
    _open()
    try:
        h = _u.GetClipboardData(CF_UNICODETEXT)
        if not h:
            return None
        p = _k.GlobalLock(h)
        try:
            return ctypes.wstring_at(p)
        finally:
            _k.GlobalUnlock(h)
    finally:
        _u.CloseClipboard()


def get_bytes(fmt: str) -> bytes | None:
    """What the clipboard holds in a named format; None when it has none."""
    _mine()
    f = _u.RegisterClipboardFormatW(fmt)
    _open()
    try:
        h = _u.GetClipboardData(f)
        if not h:
            return None
        p = _k.GlobalLock(h)
        try:
            return ctypes.string_at(p, _k.GlobalSize(h))
        finally:
            _k.GlobalUnlock(h)
    finally:
        _u.CloseClipboard()


def set_text(text: str) -> None:
    """Put text on the clipboard, as a program that copies text does (it replaces what was there)."""
    _mine()
    data = (text + "\0").encode("utf-16-le")
    _open()
    try:
        _u.EmptyClipboard()
        h = _k.GlobalAlloc(_GMEM_MOVEABLE, len(data))
        p = _k.GlobalLock(h)
        ctypes.memmove(p, data, len(data))
        _k.GlobalUnlock(h)
        if not _u.SetClipboardData(CF_UNICODETEXT, h):
            _k.GlobalFree(h)
            raise OSError(ctypes.get_last_error(), "SetClipboardData")
    finally:
        _u.CloseClipboard()


def hold(seconds: float) -> threading.Thread:
    """Keep the clipboard open for a while, as a clipboard manager or Remote Desktop does when it reads a copy: nobody
    else can open it meanwhile. Returns the thread that holds it, once it has it."""
    _mine()
    got = threading.Event()

    def run():
        _u.SetThreadDesktop(_desk)  # a new thread is on the desktop the process was started on: the person's
        _open()
        got.set()
        try:
            time.sleep(seconds)
        finally:
            _u.CloseClipboard()

    t = threading.Thread(target=run, daemon=True)
    t.start()
    if not got.wait(5):
        raise OSError("the clipboard couldn't be held")
    return t
