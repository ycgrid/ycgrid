# SPDX-License-Identifier: Apache-2.0
"""Python interface of YCGrid.

In code loaded by YCGrid (main.py, sheets\\, modules\\) use it directly:

    from yc.excel import *

Standalone scripts (data feeds, Jupyter, tests) connect first:

    import yc
    yc.connect()
"""
from __future__ import annotations

import os
import subprocess as _subprocess
import sys

from ._conn import Connection, YcConnectionError, YcError, find_instances, set_current
from .types import XlError

__version__ = "0.18.3"
__all__ = ["connect", "disconnect", "launch", "find_exe", "XlError", "YcError", "YcConnectionError", "__version__"]


def _pid_alive(pid: int) -> bool:
    try:
        import ctypes

        k32 = ctypes.windll.kernel32
        h = k32.OpenProcess(0x1000, False, int(pid))  # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return False
        code = ctypes.c_ulong()
        ok = k32.GetExitCodeProcess(h, ctypes.byref(code))
        k32.CloseHandle(h)
        return bool(ok) and code.value == 259  # STILL_ACTIVE
    except Exception:  # noqa: BLE001
        return True


def connect(target=None, timeout: float = 5.0):
    """Connect to a running YCGrid. target: None (the instance of this folder or the only instance), a pid (int) or a program folder path."""
    import time

    if target is None and os.environ.get("YCGRID_PID", "").isdigit():
        target = int(os.environ["YCGRID_PID"])  # a data feed started by YCGrid connects to that YCGrid
    deadline = time.monotonic() + timeout

    def candidates():
        alive = [i for i in find_instances() if i.get("pipe") and _pid_alive(i.get("pid", 0))]
        if not alive:
            raise YcConnectionError("No running YCGrid was found")
        if isinstance(target, int):
            cands = [i for i in alive if i.get("pid") == target]
        elif isinstance(target, str):
            t = os.path.normcase(os.path.abspath(target))
            cands = [i for i in alive if os.path.normcase(os.path.abspath(i.get("app_dir") or "")) == t]
        else:
            here = os.path.normcase(os.path.abspath(os.getcwd()))
            cands = [i for i in alive if os.path.normcase(os.path.abspath(i.get("app_dir") or "")) == here]
            if not cands:
                if len(alive) > 1:
                    raise YcConnectionError("Several YCGrid instances are running; choose one by pid or program folder: yc.connect(target=...)")
                cands = alive
        if not cands:
            raise YcConnectionError("No matching YCGrid instance")
        return cands

    # an instance rewrites its file when it opens a workbook: a listing that misses it is tried again until timeout
    while True:
        try:
            cands = candidates()
            break
        except YcConnectionError:
            if not isinstance(target, int) or time.monotonic() > deadline:
                raise
            time.sleep(0.05)
    last = None
    while True:
        for inst in cands:
            try:
                conn = Connection.open_controller(inst["pipe"])
            except OSError as e:  # pipe busy (another script is connecting): retry shortly
                last = e
                continue
            hello = conn.request("hello", {"role": "controller", "pid": os.getpid()})
            from . import _conn

            if isinstance(hello, dict) and hello.get("hidden"):  # nobody can answer a dialog there: a lost reply fails fast
                conn.default_timeout = _conn.HIDDEN_REQUEST_TIMEOUT
                conn.hidden = True
            old = _conn._current
            set_current(conn)
            # the previous current connection, when nothing else holds it any more (yc.launch's own, a reconnect),
            # is closed: an open pipe nobody uses keeps a server thread of that YCGrid waiting. One the script still
            # holds (a second connection to watch the screen, one per instance) stays open; the host's never closes.
            if (old is not None and old is not conn and getattr(old, "_duplex", False) and not old.closed
                    and sys.getrefcount(old) <= 2):  # only `old` here and getrefcount's own argument
                old.close()
            from . import excel  # noqa: F401 (registers the extension types)

            return conn
        if time.monotonic() > deadline:
            raise YcConnectionError(f"Couldn't connect to YCGrid: {last}")
        time.sleep(0.05)


def disconnect():
    from . import _conn

    if _conn._current is not None:
        _conn._current.close()
    set_current(None)


def find_exe() -> str:
    """ycgrid.exe: $YCGRID_EXE, the wheel's copy (yc/_bin), or the YCGrid folder this package was installed with."""
    here = os.path.dirname(os.path.abspath(__file__))
    for p in (os.environ.get("YCGRID_EXE", ""), os.path.join(here, "_bin", "ycgrid.exe"), os.path.join(here, "..", "..", "ycgrid.exe")):
        if p and os.path.isfile(p):
            return os.path.abspath(p)
    raise YcConnectionError("ycgrid.exe wasn't found: set YCGRID_EXE to its path")


class _Process(_subprocess.Popen):
    """The YCGrid a launch started: terminate() ends it and waits until it has (up to a minute), so a caller's
    wait(10) after it doesn't time out on a machine busy with other work (TerminateProcess returns at once, and a
    process with a large workbook took over 10 s to be gone beside four random rounds)."""

    def terminate(self):
        super().terminate()
        try:
            super().wait(60)
        except Exception:  # noqa: BLE001
            pass


def _own_desktop():
    """"station\\desktop" when this process works on a window station of its own (not WinSta0, a person's), else None."""
    try:
        import ctypes
        import ctypes.wintypes as w

        u = ctypes.WinDLL("user32")
        u.GetProcessWindowStation.restype = ctypes.c_void_p
        u.GetThreadDesktop.restype = ctypes.c_void_p
        u.GetUserObjectInformationW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p, w.DWORD, ctypes.POINTER(w.DWORD)]

        def name(h):
            buf = ctypes.create_unicode_buffer(256)
            n = w.DWORD(0)
            return buf.value if u.GetUserObjectInformationW(h, 2, buf, 512, ctypes.byref(n)) else ""

        station = name(u.GetProcessWindowStation())
        desktop = name(u.GetThreadDesktop(ctypes.WinDLL("kernel32").GetCurrentThreadId()))
        return f"{station}\\{desktop}" if station and desktop and station.lower() != "winsta0" else None
    except Exception:  # noqa: BLE001
        return None


class _DeskProcess:
    """A YCGrid started on the window station and desktop its launcher works on, with what callers use of a Popen. Windows
    starts a program on the desktop its parent was started on, which for a script that moved to a station of its own (a
    test of the clipboard: that station's isn't the person's) is still the person's desk."""

    def __init__(self, args, env, desktop):
        import ctypes
        import ctypes.wintypes as w

        class StartupInfo(ctypes.Structure):
            _fields_ = [("cb", w.DWORD), ("lpReserved", w.LPWSTR), ("lpDesktop", w.LPWSTR), ("lpTitle", w.LPWSTR), ("dwX", w.DWORD), ("dwY", w.DWORD),
                        ("dwXSize", w.DWORD), ("dwYSize", w.DWORD), ("dwXCountChars", w.DWORD), ("dwYCountChars", w.DWORD), ("dwFillAttribute", w.DWORD),
                        ("dwFlags", w.DWORD), ("wShowWindow", w.WORD), ("cbReserved2", w.WORD), ("lpReserved2", ctypes.c_void_p),
                        ("hStdInput", w.HANDLE), ("hStdOutput", w.HANDLE), ("hStdError", w.HANDLE)]

        class ProcessInformation(ctypes.Structure):
            _fields_ = [("hProcess", w.HANDLE), ("hThread", w.HANDLE), ("dwProcessId", w.DWORD), ("dwThreadId", w.DWORD)]

        self._k = ctypes.WinDLL("kernel32", use_last_error=True)
        self._k.CreateProcessW.argtypes = [w.LPCWSTR, w.LPWSTR, ctypes.c_void_p, ctypes.c_void_p, w.BOOL, w.DWORD, ctypes.c_void_p, w.LPCWSTR,
                                           ctypes.c_void_p, ctypes.c_void_p]
        self._k.WaitForSingleObject.argtypes = [w.HANDLE, w.DWORD]
        self._k.GetExitCodeProcess.argtypes = [w.HANDLE, ctypes.POINTER(w.DWORD)]
        self._k.TerminateProcess.argtypes = [w.HANDLE, w.UINT]
        self._k.CloseHandle.argtypes = [w.HANDLE]
        si = StartupInfo()
        si.cb = ctypes.sizeof(si)
        si.lpDesktop = desktop
        pi = ProcessInformation()
        block = ctypes.create_unicode_buffer("".join(f"{k}={v}\0" for k, v in sorted(env.items(), key=lambda kv: kv[0].upper())) + "\0")
        line = ctypes.create_unicode_buffer(_subprocess.list2cmdline(args))
        if not self._k.CreateProcessW(args[0], line, None, None, False, 0x00000400, block, None, ctypes.byref(si), ctypes.byref(pi)):  # CREATE_UNICODE_ENVIRONMENT
            raise OSError(ctypes.get_last_error(), f"YCGrid couldn't be started: {args[0]}")
        self._k.CloseHandle(pi.hThread)
        self._h = pi.hProcess
        self.pid = int(pi.dwProcessId)
        self.args = args
        self.returncode = None

    def poll(self):
        if self.returncode is None and self._k.WaitForSingleObject(self._h, 0) == 0:
            import ctypes
            import ctypes.wintypes as w

            code = w.DWORD(0)
            self._k.GetExitCodeProcess(self._h, ctypes.byref(code))
            self.returncode = int(code.value)
        return self.returncode

    def wait(self, timeout=None):
        if self.returncode is None:
            ms = 0xFFFFFFFF if timeout is None else max(0, int(timeout * 1000))
            if self._k.WaitForSingleObject(self._h, ms) != 0:
                raise _subprocess.TimeoutExpired(self.args, timeout)
        return self.poll()

    def kill(self):
        if self.poll() is None:
            self._k.TerminateProcess(self._h, 1)

    def terminate(self):
        self.kill()
        try:
            self.wait(60)
        except Exception:  # noqa: BLE001
            pass

    def __del__(self):
        try:
            self._k.CloseHandle(self._h)
        except Exception:  # noqa: BLE001
            pass


def launch(file: str = None, hidden: bool = False, exe: str = None, lang: str = None, timeout: float = 30.0, size=None,
           automation_security: int = 1):
    """Start a YCGrid and connect to it; returns its subprocess.Popen (terminate() closes it).

    hidden=True runs it without a window (CI, agents): drive it over YCP, check it with yc.ui.state() and
    yc.ui.screenshot(); it keeps no AutoRecover copies, and it ends when the process that launched it ends (nobody could
    see or close it otherwise). size=(width, height) in pixels. Started by a process that works on a window station of
    its own, a hidden YCGrid runs there too and uses that station's clipboard (Windows'), not one of its own.

    automation_security is its Application.AutomationSecurity, which the workbook given here (and those its scripts
    open) follows, as in Excel: msoAutomationSecurityLow (1, the default: the workbook's Python code runs),
    msoAutomationSecurityByUI (2: the Trust Center decides, as when a person opens it: untrusted code stays disabled
    and the Message Bar shows, also in a hidden YCGrid) or msoAutomationSecurityForceDisable (3)."""
    import subprocess
    import time

    from . import _conn

    args = [exe or find_exe(), "--new-window"]  # a process of its own, even when another YCGrid is running
    if file:
        args.append(os.path.abspath(file))
    if hidden:
        args += ["--hidden", "--parent-pid", str(os.getpid())]
    if lang:
        args += ["--lang", lang]
    args += ["--automation-security", str(int(automation_security))]
    if size:
        args += ["--width", str(int(size[0])), "--height", str(int(size[1]))]
    env = dict(os.environ)
    if os.path.normcase(os.path.dirname(os.path.abspath(args[0]))) == os.path.normcase(os.path.join(os.path.dirname(os.path.abspath(__file__)), "_bin")):
        env.setdefault("YCGRID_PYTHON", sys.executable)  # installed with pip: the host runs on this Python
    desk = _own_desktop() if hidden else None
    proc = _DeskProcess(args, env, desk) if desk else _Process(args, env=env)
    deadline = time.monotonic() + timeout
    while True:
        # started for a file: ready once the file is read (or failed to open), so the caller finds the workbook
        # (another YCGrid's CompareSideBySideWith / Workbooks(name) look for it by its file name)
        mine = [i for i in find_instances() if i.get("pid") == proc.pid and i.get("pipe") and not (file and i.get("opening"))]
        if mine and file and mine[0].get("open_failed"):
            # the file couldn't be read: its error, never its blank Book1 (a script would work on the wrong workbook),
            # as Workbooks.Open raises (Excel's error 1004)
            from .errors import ApplicationDefinedError

            proc.terminate()
            raise ApplicationDefinedError(mine[0].get("open_error") or f"The workbook couldn't be opened: {file}")
        if mine:
            try:
                conn = connect(proc.pid)
            except BaseException:
                proc.terminate()  # never leave a YCGrid nobody holds (a hidden one would run until logoff)
                raise
            if hidden and conn is not None:  # (connect sets it too, from the instance's own answer)
                conn.default_timeout = _conn.HIDDEN_REQUEST_TIMEOUT
            return proc
        if proc.poll() is not None:
            raise YcConnectionError(f"YCGrid exited with code {proc.returncode}")
        if time.monotonic() > deadline:
            proc.terminate()
            raise YcConnectionError("YCGrid didn't start in time")
        time.sleep(0.1)
