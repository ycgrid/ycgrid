# SPDX-License-Identifier: Apache-2.0
"""A drive letter that only this process and the programs it names see: a local folder, then a network path nobody
answers at ("the network drive went away while the workbook was open").

Windows looks a drive letter up in the process's own DOS device map first. This makes a map (an object directory
nobody else holds) with one letter in it and gives it to the YCGrid it starts: a process doesn't pass it on to those
it starts, so the Python host YCGrid starts is given it too (start() watches for them).
Nothing of the person's session changes: Explorer and every other program never see the letter.

A file on a network path nobody answers at costs the first question about it some twenty seconds (Windows tries to
reach the server), then fails at once for a while, then costs twenty seconds again. On a machine without a network the
questions fail at once: what these tests check then holds without proving anything.
"""
from __future__ import annotations

import ctypes
import ctypes.wintypes as w
import os
import subprocess
import threading
import time

_nt = ctypes.WinDLL("ntdll")
_k32 = ctypes.WinDLL("kernel32", use_last_error=True)
_k32.OpenProcess.restype = ctypes.c_void_p
_k32.CloseHandle.argtypes = [ctypes.c_void_p]
_k32.CreateToolhelp32Snapshot.restype = ctypes.c_void_p


class _Text(ctypes.Structure):
    _fields_ = [("Length", w.USHORT), ("MaximumLength", w.USHORT), ("Buffer", ctypes.c_wchar_p)]


class _Attributes(ctypes.Structure):
    _fields_ = [("Length", w.ULONG), ("RootDirectory", ctypes.c_void_p), ("ObjectName", ctypes.POINTER(_Text)), ("Attributes", w.ULONG),
                ("SecurityDescriptor", ctypes.c_void_p), ("SecurityQualityOfService", ctypes.c_void_p)]


class _Process(ctypes.Structure):
    _fields_ = [("dwSize", w.DWORD), ("cntUsage", w.DWORD), ("th32ProcessID", w.DWORD), ("th32DefaultHeapID", ctypes.c_void_p),
                ("th32ModuleID", w.DWORD), ("cntThreads", w.DWORD), ("th32ParentProcessID", w.DWORD), ("pcPriClassBase", w.LONG),
                ("dwFlags", w.DWORD), ("szExeFile", ctypes.c_wchar * 260)]


def _text(s: str) -> _Text:
    return _Text(len(s) * 2, len(s) * 2 + 2, s)


def children(pid: int) -> list:
    """The processes `pid` started (and those they started)."""
    snap = ctypes.c_void_p(_k32.CreateToolhelp32Snapshot(0x2, 0))   # TH32CS_SNAPPROCESS
    e = _Process()
    e.dwSize = ctypes.sizeof(_Process)
    parent = {}
    more = _k32.Process32FirstW(snap, ctypes.byref(e))
    while more:
        parent[e.th32ProcessID] = e.th32ParentProcessID
        more = _k32.Process32NextW(snap, ctypes.byref(e))
    _k32.CloseHandle(snap)
    out, found = [], {pid}
    grew = True
    while grew:
        grew = False
        for child, par in parent.items():
            if par in found and child not in found:
                found.add(child)
                out.append(child)
                grew = True
    return out


class PrivateDrive:
    def __init__(self, letter: str = "Y"):
        self.name = letter.upper() + ":"
        self.root = self.name + "\\"
        self.dir = ctypes.c_void_p()
        self.link = None
        self._given: set = set()
        self._stop = False
        oa = _Attributes(ctypes.sizeof(_Attributes), None, None, 0, None, None)
        st = _nt.NtCreateDirectoryObject(ctypes.byref(self.dir), 0xF000F, ctypes.byref(oa))
        if st:
            raise OSError("NtCreateDirectoryObject 0x%08X" % (st & 0xFFFFFFFF))

    def give(self, pid: int) -> None:
        """A process this one started sees the letter from now on. (Not this process itself: it would lose the drives of
        the person's session, and it reaches the folder by its own path.)"""
        proc = ctypes.c_void_p(_k32.OpenProcess(0x1FFFFF, False, pid))
        if not proc.value:
            raise OSError("OpenProcess %d" % pid)
        h = ctypes.c_void_p(self.dir.value)
        st = _nt.NtSetInformationProcess(proc, 23, ctypes.byref(h), ctypes.sizeof(h))   # ProcessDeviceMap
        _k32.CloseHandle(proc)
        if st:
            raise OSError("NtSetInformationProcess 0x%08X" % (st & 0xFFFFFFFF))

    def _point(self, nt_target: str) -> None:
        if self.link:
            _k32.CloseHandle(self.link)   # the name goes with its last handle
            self.link = None
        name, target = _text(self.name), _text(nt_target)
        oa = _Attributes(ctypes.sizeof(_Attributes), self.dir, ctypes.pointer(name), 0x40, None, None)   # OBJ_CASE_INSENSITIVE
        link = ctypes.c_void_p()
        st = _nt.NtCreateSymbolicLinkObject(ctypes.byref(link), 0xF0001, ctypes.byref(oa), ctypes.byref(target))
        if st:
            raise OSError("NtCreateSymbolicLinkObject 0x%08X" % (st & 0xFFFFFFFF))
        self.link = link

    def alive(self, folder: str) -> None:
        """The letter is this local folder."""
        self._point("\\GLOBAL??\\" + os.path.abspath(folder))

    def unplugged(self) -> None:
        """The letter is a device that isn't there (a memory stick pulled out, a share unmounted): every question about a
        file on it is answered at once, with "the path isn't there", and nothing can be made on it."""
        self._point("\\Device\\YcNoSuchDevice\\gone")

    def dead(self, address: str) -> None:
        """The letter is a share at an address nobody answers at (192.0.2.x is kept for documentation: never routed).
        Windows remembers for some seconds that an address didn't answer, so every test takes one of its own."""
        self._point("\\Device\\Mup\\%s\\share" % address)

    def start(self, args: list) -> subprocess.Popen:
        """Start a program that sees the letter from its first instruction, and whose children are given it as they start."""
        proc = subprocess.Popen(args, creationflags=0x4)   # CREATE_SUSPENDED
        self.give(proc.pid)

        def give_to_children():
            while not self._stop and proc.poll() is None:
                for child in children(proc.pid):
                    if child not in self._given:
                        self._given.add(child)
                        try:
                            self.give(child)
                        except OSError:
                            pass
                time.sleep(0.002)

        threading.Thread(target=give_to_children, daemon=True).start()
        _nt.NtResumeProcess(ctypes.c_void_p(int(proc._handle)))
        return proc

    def close(self) -> None:
        self._stop = True
        if self.link:
            _k32.CloseHandle(self.link)
            self.link = None
