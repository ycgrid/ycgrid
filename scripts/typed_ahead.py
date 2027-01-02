# SPDX-License-Identifier: Apache-2.0
r"""Keys and clicks as Windows sends them, ahead of a window or an engine that is busy.

    <YCGrid>\runtime\python\python.exe -E -s scripts\typed_ahead.py [--only window,engine,pointer] [--seeds 1-12] [--exe path]

A script's steps (ui.input) take a frame each and wait until the engine has taken what the last one did, so nothing a
tool does that way types ahead. A person does: keys typed while the window works wait in Windows' queue and are read
several to a frame when it comes back, as what a barcode scanner, a macro keyboard or a text expander sends is; and
keys typed while a sort runs arrive before it ends. Here the window's own messages are posted to a hidden YCGrid, and
what they leave is compared with what the same keys leave when each waits for the one before.

  window   lists typed with Tab, Enter and the arrows (digits and letters as a keyboard sends them, Chinese as an IME
           commits it, without keys), all waiting when a window that was busy for half a second comes back; and a key
           that opens a dialog with what is typed into it (F5, a cell, Enter, a value)
  engine   a command that takes the engine a while on a long list (a sort, a fill, a paste, an undo), then keys at once:
           F2 and what is typed into it, values, Delete
  pointer  a press where the pointer has just arrived, a drag let go at once, a click then keys, a click on a pane's
           ribbon button then keys, all waiting for a busy window (a hidden window is told that the pointer left after
           each move it reads, so a click is posted whole before the window reads any of it)

Exit code 1 when a sheet differs.
"""
from __future__ import annotations

import argparse
import ctypes
import ctypes.wintypes as w
import os
import random
import sys
import threading
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
ap.add_argument("--only", default="window,engine,pointer")
ap.add_argument("--seeds", default="1-12", help="the random lists of the window part")
ap.add_argument("--rows", type=int, default=300000, help="the list the engine part's commands work on")
a = ap.parse_args()
sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
import yc  # noqa: E402
from yc import excel, ui  # noqa: E402

u32 = ctypes.WinDLL("user32", use_last_error=True)
u32.PostMessageW.argtypes = [w.HWND, w.UINT, w.WPARAM, w.LPARAM]
u32.SetThreadDpiAwarenessContext.restype = ctypes.c_void_p
u32.SetThreadDpiAwarenessContext.argtypes = [ctypes.c_void_p]
# (the points of a posted mouse message are the window's own pixels only from a thread that counts as YCGrid does)
u32.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
WM_KEYDOWN, WM_KEYUP, WM_CHAR, WM_MOUSEMOVE, WM_LBUTTONDOWN, WM_LBUTTONUP = 0x100, 0x101, 0x102, 0x200, 0x201, 0x202
KEYS = {"Enter": 0x0D, "Tab": 0x09, "Escape": 0x1B, "Backspace": 0x08, "Delete": 0x2E, "Down": 0x28, "Up": 0x26, "Left": 0x25,
        "Right": 0x27, "F2": 0x71, "F5": 0x74, "Home": 0x24}
EXTENDED = {0x2E, 0x28, 0x26, 0x25, 0x27, 0x24}
bad: list = []


def window_of(pid: int) -> int:
    found = []

    @ctypes.WINFUNCTYPE(w.BOOL, w.HWND, w.LPARAM)
    def each(hwnd, _):
        p = w.DWORD()
        u32.GetWindowThreadProcessId(hwnd, ctypes.byref(p))
        cls = ctypes.create_unicode_buffer(64)
        u32.GetClassNameW(hwnd, cls, 64)
        if p.value == pid and cls.value == "YCGrid.MainWindow":
            found.append(hwnd)
        return True

    u32.EnumWindows(each, 0)
    if not found:
        raise RuntimeError("the window wasn't found")
    return found[0]


class Window:
    """A hidden YCGrid and the messages posted to it."""

    def __init__(self):
        self.p = yc.launch(hidden=True, exe=a.exe, lang="en", timeout=90)
        self.conn = yc._conn.current()
        self.hwnd = window_of(self.p.pid)
        self.ws = excel.ActiveSheet
        self.points: dict = {}

    def close(self):
        self.p.terminate()
        try:
            self.p.wait(10)
        except Exception:  # noqa: BLE001
            pass

    def inp(self, script):
        return self.conn.request("ui.input", {"script": script, "timeout_ms": 120000}, timeout=180)

    def settle(self):
        """The engine has taken everything and the window shows it (a script's step waits for both)."""
        for _ in range(2):
            self.inp("w:3")
        time.sleep(0.15)
        self.inp("w:3")

    def key(self, token, with_char=False, text_only=False):
        """A key as a keyboard sends it. Windows adds the character of a key that types one when it reads the key's
        message, which is after every message posted by then, not after the key as a keyboard's is. So: keys posted one
        at a time, each read before the next, are right as they are; for keys that all wait together, with_char posts
        the character where a keyboard's comes, and what Windows adds is an entry left open at the end, which the
        caller's Escape ends; where neither is sure (keys that may or may not be read at once), text_only posts the
        character alone, as an IME's result comes."""
        if token in KEYS:
            vk, ch = KEYS[token], None
        elif token.isascii() and token.isalnum() and not text_only:
            vk, ch = ord(token.upper()), token
        else:                                  # text that comes without keys: an IME's result
            units = token.encode("utf-16-le")
            for i in range(0, len(units), 2):
                u32.PostMessageW(self.hwnd, WM_CHAR, units[i] | (units[i + 1] << 8), 1)
            return
        bits = 1 | (0x01000000 if vk in EXTENDED else 0)
        u32.PostMessageW(self.hwnd, WM_KEYDOWN, vk, bits)
        if with_char and ch:
            u32.PostMessageW(self.hwnd, WM_CHAR, ord(ch), bits)
        u32.PostMessageW(self.hwnd, WM_KEYUP, vk, bits | 0xC0000000)

    def know(self, *addresses):
        """Where the cells are, asked before the window is busy (it answers nothing while it is)."""
        for address in addresses:
            r = ui.cell_rect(address)
            self.points[address] = (int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2))

    def mouse(self, message, address, down=False):
        x, y = self.points[address]
        u32.PostMessageW(self.hwnd, message, 1 if down else 0, (y << 16) | (x & 0xFFFF))

    def click(self, address):
        self.mouse(WM_MOUSEMOVE, address)
        self.mouse(WM_LBUTTONDOWN, address, True)
        self.mouse(WM_LBUTTONUP, address)

    def busy(self, ms, send):
        """send() posts its messages while the window sleeps: they all wait when it comes back."""
        t = threading.Thread(target=lambda: self.inp(f"s:{ms}|w:2"))
        t.start()
        time.sleep(0.15)
        send()
        t.join(60)
        time.sleep(0.8)
        self.settle()

    def sheet(self, cells="A1:H30"):
        self.settle()
        st = ui.state()
        return self.ws.Range(cells).Formula, st.get("active_cell"), st.get("edit")


def report(name, fast, slow, cells_at="A1"):
    (f, fa, fe), (s, sa, se) = fast, slow
    diffs = [(r, c) for r in range(len(s)) for c in range(len(s[0])) if f[r][c] != s[r][c]]
    ok = not diffs and fa == sa and bool(fe) == bool(se)
    print(("ok   " if ok else "FAIL ") + name)
    if not ok:
        bad.append(name)
        for r, c in diffs[:6]:
            print(f"       {chr(65 + c)}{r + 1}: ahead {f[r][c]!r}, one at a time {s[r][c]!r}")
        if fa != sa or bool(fe) != bool(se):
            print(f"       active cell: ahead {fa}, one at a time {sa}; entry open: ahead {fe}, one at a time {se}")
    return ok


def typed_list(rng: random.Random) -> list:
    """A list a person types: rows of entries with Tab between and Enter after, now and then an arrow, F2 or Escape."""
    words = ["\u53f0\u7a4d\u96fb", "\u806f\u767c\u79d1", "\u9d3b\u6d77", "\U0001f4c8"]
    out = []
    for _ in range(rng.randint(2, 4)):
        n = rng.randint(1, 4)
        for i in range(n):
            kind = rng.random()
            if kind < 0.55:
                out += list(str(rng.randint(1, 9999)))
            elif kind < 0.75:
                out += list(rng.choice(["ab", "qty", "x", "buy", "z9"]))
            elif kind < 0.93:
                out.append(rng.choice(words))
            else:
                out += [str(rng.randint(1, 9)), "Backspace", str(rng.randint(1, 9))]
            out.append("Tab" if i + 1 < n else rng.choice(["Enter", "Enter", "Enter", "Down"]))
        if rng.random() < 0.25:
            out += rng.choice([["Up", "F2", "7", "Enter"], ["x", "Escape"], ["Right", "5", "Enter"], ["Delete", "Down"]])
    return out


def part_window(lo, hi):
    win = Window()
    try:
        fixed = {"Go To": ["F5", "C", "7", "Enter", "4", "2", "Enter", "8", "Tab", "9", "Enter"]}
        for seed in list(fixed) + list(range(lo, hi + 1)):
            keys = fixed[seed] if seed in fixed else typed_list(random.Random(seed))
            res = []
            for ahead in (True, False):
                win.inp("k:Escape|w:2")
                win.ws.Cells.Clear()
                win.inp("g:B2|w:3")
                if ahead:
                    win.busy(500, lambda: [win.key(k, with_char=True) for k in keys])
                    win.inp("k:Escape|w:3")     # (the entry of the characters Windows added)
                else:
                    for k in keys:
                        win.key(k)
                        time.sleep(0.03)
                        win.settle()
                res.append(win.sheet())
            if not report(f"window seed {seed}: " + " ".join(keys), res[0], res[1]):
                print("       (the same seed types it again)")
    finally:
        win.close()


def part_engine():
    win = Window()
    n = a.rows

    def build():
        win.inp("k:Escape|w:2")
        win.ws.Cells.Clear()
        win.ws.Range("A1:C1").Value = [["Key", "Row", "Note"]]
        win.ws.Range(f"A2:A{n + 1}").Formula = "=MOD(ROW()*7919,100003)"
        win.ws.Range(f"A2:A{n + 1}").Value = win.ws.Range(f"A2:A{n + 1}").Value
        win.ws.Range(f"B2:B{n + 1}").Formula = "=ROW()"
        win.ws.Range(f"B2:B{n + 1}").Value = win.ws.Range(f"B2:B{n + 1}").Value
        win.ws.Range("C2:C6").Value = [["a"], ["b"], ["c"], ["d"], ["e"]]
        win.ws.Range("E2").Value = 5
        win.settle()

    # (what is typed after it, where it starts, the commands: the keys follow the last one at once)
    cases = [
        (["7", "Enter"], "A5", ["SortAscending"]),
        (["1", "Enter", "2", "Enter", "3", "Enter"], "A5", ["SortAscending"]),
        (["F2", "9", "Enter"], "A5", ["SortAscending"]),
        (["Down", "F2", "9", "Enter"], "A5", ["SortDescending"]),
        (["Down", "Down", "8", "Tab", "9", "Enter"], "A5", ["SortDescending"]),
        (["Delete", "Down", "4", "Enter"], "A5", ["SortAscending"]),
        (["x", "Escape", "Right", "4", "Enter"], "A5", ["SortAscending"]),
        (["F2", "9", "Enter"], f"E2:E{n}", ["FillDown"]),
        (["Down", "6", "Enter"], f"E2:E{n}", ["FillDown"]),
        (["7", "Enter"], "A5", ["SortAscending", "Undo"]),
        (["F2", "9", "Enter"], "A5", ["SortAscending", "Undo"]),
        (["Down", "6", "Tab", "5", "Enter"], "A5", ["SortDescending", "Undo"]),
        (["7", "Enter"], "A5", ["InsertRows"]),
        (["F2", "9", "Enter"], "A5", ["DeleteRows"]),
        (["7", "Enter", "8", "Enter"], f"B2:B{n}", ["ClearContents"]),
        (["7", "Enter", "8", "Enter"], f"E2:E{n}", ["FillDown", "Select:A5", "Undo"]),  # (Undo selects what it put back)
        (["F2", "9", "Enter"], "D2", [f"Copy:A2:A{n}", "Paste"]),
        (["Down", "Delete", "Down", "5", "Enter"], "D2", [f"Copy:A2:A{n}", "Paste"]),
    ]
    try:
        for keys, start, commands in cases:
            res = []
            for ahead in (True, False):
                build()
                win.inp(f"g:{start}|w:3")
                for i, c in enumerate(commands):
                    if c.startswith("Copy:"):
                        win.ws.Range(c[5:]).Copy()
                        win.inp(f"g:{start}|w:3")
                        continue
                    if c.startswith("Select:"):
                        win.inp(f"g:{c[7:]}|w:3")
                        continue
                    win.conn.request("ui.command", {"id": c}, timeout=180)
                    if i + 1 < len(commands) or not ahead:
                        win.settle()
                if ahead:
                    time.sleep(0.03)
                for k in keys:
                    win.key(k, text_only=True)
                    time.sleep(0.04)
                    if not ahead:
                        win.settle()
                time.sleep(0.3)
                res.append(win.sheet("A1:F12"))
                win.inp("k:Escape|w:2")
            report(f"engine {' + '.join(c.split(':')[0] for c in commands)} on {start}, then " + " ".join(keys), res[0], res[1])
    finally:
        win.close()


def part_pointer():
    win = Window()
    try:
        def one(name, send, busy_ms, want, before=None):
            win.inp("k:Escape|w:2")
            win.ws.Cells.Clear()
            win.inp("g:A1|w:3")
            win.know("B2", "B3", "C3", "C4", "D4", "D5", "E5", "B8")
            if before:
                before()
            win.busy(busy_ms, send)
            got = want[0]()
            ok = got == want[1]
            print(("ok   " if ok else "FAIL ") + "pointer " + name + ("" if ok else f": {got!r}, not {want[1]!r}"))
            if not ok:
                bad.append("pointer " + name)
            win.inp("k:Escape|w:2")

        def drag():
            win.mouse(WM_MOUSEMOVE, "B2")
            win.mouse(WM_LBUTTONDOWN, "B2", True)
            for cell in ("B3", "C3", "C4", "D5"):
                win.mouse(WM_MOUSEMOVE, cell, True)
            win.mouse(WM_LBUTTONUP, "D5")

        def click_and_type():
            win.click("D4")
            win.key("x", text_only=True)
            win.key("Enter")

        def list_by_mouse_and_keys():
            win.click("E5")
            for k in ["\u53f0\u7a4d\u96fb", "Tab", "\u806f\u767c\u79d1", "Enter"]:
                win.key(k)
            win.click("B8")
            for k in ["\u9d3b\u6d77", "Enter"]:
                win.key(k)

        def text_then_click():
            win.key("\u53f0\u7a4d\u96fb")
            win.click("C3")

        def watch_button():
            """Where the Watch Window's button is, its pane closed (the button shows and hides it)."""
            if ui.pane("watch"):
                ui.pane("watch", False)
            tx, ty = ui.state()["ribbon"]["tabs"]["Formulas"]
            time.sleep(0.7)  # (not the second click of a double-click on the tab: that collapses the ribbon)
            win.inp(f"m:{int(tx)},{int(ty)}|w:2|c:{int(tx)},{int(ty)}|w:6")
            r = next(i for i in ui.ribbon_items() if i["where"] == "ribbon" and i.get("cmd") == "WatchWindow")["rect"]
            win.points["Watch Window"] = (int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2))
            win.inp("g:A1|w:3")

        def pane_button_and_type():
            win.click("Watch Window")
            win.key("7", text_only=True)
            win.key("Enter")

        active = lambda: excel.ActiveCell.Address.replace("$", "")  # noqa: E731
        cells = lambda rng: (lambda: win.ws.Range(rng).Value)  # noqa: E731
        for ms in (300, 700):
            when = f"ahead of a window busy for {ms} ms"
            one(f"a press where the pointer has just arrived, {when}", lambda: win.click("C3"), ms, (active, "C3"))
            one(f"a drag let go where the pointer has just arrived, {when}", drag, ms,
                (lambda: excel.Selection.Address.replace("$", ""), "B2:D5"))
            one(f"a click, then x and Enter, {when}", click_and_type, ms,
                (lambda: (win.ws.Range("D4").Value, win.ws.Range("A1").Value, active()), ("x", None, "D5")))
            one(f"text, then a click elsewhere, {when}", text_then_click, ms,
                (lambda: (win.ws.Range("A1").Value, active(), ui.state().get("edit")), ("\u53f0\u7a4d\u96fb", "C3", None)))
            one(f"a list entered with clicks and keys, {when}", list_by_mouse_and_keys, ms,
                (cells("E5:F5"), [["\u53f0\u7a4d\u96fb", "\u806f\u767c\u79d1"]]))
            one(f"a click on a pane's ribbon button, then 7 and Enter, {when}", pane_button_and_type, ms,
                (lambda: (ui.pane("watch"), win.ws.Range("A1").Value, active()), (True, 7, "A2")), before=watch_button)
    finally:
        win.close()


def main():
    # (a check's log is written in the console's code page: the emoji of a typed list ended the run there)
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parts = [p.strip() for p in a.only.split(",") if p.strip()]
    lo, hi = (int(x) for x in a.seeds.split("-")) if "-" in a.seeds else (int(a.seeds), int(a.seeds))
    t0 = time.time()
    if "window" in parts:
        part_window(lo, hi)
    if "engine" in parts:
        part_engine()
    if "pointer" in parts:
        part_pointer()
    print(f"typed_ahead: {len(bad)} differ ({time.time() - t0:.0f} s)")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
