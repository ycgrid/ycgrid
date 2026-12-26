# SPDX-License-Identifier: Apache-2.0
r"""What Windows does to YCGrid's window during a day, in a window station of the script's own.

    <YCGrid>\runtime\python\python.exe -E -s scripts\window_day.py [--only minimized,sizes,device,floating] [--exe path]

A hidden YCGrid's window is never shown, minimized or resized: on the person's desk it would be. On a window station of
the script's own (scripts\own_station.py) the window is on a desktop nobody sees, and the script does to it what a day
does: it is shown, minimized while a script works with it, restored, maximized, made small, and Windows takes its
display device away (a driver update or reset). After each, YCGrid answers at once and draws what it drew before.

  minimized  a script's requests to a minimized window take what they take to one that shows (each took up to a
             second); an idle minimized window draws next to nothing
  sizes      restored, maximized and made small, the window draws the same again at its first size
  device     the display device is taken away: the window, its pictures and its charts are drawn again
  floating   a dialog that doesn't fit in the window is a window of its own there, as on a person's desk (a hidden
             YCGrid elsewhere draws all in its one window): its controls are where ui.items says, it is dragged by its
             title, it is there again after the display device went and after the main window was minimized

Exits 1 when a check fails.
"""
from __future__ import annotations

import argparse
import ctypes
import ctypes.wintypes as w
import os
import sys
import tempfile
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import own_station  # noqa: E402

_u = ctypes.WinDLL("user32", use_last_error=True)
_u.ShowWindow.argtypes = [w.HWND, ctypes.c_int]
_u.IsIconic.argtypes = [w.HWND]
_u.SetWindowPos.argtypes = [w.HWND, w.HWND, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, w.UINT]
_u.GetWindowRect.argtypes = [w.HWND, ctypes.POINTER(w.RECT)]
SW_SHOW, SW_MINIMIZE, SW_RESTORE, SW_MAXIMIZE = 5, 6, 9, 3


def windows_of(pid: int, cls: str) -> list:
    found = []

    @ctypes.WINFUNCTYPE(w.BOOL, w.HWND, w.LPARAM)
    def each(h, _l):
        p = w.DWORD(0)
        _u.GetWindowThreadProcessId(h, ctypes.byref(p))
        name = ctypes.create_unicode_buffer(128)
        _u.GetClassNameW(h, name, 128)
        if p.value == pid and name.value == cls:
            found.append(h)
        return True

    _u.EnumWindows(each, 0)
    return found


def window_of(pid: int):
    found = windows_of(pid, "YCGrid.MainWindow")
    return found[0] if found else None


def pixels(png: bytes):
    """(width, height, the rows of pixels) of a PNG as ui.screenshot writes it."""
    import struct
    import zlib

    at, data, width, height, size = 8, b"", 0, 0, 4
    while at < len(png):
        n, kind = struct.unpack(">I4s", png[at:at + 8])
        if kind == b"IHDR":
            width, height, _depth, color = struct.unpack(">IIBB", png[at + 8:at + 18])
            size = {2: 3, 6: 4}[color]
        elif kind == b"IDAT":
            data += png[at + 8:at + 8 + n]
        at += 12 + n
    raw, stride, rows, prev, i = zlib.decompress(data), width * size, [], bytearray(width * size), 0
    for _y in range(height):
        f, line = raw[i], bytearray(raw[i + 1:i + 1 + stride])
        i += 1 + stride
        if f:
            for x in range(stride):
                a, b, c = (line[x - size] if x >= size else 0), prev[x], (prev[x - size] if x >= size else 0)
                if f == 4:
                    pa, pb, pc = abs(b - c), abs(a - c), abs(a + b - 2 * c)
                    add = a if pa <= pb and pa <= pc else b if pb <= pc else c
                else:
                    add = a if f == 1 else b if f == 2 else (a + b) // 2
                line[x] = (line[x] + add) & 255
        rows.append(bytes(line))
        prev = line
    return width, height, size, rows


def differing(a: bytes, b: bytes) -> int:
    """How many pixels of two screenshots differ (every one when their sizes do)."""
    if a == b:
        return 0
    wa, ha, sa, ra = pixels(a)
    wb, hb, sb, rb = pixels(b)
    if (wa, ha, sa) != (wb, hb, sb):
        return wa * ha
    return sum(1 for y in range(ha) if ra[y] != rb[y] for x in range(wa) if ra[y][x * sa:x * sa + sa] != rb[y][x * sa:x * sa + sa])


class Run:
    def __init__(self, a):
        self.a = a
        sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
        import yc
        from yc import excel

        self.yc, self.X = yc, excel
        self.bad: list[str] = []
        self.count = 0
        self.folder = tempfile.mkdtemp(prefix="yc_window_")
        self.p = None

    def check(self, what, ok, detail=""):
        self.count += 1
        if not ok:
            self.bad.append(what)
            print(f"  FAIL {what}" + (f": {detail}" if detail != "" else ""), flush=True)
        return bool(ok)

    def start(self):
        self.p = self.yc.launch(hidden=True, exe=self.a.exe, lang="en", size=(1280, 800), timeout=90)
        self.c = self.yc.connect(target=self.p.pid)
        self.h = window_of(self.p.pid)
        if not self.h:
            raise RuntimeError("YCGrid's window isn't on this station's desktop")
        ws = self.X.Worksheets(1)
        ws.Range("A1:D1").Value = [["Code", "Qty", "Price", "Amount"]]
        ws.Range("A2:D9").Formula = [[f"C{i}", i * 100, 10.5 + i, f"=B{i + 1}*C{i + 1}"] for i in range(1, 9)]
        ws.Range("A1:D1").Font.Bold = True
        ws.Range("D2:D9").NumberFormat = "#,##0.00"
        _u.ShowWindow(self.h, SW_SHOW)
        self.keys("g:A1|w:6")

    def stop(self):
        if self.p is not None:
            try:
                self.p.terminate()
                self.p.wait(10)
            except Exception:  # noqa: BLE001
                pass
            self.p = None

    def keys(self, script, seconds=20):
        return self.c.request("ui.input", {"script": script, "timeout_ms": int(seconds * 1000)}, timeout=seconds + 15)

    def shot(self, name) -> bytes:
        path = os.path.join(self.folder, name + ".png")
        self.keys("w:4")
        self.c.request("ui.screenshot", {"path": path, "target": "window", "max_width": 4000}, timeout=30)
        with open(path, "rb") as f:
            return f.read()

    def took(self, fn, n=8) -> float:
        """Milliseconds a call takes, the slowest of n (one slow answer is what a person's script waits for)."""
        worst = 0.0
        for _ in range(n):
            t0 = time.monotonic()
            fn()
            worst = max(worst, time.monotonic() - t0)
        return worst * 1000

    def well(self, what):
        st = self.c.request("ui.state", {})
        errs = self.c.request("errors.list", {}) or []
        self.check(f"{what}: no assertion, nothing in the Error Log", not st.get("imgui_asserts") and not errs, f"{st.get('imgui_asserts')} {errs[:2]}")

    # ---- minimized ----
    def part_minimized(self):
        ck, c, ws = self.check, self.c, self.X.Worksheets(1)
        calls = (("ui.state", lambda: c.request("ui.state", {})), ("Range.Select", lambda: ws.Range("B2").Select()),
                 ("three keys", lambda: self.keys("k:Down|k:Down|k:Down")), ("a screenshot", lambda: self.shot("min")))
        shown = {name: self.took(fn) for name, fn in calls}
        self.keys("g:A1|w:4")
        before = self.shot("before_min")
        _u.ShowWindow(self.h, SW_MINIMIZE)
        time.sleep(0.6)
        ck("the window is minimized", bool(_u.IsIconic(self.h)))
        for name, fn in calls:
            ms = self.took(fn)
            ck(f"minimized, {name} takes what it takes shown", ms < max(250.0, shown[name] * 4), f"{ms:.0f} ms, shown {shown[name]:.0f} ms")
        ws.Range("A1").Select()
        time.sleep(0.5)
        frames = c.request("perf.stats", {})["frames"]
        time.sleep(2.0)
        drew = c.request("perf.stats", {})["frames"] - frames
        ck("an idle minimized window draws next to nothing", drew <= 12, f"{drew} frames in 2 s")
        _u.ShowWindow(self.h, SW_RESTORE)
        time.sleep(0.5)
        self.keys("g:A1|w:4")
        d = differing(self.shot("after_min"), before)
        ck("restored, it draws what it drew", d == 0, f"{d} pixels differ")
        self.well("minimized and restored")

    # ---- sizes ----
    def part_sizes(self):
        ck = self.check
        self.keys("g:A1|w:4")
        first = self.shot("size_first")
        rect = w.RECT()
        _u.GetWindowRect(self.h, ctypes.byref(rect))
        width, height = rect.right - rect.left, rect.bottom - rect.top
        _u.ShowWindow(self.h, SW_MAXIMIZE)
        time.sleep(0.5)
        self.keys("w:6")
        self.well("maximized")
        ck("maximized, the window still draws", len(self.shot("size_max")) > 1000)
        _u.ShowWindow(self.h, SW_RESTORE)
        time.sleep(0.5)
        for wd, hg in ((120, 90), (640, 480), (3000, 1800), (width, height)):
            _u.SetWindowPos(self.h, None, rect.left, rect.top, wd, hg, 0x0014)  # SWP_NOZORDER | SWP_NOACTIVATE
            time.sleep(0.3)
            self.keys("w:6")
            self.well(f"resized to {wd} x {hg}")
        self.keys("g:A1|w:6")
        d = differing(self.shot("size_back"), first)
        ck("back at its first size, it draws what it drew", d <= 30, f"{d} pixels differ (an icon's edge may by a few)")

    # ---- the display device ----
    def part_device(self):
        ck, c = self.check, self.c
        ws = self.X.Worksheets(1)
        pic = os.path.join(self.folder, "picture.png")
        c.request("ui.screenshot", {"path": pic, "target": "range", "address": "A1:D5", "max_width": 600}, timeout=30)
        ws.Shapes.AddPicture(pic, False, True, 420, 40, 240, 90)
        ch = ws.Shapes.AddChart2(-1, 51, 420, 160, 360, 220)  # xlColumnClustered
        ch.Chart.SetSourceData(ws.Range("A1:B9"))
        self.keys("g:A1|w:8")
        before = self.shot("device_before")
        ck("the sheet shows a picture and a chart", ws.Shapes.Count == 2, f"{ws.Shapes.Count}")
        c.request("debug.device_lost", {})
        self.keys("w:8")
        after = self.shot("device_after")
        d = differing(after, before)
        ck("after Windows takes the display device away, the window draws what it drew", d == 0, f"{d} pixels differ: {self.folder}")
        self.well("the display device made anew")
        # and goes on working: typing shows
        self.keys("g:F2|t:after|k:Enter|w:6")
        ck("typing shows after it", ws.Range("F2").Value2 == "after" and self.shot("device_typed") != after)
        c.request("debug.device_lost", {})
        c.request("debug.device_lost", {})
        self.keys("w:8")
        self.well("taken away twice more")
        ck("and it still answers", self.took(lambda: c.request("ui.state", {}), 3) < 500)

    # ---- windows of their own ----
    def floats(self) -> int:
        """The windows YCGrid has besides its main one (what floats outside it)."""
        return len(windows_of(self.p.pid, "ImGui Platform"))

    def items(self, window: str) -> list:
        got = self.c.request("ui.items", {"window": window})
        if got is None:  # (the first call starts the listing: a frame draws it)
            self.keys("w:3")
            got = self.c.request("ui.items", {"window": window})
        return list(got or [])

    def dialog(self):
        return next((x for x in self.c.request("ui.state", {}).get("windows", []) if x.get("name") == "Format Cells"), None)

    def part_floating(self):
        ck, c = self.check, self.c
        rect = w.RECT()
        _u.GetWindowRect(self.h, ctypes.byref(rect))
        _u.SetWindowPos(self.h, None, rect.left, rect.top, 640, 440, 0x0014)  # a small window: the dialog doesn't fit in it
        time.sleep(0.3)
        self.keys("g:A1|w:4")
        ck("nothing floats yet", self.floats() == 0, f"{self.floats()}")
        self.keys("k:c-1|w:10")
        dlg = self.dialog()
        ck("Format Cells opened", dlg is not None, f"{c.request('ui.state', {}).get('dialog')}")
        if not dlg:
            return
        ck("a dialog that doesn't fit in the window is a window of its own", self.floats() == 1, f"{self.floats()} windows besides the main one; the dialog {dlg['rect']}")
        items = {i["label"]: i for i in self.items("Format Cells") if i.get("label")}
        ck("its controls are listed", "Font" in items and "Number" in items, f"{list(items)[:10]}")
        if "Font" in items:
            x0, y0, x1, y1 = items["Font"]["rect"]
            self.keys(f"c:{(x0 + x1) / 2:.0f},{(y0 + y1) / 2:.0f}|w:8")
            now = [i.get("label") for i in self.items("Format Cells")]
            ck("a click where ui.items says finds the control", "Strikethrough" in now, f"{now[:14]}")
        # dragged by its title
        x, y, wd, _hg = dlg["rect"]
        self.keys(f"p:{x + wd / 2:.0f},{y + 14:.0f}|w:2|m:{x + wd / 2 + 40:.0f},{y + 30:.0f}|w:2|m:{x + wd / 2 + 120:.0f},{y + 74:.0f}|w:3|u:|w:8")
        moved = self.dialog()
        ck("it is dragged by its title", moved is not None and abs(moved["rect"][0] - x - 120) < 6 and abs(moved["rect"][1] - y - 60) < 6,
           f"from {dlg['rect'][:2]} to {moved and moved['rect'][:2]}")
        c.request("debug.device_lost", {})
        self.keys("w:8")
        ck("it is there after the display device went", self.floats() == 1 and self.dialog() is not None, f"{self.floats()}")
        _u.ShowWindow(self.h, SW_MINIMIZE)
        time.sleep(0.6)
        ck("a request is answered while the main window is minimized under it", self.took(lambda: c.request("ui.state", {}), 4) < 250)
        _u.ShowWindow(self.h, SW_RESTORE)
        time.sleep(0.5)
        self.keys("w:6")
        ck("it is there after the main window was minimized and restored", self.dialog() is not None, f"{self.floats()}")
        self.keys("k:Escape|w:8")
        ck("closed, its window goes", self.floats() == 0 and self.dialog() is None, f"{self.floats()}")
        self.well("a dialog as a window of its own")

    def run(self) -> int:
        parts = [p for p in ("minimized", "sizes", "device", "floating") if not self.a.only or p in self.a.only.split(",")]
        for p in parts:
            t0 = time.monotonic()
            done, failed = self.count, len(self.bad)
            print(f"{p}:", flush=True)
            try:
                self.start()
                getattr(self, "part_" + p)()
            except Exception as e:  # noqa: BLE001
                import traceback

                traceback.print_exc()
                self.check(f"{p} ran to its end", False, repr(e)[:300])
            finally:
                self.stop()
            print(f"  {self.count - done} checks, {len(self.bad) - failed} failed, {time.monotonic() - t0:.0f} s", flush=True)
        print(f"window_day: {self.count} checks, {len(self.bad)} failed" + ("" if not self.bad else ": " + "; ".join(self.bad[:8])))
        return 1 if self.bad else 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--only", default="")
    a = ap.parse_args()
    station = own_station.enter()  # before anything starts a YCGrid
    print(f"window station {station}: its desktop is nobody's", flush=True)
    return Run(a).run()


if __name__ == "__main__":
    sys.exit(main())
