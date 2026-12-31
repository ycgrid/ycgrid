# SPDX-License-Identifier: Apache-2.0
"""AutoRecover: the copy YCGrid keeps of unsaved work, and what the next start does with it.

A hidden YCGrid keeps no AutoRecover copies and shows no recovery pane: the folder is the person's. One whose settings
file is its own (YCGRID_SETTINGS) and names a folder for the copies does both, in that folder: here a temporary one, with
the shortest interval there is (a minute). Each test ends a YCGrid the way a crash or a power cut does (TerminateProcess)
and looks at what the next one offers.
Run: python -m unittest tests.test_live_recovery (with the bundled Python).
"""
from __future__ import annotations

import glob
import json
import os
import shutil
import sys
import tempfile
import time
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import yc  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
EXE = os.environ.get("YCGRID_EXE") or next(
    (p for p in (os.path.join(ROOT, d, "ycgrid.exe") for d in ("dist_release", "dist_debug")) if os.path.exists(p)), None)


@unittest.skipIf(EXE is None or os.environ.get("YC_NO_LIVE") == "1", "no built ycgrid.exe")
class RecoveryTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="ycrecover_")
        self.copies = os.path.join(self.tmp, "copies")
        self.settings = os.path.join(self.tmp, "settings.json")
        with open(self.settings, "w", encoding="utf-8") as f:
            json.dump({"language": "en", "save": {"autorecover": True, "autorecover_minutes": 1, "autorecover_folder": self.copies}}, f)
        self.procs = []
        self.before = os.environ.get("YCGRID_SETTINGS")
        os.environ["YCGRID_SETTINGS"] = self.settings

    def tearDown(self):
        if self.before is None:
            os.environ.pop("YCGRID_SETTINGS", None)
        else:
            os.environ["YCGRID_SETTINGS"] = self.before
        for p in self.procs:
            try:
                p.kill()
                p.wait(10)
            except Exception:  # noqa: BLE001
                pass
        shutil.rmtree(self.tmp, ignore_errors=True)

    # ---- helpers ----
    def start(self, file=None):
        p = yc.launch(file, hidden=True, exe=EXE, lang="en", timeout=60)
        self.procs.append(p)
        self.conn = yc.connect(target=p.pid)
        return p

    def end(self, p):
        """As a crash ends it: nothing is saved, nothing is cleaned up."""
        p.kill()
        p.wait(20)

    def keys(self, script):
        self.conn.request("ui.input", {"script": script, "timeout_ms": 15000}, timeout=30)

    def copies_kept(self):
        return sorted(os.path.basename(f) for f in glob.glob(os.path.join(self.copies, "*.ycg")))

    def wait_for_copy(self, newer_than=0.0, seconds=100):
        """The AutoRecover copy is written a minute after the first unsaved change."""
        deadline = time.time() + seconds
        while time.time() < deadline:
            self.conn.request("ui.input", {"script": "w:1", "timeout_ms": 5000}, timeout=15)  # (a frame: the copy is made from one)
            files = [f for f in glob.glob(os.path.join(self.copies, "*.ycg")) if os.path.getmtime(f) > newer_than]
            if files and glob.glob(os.path.join(self.copies, "*.json")):
                time.sleep(0.5)
                return files[0]
            time.sleep(1)
        self.fail(f"no AutoRecover copy after {seconds} s: {os.listdir(self.copies) if os.path.isdir(self.copies) else 'no folder'}")

    def pane(self):
        """The Document Recovery pane's buttons, by label."""
        self.conn.request("ui.input", {"script": "w:3", "timeout_ms": 5000}, timeout=15)
        items = self.conn.request("ui.items", {"window": "Document Recovery"}) or []
        if not items:
            self.conn.request("ui.input", {"script": "w:3", "timeout_ms": 5000}, timeout=15)
            items = self.conn.request("ui.items", {"window": "Document Recovery"}) or []
        return {i["label"]: i for i in items if i.get("label")}

    def click(self, item):
        x0, y0, x1, y1 = item["rect"]
        self.keys(f"c:{(x0 + x1) / 2:.0f},{(y0 + y1) / 2:.0f}|w:6")

    def fill(self):
        from yc import excel

        ws = excel.Worksheets(1)
        ws.Range("A1").Value2 = 1234.5678
        ws.Range("B1").Formula = "=A1*2"
        ws.Range("A2").NumberFormat = "@"
        ws.Range("A2").Value2 = "0050"
        ws.Range("A1").Font.Bold = True
        return ws

    def assert_filled(self):
        from yc import excel

        ws = excel.Worksheets(1)
        self.assertEqual(ws.Range("A1").Value2, 1234.5678)
        self.assertEqual(ws.Range("B1").Formula, "=A1*2")
        self.assertEqual(ws.Range("B1").Value2, 2469.1356)
        self.assertEqual(ws.Range("A2").Value2, "0050")
        self.assertIs(ws.Range("A1").Font.Bold, True)

    # ---- tests ----
    def test_a_save_that_fails_keeps_the_copy(self):
        # A save clears "unsaved" before its file is written, and the copy went with that: when the save then failed, the
        # work was neither in the file nor in a copy
        import stat

        from yc import excel, ui

        path = os.path.join(self.tmp, "Kept.ycg")
        p = self.start()
        self.fill()
        excel.ThisWorkbook.SaveAs(path)
        excel.Worksheets(1).Range("C1").Value2 = "typed after the save"
        self.wait_for_copy()
        os.chmod(path, stat.S_IREAD)   # a save can't replace it now (as on a drive that went away)
        try:
            self.keys("k:c-S|w:3")

            def refused():
                return [e for e in ui.errors() if "save" in e["title"].lower()]

            deadline = time.time() + 20
            while time.time() < deadline and not refused():
                time.sleep(0.2)
            self.assertTrue(refused(), "the save didn't fail")
            self.keys("w:5")
            self.assertEqual(len(self.copies_kept()), 1, "the copy went when the save began, and the save failed")
            self.end(p)
        finally:
            os.chmod(path, stat.S_IWRITE)
        p = self.start()
        pane = self.pane()
        self.assertIn("Open", pane, "what was typed after the last save that worked isn't offered")
        self.click(pane["Open"])
        self.assertEqual(excel.Worksheets(1).Range("C1").Value2, "typed after the save")

    def test_unsaved_work_comes_back_and_stays_on_the_disk_until_it_is_saved(self):
        p = self.start()
        self.fill()
        self.wait_for_copy()
        self.end(p)
        self.assertEqual(len(self.copies_kept()), 1)

        # the next start offers it
        p = self.start()
        pane = self.pane()
        self.assertIn("Open", pane, pane.keys())
        self.click(pane["Open"])
        self.assert_filled()
        st = self.conn.request("ui.state", {})
        self.assertTrue(st.get("dirty"), "recovered work is unsaved work")
        # it is still on the disk: ended again at once (the same steps, the same crash), it is offered again
        self.assertEqual(len(self.copies_kept()), 1, "the recovered copy was deleted as it opened")
        self.end(p)
        p = self.start()
        pane = self.pane()
        self.assertIn("Open", pane, "recovered work lost at a second end of YCGrid")
        self.click(pane["Open"])
        self.assert_filled()

        # saved: the copy has done its work
        from yc import excel

        saved = os.path.join(self.tmp, "kept.ycg")
        excel.ThisWorkbook.SaveAs(saved)
        deadline = time.time() + 20
        while time.time() < deadline and self.copies_kept():
            self.conn.request("ui.input", {"script": "w:2", "timeout_ms": 5000}, timeout=15)
            time.sleep(0.3)
        self.assertEqual(self.copies_kept(), [], "the copy of a saved workbook stayed")
        self.assertTrue(os.path.exists(saved))

    def test_the_copy_of_a_saved_workbook_comes_back_as_that_workbook(self):
        from yc import excel

        book = os.path.join(self.tmp, "trades.ycg")
        p = self.start()
        excel.Worksheets(1).Range("C3").Value2 = "saved"
        excel.ThisWorkbook.SaveAs(book)
        p.terminate()
        p.wait(20)
        self.assertEqual(self.copies_kept(), [])

        p = self.start(book)
        self.fill()
        self.wait_for_copy()
        self.end(p)

        p = self.start()
        pane = self.pane()
        self.assertIn("Open", pane, pane.keys())
        self.click(pane["Open"])
        self.assert_filled()
        self.assertEqual(excel.Worksheets(1).Range("C3").Value2, "saved")
        st = self.conn.request("ui.state", {})
        self.assertEqual(os.path.normcase(st.get("file") or ""), os.path.normcase(book), "the recovered workbook isn't the file it was")
        self.assertTrue(st.get("dirty"))
        excel.ThisWorkbook.Save()
        deadline = time.time() + 20
        while time.time() < deadline and self.copies_kept():
            self.conn.request("ui.input", {"script": "w:2", "timeout_ms": 5000}, timeout=15)
            time.sleep(0.3)
        self.assertEqual(self.copies_kept(), [])
        p.terminate()
        p.wait(20)
        # the file holds the recovered work
        p = self.start(book)
        self.assert_filled()

    def test_a_copy_is_offered_though_another_program_has_its_process_id(self):
        # Windows gives a process id to another program soon after its process ends. A copy whose id any running program
        # had was taken for one a YCGrid was still editing, and wasn't offered
        p = self.start()
        self.fill()
        copy = self.wait_for_copy()
        self.end(p)
        info = os.path.splitext(copy)[0] + ".json"
        with open(info, encoding="utf-8") as f:
            j = json.load(f)
        j["pid"] = os.getpid()  # this test's own process: running, and no YCGrid that wrote the copy
        with open(info, "w", encoding="utf-8") as f:
            json.dump(j, f)
        self.start()
        self.assertIn("Open", self.pane())

    def test_a_running_ycgrids_copy_is_its_own(self):
        p = self.start()
        self.fill()
        self.wait_for_copy()
        first = self.conn
        self.start()
        self.assertEqual(self.pane(), {}, "another YCGrid offered the copy of one that still runs")
        self.assertEqual(len(self.copies_kept()), 1)
        # and the first doesn't offer its own copy to itself
        self.conn = first
        self.assertEqual(self.pane(), {})

    def test_work_typed_just_before_windows_shuts_down_is_in_the_copy(self):
        # Windows asks each window before it ends the session (a shutdown, a restart for an update, a sign-out) and ends
        # the program seconds later: what was typed since the last copy, up to ten minutes of it, went with it
        import ctypes
        import ctypes.wintypes as w

        p = self.start()
        self.fill()
        self.assertEqual(self.copies_kept(), [])  # (the interval hasn't passed)
        u = ctypes.WinDLL("user32", use_last_error=True)
        found = []

        @ctypes.WINFUNCTYPE(w.BOOL, w.HWND, w.LPARAM)
        def each(h, _l):
            pid = w.DWORD(0)
            u.GetWindowThreadProcessId(h, ctypes.byref(pid))
            name = ctypes.create_unicode_buffer(64)
            u.GetClassNameW(h, name, 64)
            if pid.value == p.pid and name.value == "YCGrid.MainWindow":
                found.append(h)
            return True

        u.EnumWindows(each, 0)
        self.assertEqual(len(found), 1, "the hidden YCGrid's window")
        u.SendMessageTimeoutW.argtypes = [w.HWND, w.UINT, w.WPARAM, w.LPARAM, w.UINT, w.UINT, ctypes.POINTER(ctypes.c_size_t)]
        answer = ctypes.c_size_t(0)
        self.assertTrue(u.SendMessageTimeoutW(found[0], 0x0011, 0, 0, 0x0002, 20000, ctypes.byref(answer)))  # WM_QUERYENDSESSION
        self.assertEqual(answer.value, 1, "YCGrid lets the session end")
        self.assertEqual(len(self.copies_kept()), 1, "no copy was made as Windows asked to end the session")
        self.end(p)

        self.start()
        pane = self.pane()
        self.assertIn("Open", pane, pane.keys())
        self.click(pane["Open"])
        self.assert_filled()

    def test_a_workbook_closed_without_saving_leaves_no_copy(self):
        p = self.start()
        self.fill()
        self.wait_for_copy()
        try:
            self.keys("x:FileClose|w:5")  # a hidden YCGrid has nobody to ask: it closes unsaved
        except yc.YcError:  # (it closed while it was asked)
            pass
        p.wait(20)
        self.assertEqual(self.copies_kept(), [])


if __name__ == "__main__":
    unittest.main()
