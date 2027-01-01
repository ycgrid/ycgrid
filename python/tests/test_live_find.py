# SPDX-License-Identifier: Apache-2.0
"""Find and Replace used as a person uses it: from a merged title, over several areas, over grouped sheets, over notes, and
the Find All list after the sheet has changed (feature walk f37, 2026-12-22). Every test fails without its fix.

Run: python -m unittest tests.test_live_find (with the bundled Python).
"""
from __future__ import annotations

import os
import sys
import time
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(os.path.dirname(__file__), "..", "..", "dist_release", "ycgrid.exe")


class FindDialogTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en", size=(1700, 1400))
        cls.conn = yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.terminate()
        cls.proc.wait(10)

    def setUp(self):
        from yc import excel

        self.excel = excel
        self.keys("k:Escape|w:2|k:Escape|w:2|m:2,2|w:2")
        self.ws = excel.Worksheets.Add()
        self.ws.Activate()
        self.ws.Range("A1:B6").Value = [["Name", "Qty"], ["AAPL", 1], ["MSFT", 2], ["AAPL", 3], ["TSMC", 4], ["AAPL", 5]]
        self.keys("g:A1|w:3")

    def tearDown(self):
        # back to what the dialog opens with, for the next test
        if self.controls("##find_what"):
            if self.controls("##find_look"):
                self.choose("##find_look", "Formulas")
                self.choose("##find_within", "Sheet")
                self.click("Options <<")
            self.click("Close")
        self.keys("k:Escape|w:2|k:Escape|w:2|m:2,2|w:2")

    # ---- helpers ----
    def keys(self, script):
        self.conn.request("ui.input", {"script": script, "timeout_ms": 8000}, timeout=20)
        time.sleep(0.2)

    def controls(self, name):
        from yc import ui

        return [i for i in ui.items("Find") if name in (i["label"], i["id"])]

    def click(self, name):
        x0, y0, x1, y1 = self.controls(name)[0]["rect"]
        x, y = int((x0 + x1) / 2), int((y0 + y1) / 2)
        self.keys(f"m:{x},{y}|w:3|c:{x},{y}|w:6")

    def choose(self, combo, entry):
        """An entry of a drop-down of Options, clicked in its list."""
        from yc import ui

        self.click(combo)
        x0, y0, x1, y1 = [i for i in ui.items() if i["label"] == entry and not i["window"]][0]["rect"]
        self.keys(f"m:{int((x0 + x1) / 2)},{int((y0 + y1) / 2)}|w:3|c:{int((x0 + x1) / 2)},{int((y0 + y1) / 2)}|w:6")

    def open(self, what, look=None, workbook=False):
        self.keys("k:c-F|w:8")
        if look is not None or workbook:
            self.click("Options >>")
            if look is not None:
                self.choose("##find_look", look)
            if workbook:
                self.choose("##find_within", "Workbook")
        self.type(what)

    def type(self, what):
        self.click("##find_what")
        self.keys(f"k:c-A|t:{what}|w:3")

    def next(self, n=1):
        out = []
        for _ in range(n):
            self.click("Find Next")
            out.append(self.excel.ActiveCell.Address(False, False))
        return out

    def hits(self):
        from yc import ui

        rows = [i for i in ui.items("Find") if "!$" in i["label"]]
        return [i["label"].replace("$", "") for i in sorted(rows, key=lambda i: i["rect"][1])]

    # ---- tests ----
    def test_a_search_typed_into_find_opened_again_replaces_the_last_one(self):
        # Excel opens Find with the last search selected, and what is typed replaces it. The box came back with its caret
        # after the old text: the new search was added to it ("AAPLMSFT") and Find found nothing
        from yc import ui

        ui.clear_errors()
        self.keys("k:c-F|w:8|k:c-A|t:AAPL|w:3|k:Enter|w:6")
        self.assertEqual(self.excel.ActiveCell.Address(False, False), "A2")
        self.keys("k:Escape|w:6|k:c-F|w:8|t:MSFT|w:3|k:Enter|w:6")
        self.assertEqual(self.excel.ActiveCell.Address(False, False), "A3")
        # the window left open and a cell clicked: Ctrl+F brings the keyboard back to the box, its text selected
        x0, y0, x1, y1 = ui.cell_rect("D4")
        x, y = int((x0 + x1) / 2), int((y0 + y1) / 2)
        self.keys(f"m:{x},{y}|w:3|c:{x},{y}|w:6|k:c-F|w:8|t:TSMC|w:3|k:Enter|w:6")
        self.assertEqual(self.excel.ActiveCell.Address(False, False), "A5")
        self.assertEqual([e["text"] for e in ui.errors()], [])

    def test_enter_in_find_leaves_the_caret_where_it_was(self):
        # Enter finds the next one and the box keeps the keyboard as it was: what is typed then goes on after its text
        self.keys("k:c-F|w:8|k:c-A|t:AA|w:3|k:Enter|w:6")
        self.assertEqual(self.excel.ActiveCell.Address(False, False), "A2")
        self.keys("t:PL|w:3|k:Enter|w:6|k:Enter|w:6")
        self.assertEqual(self.excel.ActiveCell.Address(False, False), "A6")

    def test_a_merged_title_selected_searches_the_sheet(self):
        # H1:I2 merged is one cell: Excel searches the whole sheet from it; YCGrid looked inside it and found nothing
        self.ws.Range("H1:I2").Merge()
        self.ws.Range("H1").Value = "Title"
        self.keys("g:H1|w:3")
        self.open("AAPL")
        self.assertEqual(self.next(3), ["A2", "A4", "A6"])

    def test_every_area_of_the_selection_is_searched(self):
        self.ws.Range("J1:J3").Value = "AAPL"
        self.ws.Range("A1:A3,J1:J2").Select()
        self.keys("w:3")
        self.open("AAPL")
        self.assertEqual(self.next(4), ["A2", "J1", "J2", "A2"])
        self.assertEqual(self.excel.Selection.Address(False, False), "A1:A3,J1:J2")
        self.click("Find All")
        name = self.ws.Name
        self.assertEqual(self.hits(), [f"{name}!A2", f"{name}!J1", f"{name}!J2"])

    def test_a_value_in_the_sheets_last_cell_hides_nothing(self):
        self.ws.Range("XFD1048576").Value = 1
        self.open("AAPL")
        self.assertEqual(self.next(3), ["A2", "A4", "A6"])

    def test_notes_with_wildcards_on_every_sheet(self):
        second = self.excel.Worksheets.Add(After=self.ws)
        second.Range("A2").AddComment("check Fill")
        self.ws.Activate()
        self.ws.Range("A2").AddComment("check PRICE")
        self.ws.Range("A5").AddComment("Émile check")
        self.open("check", look="Notes", workbook=True)
        seen = []
        for _ in range(4):
            cell = self.next()[0]
            seen.append((self.excel.ActiveSheet.Name, cell))
        a, b = self.ws.Name, second.Name
        # from A1 of the first sheet: its notes, the next sheet's, round to the first again
        self.assertEqual(seen, [(a, "A2"), (a, "A5"), (b, "A2"), (a, "A2")])
        self.type("ch?ck p*e")
        self.click("Find All")
        self.assertEqual(self.hits(), [f"{a}!A2"])
        self.type("émile")
        self.click("Find All")
        self.assertEqual(self.hits(), [f"{a}!A5"])

    def test_grouped_sheets_are_replaced_together(self):
        second = self.excel.Worksheets.Add(After=self.ws)
        second.Range("B3").Value = "AAPL"
        self.excel.Sheets((self.ws.Name, second.Name)).Select()
        self.keys("g:A1|w:3|k:c-H|w:8")
        self.type("AAPL")
        self.click("##replace_with")
        self.keys("k:c-A|t:NVDA|w:3")
        self.click("Replace All")
        self.keys("k:Enter|w:6")
        self.assertEqual(second.Range("B3").Value, "NVDA")
        self.assertEqual(self.ws.Range("A2").Value, "NVDA")
        self.ws.Select()

    def test_replace_leaves_the_rows_a_filter_hides(self):
        self.ws.Range("A1:B6").AutoFilter(2, "<4")
        self.keys("g:A1|w:3|k:c-H|w:8")
        self.type("AAPL")
        self.click("##replace_with")
        self.keys("k:c-A|t:NVDA|w:3")
        self.click("Replace All")
        self.keys("k:Enter|w:6")
        self.assertEqual([r[0] for r in self.ws.Range("A2:A6").Value], ["NVDA", "MSFT", "NVDA", "TSMC", "AAPL"])

    def test_the_list_follows_the_cells(self):
        # a row inserted above, a value typed over, a row deleted, the sheet renamed: the list kept what the search had read
        # and a click on A4's row went to MSFT
        self.open("AAPL")
        self.click("Find All")
        name = self.ws.Name
        self.assertEqual(self.hits(), [f"{name}!A2", f"{name}!A4", f"{name}!A6"])
        self.ws.Rows(1).Insert()
        self.keys("w:4")
        self.assertEqual(self.hits(), [f"{name}!A3", f"{name}!A5", f"{name}!A7"])
        self.click(f"{name}!$A$5")
        self.assertEqual(self.excel.ActiveCell.Value, "AAPL")
        self.assertEqual(self.excel.ActiveCell.Address(False, False), "A5")
        self.ws.Rows(3).Delete()
        self.ws.Name = "Renamed"
        self.keys("w:4")
        self.assertEqual(self.hits(), ["Renamed!A4", "Renamed!A6"])

    def test_a_drop_down_takes_its_own_keys(self):
        # Escape in the open Look in list closed the whole window, and the arrows and Enter did nothing in it
        self.ws.Range("A2").AddComment("note text")
        self.keys("k:c-F|w:8")
        self.click("Options >>")
        self.click("##find_look")
        self.keys("k:Escape|w:6")
        self.assertTrue(self.controls("Find Next"), "Escape in the list closed Find and Replace")
        self.click("##find_look")
        self.keys("k:DownArrow|w:3|k:DownArrow|w:3|k:Enter|w:6")
        self.assertTrue(self.controls("Find Next"))
        self.type("note text")
        self.click("Find All")
        self.assertEqual(self.hits(), [f"{self.ws.Name}!A2"])  # Notes is chosen
        self.keys("k:Escape|w:6")
        self.assertFalse(self.controls("Find Next"), "Escape with no list open closes the window")
        self.keys("k:c-F|w:8")  # (open again: tearDown puts its options back)

    def test_validation_circles_follow_the_cells(self):
        # a row inserted above the circled cells took the circles away: they were checked at their old places
        from yc import ui

        self.ws.Range("B2:B6").Validation.Add(1, 1, 1, "1", "3")  # whole numbers, 1 to 3: B5 and B6 break it
        self.ws.CircleInvalid()
        self.keys("w:4")
        self.assertEqual(ui.state()["validation_circles"], 2)
        self.ws.Rows(1).Insert()
        self.keys("w:4")
        self.assertEqual(ui.state()["validation_circles"], 2)
        self.ws.Range("B6").Value = 2  # B5's 4, corrected at its new place
        self.keys("w:4")
        self.assertEqual(ui.state()["validation_circles"], 1)
        self.ws.Rows(7).Delete()
        self.keys("w:4")
        self.assertEqual(ui.state()["validation_circles"], 0)


if __name__ == "__main__":
    unittest.main()
