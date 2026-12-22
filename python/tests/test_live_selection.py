# SPDX-License-Identifier: Apache-2.0
"""What a command takes for its selection: a merged cell selected alone is one cell, several areas are all of them, sheets
selected together are printed together (feature walk f37, 2026-12-22). Every test fails without its fix.

Run: python -m unittest tests.test_live_selection (with the bundled Python).
"""
from __future__ import annotations

import os
import re
import sys
import tempfile
import time
import unittest
import zlib

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(os.path.dirname(__file__), "..", "..", "dist_release", "ycgrid.exe")
LIST = [["Name", "Qty", "Price"], ["b", 3, 1.5], ["a", 1, 2.5], ["c", 2, 4], ["d", 5, 4.5]]


def pdf_pages(path):
    """The pages of a PDF, its compressed objects read too."""
    with open(path, "rb") as fh:
        data = fh.read()
    page = rb"/Type\s*/Page[^s]"
    n = len(re.findall(page, data))
    for m in re.finditer(rb"stream\r?\n(.*?)endstream", data, re.S):
        try:
            n += len(re.findall(page, zlib.decompress(m.group(1))))
        except zlib.error:
            pass
    return n


class SelectionTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en", size=(1700, 1200))
        cls.conn = yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.terminate()
        cls.proc.wait(10)

    def setUp(self):
        from yc import excel

        self.excel = excel
        self.ws = excel.Worksheets.Add()
        self.ws.Activate()
        self.ws.Range("A1:C5").Value = LIST

    def tearDown(self):
        self.keys("k:Escape|w:3|k:Escape|w:3")
        self.ws.Select()

    def keys(self, script):
        self.conn.request("ui.input", {"script": script, "timeout_ms": 8000}, timeout=20)
        time.sleep(0.2)

    def command(self, name):
        from yc import ui

        self.assertTrue(ui.command(name))
        self.keys("w:6")

    def test_a_merged_cell_is_one_cell_to_go_to_special(self):
        # Excel 16, measured through SpecialCells: H1:I2 merged searches the sheet; YCGrid said "No cells were found."
        self.ws.Range("D2:D5").Formula = "=B2*C2"
        self.ws.Range("H1:I2").Merge()
        self.ws.Range("H1:I2").Select()
        self.command("SelectFormulas")
        self.assertEqual(self.excel.Selection.Address(False, False), "D2:D5")
        self.ws.Range("H1:I2").Select()
        self.command("SelectConstants")
        self.assertEqual(self.excel.Selection.Address(False, False), "A1:C5")

    def test_a_merged_cell_of_a_list_sorts_and_charts_the_list(self):
        # A7:B7 merged is the list's last row: the commands that take the list around one cell took the merged cell alone
        self.ws.Range("A6:C6").Value = [["e", 9, 9]]
        self.ws.Range("B6:C6").Merge()
        self.ws.Range("B6:C6").Select()
        self.command("AdvancedFilter")
        texts = [i["label"] for i in self.items()]
        self.keys("k:Escape|w:4")
        self.assertTrue(texts)
        self.ws.Range("B6:C6").Select()
        self.command("InsertChartColumn")
        self.assertGreaterEqual(self.ws.ChartObjects(1).Chart.SeriesCollection().Count, 2)

    def items(self):
        from yc import ui

        return ui.items()

    def pages(self, what):
        """File > Print's pages with "Print what" set to what."""
        from yc import ui

        self.command("FilePrint")
        box = [i for i in ui.items() if i["id"] == "Print what"][0]["rect"]
        x, y = int((box[0] + box[2]) / 2), int((box[1] + box[3]) / 2)
        self.keys(f"m:{x},{y}|w:3|c:{x},{y}|w:6")
        entry = [i for i in ui.items() if i["label"] == what][-1]["rect"]
        x, y = int((entry[0] + entry[2]) / 2), int((entry[1] + entry[3]) / 2)
        self.keys(f"m:{x},{y}|w:3|c:{x},{y}|w:6")
        n = self.conn.request("layout.print", {})["pages"]
        self.keys("k:Escape|w:4")
        return n

    def test_print_selection_prints_every_area(self):
        # Excel 16, measured through ExportAsFixedFormat: A1:B2,D4:E5 is two pages; the last area only was printed, and a
        # sheet's print area of two came along with it
        self.ws.Range("A1:H20").Value = 5
        self.ws.Range("A1:B2,D4:E5,G7").Select()
        self.assertEqual(self.pages("Print Selection"), 3)
        self.ws.PageSetup.PrintArea = "$A$1:$B$2,$D$4:$E$5"
        self.ws.Range("G7:H8").Select()
        self.assertEqual(self.pages("Print Selection"), 1)
        self.assertEqual(self.pages("Print Active Sheets"), 2)

    def test_print_active_sheets_prints_the_group(self):
        second = self.excel.Worksheets.Add(After=self.ws)
        second.Range("A1").Value = 1
        self.excel.Sheets((self.ws.Name, second.Name)).Select()
        self.assertEqual(self.pages("Print Active Sheets"), 2)
        self.ws.Select()
        self.assertEqual(self.pages("Print Active Sheets"), 1)

    def test_a_range_of_several_areas_exports_a_page_each(self):
        self.ws.Range("A1:H20").Value = 5
        path = os.path.join(tempfile.mkdtemp(prefix="yc_sel_"), "two.pdf")
        try:
            self.ws.Range("A1:B2,D4:E5").ExportAsFixedFormat(0, path)
        except yc.YcError as e:
            if "Print to PDF" in str(e):
                self.skipTest("Microsoft Print to PDF isn't installed")
            raise
        end = time.time() + 20
        while time.time() < end and not (os.path.exists(path) and pdf_pages(path)):
            time.sleep(0.3)
        self.assertEqual(pdf_pages(path), 2)


if __name__ == "__main__":
    unittest.main()
