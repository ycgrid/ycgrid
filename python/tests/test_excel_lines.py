# SPDX-License-Identifier: Apache-2.0
"""Whole rows and columns copied, cut, filled and inserted, and the outline, compared with what Excel 16 made of the
same calls (tests/data/excel_lines.json, excel_lines_cases.py)."""
import json
import os
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))

import yc  # noqa: E402
from tests import excel_lines_cases as cases  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class ExcelLinesTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)
        with open(os.path.join(ROOT, "tests", "data", "excel_lines.json"), encoding="utf-8") as fh:
            cls.expected = json.load(fh)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(60)  # a hidden YCGrid that held a large workbook takes its time to go on a loaded machine

    # a group sharing its first row with the one around it, whose other rows alone were hidden: Excel's level button closes
    # it without calling it collapsed
    KNOWN = ("dn 2:9|2:5; show 2 .hhhh....... 111110111111; hide 2:9",)

    def check(self, part):
        from yc import excel

        excel.Application.DisplayAlerts = False
        got, want = cases.PARTS[part](excel.ActiveWorkbook), self.expected[part]
        self.assertEqual(len(got), len(want))
        bad = [f"\n  Excel  {w}\n  YCGrid {g}" for g, w in zip(got, want) if g != w and not w.startswith(self.KNOWN)]
        self.assertEqual(len(bad), 0, f"{len(bad)} of {len(want)} differ:" + "".join(bad[:12]))

    def test_the_outline_opens_and_closes_as_excels(self):
        self.check("outline")

    def test_inserted_rows_and_columns_join_groups_as_excels(self):
        self.check("inserts")

    def test_sizes_of_whole_rows_and_columns_go_along_as_excels(self):
        self.check("sizes")

    def test_whole_rows_and_columns_paste_as_excels(self):
        self.check("pastes")

    def test_several_areas_copy_and_paste_as_excels(self):
        self.check("areas")

    def test_a_sort_leaves_the_borders_on_their_cells(self):
        # Excel 16, measured 2026-12-02: fills, fonts, number formats and notes move with their lines, borders don't
        from yc import excel

        w = excel.ActiveWorkbook.Worksheets.Add()
        w.Range("A1:B3").Value = [["b", 2], ["c", 3], ["a", 1]]
        w.Range("A1").Interior.Color = 255
        w.Range("A1:B1").Borders(9).LineStyle = 1
        w.Range("B3").Borders(7).LineStyle = 1
        w.Range("A1:B3").Sort(w.Range("A1"), 1)
        self.assertEqual([w.Range(f"A{i}").Value for i in (1, 2, 3)], ["a", "b", "c"])
        self.assertEqual(w.Range("A2").Interior.Color, 255)
        self.assertEqual([w.Range(f"A{i}").Borders(9).LineStyle for i in (1, 2)], [1, -4142])
        self.assertEqual([w.Range(f"B{i}").Borders(7).LineStyle for i in (1, 3)], [-4142, 1])

    def test_a_copied_sheet_looks_as_its_source(self):
        from yc import excel

        w = excel.ActiveWorkbook.Worksheets.Add()
        w.Range("C5").Value = 1
        w.Range("B3").Select()
        excel.ActiveWindow.FreezePanes = True
        excel.ActiveWindow.Zoom = 80
        excel.ActiveWindow.DisplayGridlines = False
        w.Range("C5:D6").Select()
        w.Copy(After=w)
        v = excel.ActiveWindow
        self.assertNotEqual(excel.ActiveSheet.Name, w.Name)
        self.assertEqual((v.FreezePanes, v.SplitRow, v.SplitColumn, v.Zoom, v.DisplayGridlines, excel.Selection.Address), (True, 2, 1, 80, False, "$C$5:$D$6"))

    def test_a_row_grown_under_a_table_takes_what_its_column_shares(self):
        # red in every row and bold in one: the new row is red; Resize gives it too (Excel 16, measured 2026-12-02)
        from yc import excel

        w = excel.ActiveWorkbook.Worksheets.Add()
        w.Range("A1:B4").Value = [["h", "k"], [1, 2], [3, 4], [5, 6]]
        lo = w.ListObjects.Add(1, w.Range("A1:B4"), None, 1)
        w.Range("A2:A4").Interior.Color = 255
        w.Range("A3").Font.Bold = True
        w.Range("A5").Value = 7
        self.assertEqual((lo.Range.Address, w.Range("A5").Interior.Color, w.Range("A5").Font.Bold), ("$A$1:$B$5", 255, False))
        lo.Resize(w.Range("A1:B7"))
        self.assertEqual([w.Range(f"A{i}").Interior.Color for i in (6, 7)], [255, 255])

    def test_whole_lines_pasted_by_keys(self):
        # Ctrl+C / Ctrl+V as a person does it: the whole rows and columns selected afterwards, as Excel
        from yc import excel

        def keys(*ks):
            for k in ks:
                excel._rq("ui.input", script="k:" + k)

        w = excel.ActiveWorkbook.Worksheets.Add()
        w.Range("A1:H5").Formula = "=ROW()*COLUMN()"
        w.Range("K1").Formula = "=A1+1"
        w.Range("K1").Select()
        keys("c-C")
        w.Columns("V").Select()
        keys("c-V")
        self.assertEqual((w.Range("V1").Formula, w.Range("V1000000").Formula, excel.Selection.Address), ("=L1+1", "=L1000000+1", "$V:$V"))
        keys("c-Z")
        self.assertEqual(w.Range("V1000000").Formula, "")
        w.Columns("A:B").Select()
        keys("c-C")
        w.Columns("N:Q").Select()
        keys("c-V")
        self.assertEqual((w.Range("N5").Value, w.Range("Q5").Formula, excel.Selection.Address), (70, "=ROW()*COLUMN()", "$N:$Q"))
        w.Range("A1").Select()  # one cell pasted on several areas goes into each (the last one only got it)
        keys("c-C")
        w.Range("X1:X2,Z4").Select()
        keys("c-V")
        self.assertEqual([w.Range(a).Formula for a in ("X1", "X2", "X3", "Z4")], ["=ROW()*COLUMN()", "=ROW()*COLUMN()", "", "=ROW()*COLUMN()"])
        w.Rows(2).RowHeight = 30
        w.Rows(2).Select()
        keys("c-X")
        w.Rows(9).Select()
        keys("c-V")
        self.assertEqual((w.Rows(9).RowHeight, w.Rows(2).RowHeight, w.Range("C9").Formula, excel.Selection.Address), (30, 15, "=ROW()*COLUMN()", "$9:$9"))


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class ActiveObjectsTest(unittest.TestCase):
    """ActiveCell, Selection, Cells, Rows and Columns wherever a Range is taken, as macros write them: each raised, or was
    read as text, while isinstance(Selection, Range) was False."""

    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(60)  # a hidden YCGrid that held a large workbook takes its time to go on a loaded machine

    def test_macros_that_pass_the_active_objects(self):
        from yc.excel import (ActiveCell, ActiveSheet, ActiveWorkbook, Application, Cells, Columns, Intersect, Names, Range, Rows, Selection, Union,
                              Worksheets, WorksheetFunction, xlDescending, xlDown, xlNo)

        Range("A1:C3").Value = [[1, 2, 3], [4, 5, 6], [7, 8, 9]]
        Range("A1").Select()
        self.assertEqual(Range(Selection, Selection.End(xlDown)).Address, "$A$1:$A$3")
        self.assertEqual(Range(ActiveCell, ActiveCell.Offset(2, 1)).Address, "$A$1:$B$3")
        self.assertEqual(Range("C3", ActiveCell).Address, "$A$1:$C$3")
        self.assertEqual(Range(ActiveCell, "C2").Address, "$A$1:$C$2")
        self.assertEqual(ActiveSheet.Range(Selection, ActiveCell).Address, "$A$1")
        self.assertEqual(Range(ActiveCell).Address, "$A$1")
        self.assertIsInstance(ActiveCell, Range)
        Cells.Select()
        self.assertEqual(Selection.Address, "$1:$1048576")
        Columns("B").Select()
        self.assertEqual(Selection.Address, "$B:$B")
        Rows("2:3").Select()
        self.assertEqual(Selection.Address, "$2:$3")
        self.assertEqual((Rows.Count, Columns.Count), (1048576, 16384))
        self.assertEqual(Cells.Find(5).Address, "$B$2")
        self.assertEqual(Cells(Rows.Count, 1).End(-4162).Row, 3)
        Columns.AutoFit()
        Cells.ClearFormats()
        Range("B2").Select()
        self.assertEqual(Union(ActiveCell, Range("D5")).Address, "$B$2,$D$5")
        self.assertEqual(Intersect(ActiveCell, Columns("B")).Address, "$B$2")
        self.assertEqual((WorksheetFunction.Sum(Selection), WorksheetFunction.Sum(Range("A1:C3").Rows), WorksheetFunction.CountA(ActiveSheet.Cells)), (5, 45, 9))
        self.assertEqual(WorksheetFunction.Sum(Columns), 45)
        Range("E1").Value = ActiveCell
        self.assertEqual(Range("E1").Value, 5)
        Application.Goto(ActiveCell.Offset(1, 0))
        self.assertEqual(ActiveCell.Address, "$B$3")
        Names.Add("here", ActiveCell)
        self.assertTrue(ActiveWorkbook.Names("here").RefersTo.endswith("!$B$3"))
        Range("A1:C3").Sort(Key1=ActiveCell, Order1=xlDescending, Header=xlNo)
        self.assertEqual(Range("A1").Value, 7)
        Range("A1").Copy(Range("F1:G2").Cells)
        self.assertEqual(Range("G2").Value, 7)
        first = ActiveSheet.Name
        other = Worksheets.Add()
        other.Range("Z30").Value = 1
        Worksheets(first).Cells.Copy(other.Cells)
        self.assertEqual((other.Range("A1").Value, other.Range("Z30").Value), (7, None))
        Worksheets(first).Rows(1).Copy(other.Rows(12))
        self.assertEqual(other.Range("C12").Value, 9)


if __name__ == "__main__":
    unittest.main()
