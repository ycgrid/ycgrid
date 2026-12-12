# SPDX-License-Identifier: Apache-2.0
"""Round 8, the last data differences, measured against Excel 16: DataSeries with xlAutoFill, PasteSpecial
(Transpose and operations), FormulaR1C1 wrapping around the sheet, Text to Columns' quotes and formulas, a union as a
name's RefersTo, Auto Outline's outer levels, PivotTable filters above the body, PivotField.DataRange / LabelRange
and Range.Group on a label, and a typed list's Validation.Value. Each test fails without its fix.

Run: python -m unittest tests.test_round8_data_tail (with the bundled Python).
"""
from __future__ import annotations

import itertools
import os
import sys
import time
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(os.path.dirname(__file__), "..", "..", "dist_release", "ycgrid.exe")
LIVE = os.path.exists(EXE) and os.environ.get("YC_NO_LIVE") != "1"
_N = itertools.count(1)


class _Live(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        cls.conn = yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.terminate()
        cls.proc.wait(10)

    def setUp(self):
        from yc import excel

        excel.Application.DisplayAlerts = False
        excel.Application.CutCopyMode = False
        self.ws = excel.Worksheets.Add(After=excel.Worksheets(excel.Worksheets.Count))
        self.ws.Name = f"T{next(_N)}"
        self.ws.Activate()
        self.ws.Range("A1").Select()

    def put(self, cells):
        for addr, v in cells.items():
            if isinstance(v, str) and v.startswith(("=", "'")):
                self.ws.Range(addr).Formula = v
            else:
                self.ws.Range(addr).Value2 = v

    def col(self, rng):
        v = self.ws.Range(rng).Value2
        return [x for row in v for x in row]


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class DataSeriesAndR1C1Test(_Live):
    """Python only: DataSeries(Type:=xlAutoFill) and FormulaR1C1."""

    def test_dataseries_autofill_reads_every_filled_line(self):
        from yc import excel

        self.put({"A1": 1, "A2": 4})
        self.ws.Range("A1:A5").DataSeries(excel.xlColumns, excel.xlAutoFill)
        self.assertEqual(self.col("A1:A5"), [1, 4, 7, 10, 13])  # Excel; one cell copied 1 before
        self.put({"C1": 1, "D1": 4})
        self.ws.Range("C1:G1").DataSeries(excel.xlRows, excel.xlAutoFill)
        self.assertEqual(self.col("C1:G1"), [1, 4, 7, 10, 13])
        self.put({"I1": "Jan"})
        self.ws.Range("I1:I4").DataSeries(excel.xlColumns, excel.xlAutoFill)
        self.assertEqual(self.col("I1:I4"), ["Jan", "Feb", "Mar", "Apr"])
        self.put({"K1": 1, "K2": 4, "K3": 7})
        self.ws.Range("K1:K3").DataSeries(excel.xlColumns, excel.xlAutoFill)  # nothing left to fill
        self.assertEqual(self.col("K1:K4"), [1, 4, 7, None])

    def test_formula_r1c1_wraps_around_the_sheet_and_orders_ranges(self):
        cases = [("A1", "=R[-1]C", "=A1048576"), ("B1", "=RC[-2]", "=XFD1"), ("C1", "=SUM(C[-1]:C[-2])", "=SUM(A:B)"),
                 ("D1", "=SUM(C[-1]:C[-2])", "=SUM(B:C)"), ("C2", "=SUM(R[1]:R[-1])", "=SUM(1:3)"),
                 # a whole formula that is one range is written the legacy way (Excel 16, measured: ii_r1c1_range)
                 ("C3", "=R[2]C[1]:R[-1]C[-1]", "=@B2:D5"), ("D5", "=SUM(R[-10]C:R[1]C)", "=SUM(D6:D1048571)"),
                 ("B2", "=SUM(R1C:R[-1]C[5])", "=SUM(B$1:G1)")]
        for addr, r1c1, a1 in cases:
            self.ws.Range(addr).FormulaR1C1 = r1c1
            self.assertEqual(self.ws.Range(addr).Formula, a1, f"{r1c1} in {addr}")


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class PasteAndTextToColumnsTest(_Live):
    def paste(self, src, dst, **kw):
        self.ws.Range(src).Copy()
        self.ws.Range(dst).PasteSpecial(**kw)

    def test_transpose_turns_absolute_references_to_the_copied_cells(self):
        from yc import excel

        self.put({"A1": 1, "A2": 2, "B1": "=$A$1", "B2": "=$A$2+$B$1+A1+$C$9", "A3": "=$A1+A$1"})
        self.paste("A1:B3", "E1", Paste=excel.xlPasteAll, Transpose=True)
        self.assertEqual(self.ws.Range("E2").Formula, "=$E$1")
        self.assertEqual(self.ws.Range("F2").Formula, "=$F$1+$E$2+E1+$C$9")
        self.assertEqual(self.ws.Range("G1").Formula, "=E$1+$E1")

    def test_operations_on_formulas_text_and_logical_values(self):
        from yc import excel

        self.put({"A1": "=1+1", "D1": 5, "D2": 5, "A3": "x", "D3": 5, "A4": 2, "D4": "'5", "D5": True})
        self.paste("A1", "D1", Paste=excel.xlPasteAll, Operation=excel.xlPasteSpecialOperationAdd)
        self.assertEqual(self.ws.Range("D1").Formula, "=5+(1+1)")
        self.assertEqual(self.ws.Range("D1").Value2, 7)
        self.paste("A3", "D3", Paste=excel.xlPasteAll, Operation=excel.xlPasteSpecialOperationAdd)
        self.assertEqual(self.ws.Range("D3").Value2, 5)  # copied text: the cell stays
        self.paste("A4", "D4:D5", Paste=excel.xlPasteAll, Operation=excel.xlPasteSpecialOperationMultiply)
        self.assertEqual(self.ws.Range("D4").Value2, 10)  # text that reads as a number
        self.assertIs(self.ws.Range("D5").Value2, True)  # TRUE stays

    def test_text_to_columns_quotes_and_formulas(self):
        from yc import excel

        self.put({"A1": "'ab\"cd,e", "A2": "'\"a,b\"c,d", "A3": "'=1+1,2", "A4": "'=SUM(1,2)"})
        self.ws.Range("A1:A4").TextToColumns(DataType=excel.xlDelimited, TextQualifier=excel.xlTextQualifierDoubleQuote, Comma=True)
        self.assertEqual(self.ws.Range("A1").Value2, 'ab"cd')
        self.assertEqual(self.ws.Range("B1").Value2, "e")
        self.assertEqual(self.ws.Range("A2").Value2, "a,bc")
        self.assertEqual(self.ws.Range("A3").Formula, "=1+1")
        self.assertEqual(self.ws.Range("A3").Value2, 2)
        self.assertEqual(self.ws.Range("A4").Value2, "=SUM(1")


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class NamesAndOutlineTest(_Live):
    def test_a_union_is_a_name_and_a_range_of_areas(self):
        from yc import excel

        self.put({"A1": 1, "A2": 2, "A3": 3})
        self.ws.Name = "Q9"  # reads as a cell: quoted in A1 formulas, bare in R1C1 ones (Excel 16, measured)
        sh = self.ws.Name
        n = excel.ActiveWorkbook.Names.Add(f"Un_{sh}", f"={sh}!$A$1,{sh}!$A$3")
        self.assertEqual(n.RefersTo, "='Q9'!$A$1,'Q9'!$A$3")
        self.assertEqual(n.RefersToR1C1, "=Q9!R1C1,Q9!R3C1")
        rng = n.RefersToRange
        self.assertEqual(rng.Address(), "$A$1,$A$3")
        self.assertEqual(rng.Areas.Count, 2)
        with self.assertRaises(yc.YcError):
            excel.ActiveWorkbook.Names.Add(f"Kn_{sh}", f"={sh}!$A$1,5")  # a constant can't be joined (Excel refuses too)

    def test_auto_outline_nests_a_total_of_totals(self):
        self.put({"A1": 1, "A2": 2, "A3": "=SUM(A1:A2)", "A4": 3, "A5": 4, "A6": "=SUM(A4:A5)", "A7": "=SUM(A3,A6)"})
        self.ws.Range("A1").AutoOutline()
        self.assertEqual([self.ws.Rows(r).OutlineLevel for r in range(1, 9)], [3, 3, 2, 3, 3, 2, 1, 1])

    def test_a_subtotal_closed_by_its_button_stays_closed_through_the_grand_total(self):
        # Excel 16, measured 2026-11-28: the level 2 button closes the subtotals' groups, and they stay closed when the
        # grand total's group is closed and opened; with every group open, closing and opening it brings all back
        ws = self.ws
        ws.Cells.ClearOutline()
        for r in range(1, 10):
            ws.Cells(r, 1).Value = r
        ws.Rows("2:7").Group()
        ws.Rows("2:3").Group()
        ws.Rows("5:6").Group()

        def hidden():
            return "".join("h" if ws.Rows(r).Hidden else "." for r in range(1, 10))

        ws.Rows(8).ShowDetail = False
        ws.Rows(8).ShowDetail = True
        self.assertEqual(hidden(), ".........")
        ws.Outline.ShowLevels(2)
        ws.Rows(8).ShowDetail = False
        ws.Rows(8).ShowDetail = True
        self.assertEqual(hidden(), ".hh.hh...")
        ws.Outline.ShowLevels(1)
        ws.Rows(8).ShowDetail = True
        self.assertEqual(hidden(), ".hh.hh...")  # (closed by ShowLevels(2) before: Excel 16, measured 2026-12-02)
        ws.Cells.ClearOutline()

    def test_auto_outline_takes_the_side_of_the_first_total(self):
        # Excel 16, measured 2026-11-28: totals above their details group the rows after them and set Summary rows
        # above; the first total in reading order picks the side and a total on the other side is left out; totals
        # left of their columns set Summary columns to the left; nothing to group raises
        from yc import excel

        def levels(rows=True, n=8):
            return "".join(str((self.ws.Rows(i) if rows else self.ws.Columns(i)).OutlineLevel) for i in range(1, n + 1))

        def fresh(cells):
            self.ws.Cells.ClearOutline()
            self.ws.Cells.Clear()
            self.ws.Outline.SummaryRow = excel.xlSummaryBelow
            self.ws.Outline.SummaryColumn = excel.xlSummaryOnRight
            self.put(cells)
            self.ws.Range("A1").AutoOutline()

        fresh({"B1": "=SUBTOTAL(9,B2:B4)", "B2": 1, "B3": 2, "B4": 3, "B5": "=SUBTOTAL(9,B6:B7)", "B6": 4, "B7": 5})
        self.assertEqual((levels(), self.ws.Outline.SummaryRow), ("12221221", excel.xlSummaryAbove))
        fresh({"B1": "=SUM(B2,B5)", "B2": "=SUM(B3:B4)", "B3": 1, "B4": 2, "B5": "=SUM(B6:B7)", "B6": 3, "B7": 4})
        self.assertEqual(levels(), "12332331")
        fresh({"B1": "=SUM(B3:B4)", "B3": 1, "B4": 2})
        self.assertEqual(levels(), "12221111")
        fresh({"B1": "=SUM(B2:B3)", "B2": 1, "B3": 2, "B4": 4, "B5": 5, "B6": "=SUM(B4:B5)"})
        self.assertEqual((levels(), self.ws.Outline.SummaryRow), ("12211111", excel.xlSummaryAbove))
        fresh({"B1": 1, "B2": 2, "B3": "=SUM(B1:B2)", "B4": "=SUM(B5:B6)", "B5": 4, "B6": 5})
        self.assertEqual((levels(), self.ws.Outline.SummaryRow), ("22111111", excel.xlSummaryBelow))
        fresh({"A1": "=SUM(B1:C1)", "B1": 1, "C1": 2, "D1": "=SUM(E1:F1)", "E1": 3, "F1": 4})
        self.assertEqual((levels(False), self.ws.Outline.SummaryColumn), ("12212211", excel.xlSummaryOnLeft))
        self.ws.Cells.ClearOutline()
        self.ws.Cells.Clear()
        self.put({"B1": "=B2*2", "B2": 1})
        with self.assertRaises(yc.YcError):
            self.ws.Range("A1").AutoOutline()


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class SortOrderTailTest(_Live):
    def test_a_custom_order_descending_and_case_sensitive(self):
        # Excel 16, measured 2026-11-28 (Sort.SortFields.Add with CustomOrder): descending puts the values not in the
        # list first; Case sensitive takes only the items as written; blanks stay last
        ws = self.ws

        def sort(order, match_case=False):
            ws.Range("A1:B9").Value = [["Risk", 0], ["Mid", 1], ["high", 2], ["Low", 3], [None, 4], ["Mid", 5], ["Other", 6],
                                       ["low", 7], ["High", 8]]
            ws.Sort.SortFields.Clear()
            ws.Sort.SortFields.Add(ws.Range("A2:A9"), 0, order, "Low,Mid,High")
            ws.Sort.MatchCase = match_case
            ws.Sort.SetRange(ws.Range("A1:B9"))
            ws.Sort.Header = 1
            ws.Sort.Apply()
            return [int(x) for x in self.col("B2:B9")]

        self.assertEqual(sort(1), [3, 7, 1, 5, 2, 8, 6, 4])
        self.assertEqual(sort(2), [6, 2, 8, 1, 5, 3, 7, 4])
        self.assertEqual(sort(1, True), [3, 1, 5, 8, 2, 7, 6, 4])

    def test_sort_takes_excels_arguments_by_position(self):
        # Range.Sort(Key1, Order1, Key2, Type, Order2, Key3, Order3, Header, OrderCustom, MatchCase, Orientation), as
        # a macro written for Excel passes them: left to right by row 2 descending, the first column a header
        # (Excel 16 measured 2026-11-28 through COM)
        ws = self.ws
        ws.Range("A1:F3").Value = [["Sym", "C", "A", "B", None, "A"], ["Px", 3, 1, 2, 9, 0], ["Qty", 30, 10, 20, 90, 5]]
        ws.Range("A1:F3").Sort(ws.Range("A2"), 2, None, None, 1, None, 1, 1, 1, False, 2)
        self.assertEqual([ws.Cells(3, c).Value for c in range(1, 7)], ["Qty", 90, 30, 20, 10, 5])
        ws.Range("A1:F3").Value = [["Sym", "C", "A", "B", None, "A"], ["Px", 3, 1, 2, 9, 0], ["Qty", 30, 10, 20, 90, 5]]
        ws.Range("B1:F3").Sort(ws.Range("B1"), 1, ws.Range("B3"), None, 2, None, 1, 2, 1, False, 2)
        self.assertEqual([ws.Cells(3, c).Value for c in range(2, 7)], [10, 5, 20, 30, 90])


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class ExcelArgumentsTailTest(_Live):
    def test_calls_with_excels_arguments_by_position(self):
        # every method takes Excel's arguments in Excel's order (scripts/check_excel_parity.py checks the names):
        # Workbook.Close(SaveChanges, Filename), Shapes.AddChart(Type, Left, Top, Width, Height), Areas.Item(Index)
        import tempfile

        from yc import excel

        ws = self.ws
        ws.Range("A1:B3").Value = [["x", 1], ["y", 2], ["z", 3]]
        sh = ws.Shapes.AddChart(4, 10, 20, 300, 200)  # xlLine
        self.assertEqual(sh.Chart.ChartType, 4)
        self.assertEqual((sh.Left, sh.Top), (10, 20))
        self.assertEqual(ws.Range("A1:A2,B3").Areas.Item(Index=2).Address(False, False), "B3")
        path = os.path.join(tempfile.mkdtemp(), "closed.ycg")
        excel.ActiveWorkbook.Close(True, path)
        self.assertTrue(os.path.exists(path))


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class ExcelDiffTailTest(_Live):
    def test_merges_protection_and_arrays_as_excel(self):
        # scripts/excel_diff.py against Excel 16 (2026-11-28): a write over part of a merged cell leaves it alone, a
        # fill over several areas on a protected sheet changes nothing when one target is locked, and HasArray over
        # a range an array covers in part is Null
        ws = self.ws
        ws.Range("A1:E6").Value = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000],
                                   ["MSFT", 20, 2.25, None, 45001], ["TSMC", 30, 3, None, 45002],
                                   ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]
        ws.Range("B3:C4").Merge()
        ws.Range("B:B").Value2 = 5
        self.assertEqual((ws.Range("B2").Value2, ws.Range("B3").Value2), (5, 20))
        ws.Range("B3").Value2 = 7  # the merged cell's own cell alone is written
        self.assertEqual(ws.Range("B3").Value2, 7)
        ws.Range("B2:C3").Value2 = 8  # and by a range that isn't whole rows or columns
        self.assertEqual(ws.Range("B3").Value2, 8)
        ws.Range("B:B").Select()  # Select takes in the merged cells it cuts
        from yc import excel

        self.assertEqual(excel.Selection.Address(), "$B:$C")
        ws.Range("B3:C4").UnMerge()
        ws.Range("G2:G4").FormulaArray = "=B2:B4*2"
        self.assertIsNone(ws.Range("2:3").HasArray)
        self.assertTrue(ws.Range("G2:G3").HasArray)
        self.assertFalse(ws.Range("A2:B3").HasArray)
        ws.Range("B:D").Locked = False
        ws.Protect()
        try:
            with self.assertRaises(yc.YcError):
                ws.Range("A1:B2,D4:E5").FillRight()
            self.assertEqual(ws.Range("B1").Value2, 5)  # nothing filled, the first area neither
        finally:
            ws.Unprotect()

    def test_a_table_header_text_and_notes_over_areas_as_excel(self):
        # Excel 16 (2026-11-28): one formula over whole rows through a table's header row is relative to the first
        # cell it writes (the header keeps its text); Text over areas that show different text is Null; a note over
        # several one-cell areas goes on the first area's cell
        ws = self.ws
        ws.Range("A1:E6").Value = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000],
                                   ["MSFT", 20, 2.25, None, 45001], ["TSMC", 30, 3, None, 45002],
                                   ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]
        ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
        ws.Range("1:1").Formula = "=ROW()*10+COLUMN()"
        # the header row holds text, as Excel writes it there: "0", "02", "03", "04", "05" (measured)
        self.assertEqual([ws.Cells(1, c).Value2 for c in range(1, 6)], ["0", "02", "03", "04", "05"])
        self.assertEqual(ws.Range("F1").Formula, "=ROW()*10+COLUMN()")
        self.assertEqual(ws.Range("G1").Value2, 17)
        ws.Range("H2").Value2 = 10
        ws.Range("J4").Formula = "=1+1"
        self.assertIsNone(ws.Range("H2,J4").Text)
        ws.Range("J4").Value2 = 10
        self.assertEqual(ws.Range("H2,J4").Text, "10")
        ws.Range("J4,H2").AddComment("x")
        self.assertEqual(ws.Range("J4").Comment.Text(), "x")
        self.assertIsNone(ws.Range("H2").Comment)
        with self.assertRaises(yc.YcError):
            ws.Range("K2:L2,K4").AddComment("y")

    def test_special_cells_over_areas_and_protection_over_a_cut_merge(self):
        # Excel 16 (2026-11-28): a single cell that is one area of several is that cell for SpecialCells (it searched
        # the used range); Locked and FormulaHidden refuse part of a merged cell and change nothing
        ws = self.ws
        ws.Range("A1:E6").Value = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000],
                                   ["MSFT", 20, 2.25, None, 45001], ["TSMC", 30, 3, None, 45002],
                                   ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]
        self.assertEqual(ws.Range("B2:C3,E5").SpecialCells(2).Address(), "$B$2:$C$3,$E$5")
        ws.Range("H3:I4").Merge()
        for rg in ("H2:I3", "H3", "I4", "H:H", "3:3", "K5,H2:I3"):
            with self.assertRaises(yc.YcError, msg=rg):
                ws.Range(rg).Locked = False
            with self.assertRaises(yc.YcError, msg=rg):
                ws.Range(rg).FormulaHidden = True
        self.assertTrue(ws.Range("H3").Locked)
        self.assertTrue(ws.Range("K5").Locked)
        ws.Range("H2:I3").Interior.Color = 255  # the other formats go ahead
        ws.Range("H3:I4").Locked = False
        self.assertFalse(ws.Range("H3").Locked)

    def test_next_on_a_protected_sheet_and_formats_over_areas(self):
        # Excel 16 (2026-11-28): Next / Previous on a protected sheet go to the unlocked cells, as Tab does over the
        # used range (one cell) or within the range's own cells; formats read over areas that differ are Null, and a
        # mixed fill's Color reads 0
        ws = self.ws
        ws.Range("A1:E6").Value2 = 1
        ws.Range("B2").Font.Bold = True
        ws.Range("B2").Interior.Color = 255
        self.assertIsNone(ws.Range("B2,D4").Font.Bold)
        self.assertIsNone(ws.Range("B2,D4").Interior.ColorIndex)
        self.assertEqual(ws.Range("B2,D4").Interior.Color, 0)
        self.assertEqual(ws.Range("B2:D4").Interior.Color, 0)
        self.assertTrue(ws.Range("B2,B2").Font.Bold)
        self.assertEqual(ws.Range("B2:C4").Next.Address(False, False), "C2")  # unprotected: right of the first cell
        ws.Range("B:D").Locked = False
        ws.Protect()
        try:
            self.assertIsNone(ws.Range("B2:C3,E5").Locked)
            cases = {"A1": ("B1", "D6"), "D1": ("B2", "C1"), "E6": ("B1", "D6"), "A6": ("B6", "D5"), "D7": ("B1", "C7"),
                     "Z100": ("B1", "D100"), "A100": ("B100", "D99"), "B2:C4": ("C2", "C4"), "C2:C9": ("C3", "C9"),
                     "A:A": ("A1", "A1"), "2:6": ("B2", "D6"), "B2,D4": ("D4", "D4")}
            got = {k: (ws.Range(k).Next.Address(False, False), ws.Range(k).Previous.Address(False, False)) for k in cases}
            self.assertEqual(got, cases)
        finally:
            ws.Unprotect()

    def test_insert_and_delete_over_areas_refuse_all_at_once(self):
        # Excel 16 (2026-11-28): an area that cuts an array refuses the whole call, the other areas left as they were;
        # YCGrid did the last area first and then raised
        ws = self.ws
        ws.Range("A1:E6").Value = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000],
                                   ["MSFT", 20, 2.25, None, 45001], ["TSMC", 30, 3, None, 45002],
                                   ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]
        ws.Range("G2:G4").FormulaArray = "=B2:B4*2"
        with self.assertRaises(yc.YcError):
            ws.Range("B2:C3,E5").EntireRow.Delete()
        self.assertEqual(ws.Range("A5").Value2, "NVDA")
        with self.assertRaises(yc.YcError):
            ws.Range("B2:C3,E5").Insert(-4161)  # xlShiftToRight
        self.assertEqual(ws.Range("E5").Value2, 45003)
        self.assertEqual(ws.Range("G2").FormulaArray, "=B2:B4*2")

    def test_lines_over_areas_and_merges_through_a_table(self):
        # Excel 16 (2026-11-28), a table in A1:E6: whole rows or columns in several areas through it are refused, the
        # areas outside its cells too; merging any of its cells is refused; cells deleted in it take its rows / columns
        ws = self.ws
        measured = [("B2,B4", "rowdel", False, "A1:E6"), ("H2,H4", "rowdel", False, "A1:E6"), ("2:2,4:4", "rowdel", False, "A1:E6"),
                    ("B2:C3,E5", "rowdel", False, "A1:E6"), ("H8,H10", "rowdel", True, "A1:E6"), ("B2,B4", "rowins", False, "A1:E6"),
                    ("B2,D4", "colins", False, "A1:E6"), ("B8,D8", "colins", False, "A1:E6"), ("B2,D4", "coldel", False, "A1:E6"),
                    ("B2,B4", "cellsup", True, "A1:E4"), ("A1", "merge", False, "A1:E6"), ("B3", "merge", False, "A1:E6"),
                    ("B3", "delleft", True, "A1:D6"), ("B3", "delup", True, "A1:E5"), ("B3", "insright", False, "A1:E6")]
        got = []
        for rg, op, _, _ in measured:
            for lo in list(ws.ListObjects):
                lo.Unlist()
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[f"r{r}c{c}" for c in range(1, 6)] for r in range(1, 7)]
            ws.Range("H1:H10").Value2 = "x"
            ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
            r = ws.Range(rg)
            act = {"rowdel": lambda: r.EntireRow.Delete(), "rowins": lambda: r.EntireRow.Insert(), "colins": lambda: r.EntireColumn.Insert(),
                   "coldel": lambda: r.EntireColumn.Delete(), "cellsup": lambda: r.Delete(-4162), "merge": lambda: r.Merge(),
                   "delleft": lambda: r.Delete(-4159), "delup": lambda: r.Delete(-4162), "insright": lambda: r.Insert(-4161)}[op]
            try:
                act()
                ok = True
            except yc.YcError:
                ok = False
            got.append((rg, op, ok, ws.ListObjects(1).Range.Address(False, False)))
        self.assertEqual(got, measured)

    def test_top_10_refuses_a_column_with_an_error(self):
        # Excel 16 (2026-11-28): a Top 10 filter (items or percent, top or bottom) over a column holding an error value
        # raises; without it, the top 3 of 10, 20, 30, 40.5, n/a, 15, 2330, 0, -5, 7 show 30, 40.5 and 2330
        ws = self.ws
        ws.Range("A1:A12").Value = [["Qty"], [10], [20], [30], [40.5], [None], ["n/a"], [15], [2330], [0], [-5], [None]]
        ws.Range("A12").Formula = "=1/0"
        for op, n in ((3, 3), (5, 30), (4, 2), (6, 20)):
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            with self.assertRaises(yc.YcError, msg=op):
                ws.Range("A1:A12").AutoFilter(1, n, op)
        ws.Range("A12").Value2 = 7
        if ws.AutoFilterMode:
            ws.AutoFilterMode = False
        ws.Range("A1:A12").AutoFilter(1, 3, 3)
        self.assertEqual([r for r in range(2, 13) if not ws.Rows(r).Hidden], [4, 5, 9])
        ws.AutoFilterMode = False

    def test_arrays_in_special_cells_and_locked_and_filters_over_whole_columns(self):
        # Excel 16 (2026-11-28): an array's values are no constants, every cell of a Ctrl+Shift+Enter array is a formula
        # (a dynamic array's anchor only); Locked over part of a Ctrl+Shift+Enter array is refused, FormulaHidden isn't;
        # Fill Right over whole columns of a filtered list leaves the rows it hides; AutoFilter() over several areas
        # turns a filter that is on off
        ws = self.ws
        ws.Range("A1:B4").Value2 = 1
        ws.Range("G2:G4").FormulaArray = "=B2:B4*2"
        ws.Range("I2").Formula2 = "=SEQUENCE(3)"
        self.assertEqual(ws.Range("A1:J6").SpecialCells(2).Address(False, False), "A1:B4")
        self.assertEqual(ws.Range("3:4").SpecialCells(-4123).Address(False, False), "G3:G4")
        self.assertEqual(sorted(ws.Range("A1:J6").SpecialCells(-4123).Address(False, False).split(",")), ["G2:G4", "I2"])
        with self.assertRaises(yc.YcError):
            ws.Range("G3").Locked = False
        with self.assertRaises(yc.YcError):
            ws.Range("3:4").Locked = False
        ws.Range("G3").FormulaHidden = True
        ws.Range("I3").Locked = False
        ws.Range("G2:G5").Locked = False
        ws.Cells.Clear()
        ws.Range("A1:C6").Value = [["Name", "Qty", "Price"], ["AAPL", 10, 1.5], ["MSFT", 20, 2.25], ["TSMC", 30, 3],
                                   ["NVDA", 40, 4.75], ["AMZN", 50, 5]]
        ws.Range("A1:C6").AutoFilter(2, ">15")
        ws.Range("B:C").FillRight()
        self.assertEqual((ws.Range("C2").Value2, ws.Range("C3").Value2), (1.5, 20))
        ws.Range("A1:C1,A3:C3").AutoFilter()
        self.assertFalse(ws.AutoFilterMode)

    def test_one_formula_over_a_table_row_replaces_a_calculated_column(self):
        # Excel 16 (2026-11-28): one formula over one row of a table fills each calculated column it writes, as one
        # typed in one cell does; over two rows of the column it fills only them
        ws = self.ws

        def reset():
            for lo in list(ws.ListObjects):
                lo.Unlist()
            ws.Cells.Clear()
            ws.Range("A1:D1").Value = [["Name", "Qty", "Px", "Tot"]]
            ws.Range("A2:C6").Value = [[f"n{r}", r, 10 * r] for r in range(2, 7)]
            ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
            ws.Range("D2").Formula = "=[@Qty]*[@Px]"

        reset()
        ws.Range("B2:D2").Formula = "=ROW()"
        self.assertEqual([ws.Cells(r, 4).Formula for r in range(2, 7)], ["=ROW()"] * 5)
        self.assertEqual(ws.Range("B3").Value2, 3)
        reset()
        ws.Range("D3:D4").Formula = "=[@Qty]-[@Px]"
        self.assertEqual([ws.Cells(r, 4).Formula for r in range(2, 7)],
                         ["=[@Qty]*[@Px]", "=[@Qty]-[@Px]", "=[@Qty]-[@Px]", "=[@Qty]*[@Px]", "=[@Qty]*[@Px]"])
        for lo in list(ws.ListObjects):
            lo.Unlist()

    def test_rows_inserted_over_a_filtered_list_count_the_rows_it_shows(self):
        # Excel 16 (2026-11-28): Rows("2:6").Insert with row 2 filtered out inserts 4 rows at row 2, Rows("3:6") with
        # row 4 out 3, Rows("2:2") (hidden) 1
        ws = self.ws
        for rows, crit, first in (("2:6", ">15", 6), ("3:6", "<>30", 2), ("2:2", ">15", 3), ("3:4", ">15", 2)):
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            ws.Cells.Clear()
            ws.Range("A1:B6").Value = [["Name", "Qty"], ["AAPL", 10], ["MSFT", 20], ["TSMC", 30], ["NVDA", 40], ["AMZN", 50]]
            ws.Range("A1:B6").AutoFilter(2, crit)
            ws.Range(rows).Insert()
            self.assertEqual(next(r for r in range(1, 14) if ws.Cells(r, 1).Value2 == "AAPL"), first, rows)
        self.assertEqual([ws.Cells(r, 1).Value2 for r in range(2, 6)], ["AAPL", None, None, "MSFT"])
        ws.AutoFilterMode = False

    def test_area_calls_over_a_filtered_list_and_arrays(self):
        # Excel 16 (2026-11-28), A1:E6 filtered on Qty > 15 (row 2 hidden): FillDown of A1:B2,D5:E6 goes ahead, Delete
        # of B2:B4,D2:D4 deletes the rows it shows once, EntireColumn.Insert over areas raises; beside an array in
        # G2:G4, Delete left of A1,C3,E5 deletes E5 before it raises on C3
        ws = self.ws
        data = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000], ["MSFT", 20, 2.25, None, 45001],
                ["TSMC", 30, 3, None, 45002], ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]

        def reset(filtered=True):
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = data
            if filtered:
                ws.Range("A1:E6").AutoFilter(2, ">15")

        reset()
        ws.Range("A1:B2,D5:E6").FillDown()
        reset()
        ws.Range("B2:B4,D2:D4").Delete()
        self.assertEqual([ws.Cells(r, 1).Value2 for r in (2, 3, 4)], ["AAPL", "NVDA", "AMZN"])
        reset()
        with self.assertRaises(yc.YcError):
            ws.Range("A1,C3,E5").EntireColumn.Insert()
        reset()
        ws.Range("D2:D6").Formula = "=B2*C2"
        ws.Range("C:E").Copy(ws.Range("H1"))  # the rows shown, closed up, formulas as values
        self.assertEqual([ws.Cells(r, 9).Formula for r in range(1, 7)], ["Total", "45", "90", "190", "250", ""])
        self.assertEqual(ws.Range("H2").Value2, 2.25)
        reset(filtered=False)
        ws.Range("G2:G4").FormulaArray = "=B2:B4*2"
        with self.assertRaises(yc.YcError):
            ws.Range("A1,C3,E5").Delete(-4159)
        self.assertIsNone(ws.Range("E5").Value2)
        self.assertEqual(ws.Range("C3").Value2, 2.25)

    def test_find_row_heights_remove_duplicates_and_cut_merges(self):
        # Excel 16 (2026-11-28, excel_diff's new calls over seven states)
        ws = self.ws
        data = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000], ["MSFT", 20, 2.25, None, 45001],
                ["TSMC", 30, 3, None, 45002], ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]

        def reset():
            for lo in list(ws.ListObjects):
                lo.Unlist()
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            if ws.ProtectContents:
                ws.Unprotect()
            ws.Cells.Clear()
            ws.Rows.RowHeight = 15
            ws.Range("A1:E6").Value = data
            ws.Range("D2:D6").Formula = "=B2*C2"

        # a new Find looks in formulas: D3's =B3*C3 before B4's 30
        reset()
        from yc import excel

        excel._last_find = None
        self.assertEqual(ws.Range("A1").Find("3").Address(), "$D$3")
        # a whole column's row height reads back; a filtered list keeps its hidden rows
        ws.Range("B:B").RowHeight = 30
        self.assertEqual(ws.Range("B:B").RowHeight, 30)
        reset()
        ws.Range("A1:E6").AutoFilter(2, ">15")
        ws.Range("B2:C3").RowHeight = 30
        self.assertTrue(ws.Rows(2).Hidden)
        self.assertIsNone(ws.Range("B2:C3").RowHeight)
        # RemoveDuplicates: refused on a protected sheet, across a table's edge and over cut merged cells
        reset()
        ws.Range("B:D").Locked = False
        ws.Protect()
        with self.assertRaises(yc.YcError):
            ws.Range("B2:C3").RemoveDuplicates(1, 2)
        reset()
        ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
        with self.assertRaises(yc.YcError):
            ws.Range("C2:C9").RemoveDuplicates(1, 2)
        reset()
        ws.Range("B3:C4").Merge()
        for call in (lambda: ws.Range("A1").RemoveDuplicates(1, 2), lambda: ws.Range("B2:C3").ClearFormats(),
                     lambda: setattr(ws.Range("B2:C3"), "FormulaArray", "=1+1"),
                     lambda: ws.Range("B2:C3").AutoFill(ws.Range("B2:C5"))):
            with self.assertRaises(yc.YcError):
                call()
        self.assertTrue(ws.Range("B3").MergeCells)
        # a link an area of the anchor
        reset()
        ws.Hyperlinks.Add(ws.Range("A1:B2,D4:E5"), "https://example.com/")
        self.assertEqual(ws.Hyperlinks.Count, 2)

    def test_hidden_and_merge_area_read_as_excel(self):
        # Excel 16 (2026-11-28): Hidden over lines whose first is shown reads False, whose first is hidden and the rest
        # not Null; MergeArea takes one cell or one merged cell whole
        ws = self.ws
        ws.Range("A1:E6").Value2 = 1
        ws.Rows(3).Hidden = True
        self.assertIs(ws.Range("2:3").EntireRow.Hidden, False)
        self.assertIsNone(ws.Range("3:4").EntireRow.Hidden)
        self.assertIs(ws.Range("3:3").EntireRow.Hidden, True)
        ws.Rows(3).Hidden = False
        ws.Range("B3:C4").Merge()
        self.assertEqual(ws.Range("C4").MergeArea.Address(), "$B$3:$C$4")
        self.assertEqual(ws.Range("B3:C4").MergeArea.Address(), "$B$3:$C$4")
        for rg in ("B2:C3", "A1:B2,D4:E5"):
            with self.assertRaises(yc.YcError, msg=rg):
                ws.Range(rg).MergeArea

    def test_validation_refuses_a_formula_that_gives_an_error(self):
        # Excel 16 (2026-11-28): Validation.Add and Modify refuse a formula that gives an error at the range's first
        # cell, of any type; a list takes a reference whatever its cell holds, but not through a name
        ws = self.ws
        ws.Range("N1").Formula = "=1/0"
        ws.Range("O1").Value2 = 3
        ws.Range("M2").Formula = "=1/0"
        self.ws.Parent.Names.Add("ErrCell", "=$N$1")
        refused = [(7, 1, "=1/0", None, "M1"), (7, 1, "=M1>N1", None, "M1"), (7, 1, "=M2>O1", None, "M2:M3"),
                   (1, 1, "1", "=1/0", "M1"), (1, 5, "=N1", None, "M1"), (3, 1, "=NA()", None, "M1"),
                   (3, 1, "=ErrCell", None, "M1"), (3, 1, "=N1*1", None, "M1"), (7, 1, "=XYZ1Q", None, "M1")]
        for t, op, f1, f2, at in refused:
            r = ws.Range(at)
            r.Validation.Delete()
            with self.assertRaises(yc.YcError, msg=f1):
                r.Validation.Add(t, 1, op, f1, f2)
        for t, op, f1, at in [(7, 1, "=ISERROR(N1)", "M1"), (7, 1, "=M1>O1", "M1:M2"), (3, 1, "=N1", "M1"),
                              (3, 1, "=OFFSET(N1,0,0)", "M1"), (3, 1, "a,b", "M1")]:
            r = ws.Range(at)
            r.Validation.Delete()
            r.Validation.Add(t, 1, op, f1)
            self.assertEqual(r.Validation.Formula1, f1)
        r = ws.Range("M1")
        r.Validation.Delete()
        r.Validation.Add(1, 1, 1, "1", "10")
        with self.assertRaises(yc.YcError):
            r.Validation.Modify(1, 1, 1, "=1/0", "10")
        self.assertEqual(r.Validation.Formula1, "1")


# FillDown measured in Excel 16 (2026-11-28) over A1:E6 with D2:D6 =B*C: R filters B > 15 (row 2 hidden), F filters
# B <> 30 (row 4 hidden), P has no filter, H hides row 3 by hand; rows 2 to 9 of A:E, as Formula reads them
MEASURED_FILLS = [
    ('R', 'B2:C3', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,10,1.5,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', 'B2:C4', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,20,2.25,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', 'B2:C6', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,20,2.25,=B4*C4,45002', 'NVDA,20,2.25,=B5*C5,45003', 'AMZN,20,2.25,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', 'C2:C9', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,2.25,=B4*C4,45002', 'NVDA,40,2.25,=B5*C5,45003', 'AMZN,50,2.25,=B6*C6,45004', ',,2.25,,', ',,2.25,,', ',,2.25,,']),
    ('R', 'B3:C5', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,20,2.25,=B4*C4,45002', 'NVDA,20,2.25,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', 'B1:C3', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,Qty,Price,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', '2:3', ['AAPL,10,1.5,=B2*C2,45000', 'AAPL,10,1.5,=B3*C3,45000', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', '2:6', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'MSFT,20,2.25,=B4*C4,45001', 'MSFT,20,2.25,=B5*C5,45001', 'MSFT,20,2.25,=B6*C6,45001', ',,,,', ',,,,', ',,,,']),
    ('R', 'B2:C3,E5', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', 'B2:B3,C2:C4', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,2.25,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', 'C2:C3,C5:C6', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,2.25,=B5*C5,45003', 'AMZN,50,2.25,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('R', 'C2:C7', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,2.25,=B4*C4,45002', 'NVDA,40,2.25,=B5*C5,45003', 'AMZN,50,2.25,=B6*C6,45004', ',,2.25,,', ',,,,', ',,,,']),
    ('R', 'C5:C8', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,4.75,=B6*C6,45004', ',,4.75,,', ',,4.75,,', ',,,,']),
    ('F', 'C2:C9', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,1.5,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,1.5,=B5*C5,45003', 'AMZN,50,1.5,=B6*C6,45004', ',,1.5,,', ',,1.5,,', ',,1.5,,']),
    ('F', 'C3:C5', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,2.25,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('F', 'C2:C4', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,1.5,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('F', 'C4:C6', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,4.75,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('F', '3:6', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'MSFT,20,2.25,=B5*C5,45001', 'MSFT,20,2.25,=B6*C6,45001', ',,,,', ',,,,', ',,,,']),
    ('F', 'C2:C3,C5:C6', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,1.5,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,1.5,=B5*C5,45003', 'AMZN,50,1.5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('P', 'B3:C3,E5', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('P', 'C3,C5', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,2.25,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('P', 'C3:C4,E5', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,2.25,=B3*C3,45001', 'TSMC,30,2.25,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('P', 'C3', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,1.5,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('H', 'C2:C6', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,1.5,=B3*C3,45001', 'TSMC,30,1.5,=B4*C4,45002', 'NVDA,40,1.5,=B5*C5,45003', 'AMZN,50,1.5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
    ('H', 'C2:C3', ['AAPL,10,1.5,=B2*C2,45000', 'MSFT,20,1.5,=B3*C3,45001', 'TSMC,30,3,=B4*C4,45002', 'NVDA,40,4.75,=B5*C5,45003', 'AMZN,50,5,=B6*C6,45004', ',,,,', ',,,,', ',,,,']),
]


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class FilteredFillTest(_Live):
    def test_fill_down_over_a_filter_acts_on_the_cells_it_shows(self):
        # a filtered list fills the cells it shows as areas of their own: one run of one row takes the row above,
        # several runs take the first row shown, areas follow the per-column rule; rows hidden by hand get it all
        ws = self.ws
        data = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000], ["MSFT", 20, 2.25, None, 45001],
                ["TSMC", 30, 3, None, 45002], ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]
        bad = []
        for mode, rg, rows in MEASURED_FILLS:
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            ws.Rows.Hidden = False
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = data
            for r in range(2, 7):
                ws.Range(f"D{r}").Formula = f"=B{r}*C{r}"
            if mode == "R":
                ws.Range("A1:E6").AutoFilter(2, ">15")
            elif mode == "F":
                ws.Range("A1:E6").AutoFilter(2, "<>30")
            elif mode == "H":
                ws.Rows(3).Hidden = True
            ws.Range(rg).FillDown()
            got = [",".join(str(ws.Cells(r, c).Formula or "") for c in range(1, 6)) for r in range(2, 10)]
            if got != rows:
                bad.append((mode, rg, [(i + 2, g, e) for i, (g, e) in enumerate(zip(got, rows)) if g != e]))
        self.assertEqual(bad, [])


# fills over several areas measured in Excel 16 (2026-11-28), A1:E6 holding r*10+c: D, R, U, L for FillDown, Right,
# Up, Left; whether it went through, and rows 1 to 6 after
MEASURED_AREA_FILLS = [
    ('D', 'A1:E1,A3:E3', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'A1:B1,A3:B3', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:C2,B4:C4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,22,23,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'C2,C4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,23,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'C2:C3,C5', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,23,34,35', '41,42,43,44,45', '51,52,23,54,55', '61,62,63,64,65']),
    ('D', 'B2:C2,B4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2,B4:C4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:C3,B5:C6', True, ['11,12,13,14,15', '21,22,23,24,25', '31,22,23,34,35', '41,42,43,44,45', '51,22,23,54,55', '61,22,23,64,65']),
    ('D', 'A1:A2,C1:C2', True, ['11,12,13,14,15', '11,22,13,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:C2,D4:E4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:C2,C4:D4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', '1:1,3:3', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B:B,D:D', True, ['11,12,13,14,15', '21,12,23,14,25', '31,12,33,14,35', '41,12,43,14,45', '51,12,53,14,55', '61,12,63,14,65']),
    ('D', 'B2:C2,B4:C4,E6', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:C2,E3,B4:C4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2,C4,B6', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'C2,C4,D6', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'A1:B1,A3:B4', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'A1:B2,A4:B4', True, ['11,12,13,14,15', '11,12,23,24,25', '31,32,33,34,35', '11,12,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'A1,A3', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B1,B3', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:B3,B5,B7:B8', True, ['11,12,13,14,15', '21,22,23,24,25', '31,22,33,34,35', '41,42,43,44,45', '51,22,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:C3,B5', True, ['11,12,13,14,15', '21,22,23,24,25', '31,22,23,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:B4,C2:C4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,22,23,34,35', '41,22,23,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'B2:C3,B5:B6', True, ['11,12,13,14,15', '21,22,23,24,25', '31,22,23,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,52,63,64,65']),
    ('D', 'A1:B1,C3', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('D', 'A1:B1,C3:C4', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('R', 'B2:B3,D2:D3', True, ['11,12,13,14,15', '21,22,23,22,25', '31,32,33,32,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('R', 'B2:B3,D2', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('R', 'A1:A2,C1:C2', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('R', 'A2,A4', False, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('R', 'B2,B4:C4', True, ['11,12,13,14,15', '21,22,23,24,25', '31,32,33,34,35', '41,42,42,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('R', 'B2:C2,B4:C4', True, ['11,12,13,14,15', '21,22,22,24,25', '31,32,33,34,35', '41,42,42,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('U', 'B2:C3,B5:C6', True, ['11,12,13,14,15', '21,62,63,24,25', '31,62,63,34,35', '41,42,43,44,45', '51,62,63,54,55', '61,62,63,64,65']),
    ('U', 'C2,C4', True, ['11,12,13,14,15', '21,22,43,24,25', '31,32,33,34,35', '41,42,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
    ('L', 'B2:C2,B4:C4', True, ['11,12,13,14,15', '21,23,23,24,25', '31,32,33,34,35', '41,43,43,44,45', '51,52,53,54,55', '61,62,63,64,65']),
]


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class AreaFillTest(_Live):
    def test_fills_over_several_areas_as_excel(self):
        ws = self.ws
        bad = []
        for mode, rg, ok, rows in MEASURED_AREA_FILLS:
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
            r = ws.Range(rg)
            try:
                {"D": r.FillDown, "R": r.FillRight, "U": r.FillUp, "L": r.FillLeft}[mode]()
                went = True
            except yc.YcError:
                went = False
            got = [",".join(str(int(ws.Cells(y, x).Value2)) for x in range(1, 6)) for y in range(1, 7)]
            if went != ok or got != rows:
                bad.append((mode, rg, went, [(i + 1, g, e) for i, (g, e) in enumerate(zip(got, rows)) if g != e]))
        self.assertEqual(bad, [])


# operations over ranges about a table in A1:E6 (A8:E9 below it holding 5), measured in Excel 16 (2026-11-28): the
# range, the operation, whether it went through, the table's range after
MEASURED_TABLE_EDGES = [
    ('E1:E9', 'filldown', True, 'A1:E9'),
    ('E1:E9', 'fillright', False, 'A1:E6'),
    ('E1:E9', 'fillup', True, 'A1:E6'),
    ('E1:E9', 'fillleft', True, 'A1:E6'),
    ('E1:E9', 'sort', False, 'A1:E6'),
    ('E1:E9', 'autofilter', False, 'A1:E6'),
    ('E1:E9', 'delup', False, 'A1:E6'),
    ('E1:E9', 'delleft', False, 'A1:E6'),
    ('E1:E9', 'insdown', False, 'A1:E6'),
    ('E1:E9', 'insright', False, 'A1:E6'),
    ('E1:E9', 'clear', True, 'A1:E6'),
    ('E1:E9', 'merge', False, 'A1:E6'),
    ('A5:E8', 'filldown', True, 'A1:E8'),
    ('A5:E8', 'fillright', False, 'A1:E6'),
    ('A5:E8', 'fillleft', False, 'A1:E6'),
    ('A5:E8', 'sort', False, 'A1:E6'),
    ('A5:E8', 'autofilter', False, 'A1:E6'),
    ('A5:E8', 'delup', False, 'A1:E6'),
    ('A5:E8', 'delleft', False, 'A1:E6'),
    ('A5:E8', 'insdown', True, 'A1:E10'),
    ('A5:E8', 'insright', False, 'A1:E6'),
    ('A5:E8', 'clear', True, 'A1:E6'),
    ('A5:E8', 'merge', False, 'A1:E6'),
    ('D2:F3', 'filldown', True, 'A1:E6'),
    ('D2:F3', 'fillright', True, 'A1:F6'),
    ('D2:F3', 'fillup', True, 'A1:E6'),
    ('D2:F3', 'fillleft', True, 'A1:E6'),
    ('D2:F3', 'sort', False, 'A1:E6'),
    ('D2:F3', 'autofilter', False, 'A1:E6'),
    ('D2:F3', 'delup', False, 'A1:E6'),
    ('D2:F3', 'delleft', False, 'A1:E6'),
    ('D2:F3', 'insdown', False, 'A1:E6'),
    ('D2:F3', 'insright', False, 'A1:E6'),
    ('D2:F3', 'clear', True, 'A1:E6'),
    ('D2:F3', 'merge', False, 'A1:E6'),
    ('B2:C3', 'filldown', True, 'A1:E6'),
    ('B2:C3', 'fillright', True, 'A1:E6'),
    ('B2:C3', 'fillup', True, 'A1:E6'),
    ('B2:C3', 'fillleft', True, 'A1:E6'),
    ('B2:C3', 'sort', True, 'A1:E6'),
    ('B2:C3', 'autofilter', True, 'A1:E6'),
    ('B2:C3', 'delup', True, 'A1:E4'),
    ('B2:C3', 'delleft', True, 'A1:C6'),
    ('B2:C3', 'insdown', False, 'A1:E6'),
    ('B2:C3', 'insright', False, 'A1:E6'),
    ('B2:C3', 'clear', True, 'A1:E6'),
    ('B2:C3', 'merge', False, 'A1:E6'),
    ('B7:C9', 'filldown', True, 'A1:E6'),
    ('B7:C9', 'fillright', True, 'A1:E6'),
    ('B7:C9', 'fillup', True, 'A1:E6'),
    ('B7:C9', 'fillleft', True, 'A1:E6'),
    ('B7:C9', 'sort', True, 'A1:E6'),
    ('B7:C9', 'autofilter', True, 'A1:E6'),
    ('B7:C9', 'delup', True, 'A1:E6'),
    ('B7:C9', 'delleft', True, 'A1:E6'),
    ('B7:C9', 'insdown', True, 'A1:E6'),
    ('B7:C9', 'insright', True, 'A1:E6'),
    ('B7:C9', 'clear', True, 'A1:E6'),
    ('B7:C9', 'merge', True, 'A1:E6'),
    ('A1:E6', 'filldown', True, 'A1:E6'),
    ('A1:E6', 'fillright', True, 'A1:E6'),
    ('A1:E6', 'fillup', True, 'A1:E6'),
    ('A1:E6', 'fillleft', True, 'A1:E6'),
    ('A1:E6', 'sort', True, 'A1:E6'),
    ('A1:E6', 'autofilter', True, 'A1:E6'),
    ('A1:E6', 'delup', True, 'none'),
    ('A1:E6', 'delleft', True, 'none'),
    ('A1:E6', 'insdown', True, 'A7:E12'),
    ('A1:E6', 'insright', True, 'F1:J6'),
    ('A1:E6', 'clear', True, 'none'),
    ('A1:E6', 'merge', False, 'A1:E6'),
    ('A2:E6', 'filldown', True, 'A1:E6'),
    ('A2:E6', 'fillright', True, 'A1:E6'),
    ('A2:E6', 'fillup', True, 'A1:E6'),
    ('A2:E6', 'fillleft', True, 'A1:E6'),
    ('A2:E6', 'sort', True, 'A1:E6'),
    ('A2:E6', 'autofilter', True, 'A1:E6'),
    ('A2:E6', 'delup', True, 'A1:E2'),
    ('A2:E6', 'delleft', True, 'none'),
    ('A2:E6', 'insdown', True, 'A1:E11'),
    ('A2:E6', 'insright', False, 'A1:E6'),
    ('A2:E6', 'clear', True, 'A1:E6'),
    ('A2:E6', 'merge', False, 'A1:E6'),
    ('B1:B6', 'filldown', True, 'A1:E6'),
    ('B1:B6', 'fillright', True, 'A1:E6'),
    ('B1:B6', 'fillup', True, 'A1:E6'),
    ('B1:B6', 'fillleft', True, 'A1:E6'),
    ('B1:B6', 'sort', True, 'A1:E6'),
    ('B1:B6', 'autofilter', True, 'A1:E6'),
    ('B1:B6', 'delleft', True, 'A1:D6'),
    ('B1:B6', 'insdown', False, 'A1:E6'),
    ('B1:B6', 'insright', True, 'A1:F6'),
    ('B1:B6', 'clear', True, 'A1:E6'),
    ('B1:B6', 'merge', False, 'A1:E6'),
    ('F1:F6', 'filldown', True, 'A1:E6'),
    ('F1:F6', 'fillright', True, 'A1:F6'),
    ('F1:F6', 'fillup', True, 'A1:E6'),
    ('F1:F6', 'fillleft', True, 'A1:E6'),
    ('F1:F6', 'sort', True, 'A1:E6'),
    ('F1:F6', 'autofilter', True, 'A1:E6'),
    ('F1:F6', 'delup', True, 'A1:E6'),
    ('F1:F6', 'delleft', True, 'A1:E6'),
    ('F1:F6', 'insdown', True, 'A1:E6'),
    ('F1:F6', 'insright', True, 'A1:E6'),
    ('F1:F6', 'clear', True, 'A1:E6'),
    ('F1:F6', 'merge', True, 'A1:E6'),
    ('A6:E7', 'filldown', True, 'A1:E7'),
    ('A6:E7', 'fillright', False, 'A1:E6'),
    ('A6:E7', 'fillup', True, 'A1:E6'),
    ('A6:E7', 'fillleft', False, 'A1:E6'),
    ('A6:E7', 'sort', False, 'A1:E6'),
    ('A6:E7', 'autofilter', False, 'A1:E6'),
    ('A6:E7', 'delup', False, 'A1:E6'),
    ('A6:E7', 'delleft', False, 'A1:E6'),
    ('A6:E7', 'insdown', True, 'A1:E8'),
    ('A6:E7', 'insright', False, 'A1:E6'),
    ('A6:E7', 'clear', True, 'A1:E6'),
    ('A6:E7', 'merge', False, 'A1:E6'),
]


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class TableEdgeTest(_Live):
    def test_operations_across_a_tables_edge_as_excel(self):
        ws = self.ws
        data = [[f"h{c}" for c in range(1, 6)]] + [[float((r * 7 + c * 3) % 11) for c in range(1, 6)] for r in range(2, 7)]
        got = []
        for rg, op, _, _ in MEASURED_TABLE_EDGES:
            for lo in list(ws.ListObjects):
                lo.Unlist()
            ws.Cells.Clear()
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            ws.Range("A1:E6").Value = data
            ws.Range("A8:E9").Value2 = 5
            ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
            x = ws.Range(rg)
            act = {"filldown": x.FillDown, "fillright": x.FillRight, "fillup": x.FillUp, "fillleft": x.FillLeft,
                   "sort": lambda: x.Sort(x.Cells(1, 1)), "autofilter": lambda: x.AutoFilter(), "delup": lambda: x.Delete(-4162),
                   "delleft": lambda: x.Delete(-4159), "insdown": lambda: x.Insert(-4121), "insright": lambda: x.Insert(-4161),
                   "clear": x.ClearContents, "merge": x.Merge}[op]
            try:
                act()
                ok = True
            except yc.YcError:
                ok = False
            got.append((rg, op, ok, ws.ListObjects(1).Range.Address(False, False) if ws.ListObjects.Count else "none"))
        bad = [(g, e) for g, e in zip(got, MEASURED_TABLE_EDGES) if g != e]
        self.assertEqual(bad, [])

    def test_cells_deleted_in_a_table_over_areas_and_its_header(self):
        # Excel 16 (measured 2026-11-28), a table in A1:E6: U up, L left, N Delete(); whether it went through, the
        # table after
        measured = [("B2,B4", "U", True, "A1:E4"), ("B2,D4", "U", True, "A1:E4"), ("B2:B3,D5", "U", True, "A1:E3"),
                    ("B2:B4,D2:D4", "U", False, "A1:E6"), ("B2,D2", "U", False, "A1:E6"), ("B3:C3,B5:C5", "U", True, "A1:E4"),
                    ("B2,B4", "L", False, "A1:E6"), ("B2,D4", "L", False, "A1:E6"), ("B2:B4,D2:D4", "L", False, "A1:E6"),
                    ("B2,B4", "N", True, "A1:E4"), ("A1,C3,E5", "U", False, "A1:E6"), ("A1", "L", False, "A1:E6"),
                    ("A1:A6", "L", True, "A1:D6"), ("A1:A3", "L", False, "A1:E6"), ("B1", "L", False, "A1:E6"),
                    ("A2", "L", True, "A1:D6"), ("A1:E1", "L", False, "A1:E6"), ("B1", "U", False, "A1:E6")]
        ws = self.ws
        got = []
        for rg, how, _, _ in measured:
            for lo in list(ws.ListObjects):
                lo.Unlist()
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[f"h{c}" if r == 1 else r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
            ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
            x = ws.Range(rg)
            try:
                {"U": lambda: x.Delete(-4162), "L": lambda: x.Delete(-4159), "N": x.Delete}[how]()
                ok = True
            except yc.YcError:
                ok = False
            got.append((rg, how, ok, ws.ListObjects(1).Range.Address(False, False) if ws.ListObjects.Count else "none"))
        self.assertEqual([(g, e) for g, e in zip(got, measured) if g != e], [])


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class FreshReadsTailTest(_Live):
    def test_reads_right_after_a_formula_is_written_see_its_value(self):
        # Excel's object model calculates after each write: DisplayFormat and a DataFrame read right after a formula is
        # written see its value (they read it uncalculated: empty, and the rule not applied)
        import yc.data as data

        ws = self.ws
        ws.Range("A1:B1").Value = [["x", "y"]]
        for i in range(5):
            ws.Range("A2").Value = i
            ws.Range("B2").Formula = "=A2*10"
            self.assertEqual(data.read_range(ws.Range("A1:B2"), pandas=False)["y"][0], i * 10)
            ws.Range("C1").Formula = f"=A2+{i}"
            ws.Range("C1").FormatConditions.Delete()
            ws.Range("C1").FormatConditions.Add(1, 3, f"={2 * i}").Interior.Color = 255
            self.assertEqual(ws.Range("C1").DisplayFormat.Interior.Color, 255)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class WritablePropertiesTailTest(_Live):
    def test_properties_excel_sets_are_set(self):
        # each property Excel's type library lists with put has a setter (scripts/check_excel_parity.py checks); these
        # had none and a macro setting them raised
        from yc import excel

        ws = self.ws
        ws.Range("A1:C2").Value = [[1, 2, 3], [4, 5, 6]]
        ws.Range("E1:F2").Value = [[3, 2], [1, 9]]
        g = ws.Range("D1:D2").SparklineGroups.Add(1, f"{ws.Name}!A1:C2")
        g.SourceData = f"{ws.Name}!E1:F2"
        self.assertIn("E1:F1", g.SourceData)
        g.Location = ws.Range("H1:H2")
        self.assertEqual(g.Location.Address(False, False), "H1:H2")
        ws.Scenarios().Add("Base", ws.Range("A1"), [1], "first")
        sc = ws.Scenarios("Base")
        sc.Comment = "edited"
        sc.Name = "Bull"
        self.assertEqual((ws.Scenarios(1).Name, ws.Scenarios(1).Comment, ws.Scenarios().Count), ("Bull", "edited", 1))
        ws.HPageBreaks.Add(ws.Range("A10"))
        pb = ws.HPageBreaks(1)
        pb.Location = ws.Range("A15")
        self.assertEqual([b.Location.Row for b in ws.HPageBreaks if b.Type == excel.xlPageBreakManual], [15])
        ws.Range("J1:K4").Value = [["Side", "Qty"], ["Buy", 1], ["Sell", 2], ["Buy", 3]]
        pc = excel.ActiveWorkbook.PivotCaches().Create(excel.xlDatabase, f"{ws.Name}!J1:K3")
        pt = pc.CreatePivotTable(f"{ws.Name}!M1", f"PT{ws.Name}")
        pt.PivotCache().SourceData = f"{ws.Name}!J1:K4"
        self.assertIn("R4C11", pt.SourceData)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class GoToSpecialTailTest(_Live):
    def test_a_multi_area_select_makes_the_first_area_active(self):
        # Excel 16, measured 2026-11-28: Range("B2,D5").Select is "$B$2,$D$5" with B2 active, D5:E6,A1:B2 keeps its
        # order with D5 active, E6.Activate in A1:B2,D5:E6 keeps the order, and SpecialCells(...).Select is as Select
        from yc import excel

        ws = self.ws
        ws.Range("B2,D5").Select()
        self.assertEqual((excel.Selection.Address(False, False), excel.ActiveCell.Address(False, False)), ("B2,D5", "B2"))
        ws.Range("D5:E6,A1:B2").Select()
        self.assertEqual((excel.Selection.Address(False, False), excel.ActiveCell.Address(False, False)), ("D5:E6,A1:B2", "D5"))
        ws.Range("A1:B2,D5:E6").Select()
        ws.Range("E6").Activate()
        self.assertEqual((excel.Selection.Address(False, False), excel.ActiveCell.Address(False, False)), ("A1:B2,D5:E6", "E6"))
        ws.Range("B2").AddComment("n")
        ws.Range("D5").AddComment("m")
        ws.Range("A1").SpecialCells(-4144).Select()
        self.assertEqual((excel.Selection.Address(False, False), excel.ActiveCell.Address(False, False)), ("B2,D5", "B2"))

    def test_same_validation_takes_every_rule_with_the_same_settings(self):
        # Excel 16, measured 2026-11-28: the same list added to G1:G3 and G8 is one rule; another input message or
        # "a, b" isn't; =A6>0 in J6 is J1's =A1>0
        ws = self.ws
        ws.Range("G1:G3").Validation.Add(3, 1, 1, "a,b")
        ws.Range("G6").Validation.Add(3, 1, 1, "a,b")
        ws.Range("G6").Validation.InputMessage = "pick"
        ws.Range("G8").Validation.Add(3, 1, 1, "a,b")
        ws.Range("G10").Validation.Add(3, 1, 1, "a, b")
        ws.Range("J1:J3").Validation.Add(7, 1, 1, "=A1>0")
        ws.Range("J6").Validation.Add(7, 1, 1, "=A6>0")
        ws.Range("J8").Validation.Add(7, 1, 1, "=A1>0")
        self.assertEqual(ws.Range("G2").SpecialCells(-4175).Address(False, False), "G1:G3,G8")
        self.assertEqual(ws.Range("J2").SpecialCells(-4175).Address(False, False), "J1:J3,J6")


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class PivotTailTest(_Live):
    ROWS = [["Region", "Product", "Sales", "Num"], ["East", "P1", 10, 5], ["West", "P2", 20, 15], ["East", "P2", 30, 25],
            ["North", "P1", 40, 35], ["West", "P1", 50, 45], ["North", "P2", 60, 55], ["East", "P1", 70, 65], ["West", "P2", 80, 75]]

    def pivot(self, dest, rows=("Region",), cols=(), pages=()):
        from yc import excel

        self.ws.Range("M1:P9").Value = self.ROWS
        pc = excel.ActiveWorkbook.PivotCaches().Create(excel.xlDatabase, f"{self.ws.Name}!M1:P9")
        pt = pc.CreatePivotTable(f"{self.ws.Name}!{dest}", f"PT{self.ws.Name}")
        for f in rows:
            pt.PivotFields(f).Orientation = excel.xlRowField
        for f in cols:
            pt.PivotFields(f).Orientation = excel.xlColumnField
        for f in pages:
            pt.PivotFields(f).Orientation = excel.xlPageField
        pt.AddDataField(pt.PivotFields("Sales"), "Sum of Sales", excel.xlSum)
        return pt

    @staticmethod
    def tr(pt):
        return pt.TableRange1.Address(False, False) + " | " + pt.TableRange2.Address(False, False)

    def test_filters_go_above_the_body(self):
        from yc import excel

        pt = self.pivot("A3")
        self.assertEqual(self.tr(pt), "A3:B7 | A3:B7")
        pt.PivotFields("Product").Orientation = excel.xlPageField
        self.assertEqual(self.tr(pt), "A3:B7 | A1:B7")  # Excel; the body moved to A5 before
        pt.PivotFields("Num").Orientation = excel.xlPageField
        self.assertEqual(self.tr(pt), "A4:B8 | A1:B8")
        pt.PivotFields("Product").Orientation = excel.xlHidden
        self.assertEqual(self.tr(pt), "A4:B8 | A2:B8")
        pt.PivotFields("Num").Orientation = excel.xlHidden
        self.assertEqual(self.tr(pt), "A4:B8 | A4:B8")
        pt.PivotFields("Product").Orientation = excel.xlPageField
        pt.Location = f"{self.ws.Name}!$F$10"
        self.assertEqual(self.tr(pt), "F10:G14 | F8:G14")

    def test_field_data_and_label_ranges(self):
        pt = self.pivot("A3", cols=("Product",), pages=("Num",))
        self.assertEqual(self.tr(pt), "A3:D8 | A1:D8")

        def both(f):
            return f.DataRange.Address(False, False), f.LabelRange.Address(False, False)

        self.assertEqual(both(pt.PivotFields("Region")), ("A5:A7", "A4"))
        self.assertEqual(both(pt.PivotFields("Product")), ("B4:C4", "B3"))
        self.assertEqual(both(pt.PivotFields("Num")), ("B1", "A1"))
        self.assertEqual(both(pt.DataFields(1)), ("B5:C7", "A3"))

    def test_field_ranges_with_two_row_fields(self):
        from yc import excel

        pt = self.pivot("A3", rows=("Region", "Product"))
        self.assertEqual(pt.PivotFields("Product").DataRange.Address(False, False), "A4:A12")
        self.assertEqual(pt.PivotFields("Product").LabelRange.Address(False, False), "A3")
        self.assertEqual(pt.DataFields(1).DataRange.Address(False, False), "B4:B12")
        self.assertEqual(pt.DataFields(1).LabelRange.Address(False, False), "B3")
        pt.RowAxisLayout(excel.xlTabularRow)
        self.assertEqual(pt.PivotFields("Product").DataRange.Address(False, False), "B4:B12")
        self.assertEqual(pt.PivotFields("Product").LabelRange.Address(False, False), "B3")

    def test_range_group_on_a_label_groups_its_field(self):
        pt = self.pivot("A3", rows=("Num",))
        pt.PivotFields("Num").DataRange.Cells(2).Group(0, 100, 20)  # as a recorded macro writes it
        names = [i.Name for i in pt.PivotFields("Num").PivotItems()]
        for n in ("0-19", "20-39", "40-59", "60-79"):
            self.assertIn(n, names)
        self.assertEqual(self.ws.Range("A4").Value2, "0-19")


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class FunctionArgumentsSizeTest(_Live):
    def test_function_arguments_keeps_its_size_as_boxes_are_added(self):
        # Shift+F3 on =SUM(A1,B1): the box for number3 comes a frame later, and the dialog, sized when it opened,
        # grew a scroll bar (chaos seed 8150); Excel's dialog keeps one size, five boxes and the rest scrolling
        from yc import ui

        for f in ("=SUM(A1,B1)", "=MAX(1,2,3,4,5,6,7)", "=ABS(1)"):
            self.ws.Range("C3").Formula = f
            self.conn.request("ui.input", {"script": "m:2,2|g:C3|w:2|k:s-F3|w:8"})
            self.assertEqual(ui.state().get("dialog_title") or "Function Arguments", "Function Arguments")
            self.assertNotIn("Function Arguments", ui.state().get("clipped_windows") or [], f)
            self.conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3"})


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class SelectAllFromAnEmptyCellTest(_Live):
    def test_ctrl_a_from_an_empty_cell_beside_data(self):
        # Excel 16 (measured 2026-11-28 by keys posted to its sheet window): an empty cell on its region's last row or
        # column takes the whole sheet, one inside it or on its first row or column takes the region
        from yc import excel

        ws = self.ws
        ws.Range("A1:E6").Value2 = 1
        ws.Range("H1:H3").Value2 = 2
        ws.Range("A10").Value2 = 3
        ws.Range("C12").Value2 = 4
        cases = {"F1": "1:1048576", "A7": "1:1048576", "D12": "1:1048576", "I2": "1:1048576", "B13": "1:1048576",
                 "B11": "A10:C12", "C11": "C11:C12", "G2": "G1:H3", "A9": "A9:A10", "C3": "A1:E6"}
        got = {}
        for cell in cases:
            self.conn.request("ui.input", {"script": f"m:2,2|g:{cell}|w:2|k:c-A|w:3"})
            got[cell] = excel.Selection.Address(False, False)
        self.assertEqual(got, cases)
        # pressed again: on the region's first row or column it stays, inside or beside data cells it goes on
        twice = {"C11": "C11:C12", "G2": "G1:H3", "A9": "A9:A10", "B11": "1:1048576", "C3": "1:1048576"}
        got = {}
        for cell in twice:
            self.conn.request("ui.input", {"script": f"m:2,2|g:{cell}|w:2|k:c-A|w:2|k:c-A|w:3"})
            got[cell] = excel.Selection.Address(False, False)
        self.assertEqual(got, twice)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class KeysAroundAMergedCellTest(_Live):
    def test_active_cell_and_whole_lines_through_a_merged_cell(self):
        # Excel 16 (measured 2026-11-28 by keys posted to its sheet window), B3:C4 merged: going to C4 makes B3 the
        # active cell, so the keys go on from it; Shift+Space and Ctrl+Space take the lines the merged cell spans
        from yc import excel

        ws = self.ws
        ws.Range("A1:E6").Value2 = 1
        ws.Range("B3:C4").Merge()
        cases = [("C4", "", "B3:C4", "B3"), ("C4", "k:RightArrow", "D3", "D3"), ("C4", "k:Home", "A3", "A3"),
                 ("C4", "k:s-RightArrow", "B3:D4", "B3"), ("C4", "k:s-DownArrow", "B3:C5", "B3"),
                 ("A4", "k:s-Space", "3:4", "A4"), ("E3", "k:s-Space", "3:4", "E3"), ("E2", "k:s-Space", "2:2", "E2"),
                 ("B6", "k:c-Space", "B:C", "B6"), ("D6", "k:c-Space", "D:D", "D6")]
        got = []
        for start, keys, _, _ in cases:
            self.conn.request("ui.input", {"script": f"m:2,2|g:{start}|w:3" + (f"|{keys}|w:3" if keys else "")})
            got.append((start, keys, excel.Selection.Address(False, False), excel.ActiveCell.Address(False, False)))
        self.assertEqual(got, cases)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class KeysFromAHiddenCellTest(_Live):
    def test_enter_and_tab_leave_a_hidden_active_cell(self):
        # Excel 16 (measured 2026-11-28, each case in a fresh Excel): from A3 in hidden row 3 or C4 in hidden column C,
        # Enter, Shift+Enter, Tab and Shift+Tab move nothing; the arrows go on (A3, Right, Right is D3)
        from yc import excel

        ws = self.ws
        ws.Range("A1:E6").Value2 = 1
        ws.Rows(3).Hidden = True
        ws.Columns(3).Hidden = True
        cases = [("A3", "k:Enter", "A3"), ("A3", "k:Tab", "A3"), ("A3", "k:s-Enter", "A3"), ("E3", "k:s-Tab", "E3"),
                 ("C4", "k:Enter", "C4"), ("C4", "k:Tab", "C4"), ("A3", "k:RightArrow|w:2|k:RightArrow", "D3"),
                 ("B2", "k:Enter", "B4"), ("D2", "k:Enter", "D4")]
        got = []
        for start, keys, _ in cases:
            self.conn.request("ui.input", {"script": f"m:2,2|g:{start}|w:3|{keys}|w:3"})
            got.append((start, keys, excel.ActiveCell.Address(False, False)))
        self.assertEqual(got, cases)


# Ctrl+D (D) and Ctrl+R (R) measured in Excel 16 by keys (2026-11-29), A1:E6 holding r*10+c and D2:D6 =B2*2; F: an
# AutoFilter hides row 2, H: row 2 hidden by hand; rows 1 to 6 after (formulas as Range.Formula reads them)
MEASURED_FILL_KEYS = [
    ('F', 'B2:C3', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'B2:C3', 'R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,32,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'B2:C4', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,33,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'B2:C4', 'R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,32,=B3*2,35', '41,42,42,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'C2:C9', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,33,=B4*2,45', '51,52,33,=B5*2,55', '61,62,33,=B6*2,65']),
    ('F', 'C2:C9', 'R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,32,=B3*2,35', '41,42,42,=B4*2,45', '51,52,52,=B5*2,55', '61,62,62,=B6*2,65']),
    ('F', 'B3:B5', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,32,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'B3:B5', 'R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,31,33,=B3*2,35', '41,41,43,=B4*2,45', '51,51,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'A2:E2', 'D', ['11,12,13,14,15', '11,12,13,14,15', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'A2:E2', 'R', ['11,12,13,14,15', '21,21,21,21,21', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'B2:D4', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,33,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'B2:D4', 'R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,32,32,35', '41,42,42,42,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'C3:E3', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,=B3*2,25', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('F', 'C3:E3', 'R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,33,33', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'B2:C3', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'B2:C3', 'R', ['11,12,13,14,15', '21,22,22,=B2*2,25', '31,32,32,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'B2:C4', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,22,23,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'B2:C4', 'R', ['11,12,13,14,15', '21,22,22,=B2*2,25', '31,32,32,=B3*2,35', '41,42,42,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'C2:C9', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,23,=B4*2,45', '51,52,23,=B5*2,55', '61,62,23,=B6*2,65']),
    ('H', 'C2:C9', 'R', ['11,12,13,14,15', '21,22,22,=B2*2,25', '31,32,32,=B3*2,35', '41,42,42,=B4*2,45', '51,52,52,=B5*2,55', '61,62,62,=B6*2,65']),
    ('H', 'B3:B5', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,32,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'B3:B5', 'R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,31,33,=B3*2,35', '41,41,43,=B4*2,45', '51,51,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'A2:E2', 'D', ['11,12,13,14,15', '11,12,13,14,15', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'A2:E2', 'R', ['11,12,13,14,15', '21,21,21,21,21', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'B2:D4', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,22,23,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'B2:D4', 'R', ['11,12,13,14,15', '21,22,22,22,25', '31,32,32,32,35', '41,42,42,42,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'C3:E3', 'D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,=B3*2,25', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('H', 'C3:E3', 'R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,33,33', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
]


# Ctrl+D (D) and Ctrl+R (R) measured in Excel 16 by keys (2026-11-29), A1:E6 holding r*10+c and D2:D6 =B2*2: a
# table over A1:E6 (headers h1 to h5), B3:C4 merged, B3:C4 and B5:C6, B3:C4 and D3:E4; whether Excel said why it
# refused, and rows 1 to 6 over A:G after
MEASURED_FILL_KEYS_OBJECTS = [
    ('table', 'B2:C3', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'B2:C3', 'R', False, ['h1,h2,h3,h4,h5', '21,22,22,=B2*2,25', '31,32,32,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'B2:C4', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,22,23,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'B2:C4', 'R', False, ['h1,h2,h3,h4,h5', '21,22,22,=B2*2,25', '31,32,32,=B3*2,35', '41,42,42,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'C2:C9', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,23,=B4*2,45', '51,52,23,=B5*2,55', '61,62,23,=B6*2,65']),
    ('table', 'C2:C9', 'R', True, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'B3:B5', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,32,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'B3:B5', 'R', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,31,33,=B3*2,35', '41,41,43,=B4*2,45', '51,51,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'A2:E2', 'D', False, ['h1,h2,h3,h4,h5', 'h1,h2,h3,h4,h5', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'A2:E2', 'R', False, ['h1,h2,h3,h4,h5', '21,21,21,21,21', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'B2:D4', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,22,23,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'B2:D4', 'R', False, ['h1,h2,h3,h4,h5', '21,22,22,22,25', '31,32,32,32,35', '41,42,42,42,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'C3:E3', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,23,=B3*2,25', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'C3:E3', 'R', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,33,33', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'B4:C6', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,42,43,=B5*2,55', '61,42,43,=B6*2,65']),
    ('table', 'B4:C6', 'R', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,42,=B4*2,45', '51,52,52,=B5*2,55', '61,62,62,=B6*2,65']),
    ('table', 'A5:B7', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '51,52,63,=B6*2,65']),
    ('table', 'A5:B7', 'R', True, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'E2:F4', 'D', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,25', '41,42,43,=B4*2,25', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('table', 'E2:F4', 'R', False, ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B2:C3', 'D', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,22,23,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B2:C3', 'R', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B2:C4', 'D', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,22,23,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B2:C4', 'R', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'C2:C9', 'D', True, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'C2:C9', 'R', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B3:B5', 'D', True, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B3:B5', 'R', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'A2:E2', 'D', False, ['11,12,13,14,15', '11,12,13,14,15', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'A2:E2', 'R', False, ['11,12,13,14,15', '21,21,21,21,21', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B2:D4', 'D', True, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B2:D4', 'R', True, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'C3:E3', 'D', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'C3:E3', 'R', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,32,', '41,,,,', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B4:C6', 'D', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,32,,=B5*2,55', '61,,,=B6*2,65']),
    ('merged', 'B4:C6', 'R', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'A5:B7', 'D', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '51,52,63,=B6*2,65']),
    ('merged', 'A5:B7', 'R', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,51,53,=B5*2,55', '61,61,63,=B6*2,65']),
    ('merged', 'E2:F4', 'D', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,25', '41,,,=B4*2,25', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'E2:F4', 'R', False, ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65']),
    ('merged', 'B3', 'D', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged', 'B3', 'R', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged', 'C4', 'D', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged', 'C4', 'R', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged2', 'B3:C6', 'D', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,32,,=B5*2,55,,', '61,,,=B6*2,65,,']),
    ('merged2', 'B3:C6', 'R', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,,=B5*2,55,,', '61,,,=B6*2,65,,']),
    ('merged2', 'B3:C8', 'D', True, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,,=B5*2,55,,', '61,,,=B6*2,65,,']),
    ('merged2', 'B3:C8', 'R', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,,=B5*2,55,,', '61,,,=B6*2,65,,']),
    ('merged2', 'B2:C6', 'D', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,22,23,=B3*2,35,,', '41,22,23,=B4*2,45,,', '51,22,23,=B5*2,55,,', '61,22,23,=B6*2,65,,']),
    ('merged2', 'B2:C6', 'R', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,,=B5*2,55,,', '61,,,=B6*2,65,,']),
    ('merged2', 'B3:D6', 'D', True, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,,=B5*2,55,,', '61,,,=B6*2,65,,']),
    ('merged2', 'B3:D6', 'R', True, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,35,,', '41,,,=B4*2,45,,', '51,52,,=B5*2,55,,', '61,,,=B6*2,65,,']),
    ('merged3', 'B3:E4', 'D', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,,,', '41,,,,,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged3', 'B3:E4', 'R', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,32,,,', '41,,,,,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged3', 'B3:F4', 'D', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,,,', '41,,,,,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged3', 'B3:F4', 'R', True, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,,,', '41,,,,,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged3', 'B3:G4', 'D', False, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,,,', '41,,,,,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
    ('merged3', 'B3:G4', 'R', True, ['11,12,13,14,15,,', '21,22,23,=B2*2,25,,', '31,32,,=B3*2,,,', '41,,,,,,', '51,52,53,=B5*2,55,,', '61,62,63,=B6*2,65,,']),
]

@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class FillKeysOverHiddenRowsTest(_Live):
    def test_ctrl_d_and_ctrl_r_over_hidden_rows_follow_excel(self):
        # Ctrl+R over a filtered list fills the rows it shows only (it filled the hidden row 2 too); rows hidden by
        # hand get the fill, and Ctrl+D follows its own rule (FilteredFillTest)
        ws = self.ws
        bad = []
        for mode, rg, key, rows in MEASURED_FILL_KEYS:
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            ws.Rows.Hidden = False
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
            ws.Range("D2:D6").Formula = "=B2*2"
            if mode == "F":
                ws.Range("A1:E6").AutoFilter(2, "<>22")
            else:
                ws.Rows(2).Hidden = True
            self.conn.request("ui.input", {"script": f"m:2,2|g:{rg}|w:2|k:c-{key}|w:3|k:Escape|w:1"})
            got = [",".join(str(ws.Cells(r, c).Formula or "") for c in range(1, 6)) for r in range(1, 7)]
            if got != rows:
                bad.append((mode, rg, key, [(i + 1, g, e) for i, (g, e) in enumerate(zip(got, rows)) if g != e]))
        self.assertEqual(bad, [])

    def test_ctrl_d_and_ctrl_r_over_tables_and_merged_cells_follow_excel(self):
        # a merged cell crossing the first line makes the block repeated, a block that is the whole selection fills
        # nothing, merged cells of other sizes refuse; Ctrl+R copying a column part inside a table refuses. Ctrl+D and
        # Ctrl+R wrote through all of them
        from yc import ui

        ws = self.ws
        bad = []
        for state, rg, key, said, rows in MEASURED_FILL_KEYS_OBJECTS:
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            for lo in list(ws.ListObjects):
                lo.Unlist()
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
            ws.Range("D2:D6").Formula = "=B2*2"
            if state == "table":
                ws.Range("A1:E1").Value = [["h1", "h2", "h3", "h4", "h5"]]
                ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
            for m in {"merged": ["B3:C4"], "merged2": ["B3:C4", "B5:C6"], "merged3": ["B3:C4", "D3:E4"]}.get(state, []):
                ws.Range(m).Merge()
            before = len(ui.errors() or [])
            self.conn.request("ui.input", {"script": f"m:2,2|g:{rg}|w:2|k:c-{key}|w:3|k:Escape|w:1"})
            told = len(ui.errors() or []) > before
            n = len(rows[0].split(","))
            got = [",".join(str(ws.Cells(r, c).Formula or "") for c in range(1, n + 1)) for r in range(1, 7)]
            if got != rows or told != said:
                bad.append((state, rg, key, told, [(i + 1, g, e) for i, (g, e) in enumerate(zip(got, rows)) if g != e]))
        self.assertEqual(bad, [])


# typing 7 and Ctrl+Enter, Ctrl+' and Ctrl+Shift+" with Enter, and Delete, measured in Excel 16 by keys (2026-11-29)
# over A1:E6 holding r*10+c and D2:D6 =B2*2: an AutoFilter hiding row 2, row 2 hidden by hand, B3:C4 merged, a
# table over A1:E6 (headers h1 to h5); rows 1 to 9 over A:E after
MEASURED_ENTRY_KEYS = [
    ('filter', 'B2:C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B2:C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B2:C3', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B2:C3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,,,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B2:C4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,7,=B3*2,35', '41,7,7,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B2:C4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B2:C4', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B2:C4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'C2:C9', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,7,=B3*2,35', '41,42,7,=B4*2,45', '51,52,7,=B5*2,55', '61,62,7,=B6*2,65', ',,7,,', ',,7,,', ',,7,,']),
    ('filter', 'C2:C9', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'C2:C9', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'C2:C9', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,42,,=B4*2,45', '51,52,,=B5*2,55', '61,62,,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B3:B5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,33,=B3*2,35', '41,7,43,=B4*2,45', '51,7,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B3:B5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,12,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B3:B5', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,12,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B3:B5', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,,33,=B3*2,35', '41,,43,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'A2:E2', 't:7|k:c-Enter', ['11,12,13,14,15', '7,7,7,7,7', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'A2:E2', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '11,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'A2:E2', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '11,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'A2:E2', 'k:Delete', ['11,12,13,14,15', ',,,,', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B4:C6', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,7,7,=B4*2,45', '51,7,7,=B5*2,55', '61,7,7,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B4:C6', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B4:C6', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B4:C6', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,,,=B4*2,45', '51,,,=B5*2,55', '61,,,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,13,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'C3', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,13,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'C3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,7,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,42,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B5', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,42,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('filter', 'B5', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B2:C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,=B2*2,25', '31,7,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B2:C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B2:C3', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B2:C3', 'k:Delete', ['11,12,13,14,15', '21,,,=B2*2,25', '31,,,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B2:C4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,=B2*2,25', '31,7,7,=B3*2,35', '41,7,7,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B2:C4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B2:C4', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B2:C4', 'k:Delete', ['11,12,13,14,15', '21,,,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'C2:C9', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,7,=B2*2,25', '31,32,7,=B3*2,35', '41,42,7,=B4*2,45', '51,52,7,=B5*2,55', '61,62,7,=B6*2,65', ',,7,,', ',,7,,', ',,7,,']),
    ('hidden', 'C2:C9', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'C2:C9', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'C2:C9', 'k:Delete', ['11,12,13,14,15', '21,22,,=B2*2,25', '31,32,,=B3*2,35', '41,42,,=B4*2,45', '51,52,,=B5*2,55', '61,62,,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B3:B5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,33,=B3*2,35', '41,7,43,=B4*2,45', '51,7,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B3:B5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B3:B5', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B3:B5', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,,33,=B3*2,35', '41,,43,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'A2:E2', 't:7|k:c-Enter', ['11,12,13,14,15', '7,7,7,7,7', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'A2:E2', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '11,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'A2:E2', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '11,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'A2:E2', 'k:Delete', ['11,12,13,14,15', ',,,,', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B4:C6', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,7,7,=B4*2,45', '51,7,7,=B5*2,55', '61,7,7,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B4:C6', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B4:C6', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B4:C6', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,,,=B4*2,45', '51,,,=B5*2,55', '61,,,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'C3', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'C3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,7,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,42,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B5', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,42,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('hidden', 'B5', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B2:C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,=B2*2,25', '31,7,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B2:C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B2:C3', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B2:C3', 'k:Delete', ['11,12,13,14,15', '21,,,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B2:C4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,=B2*2,25', '31,7,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B2:C4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B2:C4', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B2:C4', 'k:Delete', ['11,12,13,14,15', '21,,,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'C2:C9', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,=B2*2,25', '31,7,,=B3*2,35', '41,,,=B4*2,45', '51,7,7,=B5*2,55', '61,7,7,=B6*2,65', ',7,7,,', ',7,7,,', ',7,7,,']),
    ('merged', 'C2:C9', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'C2:C9', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'C2:C9', 'k:Delete', ['11,12,13,14,15', '21,,,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,,,=B5*2,55', '61,,,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B3:B5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,,=B3*2,35', '41,,,=B4*2,45', '51,7,7,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B3:B5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B3:B5', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B3:B5', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,,,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'A2:E2', 't:7|k:c-Enter', ['11,12,13,14,15', '7,7,7,7,7', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'A2:E2', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '11,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'A2:E2', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '11,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'A2:E2', 'k:Delete', ['11,12,13,14,15', ',,,,', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B4:C6', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,,=B3*2,35', '41,,,=B4*2,45', '51,7,7,=B5*2,55', '61,7,7,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B4:C6', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B4:C6', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B4:C6', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,,,=B5*2,55', '61,,,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'C3', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'C3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,7,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B5', 'k:c-s-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('merged', 'B5', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,,,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B2:C3', 't:7|k:c-Enter', ['h1,h2,h3,h4,h5', '21,7,7,=B2*2,25', '31,7,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B2:C3', 'k:c-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,h2,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B2:C3', 'k:c-s-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,h2,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B2:C3', 'k:Delete', ['h1,h2,h3,h4,h5', '21,,,=B2*2,25', '31,,,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B2:C4', 't:7|k:c-Enter', ['h1,h2,h3,h4,h5', '21,7,7,=B2*2,25', '31,7,7,=B3*2,35', '41,7,7,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B2:C4', 'k:c-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,h2,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B2:C4', 'k:c-s-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,h2,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B2:C4', 'k:Delete', ['h1,h2,h3,h4,h5', '21,,,=B2*2,25', '31,,,=B3*2,35', '41,,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'C2:C9', 't:7|k:c-Enter', ['h1,h2,h3,h4,h5', '21,22,7,=B2*2,25', '31,32,7,=B3*2,35', '41,42,7,=B4*2,45', '51,52,7,=B5*2,55', '61,62,7,=B6*2,65', ',,7,=B7*2,', ',,7,=B8*2,', ',,7,=B9*2,']),
    ('table', 'C2:C9', 'k:c-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,h3,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'C2:C9', 'k:c-s-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,h3,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'C2:C9', 'k:Delete', ['h1,h2,h3,h4,h5', '21,22,,=B2*2,25', '31,32,,=B3*2,35', '41,42,,=B4*2,45', '51,52,,=B5*2,55', '61,62,,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B3:B5', 't:7|k:c-Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,7,33,=B3*2,35', '41,7,43,=B4*2,45', '51,7,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B3:B5', 'k:c-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,22,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B3:B5', 'k:c-s-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,22,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B3:B5', 'k:Delete', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,,33,=B3*2,35', '41,,43,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'A2:E2', 't:7|k:c-Enter', ['h1,h2,h3,h4,h5', '7,7,7,7,7', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'A2:E2', 'k:c-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', 'h1,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'A2:E2', 'k:c-s-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', 'h1,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'A2:E2', 'k:Delete', ['h1,h2,h3,h4,h5', ',,,,', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B4:C6', 't:7|k:c-Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,7,7,=B4*2,45', '51,7,7,=B5*2,55', '61,7,7,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B4:C6', 'k:c-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B4:C6', 'k:c-s-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,32,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B4:C6', 'k:Delete', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,,,=B4*2,45', '51,,,=B5*2,55', '61,,,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'C3', 't:7|k:c-Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'C3', 'k:c-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'C3', 'k:c-s-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'C3', 'k:Delete', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B5', 't:7|k:c-Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,7,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B5', 'k:c-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,42,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B5', 'k:c-s-Apostrophe|k:Enter', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,42,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('table', 'B5', 'k:Delete', ['h1,h2,h3,h4,h5', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
]


# the same keys and Ctrl+D, Ctrl+R and typing with Enter, measured in Excel 16 by keys (2026-11-29): a protected
# sheet with B2:C4 unlocked, {=A3:A4*2} entered in C3:C4 with Ctrl+Shift+Enter, =SEQUENCE(2,2) in C3; rows 1 to
# 9 over A:E after, as Range.Formula2 reads them
MEASURED_ENTRY_KEYS_OBJECTS = [
    ('protected', 'B2:C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,=B2*2,25', '31,7,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:C3', 't:7|k:Enter', ['11,12,13,14,15', '21,7,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:C3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:C3', 'k:c-R', ['11,12,13,14,15', '21,22,22,=B2*2,25', '31,32,32,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:C3', 'k:Delete', ['11,12,13,14,15', '21,,,=B2*2,25', '31,,,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:D4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,=B2*2,25', '31,7,7,=B3*2,35', '41,7,7,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:D4', 't:7|k:Enter', ['11,12,13,14,15', '21,7,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:D4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:D4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:D4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B2:D4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C3', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C3', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,32,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,7,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,7,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,33,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,42,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,33,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'D4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'D4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'D4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'D4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'D4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'D4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C2:C5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,7,=B2*2,25', '31,32,7,=B3*2,35', '41,42,7,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C2:C5', 't:7|k:Enter', ['11,12,13,14,15', '21,22,7,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C2:C5', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C2:C5', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C2:C5', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'C2:C5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B3:E3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,7,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B3:E3', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B3:E3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B3:E3', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B3:E3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'B3:E3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'A4:E4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'A4:E4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'A4:E4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'A4:E4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'A4:E4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('protected', 'A4:E4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,33,=B3*2,35', '41,42,43,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:C3', 't:7|k:Enter', ['11,12,13,14,15', '21,7,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:C3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:C3', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:C3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:D4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,7,25', '31,7,7,7,35', '41,7,7,7,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:D4', 't:7|k:Enter', ['11,12,13,14,15', '21,7,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:D4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,22,23,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:D4', 'k:c-R', ['11,12,13,14,15', '21,22,22,22,25', '31,32,32,32,35', '41,42,42,42,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:D4', 'k:Delete', ['11,12,13,14,15', '21,,,,25', '31,,,,35', '41,,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B2:D4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C3', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C3', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'D4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,7,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'D4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,7,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'D4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'D4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4:B5*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'D4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'D4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B3*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C2:C5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,7,=B2*2,25', '31,32,7,=B3*2,35', '41,42,7,=B4*2,45', '51,52,7,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C2:C5', 't:7|k:Enter', ['11,12,13,14,15', '21,22,7,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C2:C5', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,=B3*2,35', '41,42,23,=B4*2,45', '51,52,23,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C2:C5', 'k:c-R', ['11,12,13,14,15', '21,22,22,=B2*2,25', '31,32,32,=B3*2,35', '41,42,42,=B4*2,45', '51,52,52,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C2:C5', 'k:Delete', ['11,12,13,14,15', '21,22,,=B2*2,25', '31,32,,=B3*2,35', '41,42,,=B4*2,45', '51,52,,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'C2:C5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B3:E3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B3:E3', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B3:E3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B3:E3', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B3:E3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'B3:E3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'A4:E4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'A4:E4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '7,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'A4:E4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'A4:E4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'A4:E4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '41,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('cse', 'A4:E4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=A3:A4*2,=B3*2,35', '31,42,=A3:A4*2,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,=B2*2,25', '31,7,7,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:C3', 't:7|k:Enter', ['11,12,13,14,15', '21,7,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:C3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:C3', 'k:c-R', ['11,12,13,14,15', '21,22,22,=B2*2,25', '31,32,32,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:C3', 'k:Delete', ['11,12,13,14,15', '21,,,=B2*2,25', '31,,,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:D4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,7,7,7,25', '31,7,7,7,35', '41,7,7,7,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:D4', 't:7|k:Enter', ['11,12,13,14,15', '21,7,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:D4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,35', '41,22,23,=B4*2,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:D4', 'k:c-R', ['11,12,13,14,15', '21,22,22,22,25', '31,32,32,32,35', '41,42,42,42,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:D4', 'k:Delete', ['11,12,13,14,15', '21,,,,25', '31,,,,35', '41,,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B2:D4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,12,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,7,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C3', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,7,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C3', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,32,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,7,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,7,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,=SEQUENCE(2,2),,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,42,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,=SEQUENCE(2,2),,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'D4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,7,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'D4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,7,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'D4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'D4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'D4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'D4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,=SEQUENCE(2,2),45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C2:C5', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,7,=B2*2,25', '31,32,7,,35', '41,42,7,,45', '51,52,7,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C2:C5', 't:7|k:Enter', ['11,12,13,14,15', '21,22,7,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C2:C5', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,23,,35', '41,42,23,,45', '51,52,23,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C2:C5', 'k:c-R', ['11,12,13,14,15', '21,22,22,=B2*2,25', '31,32,32,,35', '41,42,42,,45', '51,52,52,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C2:C5', 'k:Delete', ['11,12,13,14,15', '21,22,,=B2*2,25', '31,32,,,35', '41,42,,,45', '51,52,,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'C2:C5', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,13,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B3:E3', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,7,7,7', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B3:E3', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,7,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B3:E3', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,23,=B3*2,25', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B3:E3', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,32,32,32', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B3:E3', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,,,,', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'B3:E3', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,22,=SEQUENCE(2,2),,35', '41,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'A4:E4', 't:7|k:c-Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '7,7,7,7,7', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'A4:E4', 't:7|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '7,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'A4:E4', 'k:c-D', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '31,32,=SEQUENCE(2,2),,35', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'A4:E4', 'k:c-R', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '41,41,41,41,41', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'A4:E4', 'k:Delete', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', ',,,,', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
    ('spill', 'A4:E4', 'k:c-Apostrophe|k:Enter', ['11,12,13,14,15', '21,22,23,=B2*2,25', '31,32,=SEQUENCE(2,2),,35', '31,42,,,45', '51,52,53,=B5*2,55', '61,62,63,=B6*2,65', ',,,,', ',,,,', ',,,,']),
]

@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class EntryKeysInStatesTest(_Live):
    def test_ctrl_enter_ctrl_quote_and_delete_follow_excel(self):
        # Ctrl+Enter leaves an active cell a filter hides and the other cells of a merged cell, and grows a table it
        # runs out of; Ctrl+' passes over rows a filter hides. Each differed from Excel
        ws = self.ws
        bad = []
        for state, rg, keys, rows in MEASURED_ENTRY_KEYS:
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            for lo in list(ws.ListObjects):
                lo.Unlist()
            ws.Rows.Hidden = False
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
            ws.Range("D2:D6").Formula = "=B2*2"
            if state == "filter":
                ws.Range("A1:E6").AutoFilter(2, "<>22")
            elif state == "hidden":
                ws.Rows(2).Hidden = True
            elif state == "merged":
                ws.Range("B3:C4").Merge()
            elif state == "table":
                ws.Range("A1:E1").Value = [["h1", "h2", "h3", "h4", "h5"]]
                ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
            self.conn.request("ui.input", {"script": f"m:2,2|g:{rg}|w:2|{keys}|w:3|k:Escape|w:1"})
            got = [",".join(str(ws.Cells(r, c).Formula or "") for c in range(1, 6)) for r in range(1, 10)]
            if got != rows:
                bad.append((state, rg, keys, [(i + 1, g, e) for i, (g, e) in enumerate(zip(got, rows)) if g != e]))
        self.assertEqual(bad, [])

    def test_keys_on_a_protected_sheet_an_array_and_a_spill_follow_excel(self):
        # Ctrl+Enter over locked and unlocked cells fills the unlocked ones (it filled the active cell only); Ctrl+'
        # under a spilled value copies its anchor's formula (it copied the value)
        ws = self.ws
        bad = []
        for state, rg, keys, rows in MEASURED_ENTRY_KEYS_OBJECTS:
            ws.Unprotect()
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
            ws.Range("D2:D6").Formula = "=B2*2"
            if state == "protected":
                ws.Range("B2:C4").Locked = False
                ws.Protect()
            elif state == "cse":
                ws.Range("C3:C4").ClearContents()
                ws.Range("C3:C4").FormulaArray = "=A3:A4*2"
            elif state == "spill":
                ws.Range("C3:D4").ClearContents()
                ws.Range("C3").Formula2 = "=SEQUENCE(2,2)"
            self.conn.request("ui.input", {"script": f"m:2,2|g:{rg}|w:2|{keys}|w:3|k:Escape|w:1|k:Escape|w:1"})
            got = [",".join(str(ws.Cells(r, c).Formula2 or "") for c in range(1, 6)) for r in range(1, 10)]
            if got != rows:
                bad.append((state, rg, keys, [(i + 1, g, e) for i, (g, e) in enumerate(zip(got, rows)) if g != e]))
        ws.Unprotect()
        self.assertEqual(bad, [])


# Ctrl+B, Ctrl+I, Ctrl+Shift+% and Ctrl+Shift+$ measured in Excel 16 by keys (2026-11-29) over A1:E6 holding r*10+c:
# an AutoFilter hiding row 2, row 2 hidden by hand, a protected sheet with B2:C4 unlocked, B3:C4 merged, a table;
# rows 1 to 7 over A:E after, each cell its bold and italic (1 / 0) and its number format (G General, P 0%, X
# another: the currency format is the region's)
MEASURED_FORMAT_KEYS = [
    ('filter', 'B2:C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'B2:C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'B2:C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'B2:C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'A2:E2', 'k:c-B', ['00G 00G 00G 00G 00G', '10G 10G 10G 10G 10G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'A2:E2', 'k:c-I', ['00G 00G 00G 00G 00G', '01G 01G 01G 01G 01G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'A2:E2', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00P 00P 00P 00P 00P', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'A2:E2', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00X 00X 00X 00X 00X', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'C2:C5', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'C2:C5', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'C2:C5', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'C2:C5', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'B4:C6', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'B4:C6', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'B4:C6', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'B4:C6', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', '2:3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '10G 10G 10G 10G 10G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', '2:3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '01G 01G 01G 01G 01G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', '2:3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00P 00P 00P 00P 00P', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', '2:3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00X 00X 00X 00X 00X', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('filter', 'B:B', 'k:c-B', ['00G 10G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G']),
    ('filter', 'B:B', 'k:c-I', ['00G 01G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G']),
    ('filter', 'B:B', 'k:c-s-5', ['00G 00P 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G']),
    ('filter', 'B:B', 'k:c-s-4', ['00G 00X 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G']),
    ('hidden', 'B2:C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'B2:C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'B2:C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'B2:C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'A2:E2', 'k:c-B', ['00G 00G 00G 00G 00G', '10G 10G 10G 10G 10G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'A2:E2', 'k:c-I', ['00G 00G 00G 00G 00G', '01G 01G 01G 01G 01G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'A2:E2', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00P 00P 00P 00P 00P', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'A2:E2', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00X 00X 00X 00X 00X', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'C2:C5', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'C2:C5', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'C2:C5', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'C2:C5', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'B4:C6', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'B4:C6', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'B4:C6', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'B4:C6', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', '2:3', 'k:c-B', ['00G 00G 00G 00G 00G', '10G 10G 10G 10G 10G', '10G 10G 10G 10G 10G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', '2:3', 'k:c-I', ['00G 00G 00G 00G 00G', '01G 01G 01G 01G 01G', '01G 01G 01G 01G 01G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', '2:3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00P 00P 00P 00P 00P', '00P 00P 00P 00P 00P', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', '2:3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00X 00X 00X 00X 00X', '00X 00X 00X 00X 00X', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('hidden', 'B:B', 'k:c-B', ['00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G']),
    ('hidden', 'B:B', 'k:c-I', ['00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G']),
    ('hidden', 'B:B', 'k:c-s-5', ['00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G']),
    ('hidden', 'B:B', 'k:c-s-4', ['00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G']),
    ('protected', 'B2:C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B2:C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B2:C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B2:C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'A2:E2', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'A2:E2', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'A2:E2', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'A2:E2', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'C2:C5', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'C2:C5', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'C2:C5', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'C2:C5', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B4:C6', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B4:C6', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B4:C6', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B4:C6', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', '2:3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', '2:3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', '2:3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', '2:3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B:B', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B:B', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B:B', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('protected', 'B:B', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B2:C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B2:C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B2:C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B2:C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'A2:E2', 'k:c-B', ['00G 00G 00G 00G 00G', '10G 10G 10G 10G 10G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'A2:E2', 'k:c-I', ['00G 00G 00G 00G 00G', '01G 01G 01G 01G 01G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'A2:E2', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00P 00P 00P 00P 00P', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'A2:E2', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00X 00X 00X 00X 00X', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'C2:C5', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'C2:C5', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'C2:C5', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'C2:C5', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B4:C6', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B4:C6', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B4:C6', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B4:C6', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', '2:3', 'k:c-B', ['00G 00G 00G 00G 00G', '10G 10G 10G 10G 10G', '10G 10G 10G 10G 10G', '10G 10G 10G 10G 10G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', '2:3', 'k:c-I', ['00G 00G 00G 00G 00G', '01G 01G 01G 01G 01G', '01G 01G 01G 01G 01G', '01G 01G 01G 01G 01G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', '2:3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00P 00P 00P 00P 00P', '00P 00P 00P 00P 00P', '00P 00P 00P 00P 00P', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', '2:3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00X 00X 00X 00X 00X', '00X 00X 00X 00X 00X', '00X 00X 00X 00X 00X', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('merged', 'B:B', 'k:c-B', ['00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G']),
    ('merged', 'B:B', 'k:c-I', ['00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G']),
    ('merged', 'B:B', 'k:c-s-5', ['00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G']),
    ('merged', 'B:B', 'k:c-s-4', ['00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G']),
    ('table', 'B2:C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'B2:C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'B2:C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'B2:C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'A2:E2', 'k:c-B', ['00G 00G 00G 00G 00G', '10G 10G 10G 10G 10G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'A2:E2', 'k:c-I', ['00G 00G 00G 00G 00G', '01G 01G 01G 01G 01G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'A2:E2', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00P 00P 00P 00P 00P', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'A2:E2', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00X 00X 00X 00X 00X', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'C2:C5', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'C2:C5', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'C2:C5', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'C2:C5', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'B4:C6', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 10G 10G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'B4:C6', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 01G 01G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'B4:C6', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00P 00P 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'B4:C6', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00X 00X 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'C3', 'k:c-B', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 10G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'C3', 'k:c-I', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 01G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'C3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00P 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'C3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00X 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', '2:3', 'k:c-B', ['00G 00G 00G 00G 00G', '10G 10G 10G 10G 10G', '10G 10G 10G 10G 10G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', '2:3', 'k:c-I', ['00G 00G 00G 00G 00G', '01G 01G 01G 01G 01G', '01G 01G 01G 01G 01G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', '2:3', 'k:c-s-5', ['00G 00G 00G 00G 00G', '00P 00P 00P 00P 00P', '00P 00P 00P 00P 00P', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', '2:3', 'k:c-s-4', ['00G 00G 00G 00G 00G', '00X 00X 00X 00X 00X', '00X 00X 00X 00X 00X', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G', '00G 00G 00G 00G 00G']),
    ('table', 'B:B', 'k:c-B', ['00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G', '00G 10G 00G 00G 00G']),
    ('table', 'B:B', 'k:c-I', ['00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G', '00G 01G 00G 00G 00G']),
    ('table', 'B:B', 'k:c-s-5', ['00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G', '00G 00P 00G 00G 00G']),
    ('table', 'B:B', 'k:c-s-4', ['00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G', '00G 00X 00G 00G 00G']),
]


# Outside Borders (Ctrl+Shift+&) measured in Excel 16 by keys (2026-11-29), an AutoFilter hiding row 2 or row 2
# hidden by hand: rows 1 to 7 over A:E after, each cell's top, bottom, left and right edge (1: a line)
MEASURED_BORDER_KEYS = [
    ('filter', 'B2:C5', ['0000,0000,0000,0000,0000', '0000,0100,0100,0000,0000', '0001,1010,1001,0010,0000', '0001,0010,0001,0010,0000', '0001,0110,0101,0010,0000', '0000,1000,1000,0000,0000', '0000,0000,0000,0000,0000']),
    ('filter', 'B2:C3', ['0000,0000,0000,0000,0000', '0000,0100,0100,0000,0000', '0001,1110,1101,0010,0000', '0000,1000,1000,0000,0000', '0000,0000,0000,0000,0000', '0000,0000,0000,0000,0000', '0000,0000,0000,0000,0000']),
    ('filter', 'C2:C5', ['0000,0000,0000,0000,0000', '0000,0000,0100,0000,0000', '0000,0001,1011,0010,0000', '0000,0001,0011,0010,0000', '0000,0001,0111,0010,0000', '0000,0000,1000,0000,0000', '0000,0000,0000,0000,0000']),
    ('filter', '2:3', ['0000,0000,0000,0000,0000', '0100,0100,0100,0100,0100', '1110,1100,1100,1100,1100', '1000,1000,1000,1000,1000', '0000,0000,0000,0000,0000', '0000,0000,0000,0000,0000', '0000,0000,0000,0000,0000']),
    ('filter', 'B3:C5', ['0000,0000,0000,0000,0000', '0000,0100,0100,0000,0000', '0001,1010,1001,0010,0000', '0001,0010,0001,0010,0000', '0001,0110,0101,0010,0000', '0000,1000,1000,0000,0000', '0000,0000,0000,0000,0000']),
    ('filter', 'A1:E6', ['1110,1100,1100,1100,1101', '1100,1100,1100,1100,1100', '1010,1000,1000,1000,1001', '0010,0000,0000,0000,0001', '0010,0000,0000,0000,0001', '0110,0100,0100,0100,0101', '1000,1000,1000,1000,1000']),
    ('hidden', 'B2:C5', ['0000,0100,0100,0000,0000', '0001,1010,1001,0010,0000', '0001,0010,0001,0010,0000', '0001,0010,0001,0010,0000', '0001,0110,0101,0010,0000', '0000,1000,1000,0000,0000', '0000,0000,0000,0000,0000']),
    ('hidden', 'B2:C3', ['0000,0100,0100,0000,0000', '0001,1010,1001,0010,0000', '0001,0110,0101,0010,0000', '0000,1000,1000,0000,0000', '0000,0000,0000,0000,0000', '0000,0000,0000,0000,0000', '0000,0000,0000,0000,0000']),
    ('hidden', 'C2:C5', ['0000,0000,0100,0000,0000', '0000,0001,1011,0010,0000', '0000,0001,0011,0010,0000', '0000,0001,0011,0010,0000', '0000,0001,0111,0010,0000', '0000,0000,1000,0000,0000', '0000,0000,0000,0000,0000']),
    ('hidden', '2:3', ['0100,0100,0100,0100,0100', '1010,1000,1000,1000,1000', '0110,0100,0100,0100,0100', '1000,1000,1000,1000,1000', '0000,0000,0000,0000,0000', '0000,0000,0000,0000,0000', '0000,0000,0000,0000,0000']),
    ('hidden', 'B3:C5', ['0000,0000,0000,0000,0000', '0000,0100,0100,0000,0000', '0001,1010,1001,0010,0000', '0001,0010,0001,0010,0000', '0001,0110,0101,0010,0000', '0000,1000,1000,0000,0000', '0000,0000,0000,0000,0000']),
    ('hidden', 'A1:E6', ['1010,1000,1000,1000,1001', '0010,0000,0000,0000,0001', '0010,0000,0000,0000,0001', '0010,0000,0000,0000,0001', '0010,0000,0000,0000,0001', '0110,0100,0100,0100,0101', '1000,1000,1000,1000,1000']),
]

@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class FormatKeysInStatesTest(_Live):
    def test_format_keys_follow_excel_in_every_state(self):
        # a filtered list takes the format in the rows it shows only, whole rows and columns too; it took it in the
        # rows the filter hid
        ws = self.ws
        kind = {"General": "G", "0%": "P"}
        bad = []
        for state, rg, keys, rows in MEASURED_FORMAT_KEYS:
            ws.Unprotect()
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            for lo in list(ws.ListObjects):
                lo.Unlist()
            ws.Rows.Hidden = False
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
            ws.Range("D2:D6").Formula = "=B2*2"
            if state == "filter":
                ws.Range("A1:E6").AutoFilter(2, "<>22")
            elif state == "hidden":
                ws.Rows(2).Hidden = True
            elif state == "protected":
                ws.Range("B2:C4").Locked = False
                ws.Protect()
            elif state == "merged":
                ws.Range("B3:C4").Merge()
            elif state == "table":
                ws.Range("A1:E1").Value = [["h1", "h2", "h3", "h4", "h5"]]
                ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
            self.conn.request("ui.input", {"script": f"m:2,2|g:{rg}|w:2|{keys}|w:3"})
            got = []
            for r in range(1, 8):
                cells = []
                for c in range(1, 6):
                    x = ws.Cells(r, c)
                    cells.append(f"{int(bool(x.Font.Bold))}{int(bool(x.Font.Italic))}{kind.get(str(x.NumberFormat), 'X')}")
                got.append(" ".join(cells))
            if got != rows:
                bad.append((state, rg, keys, [(i + 1, g, e) for i, (g, e) in enumerate(zip(got, rows)) if g != e]))
        ws.Unprotect()
        self.assertEqual(bad, [])

    def test_comma_style_and_wrap_text_over_a_filter_leave_the_rows_it_hides(self):
        # the ribbon's Comma Style and Wrap Text follow the formats' rule: the rows the filter shows only
        from yc import ui

        ws = self.ws
        if ws.AutoFilterMode:
            ws.AutoFilterMode = False
        ws.Rows.Hidden = False
        ws.Cells.Clear()
        ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
        ws.Range("A1:E6").AutoFilter(2, "<>22")
        self.conn.request("ui.input", {"script": "m:2,2|g:B2:C3|w:2"})
        ui.command("CommaStyle")
        ui.command("WrapText")
        self.conn.request("ui.input", {"script": "w:3"})
        self.assertEqual(str(ws.Range("B2").NumberFormat), "General")
        self.assertNotEqual(str(ws.Range("B3").NumberFormat), "General")
        self.assertFalse(ws.Range("C2").WrapText)
        self.assertTrue(ws.Range("C3").WrapText)

    def test_outside_borders_over_hidden_rows_follow_excel(self):
        # a filtered list: each run of rows it shows is outlined on its own; rows hidden by hand are outlined with the
        # rest. The rows the filter hid were outlined
        ws = self.ws
        bad = []
        for state, rg, rows in MEASURED_BORDER_KEYS:
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            ws.Rows.Hidden = False
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
            if state == "filter":
                ws.Range("A1:E6").AutoFilter(2, "<>22")
            else:
                ws.Rows(2).Hidden = True
            self.conn.request("ui.input", {"script": f"m:2,2|g:{rg}|w:2|k:c-s-7|w:3"})
            got = []
            for r in range(1, 8):
                got.append(",".join("".join("1" if ws.Cells(r, c).Borders(e).LineStyle not in (None, -4142) else "0"
                                            for e in (8, 9, 7, 10)) for c in range(1, 6)))
            if got != rows:
                bad.append((state, rg, [(i + 1, g, e) for i, (g, e) in enumerate(zip(got, rows)) if g != e]))
        self.assertEqual(bad, [])


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class TableFirstRowInsertTest(_Live):
    def test_a_row_inserted_at_a_tables_first_data_row_takes_its_calculated_column(self):
        # Excel 16 (measured 2026-11-29: Range("2:3").Insert into A1:E6 with =B2*C2 down D fills D2 and D3): the
        # object model and Ctrl+Shift+= alike; the new rows were left empty
        ws = self.ws
        got = []
        for how in ("rows", "keys"):
            for lo in list(ws.ListObjects):
                lo.Unlist()
            ws.Cells.Clear()
            ws.Range("A1:E6").Value = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000],
                                       ["MSFT", 20, 2.25, None, 45001], ["TSMC", 30, 3, None, 45002],
                                       ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]
            for r in range(2, 7):
                ws.Range(f"D{r}").Formula = f"=B{r}*C{r}"
            ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
            if how == "rows":
                ws.Range("2:3").Insert()
            else:
                self.conn.request("ui.input", {"script": "m:2,2|g:B2|w:2|k:c-s-Equal|w:4"})
            got.append((how, ws.Range("D2").Formula, ws.Range("D3").Formula))
        self.assertEqual(got, [("rows", "=B2*C2", "=B3*C3"), ("keys", "=B2*C2", "=B3*C3")])


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class TraceOnAProtectedSheetTest(_Live):
    def test_precedents_and_dependents_raise_on_a_protected_sheet(self):
        # Excel 16 (measured 2026-11-29): with B:D unlocked and the sheet protected, Precedents, DirectPrecedents,
        # Dependents and DirectDependents of D2 (=B2*C2) and B2 raise; Dependents gave $D$2
        ws = self.ws
        ws.Unprotect()
        ws.Cells.Clear()
        ws.Range("B2").Value2 = 2
        ws.Range("C2").Value2 = 3
        ws.Range("D2").Formula = "=B2*C2"
        ws.Range("E2").Formula = "=D2+1"
        self.assertEqual(ws.Range("D2").Precedents.Address(), "$B$2:$C$2")
        self.assertEqual(ws.Range("B2").Dependents.Address(), "$D$2:$E$2")
        ws.Range("B:D").Locked = False
        ws.Protect()
        try:
            for cell in ("D2", "B2"):
                for prop in ("Precedents", "DirectPrecedents", "Dependents", "DirectDependents"):
                    with self.assertRaises(Exception, msg=f"{cell}.{prop}"):
                        getattr(ws.Range(cell), prop)
        finally:
            ws.Unprotect()


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class RemoveDuplicatesRefusedTest(_Live):
    def test_a_refused_remove_duplicates_says_only_why(self):
        # Data > Remove Duplicates over A1:C6 holding B3:C4 merged: the refusal (merged cells of one size), and no
        # "No duplicate values found." beside it, which the dialog showed for any refusal
        from yc import ui

        ws = self.ws
        ws.Range("A1:C6").Value = [["Name", "Qty", "Px"], ["a", 1, 1], ["a", 1, 1], ["b", 2, 2], ["b", 2, 2], ["c", 3, 3]]
        ws.Range("B3:C4").Merge()
        before = len(ui.errors() or [])
        self.conn.request("ui.input", {"script": "m:2,2|g:A1:C6|w:3"})
        self.conn.request("ui.command", {"id": "RemoveDuplicates"})
        self.conn.request("ui.input", {"script": "w:6|k:Enter|w:8"})
        said = [str(e.get("text", e)) for e in (ui.errors() or [])[before:]]
        self.assertTrue(any("merged cells" in x for x in said), said)
        self.assertFalse(any("No duplicate values" in x for x in said), said)
        self.assertEqual(ws.Range("A3").Value2, "a")


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class ValidationValueTest(_Live):
    def test_a_typed_list_counts_case_and_drops_the_spaces_around(self):
        from yc import excel

        self.ws.Range("A1").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "a,b,c")
        got = {}
        for v in ("a", "A", " a", "b ", "B", "d"):
            self.ws.Range("A1").Value2 = v
            got[v] = self.ws.Range("A1").Validation.Value
        self.assertEqual(got, {"a": True, "A": False, " a": True, "b ": True, "B": False, "d": False})
        # a list of cells: without case, spaces count (Excel)
        self.put({"C1": "a", "C2": "b"})
        self.ws.Range("A2").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "=$C$1:$C$2")
        for v, ok in (("A", True), (" a", False)):
            self.ws.Range("A2").Value2 = v
            self.assertEqual(self.ws.Range("A2").Validation.Value, ok, v)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class OneFormulaOverWholeLinesTest(_Live):
    def test_a_formula_reading_its_own_column_written_down_the_column(self):
        # excel_diff found it: a paste a cell marked every reader of the column at each of its million cells, and
        # Range("B:B").Formula = "=SUM(B:B)" never ended (Excel 16 writes it, measured 2026-11-29)
        self.put({"B2": 10, "B3": 20})
        t0 = time.time()
        self.ws.Range("B:B").Formula = "=SUM(B:B)"
        self.assertLess(time.time() - t0, 60)
        self.assertEqual(self.ws.Range("B2").Formula, "=SUM(B:B)")
        self.assertEqual(self.ws.Range("B1048576").Formula, "=SUM(B:B)")
        t0 = time.time()
        self.ws.Range("2:3").Formula = "=SUM(B:B)"
        self.assertLess(time.time() - t0, 60)
        self.assertEqual(self.ws.Range("A2").Formula, "=SUM(B:B)")
        self.assertEqual(self.ws.Range("C3").Formula, "=SUM(D:D)")

    def test_down_a_column_through_a_merged_cell(self):
        # the same write went a cell at a time when the column crossed a merged cell, and froze again (excel_diff's
        # merged state); Excel 16 leaves the merged cell the column cuts alone, its first cell's value too
        self.put({"B2": 10, "B3": 20})
        self.ws.Range("B3:C4").Merge()
        t0 = time.time()
        self.ws.Range("B:B").Formula = "=SUM(B:B)"
        self.assertLess(time.time() - t0, 60)
        for addr in ("B1", "B2", "B5", "B1048576"):
            self.assertEqual(self.ws.Range(addr).Formula, "=SUM(B:B)", addr)
        self.assertEqual(self.ws.Range("B3").Value2, 20)
        self.assertEqual(self.ws.Range("B4").Formula, "")

    def test_down_an_unlocked_column_of_a_protected_sheet(self):
        # and on a protected sheet whose column B is unlocked (excel_diff's protected state): Excel 16 writes it
        self.put({"B2": 10})
        self.ws.Range("B:D").Locked = False
        self.ws.Protect()
        try:
            t0 = time.time()
            self.ws.Range("B:B").Formula = "=SUM(B:B)"
            self.assertLess(time.time() - t0, 60)
            self.assertEqual(self.ws.Range("B2").Formula, "=SUM(B:B)")
            self.assertEqual(self.ws.Range("B1048576").Formula, "=SUM(B:B)")
            with self.assertRaises(Exception):  # A1 is locked
                self.ws.Range("A1:B1").Formula = "=1"
        finally:
            self.ws.Unprotect()


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class CreateTableOverAFilterTest(_Live):
    """Ctrl+T on a list with a totals row and an AutoFilter (Excel 16, measured by keys 2026-11-29; basics seq537951)."""

    def setUp(self):
        super().setUp()
        rows = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000], ["MSFT", 20, 2.25, None, 45001],
                ["TSMC", 30, 3, None, 45002], ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004],
                ["Sum", None, None, None, None]]
        self.ws.Range("A1:E7").Value = rows
        self.ws.Range("D2:D6").Formula = "=B2*C2"
        self.ws.Range("B7").Formula = "=SUM(B2:B6)"

    def ctrl_t(self, cell):
        from yc import ui

        before = len(ui.errors())
        self.conn.request("ui.input", {"script": f"g:{cell}|w:2|k:c-T|w:8|k:Enter|w:4|m:2,2"})
        return [e.get("text", "") for e in ui.errors()[before:]]

    def test_a_filtered_list_is_refused(self):
        # the table took the filter over, and Ctrl+Shift+= in it then said "shift cells in a filtered range"
        self.ws.Range("A1:E6").AutoFilter(1, "<>MSFT")
        for cell in ("B3", "B4"):  # B3 is hidden by the filter
            said = self.ctrl_t(cell)
            self.assertEqual(self.ws.ListObjects.Count, 0, cell)
            self.assertTrue(any("change a filtered range" in t for t in said), said)
        self.assertTrue(self.ws.AutoFilterMode)
        self.assertTrue(self.ws.Rows(3).Hidden)

    def test_a_last_row_of_totals_is_left_out(self):
        # row 7's =SUM(B2:B6) is a totals row: Ctrl+T proposes A1:E6, from B7 too, with or without filter buttons;
        # YCGrid proposed the region A1:E7 and the totals became a data row
        for cell, filt in (("B4", False), ("B7", False), ("B4", True)):
            if filt:
                self.ws.Range("A1:E6").AutoFilter()
            self.assertEqual(self.ctrl_t(cell), [])
            self.assertEqual(self.ws.ListObjects(1).Range.Address, "$A$1:$E$6", (cell, filt))
            self.ws.ListObjects(1).Unlist()
        # a number there (no formula) or a formula that isn't one function of the column above is data
        for b7 in (150, "=B2*2", "=MAX(B2:B6)+1", "=SUM(C2:C6)"):
            self.put({"B7": b7})
            self.ctrl_t("B4")
            self.assertEqual(self.ws.ListObjects(1).Range.Address, "$A$1:$E$7", b7)
            self.ws.ListObjects(1).Unlist()

    def test_the_object_model_takes_the_list_over(self):
        # ListObjects.Add is Excel's other rule (measured 2026-11-16), unchanged
        self.ws.Range("A1:E6").AutoFilter(1, "<>MSFT")
        self.ws.ListObjects.Add(1, self.ws.Range("A1:E7"), None, 1)
        self.assertEqual(self.ws.ListObjects(1).Range.Address, "$A$1:$E$7")


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class ProtectedEntryTest(_Live):
    """What an entry carries into an unlocked cell of a protected sheet (Excel 16, measured 2026-11-29)."""

    def setUp(self):
        super().setUp()
        self.ws.Range("B:D").Locked = False
        self.ws.Protect()

    def tearDown(self):
        self.ws.Unprotect()

    def test_typed_dates_and_percents_keep_their_formats(self):
        # 2026/12/25 showed 46381 in General, the column stayed narrow and the sheet "is protected" was said
        from yc import ui

        w0 = self.ws.Range("B2").ColumnWidth
        before = len(ui.errors())
        self.conn.request("ui.input", {"script": "g:B2|w:2|t:2026/12/25|k:Enter|w:3|g:C3|w:2|t:12.5%|k:Enter|w:3"})
        self.assertEqual([e.get("text") for e in ui.errors()[before:]], [])
        self.assertEqual(self.ws.Range("B2").Value2, 46381)
        self.assertNotEqual(self.ws.Range("B2").NumberFormat, "General")
        self.assertGreater(self.ws.Range("B2").ColumnWidth, w0)  # widened as Excel's (8.09 to 9.73)
        self.assertIn("%", self.ws.Range("C3").NumberFormat)

    def test_python_writes_them_too(self):
        for v in ("2026/1/5", "12.5%", "$5", "9:30"):
            self.ws.Range("D2").Value2 = v  # raised "on a protected sheet"
            self.assertNotEqual(self.ws.Range("D2").NumberFormat, "General", v)
        with self.assertRaises(Exception):
            self.ws.Range("A2").Value2 = "2026/1/5"  # a locked cell still refuses


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class AutoSumToTheSheetsEndTest(_Live):
    def test_autosum_over_empty_cells_to_the_sheets_end(self):
        # basics seq539251: a value in XFD1048576 makes the used range the whole sheet, and AutoSum over D5:XFD1048576
        # asked every one of its 17 billion cells whether it held a number: the UI stood still
        self.put({"B2": 10, "B3": 20, "XFD1048576": "far"})
        self.conn.request("ui.input", {"script": "g:D5:XFD1048576|w:2|k:Enter|w:2"})
        t0 = time.time()
        self.conn.request("ui.input", {"script": "k:a-Equal|w:3|k:Escape|w:2|k:Escape|w:2", "timeout_ms": 30000}, timeout=60)
        self.assertLess(time.time() - t0, 10)
        self.assertEqual(self.ws.Range("XFD1048576").Value2, "far")
        self.assertIsNone(self.ws.Range("D1048576").Value2)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class ExcelDiffMoreTest(_Live):
    """What excel_diff --ops more found (Excel 16, measured 2026-11-29), on its list A1:E6 with =B2*C2 down D."""

    def setUp(self):
        super().setUp()
        rows = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000], ["MSFT", 20, 2.25, None, 45001],
                ["TSMC", 30, 3, None, 45002], ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]
        self.ws.Range("A1:E6").Value = rows
        self.ws.Range("D2:D6").Formula = "=B2*C2"

    def test_every_row_inserted_through_a_column(self):
        # the end marker of B:B counted 2^32 rows, which wrapped to 0: nothing happened and nothing was said. Excel 16
        # refuses (its sheet can't grow); a YCGrid sheet grows past 1,048,576 rows (Kept on purpose in
        # docs/excel-parity-backlog.md), as for any rows inserted above data at its end
        self.ws.Range("B:B").EntireRow.Insert()
        self.assertIsNone(self.ws.Range("A1").Value2)
        self.assertEqual(self.ws.Range("A1048577").Value2, "Name")

    def test_cells_zero_is_the_cell_before_the_first_in_its_row(self):
        self.assertEqual(self.ws.Range("B2:C3").Cells(0).Address, "$A$2")
        with self.assertRaises(Exception):
            self.ws.Range("2:3").Cells(0)

    def test_a_series_over_several_areas_fills_each(self):
        self.ws.Range("A1:B2,D4:E5").DataSeries()
        self.assertEqual(self.col("E4:E5"), [91, 191])  # along the rows of D4:E5, from D4's 90 and D5's 190
        self.assertEqual(self.ws.Range("B2").Value2, 10)  # A1:B2 starts with text: nothing

    def test_no_series_while_a_filter_hides_rows(self):
        self.ws.Range("A1:E6").AutoFilter(2, ">15")
        for addr in ("B2:C3", "G10:G12"):
            with self.assertRaises(Exception):
                self.ws.Range(addr).DataSeries()
        self.assertEqual(self.ws.Range("C2").Value2, 1.5)
        self.ws.ShowAllData()
        self.ws.Range("B2:C3").DataSeries()
        self.assertEqual(self.ws.Range("C2").Value2, 11)

    def test_an_advanced_filter_over_several_areas_is_refused(self):
        with self.assertRaises(Exception):
            self.ws.Range("A1:B2,D4:E5").AdvancedFilter(1, None, None, True)
        # a list of one row too (A1, B3, A1:E1; measured 2026-11-29), where A1:A2 filters
        for one in ("A1", "B3", "A1:E1"):
            with self.assertRaises(Exception):
                self.ws.Range(one).AdvancedFilter(1, None, None, True)
        self.ws.Range("A1:A2").AdvancedFilter(1, None, None, True)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class TextThroughATableTest(_Live):
    """A text written down a whole column through a table (excel_diff's table state, Excel 16 measured 2026-11-29)."""

    def setUp(self):
        super().setUp()
        rows = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000], ["MSFT", 20, 2.25, None, 45001],
                ["TSMC", 30, 3, None, 45002], ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]
        self.ws.Range("A1:E6").Value = rows
        self.ws.Range("D2:D6").Formula = "=B2*C2"
        self.ws.ListObjects.Add(1, self.ws.Range("A1:E6"), None, 1)

    def test_a_whole_column_grows_the_table_to_the_sheets_end_at_once(self):
        # it grew a row a write, each growth rebuilding every index, and never ended
        t0 = time.time()
        self.ws.Range("B:B").Value2 = "'=1+1"
        self.assertLess(time.time() - t0, 30)
        self.assertEqual(self.ws.ListObjects(1).Range.Address, "$A:$E")  # A1:E1048576, as Excel writes whole columns
        self.assertEqual(self.ws.Range("B7").Value2, "=1+1")
        self.assertEqual(self.ws.Range("D7").Formula, "=B7*C7")  # the calculated column goes on
        self.assertEqual(self.ws.Range("D1048576").Formula, "=B1048576*C1048576")

    def test_whole_rows_leave_the_table_as_wide_as_it_was(self):
        self.ws.Range("2:3").Value2 = "'=1+1"
        self.assertEqual(self.ws.ListObjects(1).Range.Address, "$A$1:$E$6")
        self.assertEqual(self.ws.Range("F2").Value2, "=1+1")
        self.assertIsNone(self.ws.Range("F1").Value2)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class CommandSearchTest(_Live):
    def test_a_click_outside_the_search_ends_it(self):
        # reported: click the title bar's search box, type /, Backspace, and nothing worked any more (no click, no key,
        # not the window's close button). The search reopened its popup as soon as a click outside closed it
        from yc import ui

        def search_open():
            # the search's text box (##q, as wide as the box; the Quick Access Toolbar's buttons are ##q too)
            return any(i["id"] == "##q" and i["rect"][2] - i["rect"][0] > 300 for i in ui.items())

        box = [i for i in ui.items() if i["id"] == "##tb_search"][0]["rect"]
        bx, by = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
        cr = ui.cell_rect("C5")
        cx, cy = (cr[0] + cr[2]) / 2, (cr[1] + cr[3]) / 2
        for keys in ("t:/|w:3|k:Backspace|w:3|", "", "t:sort|w:3|"):
            self.ws.Range("C5").ClearContents()
            self.conn.request("ui.input", {"script": f"m:{bx:.0f},{by:.0f}|c:{bx:.0f},{by:.0f}|w:3|{keys}"})
            self.assertTrue(search_open(), keys)
            self.conn.request("ui.input", {"script": f"c:{cx:.0f},{cy:.0f}|w:3"})  # closes it, as a menu
            self.assertFalse(search_open(), keys)
            self.conn.request("ui.input", {"script": f"c:{cx:.0f},{cy:.0f}|w:3|t:42|k:Enter|w:3|m:2,2"})
            self.assertEqual(self.ws.Range("C5").Value2, 42, keys)


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class DialogInASmallWindowTest(unittest.TestCase):
    def test_a_dialog_held_to_a_small_window_is_not_called_clipped(self):
        # chaos seed 5093 made YCGrid's window 237 x 330 pixels and opened Function Arguments, which scrolled there:
        # the window holds it, its own size doesn't cut it, and ui_sweep / chaos must not report it
        from yc import ui

        p = yc.launch(hidden=True, exe=EXE, lang="zh-TW", size=(240, 330))
        try:
            yc.connect(target=p.pid)
            ui.command("InsertFn_CHISQ.DIST")
            c = yc.connect(target=p.pid)
            c.request("ui.input", {"script": "w:8"})
            st = ui.state()
            self.assertTrue(st.get("dialog"))
            self.assertEqual(st.get("clipped_windows"), [])
        finally:
            p.kill()



@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class ChineseBookNameTest(unittest.TestCase):
    def test_a_new_workbook_has_one_name_in_the_chinese_ui(self):
        # feature walk f12-2: the title bar said \u6d3b\u9801\u7c3f1 and Workbook.Name, New Window and Switch Windows Book1
        # (Excel 16 zh-TW names a new workbook \u6d3b\u9801\u7c3fN everywhere)
        from yc import excel

        p = yc.launch(hidden=True, exe=EXE, lang="zh-TW")
        try:
            yc.connect(target=p.pid)
            name = excel.ActiveWorkbook.Name
            self.assertEqual(name, "\u6d3b\u9801\u7c3f1")
            self.assertEqual(excel.ActiveWindow.Caption, name)
        finally:
            p.kill()

if __name__ == "__main__":
    unittest.main()
