# SPDX-License-Identifier: Apache-2.0
"""Round 12: bugs found at random across the object model, the keys and the file, each with what Excel 16 does
(measured).

Run: python -m unittest tests.test_round12_bugs (with the bundled Python).
"""
from __future__ import annotations

import os
import sys
import time
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(os.path.dirname(__file__), "..", "..", "dist_release", "ycgrid.exe")
LIVE = os.path.exists(EXE) and os.environ.get("YC_NO_LIVE") != "1"


@unittest.skipUnless(LIVE, "no built ycgrid.exe")
class Round12Test(unittest.TestCase):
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

        excel.Application.CutCopyMode = False
        self.ws = excel.Worksheets.Add(After=excel.Worksheets(excel.Worksheets.Count))
        self.ws.Activate()

    def keys(self, script):
        self.conn.request("ui.input", {"script": "m:2,2|w:2|" + script + "|w:4", "timeout_ms": 15000}, timeout=30)
        time.sleep(0.2)

    def test_a_whole_table_cut_and_pasted_goes_with_its_cells(self):
        ws = self.ws
        ws.Range("A3:B5").Value = [["k", "v"], ["a", 1], ["b", 2]]
        lo = ws.ListObjects.Add(1, ws.Range("A3:B5"), XlListObjectHasHeaders=1)
        ws.Range("H1").Formula = f"=SUM({lo.Name}[v])"
        ws.Range("A3:B5").Cut(ws.Range("D10"))  # Excel 16: the table goes to D10:E12, its name and formulas with it
        self.assertEqual((ws.ListObjects.Count, ws.ListObjects(1).Range.Address), (1, "$D$10:$E$12"))
        self.assertEqual((ws.Range("H1").Formula, ws.Range("H1").Value2), (f"=SUM({lo.Name}[v])", 3))
        self.keys("g:D10:E12|k:c-X|w:2|g:A20|k:c-V")  # and with the keys
        self.assertEqual(ws.ListObjects(1).Range.Address, "$A$20:$B$22")
        self.assertEqual(ws.Range("H1").Value2, 3)
        ws.Range("A21:B21").Cut(ws.Range("K1"))  # part of it: the cells go, the table stays
        self.assertEqual(ws.ListObjects(1).Range.Address, "$A$20:$B$22")
        self.assertEqual(ws.Range("H1").Value2, 2)

    def test_sort_order_custom_is_one_more_than_the_list_number(self):
        from yc import excel

        app = excel.Application
        app.AddCustomList(["Low", "Mid", "High"])
        n = app.CustomListCount
        try:
            ws = self.ws
            ws.Range("D1:D4").Value = [["High"], ["Low"], ["Mid"], ["High"]]
            ws.Range("D1:D4").Sort(Key1=ws.Range("D1"), Order1=1, Header=2, OrderCustom=n + 1)  # Excel 16, measured
            self.assertEqual([ws.Range(f"D{i}").Value2 for i in range(1, 5)], ["Low", "Mid", "High", "High"])
            ws.Range("E1:E3").Value = [["Tue"], ["Sun"], ["Mon"]]
            ws.Range("E1:E3").Sort(Key1=ws.Range("E1"), Order1=1, Header=2, OrderCustom=2)  # list 1: Sun, Mon...
            self.assertEqual([ws.Range(f"E{i}").Value2 for i in range(1, 4)], ["Sun", "Mon", "Tue"])
            ws.Range("E1:E3").Sort(Key1=ws.Range("E1"), Order1=1, Header=2, OrderCustom=1)  # the normal order
            self.assertEqual([ws.Range(f"E{i}").Value2 for i in range(1, 4)], ["Mon", "Sun", "Tue"])
        finally:
            app.DeleteCustomList(n)

    def test_note_text_reads_and_writes_from_start_for_length(self):
        ws = self.ws
        ws.Range("B2").AddComment("second")
        r = ws.Range("B2")
        # Excel 16, measured
        self.assertEqual((r.NoteText(Start=2, Length=3), r.NoteText(Start=3), r.NoteText()), ("eco", "cond", "second"))
        r.NoteText("XY", 3, 2)
        self.assertEqual(r.Comment.Text(), "seXYnd")
        r.NoteText("Z", 1)
        self.assertEqual(r.Comment.Text(), "Z")

    def test_create_names_from_labels_that_read_as_references_or_numbers(self):
        from yc import excel

        ws = self.ws
        ws.Range("D10:E15").Value = [["Row1", 5], ["Row 2", 6], ["1st", 7], ["a-b", 8], ["C", 9], [12, 9]]
        ws.Range("D10:E15").CreateNames(Left=True)
        mine = sorted(n.Name for n in excel.ActiveWorkbook.Names if n.RefersTo.startswith(f"={ws.Name}!") or n.RefersTo.startswith(f"='{ws.Name}'!"))
        self.assertEqual(mine, sorted(["Row1_", "Row_2", "_1st", "a_b", "C_"]))  # Excel 16, measured; 12 gives none

    def test_the_dependents_of_an_array_formulas_input_are_all_its_cells(self):
        ws = self.ws
        ws.Range("B2:C2").Value = [[1, 2]]
        ws.Range("B3").Value = 3
        ws.Range("G1:G2").FormulaArray = "=B2:B3*2"
        ws.Range("H1").Formula = "=B2+C2"
        ws.Range("H2").Formula = "=H1*2"
        def cells(rng):
            return sorted(c.Address for a in rng.Areas for c in a.Cells)

        # Excel 16, measured: $G$1:$H$2 and $G$1:$G$2,$H$1 (G2 was left out)
        self.assertEqual(cells(ws.Range("B2").Dependents), ["$G$1", "$G$2", "$H$1", "$H$2"])
        self.assertEqual(cells(ws.Range("B2").DirectDependents), ["$G$1", "$G$2", "$H$1"])

    def test_a_second_tables_filter_keeps_its_hidden_rows_from_delete_ctrl_d_and_python(self):
        ws = self.ws

        def make():
            ws.Cells.Clear()
            for lo in list(ws.ListObjects):
                lo.Delete()
            ws.Range("J1:K3").Value = [["p", "q"], [1, 2], [3, 4]]
            ws.ListObjects.Add(1, ws.Range("J1:K3"), XlListObjectHasHeaders=1)  # the first table: the sheet's buttons
            ws.Range("A1:C6").Value = [["k", "v", "n"], ["a", 1, "x"], ["b", 2, "y"], ["a", 3, "z"], ["b", 4, "w"], ["a", 5, "q"]]
            ws.ListObjects.Add(1, ws.Range("A1:C6"), XlListObjectHasHeaders=1).Range.AutoFilter(Field=1, Criteria1="a")

        def col_c():
            return [ws.Range(f"C{r}").Value2 for r in range(2, 7)]

        make()
        self.keys("g:C2:C6|k:Delete")  # it wiped y and w, which the filter hides
        self.assertEqual(col_c(), [None, "y", None, "w", None])
        make()
        ws.Range("C2").Value = "top"
        self.keys("g:C2:C6|k:c-D")
        self.assertEqual(col_c(), ["top", "y", "top", "w", "top"])
        make()
        ws.Range("C2:C6").Value = "Z"
        self.assertEqual(col_c(), ["Z", "y", "Z", "w", "Z"])

    def test_outline_symbols_and_show_formulas_are_saved_with_the_workbook(self):
        import tempfile

        from yc import excel

        ws = self.ws
        ws.Name = "View12"
        ws.Range("A1").Formula = "=1+1"
        win = excel.ActiveWindow
        win.DisplayOutline = False  # Ctrl+8
        win.DisplayFormulas = True  # Ctrl+`
        path = os.path.join(tempfile.mkdtemp(prefix="yc_r12_"), "view.ycg")
        try:
            excel.ActiveWorkbook.SaveCopyAs(path)
        finally:
            win.DisplayOutline = True
            win.DisplayFormulas = False
        other = yc.launch(path, hidden=True, exe=EXE, lang="en")
        try:
            yc.connect(target=other.pid)
            excel.Worksheets("View12").Activate()
            # Excel keeps both in the sheet's view; the outline symbols came back after a save
            self.assertEqual((excel.ActiveWindow.DisplayOutline, excel.ActiveWindow.DisplayFormulas), (False, True))
        finally:
            other.terminate()
            other.wait(10)
            yc.connect(target=self.proc.pid)

    def test_split_row_splits_a_window_that_isnt_frozen(self):
        from yc import excel

        win = excel.ActiveWindow
        win.FreezePanes = False
        win.Split = False
        try:
            self.ws.Range("C4").Select()
            win.FreezePanes = True
            self.assertEqual((win.SplitRow, win.SplitColumn, win.FreezePanes), (3, 2, True))
            win.SplitRow = 5  # a frozen window stays frozen at the new row
            self.assertEqual((win.SplitRow, win.FreezePanes), (5, True))
            win.FreezePanes = False
            win.SplitRow = 3  # Excel 16, measured: Split True, FreezePanes False
            win.SplitColumn = 2
            self.assertEqual((win.SplitRow, win.SplitColumn, win.FreezePanes, win.Split), (3, 2, False, True))
        finally:
            win.FreezePanes = False
            win.Split = False

    def test_unfreezing_keeps_the_frozen_rows_and_columns_in_view(self):
        from yc import excel, ui

        win = excel.ActiveWindow
        win.FreezePanes = False
        win.Split = False
        win.ScrollRow, win.ScrollColumn = 1, 1
        self.ws.Range("C4").Select()
        win.FreezePanes = True
        self.assertEqual((win.ScrollRow, win.ScrollColumn), (4, 3))
        win.FreezePanes = False  # Excel 16, measured: the window shows A1 again; rows 1:3 had scrolled away
        self.assertEqual((win.ScrollRow, win.ScrollColumn), (1, 1))
        self.ws.Range("C4").Select()
        win.FreezePanes = True
        ui.command("FreezePanes")  # View > Freeze Panes > Unfreeze Panes
        time.sleep(0.3)
        self.assertEqual((win.FreezePanes, win.ScrollRow, win.ScrollColumn), (False, 1, 1))

    def test_autosum_average_count_max_min_on_a_filtered_list_write_the_plain_function(self):
        # feature walk f4-2: Excel 16 (measured 2026-12-10 through ExecuteMso) turns only Sum into a SUBTOTAL while a filter
        # hides rows; Average, Count Numbers, Max and Min write =AVERAGE(...) and the others
        from yc import ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r * 10, r + 0.25, r * 3] for r in range(2, 7)]
        ws.Range("A1:D6").AutoFilter(Field=2, Criteria1=">25")
        for cmd, want in (("AutoAverage", "=AVERAGE(B2:B6)"), ("AutoCount", "=COUNT(B2:B6)"), ("AutoMax", "=MAX(B2:B6)"),
                          ("AutoMin", "=MIN(B2:B6)"), ("AutoSum", "=SUBTOTAL(9,B2:B6)")):
            ws.Range("B7").ClearContents()
            ws.Range("B2:B6").Select()
            self.assertTrue(ui.command(cmd))
            time.sleep(0.3)
            self.assertEqual(ws.Range("B7").Formula, want, cmd)

    def test_unhide_rows_over_only_hidden_rows_of_a_filtered_list_shows_them(self):
        # data_diff seed 2601: Excel 16 (measured through ExecuteMso) keeps the rows a filter hides, and the list's rows
        # hidden by hand, while the selection holds a shown row; a selection whose every row is hidden (B2 the filter
        # hides, B2 and B4 with B4 hidden by hand, row 2) shows them all, as without a filter
        from yc import ui

        ws = self.ws
        for sel, want in (("B2", [4]), ("A2:D2", [4]), ("2:2", [4]), ("B2,D2", [4]), ("B2,B4", []), ("B4", [2]),
                          ("A1:D6", [2, 4]), ("B2,B3", [2, 4]), ("A2:D2,F9", [2, 4])):
            ws.AutoFilterMode = False
            ws.Rows("1:20").Hidden = False
            ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r * 10 - 10, r, r] for r in range(2, 7)]
            ws.Range("A1:D6").AutoFilter(Field=2, Criteria1=">15")  # hides row 2 (10)
            ws.Rows(4).Hidden = True  # by hand
            ws.Range(sel).Select()
            self.assertTrue(ui.command("UnhideRows"))
            time.sleep(0.3)
            self.assertEqual([r for r in range(1, 9) if ws.Rows(r).Hidden], want, sel)

    def test_formats_over_whole_rows_of_a_filtered_list_leave_the_merged_cells_their_runs_cut(self):
        # data_diff seed 2601: rows 2:3 over A1:A2 merged select 1:3; with row 2 filtered out, the rows shown are runs of
        # whole rows, which leave the merged cell they cut alone (Excel 16, measured through ExecuteMso: A1 stays plain),
        # while a whole column's runs are blocks of cells (A:A bolds A1)
        from yc import ui

        ws = self.ws
        for sel, cmd, a1 in (("2:3", "Bold", False), ("1:3", "Bold", False), ("A:A", "Bold", True), ("A1:D3", "Bold", True),
                             ("2:3", "BorderTopThickBottom", None)):
            ws.AutoFilterMode = False
            ws.Cells.Clear()
            ws.Rows("1:20").Hidden = False
            ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r * 10 - 10, r, r] for r in range(2, 7)]
            ws.Range("A1:D6").AutoFilter(Field=2, Criteria1=">15")  # hides row 2 (10)
            ws.Range("A2").ClearContents()
            ws.Range("A1:A2").Merge()
            ws.Range(sel).Select()
            self.assertTrue(ui.command(cmd))
            time.sleep(0.3)
            if cmd == "Bold":
                self.assertEqual((ws.Range("A1").Font.Bold, ws.Range("A3").Font.Bold), (a1, True), sel)
            else:
                self.assertEqual([ws.Range("A1").Borders(k).LineStyle for k in (8, 9)], [-4142, -4142], sel)
                self.assertEqual([ws.Range("A3").Borders(k).LineStyle for k in (8, 9)], [1, 1], sel)

    def test_sort_from_one_cell_leaves_the_selection_on_that_cell(self):
        # feature walk f4-6: Excel 16 (measured 2026-12-10 through ExecuteMso) sorts the list around B4 by column B and
        # leaves B4 selected; YCGrid selected the whole list, so the next key acted on all of it
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:C6").Value = [["n", "q", "p"], ["a", 3, 1], ["b", 1, 2], ["c", 5, 3], ["d", 2, 4], ["e", 4, 5]]
        ws.Range("B4").Select()
        self.assertTrue(ui.command("SortDescending"))
        time.sleep(0.3)
        self.assertEqual([ws.Range(f"B{r}").Value for r in range(2, 7)], [5, 4, 3, 2, 1])
        self.assertEqual((excel.Selection.Address, excel.ActiveCell.Address), ("$B$4", "$B$4"))

    def test_merge_cells_reads_null_over_several_merged_areas(self):
        # feature walk f2-2: Excel 16 (measured 2026-12-10) reads True only when every cell lies in one merged area
        ws = self.ws
        ws.Range("A1:B2").Merge()
        ws.Range("A3:B3").Merge()
        ws.Range("D1:E1").Merge()
        ws.Range("D2:E2").Merge()
        for a in ("A1:B3", "D1:E2", "A1:B2,D1:E1", "A1,A3"):
            self.assertIsNone(ws.Range(a).MergeCells, a)
        for a in ("A1:B2", "B2", "A1", "D1:E1"):
            self.assertIs(ws.Range(a).MergeCells, True, a)
        self.assertIs(ws.Range("G1:H2").MergeCells, False)
        self.assertIsNone(ws.Range("A1:C2").MergeCells)  # merged and plain cells

    def test_an_external_address_names_the_workbook(self):
        # feature walk f1-11: Excel 16 (measured 2026-12-10) gives [Book1]P5!$B$2:$C$3, R1C1 [Book1]P5!R2C2, unquoted
        # after the brackets, and quotes the whole of a name with a space
        ws = self.ws
        book = ws.Parent.Name
        ws.Name = "P5"
        self.assertEqual(ws.Range("B2:C3").Address(External=True), f"[{book}]P5!$B$2:$C$3")
        self.assertEqual(ws.Range("B2").Address(ReferenceStyle=-4150, External=True), f"[{book}]P5!R2C2")
        ws.Name = "My P5"
        self.assertEqual(ws.Range("B2").Address(External=True), f"'[{book}]My P5'!$B$2")
        self.assertEqual(ws.Range("B2").Address(), "$B$2")

    def test_merge_cells_false_on_a_table_changes_nothing(self):
        # feature walk f2-8: Excel 16 (measured 2026-12-10) leaves a table alone, where UnMerge raises; a recorded
        # Alignment block writes .MergeCells = False
        from yc import excel

        ws = self.ws
        ws.Range("A1:C4").Value = [["n", "q", "p"], ["a", 1, 2], ["b", 3, 4], ["c", 5, 6]]
        ws.ListObjects.Add(1, ws.Range("A1:C4"), None, 1)
        ws.Range("B2:C3").MergeCells = False
        ws.Range("B2").MergeCells = False
        self.assertIs(ws.Range("B2:C3").MergeCells, False)
        with self.assertRaises(excel.YcError):
            ws.Range("B2:C3").UnMerge()

    def test_clear_outline_over_a_table_raises_and_keeps_the_outline(self):
        # feature walk f1-31: Excel 16 (measured 2026-12-10) raises and keeps the row group
        from yc import excel

        ws = self.ws
        ws.Range("A1:C6").Value = [["n", "q", "p"]] + [[f"r{r}", r, r * 2] for r in range(2, 7)]
        ws.Range("A2:A3").Rows.Group()
        ws.ListObjects.Add(1, ws.Range("A1:C6"), None, 1)
        with self.assertRaises(excel.YcError):
            ws.Cells.ClearOutline()
        self.assertEqual(ws.Rows(2).OutlineLevel, 2)
        ws.Range("H1:H2").Value = 1
        ws.Range("H1:H2").Rows.Group()  # rows 1:2, the table's rows too: still over the table
        with self.assertRaises(excel.YcError):
            ws.Range("A1").ClearOutline()

    def test_clear_formats_over_a_filtered_list_header_turns_the_filter_off(self):
        # feature walk f4-8: Excel 16 (measured 2026-12-10 through ExecuteMso) turns the AutoFilter off and shows the
        # rows when Clear Formats takes the whole header row; part of it keeps the filter
        from yc import ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r * 10, r + 0.25, r * 3] for r in range(2, 7)]
        ws.Range("A1:D6").AutoFilter(Field=2, Criteria1=">25")
        ws.Range("A1:B6").Select()
        self.assertTrue(ui.command("ClearFormats"))
        time.sleep(0.3)
        self.assertTrue(ws.AutoFilterMode)
        self.assertTrue(ws.Rows(2).Hidden)
        ws.Range("A1:D1").Select()
        self.assertTrue(ui.command("ClearFormats"))
        time.sleep(0.3)
        self.assertFalse(ws.AutoFilterMode)
        self.assertFalse(ws.Rows(2).Hidden)

    def test_hide_detail_moves_the_selection_to_the_summary_row(self):
        # feature walk f4-17: Excel 16 (measured 2026-12-10 through ExecuteMso) moves B3 of rows 3:4 grouped over row 5
        # to B5, B3:C4 to B5:C5; nested under rows 2:3, B3 goes to B4
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r * 10, r + 0.25, r * 3] for r in range(2, 7)]
        ws.Rows("3:4").Group()
        for sel, want in (("B3", "$B$5"), ("B3:C4", "$B$5:$C$5")):
            ws.Rows("3:4").Hidden = False
            ws.Range(sel).Select()
            self.assertTrue(ui.command("HideDetail"))
            time.sleep(0.3)
            self.assertTrue(ws.Rows(3).Hidden)
            self.assertEqual(excel.Selection.Address, want, sel)
            self.assertEqual(excel.ActiveCell.Address, "$B$5")
        ws.Rows("3:4").Hidden = False
        ws.Rows("2:3").Group()
        ws.Range("B3").Select()
        self.assertTrue(ui.command("HideDetail"))
        time.sleep(0.3)
        self.assertEqual(excel.ActiveCell.Address, "$B$4")

    def test_insert_sheet_columns_over_cells_of_a_table_in_several_areas_is_refused(self):
        # feature walk f4-13: Excel 16 (measured 2026-12-10 through ExecuteMso) refuses B2,D4 of a table; one cell inserts
        from yc import ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r, r * 2, r * 3] for r in range(2, 7)]
        lo = ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
        ws.Range("B2,D4").Select()
        ui.command("InsertColumns")
        time.sleep(0.3)
        self.assertEqual(lo.Range.Address, "$A$1:$D$6")
        self.assertEqual(ws.Range("B1").Value, "q")
        ws.Range("B2").Select()
        self.assertTrue(ui.command("InsertColumns"))
        time.sleep(0.3)
        self.assertEqual(lo.Range.Address, "$A$1:$E$6")

    def test_ctrl_enter_over_a_whole_table_removes_it(self):
        # feature walk f5-3: Excel 16 (measured by keys 2026-12-10) leaves 24 sevens and no table; over part of it the
        # table stays
        ws = self.ws
        ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r, r * 2, r * 3] for r in range(2, 7)]
        ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
        self.keys("g:A1:D1|t:7|k:c-Enter")
        self.assertEqual(ws.ListObjects.Count, 1)
        self.keys("g:A1:D6|t:7|k:c-Enter")
        self.assertEqual(ws.ListObjects.Count, 0)
        self.assertEqual([ws.Range(a).Value for a in ("A1", "D1", "B4", "D6")], [7, 7, 7, 7])

    def test_rows_autofit_shows_hidden_rows_but_not_a_filters(self):
        # feature walk f2-5: Excel 16 (measured 2026-12-10) shows rows hidden by hand at their fitted height; over a
        # whole filtered list the filtered rows stay hidden, over rows the filter all hides they show
        ws = self.ws
        ws.Range("A1:A6").Value = [[1], [2], [3], [4], [5], [6]]
        ws.Rows("3:4").Hidden = True
        ws.Rows("1:6").AutoFit()
        self.assertFalse(ws.Rows(3).Hidden)
        self.assertGreater(ws.Rows(3).RowHeight, 0)
        ws.Rows(5).RowHeight = 0
        ws.Range("A5").EntireRow.AutoFit()
        self.assertFalse(ws.Rows(5).Hidden)
        ws.Range("C1:D6").Value = [["k", "v"]] + [[f"r{r}", r * 10] for r in range(2, 7)]
        ws.Range("C1:D6").AutoFilter(Field=2, Criteria1=">35")  # hides rows 2:3
        ws.Rows("1:6").AutoFit()
        self.assertTrue(ws.Rows(2).Hidden)
        self.assertTrue(ws.Rows(3).Hidden)
        ws.Range("C2:D3").Rows.AutoFit()
        self.assertFalse(ws.Rows(2).Hidden)

    def test_number_format_of_a_whole_line_reads_null_when_the_rest_of_it_is_general(self):
        # feature walk f2-16: Excel 16 (measured 2026-12-10) reads Null for Rows(3) after A3:D3 = "0.00" and Columns(2)
        # after B1:B6 = "0.0"; a line formatted whole reads its format
        ws = self.ws
        ws.Range("A1:D6").Value = 1
        ws.Range("A3:D3").NumberFormat = "0.00"
        ws.Range("B1:B6").NumberFormat = "0.0"
        self.assertIsNone(ws.Rows(3).NumberFormat)
        self.assertIsNone(ws.Columns(2).NumberFormat)
        ws.Columns(6).NumberFormat = "0%"
        self.assertEqual(ws.Columns(6).NumberFormat, "0%")
        ws.Rows(8).NumberFormat = "0.000"
        self.assertEqual(ws.Rows(8).NumberFormat, "0.000")
        self.assertIsNone(ws.Columns(9).NumberFormat)  # row 8 formatted crosses it
        self.assertEqual(ws.Range("C3:D3").NumberFormat, "0.00")

    def test_find_select_formulas_and_constants_search_every_area(self):
        # feature walk f4-5: Excel 16 (measured 2026-12-10 through ExecuteMso) searches every area of the selection
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:D1").Value = [["Name", "Qty", "Price", "Total"]]
        for r, (n, q, p) in enumerate((("AAPL", 10, 1.5), ("MSFT", 20, 2.25), ("TSMC", 30, 3)), start=2):
            ws.Range(f"A{r}:C{r}").Value = [[n, q, p]]
            ws.Range(f"D{r}").Formula = f"=B{r}*C{r}"
        ws.Range("A1:D1,D3:D4").Select()
        self.assertTrue(ui.command("SelectFormulas"))
        time.sleep(0.3)
        self.assertEqual((excel.Selection.Address, excel.ActiveCell.Address), ("$D$3:$D$4", "$D$3"))
        ws.Range("A1:A2,C1:D2").Select()
        self.assertTrue(ui.command("SelectConstants"))
        time.sleep(0.3)
        self.assertEqual(sorted(excel.Selection.Address.split(",")), sorted(["$A$1:$A$2", "$D$1", "$C$1:$C$2"]))

    def test_clear_contents_over_areas_one_of_them_locked_changes_nothing(self):
        # feature walk f2-20: Excel 16 (measured 2026-12-10) raises and keeps B2, whatever the order of the areas
        from yc import excel

        ws = self.ws
        ws.Range("A1:E6").Value = 3
        ws.Range("B2:C4").Locked = False
        ws.Protect()
        try:
            for a in ("B2,A5", "A5,B2"):
                with self.assertRaises(excel.YcError):
                    ws.Range(a).ClearContents()
                self.assertEqual(ws.Range("B2").Value, 3, a)
            with self.assertRaises(excel.YcError):
                ws.Range("B2,A5").Clear()
            self.assertEqual(ws.Range("B2").Value, 3)
            ws.Range("B2,C3").ClearContents()  # both unlocked
            self.assertIsNone(ws.Range("C3").Value)
        finally:
            ws.Unprotect()

    def test_find_over_rows_a_filter_all_hides_searches_them(self):
        # feature walk f2-6: Excel 16 (measured 2026-12-10) finds A4 in A3:B4 filtered out with xlFormulas; over the
        # whole list the hidden rows are passed over, and xlValues finds nothing either way
        ws = self.ws
        ws.Range("A1:B6").Value = [["h", "n"], ["b", 3], ["a", 1], ["c", 2], ["a", 5], ["d", 4]]
        ws.Range("A1:B6").AutoFilter(Field=2, Criteria1=">2")  # hides rows 3:4
        found = ws.Range("A3:B4").Find(What="c", LookIn=-4123, LookAt=1)
        self.assertIsNotNone(found)
        self.assertEqual(found.Address, "$A$4")
        self.assertIsNone(ws.Range("A1:B6").Find(What="c", LookIn=-4123, LookAt=1))
        self.assertIsNone(ws.Range("A3:B4").Find(What="c", LookIn=-4163, LookAt=1))

    def test_show_detail_of_several_rows_raises(self):
        # feature walk f1-13: Excel 16 (measured 2026-12-10) raises for Rows("2:4") under A2:A4 grouped and hides
        # nothing; the summary row, and one row of the group, collapse it
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = 1
        ws.Range("A2:A4").Rows.Group()
        with self.assertRaises(excel.YcError):
            ws.Rows("2:4").ShowDetail = False
        self.assertFalse(ws.Rows(3).Hidden)
        ws.Rows(5).ShowDetail = False
        self.assertTrue(ws.Rows(3).Hidden)
        ws.Rows(5).ShowDetail = True
        ws.Rows(3).ShowDetail = False
        self.assertTrue(ws.Rows(2).Hidden)

    def test_freeze_panes_from_the_top_left_cell_freezes_at_the_middle_of_the_window(self):
        # feature walk f4-16: Excel 16 (measured 2026-12-10 through ExecuteMso) freezes A1's window at its middle (SplitRow
        # 20, SplitColumn 9 there; the place follows the window's size); YCGrid froze nothing and said "Panes frozen"
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1").Select()
        win = excel.ActiveWindow
        try:
            self.assertTrue(ui.command("FreezePanes"))
            time.sleep(0.3)
            self.assertTrue(win.FreezePanes)
            self.assertGreater(win.SplitRow, 1)
            self.assertGreater(win.SplitColumn, 1)
        finally:
            win.FreezePanes = False

    def test_autofilter_over_empty_cells_raises(self):
        # feature walks f8-34, f9-29: Excel 16 (measured 2026-12-10) refuses a filter over cells that hold nothing (A10:C12
        # under a list, the empty row 7 under it); over the list with empty cells around it the filter is cut to the data
        from yc import excel

        ws = self.ws
        ws.Range("A1:C4").Value = [["h1", "h2", "h3"], ["a", 1, 2], ["b", 3, 4], ["c", 5, 6]]
        with self.assertRaises(excel.YcError):
            ws.Range("A10:C12").AutoFilter()
        with self.assertRaises(excel.YcError):
            ws.Range("7:7").AutoFilter(Field=3, Criteria1=1)
        self.assertFalse(ws.AutoFilterMode)
        ws.Range("A1:D6").AutoFilter()
        self.assertTrue(ws.AutoFilterMode)

    def test_goto_a_hidden_sheet_raises_and_stays(self):
        # feature walk f9-52: Excel 16 (measured 2026-12-10) raises and keeps the active sheet
        from yc import excel

        ws = self.ws
        hidden = excel.Worksheets.Add(After=ws)
        hidden.Name = "Gh_b" + str(ws.Index)
        ws.Activate()
        hidden.Visible = excel.xlSheetHidden
        try:
            with self.assertRaises(excel.YcError):
                excel.Application.Goto(hidden.Range("B2"))
            self.assertEqual(excel.ActiveSheet.Name, ws.Name)
        finally:
            hidden.Visible = excel.xlSheetVisible
            ws.Activate()

    def test_add_comment_asks_only_the_first_area(self):
        # feature walk f9-41: Excel 16 (measured 2026-12-10) puts the note on E2 of E2,G4:G5; D1:D2 raises
        from yc import excel

        ws = self.ws
        ws.Range("E2,G4:G5").AddComment("note")
        self.assertEqual(ws.Comments.Count, 1)
        self.assertEqual(ws.Comments(1).Parent.Address, "$E$2")
        with self.assertRaises(excel.YcError):
            ws.Range("D1:D2").AddComment("x")

    def test_names_of_the_workbook_give_the_active_sheets_own_name_first(self):
        # feature walk f9-12: Excel 16 (measured 2026-12-10) gives the sheet's own name while that sheet is active, the
        # workbook's from another sheet
        from yc import excel

        ws = self.ws
        ws.Range("A1:A5").Value = 2
        nm = "dup_" + str(ws.Index)
        excel.ActiveWorkbook.Names.Add(Name=nm, RefersTo=f"='{ws.Name}'!$A$1")
        ws.Names.Add(Name=nm, RefersTo=f"='{ws.Name}'!$A$2:$A$3")
        self.assertIn("$A$2:$A$3", excel.ActiveWorkbook.Names(nm).RefersTo)
        other = excel.Worksheets.Add(After=ws)
        try:
            self.assertIn("$A$1", excel.ActiveWorkbook.Names(nm).RefersTo)
        finally:
            ws.Activate()

    def test_list_row_delete_on_a_filtered_table_raises(self):
        # feature walk f8-42: Excel 16 (measured 2026-12-10) refuses ListRows(i).Delete while the table's filter hides rows
        from yc import excel

        ws = self.ws
        ws.Range("A1:B5").Value = [["Sym", "Qty"], ["a", 1], ["b", 2], ["c", 3], ["d", 4]]
        lo = ws.ListObjects.Add(1, ws.Range("A1:B5"), None, 1)
        lo.Range.AutoFilter(Field=2, Criteria1=">2")
        for i in (1, 3):
            with self.assertRaises(excel.YcError):
                lo.ListRows(i).Delete()
        self.assertEqual(lo.ListRows.Count, 4)
        lo.Range.AutoFilter(Field=2)
        lo.ListRows(1).Delete()
        self.assertEqual(lo.ListRows.Count, 3)

    def test_code_cannot_filter_a_protected_sheet_that_only_allows_filtering(self):
        # feature walk f9-22: Excel 16 (measured 2026-12-10) refuses Range.AutoFilter and ShowAllData from code on a sheet
        # protected with AllowFiltering; UserInterfaceOnly lets code in
        from yc import excel

        ws = self.ws
        ws.Range("A1").Value = "h"
        ws.Range("A2:A4").Value = 3
        ws.Range("A3").Value = 1
        ws.Range("A1:A4").AutoFilter()
        ws.Protect(AllowFiltering=True)
        try:
            with self.assertRaises(excel.YcError):
                ws.Range("A1:A4").AutoFilter(Field=1, Criteria1="3")
            self.assertFalse(ws.Rows(3).Hidden)
        finally:
            ws.Unprotect()
        ws.Protect(AllowFiltering=True, UserInterfaceOnly=True)
        try:
            ws.Range("A1:A4").AutoFilter(Field=1, Criteria1="3")
            self.assertTrue(ws.Rows(3).Hidden)
            ws.ShowAllData()
            self.assertFalse(ws.Rows(3).Hidden)
        finally:
            ws.Unprotect()

    def test_a_sheet_that_allows_formatting_cells_takes_a_font_size_and_a_rule(self):
        # feature walk f9-44: Excel 16 (measured 2026-12-10) takes Font.Size and FormatConditions.Add under
        # AllowFormattingCells; Validation.Add stays refused
        from yc import excel

        ws = self.ws
        ws.Range("A1:C3").Value = 1
        ws.Protect(AllowFormattingCells=True)
        try:
            ws.Range("A1").Font.Size = 20
            self.assertEqual(ws.Range("A1").Font.Size, 20)
            ws.Range("A2").FormatConditions.Add(Type=1, Operator=5, Formula1="0")
            self.assertEqual(ws.Range("A2").FormatConditions.Count, 1)
            with self.assertRaises(excel.YcError):
                ws.Range("A3").Validation.Add(Type=1, AlertStyle=1, Operator=1, Formula1="0", Formula2="9")
        finally:
            ws.Unprotect()
        ws.Protect()
        try:
            with self.assertRaises(excel.YcError):
                ws.Range("B1").Font.Size = 20
            self.assertEqual(ws.Range("B1").Font.Size, 11)
        finally:
            ws.Unprotect()

    def test_add_indent_and_style_over_cells_that_differ_read_null(self):
        # feature walks f7-7, f7-9: Excel 16 (measured 2026-12-10) reads Null for AddIndent and Style over cells that differ
        ws = self.ws
        ws.Range("A1").AddIndent = True
        self.assertIsNone(ws.Range("A1:B1").AddIndent)
        self.assertTrue(ws.Range("A1").AddIndent)
        ws.Range("B2").Style = "Percent"
        self.assertIsNone(ws.Range("B2:C2").Style)
        self.assertEqual(ws.Range("B2").Style.Name, "Percent")

    def test_a_web_address_without_a_path_gets_its_slash(self):
        # feature walk f9-17: Excel 16 (measured 2026-12-10) writes https://example.com/; a path or www. stays as given
        ws = self.ws
        ws.Hyperlinks.Add(Anchor=ws.Range("A1"), Address="https://example.com")
        self.assertEqual(ws.Range("A1").Value, "https://example.com/")
        self.assertEqual(ws.Range("A1").Hyperlinks(1).Address, "https://example.com/")
        ws.Hyperlinks.Add(Anchor=ws.Range("A2"), Address="https://example.com/x?a=1")
        self.assertEqual(ws.Range("A2").Hyperlinks(1).Address, "https://example.com/x?a=1")

    def test_move_and_copy_after_a_hidden_last_sheet_go_before_it(self):
        # feature walk f9-19: Excel 16 (measured 2026-12-10) puts the sheet after the last shown sheet, before the hidden
        # one it was placed after
        from yc import excel

        n = excel.Worksheets.Count
        last = excel.Worksheets(n)
        a = excel.Worksheets.Add(After=last)
        b = excel.Worksheets.Add(After=a)
        h = excel.Worksheets.Add(After=b)
        h.Visible = excel.xlSheetHidden
        try:
            a.Move(After=excel.Worksheets(excel.Worksheets.Count))
            self.assertEqual([excel.Worksheets(i).Name for i in range(n + 1, n + 4)], [b.Name, a.Name, h.Name])
            b.Copy(After=excel.Worksheets(excel.Worksheets.Count))
            self.assertEqual(excel.Worksheets(excel.Worksheets.Count).Name, h.Name)
            self.assertEqual(excel.Worksheets(excel.Worksheets.Count - 1).Name, b.Name + " (2)")
        finally:
            h.Visible = excel.xlSheetVisible

    def test_a_print_area_reads_as_excel_writes_its_address(self):
        # feature walk f4-15: Excel 16 (measured 2026-12-10, Set Print Area through ExecuteMso) reads $C$3, $2:$3, $B:$C and
        # $B$2,$D$4; YCGrid read $C$3:$C$3, $A$2:$XFD$3, $B$1:$C$1048576 and $B$2:$B$2,$D$4:$D$4
        from yc import ui

        ws = self.ws
        for sel, want in (("C3", "$C$3"), ("2:3", "$2:$3"), ("B:C", "$B:$C"), ("B2,D4", "$B$2,$D$4"), ("B2:C4", "$B$2:$C$4")):
            ws.Range(sel).Select()
            self.assertTrue(ui.command("SetPrintArea"))
            time.sleep(0.3)
            self.assertEqual(ws.PageSetup.PrintArea, want, sel)

    def test_a_column_width_reads_with_two_decimals_and_a_narrow_one_as_set(self):
        # feature walk f2-4: Excel 16 (measured 2026-12-10) reads widths with two decimals (US Excel's default 8.43, 12.345
        # set reads the 12.29 its pixels make) and a column under one character as set (0.5); YCGrid read
        # 8.428571428571429, 12.285714285714286 and 0.5714285714285714
        ws = self.ws
        self.assertEqual(ws.Columns("D").ColumnWidth, 8.43)
        ws.Columns("B").ColumnWidth = 12.345
        self.assertEqual(ws.Columns("B").ColumnWidth, 12.29)
        ws.Columns("E").ColumnWidth = 0.5
        self.assertEqual(ws.Columns("E").ColumnWidth, 0.5)
        ws.Columns("F").ColumnWidth = 1
        self.assertEqual(ws.Columns("F").ColumnWidth, 1)

    def test_increase_and_decrease_decimal_keep_accountings_zero_section(self):
        # feature walk f4-4: Excel 16 (measured 2026-12-10 through ExecuteMso) changes only the number sections of US
        # Accounting and Comma Style; YCGrid gave the zero section's "-"?? one ? per decimal
        from yc import ui

        ws = self.ws
        acc = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
        ws.Range("A1:A3").Value = [[1.5], [0], [-2.25]]
        ws.Range("A1:A3").NumberFormat = acc
        ws.Range("A1:A3").Select()
        self.assertTrue(ui.command("DecimalDecrease"))
        time.sleep(0.3)
        self.assertEqual(ws.Range("A1").NumberFormat, '_($* #,##0.0_);_($* (#,##0.0);_($* "-"??_);_(@_)')
        self.assertTrue(ui.command("DecimalDecrease"))
        time.sleep(0.3)
        self.assertEqual(ws.Range("A1").NumberFormat, '_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)')
        ws.Range("A1:A3").NumberFormat = acc
        self.assertTrue(ui.command("DecimalIncrease"))
        time.sleep(0.3)
        self.assertEqual(ws.Range("A1").NumberFormat, '_($* #,##0.000_);_($* (#,##0.000);_($* "-"??_);_(@_)')

    def test_intersect_joins_pieces_of_one_column_into_one_area(self):
        # feature walk f1-5: Excel 16 (measured 2026-12-10) gives one area for each; YCGrid kept every piece
        from yc.excel import Intersect

        ws = self.ws
        self.assertEqual(Intersect(ws.Range("A1:A2,A3:A4"), ws.Range("A1:A9")).Address, "$A$1:$A$4")
        self.assertEqual(Intersect(ws.Range("B2,B3,B4"), ws.Range("B:B")).Address, "$B$2:$B$4")
        self.assertEqual(Intersect(ws.Range("A1:D2,A3:C3,A4:B4,D4,A5:D6"), ws.Range("D3:E5")).Address, "$D$4:$D$5")
        self.assertEqual(Intersect(ws.Range("A1:B2,D1:E2"), ws.Range("A1:E1")).Address, "$A$1:$B$1,$D$1:$E$1")

    def test_filter_outline_and_print_area_commands_gray_with_nothing_to_act_on(self):
        # feature walk f4-11: Excel 16 (measured 2026-12-10: GetEnabledMso False, ExecuteMso raises) grays Clear and
        # Reapply without a filter, Show / Hide Detail without an outline and Add to Print Area without a print area
        from yc import ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r, r + 1, r + 2] for r in range(2, 7)]
        ws.Range("B3").Select()
        time.sleep(0.3)
        for cmd in ("ClearFilter", "ReapplyFilter", "ShowDetail", "HideDetail", "AddToPrintArea"):
            self.assertFalse(ui.command(cmd), cmd)
        self.assertEqual(ws.PageSetup.PrintArea, "")
        ws.Range("A1:D6").AutoFilter(Field=2, Criteria1=">3")
        ws.Rows("3:4").Group()
        ws.PageSetup.PrintArea = "A1:B2"
        ws.Range("B3").Select()
        time.sleep(0.3)
        for cmd in ("ReapplyFilter", "HideDetail", "ShowDetail", "AddToPrintArea", "ClearFilter"):
            self.assertTrue(ui.command(cmd), cmd)

    def test_a_formula_over_several_areas_of_a_calculated_column_writes_only_them(self):
        # feature walk f2-21: Excel 16 (measured 2026-12-10) writes =ROW() into E2 and E5 and keeps =B3*2, =B4*2, =B6*2;
        # YCGrid replaced the whole calculated column
        ws = self.ws
        ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"]] + [[f"r{r}", r, r + 1, r + 2] for r in range(2, 7)]
        ws.Range("A1").Value = "h0"
        ws.Range("E1").Value = "e"
        ws.Range("E2:E6").Formula = "=B2*2"
        ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
        ws.Range("E2,E5").Formula = "=ROW()"
        self.assertEqual([ws.Range(f"E{r}").Formula for r in range(2, 7)], ["=ROW()", "=B3*2", "=B4*2", "=ROW()", "=B6*2"])
        ws.Range("A2:E2,A5:E5").Formula = "=COLUMN()"
        self.assertEqual([ws.Range(f"E{r}").Formula for r in range(2, 7)], ["=COLUMN()", "=B3*2", "=B4*2", "=COLUMN()", "=B6*2"])

    def test_a_table_added_without_a_source_takes_the_selection_as_it_is(self):
        # feature walk f1-18: Excel 16 (measured 2026-12-10) makes the table over the selection with its empty rows: A1:C6
        # over data in A1:C4 is $A$1:$C$6, A2:C6 is $A$2:$C$7 (no header guessed: one is added above); YCGrid cut both
        from yc import excel

        ws = self.ws
        data = [["k", "v", "w"], ["a", 1, 2], ["b", 3, 4], ["c", 5, 6]]
        ws.Range("A1:C4").Value = data
        ws.Range("A1:C6").Select()
        self.assertEqual(ws.ListObjects.Add().Range.Address, "$A$1:$C$6")
        ws2 = excel.Worksheets.Add(After=ws)
        ws2.Range("A1:C4").Value = data
        ws2.Range("A2:C6").Select()
        self.assertEqual(ws2.ListObjects.Add().Range.Address, "$A$2:$C$7")
        ws3 = excel.Worksheets.Add(After=ws2)
        ws3.Range("A1:C4").Value = data
        self.assertEqual(ws3.ListObjects.Add(1, ws3.Range("A1:C6")).Range.Address, "$A$1:$C$4")  # a Source given is cut

    def test_autofilter_from_a_merged_cell_filters_the_list_around_it(self):
        # feature walk f1-19: Excel 16 (measured 2026-12-10) takes one merged cell as one cell: the filter goes on the list
        # $A$1:$E$6; YCGrid filtered the merged cell's columns from its row down
        from yc import excel

        data = [["h1", "h2", "h3", "h4", "h5"], ["b", 3, 1.5, "x", 1], ["a", 1, 2.5, None, 2], ["c", 2, None, "y", 3],
                ["a", 5, 4.5, "z", 4], ["d", 4, 5.5, "x", 5]]
        ws = self.ws
        ws.Range("A1:E6").Value = data
        ws.Range("B3:C4").Merge()
        ws.Range("B3").Select()
        excel.Selection.AutoFilter()
        self.assertEqual(ws.AutoFilter.Range.Address, "$A$1:$E$6")
        ws2 = excel.Worksheets.Add(After=ws)
        ws2.Range("A1:E6").Value = data
        ws2.Range("A1:D5").Merge()
        ws2.Range("A1:D5").Select()
        excel.Selection.AutoFilter()
        self.assertEqual(ws2.AutoFilter.Range.Address, "$A$1:$E$6")

    def test_sort_over_a_whole_table_and_empty_lines_beside_it_raises(self):
        # feature walk f1-21: Excel 16 (measured 2026-12-10) raises for A1:D7 or A1:E6 over a table on A1:D6 and sorts
        # nothing; YCGrid sorted the table
        import yc

        ws = self.ws
        ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"],
                                   ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
        ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
        for rng in ("A1:D7", "A1:E6"):
            with self.assertRaises(yc.YcError, msg=rng):
                ws.Range(rng).Sort(Key1=ws.Range("B1"), Order1=2, Header=1)
            self.assertEqual([ws.Range(f"B{r}").Value for r in range(2, 7)], [3, 1, 2, 5, 4], rng)

    def test_unlist_shows_the_rows_hidden_inside_the_table(self):
        # feature walk f1-30: Excel 16 (measured 2026-12-10) shows row 4, hidden by hand, when the table is converted to a
        # range, and ShowAllData shows it under a criterion; YCGrid left it hidden
        ws = self.ws
        data = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"], ["a", 5, 4.5, "z"],
                ["d", 4, 5.5, "x"]]
        ws.Range("A1:D6").Value = data
        ws.Rows(4).Hidden = True
        ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1).Unlist()
        self.assertFalse(ws.Rows(4).Hidden)
        ws.Rows(4).Hidden = True
        ws.Range("A1:D6").AutoFilter(Field=1, Criteria1="a")
        ws.ShowAllData()
        self.assertEqual([ws.Rows(r).Hidden for r in range(2, 7)], [False] * 5)

    def test_sort_keeps_orientation_from_the_sort_before(self):
        # feature walk f1-14: Excel 16 (measured 2026-12-10) saves Orientation: a sort without it after one left to right
        # sorts left to right again (A4:B7's columns by row 4: the number before the text, so nothing moves)
        ws = self.ws
        try:
            ws.Range("A1:D2").Value = [[3, 1, 4, 2], ["c", "a", "d", "b"]]
            ws.Range("A1:D2").Sort(Key1=ws.Range("A1"), Order1=1, Orientation=2, Header=2)
            self.assertEqual([ws.Range("A1:D1").Cells(1, c).Value for c in range(1, 5)], [1, 2, 3, 4])
            ws.Range("A4:B7").Value = [[3, "c"], [1, "a"], [4, "d"], [2, "b"]]
            ws.Range("A4:B7").Sort(Key1=ws.Range("A4"), Order1=1, Header=2)
            self.assertEqual([ws.Range(f"A{r}").Value for r in range(4, 8)], [3, 1, 4, 2])
        finally:
            ws.Range("A9:A10").Value = [[2], [1]]
            ws.Range("A9:A10").Sort(Key1=ws.Range("A9"), Order1=1, Orientation=1, Header=2)  # top to bottom again for later tests

    def test_a_table_starting_above_the_autofilter_header_is_refused(self):
        # feature walk f1-26 (TF4): Excel 16 (measured 2026-12-10) raises for a table that starts a row above the filter's
        # header row and keeps the filter; YCGrid made the table
        import yc

        ws = self.ws
        ws.Range("A2:D7").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"],
                                   ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
        ws.Range("A2:D7").AutoFilter()
        with self.assertRaises(yc.YcError):
            ws.ListObjects.Add(1, ws.Range("A1:D7"), None, 1)
        self.assertEqual((ws.ListObjects.Count, ws.AutoFilter.Range.Address), (0, "$A$2:$D$7"))

    def test_a_name_without_a_sheet_takes_the_active_sheet(self):
        # feature walk f1-9: Excel 16 (measured 2026-12-10) gives RefersTo "=$B$2:$B$6" the active sheet at once: it reads
        # ='K4'!$B$2:$B$6, follows the rows inserted there, and =SUM(myblk) on another sheet sums K4's cells
        from yc import excel

        ws = self.ws
        ws.Range("B1:B6").Value = [[1], [2], [3], [4], [5], [6]]
        excel.ActiveWorkbook.Names.Add(Name="myblk_f19", RefersTo="=$B$2:$B$6")
        self.assertEqual(excel.ActiveWorkbook.Names("myblk_f19").RefersTo, f"={ws.Name}!$B$2:$B$6")
        ws.Rows(1).Insert()
        self.assertEqual(excel.ActiveWorkbook.Names("myblk_f19").RefersTo, f"={ws.Name}!$B$3:$B$7")
        ws2 = excel.Worksheets.Add(After=ws)
        ws2.Range("B1:B6").Value = [[10], [20], [30], [40], [50], [60]]
        ws2.Range("D2").Formula = "=SUM(myblk_f19)"
        self.assertEqual(ws2.Range("D2").Value, 20)
        excel.ActiveWorkbook.Names("myblk_f19").Delete()

    def test_the_sort_object_sorts_only_the_range_set_inside_a_table(self):
        # feature walk f2-13: Excel 16 (measured 2026-12-10) sorts only B2:C4 of a table on A1:E6 (B2:B6 reads 3, 2, 1, 5,
        # 4; column A unchanged), and A2:E4 rows 2:4 only; YCGrid sorted the whole data body
        ws = self.ws
        ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"],
                                   ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
        ws.Range("E1").Value = "h5"
        ws.Range("E2:E6").Formula = "=B2*2"
        ws.ListObjects.Add(1, ws.Range("A1:E6"), None, 1)
        srt = ws.Sort
        srt.SortFields.Clear()
        srt.SortFields.Add2(Key=ws.Range("B2:B4"), Order=2)
        srt.SetRange(ws.Range("B2:C4"))
        srt.Header = 2
        srt.Apply()
        self.assertEqual([ws.Range(f"B{r}").Value for r in range(2, 7)], [3, 2, 1, 5, 4])
        self.assertEqual([ws.Range(f"A{r}").Value for r in range(2, 7)], ["b", "a", "c", "a", "d"])

    def test_a_font_size_is_from_1_to_409_in_steps_of_a_twentieth(self):
        # feature walks f14-13, f7-21: Excel 16 (measured 2026-12-10) raises for 0.5, 410 and 1E+9 and keeps the size it
        # had; 1.3 reads 1.3 and 10.33 reads 10.35. YCGrid took 1E+9 (the row grew past the screen) and read float noise
        import yc

        ws = self.ws
        ws.Range("A1").Value = "x"
        for bad in (0.5, 0, -1, 410, 1e9):
            with self.assertRaises(yc.YcError, msg=bad):
                ws.Range("A1").Font.Size = bad
        self.assertEqual(ws.Range("A1").Font.Size, 11)
        for given, read in ((1, 1), (409, 409), (1.3, 1.3), (10.33, 10.35)):
            ws.Range("A1").Font.Size = given
            self.assertEqual(ws.Range("A1").Font.Size, read, given)
        ws.Range("A1").Font.Size = 11

    def test_an_indent_goes_up_to_250(self):
        # feature walks f7-6, f7-21: Excel 16 (measured 2026-12-10) reads 250 back and raises for 251; YCGrid cut it to 15
        import yc

        ws = self.ws
        ws.Range("A1").Value = "x"
        ws.Range("A1").IndentLevel = 250
        self.assertEqual(ws.Range("A1").IndentLevel, 250)
        with self.assertRaises(yc.YcError):
            ws.Range("A1").IndentLevel = 251
        self.assertEqual(ws.Range("A1").IndentLevel, 250)
        ws.Range("A1").IndentLevel = 2
        self.assertEqual(ws.Range("A1").IndentLevel, 2)

    def test_every_cell_of_an_array_formula_has_the_formula(self):
        # feature walk f11-16: Excel 16 (measured 2026-12-10) reads HasFormula True for every cell of {=B2:B4*2}; YCGrid
        # read False past the first, and a macro clearing the cells without formulas cleared part of the array
        ws = self.ws
        ws.Range("B2:B4").Value = [[1], [2], [3]]
        ws.Range("G1:G3").FormulaArray = "=B2:B4*2"
        self.assertEqual([ws.Range(f"G{r}").HasFormula for r in (1, 2, 3)], [True, True, True])
        self.assertTrue(ws.Range("G1:G3").HasFormula)
        ws.Range("I1").Formula2 = "=SEQUENCE(3)"
        self.assertEqual([ws.Range(f"I{r}").HasFormula for r in (1, 2)], [True, False])

    def test_a_nanosecond_numpy_time_is_written_as_a_date(self):
        # feature walk f14-18: datetime64[ns] with digits past the microsecond went as an int, 1.70407E+18 in General;
        # it is written as the date and time (to the microsecond), as a [us] array and write_frame write it
        try:
            import numpy as np
        except ImportError:
            self.skipTest("numpy is not installed")
        ws = self.ws
        a = np.array(["2024-01-01T09:30:00.123456789"], "datetime64[ns]")
        ws.Range("A1").Value = a.reshape(1, 1)
        ws.Range("B1").Value = np.datetime64("2024-01-01T09:30:00.123456789")
        for cell in ("A1", "B1"):
            v = ws.Range(cell).Value2
            self.assertAlmostEqual(v, 45292 + (9.5 * 3600 + 0.123456) / 86400, places=9, msg=cell)

    def test_a_name_on_a_sheet_named_like_a_cell_reads_quoted(self):
        # feature walk f9-16: Excel 16 (measured 2026-12-10) reads ='N1'!$A$2:$A$4 back; YCGrid kept =N1!$A$2:$A$4
        from yc import excel

        ws = excel.Worksheets.Add(After=self.ws)
        ws.Name = "N1"
        try:
            excel.ActiveWorkbook.Names.Add(Name="nAbs_f916", RefersTo="=N1!$A$2:$A$4")
            self.assertEqual(excel.ActiveWorkbook.Names("nAbs_f916").RefersTo, "='N1'!$A$2:$A$4")
            excel.ActiveWorkbook.Names("nAbs_f916").Delete()
        finally:
            excel.Application.DisplayAlerts = False
            ws.Delete()

    def test_range_of_a_relative_name_reads_it_from_a1(self):
        # feature walk f9-35: Excel 16 (measured 2026-12-10) reads Range("relM") of =Sheet!B2 (typed with A1 active) as
        # $B$2 whatever cell is active, while RefersToRange follows the active cell; YCGrid followed it in both, and
        # Range("relM").Value = 7 wrote F6
        from yc import excel

        ws = self.ws
        ws.Range("A1").Select()
        excel.ActiveWorkbook.Names.Add(Name="relM_f935", RefersTo=f"={ws.Name}!B2")
        ws.Range("C3").Select()
        self.assertEqual(ws.Range("relM_f935").Address, "$B$2")
        self.assertEqual(excel.ActiveWorkbook.Names("relM_f935").RefersToRange.Address, "$D$4")
        ws.Range("E5").Select()
        ws.Range("relM_f935").Value = 7
        self.assertEqual((ws.Range("B2").Value, ws.Range("F6").Value), (7, None))
        excel.ActiveWorkbook.Names("relM_f935").Delete()

    def test_a_relative_name_keeps_the_sheet_it_was_made_on(self):
        # feature walk f11-18: Excel 16 (measured 2026-12-10) reads RefersTo =Main!B3 for =RC[-1] made on Main's C3, and
        # =LeftCell on another sheet's C3 reads Main's B3 (9), not that sheet's (100)
        from yc import excel

        ws = self.ws
        ws.Range("B3").Value = 9
        ws.Range("C3").Select()
        excel.ActiveWorkbook.Names.Add(Name="LeftCell_f1118", RefersToR1C1="=RC[-1]")
        self.assertEqual(excel.ActiveWorkbook.Names("LeftCell_f1118").RefersTo, f"={ws.Name}!B3")
        other = excel.Worksheets.Add(After=ws)
        other.Range("B3").Value = 100
        other.Range("C3").Formula = "=LeftCell_f1118"
        self.assertEqual(other.Range("C3").Value, 9)
        excel.ActiveWorkbook.Names("LeftCell_f1118").Delete()

    def test_a_table_around_the_active_cell_leaves_its_totals_row_out(self):
        # feature walks f8-31, f9-31: Excel 16 (measured 2026-12-10) makes ListObjects.Add() from A1 over A1:B4, the
        # row of =SUBTOTAL(9,B2:B4) left outside; YCGrid took it in as a data row
        ws = self.ws
        ws.Range("A1:B4").Value = [["Sym", "Qty"], ["a", 1], ["b", 2], ["c", 3]]
        ws.Range("A5").Value = "Total"
        ws.Range("B5").Formula = "=SUBTOTAL(9,B2:B4)"
        ws.Range("A1").Select()
        lo = ws.ListObjects.Add()
        self.assertEqual((lo.Range.Address, lo.ShowTotals), ("$A$1:$B$4", False))
        self.assertEqual(ws.Range("B5").Formula, "=SUBTOTAL(9,B2:B4)")

    def test_deleting_every_frozen_row_keeps_one_frozen(self):
        # feature walk f9-13: Excel 16 (measured 2026-12-10) keeps the row that moves up frozen: FreezePanes True,
        # SplitRow 1, ScrollRow 2; YCGrid unfroze the window
        from yc import excel

        ws = self.ws
        win = excel.ActiveWindow
        ws.Range("A1:A10").Value = [[i] for i in range(1, 11)]
        ws.Range("A3").Select()
        win.FreezePanes = True
        try:
            ws.Rows("1:2").Delete()
            time.sleep(0.3)
            self.assertEqual((win.FreezePanes, win.SplitRow, win.ScrollRow), (True, 1, 2))
        finally:
            win.FreezePanes = False

    def test_unlist_turns_a_totals_reference_without_totals_into_the_table_range(self):
        # feature walk f9-10: Excel 16 (measured 2026-12-10) writes the whole table's range; YCGrid left tblU[#Totals]
        ws = self.ws
        ws.Range("A1").Value = "k"
        ws.Range("B1").Value = "v"
        ws.Range("A2:B4").Value = 3
        ws.ListObjects.Add(1, ws.Range("A1:B4"), None, 1).Name = "tblU_f910"
        ws.Range("E4").Formula = "=SUM(tblU_f910[#Totals])"
        ws.ListObjects(1).Unlist()
        self.assertEqual(ws.Range("E4").Formula.replace("'", ""), f"=SUM({ws.Name}!$A$1:$B$4)")

    def test_moving_a_sheet_after_itself_keeps_a_3d_reference(self):
        # feature walk f9-45: Excel 16 (measured 2026-12-10) changes nothing; YCGrid dropped the sheet from M1a:M1b
        from yc import excel

        made = []
        try:
            for name, v in (("M1c_f945", 100), ("M1b_f945", 10), ("M1a_f945", 1)):
                s = excel.Worksheets.Add(After=self.ws)
                s.Name = name
                s.Range("A1:A4").Value = v
                made.append(s)
            ws = self.ws
            ws.Range("H6").Formula = "=SUM(M1a_f945:M1b_f945!A1:A2)"
            self.assertEqual(ws.Range("H6").Value, 22)
            excel.Worksheets("M1a_f945").Move(After=excel.Worksheets("M1a_f945"))
            self.assertEqual(ws.Range("H6").Formula, "=SUM(M1a_f945:M1b_f945!A1:A2)")
            self.assertEqual(ws.Range("H6").Value, 22)
        finally:
            excel.Application.DisplayAlerts = False
            for s in made:
                s.Delete()

    def test_a_spin_button_writes_its_value_when_linked(self):
        # feature walk f12-7: Excel 16 (measured 2026-12-10) writes 4 into E1 as soon as LinkedCell is set, and 7 for a
        # scroll bar; YCGrid left the cells empty until the first click
        ws = self.ws
        sp = ws.Shapes.AddFormControl(9, 100, 30, 20, 60)
        sp.ControlFormat.Max = 10
        sp.ControlFormat.SmallChange = 2
        sp.ControlFormat.Value = 4
        sp.ControlFormat.LinkedCell = "$E$1"
        self.assertEqual(ws.Range("E1").Value, 4)
        sb = ws.Shapes.AddFormControl(8, 140, 30, 20, 60)
        sb.ControlFormat.Max = 50
        sb.ControlFormat.Value = 7
        sb.ControlFormat.LinkedCell = "$G$1"
        self.assertEqual(ws.Range("G1").Value, 7)

    def test_display_format_number_format_is_the_cells_own(self):
        # feature walk f8-28: Excel 16 (measured 2026-12-10) reads General for A2 under a rule's 0.0;(0.0); YCGrid read
        # the rule's format
        ws = self.ws
        ws.Range("A1:A4").Value = [[1.5], [-2.25], [1000], [0]]
        fc = ws.Range("A1:A4").FormatConditions.Add(Type=1, Operator=6, Formula1="0")
        fc.NumberFormat = "0.0;(0.0)"
        self.assertEqual(ws.Range("A2").DisplayFormat.NumberFormat, "General")

    def test_a_time_only_cell_reads_as_a_number(self):
        # feature walk f7-14: Excel 16 (measured 2026-12-10) reads Value of =1/3 in h:mm:ss or [h]:mm as the Double; only a
        # format with a date part gives a date. YCGrid gave a datetime
        import datetime

        ws = self.ws
        for i, code in enumerate(("h:mm:ss", "[h]:mm")):
            cell = ws.Range(f"A{i + 1}")
            cell.NumberFormat = code
            cell.Formula = "=1/3"
            self.assertIsInstance(cell.Value, float, code)
            self.assertAlmostEqual(cell.Value, 1 / 3, places=12)
        ws.Range("A3").NumberFormat = "yyyy-mm-dd hh:mm"
        ws.Range("A3").Formula = "=45678.5"
        self.assertIsInstance(ws.Range("A3").Value, datetime.datetime)

    def test_a_panel_refuses_a_size_or_range_that_is_not_a_finite_number(self):
        # feature walk f14-15: Width=NaN left the panel off the screen and a slider with Max=inf failed an ImGui check
        # every frame; Python refuses them, and the bridge bounds what comes past Python
        from yc import ui
        from yc.constants import ycSlider
        from yc.errors import YcError

        with self.assertRaises(YcError):
            ui.Panels.Add("P14n", Caption="Risk", Width=float("nan"))
        p = ui.Panels.Add("P14s", Caption="Risk")
        try:
            for bad in (float("inf"), 1e308, float("nan")):
                with self.assertRaises(YcError):
                    p.Controls.Add(ycSlider, "c1", Min=0, Max=bad, LinkedCell="A1")
            self.conn.request("panel.set", {"panel": {"name": "P14s", "width": float("nan"),
                                                      "controls": [{"type": "slider", "name": "s", "min": 0, "max": float("inf")}]}})
            d = next(x for x in self.conn.request("panel.list") if x["name"] == "P14s")
            self.assertEqual(d["width"], 320)
            self.assertLessEqual(d["controls"][0]["max"], 1e37)
            st = yc.ui.state()
            self.assertFalse(st.get("imgui_asserts"), st.get("imgui_asserts"))
        finally:
            p.Delete()

    def test_a_plot_refuses_a_flat_heatmap_and_more_than_eight_rows(self):
        # feature walk f14-11: set_data with a flattened grid blanked the heatmap, and figure(rows=10) made 8 rows; both
        # are refused where they come in
        import numpy as np
        from yc import plot
        from yc.errors import YcError

        f = plot.figure("f14-11")
        try:
            hm = f[0].heatmap(np.ones((10, 10)))
            with self.assertRaises(YcError):
                hm.set_data(np.ones(50))
            hm.set_data(np.zeros((4, 5)))  # another shape is taken
            with self.assertRaises(YcError):
                plot.figure("f14-11b", rows=10)
            with self.assertRaises(YcError):
                plot.figure("f14-11c", cols=0)
        finally:
            f.close()

    def test_text_in_the_font_size_box_is_not_a_valid_number(self):
        # feature walk f10-11: Excel 16 says "This is not a valid number." and changes nothing; YCGrid took no letters,
        # and Enter made an Undo step that changed nothing
        from yc import ui

        self.ws.Range("A1").Value = 5
        self.keys("g:A1:B2|k:Escape")
        ui.items()  # turn the recording on
        self.keys("w:4")
        box = [i for i in ui.items() if i["id"].endswith("##size")]
        self.assertTrue(box, "no font size box")
        made = ui.state()["undo"]["made"]
        n = len(ui.errors() or [])
        r = box[0]["rect"]
        x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
        self.keys(f"m:{x},{y}|w:3|c:{x},{y}|w:3|k:c-A|t:abc|w:3|k:Enter|w:6")
        self.assertEqual(ui.state()["undo"]["made"], made)
        texts = [e.get("text", "") for e in (ui.errors() or [])[n:]]
        self.assertTrue(any(t.startswith("This is not a valid number.") for t in texts), texts)
        self.keys("k:Escape|k:Escape")
        self.assertEqual(self.ws.Range("A1").Font.Size, 11)

    def test_the_view_toggles_work_from_a_command_and_the_ribbon_alike(self):
        # feature walk f10-8: ToggleGridlines / ToggleHeadings / ToggleFormulaBar (the QAT's buttons, ui.command) did
        # nothing; the View tab's check boxes now leave the flip to the command, so a click toggles once
        from yc import excel, ui

        win = excel.ActiveWindow
        for cid, read in (("ToggleGridlines", lambda: win.DisplayGridlines), ("ToggleHeadings", lambda: win.DisplayHeadings),
                          ("ToggleFormulaBar", lambda: excel.Application.DisplayFormulaBar)):
            before = read()
            ui.command(cid)
            self.keys("w:3")
            self.assertEqual(read(), not before, cid)
            ui.command(cid)
            self.keys("w:3")
            self.assertEqual(read(), before, cid)
        ui.IRibbonUI().ActivateTabMso("TabView")
        ui.items()
        self.keys("w:4")
        box = [i for i in ui.ribbon_items() if i.get("cmd") == "ToggleGridlines"]
        self.assertTrue(box, "no Gridlines check box")
        before = win.DisplayGridlines
        r = box[0]["rect"]
        x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
        self.keys(f"m:{x},{y}|w:3|c:{x},{y}|w:4")
        self.assertEqual(win.DisplayGridlines, not before)
        self.keys(f"c:{x},{y}|w:4|m:2,2")
        self.assertEqual(win.DisplayGridlines, before)
        ui.IRibbonUI().ActivateTabMso("TabHome")

    def test_the_series_dialog_opens_with_the_keyboard_in_step_value(self):
        # feature walk f10-13: Excel's Series dialog opens in Step value with its 1 selected; YCGrid's typed step was lost
        ws = self.ws
        ws.Range("A1").Value = 5
        self.keys("g:A1:A6|w:3|x:FillSeries|w:8|t:2.5|w:3|k:Enter|w:6")
        self.assertEqual([ws.Range(f"A{r}").Value for r in range(1, 7)], [5, 7.5, 10, 12.5, 15, 17.5])

    def test_a_protected_structure_opens_no_name_box_on_a_tab(self):
        # feature walk f10-10: Excel 16 grays the tab menu's Insert, Delete, Rename, Move or Copy, Tab Color, Hide and
        # Unhide, and a double-click on a tab does nothing; YCGrid opened a name box that could only be refused
        from yc import excel, ui

        name = self.ws.Name
        n = len(ui.errors() or [])
        excel.ActiveWorkbook.Protect(Structure=True)
        try:
            self.keys("w:4")
            self.assertFalse(ui.command("RenameSheet"))
            self.assertFalse(ui.command("DeleteSheet"))
            ui.items()
            self.keys("w:4")
            tab = [i for i in ui.items() if i["id"] == f"{name}##sheettab"]
            self.assertTrue(tab, "no tab")
            r = tab[0]["rect"]
            x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
            self.keys(f"m:{x},{y}|w:3|D:{x},{y}|w:6|t:zz|w:3|k:Enter|w:5")
            self.assertEqual(self.ws.Name, name)
            self.assertEqual([], [e.get("text", "") for e in (ui.errors() or [])[n:] if "answered automatically" in e.get("text", "")])
        finally:
            excel.ActiveWorkbook.Unprotect()
        self.keys("w:4")
        self.assertTrue(any(c["id"] == "RenameSheet" and c["enabled"] for c in ui.commands()))

    def test_protect_without_contents_leaves_the_cells_writable(self):
        # feature walk f9-2: Excel 16 reads ProtectContents False and takes the write; YCGrid protected the cells anyway
        ws = self.ws
        ws.Range("A1:A3").Value = 1
        ws.Protect(Contents=False)
        try:
            self.assertFalse(ws.ProtectContents)
            ws.Range("A1").Value = 5
            self.assertEqual(ws.Range("A1").Value, 5)
        finally:
            ws.Unprotect()

    def test_a_hidden_formula_on_a_protected_sheet_cannot_be_read(self):
        # feature walk f9-6: Excel 16 raises reading Formula of a hidden formula (and of a range holding one) on a
        # protected sheet; HasFormula and Value still read
        from yc.errors import YcError

        ws = self.ws
        ws.Range("A1").Value = 20
        ws.Range("B1").Formula = "=A1*2"
        ws.Range("B1").FormulaHidden = True
        ws.Protect()
        try:
            with self.assertRaises(YcError):
                ws.Range("B1").Formula
            with self.assertRaises(YcError):
                ws.Range("A1:C3").FormulaR1C1
            self.assertTrue(ws.Range("B1").HasFormula)
            self.assertEqual(ws.Range("B1").Value, 40)
            self.assertEqual(ws.Range("A1").Formula, "20")
        finally:
            ws.Unprotect()
        self.assertEqual(ws.Range("B1").Formula, "=A1*2")

    def test_set_data_on_a_surface_replaces_its_grid(self):
        # feature walk f14-19: set_data on a 3-D surface sent nothing and the surface kept its first fit
        import numpy as np
        from yc import plot
        from yc.errors import YcError

        f = plot.figure("f14-19")
        try:
            s = f[0].surface([1, 2], [1, 2], [[1, 2], [3, 4]])
            s.set_data([1, 2], [1, 2], [[10, 20], [30, 40]])
            self.assertEqual(list(s.data()["z"]), [10, 20, 30, 40])
            s.set_data([1, 2, 3], [1, 2, 3], np.ones((3, 3)))
            self.assertEqual(len(s.data()["z"]), 9)
            with self.assertRaises(YcError):
                s.set_data([1, 2], [1, 2], np.ones((3, 3)))
            with self.assertRaises(YcError):
                s.append([1], [1], [[1]])
        finally:
            f.close()

    def test_a_figure_taken_over_by_its_key_refuses_its_old_owner(self):
        # feature walk f14-16: after another connection took a figure over by its key, the first one's appends went
        # into the new owner's line; they are refused now
        from yc import _conn, plot
        from yc.errors import YcError

        a = _conn.current()
        f = plot.figure("A", key="f14-16")
        ln = f[0].line([0], [0], label="A line")
        b = yc.connect(target=self.proc.pid)
        try:
            _conn.set_current(b)
            fb = plot.figure("B", key="f14-16")
            lb = fb[0].line([0, 1, 2], [0, -1, -2], label="B line")
            _conn.set_current(a)
            with self.assertRaises(YcError):
                ln.append([5], [105])
            _conn.set_current(b)
            self.assertEqual(list(lb.data()["y"]), [0, -1, -2])
            fb.close()
        finally:
            _conn.set_current(a)
            b.close()

    def test_a_series_reference_set_as_text_drops_its_equals_sign(self):
        # feature walk f11-3: Excel 16 writes =SERIES('S5'!$C$1,,'S5'!$C$2:$C$4,2) and {5,6,7} as given; YCGrid kept the
        # = inside the formula
        ws = self.ws
        ws.Name = "Q9"
        ws.Range("A1:C4").Value = [["k", "v", "w"], ["a", 1, 4], ["b", 2, 5], ["c", 3, 6]]
        ch = ws.ChartObjects().Add(100, 100, 300, 200).Chart
        ch.SetSourceData(ws.Range("A1:B4"))
        s = ch.SeriesCollection().NewSeries()
        s.Values = "=Q9!$C$2:$C$4"
        s.Name = "=Q9!$C$1"
        self.assertEqual(s.Formula, "=SERIES('Q9'!$C$1,,'Q9'!$C$2:$C$4,2)")
        ch.SeriesCollection(1).Values = "={5,6,7}"
        self.assertEqual(ch.SeriesCollection(1).Formula, "=SERIES('Q9'!$B$1,'Q9'!$A$2:$A$4,{5,6,7},1)")
        self.assertEqual(tuple(ch.SeriesCollection(1).Values), (5, 6, 7))

    def test_a_dialogs_drop_down_takes_the_keys(self):
        # feature walks f10-4, f10-5: Data Validation's Allow couldn't be changed from the keyboard, and Enter in an open
        # list pressed the dialog's OK instead of picking the entry
        from yc import ui

        def shows_list():  # the In-cell dropdown box is there for a List rule only
            return any(i["label"] == "In-cell dropdown" for i in ui.items("Data Validation"))

        ui.items()
        self.keys("m:2,2|g:B2:B8|w:3|x:DataValidation|w:8")
        self.assertFalse(shows_list())
        self.keys("k:DownArrow|w:3|k:DownArrow|w:3|k:DownArrow|w:4")  # Whole number, Decimal, List
        self.assertTrue(shows_list(), "Down didn't step Allow")
        self.keys("k:UpArrow|w:4")
        self.assertFalse(shows_list())
        self.keys("k:a-DownArrow|w:4|k:DownArrow|w:3|k:Enter|w:4")  # the list opened, an entry picked
        self.assertNotEqual(ui.state()["dialog"], 0, "Enter in the list closed the dialog")
        self.keys("k:Escape|w:4")
        self.assertEqual(ui.state()["dialog"], 0)

    def test_show_detail_of_a_report_value_activates_its_sheet(self):
        # feature walk f11-14: the detail sheet was made but the report's sheet stayed active, so the next line of a
        # macro wrote into the report (Excel 16 activates the new sheet)
        from yc import excel

        self.ws.Range("A1:B5").Value = [["Sym", "Qty"], ["AAPL", 10], ["MSFT", 50], ["AAPL", 5], ["MSFT", 1]]
        pc = excel.ActiveWorkbook.PivotCaches().Create(excel.xlDatabase, self.ws.Name + "!A1:B5")
        pt = pc.CreatePivotTable(self.ws.Name + "!D3")
        pt.PivotFields("Sym").Orientation = excel.xlRowField
        pt.AddDataField(pt.PivotFields("Qty"))
        self.keys("w:6")
        cell = next(c for c in ("E4", "E5") if self.ws.Range(c).Value == 15)
        mine = self.ws.Name
        self.ws.Range(cell).ShowDetail = True
        self.assertNotEqual(excel.ActiveSheet.Name, mine)
        self.assertEqual(excel.ActiveSheet.Range("B2").Value + excel.ActiveSheet.Range("B3").Value, 15)

    def test_a_second_allow_edit_range_with_a_title_raises(self):
        # feature walk f9-26: a second range with the same title was added (Excel 16 raises and keeps one)
        from yc import excel

        aer = self.ws.Protection.AllowEditRanges
        n = aer.Count
        aer.Add(Title="rA", Range=self.ws.Range("A1"))
        with self.assertRaises(excel.ApplicationDefinedError):
            aer.Add(Title="rA", Range=self.ws.Range("A2"))
        self.assertEqual(aer.Count, n + 1)

    def test_a_top_10_filter_reads_back_its_threshold(self):
        # feature walk f8-26: Criteria1 of a Top 10 filter read the count; Excel 16 reads the threshold it found
        from yc import excel

        self.ws.Range("A1:B5").Value = [["Sym", "Qty"], ["a", 1000], ["b", 2000], ["c", 1000.4], ["d", -3000]]
        self.ws.Range("A1:B5").AutoFilter(Field=2, Criteria1="2", Operator=excel.xlTop10Items)
        f = self.ws.AutoFilter.Filters(2)
        self.assertEqual((f.Operator, f.Criteria1), (excel.xlTop10Items, ">=1000.4"))
        self.ws.Range("A1:B5").AutoFilter(Field=2, Criteria1="50", Operator=excel.xlTop10Percent)
        self.assertEqual(self.ws.AutoFilter.Filters(2).Criteria1, ">=1000.4")
        self.ws.Range("A1:B5").AutoFilter(Field=2, Criteria1="1", Operator=excel.xlBottom10Items)
        self.assertEqual(self.ws.AutoFilter.Filters(2).Criteria1, "<=-3000")

    def test_sort_from_one_cell_of_a_table_sorts_the_table(self):
        # feature walk f9-27: data right beside the table made the sort take the region and refuse it
        from yc import excel

        ws = self.ws
        ws.Range("A1").Value, ws.Range("B1").Value = "k", "v"
        ws.Range("A2:A4").Value = [[1], [3], [2]]
        ws.Range("B2:B4").Value = 7
        ws.Range("C2:C4").Value = [[5], [6], [4]]
        ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:B4"), None, excel.xlYes)
        for header in (excel.xlGuess, excel.xlNo):
            ws.Range("A2:A4").Value = [[1], [3], [2]]
            ws.Range("A3").Sort(Key1=ws.Range("A3"), Order1=excel.xlAscending, Header=header)
            self.assertEqual([r[0] for r in ws.Range("A2:A4").Value], [1, 2, 3])
            self.assertEqual([r[0] for r in ws.Range("C2:C4").Value], [5, 6, 4])

    def test_autosum_in_a_tables_totals_row_writes_subtotal(self):
        # feature walk f5-13: Alt+= in a totals row wrote =SUM([Qty]); Excel 16 writes =SUBTOTAL(109,[Qty])
        from yc import excel

        ws = self.ws
        ws.Range("A1:C4").Value = [["Sym", "Qty", "Px"], ["a", 10, 1], ["b", 20, 2], ["c", 30, 3]]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:C4"), None, excel.xlYes)
        lo.ShowTotals = True
        ws.Range("B5").ClearContents()
        self.keys("w:3")
        self.keys("g:B5|w:3|k:a-Equal|w:4|k:Enter|w:6")
        f = ws.Range("B5").Formula
        self.assertIn("SUBTOTAL(109,", f)
        self.assertEqual(ws.Range("B5").Value, 60)

    def test_a_print_area_of_whole_rows_or_columns_stays_whole(self):
        # feature walk f10-18: $1:$1 read back $A$1:$C$1 and a column filled later was left off the print area
        ps = self.ws.PageSetup
        self.ws.Range("A1").Value = "h"
        self.ws.Range("C7").Value = 5
        for text in ("$1:$1", "$A:$B", "$1:$2"):
            ps.PrintArea = text
            self.assertEqual(ps.PrintArea, text)
        self.ws.Range("F1").Value = 1
        self.assertEqual(ps.PrintArea, "$1:$2")

    def test_a_link_on_a_protected_sheet_needs_an_unlocked_cell(self):
        # feature walk f9-5: with AllowInsertingHyperlinks a link on a locked cell raised and was added all the same,
        # and one on an unlocked cell raised
        from yc import excel

        ws = self.ws
        ws.Range("A3").Locked = False
        ws.Protect(AllowInsertingHyperlinks=True)
        try:
            with self.assertRaises(excel.YcError):
                ws.Hyperlinks.Add(Anchor=ws.Range("A1"), Address="https://example.com")
            self.assertEqual(ws.Hyperlinks.Count, 0)
            ws.Hyperlinks.Add(Anchor=ws.Range("A3"), Address="https://example.com")
            self.assertEqual(ws.Hyperlinks.Count, 1)
            self.assertEqual(ws.Range("A3").Value, "https://example.com/")
        finally:
            ws.Unprotect()

    def test_ctrl_enter_over_a_cell_and_a_whole_column_grows_no_table(self):
        # feature walk f5-11: F2,B:B with Ctrl+Enter grew the table over column B's million rows; Excel 16 leaves it
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["Sym", "Qty", "Px", "Val"]] + [[f"s{i}", i, 10 * i, None] for i in range(1, 6)]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        x0, y0, x1, y1 = ui.cell_rect("B1")
        hx = int((x0 + x1) / 2)
        hy = int(y0) - 8  # column B's header, above row 1
        self.keys(f"g:F2|w:3|m:{hx},{hy}|w:2|H:ctrl|c:{hx},{hy}|h:|w:4|t:7|k:c-Enter|w:30")
        self.assertEqual(ws.Range("F2").Value, 7)
        self.assertEqual(lo.Range.Address(), "$A$1:$D$6")

    def test_subtotal_follows_the_outline_setting_and_takes_the_header_above(self):
        # feature walks f8-11, f8-35: SummaryBelowData left out put the totals below whatever Outline.SummaryRow said, and
        # A2:C5 selected under the header took row 2 for the header
        from yc import excel

        ws = self.ws
        ws.Range("A1:B5").Value = [["Sym", "Qty"], ["a", 1], ["a", 2], ["b", 4], ["b", 5]]
        ws.Outline.SummaryRow = excel.xlSummaryAbove
        ws.Range("A1:B5").Subtotal(GroupBy=1, Function=excel.xlSum, TotalList=2)
        self.assertEqual(ws.Range("B2").Formula, "=SUBTOTAL(9,B4:B8)")
        ws.Range("A1:B8").RemoveSubtotal()
        ws.Outline.SummaryRow = excel.xlSummaryBelow
        ws.Cells.Clear()
        ws.Range("A1:C6").Value = [["Sym", "Qty", "Px"], ["a", 1, 5], ["a", 2, 4], ["b", 3, 3], ["b", 4, 2], ["c", 5, 1]]
        ws.Range("A2:C5").Subtotal(GroupBy=1, Function=excel.xlSum, TotalList=3)
        self.assertEqual(ws.Range("C4").Formula, "=SUBTOTAL(9,C2:C3)")
        self.assertEqual(ws.Range("C8").Formula, "=SUBTOTAL(9,C2:C6)")

    def test_formatting_values_outside_excels_range_raise(self):
        # feature walk f7-21: these were taken or clamped silently
        from yc import excel

        c = self.ws.Range("B2")
        c.Value = "x"
        for setter in (lambda: setattr(c.Font, "Underline", 99), lambda: setattr(c.Font, "Name", "A" * 40),
                       lambda: setattr(c.Font, "TintAndShade", 1.5), lambda: setattr(c, "HorizontalAlignment", 99),
                       lambda: setattr(c, "VerticalAlignment", 99), lambda: setattr(c.Borders(excel.xlEdgeTop), "Weight", 5),
                       lambda: setattr(c.Borders(excel.xlEdgeTop), "LineStyle", 99)):
            with self.assertRaises(excel.ApplicationDefinedError):
                setter()
        self.assertEqual(c.Borders(excel.xlEdgeTop).LineStyle, excel.xlLineStyleNone)
        c.Font.Color = -1
        self.assertEqual(c.Font.Color, 0)
        c.RowHeight = 409.5
        self.assertEqual(c.RowHeight, 409.5)

    def test_listobjects_add_from_a_selection_keeps_its_empty_edge_column(self):
        # feature walk f9-46: A1:C3 selected over data in A1:B3 made the table A1:B3; Excel 16 makes A1:C3 (C1 Column1)
        ws = self.ws
        ws.Range("A1:B3").Value = [["k", "v"], ["a", 1], ["b", 2]]
        ws.Range("A1:C3").Select()
        lo = ws.ListObjects.Add()
        self.assertEqual(lo.Range.Address(), "$A$1:$C$3")
        self.assertEqual(ws.Range("C1").Value, "Column1")

    def test_merge_and_center_over_a_filtered_out_first_row_doesnt_center(self):
        # feature walk f4-9: Excel 16 merges B2:B5 with row 2 filtered out and leaves it General
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["Sym", "Qty", "Px", "S"], ["a", 10, 1, "x"], ["b", 20, 2, "y"], ["c", 30, 3, "z"],
                                   ["d", 40, 4, "x"], ["e", 50, 5, "y"]]
        ws.Range("A1:D6").AutoFilter(2, ">15")
        self.keys("g:B2:B5|w:3")
        ui.command("MergeCenter")
        self.keys("w:6|k:Enter|w:4")
        self.assertTrue(ws.Range("B3").MergeCells)
        self.assertEqual(ws.Range("B2").HorizontalAlignment, excel.xlGeneral)

    def test_evaluate_of_a_reference_is_a_range_and_a_one_row_array_is_flat(self):
        # finder f18-4: Evaluate("B3") / ("blk") gave values; f18-5: a one-row array came back two-dimensional
        from yc import excel

        ws = self.ws
        ws.Range("A1:C4").Value = [["Sym", "Px", "Q"], ["AAPL", 1, 2], ["MSFT", 3, 4], ["TSMC", 5, 6]]
        ws.Range("A1:C4").Name = "blk"
        self.assertEqual(ws.Evaluate("B3").Value, 3)
        self.assertEqual(ws.Evaluate("B2:B4").Address(), "$B$2:$B$4")
        self.assertEqual(ws.Evaluate("blk").Address(), "$A$1:$C$4")
        self.assertEqual(ws.Evaluate("B3*2"), 6)
        t = excel.WorksheetFunction.Transpose(ws.Range("A2:A4"))
        self.assertEqual((t[0], len(t)), ("AAPL", 3))
        self.assertEqual(len(excel.WorksheetFunction.Transpose(ws.Range("A2:C2"))), 3)  # several rows stay rows

    def test_a_header_click_over_frozen_panes_activates_the_frozen_cell(self):
        # finder f17-4: with row 1 and column A frozen, a click on row 7's header made B7 active; Excel 16 makes A7
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["Sym", "Qty", "Px", "S"]] + [[f"s{i}", i, i * 2, "x"] for i in range(1, 6)]
        self.keys("g:B2|w:3")
        excel.ActiveWindow.FreezePanes = True
        self.keys("g:D4|w:4")
        x0, y0, x1, y1 = ui.cell_rect("A7")
        hx, hy = int(x0) - 10, int((y0 + y1) / 2)  # row 7's header, left of column A
        self.keys(f"c:{hx},{hy}|w:4")
        self.assertEqual(excel.ActiveCell.Address, "$A$7")
        excel.ActiveWindow.FreezePanes = False

    def test_autofilter_from_the_empty_cell_above_a_table_raises(self):
        # finder f18-12: Excel 16 raises and hides nothing; YCGrid filtered the table
        from yc import excel

        ws = self.ws
        ws.Range("A2:D7").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"],
                                   ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
        ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A2:D7"), None, excel.xlYes)
        with self.assertRaises(excel.ApplicationDefinedError):
            ws.Range("A1").AutoFilter(Field=1, Criteria1="a")
        self.assertFalse(any(ws.Rows(i).Hidden for i in range(1, 9)))

    def test_autosum_beside_a_filtered_table_writes_its_calculated_column(self):
        # finder f17-6: Excel 16 writes =SUM(Table1[@[Qty]:[Total]]) down the new column as without the filter
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{i}", i * 10, i, i * 10 * i] for i in range(1, 6)]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        lo.Range.AutoFilter(2, ">15")
        self.keys("g:E5|w:3|k:a-Equal|w:4|k:Enter|w:6")
        f = ws.Range("E5").Formula
        self.assertNotIn("SUBTOTAL", f)
        self.assertIn("SUM(", f)

    def test_ctrl_enter_of_text_takes_the_active_cells_font(self):
        # finder f17-7: Excel 16 bolds every cell of A1:B3 when xy is Ctrl+Entered from a bold A1
        ws = self.ws
        ws.Range("A1").Font.Bold = True
        self.keys("g:A1:B3|w:3|t:xy|k:c-Enter|w:6")
        self.assertEqual(ws.Range("B3").Value, "xy")
        self.assertTrue(ws.Range("B3").Font.Bold)
        ws.Range("A1").Font.Bold = False
        self.keys("g:A1:B3|w:3|t:7|k:c-Enter|w:6")
        self.assertTrue(ws.Range("B3").Font.Bold)  # a number entry leaves each cell its own font

    def test_ctrl_minus_on_the_totals_row_takes_it_away(self):
        # finder f17-9: Shift+Space, Ctrl+- on a table's totals row did nothing; Excel 16 turns the totals row off
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{i}", i, i, i * i] for i in range(1, 6)]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        lo.ShowTotals = True
        self.keys("g:D7|w:3|k:s-Space|w:3|k:c-Minus|w:6")
        self.assertFalse(lo.ShowTotals)
        self.assertEqual(lo.Range.Address(), "$A$1:$D$6")

    def test_table_rows_deleted_by_keys_on_a_filtered_table_keep_the_hidden_ones(self):
        # finder f17-11: Excel 16 deletes rows 3:6 and keeps the hidden AAPL row in row 2
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2, 40],
                                   ["TSMC", 30, 3, 90], ["NVDA", 40, 4, 160], ["AMZN", 50, 5, 250]]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        lo.Range.AutoFilter(2, ">15")
        self.keys("g:B2:B6|w:3|k:s-Space|w:3|k:c-Minus|w:6")
        self.assertEqual(ws.Range("A2").Value, "AAPL")
        self.keys("g:B2|w:3|k:s-Space|w:3|k:c-s-Equal|w:6")  # inserting rows into a filtered table does nothing
        self.assertEqual(ws.Range("A2").Value, "AAPL")

    def test_delete_over_a_whole_filtered_table_deletes_it_and_keeps_the_hidden_rows(self):
        # finder f17-13: Excel 16 deletes the table, shows row 2 and keeps its data
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2, 40],
                                   ["TSMC", 30, 3, 90], ["NVDA", 40, 4, 160], ["AMZN", 50, 5, 250]]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        lo.Range.AutoFilter(2, ">15")
        self.keys("g:A1:D6|w:3|k:Delete|w:6")
        self.assertEqual(ws.ListObjects.Count, 0)
        self.assertEqual(ws.Range("A2").Value, "AAPL")
        self.assertFalse(ws.Rows(2).Hidden)
        self.assertIsNone(ws.Range("A3").Value)

    def test_find_with_a_whole_number_given_as_a_float(self):
        # finder f18-19: What=7.0 found nothing; Excel 16 finds the 7
        ws = self.ws
        ws.Range("A1:A3").Value = [[5], [7], [1200]]
        self.assertEqual(ws.Range("A1:A3").Find(What=7.0).Address(), "$A$2")
        ws.Range("A1:A3").Replace(What=1200.0, Replacement=1300.0)
        self.assertEqual(ws.Range("A3").Value, 1300)

    def test_an_entry_ended_by_shift_arrow_ends_the_tab_way_back(self):
        # finder f17-3: D1, F2, Tab, 7, Shift+Right, Shift+Left, Enter went to D2; Excel 16 goes to E2
        from yc import excel

        self.keys("g:D1|w:3|k:F2|w:2|k:Tab|w:2|t:7|k:s-RightArrow|w:3|k:s-LeftArrow|w:2|k:Enter|w:3")
        self.assertEqual(excel.ActiveCell.Address, "$E$2")
        self.keys("g:B2|w:3|k:Tab|w:2|k:s-RightArrow|w:2|k:s-LeftArrow|w:2|k:Enter|w:3")  # no entry: back to B
        self.assertEqual(excel.ActiveCell.Address, "$B$3")

    def test_ctrl_d_into_a_tables_totals_row_adds_a_data_row(self):
        # finder f17-8: Excel 16 makes row 7 a data row and moves the totals row to row 8
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{i}", i * 10, i, None] for i in range(1, 6)]
        ws.Range("D2:D6").Formula = "=B2*C2"
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        lo.ShowTotals = True
        self.keys("g:A6:D7|w:3|k:c-D|w:6")
        self.assertEqual(lo.Range.Address(), "$A$1:$D$8")
        self.assertEqual(ws.Range("A7").Value, "n5")
        self.assertTrue(lo.ShowTotals)

    def test_autofilter_by_no_fill_without_criteria(self):
        # finder f18-24: Operator:=xlFilterNoFill (no Criteria1) filtered nothing; Excel 16 shows the cells without a fill
        from yc import excel

        ws = self.ws
        ws.Range("A1:A4").Value = [["Sym"], ["AAPL"], ["MSFT"], ["TSMC"]]
        ws.Range("A3").Interior.Color = 255
        ws.Range("A1:A4").AutoFilter(Field=1, Operator=excel.xlFilterNoFill)
        self.assertTrue(ws.Rows(3).Hidden)
        self.assertFalse(ws.Rows(2).Hidden)
        self.assertEqual(ws.AutoFilter.Filters(1).Operator, excel.xlFilterNoFill)

    def test_autofill_whose_destination_doesnt_hold_the_source_raises(self):
        # finder f18-29: Excel 16 raises and changes nothing
        from yc import excel

        ws = self.ws
        ws.Range("B2:B3").Value = [[1], [2]]
        ws.Range("B5:B8").Value = [[9], [9], [9], [9]]
        with self.assertRaises(excel.ApplicationDefinedError):
            ws.Range("B2:B3").AutoFill(ws.Range("B5:B8"))
        self.assertEqual(ws.Range("B5").Value, 9)
        ws.Range("B2:B3").AutoFill(ws.Range("B2:B6"))  # one that does fills
        self.assertEqual(ws.Range("B6").Value, 5)

    def test_go_to_special_dialog_searches_every_area_and_takes_the_rules_the_active_cell_has(self):
        # finder f20-5 to f20-8: the dialog searched the active area alone, took any rule the active cell shared, cut
        # Visible cells only over whole rows to the used range, and found no precedents from an array's second cell
        # (Excel 16, measured 2026-12-12)
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{r}", r, r * 2, None] for r in range(2, 7)]
        ws.Range("D2:D6").Formula = "=B2*C2"

        def special(letter, *more):
            ui.command("GoToSpecial")
            self.keys("w:6|k:" + letter + "".join("|k:" + k for k in more) + "|k:Enter|w:6")
            return excel.Selection.Address(False, False)

        ws.Range("A2:A6,C2:D4").Select()
        self.assertEqual(special("F"), "D2:D4")
        ws.Range("A2:A6,C2:D4").Select()
        self.assertEqual(special("W"), "C2:D4")
        ws.Range("A2:A6,C2:D4").Select()
        self.assertEqual(special("P"), "B2:C4")
        ws.Range("C2:C3").FormatConditions.Add(1, 5, "=2")
        ws.Range("C2:D6").FormatConditions.Add(1, 6, "=3")
        ws.Range("C3").Select()
        self.assertEqual(special("T", "E"), "C2:C3")
        ws.Range("D3").Select()
        self.assertEqual(special("T", "E"), "C2:D6")
        ws.Range("H10").Value = 1
        ws.Rows(7).Hidden = True
        ws.Rows("2:4").Select()
        self.assertEqual(special("Y"), "2:4")
        ws.Rows(7).Hidden = False
        ws.Range("F2:F3").Value = [[10], [20]]
        ws.Range("H2:H3").FormulaArray = "=F2:F3*2"
        ws.Range("H3").Select()
        self.assertEqual(special("P", "I"), "F2:F3")
        self.assertEqual(ws.Range("H3").DirectPrecedents.Address(False, False), "F2:F3")

    def test_page_keys_keep_the_active_cells_place_and_count_shown_rows(self):
        # finder f20-1 to f20-4 and f20-9 (Excel 16, measured 2026-12-12): Page Down in a filtered list moves a screen of
        # shown rows, Alt+Page Down keeps the active column's place on the screen, Page Down from a frozen header row
        # goes to the top of the scrolling pane's next screen, Ctrl+Backspace centers a cell off the screen, and Alt+Page
        # Down on a sheet whose locked cells can't be selected only scrolls
        from yc import excel

        ws = self.ws
        win = excel.ActiveWindow
        ws.Range("A1:B1").Value = [["Name", "Qty"]]
        ws.Range("A2:B301").Value = [[f"S{r}", r % 3] for r in range(2, 302)]
        ws.Range("A1:B301").AutoFilter(Field=2, Criteria1="0")
        ws.Range("A1").Select()
        win.ScrollRow = 1
        self.keys("k:PageDown|w:4")
        top = win.ScrollRow
        self.assertEqual(excel.ActiveCell.Row, top)
        shown = sum(1 for r in range(1, top) if r == 1 or r % 3 == 0)
        self.assertGreater(shown, 10)  # a screen of shown rows; it was a screen of sheet rows (6 shown)
        ws.AutoFilterMode = False
        ws.Range("C4").Select()
        win.ScrollColumn = 1
        self.keys("k:a-PageDown|w:4")
        self.assertEqual(excel.ActiveCell.Column - win.ScrollColumn, 2)
        self.assertEqual(excel.ActiveCell.Row, 4)
        ws.Range("B4").Select()
        win.FreezePanes = True
        ws.Range("A1").Select()
        self.keys("k:PageDown|w:4")
        self.assertEqual(excel.ActiveCell.Row, win.ScrollRow)
        self.assertGreater(win.ScrollRow, 4)
        win.FreezePanes = False
        ws.Range("N200").Select()
        win.ScrollRow = 1
        self.keys("k:c-Backspace|w:4")
        self.assertGreater(200 - win.ScrollRow, 4)  # in the middle, not the top row
        win.ScrollRow = 1
        win.ScrollColumn = 1
        ws.Range("B2:B6").Locked = False
        ws.Protect()
        ws.EnableSelection = excel.xlUnlockedCells
        ws.Range("B3").Select()
        self.keys("k:a-PageDown|w:4")
        self.assertEqual(excel.ActiveCell.Address(False, False), "B3")
        self.assertGreater(win.ScrollColumn, 1)
        ws.Unprotect()

    def test_entries_typed_while_the_engine_recalculates_mean_what_they_mean_idle(self):
        # finder f22-3, f22-4, f22-5: under a recalculation of a second a refused formula was lost (or the next typing went
        # into its cell), 50 typed after Percent Style went in as 5000%, and F2 on the cell just typed opened empty
        from yc import ui

        ws = self.ws
        ws.Range("K1:K500000").Formula = '=RAND()&""'
        self.keys("g:Z1|t:1|k:Enter|g:B2|t:=SUM())|k:Enter|t:42|w:60")
        st = ui.state()
        self.assertIn("edit", st)
        self.assertEqual((st["edit"]["cell"], st["edit"]["text"]), ("B2", "=SUM())42"))
        self.keys("k:Escape|k:Escape")
        self.assertIsNone(ws.Range("B2").Value)
        self.assertIsNone(ws.Range("B3").Value)
        self.keys("g:Z1|t:2|k:Enter|g:C2|k:c-s-5|t:50|k:Enter|w:60")
        self.assertEqual(ws.Range("C2").Value, 0.5)
        self.keys("g:Z1|t:3|k:Enter|g:D2|t:50|k:Enter|k:UpArrow|k:F2|t:1|k:Enter|w:60")
        self.assertEqual(ws.Range("D2").Value, 501)
        self.keys("g:Z1|t:4|k:Enter|g:E2|t:5|k:Enter|k:c-Z|t:7|k:Enter|w:60")
        self.assertEqual(ws.Range("E2").Value, 7)
        self.assertIsNone(ws.Range("E3").Value)
        self.keys("g:Z1|t:5|k:Enter|g:F2|t:1|k:Enter|t:2|k:Enter|t:3|k:Enter|g:F2|k:c-DownArrow|t:9|k:Enter|w:60")
        self.assertEqual(ws.Range("F4").Value, 9)  # (f22-7: Ctrl+Down read the column before the typing)
        ws.Range("K1:K500000").ClearContents()

    def test_a_correction_taken_after_the_engine_was_behind_moves_as_the_enter_did(self):
        # key case 15477: -1) Enter right after 50% Enter was handed to the engine still busy with the 50%, refused there, and
        # Yes to the correction entered -1 and stayed on the cell, three times in ten; Excel 16 moves down, as YCGrid did
        # where the engine had caught up (each try has the race, so ten of them fail without the fix)
        from yc import excel

        ws = self.ws
        for col in "ABCDEFGHIJ":
            self.keys(f"m:2,2|g:{col}1|w:1|t:5|t:0|t:%|k:Enter|w:3|t:-|t:1|t:)|k:Enter|w:3|k:Enter|w:3")
            self.assertEqual((ws.Range(f"{col}2").Value, excel.ActiveCell.Address(False, False)), (-1, f"{col}3"))

    def test_a_tab_color_takes_a_theme_color_and_a_color_index(self):
        # finder f19-3: a recorded tab color (ThemeColor, ColorIndex) stopped the macro, and no color read -4142 (Excel 16:
        # False; measured 2026-12-12)
        ws = self.ws
        self.assertIs(ws.Tab.Color, False)
        ws.Tab.ThemeColor = 6  # xlThemeColorAccent2
        ws.Tab.TintAndShade = 0
        self.assertEqual(ws.Tab.ThemeColor, 6)
        self.assertNotEqual(ws.Tab.Color, False)
        ws.Tab.ColorIndex = 3
        self.assertEqual((ws.Tab.Color, ws.Tab.ColorIndex), (255, 3))
        self.assertIsNone(ws.Tab.ThemeColor)
        ws.Tab.ColorIndex = -4142  # xlColorIndexNone, as recorded for No Color
        self.assertIs(ws.Tab.Color, False)
        self.assertEqual(ws.Tab.ColorIndex, -4142)

    def test_text_to_columns_reads_numbers_and_field_info_as_excel(self):
        # finder f19-2, f19-14 (Excel 16, measured 2026-12-12): FieldInfo's entries go to the columns in order, a trailing
        # minus is read only when asked, commas that aren't thousands groups keep the text, and custom separators keep the
        # number's thousands format and a percent
        ws = self.ws
        ws.Range("A1:A2").Value = [["0050,2026/01/05,abc,12.50"], ["2330,2026/12/31,d e,7"]]
        ws.Range("A1:A2").TextToColumns(Destination=ws.Range("A1"), DataType=1, Comma=True, FieldInfo=[[2, 9]])
        self.assertEqual(list(ws.Range("A1:C1").Value[0][1:]), ["abc", 12.5])
        ws.Range("A1:D2").ClearContents()
        ws.Range("A1:A5").NumberFormat = "@"
        ws.Range("A1:A5").Value = [["0,25-"], ["12,34-"], ["1,234.5-"], ["5-"], ["1,234"]]
        ws.Range("A1:A5").NumberFormat = "General"
        ws.Range("A1:A5").TextToColumns(Destination=ws.Range("A1"), DataType=1, Tab=True)
        self.assertEqual([r[0] for r in ws.Range("A1:A5").Value], ["0,25-", "12,34-", "1,234.5-", "5-", 1234])
        ws.Range("A1:A5").NumberFormat = "@"
        ws.Range("A1:A5").Value = [["0,25-"], ["12,34-"], ["1,234.5-"], ["5-"], ["1,234"]]
        ws.Range("A1:A5").NumberFormat = "General"
        ws.Range("A1:A5").TextToColumns(Destination=ws.Range("A1"), DataType=1, Tab=True, TrailingMinusNumbers=True)
        self.assertEqual([r[0] for r in ws.Range("A1:A5").Value], ["0,25-", "12,34-", -1234.5, -5, 1234])
        ws.Range("A1:A3").NumberFormat = "@"
        ws.Range("A1:A3").Value = [["1.234,56"], ["-2.500"], ["12,5%"]]
        ws.Range("A1:A3").NumberFormat = "General"
        ws.Range("A1:A3").TextToColumns(Destination=ws.Range("A1"), DataType=1, Tab=True, DecimalSeparator=",", ThousandsSeparator=".",
                                        TrailingMinusNumbers=True)
        self.assertEqual([r[0] for r in ws.Range("A1:A3").Value], [1234.56, -2500, 0.125])
        self.assertIn("#,##0", ws.Range("A1").NumberFormat)
        self.assertIn("%", ws.Range("A3").NumberFormat)

    def test_consolidate_keeps_the_sources_number_formats(self):
        # finder f19-16: Excel 16 (measured 2026-12-12) gives the results the sources' $, % and date formats
        ws = self.ws
        ws.Range("A1:D3").Value = [["Sym", "Px", "Pct", "Day"], ["AAPL", 1.5, 0.125, 46027], ["MSFT", 2.25, 0.5, 46028]]
        ws.Range("B2:B3").NumberFormat = "$#,##0.00"
        ws.Range("C2:C3").NumberFormat = "0.0%"
        ws.Range("D2:D3").NumberFormat = "yyyy-mm-dd"
        ws.Range("A6:D7").Value = [["Sym", "Px", "Pct", "Day"], ["AAPL", 1, 0.1, 1]]
        n = ws.Name
        ws.Range("H1").Consolidate(Sources=[f"{n}!R1C1:R3C4", f"{n}!R6C1:R7C4"], Function=-4157, TopRow=True, LeftColumn=True)
        self.assertEqual(ws.Range("I2").NumberFormat, "$#,##0.00")
        self.assertEqual(ws.Range("J2").NumberFormat, "0.0%")
        self.assertEqual(ws.Range("K3").NumberFormat, "yyyy-mm-dd")
        self.assertEqual(ws.Range("I2").Value, 2.5)

    def test_sheets_copied_together_name_each_others_copies(self):
        # finder f19-12: Excel 16 (measured 2026-12-12) points the copies' formulas and names at the copies
        from yc import excel

        a = self.ws
        b = excel.Worksheets.Add(After=a)
        b.Range("A1").Value = 10
        a.Range("A1").Formula = f"='{b.Name}'!A1*2"
        b.Range("B1").Formula = f"='{a.Name}'!A1+1"
        excel.Sheets([a.Name, b.Name]).Copy(After=excel.Worksheets(excel.Worksheets.Count))
        a2 = excel.Worksheets(excel.Worksheets.Count - 1)
        b2 = excel.Worksheets(excel.Worksheets.Count)
        self.assertEqual(excel.ActiveSheet.Name, a2.Name)
        b2.Range("A1").Value = 99
        self.assertEqual(a2.Range("A1").Value, 198)
        self.assertEqual(b2.Range("B1").Value, 199)
        self.assertEqual(a.Range("A1").Value, 20)

    def test_whole_rows_grouped_across_a_pivot_table_are_outlined(self):
        # finder f19-9: Excel 16 (measured 2026-12-12) outlines Rows("3:4") and leaves the report alone
        from yc import excel

        ws = self.ws
        ws.Range("A1:C5").Value = [["Sym", "Day", "Vol"], ["AAPL", 1, 10], ["MSFT", 1, 20], ["AAPL", 2, 30], ["MSFT", 2, 40]]
        pc = excel.ActiveWorkbook.PivotCaches().Create(excel.xlDatabase, f"{ws.Name}!A1:C5")
        pt = pc.CreatePivotTable(f"{ws.Name}!L3", f"PG{ws.Name}")
        pt.PivotFields("Sym").Orientation = excel.xlRowField
        pt.AddDataField(pt.PivotFields("Vol"), "Sum of Vol", excel.xlSum)
        fields = pt.PivotFields().Count
        ws.Rows("3:4").Group()
        self.assertEqual(ws.Rows(3).OutlineLevel, 2)
        self.assertEqual(pt.PivotFields().Count, fields)

    def test_a_validation_check_reads_the_rule_just_typed(self):
        # finder f22-2: under a recalculation a typed entry was checked against the sheet from before the entries just
        # typed: an item just added to the rule's list was refused
        from yc import ui

        ws = self.ws
        ws.Range("K1:K500000").Formula = '=RAND()&""'
        ws.Range("Z1:Z2").Value = [["AAPL"], ["MSFT"]]
        ws.Range("B2:B6").Validation.Add(3, 1, 1, "=$Z$1:$Z$3")
        self.keys("g:Y1|t:1|k:Enter|g:Z3|t:TSMC|k:Enter|g:B2|t:TSMC|k:Enter|w:60")
        self.assertEqual(ws.Range("B2").Value, "TSMC")
        self.assertNotIn("edit", ui.state())
        ws.Range("K1:K500000").ClearContents()

    def test_cells_sparkline_groups_finds_the_sheets_groups(self):
        # finder f23-4: Excel 16 (measured 2026-12-12) gives 1 for Cells.SparklineGroups.Count
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["k", "v", "w", "x"], ["a", 3, 1, 7], ["b", 1, 2, 8], ["c", 2, 3, 9], ["d", 5, 4, 1], ["e", 4, 5, 2]]
        ws.Range("J3:J5").SparklineGroups.Add(Type=excel.xlSparkLine, SourceData="B2:D4")
        self.assertEqual(ws.Cells.SparklineGroups.Count, 1)
        self.assertEqual(ws.Range("J4").SparklineGroups.Count, 1)

    def test_a_chart_over_a_table_follows_rows_put_in_at_its_top_and_a_smaller_resize(self):
        # finder f23-5: Excel 16 (measured 2026-12-12) ties a series on a table's column to the table
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["k", "v", "w", "x"], ["a", 3, 1, 7], ["b", 1, 2, 8], ["c", 2, 3, 9], ["d", 5, 4, 1], ["e", 4, 5, 2]]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        ws.ChartObjects.Add(400, 300, 200, 150).Chart.SetSourceData(Source=ws.Range("A1:C6"))
        lo.ListRows.Add(1)
        f = ws.ChartObjects(1).Chart.SeriesCollection(1).Formula
        self.assertIn("$A$2:$A$7", f)
        self.assertIn("$B$2:$B$7", f)
        lo.Resize(ws.Range("A1:D4"))
        f = ws.ChartObjects(1).Chart.SeriesCollection(1).Formula
        self.assertIn("$B$2:$B$4", f)

    def test_a_cut_takes_a_data_tables_input_and_a_scenarios_cells_along(self):
        # finder f23-10, f23-11: Excel 16 (measured 2026-12-12) makes =TABLE(,K2) and $K$2:$K$3,$D$4
        ws = self.ws
        ws.Range("A1:D6").Value = [["k", "v", "w", "x"], ["a", 3, 1, 7], ["b", 1, 2, 8], ["c", 2, 3, 9], ["d", 5, 4, 1], ["e", 4, 5, 2]]
        ws.Range("F1").Formula = "=B2*2"
        ws.Range("E2:E4").Value = [[1], [2], [3]]
        ws.Range("E1:F4").Table(ColumnInput=ws.Range("B2"))
        ws.Scenarios.Add(Name="s1", ChangingCells=ws.Range("B2:B3,D4"))
        ws.Range("B2:B3").Cut(Destination=ws.Range("K2"))
        self.assertIn("K2", ws.Range("F2").Formula)
        self.assertEqual(ws.Range("F3").Value, 4)
        cells = ws.Scenarios(1).ChangingCells.Address.replace("$", "")
        self.assertIn("K2", cells)
        self.assertNotIn("B2", cells)

    def test_a_series_whose_category_cells_are_deleted_has_none(self):
        # finder f23-6: Excel 16 (measured 2026-12-12) gives =SERIES('S'!$A$1,,'S'!$A$2:$A$6,1)
        ws = self.ws
        ws.Range("A1:D6").Value = [["k", "v", "w", "x"], ["a", 3, 1, 7], ["b", 1, 2, 8], ["c", 2, 3, 9], ["d", 5, 4, 1], ["e", 4, 5, 2]]
        ws.ChartObjects.Add(400, 300, 200, 150).Chart.SetSourceData(Source=ws.Range("A1:C6"))
        ws.Columns(1).Delete()
        f = ws.ChartObjects(1).Chart.SeriesCollection(1).Formula
        self.assertNotIn("#REF!", f)
        self.assertIn(",,", f)

    def test_a_backwards_find_over_more_than_a_million_matches_finds_the_last(self):
        # finder f18-25: Excel 16 (measured 2026-12-12) gives $E$200001 by rows and by columns
        from yc import excel

        ws = self.ws
        ws.Range("A1:E200001").Value = 1
        self.assertEqual(ws.Cells.Find(What="*", SearchOrder=excel.xlByRows, SearchDirection=excel.xlPrevious).Address, "$E$200001")
        self.assertEqual(ws.Cells.Find(What="*", SearchOrder=excel.xlByColumns, SearchDirection=excel.xlPrevious).Address, "$E$200001")
        ws.Range("A1:E200001").ClearContents()

    def test_floats_where_excel_takes_whole_numbers(self):
        # finder f18-30: Excel 16 (measured 2026-12-12) rounds a Double index half to even
        from yc import excel

        ws = self.ws
        self.assertEqual(ws.Range("A1").Offset(1.0, 2.0).Address, "$C$2")
        self.assertEqual(ws.Range("A1").Offset(RowOffset=1.5).Address, "$A$3")
        self.assertEqual(ws.Cells(2.7, 1).Address, "$A$3")
        self.assertEqual(excel.Sheets(1.0).Name, excel.Sheets(1).Name)
        ws.Range("B1").Value = 3
        self.assertEqual(ws.Cells(ws.Range("B1"), 1).Address, "$A$3")

    def test_a_double_click_on_the_fill_handle_in_a_table_stops_above_its_totals_row(self):
        # finder f17-22: Excel 16 (measured by clicks 2026-12-12) fills D2:D6 and leaves the totals row's D7
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{r}", r, r * 2, None] for r in range(2, 7)]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        lo.ShowTotals = True
        lo.ListColumns(4).TotalsCalculation = excel.xlTotalsCalculationSum
        ws.Range("D2").Value = 1
        ws.Range("D2").Select()
        x0, y0, x1, y1 = ui.cell_rect("D2")
        x, y = int(x1) - 1, int(y1) - 1
        self.keys(f"m:{x},{y}|w:3|D:{x},{y}|w:6")
        self.assertEqual(ws.Range("D6").Value, 1)
        self.assertTrue(ws.Range("D7").HasFormula)

    def test_sort_from_an_empty_cell_beside_a_table_sorts_nothing(self):
        # finder f17-23: Excel 16 (measured 2026-12-12) leaves the table as it is
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"], ["TSMC", 1, 2, 3], ["AAPL", 2, 3, 4], ["NVDA", 3, 4, 5], ["MSFT", 4, 5, 6], ["AMZN", 5, 6, 7]]
        ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        for cell in ("D7", "E3"):
            ws.Range(cell).Select()
            ui.command("SortAscending")
            time.sleep(0.3)
            self.keys("k:Escape")
            self.assertEqual([r[0] for r in ws.Range("A2:A6").Value], ["TSMC", "AAPL", "NVDA", "MSFT", "AMZN"])

    def test_ctrl_r_over_areas_one_in_column_a_fills_none(self):
        # finder f17-20: Excel 16 (measured by keys 2026-12-12) changes nothing
        ws = self.ws
        ws.Range("B2:D5").Value = [[r * 3 + c + 1 for c in range(3)] for r in range(4)]
        before = ws.Range("A1:D5").Value
        self.keys("g:A2,C4:D5|k:c-R|w:6")
        self.assertEqual(ws.Range("A1:D5").Value, before)
        self.keys("g:C1,C4:D5|k:c-D|w:6")
        self.assertEqual(ws.Range("A1:D5").Value, before)

    def test_autosum_beside_a_filtered_list_leaves_the_hidden_rows(self):
        # finder f17-5: Excel 16 (measured by keys 2026-12-12) writes E3:E6 and leaves the hidden E2
        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{r}", r * 10, r + 0.5, r] for r in range(1, 6)]
        ws.Range("A1:D6").AutoFilter(Field=2, Criteria1=">15")
        self.keys("g:E2:E6|k:a-Equal|w:6")
        self.assertIsNone(ws.Range("E2").Formula or None)
        self.assertIn("B3:D3", ws.Range("E3").Formula)

    def test_save_as_into_another_folder_takes_the_python_code_along(self):
        # finder f19-21: only the .ycg was written; the live screen stopped and the copy opened without code (Excel's Save
        # As keeps a workbook's macros)
        import shutil
        import tempfile

        src = tempfile.mkdtemp(prefix="yc_r12_src_")
        dst = tempfile.mkdtemp(prefix="yc_r12_dst_")
        with open(os.path.join(src, "main.py"), "w", encoding="utf-8") as f:
            f.write("# SPDX-License-Identifier: Apache-2.0\n\ndef Workbook_Open():\n    pass\n")
        os.makedirs(os.path.join(src, "sheets"))
        with open(os.path.join(src, "sheets", "Sheet1.py"), "w", encoding="utf-8") as f:
            f.write("x = 1\n")
        other = yc.launch(hidden=True, exe=EXE, lang="en")
        try:
            yc.connect(target=other.pid)
            from yc import excel

            excel.ActiveWorkbook.SaveAs(os.path.join(src, "book.ycg"))
            excel.ActiveWorkbook.SaveAs(os.path.join(dst, "book2.ycg"))
            self.assertTrue(os.path.exists(os.path.join(dst, "main.py")))
            self.assertTrue(os.path.exists(os.path.join(dst, "sheets", "Sheet1.py")))
        finally:
            other.terminate()
            other.wait(10)
            yc.connect(target=self.proc.pid)
            shutil.rmtree(src, ignore_errors=True)
            shutil.rmtree(dst, ignore_errors=True)

    def test_color_scale_average_and_rank_rules_as_excel(self):
        # finders f24-1, f24-9, f24-10 (Excel 16, measured 2026-12-12): a color scale whose formula point is #N/A colors
        # nothing, 0.2 among 0.1, 0.2, 0.3 is the average, and a rank of 0 or 1001 raises
        from yc import excel
        from yc.errors import ApplicationDefinedError

        ws = self.ws
        ws.Range("A1:A5").Value = [[1], [2], [3], [4], [5]]
        cs = ws.Range("A1:A5").FormatConditions.AddColorScale(ColorScaleType=3)
        cs.ColorScaleCriteria(2).Type = excel.xlConditionValueFormula
        cs.ColorScaleCriteria(2).Value = "=NA()"
        self.assertEqual({ws.Range(f"A{r}").DisplayFormat.Interior.Color for r in range(1, 6)}, {16777215})
        ws.Range("C1:C3").Value = [[0.1], [0.2], [0.3]]
        av = ws.Range("C1:C3").FormatConditions.AddAboveAverage()
        av.AboveBelow = excel.xlBelowAverage
        av.Interior.Color = 255
        self.assertEqual([ws.Range(f"C{r}").DisplayFormat.Interior.Color for r in range(1, 4)], [255, 16777215, 16777215])
        top = ws.Range("E1:E5").FormatConditions.AddTop10()
        for bad in (0, 1001):
            with self.assertRaises(ApplicationDefinedError):
                top.Rank = bad
        self.assertEqual(top.Rank, 10)
        ws.Range("G1:G3").Value = [["abc"], [45296], ["A3"]]
        for f1, cell in (("abc", "G1"), ("2024/1/5", "G2"), ("A3", "G3")):
            ws.Range("G1:G3").FormatConditions.Delete()
            r = ws.Range("G1:G3").FormatConditions.Add(Type=1, Operator=3, Formula1=f1)  # (f24-6: the value typed)
            r.Interior.Color = 255
            self.assertEqual(ws.Range(cell).DisplayFormat.Interior.Color, 255, f1)
        ws.Range("I1:I2").Value = [[1], [2]]
        r = ws.Range("I1:I2").FormatConditions.Add(Type=1, Operator=5, Formula1="=0")  # (f24-4: colors a macro records)
        r.Interior.ColorIndex = 6
        r.Font.ThemeColor = 6
        r.Font.TintAndShade = -0.25
        self.assertEqual(ws.Range("I1").DisplayFormat.Interior.Color, 65535)
        self.assertNotEqual(ws.Range("I1").DisplayFormat.Font.Color, 0)
        self.assertEqual(r.Font.ThemeColor, 6)
        bar = ws.Range("K1:K3").FormatConditions.AddDatabar()  # (f24-7: as the macro recorder writes it)
        bar.NegativeBarFormat.ColorType = 0
        bar.NegativeBarFormat.Color.Color = 255
        bar.AxisColor.Color = 0
        bar.BarColor.TintAndShade = 0
        self.assertEqual((bar.AxisPosition, bar.PercentMin, bar.PercentMax, bar.NegativeBarFormat.ColorType), (2, 0, 100, 0))
        ws.Range("M1:M2").Value = [[3], [8]]
        bar2 = ws.Range("M1:M2").FormatConditions.AddDatabar()
        bar2.ShowValue = False
        self.assertEqual(ws.Range("M1").Text, "")  # (f24-8: Show Bar Only shows no value)
        self.assertEqual(ws.Range("M1").Value, 3)
        for bad in ("=A1:A2", "={1,0}"):  # (f24-11: refused, as in Excel)
            with self.assertRaises(ApplicationDefinedError):
                ws.Range("O1:O2").FormatConditions.Add(Type=2, Formula1=bad)
        ws.Range("Q1").Formula = '=TEXT(TODAY(),"yyyy-mm-dd")'
        ws.Range("Q2").Value = "x"
        ws.Range("Q1:Q2").FormatConditions.Add(Type=11, DateOperator=0).Interior.Color = 255  # (f24-2: xlTimePeriod, Today)
        self.assertEqual(ws.Range("Q1").DisplayFormat.Interior.Color, 255)
        self.assertEqual(ws.Range("Q2").DisplayFormat.Interior.Color, 16777215)
        ws.Range("S1:S4").Value = [[3], [-7], [8], [1]]
        ic = ws.Range("S1:S4").FormatConditions.AddIconSetCondition()
        self.assertEqual((ic.IconCriteria(1).Type, ic.IconCriteria(1).Value), (3, 0))  # (f24-12)
        sc = ws.Range("S1:S4").FormatConditions.AddColorScale(ColorScaleType=3)
        self.assertEqual((sc.ColorScaleCriteria(1).Value, sc.ColorScaleCriteria(3).Value), (-7, 8))
        self.assertEqual(ws.Range("S1:S4").FormatConditions.AddAboveAverage().NumStdDev, 1)

    def test_hiding_a_tables_filter_buttons_keeps_its_filter(self):
        # finder f18-28: Excel 16 (measured 2026-12-12) keeps rows 3 and 5 hidden and ShowAutoFilter True
        from yc import excel

        ws = self.ws
        ws.Range("A1:C5").Value = [["Sym", "Px", "Q"], ["AAPL", 185.5, 10], ["MSFT", 370, 20], ["AAPL", 185.5, 10], ["TSMC", 112, 30]]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:C5"), None, excel.xlYes)
        lo.Range.AutoFilter(Field=1, Criteria1="AAPL")
        lo.ShowAutoFilterDropDown = False
        self.assertEqual("".join("x" if ws.Rows(i).Hidden else "." for i in range(1, 6)), "..x.x")
        self.assertTrue(lo.ShowAutoFilter)
        self.assertFalse(lo.ShowAutoFilterDropDown)
        lo.ShowAutoFilterDropDown = True
        self.assertEqual("".join("x" if ws.Rows(i).Hidden else "." for i in range(1, 6)), "..x.x")

    def test_remove_duplicates_over_grouped_rows_is_refused(self):
        # finder f18-18: Excel 16 (measured 2026-12-12) raises and leaves the list
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"], ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
        ws.Rows("3:4").Group()
        with self.assertRaises(Exception):
            ws.Range("A1:D6").RemoveDuplicates(Columns=1, Header=excel.xlYes)
        self.assertEqual([r[0] for r in ws.Range("A1:A6").Value], ["h1", "b", "a", "c", "a", "d"])
        ws.Rows("3:4").Ungroup()

    def test_copied_cells_keep_their_rules_order(self):
        # finder f18-9: Excel 16 (measured 2026-12-12) puts the copies on top in the source's order
        ws = self.ws
        ws.Range("C2:C6").Value = [[1], [2], [3], [4], [5]]
        ws.Range("C2:C6").FormatConditions.Add(Type=2, Formula1="=$C2>2")
        ws.Range("A2:E6").FormatConditions.Add(Type=2, Formula1="=$E2=1")
        ws.Range("C3:C4").Copy(Destination=ws.Range("H3"))
        self.assertEqual(ws.Range("H3").FormatConditions(1).Formula1, "=$C3>2")

    def test_one_cell_pasted_onto_a_merged_cell_keeps_it_merged(self):
        # finder f17-16: Excel 16 (measured 2026-12-12) keeps B3:C4 merged and puts AAPL in it
        ws = self.ws
        ws.Range("A2").Value = "AAPL"
        ws.Range("B3:C4").Merge()
        ws.Range("B3").Value = 20
        ws.Range("A2").Copy(Destination=ws.Range("B3:C4"))
        self.assertTrue(ws.Range("B3").MergeCells)
        self.assertEqual(ws.Range("B3").MergeArea.Address, "$B$3:$C$4")
        self.assertEqual(ws.Range("B3").Value, "AAPL")
        self.assertIsNone(ws.Range("C4").Value)

    def test_sort_from_a_list_under_a_merged_title_sorts_the_list(self):
        # finder f17-14: Excel 16 (measured 2026-12-12 through ExecuteMso) sorts rows 3:7 by Price, rows 1:2 stay
        from yc import ui

        ws = self.ws
        ws.Range("A1").Value = "Report"
        ws.Range("A1:D1").Merge()
        ws.Range("A2:D7").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 1, 1.5, 1], ["MSFT", 2, 2.25, 2], ["TSMC", 3, 3, 3], ["NVDA", 4, 4.75, 4], ["AMZN", 5, 5, 5]]
        ws.Range("C3").Select()
        self.assertTrue(ui.command("SortDescending"))
        time.sleep(0.4)
        self.assertEqual([r[0] for r in ws.Range("A1:A7").Value], ["Report", "Name", "AMZN", "NVDA", "TSMC", "MSFT", "AAPL"])

    def test_autocomplete_in_a_table_leaves_its_totals_row_out(self):
        # finder f17-27: Excel 16 (measured by keys 2026-12-12) completes t to TSMC beside a totals row's Total
        from yc import excel

        ws = self.ws
        ws.Range("A1:B6").Value = [["Name", "Qty"], ["AAPL", 1], ["TSMC", 2], ["MSFT", 3], ["NVDA", 4], ["AMZN", 5]]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:B6"), None, excel.xlYes)
        lo.ShowTotals = True
        self.keys("g:A4|t:t|k:Enter|w:6")
        self.assertEqual(ws.Range("A4").Value, "TSMC")
        self.keys("g:A5|t:to|k:Enter|w:6")
        self.assertEqual(ws.Range("A5").Value, "to")

    def test_ctrl_down_in_a_table_stops_on_the_last_data_row_above_an_empty_total(self):
        # finder f17-25: Excel 16 (measured by keys 2026-12-12) goes to B6, and Ctrl+Shift+Down selects B3:B6
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{r}", r, r * 2, r * 3] for r in range(2, 7)]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:D6"), None, excel.xlYes)
        lo.ShowTotals = True
        self.keys("g:B3|k:c-DownArrow|w:4")
        self.assertEqual(excel.ActiveCell.Address(False, False), "B6")
        self.keys("g:B3|k:c-s-DownArrow|w:4")
        self.assertEqual(excel.Selection.Address(False, False), "B3:B6")

    def test_enter_after_a_tab_on_a_protected_sheet_goes_back_to_the_tabs_column(self):
        # finder f17-18: Excel 16 (measured by keys 2026-12-12): B2, Tab (to E2), Enter is B3
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{r}", r, r * 2, r * 3] for r in range(2, 7)]
        ws.Range("B2:B6").Locked = False
        ws.Range("E2:E4").Locked = False
        ws.Protect()
        try:
            self.keys("g:B2|k:Tab|w:2|k:Enter|w:4")
            self.assertEqual(excel.ActiveCell.Address(False, False), "B3")
        finally:
            ws.Unprotect()

    def test_has_spill_only_for_a_dynamic_array_that_spills(self):
        # finder f25-2: Excel 16 (measured 2026-12-12): False for =1+1 and for a #SPILL! anchor
        ws = self.ws
        ws.Range("G9").Formula2 = "=1+1"
        self.assertFalse(ws.Range("G9").HasSpill)
        self.assertIsNone(ws.Range("G9").SpillingToRange)
        ws.Range("G1").Formula2 = "=SEQUENCE(5)"
        self.assertTrue(ws.Range("G1").HasSpill)
        self.assertEqual(ws.Range("G1").SpillingToRange.Address, "$G$1:$G$5")
        ws.Range("G3").Value = 7
        self.assertFalse(ws.Range("G1").HasSpill)

    def test_a_value_typed_into_a_spill_in_manual_calculation_shows_spill(self):
        # finder f25-1: Excel 16 (measured 2026-12-12) shows #SPILL! at once, and keeps it after the value is cleared
        from yc import excel

        ws = self.ws
        ws.Range("G1").Formula2 = "=SEQUENCE(3)"
        excel.Application.Calculation = excel.xlCalculationManual
        try:
            ws.Range("G2").Value = 5
            self.assertEqual(ws.Range("G1").Text, "#SPILL!")
            ws.Range("G2").ClearContents()
            self.assertEqual(ws.Range("G1").Text, "#SPILL!")
        finally:
            excel.Application.Calculation = excel.xlCalculationAutomatic
        self.assertEqual(ws.Range("G3").Value, 3)

    def test_typing_under_a_list_leaves_a_running_total_alone(self):
        # finder f17-17: Excel 16 (measured by keys 2026-12-12) adds nothing under =E6+B7
        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"]] + [[f"n{r}", r, r * 2, r * 3] for r in range(2, 7)]
        ws.Range("E1").Value = "Cum"
        ws.Range("E2").Formula = "=B2"
        ws.Range("E3:E6").Formula = "=E2+B3"
        self.keys("g:B7|t:7|k:Enter|w:6")
        self.assertEqual(ws.Range("E7").Formula, "")

    def test_each_view_keeps_its_own_zoom(self):
        # finder f19-4: Excel 16 (measured 2026-12-12): Page Break Preview opens at 60% and Normal keeps its zoom
        from yc import excel

        win = excel.ActiveWindow
        win.Zoom = 120
        win.View = excel.xlPageBreakPreview
        self.assertEqual(win.Zoom, 60)
        win.View = excel.xlNormalView
        self.assertEqual(win.Zoom, 120)
        win.Zoom = 100

    def test_merge_over_a_spill_keeps_none_of_its_values(self):
        # finder f25-3: Excel 16 (measured 2026-12-12) merges H2:I2 empty and G1 shows #SPILL!
        from yc import ui

        ws = self.ws
        ws.Range("G1").Formula2 = "=SEQUENCE(3,2)"
        ws.Range("H2:I2").Select()
        self.assertTrue(ui.command("MergeCenter"))
        time.sleep(0.4)
        self.assertEqual(ws.Range("H2").Formula, "")
        self.assertEqual(ws.Range("G1").Text, "#SPILL!")

    def test_fill_right_from_a_spill_changes_nothing(self):
        # finder f25-9: Excel 16 (measured 2026-12-12) leaves the spill and H3 as they are
        ws = self.ws
        ws.Range("G1").Formula2 = "=SEQUENCE(5)"
        self.keys("g:G3:H3|k:c-R|w:6")
        self.assertEqual(ws.Range("G1").Text, "1")
        self.assertEqual(ws.Range("G3").Formula, "")
        self.assertIsNone(ws.Range("H3").Value)

    def test_a_validation_list_from_a_spill_takes_its_values(self):
        # finder f25-7: Excel 16 (measured 2026-12-12) takes TSMC against =$G$1# over =UNIQUE(B2:B4)
        ws = self.ws
        ws.Range("B2:B4").Value = [["AAPL"], ["MSFT"], ["TSMC"]]
        ws.Range("G1").Formula2 = "=UNIQUE(B2:B4)"
        ws.Range("K1:K3").Validation.Add(3, 1, 1, "=$G$1#")
        ws.Range("K1").Value = "TSMC"
        self.assertTrue(ws.Range("K1").Validation.Value)
        self.keys("g:K2|t:MSFT|k:Enter|w:6")
        self.assertEqual(ws.Range("K2").Value, "MSFT")

    def test_data_tools_leave_a_spill_alone(self):
        # finders f25-4, f25-5: Excel 16 (measured 2026-12-12): Text to Columns into a spill and Subtotal over one raise,
        # a series over one changes nothing
        ws = self.ws
        ws.Range("G1").Formula2 = "=SEQUENCE(6,2)"
        ws.Range("K1:K2").Value = [["a,b"], ["c,d"]]
        with self.assertRaises(Exception):
            ws.Range("K1:K2").TextToColumns(Destination=ws.Range("H2"), DataType=1, Comma=True)
        ws.Range("H2:H4").DataSeries(2, -4132, 1, 5)
        self.assertEqual(ws.Range("G1").Text, "1")
        self.assertEqual(ws.Range("H3").Value, 6)

    def test_a_step_taken_back_keeps_the_sheets_store_and_protection(self):
        # Ctrl+Z of a row inserted took back what a script had kept in Worksheet.Store since, and took a sheet's
        # protection off without its password when the sheet was protected after the step
        from yc import ui

        ws = self.ws
        ws.Range("A1:A5").Value = [[1], [2], [3], [4], [5]]
        ws.Store["last_order"] = 100
        self.keys("g:9:9|w:1|x:InsertRows")
        ws.Store["last_order"] = 250
        self.keys("k:c-Z")
        self.assertEqual(ws.Store.get("last_order"), 250)
        self.keys("g:9:9|w:1|x:InsertRows")
        self.keys("g:A2|w:1|t:999|k:Enter")
        ws.Protect("pw")
        try:
            self.assertEqual(ui.state()["undo"]["depth"], 0)
            self.keys("k:c-Z")
            self.assertTrue(ws.ProtectContents)
            self.assertEqual(ws.Range("A2").Value, 999)
        finally:
            ws.Unprotect("pw")

    def test_a_step_taken_back_leaves_the_alerts_the_kill_switch_and_the_password(self):
        # Ctrl+Z of a row inserted before took back an alert rule added since, the kill switch's macro, a parameter
        # cell, the change log's lines and the file's password: none of them is a step, and all came from the workbook
        # the step had found
        from yc import alerts, excel, safety

        ws = self.ws
        ws.Range("A1:A5").Value = [[1], [2], [3], [4], [5]]
        self.keys("g:9:9|w:1|x:InsertRows")
        name = "Limit" + ws.Name
        lines = len(safety.change_log())
        alerts.add(name, f"'{ws.Name}'!A1", ">", 500)
        safety.parameter(f"'{ws.Name}'!C2", name="Size" + ws.Name, min=1, max=10)
        safety.on_kill("flatten_all")
        safety.log("order", "TXF", "0", "1")
        excel.ThisWorkbook.Password = "secret"
        try:
            self.keys("k:c-Z")
            self.assertIn(name, [r.get("name") for r in alerts.rules()])
            self.assertIn("Size" + ws.Name, [q.get("name") for q in safety.parameters()])
            self.assertEqual(safety.settings().get("kill_macro"), "flatten_all")
            self.assertEqual(len(safety.change_log()), lines + 1)
            self.assertTrue(excel.ThisWorkbook.HasPassword)
        finally:
            excel.ThisWorkbook.Password = ""
            alerts.remove(name)
            safety.remove_parameter(f"'{ws.Name}'!C2")
            safety.on_kill("")

    def test_a_row_the_feed_adds_leaves_the_steps_just_made(self):
        # a blotter that got a row every few seconds ended every step the person had made: Ctrl+Z did nothing
        from yc import data, ui

        ws = self.ws
        t = data.bind(ws, {"Id": [1, 2], "Qty": [10.0, 20.0]}, key="Id", name="Blotter" + ws.Name, at="D10", record=False)
        self.keys("g:H2|w:1|t:note|k:Enter")
        t.update({"Id": [3], "Qty": [30.0]}, wait=True)       # a new key: a row at the table's end
        t.append({"Id": [4], "Qty": [40.0]})
        t.update({"Id": [4], "Qty": [41.0]}, wait=True)
        self.assertEqual(ui.state()["undo"]["depth"], 1)
        self.keys("k:c-Z")
        self.assertIsNone(ws.Range("H2").Value)
        self.assertEqual([r[0] for r in ws.Range("E11:E14").Value], [10.0, 20.0, 30.0, 41.0])
        t.unbind(delete=True)

    def test_a_scripts_cut_ends_the_steps_made_before(self):
        # Ctrl+Z after a script cut the cell a value was typed in put the value from before the typing back where the
        # cell had been: the list then held both, the old value and the moved one. And a formula a step brought back
        # read the place the cells had left
        from yc import ui

        ws = self.ws
        ws.Range("A1:B6").Value = [[f"k{i}", i * 10] for i in range(1, 7)]
        ws.Range("F1").Formula = "=B5*2"
        self.keys("g:B5|w:1|t:555|k:Enter")
        self.keys("g:F1|w:1|t:=B5*3|k:Enter")
        ws.Range("B4:B6").Cut(Destination=ws.Range("D4"))
        self.assertEqual(ws.Range("D5").Value, 555)
        self.assertEqual(ws.Range("F1").Formula, "=D5*3")
        self.assertEqual(ui.state()["undo"]["depth"], 0)
        self.keys("k:c-Z")
        self.assertIsNone(ws.Range("B5").Value)
        self.assertEqual(ws.Range("D5").Value, 555)
        self.assertEqual(ws.Range("F1").Formula, "=D5*3")

    def test_a_live_table_ticking_keeps_the_undo_list(self):
        # finder f21-1: while a live table ticked, Delete Sheet Rows couldn't be undone
        from yc import data, excel, ui

        ws = self.ws
        ws.Range("A1:A6").Value = [[10], [20], [30], [40], [50], [60]]
        t = data.bind(ws, {"Sym": ["A", "B"], "Px": [1.0, 2.0]}, key="Sym", name="UndoLive" + ws.Name, at="D10", record=False)
        ws.Range("A3").Select()
        self.assertTrue(ui.command("DeleteRows"))
        time.sleep(0.3)
        for i in range(5):
            t.update({"Sym": ["A", "B"], "Px": [3.0 + i, 4.0 + i]}, wait=True)
        self.keys("k:c-Z|w:6")
        self.assertEqual(ws.Range("A3").Value, 30)
        # and the table shows what the feed sent since the rows were deleted, not what it held then
        self.assertEqual([r[0] for r in ws.Range("E11:E12").Value], [7.0, 8.0])

    def test_protecting_a_protected_workbook_asks_its_password(self):
        # finder f26-1: Excel 16 (measured 2026-12-12) raises and keeps the protection and its password
        from yc import excel

        wb = excel.ActiveWorkbook
        wb.Protect("wb")
        try:
            with self.assertRaises(Exception):
                wb.Protect("zz", Structure=False)
            self.assertTrue(wb.ProtectStructure)
        finally:
            wb.Unprotect("wb")
        self.assertFalse(wb.ProtectStructure)

    def test_a_protected_sheet_locks_its_charts_and_lets_unlocked_shapes_go(self):
        # finders f26-2, f26-3 (Excel 16, measured 2026-12-12): moving a chart raises, deleting an unlocked shape works
        ws = self.ws
        ws.Range("A1:B3").Value = [["a", 1], ["b", 2], ["c", 3]]
        ws.ChartObjects.Add(100, 10, 200, 100).Chart.SetSourceData(ws.Range("A1:B3"))
        ws.Shapes.AddShape(1, 10, 120, 40, 40).Name = "box"
        ws.Shapes("box").Locked = False
        ws.Protect(Password="pw")
        try:
            with self.assertRaises(Exception):
                ws.ChartObjects(1).Left = 300
            self.assertEqual(ws.ChartObjects(1).Left, 100)
            ws.Shapes("box").Delete()
            self.assertEqual(ws.Shapes.Count, 1)  # (the chart)
        finally:
            ws.Unprotect("pw")

    def test_protecting_a_protected_sheet_keeps_its_password(self):
        # finder f26-5 (Excel 16, measured 2026-12-12): Protect "pw2" over "pw" keeps "pw"; other options need "pw"
        ws = self.ws
        ws.Protect(Password="pw")
        ws.Protect(Password="pw2")
        with self.assertRaises(Exception):
            ws.Unprotect("pw2")
        with self.assertRaises(Exception):
            ws.Protect(Password="pw2", UserInterfaceOnly=True)
        ws.Unprotect("pw")
        self.assertFalse(ws.ProtectContents)

    def test_a_paste_onto_an_input_cell_of_a_protected_sheet_keeps_it_unlocked(self):
        # finder f26-6: Excel 16 (measured 2026-12-12): B2 stays unlocked and takes the next entry
        ws = self.ws
        ws.Range("A1").Value = 7
        ws.Range("A1").Font.Bold = True
        ws.Range("B2").Locked = False
        ws.Protect(Password="pw")
        try:
            ws.Range("A1").Copy(Destination=ws.Range("B2"))
            self.assertEqual(ws.Range("B2").Value, 7)
            self.assertFalse(ws.Range("B2").Locked)
            ws.Range("B2").Value = 5
            self.assertEqual(ws.Range("B2").Value, 5)
        finally:
            ws.Unprotect("pw")

    def test_text_to_columns_on_a_protected_sheet_changes_nothing(self):
        # finder f26-7: Excel 16 (measured 2026-12-12) refuses it whole, unlocked cells or not
        from yc.excel import xlDelimited

        ws = self.ws
        ws.Range("B2:B4").Value = "1,2"
        ws.Range("B2:C4").Locked = False
        ws.Protect(Password="pw")
        try:
            with self.assertRaises(Exception):
                ws.Range("B2:B4").TextToColumns(Destination=ws.Range("B2"), DataType=xlDelimited, Comma=True)
            self.assertEqual(ws.Range("B2").Value, "1,2")
            self.assertIsNone(ws.Range("C2").Value)
        finally:
            ws.Unprotect("pw")

    def test_an_edit_range_takes_a_title_and_opens_with_its_password(self):
        # finder f26-8: Excel 16 (measured 2026-12-12)
        ws = self.ws
        ranges = ws.Protection.AllowEditRanges
        ranges.Add(Title="orders", Range=ws.Range("B5:C6"), Password="ep")
        ranges(1).Title = "fills"
        self.assertEqual(ranges(1).Title, "fills")
        ws.Protect(Password="pw")
        try:
            with self.assertRaises(Exception):
                ws.Range("B5").Value = 2
            with self.assertRaises(Exception):
                ranges(1).Unprotect("wrong")
            ranges(1).Unprotect("ep")
            ws.Range("B5").Value = 3
            self.assertEqual(ws.Range("B5").Value, 3)
        finally:
            ws.Unprotect("pw")
            ranges(1).Delete()

    def test_the_normal_style_on_a_protected_sheet_keeps_the_cells_locks(self):
        # finder f26-9: Excel 16 (measured 2026-12-12) applies the style without its protection part
        ws = self.ws
        ws.Range("A1:B1").Value = 1
        ws.Range("A1").Font.Bold = True
        ws.Range("B1").Locked = False
        ws.Protect(Password="pw", AllowFormattingCells=True)
        try:
            ws.Range("A1").Style = "Normal"
            self.assertFalse(ws.Range("A1").Font.Bold)
            ws.Range("B1").Style = "Normal"
            self.assertFalse(ws.Range("B1").Locked)
            self.assertTrue(ws.Range("A1").Locked)
        finally:
            ws.Unprotect("pw")

    def test_a_link_with_display_text_keeps_a_number_or_a_formula(self):
        # finder f26-12: Excel 16 (measured 2026-12-12) links the cell and keeps what it holds; text and empty cells
        # take the text
        ws = self.ws
        ws.Range("B1").Value = 20
        ws.Range("B3").Formula = "=1+1"
        ws.Range("B5").Value = "abc"
        for a in ("B1", "B3", "B5", "B7"):
            ws.Hyperlinks.Add(Anchor=ws.Range(a), Address="https://y.com", TextToDisplay="go")
        self.assertEqual(ws.Range("B1").Value, 20)
        self.assertEqual(ws.Range("B3").Formula, "=1+1")
        self.assertEqual(ws.Range("B5").Value, "go")
        self.assertEqual(ws.Range("B7").Value, "go")
        self.assertEqual(ws.Hyperlinks.Count, 4)

    def test_replace_matches_full_width_text(self):
        # finder f27-6: Excel 16 (measured 2026-12-12, MatchByte False)
        from yc.excel import xlPart

        ws = self.ws
        ws.Range("A1:A4").Value = [["ＡＡＰＬ"], ["MSFT"], ["AAPL"], ["aapl x"]]
        ws.Range("A1:A2").Replace(What="AAPL", Replacement="X", LookAt=xlPart)
        self.assertEqual(ws.Range("A1").Value, "X")
        ws.Range("A3:A4").Replace(What="Ａ", Replacement="b", LookAt=xlPart)
        self.assertEqual(ws.Range("A3").Value, "bbPL")
        self.assertEqual(ws.Range("A4").Value, "bbpl x")

    def test_save_as_text_formats_are_tab_separated(self):
        # finder f27-12: Excel 16 (measured 2026-12-12): xlText TAB-separated, xlUnicodeText TAB-separated UTF-16LE with
        # its byte order mark
        import os
        import tempfile

        from yc import excel

        ws = self.ws
        ws.Range("A1:B2").Value = [["代號", "q"], ["'2330", 5]]
        folder = tempfile.mkdtemp()
        uni, tab = os.path.join(folder, "u.txt"), os.path.join(folder, "t.txt")
        excel.ActiveWorkbook.SaveAs(uni, 42)
        excel.ActiveWorkbook.SaveAs(tab, -4158)
        with open(uni, "rb") as f:
            raw = f.read()
        self.assertTrue(raw.startswith(b"\xff\xfe"))
        self.assertEqual(raw[2:].decode("utf-16-le").splitlines()[0], "代號\tq")
        with open(tab, "rb") as f:
            self.assertEqual(f.read().decode("utf-8-sig").splitlines()[1], "2330\t5")

    def test_a_pivot_table_orders_chinese_labels_by_strokes(self):
        # finder f27-13: Excel 16 (measured 2026-12-12): Wang Pin (4 strokes) before TSMC (5), as Sort orders them
        from yc.excel import ActiveWorkbook, xlDatabase, xlRowField, xlSum

        ws = self.ws
        ws.Range("A1:B3").Value = [["n", "q"], ["台積電", 1], ["王品", 2]]
        pc = ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData=ws.Range("A1:B3"))
        pt = pc.CreatePivotTable(TableDestination=ws.Range("D1"), TableName="ptStroke")
        pt.PivotFields("n").Orientation = xlRowField
        pt.AddDataField(pt.PivotFields("q"), "S", xlSum)
        labels = [ws.Range(a).Value for a in ("D2", "D3")]
        self.assertEqual(labels, ["王品", "台積電"])

    def test_a_rule_with_no_color_clears_the_cells_fill_where_it_is_true(self):
        # finder f24-5: Excel 16 (measured 2026-12-12): the cells over 5 show no fill, the others stay yellow
        from yc.excel import xlCellValue, xlGreater, xlNone

        ws = self.ws
        ws.Range("A1:A4").Value = [[3], [7], [8], [1]]
        ws.Range("A1:A4").Interior.Color = 65535
        r = ws.Range("A1:A4").FormatConditions.Add(Type=xlCellValue, Operator=xlGreater, Formula1="=5")
        r.Interior.Pattern = xlNone
        self.assertEqual(ws.Range("A2").DisplayFormat.Interior.Color, 16777215)
        self.assertEqual(ws.Range("A1").DisplayFormat.Interior.Color, 65535)
        self.assertEqual(ws.Range("A2").Interior.Color, 65535)
        self.assertEqual(r.Interior.ColorIndex, xlNone)

    def test_pick_from_list_leaves_out_the_lists_header(self):
        # finder f17-29: Excel 16 (measured 2026-12-12 by keys): AAPL, AMZN, MSFT, NVDA, TSMC without the header Name (five
        # Downs reach TSMC here; with Name among them, NVDA), and under a column of numbers nothing is offered
        ws = self.ws
        ws.Range("A1:C6").Value = [["Name", "Qty", "Price"], ["MSFT", 1, 10], ["AAPL", 2, 20], ["TSMC", 3, 30], ["NVDA", 4, 40],
                                   ["AMZN", 5, 50]]
        ws.Range("A7").Select()
        self.keys("k:a-DownArrow|w:3|k:DownArrow|k:DownArrow|k:DownArrow|k:DownArrow|k:DownArrow|w:2|k:Enter")
        self.assertEqual(ws.Range("A7").Value, "TSMC")
        ws.Range("C7").Select()
        self.keys("k:a-DownArrow|w:3|k:DownArrow|w:2|k:Enter|w:2|k:Escape")
        self.assertIsNone(ws.Range("C7").Value)

    def test_fill_up_into_a_table_header_writes_the_value_shown(self):
        # finder f17-21: Excel 16 (measured 2026-12-12 through ExecuteMso FillUp): the header reads "15", the value D2 shows
        from yc import ui
        from yc.excel import xlSrcRange, xlYes

        ws = self.ws
        ws.Range("A1:D3").Value = [["Sym", "Qty", "Px", "Val"], ["AAPL", 10, 1.5, None], ["MSFT", 2, 3, None]]
        ws.Range("D2:D3").Formula = "=B2*C2"
        ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D3"), None, xlYes)
        ws.Range("D1").Select()
        self.assertTrue(ui.command("FillUp"))
        ui.state()
        self.assertEqual(ws.Range("D1").Value, "15")
        self.assertEqual(ws.Range("D1").Formula, "15")

    def test_ctrl_d_under_a_title_merged_across_takes_its_value(self):
        # finder f17-15: Excel 16 (measured 2026-12-12 by keys): A2 (or B2) under A1:D1 merged takes "Report"
        ws = self.ws
        ws.Range("A1").Value = "Report"
        ws.Range("A1:D1").Merge()
        ws.Range("A2:D3").Value = [["Name", "Qty", "Px", "Val"], ["AAPL", 1, 2, 3]]
        ws.Range("B2").Select()
        self.keys("k:c-D")
        self.assertEqual(ws.Range("B2").Value, "Report")
        self.assertEqual(ws.Range("A2").Value, "Name")
        self.assertEqual(ws.Range("A1:D1").MergeCells, True)

    def test_tab_in_a_selection_of_a_protected_sheet_visits_unlocked_cells(self):
        # finder f17-19: Excel 16 (measured 2026-12-12 by keys): B5:E5 with only B5 unlocked keeps B5 active; A1:D6 from
        # B2 goes to B3
        from yc import excel

        ws = self.ws
        ws.Range("A1:E6").Value = 1
        ws.Range("B2:B6").Locked = False
        ws.Protect(Password="pw")
        try:
            ws.Range("B5:E5").Select()
            self.keys("k:Tab")
            self.assertEqual(excel.ActiveCell.Address(False, False), "B5")
            ws.Range("A1:D6").Select()
            ws.Range("B2").Activate()
            self.keys("k:Tab")
            self.assertEqual(excel.ActiveCell.Address(False, False), "B3")
        finally:
            ws.Unprotect("pw")

    def test_percent_style_and_ctrl_9_reach_grouped_sheets(self):
        # finder f17-32: Excel 16 (measured 2026-12-12 by keys): S2's B3 takes 0% and its row 3 hides too
        from yc import excel

        ws = self.ws
        other = excel.Worksheets.Add(After=ws)
        try:
            for sh in (ws, other):
                sh.Range("B3").Value = 0.25
            ws.Activate()
            excel.Sheets([ws.Name, other.Name]).Select()
            ws.Range("B3").Select()
            self.keys("k:c-s-5|w:3|k:c-9|w:3")
            self.assertEqual(other.Range("B3").NumberFormat, "0%")
            self.assertTrue(other.Rows(3).Hidden)
        finally:
            ws.Select()
            other.Delete()

    def test_a_formula_typed_into_a_calculated_column_gives_it_the_cells_format(self):
        # finder f17-31: Excel 16 (measured 2026-12-12 by keys): every cell of D2:D6 is =C? in 0%
        from yc.excel import xlSrcRange, xlYes

        ws = self.ws
        ws.Range("A1:D4").Value = [["Sym", "Qty", "Px", "Val"], ["A", 1, 0.5, None], ["B", 2, 0.25, None], ["C", 3, 0.125, None]]
        ws.Range("D2:D4").Formula = "=B2*C2"
        ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D4"), None, xlYes)
        ws.Range("D3").NumberFormat = "0%"
        ws.Range("D3").Select()
        self.keys("t:=C3|k:Enter")
        self.assertEqual(ws.Range("D2").Formula, "=C2")
        self.assertEqual(ws.Range("D2").NumberFormat, "0%")
        self.assertEqual(ws.Range("D4").NumberFormat, "0%")

    def test_add_chart2_without_a_place_puts_the_chart_mid_window(self):
        # finder f29-1: Excel 16 (measured 2026-12-12) centers it in the window; at A1 it covered the data it plots
        from yc import excel

        ws = self.ws
        ws.Range("A1:B4").Value = [["d", "px"], [1, 10], [2, 11], [3, 12]]
        ws.Range("A1:B4").Select()
        shp = ws.Shapes.AddChart2(227, 4)
        vr = excel.ActiveWindow.VisibleRange
        self.assertGreater(shp.Left, 0)
        self.assertAlmostEqual(shp.Left + shp.Width / 2, vr.Left + vr.Width / 2, delta=2)
        self.assertAlmostEqual(shp.Top + shp.Height / 2, vr.Top + vr.Height / 2, delta=2)

    def test_a_chart_of_a_table_leaves_its_totals_row_out(self):
        # finder f29-12: Excel 16 (measured 2026-12-12): three categories, no Total
        from yc.excel import xlSrcRange, xlYes

        ws = self.ws
        ws.Range("A1:B4").Value = [["d", "vol"], ["a", 10], ["b", 20], ["c", 30]]
        lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B4"), None, xlYes)
        lo.ShowTotals = True
        ws.Range("A2").Select()
        ch = ws.Shapes.AddChart2(201, 51).Chart
        self.assertEqual(list(ch.SeriesCollection(1).Values), [10, 20, 30])

    def test_charts_add_plots_every_selected_area(self):
        # finder f29-7: Excel 16 (measured 2026-12-12): A1:A4,C1:C4 is Close by date
        from yc import excel

        ws = self.ws
        ws.Range("A1:C4").Value = [["Date", "Open", "Close"], ["d1", 1, 10], ["d2", 2, 11], ["d3", 3, 12]]
        ws.Range("A1:A4,C1:C4").Select()
        cs = excel.Charts.Add()
        try:
            self.assertEqual(cs.SeriesCollection().Count, 1)
            self.assertEqual(cs.SeriesCollection(1).Name, "Close")
            self.assertEqual(list(cs.SeriesCollection(1).Values), [10, 11, 12])
        finally:
            cs.Delete()

    def test_a_bar_colored_through_interior_as_recorded_macros_do(self):
        # finder f29-5: Excel 16 (measured 2026-12-12): Series.Interior.Color and Points(2).Interior.Color set the fills
        ws = self.ws
        ws.Range("A1:B4").Value = [["d", "px"], ["a", 10], ["b", 11], ["c", 12]]
        ws.Range("A1:B4").Select()
        ch = ws.Shapes.AddChart2(201, 51).Chart
        s = ch.SeriesCollection(1)
        s.Interior.Color = 255
        self.assertEqual(s.Interior.Color, 255)
        s.Points(2).Interior.Color = 65280
        self.assertEqual(s.Points(2).Interior.Color, 65280)
        s.Points(2).ApplyDataLabels()
        self.assertTrue(s.Points(2).HasDataLabel)
        with self.assertRaises(AttributeError):
            s.Interior.Colour = 1

    def test_location_as_object_keeps_the_place_and_activates_the_chart(self):
        # finder f29-2: Excel 16 (measured 2026-12-12)
        from yc import excel
        from yc.excel import xlLocationAsObject

        ws = self.ws
        ws.Range("A1:B3").Value = [["d", "px"], ["a", 1], ["b", 2]]
        other = excel.Worksheets.Add(After=ws)
        try:
            co = ws.ChartObjects.Add(150, 40, 200, 100)
            co.Chart.SetSourceData(ws.Range("A1:B3"))
            co.Chart.Location(xlLocationAsObject, other.Name)
            self.assertEqual(excel.ActiveSheet.Name, other.Name)
            self.assertIsNotNone(excel.ActiveChart)
            self.assertEqual(other.ChartObjects(1).Left, 150)
            self.assertEqual(other.ChartObjects(1).Top, 40)
        finally:
            ws.Activate()
            other.Delete()

    def test_series_collection_extend_takes_a_new_row(self):
        # finder f29-6: a daily macro adds the new day's row with SeriesCollection.Extend
        ws = self.ws
        ws.Range("A1:B4").Value = [["d", "px"], ["a", 10], ["b", 11], ["c", 12]]
        ws.Range("A1:B4").Select()
        ch = ws.Shapes.AddChart2(227, 4).Chart
        ws.Range("A5:B5").Value = [["d", 13]]
        ch.SeriesCollection.Extend(ws.Range("A5:B5"))
        self.assertEqual(list(ch.SeriesCollection(1).Values), [10, 11, 12, 13])
        self.assertEqual(list(ch.SeriesCollection(1).XValues), ["a", "b", "c", "d"])

    def test_an_automatic_series_color_reads_as_drawn(self):
        # finder f29-8: Excel 16 (measured 2026-12-12): the theme's first accent, not 0
        ws = self.ws
        ws.Range("A1:B4").Value = [["d", "px"], ["a", 10], ["b", 11], ["c", 12]]
        ws.Range("A1:B4").Select()
        ch = ws.Shapes.AddChart2(227, 4).Chart
        rgb = ch.SeriesCollection(1).Format.Line.ForeColor.RGB
        self.assertNotEqual(rgb, 0)

    def test_a_volume_stock_chart_reads_its_series_as_excel(self):
        # finder f29-10: Excel 16 (measured 2026-12-12): volume 51 on the primary axis, prices 89 on the secondary; changed
        # to lines, no up / down bars or high-low lines
        ws = self.ws
        ws.Range("A1:F4").Value = [["d", "vol", "o", "h", "l", "c"], ["a", 100, 10, 12, 9, 11], ["b", 120, 11, 13, 10, 12],
                                   ["c", 90, 12, 14, 11, 13]]
        ws.Range("A1:F4").Select()
        ch = ws.Shapes.AddChart2(-1, 91).Chart
        self.assertEqual(ch.SeriesCollection(1).ChartType, 51)
        self.assertEqual(ch.SeriesCollection(1).AxisGroup, 1)
        self.assertEqual(ch.SeriesCollection(2).ChartType, 89)
        self.assertEqual(ch.SeriesCollection(2).AxisGroup, 2)
        ch.ChartType = 4
        self.assertFalse(ch.ChartGroups(1).HasUpDownBars)
        self.assertFalse(ch.ChartGroups(1).HasHiLoLines)

    def test_a_cut_onto_a_smaller_destination_over_data_is_refused(self):
        # finder f28-10: Excel 16 (measured 2026-12-12): refused, nothing moves; over empty cells it goes through
        ws = self.ws
        ws.Range("A1:A5").Value = 7
        ws.Range("A11").Value = 8
        with self.assertRaises(Exception):
            ws.Rows("2:3").Cut(Destination=ws.Rows(10))
        self.assertEqual(ws.Range("A2").Value, 7)
        self.assertEqual(ws.Range("A11").Value, 8)
        ws.Range("A11").Value = None
        ws.Rows("2:3").Cut(Destination=ws.Rows(10))
        self.assertEqual(ws.Range("A11").Value, 7)
        self.assertIsNone(ws.Range("A2").Value)

    def test_first_page_number_zero_is_kept_apart_from_automatic(self):
        # finder f28-4: Excel 16 (measured 2026-12-12) prints Page 0 and reads 0 back
        from yc.excel import xlAutomatic

        ps = self.ws.PageSetup
        ps.FirstPageNumber = 0
        self.assertEqual(ps.FirstPageNumber, 0)
        ps.FirstPageNumber = -3
        self.assertEqual(ps.FirstPageNumber, -3)
        ps.FirstPageNumber = xlAutomatic
        self.assertEqual(ps.FirstPageNumber, xlAutomatic)

    def test_page_setup_refuses_values_excel_refuses(self):
        # finder f28-5: Excel 16 (measured 2026-12-12) raises for each and keeps the setting
        ps = self.ws.PageSetup
        ps.Zoom = 80
        for name, value in (("Zoom", 5), ("Zoom", 401), ("FitToPagesWide", -1), ("PaperSize", 999),
                            ("Orientation", 3), ("Order", 5), ("PrintErrors", 9)):
            with self.assertRaises(Exception, msg=f"{name} = {value}"):
                setattr(ps, name, value)
        self.assertEqual(ps.Zoom, 80)
        ps.FitToPagesWide = False
        self.assertFalse(ps.FitToPagesWide)

    def test_trailing_blank_pages_are_not_counted(self):
        # finder f28-3: Excel 16 (measured 2026-12-12): 3 pages, the fourth (nothing on it) left out
        ws = self.ws
        ws.Rows("1:100").RowHeight = 15
        ws.Columns("A:D").ColumnWidth = 40
        ws.Range("A1").Value = "x"
        ws.Range("D1").Value = "y"
        ws.Range("A60").Value = "z"
        self.assertEqual(ws.PageSetup.Pages.Count, 3)

    def test_insert_page_break_reaches_grouped_sheets(self):
        # finder f28-9: Excel 16 (measured 2026-12-12): the break goes into every grouped sheet
        from yc import excel, ui

        ws = self.ws
        other = excel.Worksheets.Add(After=ws)
        try:
            ws.Activate()
            excel.Sheets([ws.Name, other.Name]).Select()
            ws.Range("A10").Select()
            self.assertTrue(ui.command("InsertPageBreak"))
            ui.state()
            self.assertEqual(other.HPageBreaks.Count, 1)
            self.assertEqual(other.HPageBreaks(1).Location.Row, 10)
        finally:
            ws.Select()
            ws.ResetAllPageBreaks()
            other.Delete()

    def test_page_breaks_show_after_the_pages_are_counted_or_previewed(self):
        # finder f28-8: Excel 16 (measured 2026-12-12): DisplayPageBreaks turns on
        from yc import excel
        from yc.excel import xlNormalView, xlPageBreakPreview

        ws = self.ws
        ws.DisplayPageBreaks = False
        ws.Range("A1").Value = 1
        _ = ws.PageSetup.Pages.Count
        self.assertTrue(ws.DisplayPageBreaks)
        ws.DisplayPageBreaks = False
        excel.ActiveWindow.View = xlPageBreakPreview
        excel.ActiveWindow.View = xlNormalView
        self.assertTrue(ws.DisplayPageBreaks)

    def test_a_grouped_sheet_exports_the_group_to_one_pdf(self):
        # finder f28-12: Excel 16 (measured 2026-12-12): both sheets in one PDF
        import os
        import re
        import tempfile

        from yc import excel

        ws = self.ws
        other = excel.Worksheets.Add(After=ws)
        try:
            ws.Range("A1").Value = "first"
            other.Range("A1").Value = "second"
            ws.Activate()
            excel.Sheets([ws.Name, other.Name]).Select()
            path = os.path.join(tempfile.mkdtemp(), "g.pdf")
            ws.ExportAsFixedFormat(0, path)
            with open(path, "rb") as f:
                pages = len(re.findall(rb"/Type\s*/Page[^s]", f.read()))
            self.assertEqual(pages, 2)
        finally:
            ws.Select()
            other.Delete()

    def test_hpagebreaks_lists_breaks_in_sheet_order(self):
        # finder f28-7: Excel 16 (measured 2026-12-12): a manual break before the print area comes first
        ws = self.ws
        ws.Range("A1:A200").Value = 1
        ws.PageSetup.PrintArea = "$A$20:$A$200"
        ws.HPageBreaks.Add(ws.Range("A5"))
        try:
            rows = [ws.HPageBreaks(i).Location.Row for i in range(1, ws.HPageBreaks.Count + 1)]
            self.assertEqual(rows, sorted(rows))
            self.assertEqual(rows[0], 5)
        finally:
            ws.ResetAllPageBreaks()
            ws.PageSetup.PrintArea = ""

    def test_a_control_linked_to_a_locked_cell_keeps_its_value_on_a_protected_sheet(self):
        # finder f26-13: Excel 16 (measured 2026-12-12): no error, the check box stays off, its cell empty; a new
        # LinkedCell goes through
        from yc.excel import xlCheckBox

        ws = self.ws
        ws.Shapes.AddFormControl(xlCheckBox, 10, 10, 80, 15)
        box = ws.Shapes(ws.Shapes.Count).ControlFormat
        box.LinkedCell = "$C$1"
        ws.Protect(Password="pw")
        try:
            box.Value = 1
            self.assertNotEqual(box.Value, 1)
            self.assertIsNone(ws.Range("C1").Value)
            box.LinkedCell = "$E$1"
            self.assertEqual(box.LinkedCell, "$E$1")
        finally:
            ws.Unprotect("pw")

    def test_a_protected_sheet_keeps_its_conditional_formats(self):
        # finder f26-14: Excel 16 (measured 2026-12-12): Delete raises and the rule stays, on an unlocked cell too
        from yc.excel import xlCellValue, xlGreater

        ws = self.ws
        ws.Range("B2").Locked = False
        ws.Range("B2").FormatConditions.Add(Type=xlCellValue, Operator=xlGreater, Formula1="5")
        ws.Protect(Password="pw")
        try:
            with self.assertRaises(Exception):
                ws.Range("B2").FormatConditions.Delete()
            self.assertEqual(ws.Range("B2").FormatConditions.Count, 1)
        finally:
            ws.Unprotect("pw")
            ws.Range("B2").FormatConditions.Delete()

    def test_create_pivot_table_without_a_destination_makes_a_new_sheet(self):
        # finder f26-15: Excel 16 (measured 2026-12-12): a new sheet, the report at its A3; the source untouched
        from yc import excel
        from yc.excel import xlDatabase, xlRowField, xlSum

        ws = self.ws
        ws.Range("A1:B3").Value = [["Sym", "Qty"], ["AAPL", 10], ["MSFT", 20]]
        n = excel.Worksheets.Count
        pc = excel.ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData=ws.Range("A1:B3"))
        pt = pc.CreatePivotTable(TableDestination="", TableName="pvNew")
        try:
            pt.AddDataField(pt.PivotFields("Qty"), "SumQ", xlSum)
            pt.PivotFields("Sym").Orientation = xlRowField
            self.assertEqual(excel.Worksheets.Count, n + 1)
            self.assertEqual(ws.Range("A1").Value, "Sym")
            self.assertEqual(ws.Range("A2").Value, "AAPL")
            self.assertEqual(pt.TableRange1.Row, 3)
        finally:
            sheet = excel.ActiveSheet
            ws.Activate()
            if sheet.Name != ws.Name:
                sheet.Delete()

    def test_a_hidden_formula_copied_off_a_protected_sheet_is_its_value(self):
        # finder f26-16: Excel 16 (measured 2026-12-12): 40, not the formula
        from yc import excel

        ws = self.ws
        other = excel.Worksheets.Add(After=ws)
        try:
            ws.Range("A1").Value = 20
            ws.Range("B1").Formula = "=A1*2"
            ws.Range("B1").FormulaHidden = True
            ws.Protect(Password="pw")
            ws.Range("B1").Copy(Destination=other.Range("H1"))
            self.assertEqual(other.Range("H1").Formula, "40")
            self.assertEqual(other.Range("H1").Value, 40)
        finally:
            ws.Unprotect("pw")
            ws.Activate()
            other.Delete()

    def test_a_cut_onto_an_input_cell_of_a_protected_sheet_brings_its_formats(self):
        # finder f26-17: Excel 16 (measured 2026-12-12): C1 holds 9 and is locked (the cut cell's Normal)
        from yc import excel

        ws = self.ws
        other = excel.Worksheets.Add(After=ws)
        try:
            ws.Range("C1").Locked = False
            ws.Protect(Password="pw")
            other.Range("H6").Value = 9
            other.Range("H6").Cut(Destination=ws.Range("C1"))
            self.assertEqual(ws.Range("C1").Value, 9)
            self.assertTrue(ws.Range("C1").Locked)
        finally:
            ws.Unprotect("pw")
            ws.Activate()
            other.Delete()

    def test_passwords_and_edit_range_titles_have_excels_lengths(self):
        # finder f26-18: Excel 16 (measured 2026-12-12): 256 characters refused, 255 taken; an empty title refused
        ws = self.ws
        with self.assertRaises(Exception):
            ws.Protect(Password="a" * 256)
        self.assertFalse(ws.ProtectContents)
        ranges = ws.Protection.AllowEditRanges
        for kw in ({"Title": "t" * 256}, {"Title": ""}, {"Title": "r1", "Password": "p" * 256}):
            with self.assertRaises(Exception):
                ranges.Add(Range=ws.Range("A1"), **kw)
        ranges.Add(Title="t" * 255, Range=ws.Range("A4"), Password="p" * 255)
        self.assertEqual(ranges.Count, 1)
        ranges(1).Delete()

    def test_code_shows_hides_and_orders_a_locked_shape_on_a_protected_sheet(self):
        # finders f26-19, f26-20: Excel 16 (measured 2026-12-12): Visible, OnAction and ZOrder go through on a locked
        # shape; the text of an unlocked shape stays (Lock text)
        ws = self.ws
        ws.Shapes.AddShape(1, 10, 120, 80, 40).Name = "live"
        ws.Shapes.AddShape(1, 10, 200, 80, 40).Name = "box"
        ws.Shapes("box").Locked = False
        ws.Shapes("box").TextFrame2.TextRange.Text = "old"
        ws.Protect(Password="pw")
        try:
            ws.Shapes("live").Visible = False
            self.assertFalse(ws.Shapes("live").Visible)
            ws.Shapes("live").OnAction = "zz"
            self.assertEqual(ws.Shapes("live").OnAction, "zz")
            ws.Shapes("live").ZOrder(1)
            with self.assertRaises(Exception):
                ws.Shapes("live").Left = 300
            with self.assertRaises(Exception):
                ws.Shapes("box").TextFrame2.TextRange.Text = "new"
            self.assertEqual(ws.Shapes("box").TextFrame2.TextRange.Text, "old")
        finally:
            ws.Unprotect("pw")
            ws.Shapes("live").Delete()
            ws.Shapes("box").Delete()

    def test_moving_two_sheets_keeps_a_3d_reference_between_them(self):
        # finder f32-5: Excel 16 (measured 2026-12-12): =SUM(Feb:Mar!B2) stays after both move past Apr
        from yc import excel

        ws = self.ws
        made = []
        try:
            for name in ("Feb", "Mar", "Apr"):
                sh = excel.Worksheets.Add(After=excel.Worksheets(excel.Worksheets.Count))
                sh.Name = name
                made.append(sh)
            made[0].Range("B2").Value = 1
            made[1].Range("B2").Value = 2
            ws.Range("A1").Formula = "=SUM(Feb:Mar!B2)"
            excel.Sheets(["Feb", "Mar"]).Move(After=excel.Worksheets("Apr"))
            self.assertEqual(ws.Range("A1").Formula, "=SUM(Feb:Mar!B2)")
            self.assertEqual(ws.Range("A1").Value, 3)
        finally:
            ws.Activate()
            for sh in made:
                sh.Delete()

    def test_shape_characters_part(self):
        # finder f31-1: Excel 16 (measured 2026-12-12): Characters(Start, Length) reads and writes that part only
        ws = self.ws
        box = ws.Shapes.AddTextbox(1, 10, 10, 200, 40)
        try:
            box.TextFrame2.TextRange.Text = "Buy 2330 at 1050 x2"
            tr = box.TextFrame2.TextRange
            self.assertEqual(tr.Characters(13, 4).Text, "1050")
            tr.Characters(13, 4).Text = "1060"
            self.assertEqual(box.TextFrame2.TextRange.Text, "Buy 2330 at 1060 x2")
            self.assertEqual(box.TextFrame.Characters(5, 4).Text, "2330")
        finally:
            box.Delete()

    def test_delete_on_an_empty_cell_beside_the_data_leaves_no_undo_step(self):
        # finder f30-1: Excel 16 (measured by keys 2026-12-12): Ctrl+Z after it takes back the typing before
        ws = self.ws
        ws.Range("A1").Select()
        self.keys("t:5|k:Enter")
        ws.Range("D5").Select()
        self.keys("k:Delete|w:2|k:c-Z")
        self.assertIsNone(ws.Range("A1").Value)

    def test_a_number_typed_under_percents_is_a_percentage(self):
        # finder f30-4: Excel 16 (measured by keys 2026-12-12): 7 under a column of 0% cells is 7%
        ws = self.ws
        ws.Range("B1:B4").Value = [[0.1], [0.2], [0.3], [0.4]]
        ws.Range("B1:B4").NumberFormat = "0%"
        ws.Range("B5").Select()
        self.keys("t:7|k:Enter")
        self.assertEqual(ws.Range("B5").NumberFormat, "0%")
        self.assertAlmostEqual(ws.Range("B5").Value, 0.07)

    def test_a_ten_digit_number_widens_its_column(self):
        # finder f30-6: Excel 16 (measured by keys 2026-12-12): the column widens and the cell shows 1234567890
        ws = self.ws
        ws.Range("C1").Select()
        self.keys("t:1234567890|k:Enter")
        self.assertEqual(ws.Range("C1").Text, "1234567890")
        self.assertGreater(ws.Columns("C").ColumnWidth, 9)
        ws.Range("E1").Select()
        self.keys("t:12345678|k:Enter")  # (8 digits fit the standard width)
        self.assertLess(ws.Columns("E").ColumnWidth, 9)

    def test_f4_repeats_insert_sheet(self):
        # finder f30-9: Excel 16 (measured by keys 2026-12-12): Shift+F11, then F4 inserts another sheet
        from yc import excel

        before = {w.Name for w in excel.Worksheets}
        self.keys("k:s-F11|w:4|k:F4|w:4")
        made = [w.Name for w in excel.Worksheets if w.Name not in before]
        try:
            self.assertEqual(len(made), 2)
        finally:
            for name in made:
                excel.Worksheets(name).Delete()
            self.ws.Activate()

    def test_the_filter_key_over_empty_cells_by_a_hidden_row_does_nothing(self):
        # finder f30-5: Excel 16 (measured by keys 2026-12-12): no AutoFilter
        ws = self.ws
        ws.Rows(3).Hidden = True
        try:
            ws.Range("B2:C4").Select()
            self.keys("k:c-s-L|w:3|k:Escape|w:2")
            self.assertFalse(ws.AutoFilterMode)
        finally:
            ws.Rows(3).Hidden = False

    def test_shapes_are_numbered_per_sheet(self):
        # finder f31-4: Excel 16 (measured 2026-12-12): a sheet's first rectangle is Rectangle 1 whatever other sheets hold
        from yc import excel

        ws = self.ws
        other = excel.Worksheets.Add(After=ws)
        try:
            ws.Shapes.AddShape(1, 10, 10, 50, 20)
            first = other.Shapes.AddShape(1, 10, 10, 50, 20)
            self.assertEqual(first.Name, "Rectangle 1")
            self.assertEqual(other.Shapes.AddShape(1, 10, 40, 50, 20).Name, "Rectangle 2")
        finally:
            ws.Activate()
            other.Delete()

    def test_a_shown_note_in_a_hidden_row_is_not_on_screen(self):
        # finder f31-2: Excel 16 (measured 2026-12-12): Shape.Visible reads 0 while its row is hidden
        ws = self.ws
        ws.Range("B3").AddComment("check")
        ws.Range("B3").Comment.Visible = True
        ws.Rows(3).Hidden = True
        try:
            self.assertEqual(ws.Range("B3").Comment.Shape.Visible, 0)
        finally:
            ws.Rows(3).Hidden = False
        self.assertEqual(ws.Range("B3").Comment.Shape.Visible, -1)

    def test_the_value_axis_takes_the_error_bars_in(self):
        # finder f29-14: Excel 16 (measured 2026-12-12): +-2 bars over 96..106 make the axis 90..110
        from yc.excel import xlErrorBarIncludeBoth, xlErrorBarTypeFixedValue, xlValue, xlY

        ws = self.ws
        ws.Range("A1:B4").Value = [["d", "px"], ["a", 96], ["b", 101], ["c", 106]]
        ws.Range("A1:B4").Select()
        ch = ws.Shapes.AddChart2(227, 4).Chart
        ch.SeriesCollection(1).ErrorBar(Direction=xlY, Include=xlErrorBarIncludeBoth, Type=xlErrorBarTypeFixedValue, Amount=2)
        self.assertGreaterEqual(ch.Axes(xlValue).MaximumScale, 108)
        self.assertLessEqual(ch.Axes(xlValue).MinimumScale, 94)

    def test_a_formula_typed_into_a_ref_error_column_stays_in_its_cell(self):
        # finder f30-11: Excel 16 (measured by keys 2026-12-12): only the typed cell changes
        from yc.excel import xlSrcRange, xlYes

        ws = self.ws
        ws.Range("A1:C4").Value = [["q", "p", "v"], [1, 10, None], [2, 20, None], [3, 30, None]]
        ws.Range("C2:C4").Formula = "=A2*B2"
        lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:C4"), None, xlYes)
        lo.ListColumns(2).Delete()
        self.assertIn("#REF!", ws.Range("B3").Formula)
        ws.Range("B2").Select()
        self.keys("t:=A2*5|k:Enter")
        self.assertEqual(ws.Range("B2").Formula, "=A2*5")
        self.assertIn("#REF!", ws.Range("B3").Formula)

    def test_ctrl_enter_over_a_table_column_is_one_undo_step(self):
        # finder f30-7: Excel 16 (measured by keys 2026-12-12): one Ctrl+Z takes the Ctrl+Enter back
        from yc.excel import xlSrcRange, xlYes

        ws = self.ws
        ws.Range("A1:C4").Value = [["q", "p", "v"], [1, 10, None], [2, 20, None], [3, 30, None]]
        ws.Range("C2:C4").Formula = "=A2*B2"
        ws.ListObjects.Add(xlSrcRange, ws.Range("A1:C4"), None, xlYes)
        ws.Range("C2:C4").Select()
        self.keys("t:=A2*3|k:c-Enter|w:4|k:c-Z|w:4")
        self.assertEqual(ws.Range("C3").Formula, "=A3*B3")

    def test_undo_of_a_command_run_from_python_keeps_the_selection(self):
        # finder f30-2: Excel 16 (measured 2026-12-12 through ExecuteMso): Undo of the sort leaves A2 active
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:A4").Value = [["n"], [3], [1], [2]]
        ws.Range("A2").Select()
        self.assertTrue(ui.command("SortAscending"))
        ui.state()
        self.keys("k:c-Z|w:3")
        self.assertEqual(ws.Range("A2").Value, 3)
        self.assertEqual(excel.ActiveCell.Address(False, False), "A2")

    def test_a_shape_stops_at_the_sheets_corner(self):
        # finder f31-9: Excel 16 (measured 2026-12-12): Left = -50 and a text box at -20 stop at 0
        ws = self.ws
        box = ws.Shapes.AddTextbox(1, -20, 10, 80, 20)
        try:
            self.assertEqual(box.Left, 0)
            box.Top = -50
            self.assertEqual(box.Top, 0)
            box.IncrementLeft(-30)
            self.assertEqual(box.Left, 0)
        finally:
            box.Delete()

    def test_text_frame2_vertical_anchor_reads_mso_values(self):
        # finder f31-11: Excel 16 (measured 2026-12-12): msoAnchorMiddle 3, msoAnchorBottom 4
        ws = self.ws
        box = ws.Shapes.AddTextbox(1, 10, 10, 80, 20)
        try:
            box.TextFrame2.VerticalAnchor = 3
            self.assertEqual(box.TextFrame2.VerticalAnchor, 3)
            box.TextFrame2.VerticalAnchor = 4
            self.assertEqual(box.TextFrame2.VerticalAnchor, 4)
        finally:
            box.Delete()

    def test_find_in_notes(self):
        # finder f31-8: Excel 16 (measured 2026-12-12): LookIn:=xlNotes finds the note's text
        ws = self.ws
        ws.Range("A1:B3").Value = "x"
        ws.Range("B2").AddComment("stop at 1050")
        found = ws.Range("A1:B3").Find("1050", LookIn=-4144)
        self.assertIsNotNone(found)
        self.assertEqual(found.Address(False, False), "B2")
        self.assertIsNone(ws.Range("A1:B3").Find("nothing", LookIn=-4144))
        ws.Range("A1:B3").Find("x", LookIn=-4163)  # (back to values for the tests after)

    def test_duplicate_leaves_the_selection(self):
        # finder f31-5: Excel 16 (measured 2026-12-12): the cells stay selected, so Selection.Value works after it
        from yc import excel

        ws = self.ws
        oval = ws.Shapes.AddShape(9, 10, 10, 40, 40)
        try:
            ws.Range("C3").Select()
            copy = oval.Duplicate()
            excel.Selection.Value = 5
            self.assertEqual(ws.Range("C3").Value, 5)
            copy.Delete()
        finally:
            oval.Delete()

    def test_zorder_steps_one_place_at_a_time(self):
        # finder f31-10: Excel 16 (measured 2026-12-12)
        ws = self.ws
        shapes = [ws.Shapes.AddShape(1, 10 + 20 * i, 10, 40, 40) for i in range(3)]
        try:
            self.assertEqual([s.ZOrderPosition for s in shapes], [1, 2, 3])
            shapes[1].ZOrder(3)  # msoSendBackward
            self.assertEqual([s.ZOrderPosition for s in shapes], [2, 1, 3])
            shapes[1].ZOrder(2)  # msoBringForward
            self.assertEqual([s.ZOrderPosition for s in shapes], [1, 2, 3])
        finally:
            for s in shapes:
                s.Delete()

    def test_a_link_with_an_anchor_splits_it_off(self):
        # finder f31-7: Excel 16 (measured 2026-12-12): Address page.html, SubAddress q3, the cell "page.html - q3"
        ws = self.ws
        link = ws.Hyperlinks.Add(Anchor=ws.Range("B2"), Address="page.html#q3")
        self.assertEqual(link.Address, "page.html")
        self.assertEqual(link.SubAddress, "q3")
        self.assertEqual(ws.Range("B2").Value, "page.html - q3")

    def test_sort_beside_a_filter_keeps_rows_together(self):
        # finder f33-3: Excel 16 (measured 2026-12-12 through ExecuteMso): the cell's region A1:E5 is sorted, D and E with
        # their rows
        from yc import ui

        ws = self.ws
        ws.Range("A1:E5").Value = [["Sym", "Side", "Qty", "Px", "PnL"], ["a", "Buy", 1, 1.1, 10], ["b", "Buy", 3, 3.3, 30],
                                   ["c", "Sell", 2, 2.2, 20], ["d", "Buy", 4, 4.4, 40]]
        ws.Range("A1:C5").AutoFilter()
        ws.Range("C3").Select()
        self.assertTrue(ui.command("SortDescending"))
        ui.state()
        self.assertEqual([ws.Range(f"A{r}").Value for r in range(2, 6)], ["d", "b", "c", "a"])
        self.assertEqual([ws.Range(f"D{r}").Value for r in range(2, 6)], [4.4, 3.3, 2.2, 1.1])

    def test_sorting_from_the_filter_menu_doesnt_filter_again(self):
        # finder f33-9: Excel 16 (measured 2026-12-12): a row just changed to fail the criteria stays shown
        ws = self.ws
        ws.Range("A1:B5").Value = [["Sym", "Side"], ["a", "Buy"], ["b", "Sell"], ["c", "Buy"], ["d", "Buy"]]
        ws.Range("A1:B5").AutoFilter(2, "Buy")
        self.assertTrue(ws.Rows(3).Hidden)
        ws.Range("B4").Value = "Sell"
        ws.Range("A1").Select()
        self.keys("m:2,2|k:a-DownArrow|w:4|k:O|w:4")
        shown = [ws.Range(f"A{r}").Value for r in range(2, 6) if not ws.Rows(r).Hidden]
        self.assertEqual(len(shown), 3)
        self.assertEqual(shown, ["d", "c", "a"])

    def test_the_filter_key_on_a_filtered_table_shows_its_rows(self):
        # finder f33-5: Excel 16 (measured 2026-12-12): Ctrl+Shift+L shows every row; again, the buttons come back
        from yc.excel import xlSrcRange, xlYes

        ws = self.ws
        ws.Range("A1:B4").Value = [["Sym", "Side"], ["a", "Buy"], ["b", "Sell"], ["c", "Buy"]]
        lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B4"), None, xlYes)
        lo.Range.AutoFilter(2, "Buy")
        self.assertTrue(ws.Rows(3).Hidden)
        ws.Range("A2").Select()
        self.keys("k:c-s-L|w:4")
        self.assertFalse(ws.Rows(3).Hidden)
        self.keys("k:c-s-L|w:4")
        self.assertTrue(lo.ShowAutoFilterDropDown)

    def test_clear_filter_in_a_table_clears_the_tables_own(self):
        # finder f33-6: Excel 16 (measured 2026-12-12): Clear from a cell of the table clears its filter, not the list's
        from yc import ui
        from yc.excel import xlSrcRange, xlYes

        ws = self.ws
        ws.Range("A1:B4").Value = [["k", "v"], ["a", 1], ["b", 2], ["c", 3]]
        ws.Range("A1:B4").AutoFilter(2, ">1")
        ws.Range("D6:E9").Value = [["k", "v"], ["a", 1], ["b", 2], ["c", 3]]
        lo = ws.ListObjects.Add(xlSrcRange, ws.Range("D6:E9"), None, xlYes)
        lo.Range.AutoFilter(2, ">2")
        self.assertTrue(ws.Rows(2).Hidden)
        self.assertTrue(ws.Rows(8).Hidden)
        ws.Range("D7").Select()
        self.assertTrue(ui.command("ClearFilter"))
        ui.state()
        self.assertFalse(ws.Rows(8).Hidden)
        self.assertTrue(ws.Rows(2).Hidden)

    def test_unhide_rows_leaves_a_filtered_list_as_it_is(self):
        # finder f33-8: Excel 16 (measured 2026-12-12 through ExecuteMso): a row hidden by hand stays hidden while the filter is on
        from yc import ui

        ws = self.ws
        ws.Range("A1:B5").Value = [["k", "v"], ["a", 1], ["b", 2], ["c", 3], ["d", 4]]
        ws.Range("A1:B5").AutoFilter(2, ">1")
        ws.Rows(4).Hidden = True
        ws.Rows("1:5").Select()
        self.assertTrue(ui.command("UnhideRows"))
        ui.state()
        self.assertTrue(ws.Rows(4).Hidden)
        self.assertTrue(ws.Rows(2).Hidden)

    def test_a_top_10_count_is_a_whole_number_in_range(self):
        # finder f33-10: Excel 16 (measured 2026-12-12): "2.5" is 2; 0 and 501 are refused
        from yc.excel import xlTop10Items

        ws = self.ws
        ws.Range("A1:A7").Value = [["v"], [5], [3], [9], [1], [7], [4]]
        ws.Range("A1:A7").AutoFilter(1, "2.5", xlTop10Items)
        shown = [ws.Range(f"A{r}").Value for r in range(2, 8) if not ws.Rows(r).Hidden]
        self.assertEqual(sorted(shown), [7, 9])
        for bad in ("0", "501"):
            with self.assertRaises(Exception):
                ws.Range("A1:A7").AutoFilter(1, bad, xlTop10Items)

    def test_a_rules_cells_keep_reading_their_own_row_when_part_changes(self):
        # finders f34-1, f34-11, f34-12: Excel 16 (measured 2026-12-12): D6 of =E1>0 over D1:D6 reads E6 whatever happens
        # to D1:D3 or D4:D6; C1 of =B1 over A1:A2,C1:C2 reads D1
        from yc.excel import xlValidateCustom

        ws = self.ws
        ws.Range("E1:E6").Value = [[1], [1], [1], [1], [1], [-1]]
        ws.Range("D1:D6").Value = 5
        ws.Range("D1:D6").Validation.Add(Type=xlValidateCustom, Formula1="=E1>0")
        ws.Range("D4:D6").Validation.ErrorMessage = "no"
        self.assertFalse(ws.Range("D6").Validation.Value)
        self.assertTrue(ws.Range("D5").Validation.Value)
        ws.Range("H1:H3").Copy(Destination=ws.Range("D1:D3"))
        self.assertFalse(ws.Range("D6").Validation.Value)
        ws.Range("A1:C2").Value = 1
        ws.Range("D1").Value = -1
        ws.Range("A1:A2,C1:C2").Validation.Add(Type=xlValidateCustom, Formula1="=B1>0")
        self.assertFalse(ws.Range("C1").Validation.Value)
        self.assertTrue(ws.Range("A1").Validation.Value)

    def test_number_groups_take_a_value_at_their_end_in_the_last(self):
        # finder f35-1: Excel 16 (measured 2026-12-12): Group(0, 200, 100) puts 200 in 100-200
        from yc.excel import ActiveWorkbook, xlDatabase, xlRowField, xlSum

        ws = self.ws
        ws.Range("A1:B4").Value = [["n", "q"], [50, 1], [150, 2], [200, 3]]
        pc = ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData=ws.Range("A1:B4"))
        pt = pc.CreatePivotTable(TableDestination=ws.Range("D1"), TableName="ptGroupEnd")
        pt.PivotFields("n").Orientation = xlRowField
        pt.AddDataField(pt.PivotFields("q"), "S", xlSum)
        pt.PivotFields("n").DataRange.Cells(1).Group(0, 200, 100)
        names = [i.Name for i in pt.PivotFields("n").PivotItems()]
        self.assertIn("100-200", names)
        self.assertNotIn("200-299", names)

    def test_difference_from_a_blank_previous_is_the_value(self):
        # finder f35-10: Excel 16 (measured 2026-12-12): a new position's first month shows its value, not a blank
        from yc.excel import ActiveWorkbook, xlColumnField, xlDatabase, xlDifferenceFrom, xlRowField, xlSum

        ws = self.ws
        ws.Range("A1:C4").Value = [["Sym", "Month", "Qty"], ["A", 1, 5], ["A", 2, 7], ["B", 2, 3]]
        pc = ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData=ws.Range("A1:C4"))
        pt = pc.CreatePivotTable(TableDestination=ws.Range("F1"), TableName="ptDiff")
        pt.PivotFields("Sym").Orientation = xlRowField
        pt.PivotFields("Month").Orientation = xlColumnField
        df = pt.AddDataField(pt.PivotFields("Qty"), "S", xlSum)
        df.Calculation = xlDifferenceFrom
        df.BaseField = "Month"
        df.BaseItem = "(previous)"
        self.assertEqual(pt.GetPivotData("S", "Sym", "B", "Month", 2), 3)
        self.assertEqual(pt.GetPivotData("S", "Sym", "A", "Month", 2), 2)

    def test_objects_move_and_size_with_inserted_and_deleted_lines(self):
        # finder f11-1 (Excel 16, measured 2026-12-12): rows or columns inserted above / left of a chart move it, across
        # a shape that moves and sizes with cells grow it; a free floating shape stays; deleting them puts it back
        ws = self.ws
        ch = ws.ChartObjects.Add(100, 100, 200, 100)
        ws.Shapes.AddShape(1, 10, 10, 40, 60).Name = "tall"
        ws.Shapes.AddShape(1, 70, 100, 40, 40).Name = "free"
        ws.Shapes("free").Placement = 3
        h = ws.Rows(2).Height
        ws.Rows(2).Insert()
        self.assertAlmostEqual(ch.Top, 100 + h, places=1)
        self.assertAlmostEqual(ws.Shapes("tall").Top, 10, places=1)
        self.assertAlmostEqual(ws.Shapes("tall").Height, 60 + h, places=1)
        self.assertAlmostEqual(ws.Shapes("free").Top, 100, places=1)
        ws.Rows(2).Delete()
        self.assertAlmostEqual(ch.Top, 100, places=1)
        self.assertAlmostEqual(ws.Shapes("tall").Height, 60, places=1)
        w = ws.Columns(1).Width
        ws.Columns(1).Insert()
        self.assertAlmostEqual(ch.Left, 100 + w, places=1)
        self.assertAlmostEqual(ws.Shapes("free").Left, 70, places=1)
        ws.Columns(1).Delete()
        self.assertAlmostEqual(ch.Left, 100, places=1)

    def test_hide_detail_in_a_row_and_a_column_group_does_both(self):
        # finder f36-2 (Excel 16, measured 2026-12-12): the active cell in a row group and a column group: both collapse
        from yc import ui

        ws = self.ws
        ws.Range("A1:F6").Value = 1
        ws.Rows("3:4").Group()
        ws.Columns("C:D").Group()
        ws.Range("C3").Select()
        self.assertTrue(ui.command("HideDetail"))
        ui.state()
        self.assertTrue(ws.Rows(3).Hidden)
        self.assertTrue(ws.Columns(3).Hidden)
        ws.Range("E5").Select()
        self.assertTrue(ui.command("ShowDetail"))
        ui.state()
        self.assertFalse(ws.Rows(3).Hidden)
        self.assertFalse(ws.Columns(3).Hidden)

    def test_a_group_hidden_by_hand_reads_and_expands_as_collapsed(self):
        # finder f36-3 (Excel 16, measured 2026-12-12): rows hidden by hand, then grouped: ShowDetail reads False and True expands
        ws = self.ws
        ws.Range("A1:A6").Value = 1
        ws.Rows("3:4").Hidden = True
        ws.Rows("3:4").Group()
        self.assertFalse(ws.Range("A5").ShowDetail)
        ws.Range("A5").ShowDetail = True
        self.assertFalse(ws.Rows(3).Hidden)
        self.assertTrue(ws.Range("A5").ShowDetail)

    def test_show_values_as_sets_the_fields_format(self):
        # finder f35-8 (Excel 16, measured 2026-12-12): a percentage shows as 0.00%, Normal again as General
        from yc.excel import ActiveWorkbook, xlDatabase, xlNormal, xlPercentOfTotal, xlRowField, xlSum

        ws = self.ws
        ws.Range("A1:B3").Value = [["Sym", "PnL"], ["A", 35], ["B", 65]]
        pc = ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData=ws.Range("A1:B3"))
        pt = pc.CreatePivotTable(TableDestination=ws.Range("D1"), TableName="ptFmt")
        pt.PivotFields("Sym").Orientation = xlRowField
        df = pt.AddDataField(pt.PivotFields("PnL"), "S", xlSum)
        df.Calculation = xlPercentOfTotal
        self.assertEqual(df.NumberFormat, "0.00%")
        df.Calculation = xlNormal
        self.assertEqual(df.NumberFormat, "General")

    def test_undo_after_autosum_under_a_table_takes_back_the_totals_row_first(self):
        # finder f17-33 (Excel 16, measured by keys 2026-12-12): the first Ctrl+Z takes back the totals row, the SUBTOTAL stays
        ws = self.ws
        ws.Range("B2:C2").Value = [["Sym", "Qty"]]
        ws.Range("B3:C5").Value = [["a", 1], ["b", 2], ["c", 3]]
        lo = ws.ListObjects.Add(1, ws.Range("B2:C5"), None, 1)
        self.keys("m:2,2|g:C6|w:3|k:a-Equal|w:6|k:Enter|w:6")
        self.assertTrue(lo.ShowTotals)
        self.keys("k:c-Z|w:6")
        self.assertFalse(lo.ShowTotals)
        self.assertTrue(ws.Range("C6").HasFormula)
        self.assertEqual(ws.Range("C6").Value, 6)

    def test_chart_members_macros_use_to_color_lines_are_taken(self):
        # finders f29-5, f29-6 (Excel 16, measured 2026-12-12): the members recorded macros use to color a series, a point,
        # gridlines and a trendline, and ChartGroups.Count / Axes.Count, run without raising
        ws = self.ws
        ws.Range("A1:B4").Value = [["d", "Px"], [1, 10], [2, 12], [3, 11]]
        ch = ws.ChartObjects.Add(100, 10, 300, 200).Chart
        ch.SetSourceData(ws.Range("A1:B4"))
        ch.ChartType = 65  # xlLineMarkers
        s = ch.SeriesCollection(1)
        s.Interior.Color = 255
        s.Border.Color = 255
        p = s.Points(2)
        p.Interior.Color = 65280
        p.Border.Weight = 2
        p.MarkerStyle = 8
        p.MarkerSize = 9
        self.assertEqual(p.MarkerSize, 9)
        g = ch.Axes(2).MajorGridlines
        g.Format.Line.ForeColor.RGB = 0xCCCCCC
        g.Border.Weight = 0.5
        t = s.Trendlines.Add()
        t.Format.Line.ForeColor.RGB = 255
        t.Border.LineStyle = 1
        self.assertEqual(ch.ChartGroups.Count, 1)
        self.assertEqual(ch.Axes.Count, 2)
        g.Format.Line.Visible = False
        self.assertFalse(ch.Axes(2).HasMajorGridlines)

    def test_the_print_area_is_the_name_print_area(self):
        # finder f28-1 (Excel 16, measured 2026-12-12): Print_Area is the sheet's name for its print area
        from yc import excel

        ws = self.ws
        ws.PageSetup.PrintArea = "$A$1:$C$5"
        self.assertEqual(ws.Range("Print_Area").Address, "$A$1:$C$5")
        ws.Range("E1").Formula = "=ROWS(Print_Area)"
        self.assertEqual(ws.Range("E1").Value, 5)
        self.assertIn("Print_Area", [n.Name.split("!")[-1] for n in excel.ActiveWorkbook.Names])
        excel.ActiveWorkbook.Names("Print_Area").Delete()
        self.assertEqual(ws.PageSetup.PrintArea, "")
        excel.ActiveWorkbook.Names.Add(f"{ws.Name}!Print_Area", "=$B$2:$D$9")
        self.assertEqual(ws.PageSetup.PrintArea, "$B$2:$D$9")

    def test_writes_through_the_selection_reach_every_grouped_sheet(self):
        # finder f19-5 (Excel 16, measured 2026-12-12): Selection.Value with sheets grouped writes every grouped sheet
        from yc import excel

        ws = self.ws
        other = excel.Worksheets.Add(After=ws)
        try:
            ws.Activate()
            excel.Worksheets([ws.Name, other.Name]).Select()
            ws.Range("B2").Select()
            excel.Selection.Value = 5
            self.assertEqual(ws.Range("B2").Value, 5)
            self.assertEqual(other.Range("B2").Value, 5)
        finally:
            ws.Select()
            excel.Application.DisplayAlerts = False
            other.Delete()

    def test_windows_counts_the_workbooks_windows(self):
        # finder f10-12 (Excel 16, measured 2026-12-10): Windows.Count is the windows; New Window adds one, and closing it
        # leaves the workbook open
        from yc import excel, ui

        n = excel.Windows.Count
        self.assertEqual(n, 1)
        excel.ActiveWindow.NewWindow()
        ui.state()
        ui.state()
        self.assertEqual(excel.Windows.Count, 2)
        excel.ActiveWindow.Close()
        self.assertEqual(excel.Windows.Count, 1)
        self.assertTrue(excel.ActiveWorkbook.Name)

    def test_series_values_leave_out_hidden_rows(self):
        # finder f11-4 (Excel 16, measured 2026-12-12): Values and Points.Count are the points plotted
        ws = self.ws
        ws.Range("A1:B5").Value = [["d", "Px"], ["a", 10], ["b", 12], ["c", 11], ["e", 13]]
        ch = ws.ChartObjects.Add(100, 10, 300, 200).Chart
        ch.SetSourceData(ws.Range("A1:B5"))
        ws.Rows(3).Hidden = True
        s = ch.SeriesCollection(1)
        self.assertEqual(tuple(s.Values), (10, 11, 13))
        self.assertEqual(s.Points().Count, 3)
        ws.Rows(3).Hidden = False
        self.assertEqual(s.Points().Count, 4)

    def test_a_hidden_columns_series_leaves_the_legend(self):
        # finder f29-13 (Excel 16, measured 2026-12-12): a hidden column's series has no legend entry
        ws = self.ws
        ws.Range("A1:C4").Value = [["d", "Px", "Vol"], ["a", 10, 100], ["b", 12, 90], ["c", 11, 95]]
        ch = ws.ChartObjects.Add(100, 10, 300, 200).Chart
        ch.SetSourceData(ws.Range("A1:C4"))
        n = ch.Legend.LegendEntries().Count
        ws.Columns("C").Hidden = True
        self.assertEqual(ch.Legend.LegendEntries().Count, n - 1)
        ws.Columns("C").Hidden = False

    def test_a_pdf_of_an_empty_sheet_is_written(self):
        # finder f28-13 (Excel 16, measured 2026-12-12): ExportAsFixedFormat of an empty sheet writes the file, no error
        import os
        import tempfile

        path = os.path.join(tempfile.mkdtemp(), "empty.pdf")
        self.ws.ExportAsFixedFormat(0, path)
        self.assertTrue(os.path.exists(path))
        self.ws.Range("A1").Value = 1
        path2 = os.path.join(os.path.dirname(path), "past.pdf")
        self.ws.ExportAsFixedFormat(0, path2, From=5)
        self.assertTrue(os.path.exists(path2))

    def test_a_pdf_open_in_another_program_is_an_error(self):
        # the PDF driver waited without end for a file someone reads, and every later print waited behind it
        import os
        import tempfile

        from yc import excel

        self.ws.Range("A1").Value = 1
        path = os.path.join(tempfile.mkdtemp(), "held.pdf")
        for export in (lambda: self.ws.ExportAsFixedFormat(0, path),
                       lambda: self.ws.PrintOut(ActivePrinter="Microsoft Print to PDF", PrintToFile=True, PrToFileName=path)):
            with open(path, "wb") as f:
                f.write(b"held")
                f.flush()
                with self.assertRaises(excel.ApplicationDefinedError) as e:
                    export()
                self.assertIn("open in another program", str(e.exception))
            with open(path, "rb") as f:
                self.assertEqual(f.read(), b"held")
            export()  # closed: written over
            with open(path, "rb") as f:
                self.assertTrue(f.read(4) == b"%PDF")

    def test_the_window_goes_on_while_a_pdf_is_written(self):
        # the PDF driver sleeps in EndDoc until Windows has written the file: 2 to 6 s, on the UI thread before
        import os
        import tempfile
        import time

        from yc import ui

        self.ws.Range("A1:C20").Value = [["x", i, i * 1.5] for i in range(20)]
        folder = tempfile.mkdtemp()
        by_script, by_hand = os.path.join(folder, "a.pdf"), os.path.join(folder, "b.pdf")

        def longest_frame(work):
            first = self.conn.request("perf.stats", {})["frames"]
            work()
            now = self.conn.request("perf.stats", {})["frames"]
            return self.conn.request("perf.stats", {"last": max(1, now - first)})["frame_cpu_max_ms"]

        def written(path):  # (the driver makes the file, and Windows may put another in its place while it is asked)
            try:
                return os.path.getsize(path) > 500
            except OSError:
                return False

        def export():
            ui.answer_file_dialogs(by_hand)
            ui.command("ExportPdf")
            end = time.time() + 30
            while time.time() < end and not written(by_hand):
                time.sleep(0.05)

        for path, work in ((by_script, lambda: self.ws.ExportAsFixedFormat(0, by_script)), (by_hand, export)):
            longest = longest_frame(work)
            with open(path, "rb") as f:
                self.assertEqual(f.read(4), b"%PDF")
            self.assertLess(longest, 1500, path)

    def test_evaluate_of_a_reference_formula_is_a_range(self):
        # finder f18-4 (Excel 16, measured 2026-12-12): Evaluate("OFFSET(...)") is the Range it points at
        from yc import excel

        ws = self.ws
        ws.Range("B2:B6").Value = [[1], [2], [3], [4], [5]]
        ws.Activate()
        r = excel.Evaluate("OFFSET(B2,1,0,3,1)")
        self.assertEqual(r.Address, "$B$3:$B$5")
        self.assertEqual(excel.Evaluate("SUM(B2:B6)"), 15)

    def test_percent_of_parent_total_leaves_empty_cells_blank(self):
        # finder f18-17 (Excel 16, measured 2026-12-12): % of Parent Row Total of an empty cell is blank, not #N/A
        from yc.excel import ActiveWorkbook, xlColumnField, xlDatabase, xlPercentOfParentRow, xlRowField, xlSum

        ws = self.ws
        ws.Range("A1:C4").Value = [["Sym", "Month", "Qty"], ["A", 1, 5], ["A", 2, 7], ["B", 2, 3]]
        pc = ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData=ws.Range("A1:C4"))
        pt = pc.CreatePivotTable(TableDestination=ws.Range("F1"), TableName="ptParent")
        pt.PivotFields("Sym").Orientation = xlRowField
        pt.PivotFields("Month").Orientation = xlColumnField
        df = pt.AddDataField(pt.PivotFields("Qty"), "S", xlSum)
        df.Calculation = xlPercentOfParentRow
        cells = [ws.Cells(r, c).Value for r in range(3, 5) for c in range(7, 9)]
        self.assertTrue(all(v is None or isinstance(v, (int, float)) for v in cells), cells)
        self.assertIn(None, cells)

    def test_an_axis_with_one_bound_fixed_works_out_the_other_with_it(self):
        # finders f29-3, f29-4 (Excel 16, measured 2026-12-12): Maximum 120 over 94..110 starts at 0; a log axis over
        # values of 10 and more starts at 1
        from yc import ui

        ws = self.ws
        ws.Range("A1:B5").Value = [["d", "Px"], [1, 94], [2, 100], [3, 110], [4, 105]]
        ch = ws.ChartObjects.Add(100, 10, 300, 200).Chart
        ch.SetSourceData(ws.Range("A1:B5"))
        ch.ChartType = 4  # xlLine
        ui.state()
        ax = ch.Axes(2)
        ax.MaximumScale = 120
        ui.state()
        self.assertEqual(ax.MinimumScale, 0)
        ax.MaximumScaleIsAuto = True
        ax.ScaleType = -4133  # xlScaleLogarithmic
        ui.state()
        self.assertEqual(ax.MinimumScale, 1)

    def test_a_rule_with_a_3d_reference_is_refused(self):
        # finder f32-6 (Excel 16, measured 2026-12-12): FormatConditions.Add and Validation.Add refuse =SUM(Jan:Feb!$B$2)>2
        from yc import excel
        from yc.excel import xlExpression, xlValidateCustom

        ws = self.ws
        a = excel.Worksheets.Add(After=ws)
        a.Name = "Jan3d"
        b = excel.Worksheets.Add(After=a)
        b.Name = "Feb3d"
        try:
            with self.assertRaises(Exception):
                ws.Range("A1:A3").FormatConditions.Add(xlExpression, Formula1="=SUM(Jan3d:Feb3d!$B$2)>2")
            with self.assertRaises(Exception):
                ws.Range("C1").Validation.Add(xlValidateCustom, Formula1="=SUM(Jan3d:Feb3d!$B$2)>2")
            ws.Range("A1:A3").FormatConditions.Add(xlExpression, Formula1="=SUM(Jan3d!$B$2)>2")
        finally:
            excel.Application.DisplayAlerts = False
            b.Delete()
            a.Delete()
            ws.Activate()

    def test_rows_to_repeat_takes_a_row_clicked_by_its_header(self):
        # finder f10-9 (Excel 16): Page Setup's Rows to repeat at top takes a row clicked by its header
        import yc

        ws = self.ws
        ws.Range("A1:B3").Value = 1
        a1 = yc.ui.cell_rect("A2")
        yc.ui.command("PrintTitles")
        yc.ui.state()
        try:
            box = [i for i in yc.ui.items("") if i["id"] == "##rb.print.rows"]
            self.assertTrue(box, "the Rows to repeat box")
            r = box[0]["rect"]
            x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
            self.keys(f"m:{x},{y}|w:2|c:{x},{y}|w:4")
            hx, hy = int(a1[0]) - 8, int((a1[1] + a1[3]) / 2)
            self.keys(f"m:{hx},{hy}|w:2|c:{hx},{hy}|w:6")
            box = [i for i in yc.ui.items("") if i["id"] == "##rb.print.rows"]
            self.assertTrue(box)
            self.keys("k:Enter|w:6")
        finally:
            self.keys("k:Escape|w:3|k:Escape|w:3")
        self.assertEqual(ws.PageSetup.PrintTitleRows, "$2:$2")

    def test_current_page_takes_a_date_item_by_its_name(self):
        # finder f35-2 (Excel 16, measured 2026-12-12): CurrentPage "2026-01-05" filters a date page field to that day
        from yc.excel import ActiveWorkbook, xlDatabase, xlPageField, xlRowField, xlSum

        ws = self.ws
        ws.Range("A1:C5").Value = [["Date", "Sym", "Qty"], [46027, "AAPL", 100], [46027, "MSFT", 300], [46058, "AAPL", 200], [46089, "TSMC", 400]]
        ws.Range("A2:A5").NumberFormat = "yyyy-mm-dd"
        pc = ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData=ws.Range("A1:C5"))
        pt = pc.CreatePivotTable(TableDestination=ws.Range("E3"), TableName="ptPage")
        pt.PivotFields("Sym").Orientation = xlRowField
        pt.PivotFields("Date").Orientation = xlPageField
        pt.AddDataField(pt.PivotFields("Qty"), "Q", xlSum)
        names = [str(i.Name) for i in pt.PivotFields("Date").PivotItems()]
        self.assertIn("2026-01-05", names)
        pt.PivotFields("Date").CurrentPage = "2026-01-05"
        self.assertEqual(pt.GetPivotData("Q"), 400)

    def test_validation_add_refuses_limits_excel_refuses(self):
        # finder f34-6 (Excel 16, measured 2026-12-12): a whole number limit with a fraction, a negative text length, a
        # time of a day or more raise
        from yc.excel import xlGreater, xlValidateTextLength, xlValidateTime, xlValidateWholeNumber

        ws = self.ws
        with self.assertRaises(Exception):
            ws.Range("A1").Validation.Add(Type=xlValidateWholeNumber, Operator=xlGreater, Formula1="1.5")
        with self.assertRaises(Exception):
            ws.Range("A2").Validation.Add(Type=xlValidateTextLength, Operator=xlGreater, Formula1="-1")
        with self.assertRaises(Exception):
            ws.Range("A3").Validation.Add(Type=xlValidateTime, Operator=xlGreater, Formula1="1.5")
        ws.Range("A4").Validation.Add(Type=xlValidateWholeNumber, Operator=xlGreater, Formula1="2")
        self.assertEqual(ws.Range("A4").Validation.Type, xlValidateWholeNumber)

    def test_series_collection_add_makes_a_series_per_column(self):
        # finder f11-2 (Excel 16, measured 2026-12-12): Add(Source, xlColumns, SeriesLabels, CategoryLabels) makes a
        # series for each column, named by its header, over the first column's categories
        ws = self.ws
        ws.Range("A1:C4").Value = [["d", "Px", "Vol"], ["a", 10, 100], ["b", 12, 90], ["c", 11, 95]]
        ch = ws.ChartObjects.Add(100, 10, 300, 200).Chart
        ch.SeriesCollection().Add(ws.Range("A1:C4"), 2, True, True)
        self.assertEqual(ch.SeriesCollection().Count, 2)
        self.assertEqual(ch.SeriesCollection(1).Name, "Px")
        self.assertEqual(tuple(ch.SeriesCollection(2).Values), (100, 90, 95))
        self.assertEqual(tuple(ch.SeriesCollection(1).XValues), ("a", "b", "c"))

    def test_a_heatmap_writes_its_values_only_where_they_fit(self):
        # finder f14-14: a 20 x 20 grid of %.2f values in a small figure ran its numbers together; written only when the
        # widest fits a cell, as rects' labels
        import numpy as np
        from yc import plot, ui

        f = plot.figure("f14-14", size=(300, 240), key="f14-14")
        try:
            f[0].heatmap(np.random.rand(20, 20))
            ui.state()
            ui.state()
            items = [i for fig in plot.figures() if fig["key"] == "f14-14" for ax in fig["axes"] for i in ax["items"]]
            self.assertEqual([i.get("values_written") for i in items if i["kind"] == "heatmap"], [False])
        finally:
            f.close()

    def test_ctrl_enter_from_a_hidden_active_cell_of_a_filtered_table_writes_the_formula(self):
        # finder f17-30 (Excel 16, measured by keys 2026-12-12): B3:B6 get =C3*2 ... =C6*2, the hidden B2 is left
        ws = self.ws
        ws.Range("A1:D1").Value = [["k", "q", "p", "t"]]
        for r in range(2, 7):
            ws.Range(f"A{r}:C{r}").Value = [[f"s{r}", r * 5, r]]
        lo = ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
        lo.Range.AutoFilter(2, ">15")
        self.assertTrue(ws.Rows(2).Hidden)
        ws.Range("B2:B6").Select()
        ws.Range("B2").Activate()
        self.keys("t:=c2*2|k:c-Enter|w:8")
        self.assertEqual(ws.Range("B2").Value, 10)
        self.assertEqual(ws.Range("B4").Formula, "=C4*2")

    def test_a_higher_rules_no_color_covers_a_lower_rules_fill(self):
        # finder f18-31 (Excel 16, measured 2026-12-12): the top rule's No Color leaves A3 without a fill; a rule's bottom
        # border shows in DisplayFormat
        from yc.excel import xlCellValue, xlContinuous, xlEdgeBottom, xlGreater, xlNone

        ws = self.ws
        ws.Range("A1:A3").Value = [[1], [5], [9]]
        fc = ws.Range("A1:A3").FormatConditions
        fc.Add(Type=xlCellValue, Operator=xlGreater, Formula1="8")
        fc.Add(Type=xlCellValue, Operator=xlGreater, Formula1="4")
        fc(1).StopIfTrue = False
        fc(2).StopIfTrue = False
        fc(2).Interior.Color = 65280
        fc(1).Interior.Pattern = xlNone
        self.assertEqual(ws.Range("A3").DisplayFormat.Interior.Pattern, xlNone)
        self.assertEqual(ws.Range("A2").DisplayFormat.Interior.Color, 65280)
        fc.Delete()
        fc.Add(Type=xlCellValue, Operator=xlGreater, Formula1="4")
        fc(1).Borders(9).LineStyle = xlContinuous  # xlBottom
        self.assertEqual([ws.Range(f"A{i}").DisplayFormat.Borders(xlEdgeBottom).LineStyle for i in range(1, 4)], [xlNone, 1, 1])

    def test_the_top_10_dialogs_top_bottom_box_opens_with_a_click(self):
        # finders f33-1, f35-12: the Top / Bottom box of Top 10 AutoFilter didn't open when clicked (its id was the
        # ribbon's); Bottom 10 picked with the mouse hides the two largest of 12
        import yc

        ws = self.ws
        ws.Range("A1").Value = "n"
        ws.Range("A2:A13").Value = [[i] for i in range(1, 13)]
        ws.Range("A1:A13").AutoFilter()

        def click(item):
            r = item["rect"]
            x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
            self.keys(f"m:{x},{y}|w:2|c:{x},{y}|w:5")

        self.keys("g:A1|w:2|k:a-DownArrow|w:4|k:F|w:4|k:T|w:6")
        try:
            box = [i for i in yc.ui.items("") if i["id"] == "##top10_side"]
            self.assertTrue(box, "the Top / Bottom box")
            click(box[0])
            bottom = [i for i in yc.ui.items("") if i.get("label") == "Bottom"]
            self.assertTrue(bottom, "the box opened with its choices")
            click(bottom[0])
            self.keys("k:Enter|w:6")
        finally:
            self.keys("k:Escape|w:3|k:Escape|w:3")
        self.assertTrue(ws.Rows(13).Hidden)
        self.assertFalse(ws.Rows(2).Hidden)

    def test_circled_invalid_cells_keep_the_frames_light(self):
        # finder f34-10: with circles over cells under a list of 20,000 items every frame took 266 ms; the circles are
        # checked again twice a second, not every frame
        from yc.excel import xlValidateList

        ws = self.ws
        ws.Range("H1:H20000").Formula = '="S"&ROW()'
        ws.Range("B1:B2000").Validation.Add(xlValidateList, Formula1="=$H$1:$H$20000")
        ws.Range("B4:B1000").Value = "zz"
        ws.CircleInvalid()
        try:
            self.keys("w:10")
            self.conn.request("perf.stats", {"last": 1, "reset_latency": True})
            self.keys("w:30")
            frames = self.conn.request("perf.stats", {"last": 30})
            self.assertLess(frames["frame_cpu_p50_ms"], 40)
        finally:
            ws.ClearCircles()

    def test_a_click_that_ends_an_entry_shrinking_its_row_selects_one_cell(self):
        # finder f5-7 (Excel 16, measured 2026-12-10): A2 of two lines, 7 typed over it, a click on B3: B3 alone is selected
        import yc
        from yc import excel

        self.keys("g:A2|w:2|t:a|k:a-Enter|t:b|k:Enter|w:6|k:UpArrow|w:2|t:7|w:3")
        r = yc.ui.cell_rect("B3")
        x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
        try:
            self.keys(f"m:{x},{y}|w:2|p:{x},{y}|w:8|u|w:4")
            self.assertEqual(self.ws.Range("A2").Value, 7)
            self.assertEqual(excel.Selection.Address, "$B$3")
        finally:
            self.keys("A:H20|w:4")  # (a plain click after the held press: the next test's double-click counts from it)

    def test_tab_reaches_decimal_places_in_format_cells(self):
        # finder f10-1 (Excel 16): Tab from the Category list goes to Decimal places, so the keyboard sets the decimals
        import yc

        ws = self.ws
        ws.Range("B2").Value = 1.5

        def click(item):
            r = item["rect"]
            x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
            self.keys(f"m:{x},{y}|w:2|c:{x},{y}|w:5")

        self.keys("g:B2|w:2|k:c-1|w:8")
        try:
            click([i for i in yc.ui.items("") if i.get("label") == "Number"][0])
            click([i for i in yc.ui.items("") if i.get("label") == "Number"][-1])
            self.keys("k:Tab|w:4|k:c-A|t:3|w:3|k:Tab|w:3|k:Enter|w:8")
        finally:
            self.keys("k:Escape|w:4")
        self.assertEqual(ws.Range("B2").NumberFormat, "0.000")

    def test_format_cells_number_page_shows_its_description_without_scrolling(self):
        # finder f10-15: the Number page was taller than the dialog and hid its description under a scroll bar
        import yc

        def click(item):
            r = item["rect"]
            x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
            self.keys(f"m:{x},{y}|w:2|c:{x},{y}|w:5")

        self.keys("g:B2|w:2|k:c-1|w:8")
        try:
            tab = [i for i in yc.ui.items("") if i.get("label") == "Number"]
            if tab:
                click(tab[0])
            for cat in ("Currency", "Number", "Date"):
                found = [i for i in yc.ui.items("") if i.get("label") == cat]
                self.assertTrue(found, cat)
                click(found[-1])
                self.keys("w:6")
                self.assertEqual(yc.ui.state().get("clipped_windows", []), [], cat)
        finally:
            self.keys("k:Escape|w:4")

    def test_every_format_cells_page_fits_without_scrolling(self):
        # chaos seeds 5117 and 7828: the Border page's line styles and color ran past the page, which scrolled
        import yc

        self.keys("g:B2|w:2|k:c-1|w:8")
        try:
            for name in ("Number", "Alignment", "Font", "Border", "Fill", "Protection"):
                tab = [i for i in yc.ui.items("") if i.get("label") == name and i.get("window") == "Format Cells"]
                self.assertTrue(tab, name)
                r = tab[0]["rect"]
                x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
                self.keys(f"m:{x},{y}|w:2|c:{x},{y}|w:8")
                self.assertEqual(yc.ui.state().get("clipped_windows", []), [], name)
        finally:
            self.keys("k:Escape|w:4")

    def test_the_sort_dialogs_cell_color_shows_the_color_beside_its_order(self):
        # the Sort dialog's Cell Color level showed a red fill as blue (ARGB passed to the draw list as ABGR), and its On
        # Top box sat over the color box and lower than the row
        import tempfile
        import yc
        from tests.test_excel_parity import read_png

        ws = self.ws
        ws.Range("A1:B4").Value = [["Sym", "Qty"], ["A", 3], ["B", 1], ["C", 2]]
        ws.Range("B3").Interior.Color = 255  # red
        self.keys("g:A2|w:2|x:CustomSort|w:8")
        try:
            def at(i):
                hit = [x for x in yc.ui.items("") if x.get("id") == i and x.get("window", "").startswith("Sort")]
                self.assertTrue(hit, i)
                return hit[0]["rect"]

            def click(r):
                x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
                self.keys(f"m:{x},{y}|w:2|c:{x},{y}|w:6")

            def pick(label):
                hit = [x for x in yc.ui.items("") if x.get("label") == label]
                self.assertTrue(hit, label)
                click(hit[-1]["rect"])

            click(at("##col0"))
            pick("Qty")
            click(at("##on0"))
            pick("Cell Color")
            box, pos = at("##color0"), at("##pos0")
            self.assertLessEqual(box[2], pos[0], "On Top beside the color box, not over it")
            self.assertEqual(box[1], pos[1], "On Top on the row's line")
            png = os.path.join(tempfile.gettempdir(), "yc_sort_color.png")
            yc.ui.screenshot(png, max_width=4000)
            _, _, px = read_png(png)
            r, g, b = px(int(box[0]) + 12, int((box[1] + box[3]) / 2))
            self.assertTrue(r > 150 and b < 100, f"the closed box shows the red fill: {(r, g, b)}")
        finally:
            self.keys("k:Escape|w:4")

    def test_a_name_typed_in_the_name_box_over_whole_rows_refers_to_the_rows(self):
        # a name typed in the Name Box over rows 1:3 referred to $A$1:$XFD$3, where Excel writes $1:$3 (as it writes
        # whole columns $C:$C); the whole sheet is $1:$1048576, as Excel's address of every cell
        from yc import excel

        ws = self.ws
        box = [i for i in yc.ui.items("") if i.get("id") == "##namebox"][0]["rect"]
        x, y = int((box[0] + box[2]) / 2), int((box[1] + box[3]) / 2)
        names = excel.ActiveWorkbook.Names
        for sel, name, want in (("2:4", "RowsTwoToFour", "$2:$4"), ("C:D", "ColsCD", "$C:$D"), ("A1:XFD1048576", "EveryCell", "$1:$1048576"),
                                ("B2:C3", "Block", "$B$2:$C$3")):
            self.keys(f"g:{sel}|w:2|m:{x},{y}|w:2|c:{x},{y}|w:3|k:c-A|t:{name}|k:Enter|w:6")
            self.assertEqual(names(name).RefersTo, f"={ws.Name}!{want}", sel)
            names(name).Delete()

    def test_a_click_on_a_symbols_cell_picks_that_symbol(self):
        # Insert > Symbol: each character's click reached into the next cell (a Selectable reaches half the item spacing
        # past its sides, and the cells touch), so a double-click on L's left part inserted K
        import yc

        ws = self.ws
        self.keys("g:B2|w:2|x:InsertSymbol|w:8")
        try:
            cells = {i["label"]: i["rect"] for i in yc.ui.items("Symbol") if i.get("window") == "Symbol" and len(i.get("label", "")) == 1}
            self.assertIn("L", cells)
            k, l = cells["K"], cells["L"]
            self.assertLessEqual(k[2], l[0], "K's cell ends where L's begins")
            x, y = int(l[0]) + 3, int((l[1] + l[3]) / 2)
            self.keys(f"m:{x},{y}|w:3|D:{x},{y}|w:6")
            self.assertEqual(ws.Range("B2").Value, "L")
        finally:
            self.keys("k:Escape|w:4")

    def test_copied_cells_pasted_into_the_cell_editor_keep_their_tabs_and_no_final_line_break(self):
        # Ctrl+V while a cell is edited: ImGui's paste dropped the tabs (1, x came in as "1x") and kept the line break that
        # ends copied cells, so =A1+ followed by a copied value ended the formula on an empty line
        import yc

        ws = self.ws
        ws.Range("A1:B2").Value = [[1, "x"], [2, "y"]]
        ws.Range("A4").Value = 8
        self.keys("g:A4|w:2|k:c-C|w:3|g:D5|w:2|t:=1+|w:2|k:c-V|w:4")
        self.assertEqual(yc.ui.state()["edit"]["text"], "=1+8")
        self.keys("k:c-Z|w:3")
        self.assertEqual(yc.ui.state()["edit"]["text"], "=1+", "Ctrl+Z takes the paste back")
        self.keys("k:Escape|w:3|k:Escape|w:3|g:A1:B2|w:2|k:c-C|w:3|g:D6|w:2|k:F2|w:2|k:c-V|w:4")
        self.assertEqual(yc.ui.state()["edit"]["text"], "1\tx\n2\ty")
        self.keys("k:Enter|w:4|k:Escape|w:3")
        self.assertEqual(ws.Range("D6").Value, "1\tx\n2\ty")
        self.assertIsNone(ws.Range("D7").Value, "the cells weren't pasted onto the sheet")

    def test_a_line_break_ctrl_entered_wraps_every_cell_and_grows_their_rows(self):
        # x, Alt+Enter, y, Ctrl+Enter over B10:B11 left both cells unwrapped on rows of one line; Enter, Tab and the
        # arrows wrapped (Excel 16, measured by keys 2026-12-13: Ctrl+Enter wraps both cells and grows both rows)
        ws = self.ws
        self.keys("g:B10:B11|w:2|t:x|k:a-Enter|t:y|k:c-Enter|w:6")
        for a in ("B10", "B11"):
            self.assertEqual(ws.Range(a).Value, "x\ny")
            self.assertTrue(ws.Range(a).WrapText, a)
            self.assertGreater(ws.Range(a).RowHeight, 20, a)
        self.keys("k:c-Z|w:6")
        self.assertFalse(ws.Range("B10").WrapText)
        self.assertEqual(ws.Range("B11").RowHeight, 15)
        # grouped sheets: the other sheet's cells wrap and grow too (Excel 16, measured by keys, Enter and Ctrl+Enter)
        from yc import excel

        other = excel.Worksheets.Add(After=ws)
        try:
            ws.Activate()
            excel.ActiveWorkbook.Worksheets([ws.Name, other.Name]).Select()
            self.keys("w:4|g:B2|w:2|t:x|k:a-Enter|t:y|k:Enter|w:6|g:B5:B6|w:2|t:x|k:a-Enter|t:y|k:c-Enter|w:6")
            for a in ("B2", "B5", "B6"):
                self.assertTrue(other.Range(a).WrapText, a)
                self.assertGreater(other.Range(a).RowHeight, 20, a)
        finally:
            ws.Select()
            other.Delete()
            ws.Activate()

    def test_a_column_an_entry_widened_widens_again_and_on_every_grouped_sheet(self):
        # 2026/12/25 typed widened D, and the column then counted as sized by hand: 2026/12/25 13:45 below it showed
        # #### (Excel 16, measured by keys 2026-12-13: 9.73, then 15.27); grouped sheets kept their width (Excel widens
        # the column on each)
        from yc import excel

        ws = self.ws
        self.keys("g:D3|w:2|t:2026-12-25|k:Enter|w:6")
        first = ws.Columns("D").ColumnWidth
        self.assertGreater(first, 8.43)
        self.keys("g:D4|w:2|t:2026-12-25 13:45|k:Enter|w:6")
        self.assertGreater(ws.Columns("D").ColumnWidth, first)
        ws.Columns("E").ColumnWidth = 9  # sized by hand: keeps its width
        self.keys("g:E3|w:2|t:2026-12-25 13:45|k:Enter|w:6")
        self.assertEqual(ws.Columns("E").ColumnWidth, 9)
        other = excel.Worksheets.Add(After=ws)
        try:
            ws.Activate()
            excel.ActiveWorkbook.Worksheets([ws.Name, other.Name]).Select()
            self.keys("w:4|g:G3|w:2|t:1234567890|k:Enter|w:6")
            self.assertGreater(other.Columns("G").ColumnWidth, 8.43)
            self.assertEqual(other.Columns("G").ColumnWidth, ws.Columns("G").ColumnWidth)
        finally:
            ws.Select()
            other.Delete()
            ws.Activate()

    def test_typing_into_grouped_sheets_makes_no_link_extends_no_list_and_grows_no_table(self):
        # with sheets grouped, a web address typed became a link and a value under a bold list took its bold (on the
        # active sheet), and a value under a table grew it (on every sheet); Excel 16 does none of them on any grouped
        # sheet (measured by keys 2026-12-13), and the first two on a sheet alone
        from yc import excel

        ws = self.ws
        other = excel.Worksheets.Add(After=ws)
        try:
            for sh in (ws, other):
                sh.Range("A1:A4").Value = 1
                sh.Range("A1:A4").Font.Bold = True
                sh.Range("D1:E3").Value = [["k", "v"], ["x", 1], ["y", 2]]
                sh.ListObjects.Add(1, sh.Range("D1:E3"), XlListObjectHasHeaders=1)
            ws.Activate()
            excel.ActiveWorkbook.Worksheets([ws.Name, other.Name]).Select()
            self.keys("w:4|g:B3|w:2|t:www.example.com|k:Enter|w:6|g:A5|w:2|t:5|k:Enter|w:6|g:D4|w:2|t:z|k:Enter|w:6")
            for sh in (ws, other):
                self.assertEqual(sh.Range("B3").Value, "www.example.com")
                self.assertEqual(sh.Hyperlinks.Count, 0, sh.Name)
                self.assertFalse(sh.Range("A5").Font.Bold, sh.Name)
                self.assertEqual((sh.Range("D4").Value, sh.ListObjects(1).Range.Address), ("z", "$D$1:$E$3"), sh.Name)
        finally:
            ws.Select()
            other.Delete()
            ws.Activate()
        self.keys("w:4|g:B7|w:2|t:www.example.com|k:Enter|w:8|g:A6|w:2|t:5|k:Enter|w:6")  # alone: both
        self.assertEqual(ws.Hyperlinks.Count, 1)
        self.assertTrue(ws.Range("A6").Font.Bold)

    def test_a_line_break_typed_into_a_protected_sheets_unlocked_cell_wraps_it(self):
        # an unlocked cell of a protected sheet took x, Alt+Enter, y and stayed unwrapped on one line: the wrap and the
        # row's height were refused as formats; Excel 16 makes them part of the entry (measured by keys 2026-12-13)
        ws = self.ws
        ws.Range("B2:B5").Locked = False
        ws.Protect()
        try:
            self.keys("g:B2|w:2|t:x|k:a-Enter|t:y|k:Enter|w:6|g:B4:B5|w:2|t:p|k:a-Enter|t:q|k:c-Enter|w:6")
            for a in ("B2", "B4", "B5"):
                self.assertTrue(ws.Range(a).WrapText, a)
                self.assertGreater(ws.Range(a).RowHeight, 20, a)
        finally:
            ws.Unprotect()

    def test_shift_click_on_a_slicer_selects_the_items_from_the_last_one_clicked(self):
        # a slicer's Shift+click selected only the item clicked, as a plain click; Excel's selects the items from the one
        # clicked last to it, as they are listed. The buttons are found by their text (the recorder saw none of them)
        import yc
        from yc import excel

        ws = self.ws
        ws.Range("A1:B7").Value = [["Sym", "Qty"], ["AAPL", 1], ["MSFT", 2], ["AAPL", 3], ["TSMC", 4], ["MSFT", 5], ["NVDA", 6]]
        lo = ws.ListObjects.Add(1, ws.Range("A1:B7"), XlListObjectHasHeaders=1)
        sc = excel.ActiveWorkbook.SlicerCaches.Add2(lo, "Sym")
        sc.Slicers.Add(ws, Top=20, Left=200, Width=150, Height=200)
        self.keys("w:6|g:H20|w:4")
        at = {i["label"]: i["rect"] for i in yc.ui.items("") if i["label"] in ("AAPL", "MSFT", "NVDA", "TSMC") and i["rect"][0] > 300}
        self.assertEqual(sorted(at), ["AAPL", "MSFT", "NVDA", "TSMC"])

        def click(name, shift=False):
            r = at[name]
            x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
            self.keys(("H:shift|" if shift else "") + f"m:{x},{y}|w:3|c:{x},{y}|w:6" + ("|h:" if shift else ""))

        click("MSFT")
        click("TSMC", shift=True)  # MSFT, NVDA, TSMC as listed
        self.assertEqual([r for r in range(2, 8) if not ws.Rows(r).Hidden], [3, 5, 6, 7])

    def test_an_alert_in_a_hidden_instance_makes_no_sound(self):
        # an alert rule's sound beeped on the machine a person was working at whenever a test or a chaos round fired
        # one in a hidden instance; it counts the sound instead (ui.state's alert_sounds), and the toast still shows
        import yc
        import yc.alerts as alerts

        ws = self.ws
        ws.Range("A1").Value = 5
        before = yc.ui.state().get("alert_sounds")
        self.assertIsNotNone(before, "ui.state reports alert_sounds")
        alerts.add("HiddenBeep", ws.Range("A1"), ">", 10, cooldown=0)
        try:
            self.keys("g:A1|w:2|t:11|k:Enter|w:10")
            for _ in range(20):
                if yc.ui.state()["alert_sounds"] > before:
                    break
                self.keys("w:5")
            self.assertEqual(yc.ui.state()["alert_sounds"], before + 1)
        finally:
            alerts.remove("HiddenBeep")

    def test_the_trading_windows_use_the_same_font_as_every_other_window(self):
        # Change Log, Alert Rules, Parameter Cell, Heartbeats and Latency Monitor were drawn after the frame's UI font was
        # popped, in ImGui's default size: their text and buttons a size larger than the panes and dialogs beside them
        import yc

        try:
            for cid in ("WatchWindow", "ChangeLog", "AlertRules"):
                yc.ui.command(cid)
                self.keys("w:6")

            def height(window, label):
                hit = [i for i in yc.ui.items(window) if i.get("window") == window and i.get("label") == label]
                self.assertTrue(hit, (window, label))
                return hit[0]["rect"][3] - hit[0]["rect"][1]

            watch = height("Watch Window", "Add Watch...")
            self.assertEqual(height("Change Log", "Export CSV"), watch)
            self.assertEqual(height("Alert Rules", "Add Rule"), watch)
        finally:
            for cid in ("WatchWindow", "ChangeLog", "AlertRules"):
                yc.ui.command(cid)
            self.keys("w:4")

    def test_ctrl_shift_semicolon_enters_the_time_on_the_12_hour_clock(self):
        # Ctrl+Shift+; typed the time as 0:19 and the cell took h:mm; Excel 16 types 12:19 AM, h:mm AM/PM (measured by keys
        # 2026-12-14, in en-US and in Taiwan's Excel alike)
        import datetime

        ws = self.ws
        self.keys("g:B3|w:2|k:c-s-Semicolon|k:Enter|w:5")
        self.assertEqual(ws.Range("B3").NumberFormat, "h:mm AM/PM")
        now = datetime.datetime.now()
        minutes = round(ws.Range("B3").Value2 * 24 * 60)
        self.assertLessEqual(abs(minutes - (now.hour * 60 + now.minute)) % (24 * 60), 2)
        self.assertRegex(ws.Range("B3").Text, r"^\d{1,2}:\d\d (AM|PM)$")

    def test_autofit_row_height_counts_an_empty_cells_font(self):
        # AutoFit Row Height (the border's double-click, the ribbon, Rows.AutoFit) measured the values only: an empty cell
        # in 24 pt left its row at the standard height, and one in 30 pt beside a value in 24 pt at the 24 pt height (Excel
        # 16, measured 2026-12-14: 33.5 and 41.5 points with this machine's fonts, the font's own line either way)
        ws = self.ws
        ws.Range("B3").Font.Size = 24
        grown = ws.Rows(3).RowHeight  # the height the font gave the row
        self.assertGreater(grown, 25)
        ws.Rows("2:4").RowHeight = 10
        ws.Rows("2:4").AutoFit()
        self.assertEqual([ws.Rows(r).RowHeight for r in (2, 3, 4)], [15, grown, 15])
        ws.Range("B3").Value = "Big"
        ws.Range("C3").Font.Size = 30
        ws.Rows("2:4").RowHeight = 10
        self.keys("g:2:4|w:3")
        r = yc.ui.cell_rect("A3")
        x, y = 20, int(r[3])
        self.keys(f"m:{x},{y}|w:6|D:{x},{y}|w:8")  # the border's double-click
        self.assertGreater(ws.Rows(3).RowHeight, grown + 4)

    def test_a_protected_sheet_and_a_table_gray_what_excel_grays(self):
        # measured through GetEnabledMso 2026-12-14 under each permission, the selection locked and unlocked: a protected
        # sheet grays AutoSum, Data Validation, Define Name, Spelling, the Insert tab's objects (unless Edit Objects), the
        # formats' galleries (unless Format Cells), Clear All on a locked cell and Link without Insert Hyperlinks; Format
        # Painter stays. A table's cell grays Table, Subtotal, Data Table and the outline's settings
        import yc

        ws = self.ws
        ws.Range("A1:B3").Value = [["k", "v"], ["x", 1], ["y", 2]]
        ws.Range("B5").Locked = False

        def state(at):
            self.keys(f"g:{at}|w:4")
            return {c["id"]: c["enabled"] for c in yc.ui.commands()}

        ws.Protect()
        try:
            st = state("A1")
            for cid in ("AutoSum", "DataValidation", "DefineName", "Spelling", "InsertPicture", "InsertChartColumn", "ConditionalFormatting",
                        "CellStyles", "ClearAll", "InsertHyperlink", "TracePrecedents", "InsertCells", "RemoveDuplicates"):
                self.assertIs(st[cid], False, cid)
            self.assertIs(st["FormatPainter"], True)
            st = state("B5")
            self.assertIs(st["ClearAll"], True, "an unlocked cell")
            self.assertIs(st["InsertHyperlink"], False, "Insert Hyperlinks not allowed")
            ws.Unprotect()
            ws.Protect(DrawingObjects=False, AllowInsertingHyperlinks=True, AllowFormattingCells=True)
            st = state("B5")
            for cid in ("InsertHyperlink", "InsertPicture", "ConditionalFormatting", "CellStyles"):
                self.assertIs(st[cid], True, cid)
        finally:
            ws.Unprotect()
        ws.ListObjects.Add(1, ws.Range("A1:B3"), XlListObjectHasHeaders=1)
        st = state("A2")
        for cid in ("InsertTable", "Subtotal", "DataTableDialog", "OutlineSettings", "ClearOutline"):
            self.assertIs(st[cid], False, cid)
        self.assertIs(state("D5")["InsertTable"], True)

    def test_a_selected_chart_or_shape_and_a_filter_gray_what_excel_grays(self):
        # measured through GetEnabledMso 2026-12-14 (scripts/enabled_diff.py): a selected chart or shape grays what acts
        # on cells (Sort, Merge, AutoSum, Find, Row Height...), a chart also Define Name and Freeze Panes; a filtering
        # AutoFilter grays Insert Cells for cells, not for whole rows
        import yc

        ws = self.ws
        ws.Range("A1:B4").Value = [["k", "v"], ["x", 1], ["y", 2], ["x", 3]]

        def state():
            self.keys("w:4")
            return {c["id"]: c["enabled"] for c in yc.ui.commands()}

        sp = ws.Shapes.AddShape(1, 200, 20, 100, 50)
        sp.Select()
        st = state()
        for cid in ("SortAscending", "MergeCenter", "AutoSum", "Find", "RowHeight", "FormatCellsDialog", "InsertCells"):
            self.assertIs(st[cid], False, cid)
        self.assertIs(st["AlignCenter"], True, "a shape keeps its text's alignment")
        sp.Delete()
        co = ws.ChartObjects().Add(200, 20, 200, 120)
        co.Chart.SetSourceData(ws.Range("A1:B4"))
        co.Select()
        st = state()
        for cid in ("SortAscending", "DefineName", "FreezePanes", "AlignCenter", "Replace"):
            self.assertIs(st[cid], False, cid)
        co.Delete()
        self.keys("g:D6|w:2")
        self.assertIs(state()["SortAscending"], True, "back with the cells")
        ws.Range("A1:B4").AutoFilter(1, "x")
        self.keys("g:D6|w:2")
        self.assertIs(state()["InsertCells"], False)
        self.keys("g:6:6|w:2")
        self.assertIs(state()["InsertCells"], True)
        ws.AutoFilterMode = False
        # a PivotTable report's cell: Filter, Table, Remove Duplicates, Subtotal and Link are grayed (measured)
        from yc import excel

        pc = excel.ActiveWorkbook.PivotCaches().Create(1, ws.Range("A1:B4"))
        pc.CreatePivotTable(ws.Range("H3"), "PGray")
        pt = ws.PivotTables("PGray")
        pt.PivotFields("k").Orientation = 1
        pt.AddDataField(pt.PivotFields("v"))
        self.keys("g:H4|w:2")
        st = state()
        for cid in ("ToggleFilter", "InsertTable", "RemoveDuplicates", "Subtotal", "InsertHyperlink"):
            self.assertIs(st[cid], False, cid)

    def test_every_ribbon_check_box_tells_its_command_whether_it_is_ticked(self):
        # Headings and Formula Bar were ticked on the ribbon and read unticked as commands (ui.commands, the Quick Access
        # Toolbar): only Gridlines was told; a table's Header Row and Banded Rows read unticked too
        import yc
        from yc import excel

        def pressed():
            self.keys("w:4")
            return {c["id"]: c.get("pressed") for c in yc.ui.commands()}

        st = pressed()
        for cid in ("ToggleGridlines", "ToggleHeadings", "ToggleFormulaBar"):
            self.assertIs(st[cid], True, cid)
        yc.ui.command("ToggleHeadings")
        self.assertIs(pressed()["ToggleHeadings"], False)
        self.assertFalse(excel.ActiveWindow.DisplayHeadings)
        yc.ui.command("ToggleHeadings")
        self.assertIs(pressed()["ToggleHeadings"], True)
        ws = self.ws
        ws.Range("A1:B3").Value = [["k", "v"], ["x", 1], ["y", 2]]
        ws.ListObjects.Add(1, ws.Range("A1:B3"), XlListObjectHasHeaders=1)
        self.keys("g:A2|w:4")
        st = pressed()
        self.assertIs(st["TblHeaderRow"], True)
        self.assertIs(st["TblBandedRows"], True)
        self.assertIs(st["TblTotalRow"], False)

    def test_saving_a_copy_after_a_fill_over_whole_columns_is_quick(self):
        # finder f19-18: after Range("E:F").FillRight a copy as .xlsx took 95 s with a format in XFD3 (the writers walked a
        # million rows of every column); it takes as long as without the fill
        import os
        import tempfile
        import time
        from yc import excel

        ws = self.ws
        ws.Range("E2:E6").Value = 5
        ws.Range("E:F").FillRight()
        ws.Range("XFD3").NumberFormat = "0.00"
        folder = tempfile.mkdtemp()
        try:
            for ext in ("xlsx", "csv"):
                t0 = time.time()
                excel.ActiveWorkbook.SaveCopyAs(os.path.join(folder, "copy." + ext))
                self.assertLess(time.time() - t0, 10, ext)
        finally:
            ws.Range("XFD3").ClearFormats()
            ws.Range("E:F").Clear()

    def test_a_live_tables_row_ages_follow_their_keys_when_a_person_sorts(self):
        # finder f21-8: after a sort the quiet rows read as fresh; their ages follow their keys
        import time

        ws = self.ws
        t = ws.bind({"Sym": ["S0", "S1", "S2", "S3"], "Last": [100.0, 101.0, 102.0, 103.0]}, key="Sym", name="QuotesAge",
                    at="A1", stale_after=2, show_age=True)
        try:
            time.sleep(1.5)
            t.update({"Sym": ["S1", "S3"], "Last": [111.0, 113.0]}, wait=True)
            ws.Range("A1:B5").Sort(Key1=ws.Range("B1"), Order1=2, Header=1)  # Z to A: S3, S1, S2, S0
            t.update({"Sym": ["S1", "S3"], "Last": [112.0, 114.0]}, wait=True)
            ages = t.definition()["row_ages"]
            syms = [ws.Range(f"A{r}").Value for r in range(2, 6)]
            by = dict(zip(syms, ages))
            self.assertLess(by["S1"], 1.0)
            self.assertLess(by["S3"], 1.0)
            self.assertGreater(by["S0"], 1.0)
            self.assertGreater(by["S2"], 1.0)
        finally:
            t.unbind(delete=True)

    def test_sorting_a_list_whose_formulas_read_the_column_through_index_is_quick(self):
        # finder f21-6: 40,000 rows with =SUM(INDEX(B:B,ROW()-9):B11)/10 beside them took 45 s to sort (every line's paste
        # marked every formula reading B); Excel 16 sorts it in 0.16 s
        import random
        import time

        ws = self.ws
        n = 20000
        random.seed(3)
        ws.Range("A1:C1").Value = [["Id", "Px", "MA"]]
        ws.Range(f"A2:B{n + 1}").Value = [[i, 100 + random.random()] for i in range(n)]
        ws.Range(f"C11:C{n + 1}").Formula = "=SUM(INDEX(B:B,ROW()-9):B11)/10"
        t0 = time.time()
        ws.Range(f"A1:C{n + 1}").Sort(Key1=ws.Range("B1"), Order1=1, Header=1)
        self.assertLess(time.time() - t0, 5)
        t0 = time.time()
        ws.Range("B5000:B10000").FillDown()
        self.assertLess(time.time() - t0, 5)
        self.assertLessEqual(ws.Range("B2").Value, ws.Range("B3").Value)

    def test_a_pivottable_over_many_rows_answers_each_step_quickly(self):
        # finder f21-3: over 500,000 rows every step took 10 to 25 s (every read of the report read its source again and
        # formatted each record's value twice); Excel 16 takes under half a second
        import time
        from yc.excel import ActiveWorkbook, xlDatabase, xlRowField, xlSum

        ws = self.ws
        n = 200000
        syms = [f"S{i}" for i in range(50)]
        ws.Range("A1:C1").Value = [["Sym", "Side", "Qty"]]
        for b in range(0, n, 50000):
            ws.Range(f"A{b + 2}:C{b + 50001}").Value = [[syms[i % 50], "Buy" if i % 3 else "Sell", i % 97] for i in range(b, b + 50000)]
        pc = ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData=ws.Range(f"A1:C{n + 1}"))
        pt = pc.CreatePivotTable(TableDestination=ws.Range("F3"), TableName="ptBig")
        t0 = time.time()
        pt.PivotFields("Sym").Orientation = xlRowField
        pt.AddDataField(pt.PivotFields("Qty"), "Q", xlSum)
        self.assertLess(time.time() - t0, 6)
        self.assertEqual(ws.Range("F4").Value, "S0")

    def test_deleting_the_rows_a_filter_shows_goes_in_one_request(self):
        # finder f21-2: SpecialCells(xlCellTypeVisible).EntireRow.Delete over a filtered list sent a request an area
        # (85 s over 2,000 areas); the rows go in one, the hidden rows stay
        import time

        ws = self.ws
        n = 4000
        ws.Range("A1:B1").Value = [["Id", "Side"]]
        ws.Range(f"A2:B{n + 1}").Value = [[i, "Buy" if i % 19 == 0 else "Sell"] for i in range(n)]
        ws.Range(f"A1:B{n + 1}").AutoFilter(2, "Buy")
        shown = ws.Range(f"A2:B{n + 1}").SpecialCells(12)
        t0 = time.time()
        shown.EntireRow.Delete()
        self.assertLess(time.time() - t0, 10)
        ws.AutoFilterMode = False
        kept = sum(1 for i in range(n) if i % 19)
        sides = {row[0] for row in ws.Range(f"B2:B{kept + 1}").Value}
        self.assertIsNone(ws.Range(f"B{kept + 2}").Value)
        self.assertEqual(sides, {"Sell"})

    def test_find_matches_full_width_text(self):
        # finder f27-6: Excel 16 (measured 2026-12-12, MatchByte False) finds 2330 in a full-width ２３３０
        ws = self.ws
        ws.Range("A1:A2").Value = [["x"], ["\uff12\uff13\uff13\uff10"]]
        self.assertEqual(ws.Range("A1:A2").Find("2330").Address(False, False), "A2")

    def test_deleting_a_link_on_a_protected_sheet_keeps_an_input_cell_unlocked(self):
        # finders f26-10, f26-11 (Excel 16, measured 2026-12-12)
        ws = self.ws
        ws.Hyperlinks.Add(Anchor=ws.Range("B2"), Address="https://example.com")
        ws.Hyperlinks.Add(Anchor=ws.Range("B3"), Address="https://example.com")
        ws.Range("B2").Locked = False
        ws.Protect(Password="pw")
        try:
            ws.Range("B2").Hyperlinks.Delete()
            self.assertFalse(ws.Range("B2").Locked)
            ws.Range("B2").Value = 5
            with self.assertRaises(Exception):
                ws.Range("B3").Hyperlinks.Delete()
            self.assertEqual(ws.Range("B3").Hyperlinks.Count, 1)
        finally:
            ws.Unprotect("pw")

    def test_a_format_on_a_filtered_list_leaves_a_hidden_column(self):
        # feature walk f4-1: Excel 16 (measured 2026-12-10 through ExecuteMso) formats and clears only the visible cells while
        # a filter hides rows: column C hidden is left, and with B:C both hidden every cell is formatted
        from yc import ui

        ws = self.ws
        ws.Range("A1:D6").Value = [["n", "q", "p", "t"]] + [[f"r{r}", r * 10, r + 0.25, r * 3] for r in range(2, 7)]
        ws.Range("A1:D6").AutoFilter(Field=2, Criteria1=">25")
        ws.Range("C:C").Select()
        self.assertTrue(ui.command("HideColumns"))
        ws.Range("B1:C6").Select()
        self.assertTrue(ui.command("FontSizeIncrease"))
        time.sleep(0.3)
        self.assertEqual(ws.Range("B3").Font.Size, 12)
        self.assertEqual(ws.Range("C3").Font.Size, 11)
        self.assertEqual(ws.Range("B2").Font.Size, 11)  # the row the filter hides
        ws.Range("B2:D6").Select()
        self.assertTrue(ui.command("ClearContents"))  # the data loss: C3:C6 were wiped
        time.sleep(0.3)
        self.assertEqual([ws.Range(f"C{r}").Value for r in range(3, 7)], [3.25, 4.25, 5.25, 6.25])
        self.assertIsNone(ws.Range("D3").Value)
        self.assertEqual(ws.Range("B2").Value, 20)
        ws.Columns("C").Hidden = False
        ws.Range("B:C").Select()
        self.assertTrue(ui.command("HideColumns"))
        ws.Range("B1:C6").Select()
        self.assertTrue(ui.command("FontSizeIncrease"))  # no cell shown: all of them, the filtered row too
        time.sleep(0.3)
        self.assertEqual(ws.Range("B2").Font.Size, ws.Range("B1").Font.Size)  # (the active cell's next size: 14)
        self.assertEqual(ws.Range("C2").Font.Size, ws.Range("B1").Font.Size)
        ws.Columns("B:C").Hidden = False
        ws.AutoFilterMode = False
        ws.Columns("C").Hidden = False

    def _filtered_list(self):
        ws = self.ws
        ws.Range("A1:H20").Clear()
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2.25, 45],
                                   ["TSMC", 30, 3, 90], ["NVDA", 40, 4.75, 190], ["AMD", 50, 5, 250]]
        ws.Range("A1:D6").AutoFilter(Field=2, Criteria1=">15")  # hides row 2
        return ws

    def test_sheet_lines_deleted_on_a_filtered_list_leave_the_hidden_ones(self):
        # feature walks f4-25, f4-12: Excel 16 (measured 2026-12-10 through ExecuteMso) deletes the lines a person sees
        # while a filter hides rows, and takes no hidden row as a fill's source
        from yc import ui

        ws = self._filtered_list()
        ws.Range("C:C").Select()
        self.assertTrue(ui.command("HideColumns"))
        ws.Range("B3:D3").Select()
        self.assertTrue(ui.command("DeleteColumns"))
        time.sleep(0.3)
        self.assertEqual(ws.Range("B1").Value, "Price")  # the hidden column stayed (now B)
        self.assertTrue(ws.Columns("B").Hidden)
        ws.AutoFilterMode = False
        ws.Columns("B").Hidden = False
        ws = self._filtered_list()
        ws.Range("4:4").Select()
        self.assertTrue(ui.command("HideRows"))
        ws.Range("B3:B5").Select()
        self.assertTrue(ui.command("DeleteRows"))
        time.sleep(0.3)
        self.assertEqual((ws.Range("A3").Value, ws.Range("A4").Value), ("TSMC", "AMD"))  # the row hidden by hand stayed
        ws.AutoFilterMode = False
        ws.Rows("1:10").Hidden = False
        ws = self._filtered_list()
        ws.Range("4:4").Select()
        self.assertTrue(ui.command("HideRows"))
        ws.Range("B3:B5").Select()
        self.assertTrue(ui.command("InsertRows"))  # two rows, one per row shown
        time.sleep(0.3)
        self.assertEqual(ws.Range("A5").Value, "MSFT")
        ws.AutoFilterMode = False
        ws.Rows("1:12").Hidden = False
        ws = self._filtered_list()
        ws.Range("A1:A2,C1:C2").Select()
        self.assertTrue(ui.command("FillUp"))
        time.sleep(0.3)
        self.assertEqual((ws.Range("A1").Value, ws.Range("C1").Value), ("Name", "Price"))
        ws.AutoFilterMode = False
        ws.Range("A1:H20").Clear()

    def test_keys_change_no_cell_while_the_window_is_hidden(self):
        # feature walk f10-14: View > Hide leaves no sheet on the screen; Ctrl+D and Ctrl+B changed the hidden cells
        from yc import excel, ui

        ws = self.ws
        ws.Range("C4").Value = 10
        ws.Range("C5").Value = 5
        ws.Range("C5").Select()
        ui.command("HideWindow")
        try:
            time.sleep(0.3)
            self.keys("m:800,600|w:3|k:c-D|w:5|k:c-B|w:5")
            self.assertEqual(ws.Range("C5").Value, 5)
            self.assertFalse(ws.Range("C5").Font.Bold)
        finally:
            excel.ActiveWindow.Visible = True
            time.sleep(0.2)
            ws.Range("C4:C5").Clear()

    def test_scroll_area_leaves_a_selection_made_by_code_alone(self):
        # feature walk f9-32: Excel 16 (measured 2026-12-10) limits only what a person reaches; code selects E10 and
        # Selection.Value writes E10. YCGrid clamped the selection every frame and wrote C5.
        from yc import excel

        ws = self.ws
        ws.ScrollArea = "A1:C5"
        try:
            ws.Range("E10").Select()
            time.sleep(0.3)  # frames pass
            excel.Selection.Value = 1
            self.assertEqual(ws.Range("E10").Value, 1)
            self.assertIsNone(ws.Range("C5").Value)
            ws.Range("B2:E3").Select()
            time.sleep(0.3)
            self.assertEqual(excel.Selection.Address, "$B$2:$E$3")
        finally:
            ws.ScrollArea = ""
            ws.Range("E10").ClearContents()
            ws.Range("A1").Select()

    def test_columns_frozen_while_scrolled_leave_every_row_in_reach(self):
        # feature walk f10-7: frozen at B3 with row 3 at the top, only column A freezes; Excel 16 (measured 2026-12-10)
        # still scrolls to rows 1:2, and after Unfreeze too. YCGrid kept the rows above row 3 out of reach.
        from yc import excel

        win = excel.ActiveWindow
        win.FreezePanes = False
        win.Split = False
        win.ScrollRow, win.ScrollColumn = 3, 1
        self.ws.Range("B3").Select()
        win.FreezePanes = True
        try:
            self.assertEqual((win.SplitRow, win.SplitColumn), (0, 1))
            win.ScrollRow = 1
            self.assertEqual(win.ScrollRow, 1)
            win.ScrollRow = 3
            win.FreezePanes = False
            win.ScrollRow = 1
            self.assertEqual(win.ScrollRow, 1)
        finally:
            win.FreezePanes = False
            win.Split = False
            win.ScrollRow, win.ScrollColumn = 1, 1

    def test_frozen_panes_follow_their_rows_and_read_as_a_split(self):
        from yc import excel

        win = excel.ActiveWindow
        win.FreezePanes = False
        win.Split = False
        win.ScrollRow, win.ScrollColumn = 1, 1
        self.ws.Range("C4").Select()
        win.FreezePanes = True
        try:
            # Excel 16, measured 2026-12-02: frozen panes read as a split, their active pane is the one that scrolls,
            # and rows or columns inserted or deleted above or left of the freeze line move it
            self.assertTrue(win.Split)
            self.ws.Range("A1").Select()
            self.assertEqual(win.ActivePane.Index, 4)
            self.ws.Rows(2).Insert()
            self.assertEqual((win.SplitRow, win.SplitColumn, win.ScrollRow), (4, 2, 5))
            self.ws.Rows(2).Delete()
            self.ws.Rows(2).Delete()
            self.assertEqual((win.SplitRow, win.ScrollRow), (2, 3))
            self.ws.Columns(1).Delete()
            self.assertEqual((win.SplitColumn, win.ScrollColumn), (1, 2))
            self.ws.Rows(10).Insert()  # below the line: nothing moves
            self.assertEqual(win.SplitRow, 2)
            # Split = False on frozen panes leaves a split at the same place; FreezePanes = False keeps a split
            win.Split = False
            self.assertEqual((win.FreezePanes, win.Split, win.SplitRow, win.SplitColumn), (False, True, 2, 1))
            win.FreezePanes = False
            self.assertEqual((win.Split, win.SplitRow), (True, 2))
        finally:
            win.FreezePanes = False
            win.Split = False

    def test_a_split_keeps_the_rows_and_columns_above_and_left_of_it(self):
        from yc import excel

        win = excel.ActiveWindow
        win.FreezePanes = False
        win.Split = False
        win.ScrollRow, win.ScrollColumn = 1, 1
        try:
            win.SplitRow = 3
            win.SplitColumn = 2
            # Excel 16, measured: split at rows 1:3 and columns A:B, the window still showing A1; the second setter
            # started the split at the lower pane's first row and rows 1:3 went out of sight
            self.assertEqual((win.Split, win.SplitRow, win.SplitColumn, win.ScrollRow, win.ScrollColumn), (True, 3, 2, 1, 1))
            win.Split = False
            self.assertEqual((win.ScrollRow, win.ScrollColumn), (1, 1))
            win.ScrollRow = 1
            self.assertEqual(win.ScrollRow, 1)
        finally:
            win.Split = False

    def test_a_bigger_font_leaves_hidden_rows_hidden(self):
        from yc import ui

        ws = self.ws
        ws.Range("A1:A5").Value = [["a"], ["b"], ["c"], ["d"], ["e"]]
        ws.Rows(3).Hidden = True
        ws.Range("A1:A5").Font.Size = 20
        self.assertTrue(ws.Rows(3).Hidden)  # (Excel; the row came back, fitted to the font)
        ws.Range("A1:A5").Select()
        ui.command("FontSizeIncrease")
        time.sleep(0.3)
        self.assertTrue(ws.Rows(3).Hidden)
        self.assertGreater(ws.Rows(2).RowHeight, 20)

    def test_a_border_takes_the_place_of_the_one_across_the_line(self):
        from yc import excel

        ws = self.ws
        ws.Range("B2").Borders(excel.xlEdgeBottom).LineStyle = excel.xlContinuous
        ws.Range("B3").Borders(excel.xlEdgeTop).LineStyle = excel.xlContinuous
        ws.Range("B3").Borders(excel.xlEdgeTop).Weight = excel.xlThick
        self.assertEqual(ws.Range("B2").Borders(excel.xlEdgeBottom).Weight, excel.xlThick)
        # a row inserted under a header with a line under it gets none of it (Excel 16, measured)
        ws.Range("A6:C6").Borders(excel.xlEdgeBottom).LineStyle = excel.xlContinuous
        ws.Rows(7).Insert()
        self.assertEqual(ws.Range("B7").Borders(excel.xlEdgeBottom).LineStyle, excel.xlNone)
        ws.Range("A10:C13").Borders.LineStyle = excel.xlContinuous
        ws.Rows(12).Insert()
        self.assertEqual(ws.Range("B12").Borders(excel.xlEdgeBottom).LineStyle, excel.xlContinuous)

    def test_fill_up_of_one_row_takes_the_row_below(self):
        from yc import ui

        ws = self.ws
        ws.Range("A1:B3").Value = [[1, 2], [3, 4], [5, 6]]
        ws.Range("A1:B1").Select()
        ui.command("FillUp")
        ws.Range("A3").Select()
        ui.command("FillLeft")
        time.sleep(0.3)
        self.assertEqual(ws.Range("A1:B3").Value, [[3, 4], [3, 4], [6, 6]])

    def test_a_new_sheets_number_goes_on_from_every_sheet_made(self):
        from yc import excel

        a = excel.Worksheets.Add()
        n = int(a.Name.replace("Sheet", ""))
        excel.Application.DisplayAlerts = False
        a.Delete()
        b = excel.Worksheets.Add()
        self.assertEqual(b.Name, f"Sheet{n + 1}")  # (Excel 16, measured: the deleted sheet's number isn't used again)
        b.Copy(Before=b)
        c = excel.Worksheets(b.Name + " (2)")
        d = excel.Worksheets.Add()
        self.assertEqual(d.Name, f"Sheet{n + 3}")
        for x in (b, c, d):
            x.Delete()
        self.ws.Activate()

    def test_a_charts_defaults_are_its_types(self):
        from yc import excel

        ws = self.ws
        ws.Range("A1:C4").Value = [["m", "a", "b"], ["x", 1, 2], ["y", 3, 4], ["z", 5, 6]]
        ws.Range("A1:C4").Select()
        made = {}
        for t in (excel.xlColumnClustered, excel.xlBarClustered, excel.xlColumnStacked, excel.xlBarStacked100):
            ch = ws.Shapes.AddChart2(-1, t).Chart  # (the selected cells, as Excel's)
            self.assertEqual(ch.SeriesCollection().Count, 2)
            made[t] = (ch.ChartGroups(1).GapWidth, ch.ChartGroups(1).Overlap)
        self.assertEqual(list(made.values()), [(219, -27), (182, 0), (150, 100), (150, 100)])  # Excel 16, measured
        ch.ChartGroups(1).GapWidth = 40
        self.assertEqual(ch.ChartGroups(1).GapWidth, 40)
        ch = ws.Shapes.AddChart2(-1, 69).Chart  # xlPieExploded: a pie (it was a column chart)
        self.assertEqual((ch.ChartType, ch.SeriesCollection(1).Explosion), (69, 25))
        self.assertFalse(ch.HasAxis(excel.xlCategory))
        ch.ChartType = excel.xlPie
        self.assertEqual((ch.ChartType, ch.SeriesCollection(1).Explosion), (excel.xlPie, 0))
        ch = ws.Shapes.AddChart2(-1, excel.xlAreaStacked100).Chart
        self.assertEqual(ch.Axes(2).TickLabels.NumberFormat, "0%")
        self.assertFalse(ch.Axes(1).AxisBetweenCategories)
        ws.Range("H20").Select()
        self.assertEqual(ws.Shapes.AddChart2(-1, excel.xlLine).Chart.SeriesCollection().Count, 0)
        for k in range(ws.ChartObjects().Count, 0, -1):
            ws.ChartObjects(k).Delete()

    def test_a_note_from_python_shows_its_text_alone(self):
        ws = self.ws
        ws.Range("A1").AddComment("a note")
        note = ws.Range("A1").Comment
        self.assertEqual(note.Text(), "a note")
        self.assertEqual(note._d["author"], "")  # (the window drew a "Python:" line over it, Excel none)
        self.assertEqual(note.Author, __import__("yc").excel.Application.UserName)
        note.Text("another")
        self.assertEqual((ws.Range("A1").Comment.Text(), ws.Range("A1").Comment._d["author"]), ("another", ""))

    def test_a_shapes_text_is_aligned_by_its_paragraph_format(self):
        ws = self.ws
        sh = ws.Shapes.AddShape(1, 10, 10, 100, 50)
        sh.TextFrame2.TextRange.Text = "text"
        for v, h in ((1, -4131), (2, -4108), (3, -4152)):
            sh.TextFrame2.TextRange.ParagraphFormat.Alignment = v
            self.assertEqual(sh.TextFrame2.TextRange.ParagraphFormat.Alignment, v)
            self.assertEqual(sh.TextFrame.HorizontalAlignment, h)
        sh.Delete()

    def test_the_filter_key_over_a_whole_sheets_lines_is_fast(self):
        from yc import excel, ui

        ws = self.ws
        ws.Range("XFD1048576").Value = 1  # (the used range is the whole sheet: each blank cell was asked one by one)
        for a in ("A:C", "2:4", "A1:XFD1048576", "B2", "D5:XFD1048576"):
            ws.Range(a).Select()
            t0 = time.perf_counter()
            ui.command("ToggleFilter")
            self.conn.request("ui.input", {"script": "w:3|k:Escape|w:2"})
            ws.AutoFilterMode = False
            self.assertLess(time.perf_counter() - t0, 8, a)

    def test_merge_and_center_again_is_no_longer_centered(self):
        from yc import ui

        ws = self.ws
        for h in (1, -4131, -4108, -4152):
            ws.Range("B3:C4").Merge()
            ws.Range("B3:C4").HorizontalAlignment = h
            ws.Range("B3").Select()
            ui.command("MergeCenter")
            self.assertFalse(ws.Range("B3").MergeCells)
            self.assertEqual([ws.Range(a).HorizontalAlignment for a in ("B3", "C4")], [1, 1])  # Excel 16, measured
        ws.Range("B3:C4").Merge()
        ws.Range("B3:C4").HorizontalAlignment = -4108
        ui.command("UnmergeCells")
        self.assertEqual(ws.Range("B3").HorizontalAlignment, -4108)

    def test_vertical_alignment_over_cells_aligned_differently_takes_their_indents(self):
        from yc import ui

        ws = self.ws
        ws.Range("C4").IndentLevel = 1
        ws.Range("C4:D4").Select()
        ui.command("AlignTop")
        self.assertEqual((ws.Range("C4").IndentLevel, ws.Range("C4").HorizontalAlignment, ws.Range("C4").VerticalAlignment), (0, -4131, -4160))
        ws.Range("C4").IndentLevel = 1
        ws.Range("D4").IndentLevel = 2
        ui.command("AlignMiddle")
        self.assertEqual([ws.Range(a).IndentLevel for a in ("C4", "D4")], [1, 2])

    def test_fill_left_in_a_filtered_list_leaves_the_hidden_rows(self):
        from yc import ui

        ws = self.ws
        rows = [[f"h{j}" for j in range(4)]] + [[10 * i + j for j in range(4)] for i in range(1, 6)]
        ws.Range("A1:D6").Value = rows
        ws.Range("A1:D6").AutoFilter(1, "<>30")
        ws.Range("B2:C5").Select()
        ui.command("FillLeft")
        self.assertEqual([ws.Cells(r, 2).Value for r in range(2, 7)], [12, 22, 31, 42, 51])
        ws.Range("B2:B5").Select()
        ui.command("FillLeft")  # one column over two runs of rows: nothing
        self.assertEqual([ws.Cells(r, 2).Value for r in range(2, 7)], [12, 22, 31, 42, 51])
        ws.AutoFilterMode = False

    def test_fill_down_of_one_row_under_a_merged_cell_copies_the_row_above(self):
        # Excel 16 (data_diff seed 902): E3:G3 merged above B4:E4, FillDown puts E3's value in E4 and merges nothing
        ws = self.ws
        ws.Range("A1:F4").Value = [[10 * r + c for c in range(6)] for r in range(4)]
        ws.Range("E3:G3").Merge()
        ws.Range("B4:E4").FillDown()
        self.assertEqual(list(ws.Range("A4:F4").Value[0]), [30, 21, 22, 23, 24, 35])
        self.assertFalse(ws.Range("E4").MergeCells)
        self.assertEqual(ws.Range("E3").MergeArea.Address, "$E$3:$G$3")

    def test_remove_duplicates_guesses_no_header_over_a_text_without_letters(self):
        # Excel 16 (data_diff seed 902): AAPL over '10 is no header, so the row repeating the first goes
        from yc.excel import xlGuess

        ws = self.ws
        ws.Range("A1").Formula = "=1+9"
        ws.Range("B1").Value = "AAPL"
        ws.Range("A2").Value = 20
        ws.Range("B2").Formula = "'10"
        ws.Range("A3").Formula = "=1+9"
        ws.Range("B3").Value = "x"
        ws.Range("A1:B3").RemoveDuplicates(1, xlGuess)
        self.assertEqual(ws.Range("A3").Formula, "")

    def test_a_chart_of_one_row_takes_only_leading_texts_for_labels(self):
        # Excel 16 (measured 2026-12-03): 10, a, 5 is one series of three values; a, 10, 5 is the series a
        ws = self.ws
        sh = ws.Name
        for row, formula in ((["10", "a", "5"], f"=SERIES(,,{sh}!$A$1:$C$1,1)"), (["a", "10", "5"], f"=SERIES({sh}!$A$1,,{sh}!$B$1:$C$1,1)")):
            ws.Cells.Clear()
            ws.Range("A1:C1").Value = [[float(x) if x[0].isdigit() else x for x in row]]
            co = ws.Shapes.AddChart2(-1, 51, 300, 10, 300, 200)
            co.Chart.SetSourceData(ws.Range("A1:C1"))
            self.assertEqual(co.Chart.SeriesCollection(1).Formula, formula)
            co.Delete()

    def test_a_scatter_takes_no_x_from_a_line_with_text(self):
        # Excel 16 (measured 2026-12-03): n/a, 2021 over 2021, 12.5 is two series by rows without X values
        ws = self.ws
        sh = ws.Name
        ws.Range("A1:B2").Value = [["n/a", 2021], [2021, 12.5]]
        co = ws.Shapes.AddChart2(-1, -4169, 300, 10, 300, 200)
        co.Chart.SetSourceData(ws.Range("A1:B2"))
        self.assertEqual([co.Chart.SeriesCollection(i).Formula for i in (1, 2)],
                         [f"=SERIES(,,{sh}!$A$1:$B$1,1)", f"=SERIES(,,{sh}!$A$2:$B$2,2)"])
        co.Delete()

    def test_a_bubble_series_without_sizes_writes_one_per_point(self):
        # Excel 16 (data_diff seed 902): two columns make a series whose sizes are {1,1,1,1}
        ws = self.ws
        sh = ws.Name
        ws.Range("A1:B5").Value = [["H0", "H1"], [20, 100], [5, 20], [100, 12.5], [20, 12.5]]
        co = ws.Shapes.AddChart2(-1, 15, 300, 10, 300, 200)
        co.Chart.SetSourceData(ws.Range("A1:B5"))
        self.assertEqual(co.Chart.SeriesCollection(1).Formula, f"=SERIES({sh}!$B$1,{sh}!$A$2:$A$5,{sh}!$B$2:$B$5,1,{{1,1,1,1}})")
        co.Delete()

    def test_one_merged_cell_sorts_its_list(self):
        # Excel 16 (macro_diff seed 404): D2:G2 merged, filled down to D4:G4, is one cell: Sort takes its list, whose
        # merged cells differ in size, and raises; YCGrid sorted the merged cell alone and said nothing
        from yc.errors import YcError
        from yc.excel import Range, xlYes

        ws = self.ws
        ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"], ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
        ws.Range("D2:G2").Merge()
        ws.Range("D2:G2").AutoFill(ws.Range("D2:G4"))
        with self.assertRaises(YcError):
            ws.Range("D2:G2").Sort(Key1=Range("D2"), Header=xlYes)
        # a merged cell over a list of merged cells alike sorts the list
        ws.Range("A10:B10").Merge()
        ws.Range("A10").Value = "b"
        ws.Range("A11:B11").Merge()
        ws.Range("A11").Value = "a"
        ws.Range("A10:B10").Sort(Key1=ws.Range("A10"))
        self.assertEqual([ws.Range("A10").Value, ws.Range("A11").Value], ["a", "b"])

    def test_a_number_typed_under_formulas_keeps_what_was_typed(self):
        # feature_check: 3 typed in C3 under =1+2 became "39" on Enter at 11:39, Flash Fill's preview having read the
        # dates and times two columns away (Excel 16 fills from no column a blank one separates, measured 2026-12-03)
        ws = self.ws
        ws.Range("A2:A5").Value = [["'12/3/2026"], ["'11:39"], ["'12/3/2026"], ["'11:40"]]
        ws.Range("C1:C2").Formula = "=1+2"
        self.keys("g:C3|w:2|t:3|w:8|k:Enter|w:4")
        self.assertEqual(ws.Range("C3").Formula, "3")
        self.assertEqual(ws.Range("C4").Formula, "")


    def test_a_fill_from_a_line_a_merged_cell_crosses(self):
        # Excel 16 (measured 2026-12-03, macro_diff seed 408): the line a one-line fill takes in beside the range, crossed
        # by a merged cell: thicker than the line, nothing changes; across its near side, the line starts at the merged
        # cell (its value and its shape cut to the range); across its far side, cell by cell
        ws = self.ws
        cases = [
            ("A3:C3", "B2:E2", "up", {"B2": 31, "C2": None, "D2": None, "E2": 34}, "$B$2:$D$2"),
            ("A3:C3", "B2", "up", {"B2": 31}, "$B$2"),
            ("A3:D3", "C2:E2", "up", {"C2": 31, "D2": None, "E2": None}, "$C$2:$E$2"),
            ("A1:C1", "B2:E2", "down", {"B2": 11, "C2": None, "D2": None, "E2": 14}, "$B$2:$D$2"),
            ("C1:C3", "D2:D5", "right", {"D2": 13, "D3": None, "D4": None, "D5": 43}, "$D$2:$D$4"),
            ("A3:A4", "B4", "right", {"B4": 31, "B5": 52}, "$B$4"),
            ("A2:D3", "A1", "up", {"A1": 11}, "$A$1"),
            ("A2:B3", "A4", "down", {"A4": 41}, "$A$4"),
            ("E2:G3", "B4:E4", "down", {"B4": 42, "E4": 45}, "$B$4"),
            ("B5:C7", "D6:D8", "right", {"D6": 64, "D8": 84}, "$D$6"),
            ("E3:G3", "B4:E4", "down", {"B4": 32, "E4": 35}, "$B$4"),
        ]
        for merge, target, way, want, area in cases:
            with self.subTest(merge=merge, target=target):
                ws.Cells.Clear()
                ws.Range("A1:G8").Value = [[r * 10 + c for c in range(1, 8)] for r in range(1, 9)]
                ws.Range(merge).Merge()
                rng = ws.Range(target)
                {"up": rng.FillUp, "down": rng.FillDown, "right": rng.FillRight}[way]()
                self.assertEqual({k: ws.Range(k).Value for k in want}, want)
                self.assertEqual(ws.Range(target).Cells(1, 1).MergeArea.Address, area)


    def test_a_cut_onto_its_merged_cells_old_place_unmerges_them(self):
        # Excel 16 (measured 2026-12-03, macro_diff seed 407): a merged cell inside a cut whose destination covers any
        # of its old cells comes out unmerged, its value moved; a destination clear of it keeps it merged
        ws = self.ws
        cases = [
            ("A2:D4", "A1:E6", "A2", "A3", "$A$3"),
            ("A2:D4", "A1:E6", "B4", "B5", "$B$5"),
            ("A2:D4", "A1:E6", "E1", "E2", "$E$2:$H$4"),
            ("A2:D4", "A1:E6", "A7", "A8", "$A$8:$D$10"),
            ("B2:C2", "A1:D3", "B3", "C4", "$C$4:$D$4"),
            ("B2:C3", "A1:D4", "A2", "B3", "$B$3"),
        ]
        for merge, src, dst, chk, area in cases:
            with self.subTest(merge=merge, src=src, dst=dst):
                ws.Cells.Clear()
                ws.Range("A1:E6").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 7)]
                ws.Range(merge).Merge()
                anchor = ws.Range(merge).Cells(1, 1).Value
                ws.Range(src).Cut(Destination=ws.Range(dst))
                self.assertEqual(ws.Range(chk).MergeArea.Address, area)
                self.assertEqual(ws.Range(chk).Value, anchor)


    def test_a_ribbon_command_the_engine_refuses_never_raises(self):
        # data_diff case 2093: Fill Left over B:C beside a table is refused (Excel 16 changes nothing either); the
        # refusal raised from ui.command only when the engine answered before the request did, at random
        from yc import ui

        ws = self.ws
        ws.Range("A1:D3").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2.25, 45]]
        ws.ListObjects.Add(1, ws.Range("A1:D3"), None, 1)
        for _ in range(20):
            ws.Range("B:C").Select()
            ui.command("FillLeft")
            self.assertEqual(ws.Range("B2").Value, 10)
        ws.ListObjects(1).Unlist()


    def test_alignment_over_whole_columns_takes_a_mixed_columns_indents_away(self):
        # Excel 16 (measured 2026-12-03 through ExecuteMso, data_diff seed 906): Wrap Text or a vertical alignment over
        # B:C, where C4 is left aligned with an indent among cells aligned otherwise, takes the indent away, as over a
        # range of cells; YCGrid skipped the rule for a block over 100,000 cells
        from yc import ui

        ws = self.ws
        for cmd in ("WrapText", "AlignTop", "AlignMiddle"):
            with self.subTest(cmd=cmd):
                ws.Cells.Clear()
                ws.Range("B2:C5").Value = 1
                ws.Range("C4").HorizontalAlignment = -4131
                ws.Range("C4").IndentLevel = 1
                ws.Range("B:C").Select()
                ui.command(cmd)
                self.keys("w:3")
                self.assertEqual(ws.Range("C4").IndentLevel, 0)
                ws.Range("C4").Select()
                ws.Range("C4").IndentLevel = 1
                ui.command(cmd)  # one cell keeps its indent
                self.keys("w:3")
                self.assertEqual(ws.Range("C4").IndentLevel, 1)


    def test_whole_rows_copied_through_merged_cells_leave_them(self):
        # Excel 16 (measured 2026-12-03, macro_diff seed 426): a copy of whole rows leaves the cells of a merged cell the
        # copied rows or the rows pasted over cut, and pastes the rest; part of a row is refused
        from yc.errors import YcError

        ws = self.ws
        cases = [
            ("A2:C6", "4:4", "A5", {"A5": None, "D5": 44, "E5": 45}),
            ("A2:C6", "8:8", "A5", {"D5": 84, "E5": 85}),
            ("B2:C3", "8:8", "A3", {"A3": 81, "B3": None, "D3": 84, "E3": 85}),
            ("B2:C3", "2:2", "A7", {"A7": 21, "B7": 72, "C7": 73, "D7": 24}),
        ]
        for merge, src, dst, want in cases:
            with self.subTest(merge=merge, src=src, dst=dst):
                ws.Cells.Clear()
                ws.Range("A1:E8").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 9)]
                ws.Range(merge).Merge()
                ws.Range(src).Copy(Destination=ws.Range(dst))
                self.assertEqual({k: ws.Range(k).Value for k in want}, want)
                self.assertEqual(ws.Range(merge).Cells(1, 1).MergeArea.Address, ws.Range(merge).Address)
        ws.Cells.Clear()
        ws.Range("B2:C3").Merge()
        with self.assertRaises(YcError):
            ws.Range("A8:E8").Copy(Destination=ws.Range("A3"))


    def test_a_copy_cutting_a_merged_cell_onto_itself_is_refused(self):
        # Excel 16 (measured 2026-12-03, macro_diff seed 426): a copy whose cells cut a merged cell is refused when it is
        # pasted over its own cells, and goes through elsewhere
        from yc.errors import YcError

        ws = self.ws
        for merge, src, dst, refused in (("A1:D2", "A2:D6", "B4", True), ("A1:D2", "A2:D6", "G4", False), ("B2:C3", "C2:D3", "D3", True),
                                         ("B2:C3", "C2:D3", "C4", False)):
            with self.subTest(src=src, dst=dst):
                ws.Cells.Clear()
                ws.Range("A1:E8").Value = [[r * 10 + c for c in range(1, 6)] for r in range(1, 9)]
                ws.Range(merge).Merge()
                if refused:
                    with self.assertRaises(YcError):
                        ws.Range(src).Copy(Destination=ws.Range(dst))
                    self.assertEqual(ws.Range("E8").Value, 85)
                else:
                    ws.Range(src).Copy(Destination=ws.Range(dst))

    def test_above_average_refuses_an_above_below_excel_has_not(self):
        # Excel 16 (measured 2026-12-04, data_diff avq cases): AboveBelow takes 0 to 5 and raises on any other value
        from yc.errors import YcError

        ws = self.ws
        ws.Cells.Clear()
        fc = ws.Range("A1:A5").FormatConditions
        f = fc.AddAboveAverage()
        for v in (6, 7, -1):
            with self.assertRaises(YcError):
                f.AboveBelow = v
        f.AboveBelow = 5
        self.assertEqual(f.AboveBelow, 5)
        fc.Delete()

    def test_whole_lines_pasted_over_merged_cells_leave_them(self):
        # Excel 16 (measured 2026-12-04, macro_diff seed 428 and 52 copies): a copy pasted over whole rows or columns
        # that cut a merged cell fills every cell but the merged one's; what is pasted once (A3:H4, or a block the
        # sheet's width doesn't divide) is refused when it cuts one
        from yc.errors import YcError

        ws = self.ws
        for merge, src, dst, refused in (("A4:B6", "G1", "3:4", False), ("A4:B6", "G1:H2", "3:4", False), ("B4:C6", "G1", "B:B", False),
                                         ("A4:B6", "G1", "3:4,8:8", False), ("A4:B6", "G1", "A3:H4", True), ("C4:D4", "G1:I1", "4:4", True)):
            with self.subTest(merge=merge, src=src, dst=dst):
                ws.Cells.Clear()
                ws.Range("A1:D6").Value = [[r * 10 + c for c in range(1, 5)] for r in range(1, 7)]
                ws.Range("G1:I2").Value = [[7, 8, 9], [17, 18, 19]]
                ws.Range(merge).Merge()
                if refused:
                    with self.assertRaises(YcError):
                        ws.Range(src).Copy(Destination=ws.Range(dst))
                    self.assertEqual(ws.Range("C3").Value, 33)
                    continue
                ws.Range(src).Copy(Destination=ws.Range(dst))
                first = ws.Range(merge).Cells(1, 1)
                self.assertTrue(first.MergeCells)
                self.assertEqual(ws.Range(merge).MergeArea.Address, ws.Range(merge).Address)
                self.assertEqual(first.Value, ws.Range(merge).Cells(1, 1).Value)
        ws.Cells.Clear()
        ws.Range("A1:D6").Value = [[r * 10 + c for c in range(1, 5)] for r in range(1, 7)]
        ws.Range("G1:H2").Value = [[7, 8], [17, 18]]
        ws.Range("A4:B6").Merge()
        ws.Range("G1:H2").Copy(Destination=ws.Range("3:4"))
        self.assertEqual([ws.Range(a).Value for a in ("A3", "B3", "C3", "D3", "A4", "C4", "D4", "E4")], [7, 8, 7, 8, 41, 17, 18, 17])

    def test_a_run_of_dates_months_apart_fills_by_months_beside_other_cells(self):
        # Excel 16 (measured 2026-12-04, data_diff seed 907): Jan 5, Feb 5, AAPL filled up gives Nov 5, Dec 5; down,
        # Mar 5, Apr 5 (a fit of the days gave Nov 4 and Mar 8)
        ws = self.ws
        for dst, rows, want in (("G2:G10", (2, 3, 4, 5, 6), [None, 45966, 45996, "AAPL", None]),
                                ("G7:G15", (10, 11, 12, 13, 14), [None, 46086, 46117, "AAPL", None])):
            with self.subTest(dst=dst):
                ws.Cells.Clear()
                ws.Range("G7").Value = "1/5/2026"
                ws.Range("G8").Value = "2/5/2026"
                ws.Range("G9").Value = "AAPL"
                ws.Range("G7:G10").AutoFill(ws.Range(dst), 0)
                self.assertEqual([ws.Range(f"G{r}").Value2 for r in rows], want)

    def test_a_sort_of_one_line_refuses_the_merged_cells_it_cuts(self):
        # Excel 16 (measured 2026-12-04, macro_diff seed 433): merged cells a sort would split are refused even when the
        # list left is one line (B6:E8 with a header over A7:D7 merged, B6:E6 over A6:B6)
        from yc.errors import YcError

        ws = self.ws
        for merge, rng, header in (("A7:D7", "B6:E8", 1), ("A6:B6", "B6:E6", 2), ("C2:D2", "B1:D2", 1)):
            with self.subTest(merge=merge, rng=rng):
                ws.Cells.Clear()
                ws.Range("A1:D6").Value = [[r * 10 + c for c in range(1, 5)] for r in range(1, 7)]
                ws.Range(merge).Merge()
                with self.assertRaises(YcError):
                    ws.Range(rng).Sort(Key1=ws.Range(rng).Cells(1, 1), Order1=1, Header=header)

    def test_line_and_fill_commands_gray_where_excel_grays_them(self):
        # Excel 16 (measured through ExecuteMso 2026-12-05, data_diff seed 910): whole rows gray Insert / Delete Sheet
        # Columns, whole columns Insert / Delete Sheet Rows, the whole sheet all four; Fill Right from column A and
        # Fill Down from row 1 have nothing to fill from. Delete Sheet Columns over rows 2:3 emptied the sheet
        from yc import ui

        ws = self.ws
        ws.Range("A1:D3").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2, 40]]
        cases = (("2:3", {"InsertColumns", "DeleteColumns"}), ("2:2,4:4", {"InsertColumns", "DeleteColumns"}),
                 ("B:C", {"InsertRows", "DeleteRows"}), ("A:XFD", {"InsertColumns", "DeleteColumns", "InsertRows", "DeleteRows"}),
                 ("A1:A2", {"FillRight"}), ("A1:D1", {"FillDown"}), ("B2:C3", set()))
        watched = {"InsertColumns", "DeleteColumns", "InsertRows", "DeleteRows", "FillRight", "FillDown"}
        for sel, grayed in cases:
            with self.subTest(sel=sel):
                ws.Range(sel).Select()
                time.sleep(0.2)  # (the state follows the selection at the next frame)
                enabled = {c["id"]: c["enabled"] for c in ui.commands() if c["id"] in watched}
                self.assertEqual(grayed, {k for k, v in enabled.items() if not v})
        ws.Range("2:3").Select()
        time.sleep(0.2)
        self.assertFalse(ui.command("DeleteColumns"))
        self.assertEqual("Name", ws.Range("A1").Value)

    def test_ctrl_shift_plus_on_a_tables_header_opens_the_insert_dialog(self):
        # Excel 16 (measured by keys 2026-12-05, key_diff seed 7913): Shift+Space on a table's header row selects it,
        # and Ctrl+Shift+= takes it as cells, the Insert dialog waiting; Ctrl+- there does nothing. YCGrid did nothing
        from yc import _conn, ui

        ws = self.ws
        ws.Range("A1:D3").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2, 40]]
        ws.ListObjects.Add(1, ws.Range("A1:D3"), None, 1)
        ws.Range("B1").Select()
        _conn.current().request("ui.input", {"timeout_ms": 15000, "script": "m:2,2|w:2|k:s-Space|w:2|k:c-s-Equal|w:5"}, timeout=30)
        self.assertEqual(8, ui.state().get("dialog"))  # Insert (cells)
        _conn.current().request("ui.input", {"timeout_ms": 15000, "script": "k:Escape|w:3"}, timeout=30)
        self.assertEqual("Name", ws.Range("A1").Value)

    def test_increase_decimal_reads_the_active_cell_not_the_one_before_it(self):
        # Excel 16 (measured through ExecuteMso 2026-12-06, data_diff seed 913): B2,D4 with B2 hidden by a filter, after
        # C3 (2.25) was active, gives D4 0.0. A hidden active cell isn't drawn, and the text C3 showed (two decimals)
        # was taken for it: 0.000
        from yc import ui

        ws = self.ws
        ws.Range("A1:D4").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2.25, 45], ["TSMC", 30, 3, 90]]
        ws.Range("A1:D4").AutoFilter(2, ">15")
        ws.Range("C3").Select()
        time.sleep(0.3)  # (C3 drawn as the active cell)
        ui.state()
        ws.Range("B2,D4").Select()
        self.assertTrue(ui.command("DecimalIncrease"))
        time.sleep(0.3)
        ui.state()
        self.assertEqual("0.0", ws.Range("D4").NumberFormat)
        ws.AutoFilterMode = False

    def test_fill_left_over_areas_of_one_shape_leaves_the_rows_a_filter_hides(self):
        # Excel 16 (measured through ExecuteMso 2026-12-06, data_diff seed 913): A1:A2,C1:C2 filled left takes column C
        # into A, and row 2, filtered out, keeps AAPL; YCGrid wrote 1.5 there
        from yc import ui

        ws = self.ws
        ws.Range("A1:D4").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2.25, 45], ["TSMC", 30, 3, 90]]
        ws.Range("A1:D4").AutoFilter(2, ">15")
        ws.Range("A1:A2,C1:C2").Select()
        time.sleep(0.2)
        self.assertTrue(ui.command("FillLeft"))
        time.sleep(0.3)
        ui.state()
        self.assertEqual(["Price", "AAPL"], [ws.Range("A1").Value, ws.Range("A2").Value])
        ws.AutoFilterMode = False

    def test_insert_sheet_rows_over_several_areas_inserts_at_each(self):
        # Excel 16 (measured through ExecuteMso 2026-12-06, data_diff seed 913): lines next to each other are inserted at
        # their own places, lines that overlap take the first up to the next, areas whose cells overlap do nothing.
        # YCGrid joined them into one span
        from yc import excel, ui

        rows = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 15], ["MSFT", 20, 2.25, 45], ["TSMC", 30, 3, 90]]
        for sel, cmd, want in (("A1:A2,C3:C4", "InsertRows", [None, None, "Name", "AAPL", None, None, "MSFT"]),
                               ("A1:A2,C2:C3", "InsertRows", [None, "Name", None, None, "AAPL", "MSFT", "TSMC"]),
                               ("A2:A3,A3:A4", "InsertRows", ["Name", "AAPL", "MSFT", "TSMC", None, None, None])):
            with self.subTest(sel=sel):
                ws = excel.Worksheets.Add(After=excel.Worksheets(excel.Worksheets.Count))
                ws.Range("A1:D4").Value = rows
                ws.Range(sel).Select()
                time.sleep(0.2)
                ui.command(cmd)
                time.sleep(0.3)
                ui.state()
                self.assertEqual(want, [ws.Cells(r, 1).Value for r in range(1, 8)])
        ws = excel.Worksheets.Add(After=excel.Worksheets(excel.Worksheets.Count))
        ws.Range("A1:D4").Value = rows
        ws.Range("A1:B1,C1:D1").Select()
        time.sleep(0.2)
        ui.command("InsertColumns")
        time.sleep(0.3)
        ui.state()
        self.assertEqual([None, None, "Name", "Qty", None, None, "Price"], [ws.Cells(1, c).Value for c in range(1, 8)])

    def test_a_merged_cell_cut_by_keys_onto_its_own_place_moves(self):
        # Excel 16 (Range.Cut measured 2026-12-06; basics seq651700): H8:L14 merged, Ctrl+X, J2, Ctrl+V moves it to J2:N8.
        # YCGrid's paste took the merged cell being cut for one in the way: "We can't do that to a merged cell."
        from yc import ui

        ws = self.ws
        ws.Range("H8").Value = "x"
        ws.Range("H8:L14").Merge()
        ws.Range("H8:L14").Select()
        time.sleep(0.2)
        n = len(ui.errors() or [])
        self.keys("k:c-X|w:2|g:J2|w:2|k:c-V")
        self.assertEqual([], [e.get("text", "") for e in (ui.errors() or [])[n:]])
        self.assertEqual(("x", None), (ws.Range("J2").Value, ws.Range("H8").Value))
        self.assertEqual("$J$2:$N$8", ws.Range("J2").MergeArea.Address)

    def test_merge_across_whole_columns_replaces_their_merged_cell(self):
        # Excel 16 (measured 2026-12-06, macro_diff seed 470): A:B merged, then Range("A:B").Merge(True) merges the used
        # rows only, row 1 on an empty sheet: A1:B1, A2 no longer merged. YCGrid grew the cut range back over the
        # merged columns and merged every row
        from yc import excel

        ws = self.ws
        ws.Range("A:B").Merge()
        ws.Range("A:B").Merge(True)
        self.assertEqual("$A$1:$B$1", ws.Range("A1").MergeArea.Address)
        self.assertFalse(ws.Range("A2").MergeCells)
        # one that stops short of the last row is used down to its end: every row to 10 (measured)
        ws.Range("D5").Value = 1
        ws.Range("D1:E10").Merge()
        ws.Range("D:E").Merge(True)
        self.assertEqual("$D$2:$E$2", ws.Range("D2").MergeArea.Address)
        self.assertFalse(ws.Range("D11").MergeCells)

    def test_whole_columns_have_no_top_or_bottom_edge_to_set(self):
        # Excel 16 (measured 2026-12-06, macro_diff seed 473): Range("B:C").Borders(xlEdgeBottom) leaves B1048576's
        # bottom empty, so FillUp over B:C copies no line up; the left edge is set, and a few rows' bottom at the sheet's end
        from yc import excel

        ws = self.ws
        ws.Range("B:C").Borders(excel.xlEdgeBottom).LineStyle = excel.xlContinuous
        ws.Range("B:C").Borders(excel.xlEdgeTop).LineStyle = excel.xlContinuous
        ws.Range("B:C").Borders(excel.xlEdgeLeft).LineStyle = excel.xlContinuous
        ws.Range("2:3").Borders(excel.xlEdgeRight).LineStyle = excel.xlContinuous
        self.assertEqual(excel.xlNone, ws.Range("B1048576").Borders(excel.xlEdgeBottom).LineStyle)
        self.assertEqual(excel.xlNone, ws.Range("B1").Borders(excel.xlEdgeTop).LineStyle)
        self.assertEqual(excel.xlNone, ws.Range("XFD2").Borders(excel.xlEdgeRight).LineStyle)
        self.assertEqual(excel.xlContinuous, ws.Range("B5").Borders(excel.xlEdgeLeft).LineStyle)
        ws.Range("B:C").FillUp()
        self.assertEqual(excel.xlNone, ws.Range("B1").Borders(excel.xlEdgeBottom).LineStyle)
        ws.Range("E1048570:F1048576").Borders(excel.xlEdgeBottom).LineStyle = excel.xlContinuous  # a few rows: their own
        self.assertEqual(excel.xlContinuous, ws.Range("E1048576").Borders(excel.xlEdgeBottom).LineStyle)

    def test_the_selection_takes_in_a_merged_cell_an_insert_moved_under_it(self):
        # Excel 16 (measured 2026-12-06, macro_diff seed 473): the selection keeps its address after Columns("B").Insert
        # and takes in the merged B6:C7, now C6:D7, under it: D:D is C:D, and E:E beside A6:D7 inserted at A:D is E:H
        from yc import excel

        ws = self.ws
        ws.Range("B6:C7").Merge()
        ws.Range("D:D").Select()
        ws.Columns("B").Insert()
        self.assertEqual("$C:$D", excel.Selection.Address)
        ws.Range("B5").Select()
        ws.Columns("B:C").Insert()
        self.assertEqual("$B$5", excel.Selection.Address)
        ws.Range("D6").Select()  # the merged cell is E6:F7 now, D6:E7 after column A goes
        ws.Columns("A").Delete()
        self.assertEqual("$D$6:$E$7", excel.Selection.Address)

    def test_whole_columns_copied_over_part_of_a_merged_cell_paste_around_it(self):
        # Excel 16 (measured 2026-12-06, macro_diff seed 475): D:E copied to F1 beside D2:F4 merged pastes every cell
        # but F2:F4, and the merged cell keeps its value; YCGrid refused ("We can't do that to a merged cell"). A block
        # (D1:E6) is still refused
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"],
                                   ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
        ws.Range("E2:E6").Formula = "=B2*2"
        ws.Range("D2:F4").Merge()
        ws.Range("D:E").Copy(Destination=ws.Range("F1"))
        self.assertEqual(("h4", "z", "=D5*2", None), (ws.Range("F1").Value, ws.Range("F5").Value, ws.Range("G5").Formula or None,
                                                      ws.Range("G2").Value))
        self.assertEqual(("$D$2:$F$4", "x"), (ws.Range("F2").MergeArea.Address, ws.Range("D2").Value))
        with self.assertRaises(Exception):
            ws.Range("D1:E6").Copy(Destination=ws.Range("F1"))

    def test_whole_columns_that_cut_a_merged_cell_leave_its_part_at_the_destination_alone(self):
        # Excel 16 (measured 2026-12-06, macro_diff L338 / L342): D:E copied to H1 (or H:I) with D2:F4 or C2:E4 merged
        # pastes everything but H2:I4, which keep their values and fill; YCGrid pasted the merged cell's value and fill
        # there, unmerged. Whole rows already did so; a block (D1:E6) still pastes the part merged
        ws = self.ws
        for merged, to in (("D2:F4", "H1"), ("C2:E4", "H1"), ("D2:F4", "H:I")):
            with self.subTest(merged=merged, to=to):
                ws.Cells.Clear()
                ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None], ["c", 2, None, "y"],
                                           ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
                ws.Range("H2:I4").Value = "keep"
                ws.Range("H3").Interior.Color = 65535
                ws.Range(merged).Cells(1, 1).Interior.Color = 255
                ws.Range(merged).Merge()
                ws.Range("D:E").Copy(Destination=ws.Range(to))
                self.assertEqual(["keep"] * 6, [ws.Range(a).Value for a in ("H2", "I2", "H3", "I3", "H4", "I4")])
                self.assertEqual((65535, "$H$2"), (ws.Range("H3").Interior.Color, ws.Range("H2").MergeArea.Address))
                self.assertEqual(("h4", "z"), (ws.Range("H1").Value, ws.Range("H5").Value))
        ws.Cells.Clear()
        ws.Range("D2").Value = "x"
        ws.Range("D2:F4").Merge()
        ws.Range("D1:E6").Copy(Destination=ws.Range("H1"))
        self.assertEqual(("$H$2:$I$4", "x"), (ws.Range("H2").MergeArea.Address, ws.Range("H2").Value))

    def test_a_click_that_ends_a_refused_entry_leaves_the_cell_selected(self):
        # Excel 16 (measured by keys 2026-12-06, key_diff seed 7923): 7 typed in D3 of {=A1:A4*2} in D1:D4, then a click
        # on F2, says "You can't change part of an array" and keeps D3 edited and selected; YCGrid selected F2
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:A4").Value = [[1], [3], [5], [7]]
        ws.Range("D1:D4").FormulaArray = "=A1:A4*2"
        ws.Range("D3").Select()
        time.sleep(0.2)
        x0, y0, x1, y1 = ui.cell_rect("F2")
        x, y = int((x0 + x1) / 2), int((y0 + y1) / 2)
        self.keys(f"t:7|w:2|m:{x},{y}|w:2|c:{x},{y}|w:4")
        self.assertEqual("$D$3", excel.Selection.Address())
        self.keys("k:Escape|w:3")
        self.assertEqual(("$D$3", 10), (excel.Selection.Address(), ws.Range("D3").Value))

    def test_a_header_click_that_ends_a_refused_entry_leaves_the_cell_selected(self):
        # Excel 16 (measured by keys 2026-12-08, key_diff seed 7955): 7 typed in D3 of {=A1:A4*2} in D1:D4, then a click
        # on column F's header or row 2's, keeps D3 edited and selected, as a click on a cell does; YCGrid selected F:F
        from yc import excel, ui

        ws = self.ws
        ws.Range("A1:A4").Value = [[1], [3], [5], [7]]
        ws.Range("D1:D4").FormulaArray = "=A1:A4*2"
        for where in ("col", "row"):
            with self.subTest(where=where):
                ws.Range("D3").Select()
                time.sleep(0.2)
                if where == "col":
                    x0, y0, x1, _ = ui.cell_rect("F1")
                    x, y = int((x0 + x1) / 2), int(y0 - 8)
                else:
                    x0, y0, _, y1 = ui.cell_rect("A2")
                    x, y = int(x0 - 8), int((y0 + y1) / 2)
                self.keys(f"t:7|w:2|m:{x},{y}|w:2|c:{x},{y}|w:4")
                self.assertEqual("$D$3", excel.Selection.Address())
                self.keys("k:Escape|w:3|k:Escape|w:3")
                self.assertEqual(("$D$3", 10), (excel.Selection.Address(), ws.Range("D3").Value))

    def test_a_bigger_font_grows_no_row_a_merged_cell_fills(self):
        # Excel 16 (measured 2026-12-08, data_diff seed 930): B3:C4 merged, then Font.Size = 16 over B2:B5 grows rows 2
        # and 5 and leaves rows 3:4 at the standard height; YCGrid grew them too, and kept them grown after Cells.Clear
        from yc import ui

        ws = self.ws
        for how in ("python", "ribbon"):
            with self.subTest(how=how):
                ws.Cells.Clear()
                ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None],
                                           ["c", 2, None, "y"], ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
                ws.Range("B3:C4").Merge()
                if how == "python":
                    ws.Range("B2:B5").Font.Size = 16
                else:
                    ws.Range("B2:B5").Select()
                    for _ in range(6):
                        if ws.Range("B2").Font.Size >= 16:
                            break
                        ui.command("FontSizeIncrease")
                        ui.state()
                    self.assertEqual(16, ws.Range("B2").Font.Size)
                std = ws.Rows(1).RowHeight  # (untouched: the standard height)
                self.assertEqual([std, std], [ws.Rows(3).RowHeight, ws.Rows(4).RowHeight])
                self.assertGreater(ws.Rows(2).RowHeight, std)
                self.assertGreater(ws.Rows(5).RowHeight, std)
                ws.Range("B3:C4").UnMerge()

    def test_a_row_a_bigger_font_grew_over_empty_cells_fits_again(self):
        # Excel 16 (measured 2026-12-08, data_diff seed 930): Font.Size = 16 on the empty E5:F6 grows row 5; Clear,
        # ClearFormats or Font.Size = 11 gives it the standard height back, ClearFormats on E5 alone keeps it (F5's
        # font); YCGrid kept every such row grown, and the rows then counted in the sheet's last cell
        from yc import ui

        ws = self.ws
        std = ws.Rows(1).RowHeight
        for how in ("Clear", "ClearFormats", "size", "ribbon", "E5 only"):
            with self.subTest(how=how):
                ws.Range("E5:F6").Font.Size = 16
                self.assertGreater(ws.Rows(5).RowHeight, std)
                if how == "Clear":
                    ws.Range("E5:F6").Clear()
                elif how == "ClearFormats":
                    ws.Range("E5:F6").ClearFormats()
                elif how == "size":
                    ws.Range("E5:F6").Font.Size = 11
                elif how == "ribbon":
                    ws.Range("E5:F6").Select()
                    ui.command("ClearFormats")
                    ui.state()
                else:
                    ws.Range("E5").ClearFormats()
                    self.assertGreater(ws.Rows(5).RowHeight, std)
                    ws.Range("F5:F6").ClearFormats()
                self.assertEqual(std, ws.Rows(5).RowHeight)

    def test_shift_click_on_a_column_that_cuts_the_active_merged_cell_moves_it_under(self):
        # Excel 16 (measured by keys 2026-12-09, key_diff seed 7958): D4,7:7 and B3:C4 merged with B3 active, then
        # Shift+click on column B's header: D4,7:7,B:B with B5 active; YCGrid moved it only when every area was lines
        from yc import excel, ui

        ws = self.ws
        ws.Range("B3:C4").Merge()
        ws.Range("D4,7:7,B3:C4").Select()
        ws.Range("B3").Activate()
        ui.state()
        x0, y0, x1, _ = ui.cell_rect("B1")
        x, y = int((x0 + x1) / 2), int(y0 - 8)
        self.keys(f"m:{x},{y}|w:3|H:shift|c:{x},{y}|w:2|h:|w:4")
        self.assertEqual(("$D$4,$7:$7,$B:$B", "$B$5"), (excel.Selection.Address(), excel.ActiveCell.Address))
        ws.Range("B3:C4").UnMerge()

    def test_autosum_over_a_cell_and_a_whole_column_writes_the_active_cells_total(self):
        # Excel 16 (measured by keys and through ExecuteMso 2026-12-09, key_diff seed 7958): F2,D:D with 7 in D1 and D2
        # active writes =SUM(D1) in D2 and nothing in D1048576 (D:D alone writes its total there); with D5 filled and
        # D6 active =SUM(D1:D5) in D6
        from yc import excel, ui

        ws = self.ws
        for filled, active, want in ((["D1"], "D2", "=SUM(D1)"), (["D5"], "D6", "=SUM(D1:D5)")):
            with self.subTest(active=active):
                ws.Cells.Clear()
                ws.Range("E2").Value = 4
                for a in filled:
                    ws.Range(a).Value = 7
                excel.Union(ws.Range("F2"), ws.Range("D:D")).Select()
                ws.Range(active).Activate()
                ui.command("AutoSum")
                ui.state()
                self.assertEqual(want, ws.Range(active).Formula)
                self.assertEqual("=SUM(E2)", ws.Range("F2").Formula)
                self.assertEqual("", ws.Range("D1048576").Formula)

    def test_enter_and_tab_leave_a_hidden_active_cell_within_a_selection(self):
        # Excel 16 (measured by keys 2026-12-09, key_diff seed 7961): with row 4 hidden and D4 active in column D or the
        # whole sheet, Enter, Tab and Shift+Enter leave D4 active; YCGrid moved within the selection
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = 1
        ws.Rows(4).Hidden = True
        for sel, key in (("D:D", "Enter"), ("D:D", "Tab"), ("A:XFD", "s-Enter")):
            with self.subTest(sel=sel, key=key):
                ws.Range(sel).Select()
                ws.Range("D4").Activate()
                self.keys(f"k:{key}|w:3")
                self.assertEqual("$D$4", excel.ActiveCell.Address)
        ws.Rows(4).Hidden = False

    def test_shift_arrows_grow_a_whole_column_over_the_merged_cell_it_cuts_first(self):
        # Excel 16 (measured by keys 2026-12-09, key_diff seed 7962): B3:C4 merged, column B selected; Shift+Right from
        # B1 gives B:D, Shift+Up from B2 B:C; YCGrid moved the edge of B:B first (B:C, B:B)
        from yc import excel

        ws = self.ws
        ws.Range("B3:C4").Merge()
        for active, key, want in (("B1", "s-RightArrow", "$B:$D"), ("B2", "s-UpArrow", "$B:$C"), ("B1", "s-LeftArrow", "$A:$C")):
            with self.subTest(active=active, key=key):
                ws.Range("B:B").Select()
                ws.Range(active).Activate()
                self.keys(f"k:{key}|w:3")
                self.assertEqual(want, excel.Selection.Address())
        ws.Range("B3:C4").UnMerge()

    def test_shift_enter_from_a_tables_first_row_skips_hidden_columns(self):
        # Excel 16 (measured by keys 2026-12-09, key_diff seed 7963): a table in A1:D6, Shift+Enter from C1 with B hidden
        # goes to A6, from B2 with A hidden to D6; YCGrid went to the hidden column's last row
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 1], ["MSFT", 20, 2.25, 2],
                                   ["TSMC", 30, 3, 3], ["NVDA", 40, 4.75, 4], ["AMZN", 50, 5, 5]]
        ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
        for hide, start, want in ((2, "C1", "$A$6"), (1, "B2", "$D$6")):
            with self.subTest(start=start):
                ws.Columns(hide).Hidden = True
                ws.Range(start).Select()
                self.keys("k:s-Enter|w:3")
                self.assertEqual(want, excel.ActiveCell.Address)
                ws.Columns(hide).Hidden = False

    def test_ctrl_click_on_a_selected_cell_while_pointing_takes_it_out(self):
        # Excel 16 (measured by clicks 2026-12-09, key_diff seed 7964): columns D:F selected, =sum( typed in D1, a click
        # on B3 and a Ctrl+click on D5: D5 leaves the selection and the formula is =SUM(B3); YCGrid wrote =SUM(B3,D5)
        from yc import excel, ui

        ws = self.ws
        ws.Range("B3").Value = 5
        ws.Range("D5").Value = 11
        ws.Range("D:F").Select()
        ws.Range("D1").Activate()
        b3, d5 = ui.cell_rect("B3"), ui.cell_rect("D5")
        at = lambda r: f"{int((r[0] + r[2]) / 2)},{int((r[1] + r[3]) / 2)}"
        self.keys(f"t:=|t:s|t:u|t:m|t:(|w:2|m:{at(b3)}|w:2|c:{at(b3)}|w:3|m:{at(d5)}|w:2|H:ctrl|c:{at(d5)}|w:2|h:|w:2|t:)|k:Enter|w:4")
        self.assertEqual("=SUM(B3)", ws.Range("D1").Formula)
        self.assertEqual("$D$6:$F$1048576,$E$5:$F$5,$D$1:$F$4", excel.Selection.Address())

    def test_shift_tab_from_a_tables_first_shown_column_wraps(self):
        # Excel 16 (measured by keys 2026-12-09, key_diff seed 7961): a table in A1:D6 with column A hidden, Shift+Tab
        # from B1 goes to D6 and from B6 to D5, as from A1 and A6 when A is shown; YCGrid stayed in B
        from yc import excel

        ws = self.ws
        ws.Range("A1:D6").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 1], ["MSFT", 20, 2.25, 2],
                                   ["TSMC", 30, 3, 3], ["NVDA", 40, 4.75, 4], ["AMZN", 50, 5, 5]]
        ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
        ws.Columns(1).Hidden = True
        for start, want in (("B1", "$D$6"), ("B6", "$D$5")):
            with self.subTest(start=start):
                ws.Range(start).Select()
                self.keys("k:s-Tab|w:3")
                self.assertEqual(want, excel.ActiveCell.Address)
        ws.Columns(1).Hidden = False

    def test_ctrl_enter_over_a_whole_column_of_a_table_grows_it(self):
        # Excel 16 (measured by keys 2026-12-09, key_diff seed 7960): F2, Ctrl+Enter over column B of a table in A1:D6
        # writes the header's text down the column and grows the table with it, its calculated column too; YCGrid's
        # path for large selections wrote the cells and grew nothing (B1:B20 grew)
        from yc import excel

        ws = self.ws
        ws.Range("A1:C6").Value = [["Name", "Qty", "Price"], ["AAPL", 10, 1.5], ["MSFT", 20, 2.25], ["TSMC", 30, 3],
                                   ["NVDA", 40, 4.75], ["AMZN", 50, 5]]
        ws.Range("D1").Value = "Total"
        t = ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
        ws.Range("D2").Formula = "=B2*C2"
        ws.Range("B:B").Select()
        ws.Range("B1").Activate()
        self.keys("k:F2|w:2|k:c-Enter|w:6")
        self.assertEqual("Qty", ws.Range("B7").Value)
        self.assertEqual("$A:$D", t.Range.Address())
        self.assertEqual("=B9*C9", ws.Range("D9").Formula)

    def test_a_row_a_font_grew_fits_again_when_its_table_is_deleted(self):
        # a row sizes itself as Excel's does: a table with a bigger font in B2 deleted with its cells (ListObject.Delete)
        # leaves row 2 the standard height; YCGrid kept it grown, read it as sized by hand later, and Cells.Clear kept it
        from yc import ui

        ws = self.ws
        std = ws.Rows(1).RowHeight
        ws.Range("A1:D3").Value = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, 1], ["MSFT", 20, 2.25, 2]]
        t = ws.ListObjects.Add(1, ws.Range("A1:D3"), None, 1)
        ws.Range("B2").Select()
        ui.command("FontSizeIncrease")
        ui.state()
        self.assertGreater(ws.Rows(2).RowHeight, std)
        t.Delete()
        self.assertEqual(std, ws.Rows(2).RowHeight)

    def test_rows_a_whole_column_font_grew_fit_again_after_a_clear(self):
        # Excel 16 (measured 2026-12-08, data_diff seed 930): A1:D6 filled, Font.Size = 16 on columns B:C grows the rows,
        # and Cells.Clear gives them the standard height back; YCGrid read the grown rows as sized by hand and kept them,
        # and they counted in the sheet's last cell
        from yc import ui

        ws = self.ws
        std = ws.Rows(1).RowHeight
        for how in ("python", "ribbon"):
            with self.subTest(how=how):
                ws.Range("A1:D6").Value = [["h1", "h2", "h3", "h4"], ["b", 3, 1.5, "x"], ["a", 1, 2.5, None],
                                           ["c", 2, None, "y"], ["a", 5, 4.5, "z"], ["d", 4, 5.5, "x"]]
                if how == "python":
                    ws.Columns("B:C").Font.Size = 16
                else:
                    ws.Columns("B:C").Select()
                    for _ in range(6):
                        if ws.Range("B2").Font.Size >= 16:
                            break
                        ui.command("FontSizeIncrease")
                        ui.state()
                self.assertGreater(ws.Rows(2).RowHeight, std)
                self.assertGreater(ws.Rows(4).RowHeight, std)  # (C4 is empty)
                ws.Cells.Clear()
                self.assertEqual([std] * 6, [ws.Rows(r).RowHeight for r in range(1, 7)])

    def test_autosum_leaves_out_a_leading_label_but_not_an_error_or_a_logical(self):
        # Excel 16 (measured through ExecuteMso 2026-12-06, key_diff seed 7922): #N/A, =1/0 or TRUE in B4 of B4:C4 is
        # summed, =SUM(B4:C4) in D4; YCGrid took every cell that isn't a number for a label and wrote =SUM(C4)
        from yc import ui

        ws = self.ws
        for v in ("=NA()", "TRUE"):
            with self.subTest(v=v):
                ws.Range("B4:E4").Clear()
                ws.Range("B4").Formula = v
                ws.Range("C4").Value = 5
                ws.Range("B4:C4").Select()
                time.sleep(0.2)
                ui.command("AutoSum")
                time.sleep(0.3)
                ui.state()
                self.assertEqual("=SUM(B4:C4)", ws.Range("D4").Formula)


class PlotInputsTest(unittest.TestCase):
    """What a plot is given never ends YCGrid: a histogram over a NaN (f12-8), a printf format or a colormap (f14-1, f14-2)."""

    def test_a_histogram_over_a_missing_value_draws(self):
        from yc import plot, ui

        proc = yc.launch(hidden=True, exe=EXE, lang="en", size=(1600, 1000))  # (a window large enough to draw the plot)
        try:
            yc.connect(target=proc.pid)
            # f14-12: a price that didn't move, one value, one far outlier
            for data in ([1, 2, float("nan")], [1, 2, float("inf"), 3], [5, 5, 5], [5.0] * 1000, [5.0], [0.1 * i for i in range(1000)] + [1e300]):
                f = plot.figure("hist")
                f[0].hist(data, bins="scott")
                # f14-3: a heatmap with an infinity, or values spanning past 1.8e308
                f[0].heatmap([[float("inf"), float("-inf"), 1.0]])
                f[0].heatmap([[1e308, -1e308, 1.0]])
                f[0].surface([1, 2], [1, 2], [[1e308, -1e308], [1.0, 2.0]])
                time.sleep(1)
                yc._conn.current().request("ui.input", {"script": "w:10", "timeout_ms": 5000}, timeout=30)
                self.assertIsNone(proc.poll())
                self.assertTrue(ui.ping())
                f.close()
            # f14-7: a scatter big enough to be thinned (over 100,000 points) whose values span past 1.8e308
            import random

            xs = [random.random() for _ in range(200000)]
            xs[0], xs[1] = 1e308, -1e308
            f = plot.figure("scatter")
            f[0].scatter(xs, [random.random() for _ in range(200000)])
            time.sleep(2)
            yc._conn.current().request("ui.input", {"script": "w:10", "timeout_ms": 5000}, timeout=30)
            self.assertIsNone(proc.poll())
            self.assertTrue(ui.ping())
            f.close()
            # feature walks f14-1, f14-2: a fmt of "%s" and a colormap past ImPlot's ended YCGrid; Python refuses both now,
            # and the drawing doesn't take them either when they come past it
            import re

            real_fmt, real_style = plot._ONE_NUMBER_FORMAT, plot._style
            plot._ONE_NUMBER_FORMAT = re.compile(r"(?s).*")
            plot._style = lambda kw: {**real_style({k: v for k, v in kw.items() if k != "cmap"}), "cmap": 999}
            try:
                f = plot.figure("fmt")
                f[0].heatmap([[1.0, 2.0], [3.0, 4.0]], fmt="%s")
                f[0].line([1, 2, 3], [1, 2, 3], tag=True, fmt="%n")
            finally:
                plot._ONE_NUMBER_FORMAT, plot._style = real_fmt, real_style
            time.sleep(1)
            yc._conn.current().request("ui.input", {"script": "w:10", "timeout_ms": 5000}, timeout=30)
            self.assertIsNone(proc.poll())
            self.assertTrue(ui.ping())
            f.close()
            # f14-8: a NaN dock ratio asserted every frame and left the figure off the screen; a 1e9 float size froze it
            asserts = ui.state().get("imgui_asserts", 0)
            f = plot.figure("dock")
            f[0].line([1, 2], [1, 2])
            f.Dock(2, Ratio=float("nan"))
            time.sleep(1)
            yc._conn.current().request("ui.input", {"script": "w:10", "timeout_ms": 5000}, timeout=30)
            self.assertEqual(asserts, ui.state().get("imgui_asserts", 0))
            f.Float(1e9, 1e9, 1e9, 1e9)
            time.sleep(1)
            yc._conn.current().request("ui.input", {"script": "w:10", "timeout_ms": 5000}, timeout=30)
            self.assertIsNone(proc.poll())
            self.assertTrue(ui.ping())
            # f14-17: a container docked into itself, or two into each other, froze the window
            from yc.errors import YcError

            c = ui.Containers.Add("C3")
            with self.assertRaises(YcError):
                c.Dock(c)
            a, b = ui.Containers.Add("C6"), ui.Containers.Add("C7")
            a.Dock(b)
            time.sleep(0.5)
            with self.assertRaises(YcError):
                b.Dock(a)
            time.sleep(0.5)
            yc._conn.current().request("ui.input", {"script": "w:10", "timeout_ms": 5000}, timeout=30)
            self.assertIsNone(proc.poll())
            self.assertTrue(ui.ping())
            f.close()
        finally:
            proc.kill()
            proc.wait(60)

    def test_dense_shapes_and_lines_keep_the_frames_fast(self):
        """Feature walks f14-4 and f14-5: a polygon of 20,000 points froze the window (ImGui cut it into triangles at
        every frame) and a step line of millions of points was drawn whole; a long line out of order says so once."""
        import random

        from yc import plot, ui

        proc = yc.launch(hidden=True, exe=EXE, lang="en", size=(1600, 1000))
        try:
            conn = yc.connect(target=proc.pid)

            def frame_ms(figure):
                time.sleep(1.5)
                conn.request("ui.input", {"script": "w:10", "timeout_ms": 5000}, timeout=30)
                conn.request("perf.stats", {"last": 1, "reset_latency": True})
                conn.request("ui.input", {"script": "w:30", "timeout_ms": 20000}, timeout=60)
                ms = conn.request("perf.stats", {"last": 30})["frame_cpu_max_ms"]
                figure.close()
                return ms

            f = plot.figure("poly")
            f[0].polygon([random.random() for _ in range(20000)], [random.random() for _ in range(20000)])
            self.assertLess(frame_ms(f), 250)
            n = 2_000_000
            f = plot.figure("step")
            y, v = [], 0.0
            for _ in range(n):
                v += random.random() - 0.5
                y.append(v)
            f[0].step([float(i) for i in range(n)], y)
            self.assertLess(frame_ms(f), 60)
            xs = [float(i) for i in range(300000)]
            xs[5] = 0.0  # a late tick
            f = plot.figure("late")
            f[0].line(xs, y[:300000])
            frame_ms(f)
            self.assertTrue(any("drawn whole" in str(e) for e in ui.errors()), ui.errors())
        finally:
            proc.kill()
            proc.wait(60)


if __name__ == "__main__":
    unittest.main()
