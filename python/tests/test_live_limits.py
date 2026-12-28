# SPDX-License-Identifier: Apache-2.0
"""Commands over more cells than a cap once allowed, as a person runs them: each did nothing past it, without a word (feature
walk f37, 2026-12-22). Every test fails without its fix.

Run: python -m unittest tests.test_live_limits (with the bundled Python).
"""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
import time
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(os.path.dirname(__file__), "..", "..", "dist_release", "ycgrid.exe")


class LimitsTest(unittest.TestCase):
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

        self.ws = excel.Worksheets.Add()
        self.ws.Activate()

    def command(self, name):
        from yc import ui

        ui.command(name)
        self.conn.request("ui.input", {"script": "w:6", "timeout_ms": 60000}, timeout=80)
        time.sleep(0.2)

    def test_decrease_indent_takes_back_a_whole_column_and_rows(self):
        for where, cell in (("A:A", "A9"), ("20:119", "C30")):
            self.ws.Range(where).Select()
            self.command("IndentIncrease")
            self.assertEqual(self.ws.Range(cell).IndentLevel, 1, where)
            self.command("IndentDecrease")
            self.assertEqual(self.ws.Range(cell).IndentLevel, 0, where)
        # cells of which one isn't indented stay as they are, as in Excel
        self.ws.Range("B:B").Select()
        self.command("IndentIncrease")
        self.ws.Range("B:C").Select()
        self.command("IndentDecrease")
        self.assertEqual(self.ws.Range("B9").IndentLevel, 1)

    def test_a_format_of_a_million_rows_of_25_columns(self):
        self.ws.Range("B2:Z1000001").Select()
        self.command("Bold")
        self.assertTrue(self.ws.Range("C500").Font.Bold)
        self.assertTrue(self.ws.Range("Z1000001").Font.Bold)
        self.assertFalse(self.ws.Range("B1000002").Font.Bold)
        self.ws.Range("B2:Z1000001").NumberFormat = "0.00"
        self.assertEqual(self.ws.Range("C500").NumberFormat, "0.00")
        self.ws.Cells.Clear()


class FilteredListTest(unittest.TestCase):
    """The rows a filter shows, copied, written and added up as people and macros do it (feature walk f37-21, f37-22)."""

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

        self.excel = excel
        self.ws = excel.Worksheets.Add()
        self.ws.Activate()

    def keys(self, script):
        self.conn.request("ui.input", {"script": script, "timeout_ms": 20000}, timeout=30)
        time.sleep(0.2)

    def rules(self, col, rows):
        out = []
        for r in rows:
            cell = self.ws.Range(f"{col}{r}")
            try:
                dv = cell.Validation.Type
            except yc.YcError:
                dv = None
            out.append((dv, cell.FormatConditions.Count))
        return out

    def test_every_row_of_a_filtered_copy_keeps_its_rules(self):
        # Excel 16 (measured 2026-12-22 through Range.Copy): each row has them; Ctrl+C, Ctrl+V left them on the first run
        e = self.excel
        ws = self.ws
        ws.Range("A1:B9").Value = [["n", "q"]] + [[i, i % 3] for i in range(8)]
        ws.Range("B2:B9").FormatConditions.Add(e.xlCellValue, e.xlGreater, "=1").Interior.Color = 255
        ws.Range("B2:B9").Validation.Add(e.xlValidateWholeNumber, e.xlValidAlertStop, e.xlBetween, "0", "5")
        ws.Range("A1").AutoFilter(2, "<>1")
        ws.Range("A1:B9").Select()
        self.keys("w:3|k:c-C|w:3|g:H1|k:c-V|w:8")
        self.assertEqual([ws.Range(f"H{r}").Value for r in range(1, 8)], ["n", 0, 2, 3, 5, 6, None])
        want = [(None, 0)] + [(1, 1)] * 5 + [(None, 0)]
        self.assertEqual(self.rules("I", range(1, 8)), want)
        ws.Range("A1:B9").Copy(ws.Range("L1"))
        self.assertEqual(self.rules("M", range(1, 8)), want)

    def test_visible_cells_of_a_long_list_in_a_moment(self):
        # a request an area: 15 s for a copy of 2,900 runs of rows, 3 s for a value, and Sum had too many arguments
        e = self.excel
        ws = self.ws
        n = 20000
        ws.Range("A1:C1").Value = [["k", "v", "f"]]
        ws.Range(f"A2:B{n + 1}").Value = [[i, i % 7] for i in range(n)]
        ws.Range(f"C2:C{n + 1}").Formula = "=A2*2"
        ws.Range("A1").AutoFilter(2, "<3")
        shown = [i for i in range(n) if i % 7 < 3]
        visible = ws.Range(f"A2:C{n + 1}").SpecialCells(e.xlCellTypeVisible)
        t = time.time()
        visible.Copy(ws.Range("H2"))
        self.assertEqual(ws.Range("H2:J4").Value, [[0, 0, 0], [1, 1, 2], [2, 2, 4]])
        last = len(shown) + 1
        self.assertEqual(ws.Range(f"H{last}").Value, shown[-1])
        self.assertEqual(ws.Range(f"J{last}").Value, shown[-1] * 2)
        self.assertFalse(ws.Range("J5").HasFormula)  # several areas: their values, as in Excel
        self.assertIsNone(ws.Range(f"H{last + 1}").Value)
        cells = ws.Range(f"A2:A{n + 1}").SpecialCells(e.xlCellTypeVisible)
        self.assertEqual(e.Application.WorksheetFunction.Sum(cells), sum(shown))
        self.assertEqual(e.Intersect(visible, ws.Range("B:B")).Count, len(shown))
        self.assertEqual(e.Union(cells, ws.Range("E1")).Count, len(shown) + 1)
        ws.Range(f"B2:B{n + 1}").SpecialCells(e.xlCellTypeVisible).Formula = "=A2+1"
        self.assertEqual(ws.Range("B9").Formula, "=A9+1")
        self.assertEqual(ws.Range("B5").Value, 3)  # hidden: kept
        cells.Value = 5
        self.assertEqual((ws.Range("A9").Value, ws.Range("A5").Value), (5, 3))
        self.assertLess(time.time() - t, 15)

    def test_a_report_without_fields_holds_its_place(self):
        # Excel 16 (measured 2026-12-22): 18 rows of 3 columns, whose cells and rows can't be changed
        e = self.excel
        ws = self.ws
        ws.Range("A1:B3").Value = [["n", "q"], ["a", 1], ["b", 2]]
        pt = e.ActiveWorkbook.PivotCaches().Create(1, f"'{ws.Name}'!R1C1:R3C2").CreatePivotTable(ws.Range("E3"), "Empty1")
        self.assertEqual((pt.TableRange1.Address(), pt.TableRange2.Address()), ("$E$3:$G$20", "$E$3:$G$20"))
        with self.assertRaises(yc.YcError):
            ws.Range("F5").Value = 5
        ws.Range("K5").Value = 5
        pt.TableRange2.Clear()
        self.assertEqual(ws.PivotTables().Count, 0)

    def test_a_union_is_one_argument(self):
        self.ws.Range("A1:A5").Value = [[4], [9], [100], [100], [7]]
        f = self.excel.Application.WorksheetFunction
        r = self.ws.Range("A1:A2,A5")
        self.assertEqual((f.Large(r, 1), f.Small(r, 2), f.Sum(r, 1), f.Rank(7, r)), (9, 7, 21, 2))

    def test_long_formulas(self):
        # Excel 16 (measured 2026-12-22): 8,192 characters go in and 8,194 are refused; 1,500 terms ended YCGrid
        e = self.excel
        ws = self.ws
        ws.Range("A1").Formula = "=1" + "+1" * 4095
        self.assertEqual(ws.Range("A1").Value, 4096)
        with self.assertRaises(yc.YcError):
            ws.Range("A2").Formula = "=1" + "+1" * 4096
        self.assertIsNone(ws.Range("A2").Value)
        with self.assertRaises(yc.YcError):
            e.Application.Evaluate("1" + "+1" * 100000)
        n = 80000
        ws.Range(f"C1:C{n}").Value = [[i % 2] for i in range(n)]
        ws.Range("C1").Value = "n"
        ws.Range("C1").AutoFilter(1, "1")
        ones = ws.Range(f"C2:C{n}").SpecialCells(e.xlCellTypeVisible)
        self.assertEqual(ones.Areas.Count, n // 2)
        self.assertEqual(e.Application.WorksheetFunction.Sum(ones), n // 2)


class LongListTest(unittest.TestCase):
    """What a person does to a list longer than the caps YCGrid's UI had: 10,000 areas, 100,000 rows, a million cells."""

    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        cls.conn = yc.connect(target=cls.proc.pid)
        from yc import excel, ui

        cls.excel, cls.ui = excel, ui

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()

    def setUp(self):
        self.ws = self.excel.Worksheets.Add()

    def keys(self, script):
        self.conn.request("ui.input", {"script": script, "timeout_ms": 60000}, timeout=70)

    def click(self, label):
        rect = next(i["rect"] for i in self.ui.items() if i.get("label", "").split("##")[0] == label)
        x, y = int((rect[0] + rect[2]) / 2), int((rect[1] + rect[3]) / 2)
        self.keys(f"m:{x},{y}|w:2|c:{x},{y}|w:6")

    def test_every_blank_of_a_long_list_is_filled(self):
        ws, n = self.ws, 60000
        ws.Range(f"A1:A{n}").Value = [[i if i % 3 else None] for i in range(n)]
        ws.Range(f"A1:A{n}").Select()
        self.keys("w:3|k:F5|w:6|k:a-S|w:6|k:K|w:3|k:Enter|w:6")
        self.assertEqual(self.excel.Application.Selection.Areas.Count, n // 3)
        self.keys("t:x|k:c-Enter|w:5")
        self.assertEqual(self.excel.Application.WorksheetFunction.CountIf(ws.Range("A:A"), "x"), n // 3)
        self.keys("k:c-Z|w:5")
        self.assertEqual(self.excel.Application.WorksheetFunction.CountIf(ws.Range("A:A"), "x"), 0)

    def test_a_request_without_what_it_needs_is_an_error(self):
        """What an older yc or a script speaking the protocol may send (scripts/request_fuzz.py sends every request so)."""
        sheet = self.ws._id
        for method, params in (("range.get", {}), ("range.precedents", {"rect": [0, 0, 0, 0]}), ("ui.copy", {}), ("range.subtotal", {}),
                               ("view.set", {"active": [1]}), ("view.set", {"ensure_visible": "x"}),
                               ("cf.set", {"id": 1, "sheet": 999, "props": {}})):
            with self.assertRaises(yc.YcError, msg=method):
                self.conn.request(method, {"sheet": sheet, **params})
        # bytes where a text goes, as the protocol can carry them: still readable afterwards
        self.conn.request("range.set", {"sheet": sheet, "rect": [0, 0, 0, 0], "values": [[b"\xff\xfeab"]]})
        self.assertEqual(self.ws.Range("A1").Value, "\ufffd\ufffdab")
        self.assertEqual(self.ui.state()["pid"], self.proc.pid)

    def test_a_whole_empty_column_is_justified_at_once(self):
        start = time.perf_counter()
        self.ws.Range("A:A").Justify()
        self.assertLess(time.perf_counter() - start, 3)

    def test_the_smallest_font_at_the_smallest_zoom_draws(self):
        self.ws.Activate()
        self.ws.Range("A1:C5").Value = "x"
        self.ws.Range("A1:C5").Font.Size = 2
        before = self.ui.state()["imgui_asserts"]
        self.excel.ActiveWindow.Zoom = 10
        self.keys("w:5")
        self.excel.ActiveWindow.Zoom = 100
        self.assertEqual(self.ui.state()["imgui_asserts"], before)

    def test_a_name_among_thousands_is_found_by_itself(self):
        names = self.excel.ActiveWorkbook.Names
        sheet = self.ws.Name
        for i in range(2000):
            names.Add(f"px_{i}", f"='{sheet}'!$A${i + 1}")
        names.Add(f"'{sheet}'!px_7", f"='{sheet}'!$B$7")
        start = time.perf_counter()
        for i in range(300):
            self.assertEqual(names(f"PX_{i + 100}").RefersTo.split("!")[1], f"$A${i + 101}")
        self.assertLess(time.perf_counter() - start, 3)
        self.assertEqual(names("px_7").RefersTo.split("!")[1], "$B$7")  # the active sheet's own first
        self.assertEqual(self.ws.Names("px_7").RefersTo.split("!")[1], "$B$7")
        self.assertNotIn("px_9999", names)

    def test_convert_to_number_changes_every_row(self):
        ws, n = self.ws, 150000
        ws.Range(f"M1:M{n}").Value = [["'" + str(i)] for i in range(n)]
        ws.Range(f"M1:M{n}").Select()
        self.keys("w:20")
        self.click("Error Options")
        self.click("Convert to Number")
        self.assertEqual((ws.Range("M2").Value, ws.Range(f"M{n}").Value), (1, n - 1))

    def test_merging_whole_columns_asks_first(self):
        self.ws.Range("A1:B3").Value = [[1, 2], [3, 4], [5, 6]]
        self.ws.Range("A:B").Select()
        self.keys("w:3")
        self.conn.request("ui.command", {"id": "MergeCenter"})
        self.keys("w:5")
        self.assertIn("only keeps the upper-left value", self.conn.request("ui.state", {})["dialog_text"])
        self.keys("k:Escape|w:3")
        self.assertEqual(self.ws.Range("B3").Value, 6)

    def test_autofit_of_many_rows(self):
        ws, n = self.ws, 150000
        ws.Range(f"A1:B{n}").Value = [["x", i % 2] for i in range(n)]
        ws.Range(f"A{n}").Value = "a text wider than the column it is in"
        ws.Range(f"A1:A{n}").RowHeight = 40
        ws.Range(f"A1:A{n}").EntireRow.AutoFit()
        self.assertEqual((ws.Range("A1").RowHeight, ws.Range(f"A{n}").RowHeight), (15, 15))
        ws.Columns("A").AutoFit()
        self.assertGreater(ws.Columns("A").ColumnWidth, 25)
        ws.Range(f"A1:A{n}").RowHeight = 40
        ws.Range("A1:B20000").AutoFilter(2, "1")
        t = time.time()
        ws.Range("A2:A20000").SpecialCells(self.excel.xlCellTypeVisible).EntireRow.AutoFit()
        self.assertLess(time.time() - t, 10)  # 10,000 areas: 83 s, a frame each
        self.assertEqual((ws.Range("A2").RowHeight, ws.Range(f"A{n}").RowHeight), (15, 39.75))

    def test_a_copy_of_a_long_list_is_written_beside_the_screen(self):
        # Save As to .csv and .xlsx wrote a million rows in the frame, the window standing still for 2.5 s and 4.5 s
        ws, n = self.ws, 400000
        ws.Range(f"A1:D{n}").Formula = "=ROW()*1.5"
        ws.Range(f"A1:D{n}").Value = ws.Range(f"A1:D{n}").Value
        folder = tempfile.mkdtemp()
        try:
            for name in ("copy.csv", "copy.xlsx"):
                path = os.path.join(folder, name)
                self.conn.request("ui.answer_file_dialogs", {"paths": [path]})
                self.keys("w:30")
                t = time.time()
                self.keys("k:F12|w:2")
                longest, end = time.time() - t, time.time() + 60
                while time.time() < end:
                    t = time.time()
                    st = self.conn.request("ui.state", {})
                    longest = max(longest, time.time() - t)
                    if "Saved" in st["status"] and os.path.exists(path):  # (the status still says so of the copy before)
                        break
                    if st.get("dialog_text"):
                        self.keys("k:Enter|w:2")  # what the copy leaves out: go on
                    time.sleep(0.02)
                self.assertIn("Saved", self.conn.request("ui.state", {})["status"])
                self.assertGreater(os.path.getsize(path), 1000000)
                self.assertLess(longest, 0.5, name)
                self.conn.request("ui.command", {"id": "Copy"})  # its own words on the status bar
                self.keys("k:Escape|w:5")
        finally:
            shutil.rmtree(folder, ignore_errors=True)

    def test_charts_of_a_long_list_keep_the_frame_rate(self):
        # five series of 300,000 points took 0.5 s a frame, Recommended Charts 5 s to open, a treemap never ended
        ws, n = self.ws, 200000
        ws.Range("A1:D1").Value = [["a", "b", "c", "d"]]
        ws.Range(f"A2:D{n}").Formula = "=MOD(ROW()*7919,1000)/10+COLUMN()"
        ws.Range(f"A2:D{n}").Value = ws.Range(f"A2:D{n}").Value
        for chart in ("Column", "Line", "Area", "Scatter", "Bubble", "Treemap", "Waterfall"):
            ws.Range(f"A1:A{n}" if chart in ("Treemap", "Waterfall") else f"A1:D{n}").Select()
            self.conn.request("ui.command", {"id": "InsertChart" + chart})
            self.keys("w:4")
            t = time.time()
            self.keys("w:20")
            self.assertLess(time.time() - t, 20 * 0.12, chart)
            self.keys("k:c-Z|w:4")
        ws.Range(f"A2:A{n}").Formula = '="k"&MOD(ROW(),9)'  # two columns of categories: their levels
        ws.Range(f"B2:B{n}").Formula = '="s"&ROW()'
        ws.Range(f"A1:D{n}").Select()
        self.conn.request("ui.command", {"id": "InsertChartColumn"})
        self.keys("w:4")
        t = time.time()
        self.keys("w:20")
        self.assertLess(time.time() - t, 20 * 0.12, "two levels of categories")
        self.keys("k:c-Z|w:4")
        ws.Range("B5").Select()
        t = time.time()
        self.conn.request("ui.command", {"id": "RecommendedCharts"})
        self.keys("w:4|k:Escape|w:3")
        self.assertLess(time.time() - t, 3)

    def test_a_rolling_formula_down_a_long_list_keeps_the_frame_rate(self):
        # the green triangle of "omits adjacent cells" walked to the list's end for each cell shown, at every frame
        ws, n = self.ws, 400000
        ws.Range(f"D1:D{n}").Formula = "=ROW()"
        ws.Range(f"D1:D{n}").Value = ws.Range(f"D1:D{n}").Value
        ws.Range("F20:F1000").Formula = "=AVERAGE(D1:D20)"
        ws.Range("A20").Select()
        self.keys("g:A20|w:4")
        t = time.time()
        self.keys("w:20")
        self.assertLess(time.time() - t, 20 * 0.05)

    def test_a_request_takes_no_millisecond(self):
        r = self.ws.Range("A1")
        t = time.perf_counter()
        for _ in range(2000):
            r.NumberFormat
        self.assertLess(time.perf_counter() - t, 1.5)  # 2.1 s when each slept a millisecond

    def test_what_a_macro_asks_of_the_window_waits_for_no_frame_of_the_display(self):
        # Select and Selection are answered by the window, at the start of a frame: each waited for the display to take
        # one, 8 ms and 17 ms where a request to the engine takes a tenth of one
        from yc import excel

        r = self.ws.Range("B2:C3")
        t = time.perf_counter()
        for _ in range(300):
            r.Select()
            self.assertEqual(excel.Selection.Address, "$B$2:$C$3")
        self.assertLess(time.perf_counter() - t, 2.0)  # 7.5 s at 120 Hz, 15 s at 60

    def test_a_scripts_steps_keep_the_displays_pace_after_requests_to_the_window(self):
        # a frame shown for a request without the display's signal left that signal to the next frames: after forty
        # requests a script's forty steps came every 3 ms, not every 8, and two clicks of a test were a double-click
        from yc import ui

        def steps():
            t = time.perf_counter()
            self.keys("w:40")
            return time.perf_counter() - t

        before = min(steps() for _ in range(2))
        after = []
        for _ in range(2):
            for _ in range(40):
                ui.state()
                time.sleep(0.03)
            after.append(steps())
        self.assertGreater(min(after), before * 0.6)

    def test_whole_rows_after_a_cell_typed_far_away_by_mistake(self):
        # a cell typed far to the right and cleared: the used range kept it, and every whole row was 16,384 cells wide
        # for what copies or charts it. 5,000 rows were refused as too large, 200 held 500 MB
        from yc import excel, ui

        n = 6000
        self.ws.Range(f"A1:C{n}").Value = [[r, r * 2, f"t{r}"] for r in range(1, n + 1)]
        inp = lambda s: self.conn.request("ui.input", {"script": s, "timeout_ms": 60000}, timeout=80)  # noqa: E731
        for wrong in ("g:XFD3|t:x|k:Enter|g:XFD3|k:Delete", "g:XFD9|t:x|k:Enter|k:c-Z"):  # cleared, and taken back
            inp(wrong + "|w:2")
            ui.clear_errors()
            held = self.conn.request("perf.stats", {})["private_mb"]
            inp("g:2:5001|k:c-C|w:3")
            other = excel.Worksheets.Add()
            other.Activate()
            inp("g:A1|k:c-V|w:4|k:Escape")
            self.assertEqual(other.Range("C5000").Value2, "t5001", wrong)
            self.assertEqual(other.UsedRange.Address, "$A$1:$C$5000", wrong)
            self.assertEqual([e["text"] for e in ui.errors(errors_only=True)], [], wrong)
            self.assertLess(self.conn.request("perf.stats", {})["private_mb"] - held, 200, wrong)
            self.ws.Activate()
            # Ctrl+End still goes as far as that cell, as in Excel until the used range is read
            inp("g:A1|k:c-End|w:2")
            self.assertTrue(self.conn.request("ui.state", {})["active_cell"].startswith("XFD"), wrong)
        # and a chart of whole rows has the columns their cells have (200 rows were 16,384 points wide, 2 GB as a surface)
        held = self.conn.request("perf.stats", {})["private_mb"]
        inp("g:50:249|x:InsertChartSurface|w:6")
        series = self.ws.ChartObjects(1).Chart.SeriesCollection()
        self.assertEqual([f for f in (series(k).Formula for k in range(1, series.Count + 1)) if "$C$" not in f or "$D$" in f or "$XFD$" in f], [])
        self.assertLess(self.conn.request("perf.stats", {})["private_mb"] - held, 200)

    def test_python_deletes_the_rows_a_filter_shows_of_a_long_list_at_once(self):
        # a run of rows at a time, each moving every row under it: 20,000 rows took 37 s, 300,000 hours
        n = 20000
        side = lambda i: ("Buy", "Sell", "Hold")[(i * 7 + i // 3) % 3]  # noqa: E731
        self.ws.Range(f"A1:C{n + 1}").Value = [["Id", "Side", "Qty"]] + [[i, side(i), i % 100] for i in range(1, n + 1)]
        self.ws.Range("E1").Formula = f"=SUM(C2:C{n + 1})"
        self.ws.Range(f"A1:C{n + 1}").AutoFilter(2, "Buy")
        t = time.perf_counter()
        self.ws.Rows(f"2:{n + 1}").Delete()
        left = [i for i in range(1, n + 1) if side(i) != "Buy"]
        self.assertEqual(self.ws.UsedRange.Address, f"$A$1:$E${len(left) + 1}")
        self.assertLess(time.perf_counter() - t, 5.0)
        self.assertEqual([r[0] for r in self.ws.Range(f"A2:A{len(left) + 1}").Value2], left)
        self.assertEqual(self.ws.Range("E1").Value2, sum(i % 100 for i in left))
        self.assertEqual(self.ws.Range("E1").Formula, f"=SUM(C2:C{len(left) + 1})")
        self.ws.AutoFilterMode = False
        self.assertEqual(self.ws.Range(f"B{len(left) + 1}").Value2, side(left[-1]))

    def test_python_writes_to_the_rows_a_filter_shows_of_a_long_list_at_once(self):
        # a request, or a shift of every row under it, for each run of shown rows: on a list of 300,000 rows one value
        # over a column took 10 s, a row height 10 s, 200 rows deleted by their cells 20 s
        from yc import excel

        n, ws = 100000, self.ws
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        ws.Range(f"A1:C{n + 1}").Value = [["Id", "Side", "Qty"]] + [[i, side(i), i % 100] for i in range(n)]
        ws.Range(f"A1:C{n + 1}").AutoFilter(2, "Buy")
        t = time.perf_counter()
        ws.Range(f"C2:C{n + 1}").Value = 5
        ws.Range(f"D2:D{n + 1}").Formula = "=C2*2"
        ws.Rows(f"2:{n + 1}").RowHeight = 18
        ws.Range("A50:D249").Delete(excel.xlShiftUp)
        ws.Range("A1").Value2
        self.assertLess(time.perf_counter() - t, 6.0)  # 14 s
        ws.AutoFilterMode = False
        left = [i for i in range(n) if not (48 <= i <= 247 and side(i) == "Buy")]  # (row r holds Id r - 2)
        last = len(left) + 1
        self.assertEqual(ws.UsedRange.Address, f"$A$1:$D${last}")
        self.assertEqual([r[0] for r in ws.Range(f"A2:A{last}").Value2], left)
        self.assertEqual([r[0] for r in ws.Range(f"C2:C{last}").Value2], [5 if side(i) == "Buy" else i % 100 for i in left])
        self.assertEqual([r[0] for r in ws.Range(f"D2:D{last}").Value2], [10 if side(i) == "Buy" else None for i in left])
        at = next(k for k, i in enumerate(left) if i > 300 and side(i) == "Buy") + 2
        self.assertEqual(ws.Range(f"D{at}").Formula, f"=C{at}*2")
        self.assertEqual(ws.Rows(at).RowHeight, 18)
        other = next(k for k, i in enumerate(left) if i > 300 and side(i) != "Buy") + 2
        self.assertEqual(ws.Rows(other).RowHeight, ws.Rows(1).RowHeight)

    def test_a_bigger_font_and_hidden_rows_over_the_rows_a_filter_shows_of_a_long_list(self):
        # the rows a bigger font grows were sized one at a time, each moving the sizes kept after it: Increase Font Size
        # over a column of a filtered list of 300,000 rows took 135 s; Unhide Rows asked what reads hidden rows for
        # each run of them (4 s), and Hide Rows hid a row at a time (2.5 s)
        n, ws = 100000, self.ws
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        ws.Range(f"A1:C{n + 1}").Value = [["Id", "Side", "Qty"]] + [[i, side(i), i % 100] for i in range(n)]
        ws.Range(f"A1:C{n + 1}").AutoFilter(2, "Buy")
        ws.Range("E1").Formula = f"=SUBTOTAL(103,A2:A{n + 1})"
        shown = sum(side(i) == "Buy" for i in range(n))
        self.assertEqual(ws.Range("E1").Value2, shown)
        buy = next(i for i in range(500, n) if side(i) == "Buy") + 2
        sell = next(i for i in range(500, n) if side(i) != "Buy") + 2
        standard = ws.Rows(1).RowHeight
        t = time.perf_counter()
        self.keys(f"g:C3:C{n + 1}|w:2|x:FontSizeIncrease|w:4")  # (from a row the filter shows: the active cell's size is stepped)
        self.assertEqual(ws.Range(f"C{buy}").Font.Size, 12)
        self.keys("x:FontSizeIncrease|w:4")
        ws.Range("A1").Value2
        self.assertLess(time.perf_counter() - t, 6.0)  # 45 s each for these 100,000 rows
        self.assertEqual((ws.Range(f"C{buy}").Font.Size, ws.Range(f"C{sell}").Font.Size), (14, 11))
        self.assertGreater(ws.Rows(buy).RowHeight, standard)
        self.assertTrue(ws.Rows(sell).Hidden)
        self.keys("k:c-Z|w:4|k:c-Z|w:4")
        self.assertEqual((ws.Range(f"C{buy}").Font.Size, ws.Rows(buy).RowHeight), (11, standard))
        t = time.perf_counter()
        self.keys(f"g:A2:A{n + 1}|w:2|x:UnhideRows|w:4")  # (the rows the filter hides stay hidden: nothing to show)
        self.assertEqual(ws.Range("E1").Value2, shown)
        self.keys(f"g:A300:A{n - 300}|w:2|x:HideRows|w:4")
        self.assertEqual(ws.Range("E1").Value2, sum(side(i) == "Buy" for i in range(n) if not 300 <= i + 2 <= n - 300))
        self.assertLess(time.perf_counter() - t, 5.0)
        self.assertEqual((ws.Rows(buy).Hidden, ws.Rows(sell).Hidden), (True, True))
        self.keys("k:c-Z|w:4")
        self.assertEqual((ws.Rows(buy).Hidden, ws.Rows(sell).Hidden, ws.Range("E1").Value2), (False, True, shown))

    def test_the_rows_a_filter_shows_of_a_table_are_deleted_as_whole_rows_in_one_move(self):
        # Excel 16 (measured 2026-12-27 in an Excel of the probe's own: the visible rows of the filtered table A1:C9
        # deleted): the sheet's rows go, with E2, E4 and E5 beside them, and =SUM(A2:E9) in F3 is =SUM(A2:E4) in F2.
        # YCGrid took the table's cells only, a run of rows at a time: the shown rows of a long table never ended
        from yc import excel

        ws = self.ws
        ws.Range("A1:C9").Value = [["Name", "Side", "Qty"]] + [[f"n{i}", "Buy" if i % 3 else "Sell", i] for i in range(2, 10)]
        ws.Range("E1:E12").Value = [[f"e{i}"] for i in range(1, 13)]
        ws.Range("F3").Formula = "=SUM(A2:E9)"
        ws.Range("A11:C11").Value = [["under", "u", 99]]
        lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:C9"), None, excel.xlYes)
        lo.Range.AutoFilter(2, "Buy")
        self.keys("g:B2:B9|w:2|x:DeleteTableRows|w:6")
        self.assertEqual(lo.Range.Address, "$A$1:$C$4")
        self.assertEqual([r[0] for r in ws.Range("A1:A7").Value2], ["Name", "n3", "n6", "n9", None, "under", None])
        self.assertEqual([r[0] for r in ws.Range("E1:E8").Value2], ["e1", "e3", "e6", "e9", "e10", "e11", "e12", None])
        self.assertEqual(ws.Range("F2").Formula, "=SUM(A2:E4)")
        self.assertEqual([ws.Rows(r).Hidden for r in range(1, 6)], [False, True, True, True, False])
        self.keys("k:c-Z|w:4")
        self.assertEqual((lo.Range.Address, ws.Range("E5").Value2, ws.Range("F3").Formula), ("$A$1:$C$9", "e5", "=SUM(A2:E9)"))
        # and a long one: Ctrl+- over 200 of its rows took 39 s, over a column it never ended
        n, long = 60000, excel.Worksheets.Add()
        long.Activate()
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        long.Range(f"A1:C{n + 1}").Value = [["Id", "Side", "Qty"]] + [[i, side(i), i % 100] for i in range(n)]
        table = long.ListObjects.Add(excel.xlSrcRange, long.Range(f"A1:C{n + 1}"), None, excel.xlYes)
        table.Range.AutoFilter(2, "Buy")
        t = time.perf_counter()
        self.keys(f"g:A50:C249|w:2|k:c-minus|w:6|g:B300:B{n - 300}|w:2|x:DeleteTableRows|w:6")
        long.Range("A1").Value2
        self.assertLess(time.perf_counter() - t, 6.0)
        gone = lambda i: side(i) == "Buy" and (50 <= i + 2 <= 249 or 300 <= i + 2 - sum(side(k) == "Buy" for k in range(48, 248)) <= n - 300)  # noqa: E731
        left = [i for i in range(n) if not gone(i)]
        self.assertEqual(table.Range.Address, f"$A$1:$C${len(left) + 1}")
        long.AutoFilterMode = False
        table.Range.AutoFilter()
        self.assertEqual([r[0] for r in long.Range(f"A2:A{len(left) + 1}").Value2], left)

    def test_a_cell_pasted_down_its_lists_column_under_a_conditional_format(self):
        # each pasted cell made way in the rule and was taken in again, which cut the rule's range around it: a cell
        # copied and pasted over a column of 30,000 rows took 36 s, of 300,000 an hour
        from yc import excel

        n, ws = 100000, self.ws
        ws.Range(f"A1:C{n + 1}").Value = [["Id", "Qty", "Px"]] + [[i, i % 50, 1.5 + i % 9] for i in range(n)]
        ws.Range(f"A2:C{n + 1}").FormatConditions.Add(excel.xlExpression, Formula1="=$B2>40").Interior.Color = 255
        t = time.perf_counter()
        self.keys(f"g:B2|k:c-C|g:B2:B{n + 1}|k:c-V|w:3|k:Escape|w:2")
        self.assertEqual(ws.Range(f"B{n + 1}").Value2, 0)
        self.assertLess(time.perf_counter() - t, 5.0)
        rules = ws.Range(f"A2:C{n + 1}").FormatConditions
        self.assertEqual((rules.Count, rules(1).AppliesTo.Address, rules(1).Formula1), (1, f"$A$2:$C${n + 1}", "=$B2>40"))
        self.keys("k:c-Z|w:3")
        self.assertEqual((ws.Range(f"B{n + 1}").Value2, rules(1).AppliesTo.Address), ((n - 1) % 50, f"$A$2:$C${n + 1}"))
        # and where the rule doesn't hold the cells yet, it takes them in as a range
        t = time.perf_counter()
        self.keys(f"g:B2|k:c-C|g:F2:F{n + 1}|k:c-V|w:3|k:Escape|w:2")
        self.assertEqual(ws.Range(f"F{n + 1}").Value2, 0)
        self.assertLess(time.perf_counter() - t, 8.0)
        self.assertLessEqual(sum(ws.Cells.FormatConditions(k).AppliesTo.Areas.Count for k in range(1, ws.Cells.FormatConditions.Count + 1)), 4)

    def test_a_row_pasted_over_its_list_with_rules_and_over_the_rows_a_filter_shows(self):
        # a paste a row: each made the validation rules go under its row and took them in again, and asked the
        # conditional formats. A row of a list with a conditional format and a validation rule pasted over its 300,000
        # rows took 4 s; over the rows a filter shows of them it never ended (the rules were left a range for every
        # run of rows, which every later row's paste walked)
        from yc import excel

        n, ws = 100000, self.ws
        side = lambda i: ("Buy", "Sell")[i % 5 in (2, 4)]  # noqa: E731
        ws.Range(f"A1:D{n + 1}").Value = [["Id", "Side", "Qty", "Px"]] + [[i, side(i), i % 50, 1.5 + i % 9] for i in range(n)]
        ws.Range(f"A2:D{n + 1}").FormatConditions.Add(excel.xlExpression, Formula1="=$C2>40").Interior.Color = 255
        ws.Range(f"B2:B{n + 1}").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "Buy,Sell")
        rules = ws.Cells.FormatConditions
        t = time.perf_counter()
        self.keys(f"g:B2:D2|k:c-C|g:B3:D{n + 1}|k:c-V|w:3|k:Escape|w:2")  # every row
        self.assertEqual(ws.Range(f"C{n + 1}").Value2, 0)
        self.assertLess(time.perf_counter() - t, 5.0)
        self.assertEqual((rules.Count, rules(1).AppliesTo.Address, rules(1).Formula1), (1, f"$A$2:$D${n + 1}", "=$C2>40"))
        self.assertEqual(ws.Range(f"B{n + 1}").Validation.Type, excel.xlValidateList)
        self.keys("k:c-Z|w:3")
        self.assertEqual(ws.Range(f"C{n + 1}").Value2, (n - 1) % 50)
        ws.Range(f"A1:D{n + 1}").AutoFilter(2, "Buy")
        t = time.perf_counter()
        self.keys(f"g:B2:D2|k:c-C|g:B3:D{n + 1}|k:c-V|w:3|k:Escape|w:2")  # the rows the filter shows
        ws.Range("A1").Value2
        self.assertLess(time.perf_counter() - t, 6.0)
        buy = next(i for i in range(500, n) if side(i) == "Buy") + 2
        sell = next(i for i in range(500, n) if side(i) != "Buy") + 2
        self.assertEqual((ws.Range(f"C{buy}").Value2, ws.Range(f"C{sell}").Value2), (0, (sell - 2) % 50))
        self.assertEqual((rules.Count, rules(1).AppliesTo.Address), (1, f"$A$2:$D${n + 1}"))
        self.assertEqual((ws.Range(f"B{buy}").Validation.Type, ws.Range(f"B{sell}").Validation.Type), (excel.xlValidateList, excel.xlValidateList))
        self.keys("k:c-Z|w:3")
        self.assertEqual(ws.Range(f"C{buy}").Value2, (buy - 2) % 50)

    def test_the_fill_handle_and_merge_across_on_a_long_list_with_rules(self):
        # each filled cell was a paste of its own with its source's conditional formats: two rows of a list filled down
        # its 300,000 rows took 15 s. Merge Across took the rules off a row at a time: 30,000 rows took 21 s
        from yc import excel

        n, ws = 100000, self.ws
        ws.Range(f"A1:D{n + 1}").Value = [["Id", "Side", "Qty", "Px"]] + [[i, ("Buy", "Sell")[i % 2], i % 50, 1.5 + i % 9] for i in range(n)]
        ws.Range(f"A2:D{n + 1}").FormatConditions.Add(excel.xlExpression, Formula1="=$C2>40").Interior.Color = 255
        ws.Range(f"B2:B{n + 1}").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "Buy,Sell")
        rules = ws.Cells.FormatConditions
        t = time.perf_counter()
        ws.Range("A2:D3").AutoFill(ws.Range(f"A2:D{n + 1}"))
        # (each column of numbers goes on as a series, the texts repeat)
        self.assertEqual(ws.Range(f"A{n}:D{n + 1}").Value2, [[n - 2, "Buy", n - 2, n - 0.5], [n - 1, "Sell", n - 1, n + 0.5]])
        self.assertLess(time.perf_counter() - t, 5.0)
        self.assertEqual((rules.Count, rules(1).AppliesTo.Address, rules(1).Formula1), (1, f"$A$2:$D${n + 1}", "=$C2>40"))
        self.assertEqual(ws.Range(f"B{n + 1}").Validation.Type, excel.xlValidateList)
        # out of the list: the cells filled take the rule in, a block of it
        t = time.perf_counter()
        ws.Range(f"D2:D{n + 1}").AutoFill(ws.Range(f"D2:F{n + 1}"), excel.xlFillCopy)
        self.assertEqual(ws.Range(f"F{n + 1}").Value2, n + 0.5)
        self.assertLess(time.perf_counter() - t, 5.0)
        self.assertEqual((rules.Count, rules(1).AppliesTo.Address), (1, f"$A$2:$F${n + 1}"))
        m = 30000
        t = time.perf_counter()
        ws.Range(f"A3:D{m}").Merge(True)
        self.assertEqual(ws.Range(f"C{m}").MergeArea.Address, f"$A${m}:$D${m}")
        self.assertLess(time.perf_counter() - t, 5.0)
        # the rule holds the first cell of each merged row, and the cells around them
        self.assertEqual(rules(1).AppliesTo.Address, f"$A$2:$F$2,$A$3:$A${m},$E$3:$F${m},$A${m + 1}:$F${n + 1}")

    def test_a_macro_on_the_cells_a_filter_shows_of_a_long_list(self):
        # SpecialCells(xlCellTypeVisible) of a filtered list is an area for each run of rows, 120,000 for 300,000 rows,
        # and what a macro did to them went an area at a time: a value took 9 s, Locked and ClearFormats 5 s, the rows
        # hidden 13 s; Validation.Add, Validation.Delete and FormatConditions.Delete never ended, and neither did a
        # copy of the rows once a rule had been left a range for every run
        from yc import excel

        n, ws = 100000, self.ws
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        ws.Range(f"A1:E{n + 1}").Value = [["Id", "Side", "Qty", "Px", "Note"]] + [[i, side(i), i % 50, 1.5 + i % 9, None] for i in range(n)]
        ws.Range(f"A2:E{n + 1}").FormatConditions.Add(excel.xlExpression, Formula1="=$C2>40").Interior.Color = 255
        ws.Range(f"B2:B{n + 1}").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "Buy,Sell")
        ws.Range(f"A1:E{n + 1}").AutoFilter(2, "Buy")
        buy = next(i for i in range(500, n) if side(i) == "Buy") + 2
        sell = next(i for i in range(500, n) if side(i) != "Buy") + 2
        vis = lambda cols: ws.Range(f"{cols}{n + 1}").SpecialCells(excel.xlCellTypeVisible)  # noqa: E731

        def rule(cell):
            try:
                return ws.Range(cell).Validation.Type
            except excel.ApplicationDefinedError:  # (no rule there)
                return None

        t = time.perf_counter()
        self.assertGreater(vis("C2:C").Areas.Count, 20000)
        vis("C2:C").Value = 7
        first = next(i for i in range(n) if side(i) == "Buy") + 2
        vis("E2:E").Formula = f"=C{first}*2"  # (written for the first cell shown, as Excel takes one formula for several areas)
        self.assertEqual((ws.Range(f"C{buy}").Value2, ws.Range(f"C{sell}").Value2), (7, (sell - 2) % 50))
        self.assertEqual((ws.Range(f"E{buy}").Formula, ws.Range(f"E{sell}").Value2), (f"=C{buy}*2", None))
        vis("A2:E").Locked = False
        self.assertEqual((ws.Range(f"A{buy}").Locked, ws.Range(f"A{sell}").Locked), (False, True))
        vis("B2:B").Validation.Delete()
        vis("C2:C").Validation.Add(excel.xlValidateWholeNumber, excel.xlValidAlertStop, excel.xlBetween, "0", "100")
        self.assertEqual([rule(f"B{buy}"), rule(f"B{sell}"), rule(f"C{buy}"), rule(f"C{sell}")],
                         [None, excel.xlValidateList, excel.xlValidateWholeNumber, None])
        vis("A2:E").FormatConditions.Delete()
        self.assertEqual((ws.Range(f"A{buy}").FormatConditions.Count, ws.Range(f"A{sell}").FormatConditions.Count), (0, 1))
        other = excel.Worksheets.Add(After=ws)
        vis("A1:E").Copy(other.Range("A1"))  # (the rules hold a range for every run by now)
        self.assertEqual(other.UsedRange.Rows.Count, sum(1 for i in range(n) if side(i) == "Buy") + 1)
        self.assertEqual((other.Range("A1").Value2, other.Range("C2").Value2), ("Id", 7))
        vis("A2:E").ClearFormats()
        vis("A2:A").EntireRow.Hidden = True
        self.assertLess(time.perf_counter() - t, 25.0)
        self.assertTrue(ws.Rows(buy).Hidden)

    def test_a_macro_fills_merges_and_reads_the_cells_a_filter_shows(self):
        # ... and FillDown and Merge over them never answered (an area at a time, each asking every merged cell and rule),
        # a property read, Calculate, UnMerge, ClearComments and ClearHyperlinks took a request and a wait for each area
        from yc import excel

        n, ws = 100000, self.ws
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        ws.Range(f"A1:G{n + 1}").Value = [["Id", "Side", "Qty", "Px", "Amount", "Note", "More"]] + [
            [i, side(i), i % 50, 1.5 + i % 9, None, f"n{i}", f"m{i}"] for i in range(n)]
        ws.Range(f"E2:E{n + 1}").Formula = "=C2*D2"
        ws.Range(f"D2:D{n + 1}").NumberFormat = "0.00"
        ws.Range(f"A2:G{n + 1}").FormatConditions.Add(excel.xlExpression, Formula1="=$C2>40").Interior.Color = 255
        ws.Range(f"B2:B{n + 1}").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "Buy,Sell")
        first = next(i for i in range(n) if side(i) == "Buy") + 2
        buy = next(i for i in range(500, n) if side(i) == "Buy") + 2
        sell = next(i for i in range(500, n) if side(i) != "Buy") + 2
        for row in (buy, sell):
            ws.Range(f"F{row}").AddComment("a note")
            ws.Hyperlinks.Add(ws.Range(f"A{row}"), "https://example.com/")
        ws.Range(f"A1:G{n + 1}").AutoFilter(2, "Buy")
        vis = lambda cols: ws.Range(f"{cols}{n + 1}").SpecialCells(excel.xlCellTypeVisible)  # noqa: E731

        t = time.perf_counter()
        self.assertGreater(vis("C2:D").Areas.Count, 20000)
        self.assertEqual((vis("E2:E").HasFormula, vis("C2:C").HasFormula, vis("D2:D").NumberFormat), (True, False, "0.00"))
        self.assertIsNone(vis("C2:D").NumberFormat)  # (General and 0.00)
        vis("C2:D").FillDown()  # the first row shown goes into the others shown
        want = [(first - 2) % 50, 1.5 + (first - 2) % 9]
        self.assertEqual(list(ws.Range(f"C{buy}:D{buy}").Value2[0]), want)
        self.assertEqual(list(ws.Range(f"C{sell}:D{sell}").Value2[0]), [(sell - 2) % 50, 1.5 + (sell - 2) % 9])
        self.assertEqual(ws.Range(f"E{buy}").Value2, want[0] * want[1])
        vis("E2:E").Calculate()
        vis("E2:E").Dirty()
        self.assertEqual(ws.Range(f"E{buy}").Value2, want[0] * want[1])
        vis("F2:G").Merge(True)  # each row's two cells
        self.assertEqual((ws.Range(f"F{buy}").MergeCells, ws.Range(f"F{sell}").MergeCells), (True, False))
        self.assertEqual((ws.Range(f"F{buy}").MergeArea.Address, ws.Range(f"F{buy}").Value2, ws.Range(f"G{buy}").Value2),
                         (f"$F${buy}:$G${buy}", f"n{buy - 2}", None))
        self.assertEqual(ws.Range(f"G{sell}").Value2, f"m{sell - 2}")
        vis("C2:D").FillDown()  # (beside rows that hold merged cells by now)
        self.assertEqual(list(ws.Range(f"C{buy}:D{buy}").Value2[0]), want)
        vis("F2:G").UnMerge()
        self.assertEqual((ws.Range(f"F{buy}").MergeCells, ws.Range(f"F{buy}").Value2), (False, f"n{buy - 2}"))
        vis("F2:F").ClearComments()
        self.assertEqual((ws.Range(f"F{buy}").Comment, ws.Range(f"F{sell}").Comment.Text()), (None, "a note"))
        vis("A2:A").ClearHyperlinks()
        self.assertEqual((ws.Range(f"A{buy}").Hyperlinks.Count, ws.Range(f"A{sell}").Hyperlinks.Count), (0, 1))
        self.assertLess(time.perf_counter() - t, 25.0)

    def test_a_macro_deletes_the_cells_a_filter_shows(self):
        # SpecialCells(xlCellTypeVisible).Delete, the usual way a macro drops what a filter shows: a request for each
        # run of rows, each shifting the cells under it, never ended over the 120,000 runs of a 300,000-row list
        from yc import excel

        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        for n in (30, 100000):  # a request an area (up to 16 of them), and one for the block
            ws = excel.Worksheets.Add()
            rows = [[i, side(i), i % 50] for i in range(n)]
            ws.Range(f"A1:D{n + 1}").Value = [["Id", "Side", "Qty", "Kept"]] + [r + [f"k{i}"] for i, r in enumerate(rows)]
            ws.Range(f"A1:D{n + 1}").AutoFilter(2, "Buy")
            t = time.perf_counter()
            ws.Range(f"A2:C{n + 1}").SpecialCells(excel.xlCellTypeVisible).Delete(excel.xlShiftUp)
            ws.Range("A1").Value2
            self.assertLess(time.perf_counter() - t, 8.0, n)
            ws.AutoFilterMode = False
            # the rows the filter hid are left, whole: on a filtered list the cells shown go with their rows
            left = [r + [f"k{i}"] for i, r in enumerate(rows) if r[1] != "Buy"]
            got = ws.Range(f"A2:D{n + 1}").Value2
            self.assertEqual([list(r) for r in got[:len(left)]], left, n)
            self.assertEqual(list(got[len(left)]), [None, None, None, None], n)

    def test_the_validation_dialog_over_the_cells_a_filter_shows_selected(self):
        # the dialog wrote a rule for each area of the selection, each clearing its cells out of every rule the areas
        # before had made: over the cells a filter shows of a long list (Select Visible Cells) that is their square
        from yc import excel

        n, ws = 100000, self.ws
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        ws.Range(f"A1:C{n + 1}").Value = [["Id", "Side", "Qty"]] + [[i, side(i), i % 50] for i in range(n)]
        ws.Range(f"B2:B{n + 1}").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "Buy,Sell")
        ws.Range(f"A1:C{n + 1}").AutoFilter(2, "Buy")
        buy = next(i for i in range(500, n) if side(i) == "Buy") + 2
        sell = next(i for i in range(500, n) if side(i) != "Buy") + 2
        t = time.perf_counter()
        self.keys(f"g:B2:B{n + 1}|x:SelectVisibleCells|w:3|x:DataValidation|w:8")
        self.click("Ignore blank")
        self.keys("w:3|k:Enter|w:8")
        ws.Range("A1").Value2
        self.assertLess(time.perf_counter() - t, 10.0)
        self.assertEqual((ws.Range(f"B{buy}").Validation.IgnoreBlank, ws.Range(f"B{sell}").Validation.IgnoreBlank), (False, True))
        self.assertEqual(ws.Range(f"B{buy}").Validation.Formula1, "Buy,Sell")

    def test_a_conditional_format_reads_the_same_cells_after_a_clear_and_takes_a_filters_rows(self):
        # the rule's formulas are written for its first cell: =$B2>5 over A2:B10 stayed =$B2>5 over A4:B10 once A2:B3
        # had made way, so row 4 read row 2 and the rows that were red weren't
        from yc import excel

        def red(ws):
            return [r for r in range(2, 11) if ws.Range(f"A{r}").DisplayFormat.Interior.Color == 255]

        for how in ("Range.ClearFormats", "FormatConditions.Delete", "Clear Formats", "a plain cell pasted"):
            ws = excel.Worksheets.Add()
            ws.Activate()
            ws.Range("A1:B10").Value = [["n", "v"]] + [[f"r{i}", i] for i in range(1, 10)]
            ws.Range("A2:B10").FormatConditions.Add(excel.xlExpression, Formula1="=$B2>5").Interior.Color = 255
            self.assertEqual(red(ws), [7, 8, 9, 10])
            if how == "Range.ClearFormats":
                ws.Range("A2:B3").ClearFormats()
            elif how == "FormatConditions.Delete":
                ws.Range("A2:B3").FormatConditions.Delete()
            elif how == "Clear Formats":
                self.keys("g:A2:B3|w:2|x:ClearFormats|w:4")
            else:
                ws.Range("D1").Value = 0
                self.keys("g:D1|k:c-C|g:A2:B3|k:c-V|w:4|k:Escape|w:2")
            rules = ws.Cells.FormatConditions
            self.assertEqual((red(ws), rules.Count, rules(1).AppliesTo.Address, rules(1).Formula1), ([7, 8, 9, 10], 1, "$A$4:$B$10", "=$B4>5"), how)
        # Clear Formats over the rows a filter shows: each run's pass cut the ranges the others had left, and a list of
        # 300,000 rows never answered; the rule it leaves has a range for every run, and a frame asked each of them
        n, ws = 100000, excel.Worksheets.Add()
        ws.Activate()
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        ws.Range(f"A1:C{n + 1}").Value = [["Id", "Side", "Qty"]] + [[i, side(i), i % 50] for i in range(n)]
        ws.Range(f"A2:C{n + 1}").FormatConditions.Add(excel.xlExpression, Formula1="=$C2>40").Interior.Color = 255
        ws.Range(f"A1:C{n + 1}").AutoFilter(2, "Buy")
        t = time.perf_counter()
        self.keys(f"g:A2:C{n + 1}|w:2|x:ClearFormats|w:4")
        ws.Range("A1").Value2
        self.assertLess(time.perf_counter() - t, 5.0)
        ws.AutoFilterMode = False
        buy = next(i for i in range(500, n) if side(i) == "Buy" and i % 50 > 40) + 2
        sell = next(i for i in range(500, n) if side(i) != "Buy" and i % 50 > 40) + 2
        self.assertEqual((ws.Range(f"A{buy}").DisplayFormat.Interior.Color == 255, ws.Range(f"A{sell}").DisplayFormat.Interior.Color == 255), (False, True))
        self.keys(f"g:A{sell}|w:6")
        self.conn.request("perf.stats", {})
        self.keys("W:-3|w:3|W:-3|w:3|k:PageDown|w:3|k:PageUp|w:3|W:3|w:6")
        frames = sorted(self.conn.request("perf.stats", {"last": 20, "each": True})["frame_cpu_each_ms"])
        self.assertLess(frames[len(frames) // 2], 6.0)  # 10 ms with every range asked for every cell

    def test_fills_over_the_rows_a_filter_shows_of_a_list_with_rules(self):
        # Excel 16 (measured 2026-12-27, an Excel of the probe's own): B2:B9.FillDown with rows 3, 6 and 9 filtered out
        # fills B4:B5 and B7:B8 and gives them B2's validation list and its conditional format. YCGrid brought no
        # validation, and on a long list with a conditional format the fill made way in the rule for each run of rows:
        # Ctrl+D, Ctrl+R and Fill Left over a filtered list of 300,000 rows never ended
        from yc import excel

        ws = excel.Worksheets.Add()
        ws.Range("A1:C9").Value = [["Name", "Qty", "Side"]] + [[f"n{i}", i, "Buy" if i % 3 else "Sell"] for i in range(2, 10)]
        ws.Range("B2").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "1,2,3")
        ws.Range("B2").FormatConditions.Add(excel.xlExpression, Formula1="=$B2>0").Interior.Color = 255
        ws.Range("A1:C9").AutoFilter(3, "Buy")
        ws.Range("B2:B9").FillDown()
        self.assertEqual([r[0] for r in ws.Range("B2:B9").Value2], [2, 3, 2, 2, 6, 2, 2, 9])
        def listed(r):
            try:
                return ws.Range(f"B{r}").Validation.Type == excel.xlValidateList
            except excel.ApplicationDefinedError:  # (no rule there)
                return False

        self.assertEqual([r for r in range(2, 10) if listed(r)], [2, 4, 5, 7, 8])
        self.assertEqual(ws.Cells.FormatConditions(1).AppliesTo.Address, "$B$2,$B$4:$B$5,$B$7:$B$8")
        # a long list: a conditional format over it, a list in a column
        n, ws = 100000, excel.Worksheets.Add()
        ws.Activate()
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        ws.Range(f"A1:D{n + 1}").Value = [["Id", "Side", "Qty", "Px"]] + [[i, side(i), i % 50, 1.5 + i % 9] for i in range(n)]
        ws.Range(f"A2:D{n + 1}").FormatConditions.Add(excel.xlExpression, Formula1="=$C2>40").Interior.Color = 255
        ws.Range(f"C2:C{n + 1}").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "1,2,3")
        ws.Range(f"A1:D{n + 1}").AutoFilter(2, "Buy")
        t = time.perf_counter()
        self.keys(f"g:C3:D{n + 1}|k:c-D|w:4")  # down its own columns: the rule stays the range it is
        ws.Range("A1").Value2
        rules = ws.Cells.FormatConditions
        self.assertEqual((rules.Count, rules(1).AppliesTo.Address), (1, f"$A$2:$D${n + 1}"))
        self.keys(f"g:C3:D{n + 1}|k:c-R|w:4")  # across: D takes C's values and C's list in the rows shown
        ws.Range("A1").Value2
        self.keys(f"g:A1:D{n + 1}|k:c-D|w:4")  # and from the header row, which no rule holds
        ws.Range("A1").Value2
        self.assertLess(time.perf_counter() - t, 9.0)
        buy = next(i for i in range(500, n) if side(i) == "Buy") + 2
        sell = next(i for i in range(500, n) if side(i) != "Buy") + 2
        self.assertEqual((ws.Range(f"D{buy}").Value2, ws.Range(f"D{sell}").Value2), ("Px", 1.5 + (sell - 2) % 9))
        self.assertEqual(ws.Range(f"D{sell}").DisplayFormat.Interior.Color == 255, (sell - 2) % 50 > 40)

    def test_a_macro_fills_the_cells_a_filter_shows_in_every_direction(self):
        # SpecialCells(xlCellTypeVisible) of a filtered list, filled: a few areas go by the rules of several areas (a
        # request each), many go as the fill of their block, and both give the same cells. FillRight across a
        # validation list's column never ended over the runs of a long list (a fill a run cut the rule's ranges)
        from yc import excel

        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731

        def filled(n, call, cols="B2:D"):
            ws = excel.Worksheets.Add()
            rows = [[i, side(i), 100 + i, 200 + i, 300 + i] for i in range(n)]
            ws.Range(f"A1:E{n + 1}").Value = [["Id", "Side", "X", "Y", "Z"]] + rows
            ws.Range(f"A1:E{n + 1}").AutoFilter(2, "Buy")
            rng = ws.Range(f"{cols}{n + 1}").SpecialCells(excel.xlCellTypeVisible)
            areas = rng.Areas.Count
            call(rng)
            ws.AutoFilterMode = False
            return rows, [list(r) for r in ws.Range(f"A2:E{n + 1}").Value2], areas

        for n in (20, 60):  # 8 areas, and 24: more than the 16 that go one by one
            shown = [i for i in range(n) if side(i) == "Buy"]
            rows, got, areas = filled(n, lambda r: r.FillDown())
            self.assertEqual(areas > 16, n == 60)
            first = rows[shown[0]]
            self.assertEqual(got, [r[:1] + first[1:4] + r[4:] if side(i) == "Buy" else r for i, r in enumerate(rows)], n)
            rows, got, _ = filled(n, lambda r: r.FillUp())
            last = rows[shown[-1]]
            self.assertEqual(got, [r[:1] + last[1:4] + r[4:] if side(i) == "Buy" else r for i, r in enumerate(rows)], n)
            rows, got, _ = filled(n, lambda r: r.FillRight(), "C2:E")
            self.assertEqual(got, [r[:3] + [r[2], r[2]] if side(i) == "Buy" else r for i, r in enumerate(rows)], n)
            rows, got, _ = filled(n, lambda r: r.FillLeft(), "C2:E")
            self.assertEqual(got, [r[:2] + [r[4], r[4], r[4]] if side(i) == "Buy" else r for i, r in enumerate(rows)], n)
            rows, got, _ = filled(n, lambda r: r.FillRight(), "D2:D")  # areas one column wide: nothing to fill from
            self.assertEqual(got, rows, n)

            def from_the_header(r):  # the first area is the sheet's first row alone: no row to fill it from
                with self.assertRaises(excel.ApplicationDefinedError):
                    r.FillDown()

            rows, got, _ = filled(n, from_the_header, "C1:D")
            self.assertEqual(got, rows, n)
        # a long list with a conditional format and a validation list: across all its columns, both ways
        n, ws = 100000, self.ws
        ws.Range(f"A1:G{n + 1}").Value = [["Id", "Side", "Qty", "Px", "A", "B", "C"]] + [[i, side(i), i % 50, 1.5 + i % 9, i, i, i] for i in range(n)]
        ws.Range(f"A2:G{n + 1}").FormatConditions.Add(excel.xlExpression, Formula1="=$C2>40").Interior.Color = 255
        ws.Range(f"D2:D{n + 1}").Validation.Add(excel.xlValidateList, excel.xlValidAlertStop, excel.xlBetween, "1,2,3")
        ws.Range(f"A1:G{n + 1}").AutoFilter(2, "Buy")
        buy = next(i for i in range(500, n) if side(i) == "Buy") + 2
        sell = next(i for i in range(500, n) if side(i) != "Buy") + 2
        t = time.perf_counter()
        ws.Range(f"C2:G{n + 1}").SpecialCells(excel.xlCellTypeVisible).FillRight()
        self.assertEqual(list(ws.Range(f"C{buy}:G{buy}").Value2[0]), [(buy - 2) % 50] * 5)
        self.assertEqual(list(ws.Range(f"C{sell}:G{sell}").Value2[0]), [(sell - 2) % 50, 1.5 + (sell - 2) % 9, sell - 2, sell - 2, sell - 2])
        ws.Range(f"A2:G{n + 1}").SpecialCells(excel.xlCellTypeVisible).FillLeft()
        self.assertEqual(list(ws.Range(f"A{buy}:G{buy}").Value2[0]), [(buy - 2) % 50] * 7)
        self.assertEqual(ws.Range(f"A{sell}").Value2, sell - 2)
        self.assertLess(time.perf_counter() - t, 12.0)

    def test_runs_of_rows_written_beside_a_table_grow_it_as_in_excel(self):
        # Excel 16 (measured through Range.Value 2026-12-27, an Excel of the probe's own): one run of rows written beside
        # A1:C9 grows the table, the several runs a filter leaves of the entry don't. YCGrid grew it at the first run
        # from Python, and by the keys asked each run on its own: Ctrl+Enter over a column beside a filtered table of
        # 300,000 rows took 27 s
        from yc import excel

        alt = lambda i: "Buy" if i % 3 else "Sell"  # noqa: E731
        top = lambda i: "Buy" if i <= 5 else "Sell"  # noqa: E731
        for case, side, crit, addr, what, columns, col_d in (
                ("no filter", alt, None, "D2:D9", 5, 4, [5] * 8),
                ("two cells written at once", alt, None, "D2,D5", 5, 3, [5, None, None, 5, None, None, None, None]),
                ("two runs written at once", alt, None, "D2:D3,D6:D7", 5, 3, [5, 5, None, None, 5, 5, None, None]),
                ("a formula in two cells at once", alt, None, "D2,D5", "=C2*2", 3, [4, None, None, 10, None, None, None, None]),
                ("one cell, no filter", alt, None, "D4", 5, 4, [None, None, 5] + [None] * 5),
                ("a filter's runs", alt, "Buy", "D2:D9", 5, 3, [5, None, 5, 5, None, 5, 5, None]),
                ("a formula over a filter's runs", alt, "Buy", "D2:D9", "=C2*2", 3, [4, None, 8, 10, None, 14, 16, None]),
                ("one cell", alt, "Buy", "D2", 5, 4, [5] + [None] * 7),
                ("a filter that shows one run", top, "Buy", "D2:D9", 5, 4, [5, 5, 5, 5, None, None, None, None]),
                ("a filter that hides nothing", alt, "*", "D2:D9", 5, 4, [5] * 8),
                ("one run of a filter's", alt, "Buy", "D4:D5", 5, 4, [None, None, 5, 5, None, None, None, None]),
                ("two runs of a filter's", alt, "Buy", "D2:D4", 5, 3, [5, None, 5, None, None, None, None, None])):
            ws = excel.Worksheets.Add()
            ws.Range("A1:C9").Value = [["Name", "Side", "Qty"]] + [[f"n{i}", side(i), i] for i in range(2, 10)]
            lo = ws.ListObjects.Add(excel.xlSrcRange, ws.Range("A1:C9"), None, excel.xlYes)
            if crit:
                lo.Range.AutoFilter(2, crit)
            if isinstance(what, str):
                ws.Range(addr).Formula = what
            else:
                ws.Range(addr).Value = what
            self.assertEqual((lo.Range.Columns.Count, [r[0] for r in ws.Range("D2:D9").Value2]), (columns, col_d), case)
        # by the keys, beside a long table
        n, ws = 60000, excel.Worksheets.Add()
        ws.Activate()
        side = lambda i: ("Buy", "Sell")[i * 7 % 5 < 2]  # noqa: E731
        ws.Range(f"A1:C{n + 1}").Value = [["Id", "Side", "Qty"]] + [[i, side(i), i % 100] for i in range(n)]
        table = ws.ListObjects.Add(excel.xlSrcRange, ws.Range(f"A1:C{n + 1}"), None, excel.xlYes)
        table.Range.AutoFilter(2, "Buy")
        t = time.perf_counter()
        self.keys(f"g:D3:D{n + 1}|t:=C3*2|k:c-Enter|w:4")
        ws.Range("A1").Value2
        self.assertLess(time.perf_counter() - t, 4.0)  # 6 s for these 60,000 rows, 27 for 300,000
        self.assertEqual((table.Range.Columns.Count, ws.Range("D3").Formula, ws.Range("D4").Formula, ws.Range("D5").Formula), (3, "=C3*2", "=C4*2", ""))


if __name__ == "__main__":
    unittest.main()
