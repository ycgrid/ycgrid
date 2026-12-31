# SPDX-License-Identifier: Apache-2.0
"""One operation over random data (fill, sort, filter, charts, tables, copies...) measured in Excel 16
(tests/data/excel_data_measured.json and its further files, scripts/data_diff.py) and replayed in a hidden YCGrid.

A case marked "known" is one YCGrid doesn't match, or a regional setting decides; a known case that matches is reported
too. YC_DATA_MARK=1 writes the marks again after a fixture was made."""
import json
import os
import sys
import time
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")
FIXTURE = os.path.join(ROOT, "tests", "data", "excel_data_measured.json")


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class ExcelDataBase:  # (a mixin: each test class names unittest.TestCase, so check_parallel runs it alone)
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(60)  # a hidden YCGrid that held a large workbook takes its time to go on a loaded machine


SHARDS = 8  # the cases a shard takes: every SHARDS-th one (each section spread over all), one hidden YCGrid each
# (four took 55 minutes each once the fixture passed 40,000 cases, six 53 minutes alone at 49,000, and check_parallel
# stops a job at 60)


class _ExcelData(ExcelDataBase):
    shard = 0

    def test_each_operation_gives_excels_result(self):
        import data_diff
        import measured_year
        from yc import excel

        parts = data_diff.load_fixture(FIXTURE)  # (its files: excel_data_measured.json, _2...)
        cases = [c for _, part in parts for c in part]
        ws = excel.ActiveSheet
        bad, good = [], []
        for n, c in enumerate(cases):
            if n % SHARDS != self.shard:
                continue
            got = json.loads(json.dumps(data_diff.one(ws, c["section"], c["q"], None)))
            # (Jan-26 typed into a cell is the 26th of January of the year it is typed in: measured_year)
            ok = data_diff.same(c["r"], got) or measured_year.agree(c["r"], got, data_diff.same)
            if not ok and not c.get("known"):
                bad.append((n, c["section"], c["q"], c["r"], got))
            elif ok and c.get("known"):
                good.append(n)
        if os.environ.get("YC_DATA_MARK") == "1":
            # the shards run side by side: each writes its own cases' marks into the file as it is then, under a lock
            lock = FIXTURE + ".lock"
            while True:
                try:
                    fd = os.open(lock, os.O_CREAT | os.O_EXCL)
                    break
                except FileExistsError:
                    time.sleep(0.2)
            try:
                parts = data_diff.load_fixture(FIXTURE)
                where, base = {}, 0  # a case's number over all the files: its file and its place there
                for k, (_, part) in enumerate(parts):
                    for i in range(len(part)):
                        where[base + i] = (k, i)
                    base += len(part)
                for n, *_ in bad:
                    parts[where[n][0]][1][where[n][1]]["known"] = 1
                for n in good:
                    parts[where[n][0]][1][where[n][1]].pop("known", None)
                for path, part in parts:
                    data_diff.save_cases(path, part)
            finally:
                os.close(fd)
                os.remove(lock)
            print(len(bad), "marked known,", len(good), "no longer")
            return
        self.assertEqual([], [f"{n} {s}: {json.dumps(q)[:160]} excel {json.dumps(e)[:200]} yc {json.dumps(g)[:200]}" for n, s, q, e, g in bad][:10],
                         f"{len(bad)} of shard {self.shard}'s cases differ from Excel")
        self.assertEqual([], good, "known cases that match now: run with YC_DATA_MARK=1")


class ExcelDataTest0(_ExcelData, unittest.TestCase):
    shard = 0


class ExcelDataTest1(_ExcelData, unittest.TestCase):
    shard = 1


class ExcelDataTest2(_ExcelData, unittest.TestCase):
    shard = 2


class ExcelDataTest3(_ExcelData, unittest.TestCase):
    shard = 3


class ExcelDataTest4(_ExcelData, unittest.TestCase):
    shard = 4


class ExcelDataTest5(_ExcelData, unittest.TestCase):
    shard = 5


class ExcelDataTest6(_ExcelData, unittest.TestCase):
    shard = 6


class ExcelDataTest7(_ExcelData, unittest.TestCase):
    shard = 7


class ExcelRulesTest(ExcelDataBase, unittest.TestCase):
    def test_fills_over_merged_cells(self):
        """FillDown / Right / Up / Left over merged cells, 374 measured in Excel 16 (the grid is 10 * row + column)."""
        from yc import excel

        with open(os.path.join(ROOT, "tests", "data", "excel_merge_fills.json"), encoding="utf-8") as fh:
            cases = json.load(fh)
        ws = excel.ActiveWorkbook.Worksheets.Add()
        bad = []
        for op, dst, merges, err, merged, changed in cases:
            ws.Cells.Clear()
            ws.Range("A1:F5").Value = [[10 * i + j for j in range(6)] for i in range(5)]
            for m in merges:
                ws.Range(m).Merge()
            r, raised = ws.Range(dst), False
            try:
                {"R": r.FillRight, "D": r.FillDown, "U": r.FillUp, "L": r.FillLeft}[op]()
            except Exception:  # noqa: BLE001
                raised = True
            got = ws.Range("A1:F5").Value
            diff = [f"{'ABCDEF'[j]}{i + 1}={'' if v is None else int(v)}" for i, row in enumerate(got) for j, v in enumerate(row) if v != 10 * i + j]
            areas = sorted({ws.Cells(i, j).MergeArea.Address(False, False) for i in range(1, 6) for j in range(1, 7) if ws.Cells(i, j).MergeCells})
            if (raised, areas, diff) != (err, merged, changed):
                bad.append((op, dst, merges, (err, merged, changed), (raised, areas, diff)))
        self.assertEqual(bad[:5], [], f"{len(bad)} of {len(cases)} fills differ from Excel")

    def test_autofills_over_merged_cells(self):
        """AutoFill over merged cells, 141 measured in Excel 16 2026-12-02 (the grid is 10 * row + column)."""
        from yc import excel

        with open(os.path.join(ROOT, "tests", "data", "excel_merge_autofills.json"), encoding="utf-8") as fh:
            cases = json.load(fh)
        ws = excel.ActiveWorkbook.Worksheets.Add()
        bad = []
        for src, dst, merges, err, merged, changed in cases:
            ws.Cells.Clear()
            ws.Range("A1:E7").Value = [[10 * i + j for j in range(5)] for i in range(7)]
            for m in merges:
                ws.Range(m).Merge()
            raised = False
            try:
                ws.Range(src).AutoFill(ws.Range(dst), 1)
            except Exception:  # noqa: BLE001
                raised = True
            diff = [f"{'ABCDE'[j]}{i + 1}={'' if v is None else int(v)}" for i, row in enumerate(ws.Range("A1:E7").Value) for j, v in enumerate(row) if v != 10 * i + j]
            areas = sorted({ws.Cells(i, j).MergeArea.Address(False, False) for i in range(1, 8) for j in range(1, 6) if ws.Cells(i, j).MergeCells})
            if (raised, areas, diff) != (err, merged, changed):
                bad.append((src, dst, merges, (err, merged, changed), (raised, areas, diff)))
        self.assertEqual(bad[:5], [], f"{len(bad)} of {len(cases)} fills differ from Excel")

    def test_several_areas_of_a_filtered_list(self):
        # an area the filter hides whole stays out while it shows any (Excel 16, measured 2026-12-02: A2,A4,A6, row 2 hidden)
        from yc import excel

        def make():
            ws = excel.ActiveWorkbook.Worksheets.Add()
            ws.Range("A1:C6").Value = [["Name", "Qty", "Price"], ["AAPL", 10, 1.5], ["MSFT", 20, 2.25], ["TSMC", 30, 3], ["NVDA", 40, 4.75], ["AMZN", 50, 5]]
            ws.Range("A1:C6").AutoFilter(2, ">15")
            return ws

        for f, want in ((lambda r: setattr(r, "Value", 5), ["AAPL", "MSFT", 5, "NVDA", 5]), (lambda r: r.FillDown(), ["AAPL", "MSFT", "TSMC", "NVDA", "TSMC"]),
                        (lambda r: r.Delete(), ["AAPL", "MSFT", "NVDA", None, None]), (lambda r: setattr(r, "Formula", "=A1"), ["AAPL", "MSFT", "MSFT", "NVDA", "NVDA"])):
            ws = make()
            f(ws.Range("A2,A4,A6"))
            self.assertEqual([x[0] for x in ws.Range("A2:A6").Value], want)
        ws = make()
        ws.Range("A2,A4,A6").Copy(ws.Range("H1"))
        self.assertEqual([x[0] for x in ws.Range("H1:H3").Value], ["TSMC", "AMZN", None])
        ws.Range("A2,A4,A6").NumberFormat = "0.00"
        self.assertEqual([ws.Range("A2").NumberFormat, ws.Range("A4").NumberFormat, ws.Range("A2,A4,A6").NumberFormat], ["General", "0.00", None])

    def test_offset_steps_over_merged_cells(self):
        # Excel 16, measured 2026-12-01 (macros walk a sheet with ActiveCell.Offset)
        from yc import excel

        ws = excel.ActiveWorkbook.Worksheets.Add()
        ws.Range("B3:C4").Merge()
        ws.Range("F2:F3").Merge()
        for a, by, to in (("B3", (1, 0), "B5"), ("B3", (0, 1), "D3"), ("B3", (-1, 0), "B2"), ("B3", (0, 0), "B3"), ("B3:C4", (1, 1), "D5"), ("B3:C4", (-1, 0), "B2"),
                          ("B3:C4", (0, -1), "A3"), ("B3:C4", (0, 0), "B3"), ("C4", (1, 0), "C5"), ("C4", (-1, 0), "C3"), ("F2", (2, 0), "F5"), ("F2:F3", (0, 1), "G2"),
                          ("A3", (0, 1), "B3"), ("B3:C5", (1, 0), "B4:C6"), ("A2:D6", (1, 1), "B3:E7")):
            self.assertEqual(ws.Range(a).Offset(*by).Address(False, False), to, (a, by))
        ws.Range("B3").Select()
        self.assertEqual(excel.ActiveCell.Offset(1, 0).Address(False, False), "B5")
        self.assertEqual(ws.Range("B3").Next.Address(False, False), "C3")
        ws.Range("B3:C4").UnMerge()
        self.assertEqual(ws.Range("B3").Offset(1, 0).Address(False, False), "B4")

    def test_series_and_links_over_several_cells(self):
        # Excel 16, measured 2026-12-01: DataSeries over part of a merged cell raises and changes nothing, a link over
        # several cells shows its address in the first
        from yc import excel

        ws = excel.ActiveWorkbook.Worksheets.Add()
        ws.Range("A1:C4").Value = [[10 * i + j for j in range(3)] for i in range(4)]
        ws.Range("B3:C4").Merge()
        before = ws.Range("A1:C4").Value
        for a in ("A3:C4", "B2:C4"):
            with self.assertRaises(Exception):
                ws.Range(a).DataSeries(2, -4132, 1, 1)
        ws.Range("B3:C4").DataSeries(2, -4132, 1, 1)
        self.assertEqual(ws.Range("A1:C4").Value, before)
        ws.Hyperlinks.Add(ws.Range("L3:L5"), "https://x.example/")
        self.assertEqual([ws.Range("L3").Value, ws.Range("L4").Value], ["https://x.example/", None])

    def test_a_filters_list_goes_as_far_as_its_region(self):
        # Excel 16, measured 2026-12-01: the rows under a list whose region goes on past it belong to it
        from yc import excel

        for cells, want in (("A7", "A1:C7"), ("D7", "A1:C7"), ("E7", "A1:C6"), ("A8", "A1:C6"), ("D1:D9", "A1:C9"), ("D7,E8", "A1:C8"), ("B7,D8", "A1:C8"), ("E7:E9", "A1:C6"),
                            ("D7,E8,A9", "A1:C9"), ("D2", "A1:C6")):
            ws = excel.ActiveWorkbook.Worksheets.Add()
            ws.Range("A1:C6").Value = [["Name", "Qty", "Price"], ["A", 10, 1.5], ["B", 20, 2.25], ["C", 30, 3], ["D", 40, 4.75], ["E", 12, 5]]
            ws.Range("A1:C6").AutoFilter(2, ">15")
            for c in cells.split(","):
                ws.Range(c).Value = 5
            self.assertEqual(ws.AutoFilter.Range.Address(False, False), want, cells)

    def test_used_range_is_what_is_used_now(self):
        # Excel 16, measured 2026-12-01: B2:E6 filled, then each of these
        from yc import excel

        cases = [("", lambda w: None, "B2:E6"), ("last", lambda w: w.Range("B6:E6").ClearContents(), "B2:E5"), ("first", lambda w: w.Range("B2:E2").ClearContents(), "B3:E6"),
                 ("column", lambda w: w.Range("E2:E6").Clear(), "B2:D6"), ("all", lambda w: w.Range("B2:E6").ClearContents(), "A1"),
                 ("bold", lambda w: setattr(w.Range("H10").Font, "Bold", True), "B2:H10"), ("cleared", lambda w: (setattr(w.Range("H10").Interior, "Color", 255), w.Range("H10").ClearFormats()), "B2:E6"),
                 ("formatted, emptied", lambda w: (setattr(w.Range("B6:E6").Font, "Bold", True), w.Range("B6:E6").ClearContents()), "B2:E6"),
                 ("row height", lambda w: setattr(w.Rows(10), "RowHeight", 30), "B2:E10"), ("width", lambda w: setattr(w.Columns(8), "ColumnWidth", 30), "B2:E6"),
                 ("note", lambda w: w.Range("H10").AddComment("x"), "B2:H10"), ("merge", lambda w: w.Range("H10:I11").Merge(), "B2:I11"),
                 ("bold row", lambda w: setattr(w.Rows(10).Font, "Bold", True), "B2:E10"), ("bold column", lambda w: setattr(w.Columns(8).Font, "Bold", True), "B2:H6"),
                 ("row gone", lambda w: w.Rows(6).Delete(), "B2:E5"), ("empty text", lambda w: setattr(w.Range("H10"), "Formula", '=""'), "B2:H10")]
        for name, f, want in cases:
            ws = excel.ActiveWorkbook.Worksheets.Add()
            ws.Range("B2:E6").Value = [[10 * i + j for j in range(4)] for i in range(5)]
            f(ws)
            self.assertEqual(ws.UsedRange.Address(False, False), want, name)
            self.assertEqual(ws.Cells.SpecialCells(11).Address(False, False), want.split(":")[-1], name)

    def test_replace_takes_arrays_whole_and_no_protected_sheet(self):
        # Excel 16, measured 2026-12-01
        from yc import excel

        ws = excel.ActiveWorkbook.Worksheets.Add()
        ws.Range("B2:C4").Value = [[1, 2], [3, 4], [5, 6]]
        ws.Range("G2:G4").FormulaArray = "=B2:B4*2"
        ws.Range("H2").FormulaArray = "=SUM(B2:B4)"
        # part of the array with its first cell: it changes, as a whole (measured again in a fresh Excel 2026-12-10: the
        # first measurement had said it stays, with Replace's settings left by earlier calls); G3:G4 alone leaves it
        ws.Range("G3:G4").Replace("B", "C", 2)
        self.assertEqual(ws.Range("G2").FormulaArray, "=B2:B4*2")
        ws.Range("G2:G3").Replace("B", "C", 2)
        self.assertEqual(ws.Range("G4").FormulaArray, "=C2:C4*2")
        ws.Range("F1:H6").Replace("B", "C", 2)
        self.assertEqual([ws.Range("G4").FormulaArray, ws.Range("H2").FormulaArray, ws.Range("G4").Value, ws.Range("H2").Value], ["=C2:C4*2", "=SUM(C2:C4)", 12, 12])
        self.assertTrue(ws.Range("H2").HasArray)
        ws.Range("B2:B4").Locked = False
        ws.Protect()
        ws.Range("B2:B4").Replace("3", "9", 1)
        self.assertEqual(ws.Range("B3").Value, 3)
        with self.assertRaises(Exception):
            ws.Range("B2:B4").DataSeries(2, -4132, 1, 1)
        ws.Unprotect()

    def test_cells_deleted_and_inserted(self):
        """Delete and Insert of cells, with and without Shift, beside a list that is filtered (f), a filtered table (t), a list
        with filter buttons (n) or plain (p): 244 measured in Excel 16 2026-12-01 (columns A:C, A:F for p, and G after each)."""
        from yc import excel

        with open(os.path.join(ROOT, "tests", "data", "excel_shift_cells.json"), encoding="utf-8") as fh:
            cases = json.load(fh)
        bad = []
        for kind, a, shift, err, after in cases:
            ws = excel.ActiveWorkbook.Worksheets.Add()
            ws.Range("A1:C6").Value = [["Name", "Qty", "Price"], ["A", 10, 1.5], ["B", 20, 2.25], ["C", 30, 3], ["D", 40, 4.75], ["E", 12, 5]]
            ws.Range("G1:G13").Value = [[100 + r] for r in range(1, 14)]
            if kind == "t":
                ws.ListObjects.Add(1, ws.Range("A1:C6"), None, 1).Range.AutoFilter(2, ">15")
            elif kind == "f":
                ws.Range("A1:C6").AutoFilter(2, ">15")
            elif kind == "n":
                ws.Range("A1:C6").AutoFilter()
            r, raised = ws.Range(a), False
            try:
                if shift == "I":
                    r.Insert()
                elif shift in ("D", "None"):
                    r.Delete()
                else:
                    r.Delete(int(shift))
            except Exception:  # noqa: BLE001
                raised = True
            v = ws.Range("A1:G14").Value
            got = ["".join(str(int(x)) if isinstance(x, (int, float)) else str(x)[:1] if x else "." for x in row[: 6 if kind == "p" else 3]) + "|" + str(int(row[6] or 0))
                   for row in v[: len(after)]]
            if [raised, got] != [err, after]:
                bad.append((kind, a, shift, err, after, raised, got))
            excel.Application.DisplayAlerts = False
            ws.Delete()
            excel.Application.DisplayAlerts = True
        self.assertEqual(bad[:3], [], f"{len(bad)} of {len(cases)} differ from Excel")

    def test_an_empty_criterion_is_the_blanks(self):
        # Excel 16, measured 2026-12-01: AutoFilter(1, "") shows the blank cells
        from yc import excel

        ws = excel.ActiveWorkbook.Worksheets.Add()
        ws.Range("A1:B7").Value = [["H", "x"], ["A", None], [1, None], [None, None], ["b", None], [-2, None], ["A", "y"]]
        for criteria, hidden in ((("",), [2, 3, 5, 6, 7]), (("", 2, "A"), [3, 5, 6]), (("<>", 1, ""), [2, 3, 4, 5, 6, 7])):
            ws.Range("A1:B7").AutoFilter(1, *criteria)
            self.assertEqual([r for r in range(2, 8) if ws.Rows(r).Hidden], hidden, criteria)
            ws.AutoFilterMode = False


if __name__ == "__main__":
    unittest.main()
