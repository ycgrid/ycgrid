# SPDX-License-Identifier: Apache-2.0
"""One operation over random data (fill, sort, filter, charts, tables, copies...) measured in Excel 16
(tests/data/excel_data_measured.json, scripts/data_diff.py) and replayed in a hidden YCGrid.

A case marked "known" is one YCGrid doesn't match, or a regional setting decides; a known case that matches is reported
too. YC_DATA_MARK=1 writes the marks again after a fixture was made."""
import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")
FIXTURE = os.path.join(ROOT, "tests", "data", "excel_data_measured.json")


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class ExcelDataBase(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(10)


class ExcelDataTest(ExcelDataBase):
    def test_each_operation_gives_excels_result(self):
        import data_diff
        from yc import excel

        with open(FIXTURE, encoding="utf-8") as fh:
            cases = json.load(fh)
        ws = excel.ActiveSheet
        bad, good = [], []
        for n, c in enumerate(cases):
            got = json.loads(json.dumps(data_diff.one(ws, c["section"], c["q"], None)))
            ok = data_diff.same(c["r"], got)
            if not ok and not c.get("known"):
                bad.append((n, c["section"], c["q"], c["r"], got))
            elif ok and c.get("known"):
                good.append(n)
        if os.environ.get("YC_DATA_MARK") == "1":
            for n, *_ in bad:
                cases[n]["known"] = 1
            for n in good:
                del cases[n]["known"]
            data_diff.save_cases(FIXTURE, cases)
            print(len(bad), "marked known,", len(good), "no longer")
            return
        self.assertEqual([], [f"{n} {s}: {json.dumps(q)[:160]} excel {json.dumps(e)[:200]} yc {json.dumps(g)[:200]}" for n, s, q, e, g in bad][:10],
                         f"{len(bad)} of {len(cases)} differ from Excel")
        self.assertEqual([], good, "known cases that match now: run with YC_DATA_MARK=1")


class ExcelRulesTest(ExcelDataBase):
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
