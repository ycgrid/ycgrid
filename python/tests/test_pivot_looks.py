# SPDX-License-Identifier: Apache-2.0
"""What PivotTable styles make of a report's cells, measured in Excel 16 (tests/data/excel_pivot_looks.json: fills, fonts and
lines of every cell of five layouts in nine styles with each style option), and the table styles DisplayFormat shows."""
import json
import os
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")
FIXTURE = os.path.join(ROOT, "tests", "data", "excel_pivot_looks.json")
SHAPES = {  # row fields, column fields, filters, the report layout (RowAxisLayout)
    "tab2": (["Sym", "Side"], ["Desk"], [], 1),
    "cpt3": (["Sym", "Side", "Desk"], [], [], 0),
    "tab3": (["Sym", "Side", "Desk"], [], [], 1),
    "cols2": (["Sym"], ["Desk", "Side"], [], 0),
    "page": (["Sym", "Side"], [], ["Desk"], 0),
}
LINES = {1: "t", 2: "m", 5: "k", 6: "d", 7: "h"}


def bgr(c):
    return f"{(c & 0xFF):02X}{(c >> 8) & 0xFF:02X}{(c >> 16) & 0xFF:02X}"


def look(st):
    """bold, font color / fill / left, top, bottom, right lines, as the measurement writes a cell"""
    b = st["shown_borders"]
    lines = ["." if not b[i][0] else LINES.get(b[i][0], "?") + bgr(b[i][1]) for i in (0, 1, 3, 2)]
    return f"{'B' if st['bold'] else 'r'}{bgr(st['font_color'])}/{bgr(st['fill_color']) if st['fill_color'] else '-'}/{','.join(lines)}"


def same(a, b):
    """a theme color's shade is a few units off Excel's rounding"""
    pa, pb = a.replace("/", ",").split(","), b.replace("/", ",").split(",")
    if len(pa) != len(pb):
        return False
    for x, y in zip(pa, pb):
        if x == y:
            continue
        hx, hy = x[-6:], y[-6:]
        if x[:-6] != y[:-6] or len(hx) < 6 or len(hy) < 6:
            return False
        if any(abs(int(hx[i:i + 2], 16) - int(hy[i:i + 2], 16)) > 3 for i in (0, 2, 4)):
            return False
    return True


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class PivotLooksTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(10)

    def test_styles_look_as_excels(self):
        from yc import excel

        with open(FIXTURE, encoding="utf-8") as fh:
            fx = json.load(fh)
        wb, src = excel.ActiveWorkbook, excel.ActiveWorkbook.Worksheets(1)
        src.Range("A1:D41").Value = fx["rows"]
        bad, n = [], 0
        for name, (rows, cols, pages, layout) in SHAPES.items():
            ws = wb.Worksheets.Add()
            pt = wb.PivotCaches().Create(1, src.Range("A1:D41")).CreatePivotTable(ws.Range("B5"))
            for fields, where in ((rows, 1), (cols, 2), (pages, 3)):
                for f in fields:
                    pt.PivotFields(f).Orientation = where
            pt.AddDataField(pt.PivotFields("Qty"))
            pt.RowAxisLayout(layout)
            at = pt.TableRange1
            r0, c0 = at.Row, at.Column
            for key, want in fx["looks"].items():
                shape, style, opt = key.split()
                if shape != name:
                    continue
                pt.TableStyle2 = style
                pt.ShowTableStyleRowStripes, pt.ShowTableStyleColumnStripes = opt == "rs", opt == "cs"
                pt.ShowTableStyleRowHeaders, pt.ShowTableStyleColumnHeaders = opt != "norh", opt != "noch"
                for r, cells in want.items():
                    for c, i in enumerate(cells):
                        got = look(ws.Cells(r0 + int(r), c0 + c)._style_get())
                        n += 1
                        if not same(fx["cells"][i], got):
                            bad.append((key, r, c, fx["cells"][i], got))
        self.assertGreater(n, 10000)
        self.assertEqual(bad[:10], [], f"{len(bad)} of {n} cells differ from Excel")

    def test_display_format_has_the_table_style(self):
        from yc import excel

        ws = excel.ActiveWorkbook.Worksheets.Add()
        ws.Range("A1:B3").Value = [["Sym", "Qty"], ["AAPL", 1], ["MSFT", 2]]
        ws.ListObjects.Add(1, ws.Range("A1:B3"), None, 1).TableStyle = "TableStyleMedium2"
        head, band = ws.Range("A1").DisplayFormat, ws.Range("A2").DisplayFormat
        self.assertFalse(ws.Range("A1").Font.Bold)  # the cell's own font
        self.assertTrue(head.Font.Bold)
        self.assertEqual(head.Font.Color, 0xFFFFFF)
        self.assertEqual(head.Interior.Color, 0xC47244)
        self.assertEqual(head.Borders(8).LineStyle, 1)
        self.assertFalse(band.Font.Bold)
        self.assertNotEqual(band.Interior.Color, 0xFFFFFF)


NAMES = ("Grand Total", "Row Labels", "Column Labels", "Values")


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class PivotLayoutsTest(unittest.TestCase):
    """What a report shows where, measured in Excel 16 2026-12-02 (tests/data/excel_pivot_layouts.json): values on rows in each
    layout, items without data beside filters, the columns a value filter leaves, the captions over several column fields."""

    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)
        from yc import excel

        with open(os.path.join(ROOT, "tests", "data", "excel_pivot_layouts.json"), encoding="utf-8") as fh:
            cls.fx = json.load(fh)
        cls.wb = excel.ActiveWorkbook

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(10)

    def report(self, rows, at="B3"):
        ws = self.wb.Worksheets.Add()
        ws.Range("M1").Resize(len(rows), len(rows[0])).Value = rows
        w = self.wb.Worksheets.Add()
        pt = self.wb.PivotCaches().Create(1, ws.Range("M1").Resize(len(rows), len(rows[0]))).CreatePivotTable(w.Range(at))
        return w, pt

    @staticmethod
    def text(w, pt, n, none, skip=0, rows=99):
        a = pt.TableRange1
        out = []
        for r in range(a.Row + skip, a.Row + min(rows, a.Rows.Count)):
            vals = [w.Cells(r, c).Value2 for c in range(a.Column, a.Column + a.Columns.Count)]
            out.append("|".join(none if v is None else v if v in NAMES else str(v)[:n] for v in vals))
        return a.Address(False, False), " / ".join(out)

    def check(self, name, got):
        want = self.fx[name]
        bad = [(x, y) for x, y in zip(want, got) if x != y]
        self.assertEqual((len(want), bad[:3]), (len(got), []), f"{len(bad)} of {len(want)} reports differ from Excel")

    def test_values_on_rows(self):
        got = []
        data = [["k", "c", "d", "v", "w"], ["a", "X", "p", 10, 1], ["b", "Y", "q", 20, 2], ["b", "X", "p", 3, 3]]
        for rows in ([], ["k"], ["k", "c"]):
            for cols in ([], ["d"]):
                for lay in (0, 1, 2):
                    for var in ("", "sub2", "grand0", "rep", "blank"):
                        w, pt = self.report(data)
                        for f, o in [(f, 1) for f in rows] + [(f, 2) for f in cols]:
                            pt.PivotFields(f).Orientation = o
                        pt.AddDataField(pt.PivotFields("v"), "Val", -4157)
                        pt.AddDataField(pt.PivotFields("w"), "Wal", -4157)
                        pt.DataPivotField.Orientation = 1
                        pt.RowAxisLayout(lay)
                        if var == "sub2":
                            pt.SubtotalLocation(2)
                        if var == "grand0":
                            pt.ColumnGrand = False
                        if var == "rep":
                            pt.RepeatAllLabels(2)
                        if var == "blank" and rows:
                            pt.PivotFields(rows[0]).LayoutBlankLine = True
                        got.append(f"{rows} {cols} {lay} {var}  " + " ".join(self.text(w, pt, 12, ".")))
        self.check("values_on_rows", got)

    def test_items_without_data(self):
        got = []
        data = [["k", "c", "p", "v"], ["a", "X", "1", 10], ["a", "Y", "1", 20], ["b", "X", "2", 3], ["c", "Z", "1", 4], ["c", "X", "2", 5]]
        for rows in (["k"], ["k", "c"], ["c", "k"]):
            for pg in (None, "1", "2"):
                for shown in (["k"], ["c"], ["k", "c"]):
                    for extra in (None, "top", "vf"):
                        w, pt = self.report(data, "B4")
                        for f in rows:
                            pt.PivotFields(f).Orientation = 1
                        pt.AddDataField(pt.PivotFields("v"), "Val", -4157)
                        pt.PivotFields("p").Orientation = 3
                        if pg:
                            pt.PivotFields("p").CurrentPage = pg
                        for f in shown:
                            if f in rows:
                                pt.PivotFields(f).ShowAllItems = True
                        if extra == "top":
                            pt.PivotFields(rows[0]).PivotFilters.Add2(1, pt.DataFields(1), 1)
                        if extra == "vf":
                            pt.PivotFields(rows[-1]).PivotFilters.Add2(9, pt.DataFields(1), 4)
                        got.append(f"{rows} {pg} {shown} {extra} " + self.text(w, pt, 4, "None", skip=1)[1])
        self.check("no_data", got)

    def test_value_filters_keep_the_other_axis(self):
        got = []
        data = [["k", "c", "v"], ["a", "X", 10], ["b", "Y", 20], ["c", "Z", 3], ["c", "X", 4], ["d", "W", 1]]
        for name, f in (("gt8", lambda pt: pt.PivotFields("k").PivotFilters.Add2(9, pt.DataFields(1), 8)), ("gt15", lambda pt: pt.PivotFields("k").PivotFilters.Add2(9, pt.DataFields(1), 15)),
                        ("gt99", lambda pt: pt.PivotFields("k").PivotFilters.Add2(9, pt.DataFields(1), 99)), ("hide", lambda pt: setattr(pt.PivotFields("k").PivotItems("b"), "Visible", False)),
                        ("label", lambda pt: pt.PivotFields("k").PivotFilters.Add2(15, None, "a")), ("colv", lambda pt: pt.PivotFields("c").PivotFilters.Add2(9, pt.DataFields(1), 15)),
                        ("colv99", lambda pt: pt.PivotFields("c").PivotFilters.Add2(9, pt.DataFields(1), 99)), ("top1", lambda pt: pt.PivotFields("k").PivotFilters.Add2(1, pt.DataFields(1), 1))):
            w, pt = self.report(data)
            pt.PivotFields("k").Orientation = 1
            pt.PivotFields("c").Orientation = 2
            pt.AddDataField(pt.PivotFields("v"), "Val", -4157)
            f(pt)
            got.append(f"{name}  " + " ".join(self.text(w, pt, 3, "Non", skip=1)))
        self.check("value_filters", got)

    def test_headers_over_column_fields(self):
        got = []
        data = [["k", "c", "d", "v", "w"], ["a", "X", "p", 10, 1], ["b", "Y", "q", 20, 2], ["c", "Z", "p", 3, 3], ["c", "X", "q", 4, 4]]
        for cols in (["c"], ["c", "d"]):
            for nd in (1, 2):
                for lay in (0, 1, 2):
                    for rows in ([], ["k"]):
                        w, pt = self.report(data)
                        for f, o in [(f, 1) for f in rows] + [(f, 2) for f in cols]:
                            pt.PivotFields(f).Orientation = o
                        pt.AddDataField(pt.PivotFields("v"), "Val", -4157)
                        if nd == 2:
                            pt.AddDataField(pt.PivotFields("w"), "Wal", -4157)
                        pt.RowAxisLayout(lay)
                        got.append(f"{cols} {nd} {lay} {rows} " + " ".join(self.text(w, pt, 6, "None", rows=4)))
        self.check("headers", [x.replace("Val \u7684", "Total ") for x in got])

    def test_ties_and_refusals(self):
        # Top 10 takes every item that ties with the last, one filter a field, a name once (Excel 16, measured)
        w, pt = self.report([["k", "v"], ["a", 1], ["b", 2], ["c", 2], ["d", 3]])
        k = pt.PivotFields("k")
        k.Orientation = 1
        pt.AddDataField(pt.PivotFields("v"), "Val", -4157)
        k.PivotFilters.Add2(1, pt.DataFields(1), 2)
        self.assertEqual(self.text(w, pt, 9, ".", skip=1)[1], "b|2.0 / c|2.0 / d|3.0 / Grand Total|7.0")
        with self.assertRaises(Exception):
            k.PivotFilters.Add2(9, pt.DataFields(1), 1)
        with self.assertRaises(Exception):
            pt.AddDataField(pt.PivotFields("v"), "Val", -4157)
        k.ClearAllFilters()
        for item in ("a", "b", "c"):
            k.PivotItems(item).Visible = False
        with self.assertRaises(Exception):
            k.PivotItems("d").Visible = False
        self.assertTrue(pt.DisplayNullString)


if __name__ == "__main__":
    unittest.main()
