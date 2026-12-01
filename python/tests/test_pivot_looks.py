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


if __name__ == "__main__":
    unittest.main()
