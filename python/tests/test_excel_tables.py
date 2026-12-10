# SPDX-License-Identifier: Apache-2.0
"""How a table grows and fills when cells are copied, cut, filled, replaced and inserted in and beside it, measured in
Excel 16 (tests/data/excel_table_growth.json: the table's range and the formulas of A1:F8 after each)."""
import json
import os
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class ExcelTablesTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(60)  # a hidden YCGrid that held a large workbook takes its time to go on a loaded machine

    def make(self):
        from yc import excel

        w = excel.ActiveWorkbook.Worksheets.Add()
        w.Range("A1:D5").Value = [["Name", "Qty", "Price", "Total"], ["A", 10, 1.5, None], ["B", 20, 2.25, None], ["C", 30, 3, None], ["D", 40, 4.75, None]]
        w.ListObjects.Add(1, w.Range("A1:D5"), None, 1)
        w.Range("D2:D5").Formula = "=B2*C2"
        return w

    def test_tables_grow_and_fill_as_excels(self):
        with open(os.path.join(ROOT, "tests", "data", "excel_table_growth.json"), encoding="utf-8") as fh:
            expected = json.load(fh)
        bad, seen = [], []

        def t(name, f):
            w, raised = self.make(), False
            try:
                f(w)
            except Exception:  # noqa: BLE001
                raised = True
            rows = [[c if isinstance(c, str) else str(c) for c in r] for r in w.Range("A1:F8").Formula]
            got = [raised, w.ListObjects(1).Range.Address(False, False), [r for r in rows if any(r)]]
            seen.append(name)
            if got != expected[name]:
                bad.append((name, expected[name], got))

        t("replace part",lambda w:w.Range("D3:D4").Replace("B","C",2))
        t("replace all",lambda w:w.Range("D2:D5").Replace("B","C",2))
        t("replace one",lambda w:w.Range("D3").Replace("B","C",2))
        t("value",lambda w:setattr(w.Range("D3"), "Formula", "=1+1"))
        t("value2",lambda w:setattr(w.Range("D3:D4"), "Formula","=B3+C3"))
        t("formulaall",lambda w:setattr(w.Range("D2:D5"), "Formula","=B2+C2"))
        t("ins 5:6",lambda w:w.Range("A5:D6").Insert(-4121))
        t("ins 5:7",lambda w:w.Range("A5:D7").Insert(-4121))
        t("ins 4:5",lambda w:w.Range("A4:D5").Insert(-4121))
        t("ins row 5",lambda w:w.Rows(5).Insert())
        t("ins rows 5:6",lambda w:w.Rows("5:6").Insert())
        t("ins rows 2",lambda w:w.Rows(2).Insert())
        t("af right 2",lambda w:w.Range("C2:D3").AutoFill(w.Range("C2:E3"),0))
        t("af right col",lambda w:w.Range("D1:D5").AutoFill(w.Range("D1:E5"),0))
        t("af right data",lambda w:w.Range("D2:D5").AutoFill(w.Range("D2:E5"),0))
        t("af right data2",lambda w:w.Range("D2:D5").AutoFill(w.Range("D2:F5"),0))
        t("af right1",lambda w:w.Range("D2").AutoFill(w.Range("D2:E2"),0))
        t("af down",lambda w:w.Range("A5:D5").AutoFill(w.Range("A5:D7"),0))
        t("af down1",lambda w:w.Range("B5").AutoFill(w.Range("B5:B7"),0))
        t("af down d",lambda w:w.Range("D5").AutoFill(w.Range("D5:D6"),0))
        t("af down vals",lambda w:w.Range("B4:B5").AutoFill(w.Range("B4:B7"),0))
        t("copy below",lambda w:w.Range("A5:D5").Copy(w.Range("A6")))
        t("copy right",lambda w:w.Range("D1:D5").Copy(w.Range("E1")))
        t("copy right data",lambda w:w.Range("D2:D5").Copy(w.Range("E2")))
        def put(w,a,v):
            r=w.Range(a)
            for i,row in enumerate(v):
                for j,x in enumerate(row):
                    if x is not None: r.Cells(1+i,1+j).Value2=x
        def cp(src,dst,v,cut=False,fmt=None):
            def f(w):
                put(w,src,v)
                if fmt: w.Range(src).NumberFormat="0.00"
                (w.Range(src).Cut if cut else w.Range(src).Copy)(w.Range(dst))
            return f
        t("c1x1 below",cp("H2","B6",[[7]]))
        t("c1x1 below2",cp("H2","B6:B7",[[7]]))
        t("c2x1 below",cp("H2:H3","A6",[[7],[8]]))
        t("c blank below",cp("H2:H3","A6",[[None],[None]]))
        t("c blank first",cp("H2:H3","A6",[[None],[8]]))
        t("c blank last",cp("H2:H3","A6",[[7],[None]]))
        t("c blank mid",cp("H2:H4","A6",[[7],[None],[8]]))
        t("c wide",cp("H2:L2","A6",[[1,2,3,4,5]]))
        t("c wide2",cp("H2:J2","C6",[[1,2,3]]))
        t("c fmt only",cp("H2","B6",[[None]],False,True))
        t("c val fmt",cp("H2","B6",[[7]],False,True))
        t("cut below",cp("H2","B6",[[7]],True))
        t("cut below2",cp("H2:H3","A6",[[7],[8]],True))
        t("cut right",cp("H2:H3","E2",[[7],[8]],True))
        t("cut right hdr",cp("H2:H3","E1",[[7],[8]],True))
        t("c right",cp("H2:H3","E2",[[7],[8]]))
        t("c right hdr",cp("H2:H3","E1",["x",[8]]))
        t("c right past",cp("H2:H4","E4",[[7],[8],[9]]))
        t("c right 2col",cp("H2:I3","E2",[[7,8],[9,10]]))
        t("c right blank1st",cp("H2:I3","E2",[[None,8],[None,10]]))
        t("c overlap down",cp("H2:H4","B4",[[7],[8],[9]]))
        t("c overlap right",cp("H2:J2","C3",[[7,8,9]]))
        t("c gap",cp("H2","B7",[[7]]))
        t("c left",cp("H2:I2","A6",[[7,8]]))
        t("formula below",lambda w:(setattr(w.Range("H2"), "Formula","=1+1"),w.Range("H2").Copy(w.Range("B6"))))
        t("formula2 below",lambda w:(setattr(w.Range("H2:H3"), "Formula","=1+1"),w.Range("H2:H3").Copy(w.Range("B6"))))
        t("sum below",lambda w:(setattr(w.Range("H5"), "Formula","=SUM(H2:H4)"),w.Range("H5").Copy(w.Range("B6"))))
        def busy(w): w.Range("C6").Value2=5; w.Range("H2").Value2=7; w.Range("H2").Copy(w.Range("B6"))
        t("busy",busy)
        def busy2(w): w.Range("C7").Value2=5; w.Range("H2").Value2=7; w.Range("H2").Copy(w.Range("B6"))
        t("busy row7",busy2)
        def busy3(w): w.Range("C7").Value2=5; w.Range("H2:H3").Value2=7; w.Range("H2:H3").Copy(w.Range("B6"))
        t("busy row7 2",busy3)
        t("fill blank",lambda w:w.Range("F2:F3").AutoFill(w.Range("F2:F7"),0))
        t("af 2rows wide",lambda w:w.Range("A4:D5").AutoFill(w.Range("A4:D8"),0))
        t("af hdr down",lambda w:w.Range("A1:A5").AutoFill(w.Range("A1:A7"),0))
        t("af left",lambda w:w.Range("B2:B5").AutoFill(w.Range("A2:B5"),0))
        t("af fmts",lambda w:w.Range("A5:D5").AutoFill(w.Range("A5:D7"),3))
        t("af part right",lambda w:w.Range("D3:D4").AutoFill(w.Range("D3:E4"),0))
        t("af outside",lambda w:(setattr(w.Range("F5"), "Value2",3),w.Range("F5").AutoFill(w.Range("F5:F7"),0)))
        self.assertEqual(sorted(seen), sorted(expected))
        self.assertEqual(bad[:4], [], f"{len(bad)} of {len(expected)} differ from Excel")

    def test_a_column_added_to_a_table_goes_on_with_the_headers_series(self):
        # Q1 is followed by Q2, 2021 by 2022 (Excel 16, measured 2026-12-02: tests/data/excel_table_headers.json)
        from yc import excel

        with open(os.path.join(ROOT, "tests", "data", "excel_table_headers.json"), encoding="utf-8") as fh:
            cases = json.load(fh)
        bad = []
        w = excel.ActiveWorkbook.Worksheets.Add()
        for names, how, where, expected in cases:
            w.Cells.Clear()
            n = len(names)
            block = w.Range(w.Cells(1, 1), w.Cells(1, n))
            block.NumberFormat = "@"
            block.Value = [names]
            w.Range(w.Cells(2, 1), w.Cells(4, n)).Value = [[i + 1] * n for i in range(3)]
            lo = w.ListObjects.Add(1, w.Range(w.Cells(1, 1), w.Cells(4, n)), None, 1)
            if how == "beside":
                w.Cells(2, n + 1).Value2 = 9
            elif how == "row3":
                w.Cells(4, n + 1).Value2 = 9
            elif how == "two":
                w.Range("H2:I2").Value2 = 5
                w.Range("H2:I2").Copy(w.Cells(2, n + 1))
                w.Range("H2:I2").Clear()
            elif how == "mid":
                lo.ListColumns.Add(2)
            elif how == "insertcol":
                w.Columns(n).Insert()
            else:
                lo.Resize(w.Range(w.Cells(1, 1), w.Cells(4, n + int(how[-1]))))
            got = [str(v) for v in w.Range("A1:G1").Value[0] if v is not None]
            if (lo.Range.Address, got) != (where, expected):
                bad.append((names, how, where, expected, lo.Range.Address, got))
        self.assertEqual(bad, [], "\n" + "\n".join(map(str, bad)))

    def test_texts_fill_as_excels(self):
        # the fill handle over texts with numbers in them (Excel 16, measured 2026-12-02: tests/data/excel_text_fills.json)
        from yc import excel

        with open(os.path.join(ROOT, "tests", "data", "excel_text_fills.json"), encoding="utf-8") as fh:
            cases = json.load(fh)
        bad = []
        w = excel.ActiveWorkbook.Worksheets.Add()
        for texts, expected in cases:
            w.Cells.Clear()
            n = len(texts)
            src = w.Range(w.Cells(1, 1), w.Cells(1, n))
            src.NumberFormat = "@"
            src.Value = [texts]
            src.AutoFill(w.Range(w.Cells(1, 1), w.Cells(1, n * 2 + 2)))
            got = [str(v) for v in w.Range(w.Cells(1, n + 1), w.Cells(1, n * 2 + 2)).Value[0]]
            if got != expected:
                bad.append((texts, expected, got))
        self.assertEqual(bad, [], "\n" + "\n".join(map(str, bad)))

    GROWTH = (  # how, what is written beside or under the table in B2:D7, the table after
        ("v", "E3:E7", "B2:E7"), ("v", "E3:E8", "B2:D7"), ("v", "E2:E7", "B2:E7"), ("v", "E1:E7", "B2:D7"),
        ("v", "E1:E1", "B2:D7"), ("v", "E3:E9", "B2:D7"), ("v", "E3:F7", "B2:F7"), ("v", "E3:E12", "B2:D7"),
        ("v", "E2:E8", "B2:D7"), ("v", "E4:E5", "B2:E7"), ("v", "E7:E8", "B2:D7"), ("v", "E8:E8", "B2:D7"),
        ("v", "E6:E9", "B2:D7"), ("v", "B8:D9", "B2:D9"), ("v", "B8:E8", "B2:D7"), ("v", "C8:E8", "B2:D7"),
        ("v", "C8", "B2:D8"), ("v", "B8:D12", "B2:D12"), ("v", "A8:B8", "B2:D7"), ("v", "B8:B12", "B2:D12"),
        ("v", "D8:E9", "B2:D7"), ("v", "E2", "B2:E7"), ("v", "E1:E2", "B2:D7"), ("v", "A3:A7", "B2:D7"),
        ("v", "B8:F9", "B2:D7"), ("v", "D7:E8", "B2:D8"), ("v", "D3:E7", "B2:E7"), ("v", "D3:E8", "B2:D8"),
        ("f", "E3:E7", "B2:E7"), ("c", "E3:E7", "B2:E7"), ("f", "E3:E8", "B2:D7"), ("c", "E3:E8", "B2:D7"),
        ("f", "E2:E8", "B2:D7"), ("c", "E2:E8", "B2:D7"), ("f", "B8:D9", "B2:D9"), ("c", "B8:D9", "B2:D9"),
        ("f", "B8:E8", "B2:D7"), ("c", "B8:E8", "B2:D7"), ("f", "E3:F7", "B2:F7"), ("c", "E3:F7", "B2:F7"),
        ("c", "D7:E8", "B2:D8"), ("f", "C8:E9", "B2:D7"), ("c", "C8:E9", "B2:D7"),
    )

    def list_table(self):
        from yc import excel

        w = excel.ActiveWorkbook.Worksheets.Add()
        w.Range("B2:D7").Value = [["h1", "h2", "h3"], ["b", 3, "x"], ["a", 1, "x"], ["b", 2, "y"], ["a", 1, "x"], ["d", 4, "x"]]
        return w, w.ListObjects.Add(1, w.Range("B2:D7"), None, 1)

    def test_blocks_written_beside_a_table(self):
        # a block grows the table only within its columns or its rows, or from inside it (Excel 16, measured 2026-12-02)
        bad = []
        for how, where, after in self.GROWTH:
            w, lo = self.list_table()
            if how == "v":
                w.Range(where).Value = 7
            elif how == "f":
                w.Range(where).Formula = "=1+1"
            else:
                w.Range("M20").Value = 3
                w.Range("M20").Copy(w.Range(where))
            if lo.Range.Address(False, False) != after:
                bad.append((how, where, after, lo.Range.Address(False, False)))
        self.assertEqual(bad, [])

    def test_remove_duplicates_in_a_table(self):
        # any part of a table is the whole table's data, the columns counted from its first; the table gets shorter and the
        # cells under it stay (Excel 16, measured 2026-12-02)
        left = {1: "bad", 2: "babd", 3: "bb"}
        for where in ("C3:C7", "C4", "D3:D7", "C2:D7", "D2:D7", "B2:D7", "B4:C6"):
            for column in (1, 2, 3):
                for header in (1, 2):
                    w, lo = self.list_table()
                    w.Range("B9:D10").Value = 5
                    w.Range(where).RemoveDuplicates(Columns=column, Header=header)
                    n = len(left[column])
                    self.assertEqual((lo.Range.Address, "".join(v[0] for v in w.Range(f"B3:B{n + 2}").Value)),
                                     (f"$B$2:$D${n + 2}", left[column]), (where, column, header))
                    self.assertEqual((w.Range("B9").Value, w.Range("B10").Value, w.Range("B8").Value), (5, 5, None))
        w, lo = self.list_table()
        lo.ShowTotals = True
        w.Range("B4").RemoveDuplicates(Columns=1, Header=1)
        self.assertEqual((lo.Range.Address, w.Range("D6").Formula), ("$B$2:$D$6", "=SUBTOTAL(103,[h3])"))

    def test_undo_of_a_paste_under_a_table(self):
        from yc import _conn

        def keys(script):
            _conn.current().request("ui.input", {"script": script})

        w = self.make()
        w.Range("H2").Value = 7
        w.Range("H2").Select()
        keys("k:c-C|w:4")
        w.Range("B6").Select()
        keys("k:c-V|w:6")
        self.assertEqual(w.ListObjects(1).Range.Address(False, False), "A1:D6")
        self.assertEqual(w.Range("D6").Formula, "=B6*C6")
        keys("k:c-Z|w:6")
        self.assertEqual(w.ListObjects(1).Range.Address(False, False), "A1:D5")
        self.assertEqual([w.Range("B6").Value, w.Range("D6").Formula], [None, ""])


if __name__ == "__main__":
    unittest.main()
