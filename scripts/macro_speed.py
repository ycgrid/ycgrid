# SPDX-License-Identifier: Apache-2.0
r"""What a macro does to a long list, call by call: which calls make it wait (docs/random-testing.md).

    <YCGrid>\runtime\python\python.exe -E -s scripts\macro_speed.py [--rows 300000] [--limit 3] [--only Delete,Sort]
        [--state plain,filtered,table,filtered-table] [--exe path] [--list]

The object model's calls that recorded macros and scripts are made of (values and formulas read and written, rows
deleted and inserted, the rows a filter shows, formats, sorting, fills, copies, find and replace, tables, names), each
made on a list of --rows rows: as it stands, with a filter on that shows a run of rows every few rows, as a table, and
as a table with that filter.
Python's own way through the bridge isn't the window's: Rows.Delete on a filtered list went a run of shown rows at a
time and took hours where Ctrl+- took a second. A call fails when it takes more than --limit seconds, when YCGrid ends
or when it doesn't answer; a call the object model doesn't have is listed as such. What a call changes isn't taken
back (Python's writes have no Undo): the call after it gets a new list.
"""
from __future__ import annotations

import argparse
import os
import sys
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
HEAD = ["Date", "Symbol", "Side", "Qty", "Price", "Amount", "Note"]


class Longest(float):
    """The seconds the longest of an entry's steps took (what it returns instead of being timed as one call)."""


def calls(n):
    """(name, call(w, X), whether it leaves the list as it was)."""
    last = n + 1
    whole, data = f"A1:G{last}", f"A2:G{last}"

    def copy_out(w, X):
        other = X.Worksheets.Add()
        w.Range(whole).Copy(other.Range("A1"))

    def paste_values(w, X):
        w.Range(f"F2:F{last}").Copy()
        w.Range("J2").PasteSpecial(X.xlPasteValues)

    def find_loop(w, X):
        r = w.Range(f"B2:B{last}")
        hit = r.Find("S96")
        for _ in range(200):
            hit = r.FindNext(hit)

    def cells_read(w, X):
        return sum(1 for i in range(2, 2002) if w.Cells(i, 4).Value2 is not None)

    def cells_write(w, X):
        for i in range(2, 1002):
            w.Cells(i, 9).Value2 = i

    def table(w, X):
        return w.ListObjects(1) if w.ListObjects.Count else w.ListObjects.Add(1, w.Range(whole), None, 1)

    def vis(w, X, cols="A2:G"):
        return w.Range(f"{cols}{last}").SpecialCells(X.xlCellTypeVisible)

    def longest(w, *steps):
        """The steps one after another: the seconds the longest took (a macro's line each, not one call)."""
        worst = 0.0
        for step in steps:
            t = time.time()
            step()
            w.Range("A1").Value2  # answered once the engine has done it
            worst = max(worst, time.time() - t)
        return Longest(worst)

    def list_rows(w, X):  # (a row at a time moves the rows under it and reads the table's formulas again)
        lo = table(w, X)
        return longest(w, lambda: lo.ListRows.Add(), lambda: lo.ListRows.Add(5), lambda: lo.ListRows(5).Delete())

    def notes(w, X):
        for r in range(2, 302):
            w.Range(f"G{r}").AddComment("note")

    def sheet_copy(w, X):
        w.Copy(After=w)

    def group_levels(w, X):
        return longest(w, lambda: w.Rows("10:5000").Group(), lambda: w.Outline.ShowLevels(1), lambda: w.Outline.ShowLevels(2),
                       lambda: w.Rows("10:5000").Ungroup())

    def subtotal(w, X):
        w.Range(whole).Sort(Key1=w.Range("B1"), Order1=X.xlAscending, Header=X.xlYes)
        return longest(w, lambda: w.Range(whole).Subtotal(2, X.xlSum, [4]), lambda: w.Outline.ShowLevels(2),
                       lambda: w.Range(f"A1:G{last + 200}").RemoveSubtotal())

    def chart(w, X):
        w.ChartObjects().Add(600, 20, 400, 250).Chart.SetSourceData(w.Range(f"D1:E{last}"))

    return [
        # ---- read
        ("read every value", lambda w, X: w.Range(whole).Value, True),
        ("read a column's formulas", lambda w, X: w.Range(f"F2:F{last}").Formula, True),
        ("UsedRange.Address", lambda w, X: w.UsedRange.Address, True),
        ("the last row by End(xlUp)", lambda w, X: w.Cells(w.Rows.Count, 1).End(X.xlUp).Row, True),
        ("CurrentRegion", lambda w, X: w.Range("A1").CurrentRegion.Address, True),
        ("End(xlDown)", lambda w, X: w.Range("A1").End(X.xlDown).Row, True),
        ("2,000 cells read one by one", cells_read, True),
        ("WorksheetFunction.Sum", lambda w, X: X.WorksheetFunction.Sum(w.Range(f"D2:D{last}")), True),
        ("WorksheetFunction.CountIf", lambda w, X: X.WorksheetFunction.CountIf(w.Range(f"B2:B{last}"), "S3"), True),
        ("Find and 200 FindNext", find_loop, True),
        ("SpecialCells(visible).Count", lambda w, X: w.Range(data).SpecialCells(X.xlCellTypeVisible).Count, True),
        ("SpecialCells(visible).Areas.Count", lambda w, X: w.Range(f"D2:D{last}").SpecialCells(X.xlCellTypeVisible).Areas.Count, True),
        ("SpecialCells(constants)", lambda w, X: w.Range(data).SpecialCells(X.xlCellTypeConstants).Count, True),
        ("SpecialCells(formulas)", lambda w, X: w.Range(data).SpecialCells(X.xlCellTypeFormulas).Count, True),
        ("Select, then Selection.Count", lambda w, X: (w.Range(whole).Select(), X.Selection.Count), True),
        # ---- write
        ("write a column of values", lambda w, X: setattr(w.Range(f"H2:H{last}"), "Value", [[i] for i in range(n)]), False),
        ("one value into a column", lambda w, X: setattr(w.Range(f"D2:D{last}"), "Value", 5), False),
        ("a formula down a column", lambda w, X: setattr(w.Range(f"H2:H{last}"), "Formula", "=D2*2"), False),
        ("an R1C1 formula down a column", lambda w, X: setattr(w.Range(f"H2:H{last}"), "FormulaR1C1", "=RC[-4]*2"), False),
        ("values read and written back", lambda w, X: setattr(w.Range(f"D2:E{last}"), "Value2", w.Range(f"D2:E{last}").Value2), False),
        ("1,000 cells written one by one", cells_write, False),
        ("FillDown", lambda w, X: (setattr(w.Range("H2"), "Formula", "=D2+1"), w.Range(f"H2:H{last}").FillDown()), False),
        ("AutoFill", lambda w, X: (setattr(w.Range("H2"), "Formula", "=D2+1"), w.Range("H2").AutoFill(w.Range(f"H2:H{last}"))), False),
        ("Copy to a range beside", lambda w, X: w.Range(f"F2:F{last}").Copy(w.Range("J2")), False),
        ("a row copied over the list", lambda w, X: w.Range("A2:G2").Copy(w.Range(f"A3:G{last}")), False),
        ("AutoFill two rows down the list", lambda w, X: w.Range("A2:G3").AutoFill(w.Range(f"A2:G{last}")), False),
        ("Merge across the list's rows", lambda w, X: w.Range(f"A2:G{last}").Merge(True), False),
        # ---- the cells a filter shows as SpecialCells(xlCellTypeVisible) gives them: an area for each run of rows
        ("visible cells: a value", lambda w, X: setattr(vis(w, X, "D2:D"), "Value", 5), False),
        ("visible cells: a formula", lambda w, X: setattr(vis(w, X, "G2:G"), "Formula", "=D2*2"), False),
        ("visible cells: Interior.Color", lambda w, X: setattr(vis(w, X).Interior, "Color", 65535), False),
        ("visible cells: Locked", lambda w, X: setattr(vis(w, X), "Locked", False), False),
        ("visible cells: ClearFormats", lambda w, X: vis(w, X).ClearFormats(), False),
        ("visible cells: Validation.Delete, then Add", lambda w, X: longest(
            w, lambda: vis(w, X, "C2:C").Validation.Delete(),
            lambda: vis(w, X, "D2:D").Validation.Add(X.xlValidateWholeNumber, X.xlValidAlertStop, X.xlBetween, "0", "100")), False),
        ("visible cells: FormatConditions.Delete, then Copy", lambda w, X: longest(
            w, lambda: vis(w, X).FormatConditions.Delete(), lambda: vis(w, X).Copy(X.Worksheets.Add(After=w).Range("A1"))), False),
        ("visible cells: EntireRow.Delete", lambda w, X: vis(w, X, "A2:A").EntireRow.Delete(), False),
        ("visible cells: Delete", lambda w, X: vis(w, X).Delete(X.xlShiftUp), False),
        ("visible cells: FillDown", lambda w, X: vis(w, X, "D2:E").FillDown(), False),
        ("visible cells: FillRight, then FillLeft, over every column", lambda w, X: longest(
            w, lambda: vis(w, X).FillRight(), lambda: vis(w, X).FillLeft()), False),
        ("visible cells: Merge across, FillDown beside, UnMerge", lambda w, X: longest(
            w, lambda: vis(w, X, "F2:G").Merge(True), lambda: vis(w, X, "D2:E").FillDown(), lambda: vis(w, X, "F2:G").UnMerge()), False),
        ("visible cells: NumberFormat, HasFormula and Text read", lambda w, X: longest(
            w, lambda: vis(w, X, "E2:E").NumberFormat, lambda: vis(w, X, "F2:F").HasFormula, lambda: vis(w, X, "C2:C").Text), True),
        ("visible cells: Calculate", lambda w, X: vis(w, X, "F2:F").Calculate(), True),
        ("visible cells: ClearComments, then ClearHyperlinks", lambda w, X: longest(
            w, lambda: vis(w, X).ClearComments(), lambda: vis(w, X).ClearHyperlinks()), False),
        ("visible cells: EntireRow.Hidden", lambda w, X: setattr(vis(w, X, "A2:A").EntireRow, "Hidden", True), False),
        ("Copy, PasteSpecial values", paste_values, False),
        ("Copy to a new sheet", copy_out, False),
        ("Replace", lambda w, X: w.Range(f"B2:B{last}").Replace("S3", "Z3"), False),
        ("ClearContents", lambda w, X: w.Range(data).ClearContents(), False),
        ("Clear", lambda w, X: w.Range(data).Clear(), False),
        ("ClearFormats", lambda w, X: w.Range(data).ClearFormats(), False),
        # ---- rows and columns
        ("Rows.Delete of every row", lambda w, X: w.Rows(f"2:{last}").Delete(), False),
        ("Rows.Delete of 200 rows", lambda w, X: w.Rows("50:249").Delete(), False),
        ("Rows.Insert of 200 rows", lambda w, X: w.Rows("50:249").Insert(), False),
        ("the shown cells' EntireRow.Delete", lambda w, X: w.Range(data).SpecialCells(X.xlCellTypeVisible).EntireRow.Delete(), False),
        ("Range.Delete shifting up", lambda w, X: w.Range("A50:G249").Delete(X.xlShiftUp), False),
        ("Range.Insert shifting down", lambda w, X: w.Range("A50:G249").Insert(X.xlShiftDown), False),
        ("Columns.Delete", lambda w, X: w.Columns("C").Delete(), False),
        ("Columns.Insert", lambda w, X: w.Columns("C").Insert(), False),
        ("Rows.Hidden on and off", lambda w, X: (setattr(w.Rows(f"100:{last - 100}"), "Hidden", True), setattr(w.Rows(f"100:{last - 100}"), "Hidden", False)), False),
        ("RowHeight", lambda w, X: setattr(w.Rows(f"2:{last}"), "RowHeight", 18), False),
        ("Columns.AutoFit", lambda w, X: w.Columns("A:G").AutoFit(), False),
        ("Rows.AutoFit", lambda w, X: w.Rows(f"2:{last}").AutoFit(), False),
        ("Group, the outline's levels, Ungroup: the longest", group_levels, False),
        # ---- formats
        ("Font.Bold", lambda w, X: setattr(w.Range(data).Font, "Bold", True), False),
        ("Font.Size", lambda w, X: setattr(w.Range(f"D2:D{last}").Font, "Size", 14), False),
        ("Interior.Color", lambda w, X: setattr(w.Range(data).Interior, "Color", 255), False),
        ("NumberFormat", lambda w, X: setattr(w.Range(f"D2:F{last}"), "NumberFormat", "#,##0.00"), False),
        ("Borders.LineStyle", lambda w, X: setattr(w.Range(data).Borders, "LineStyle", 1), False),
        ("HorizontalAlignment", lambda w, X: setattr(w.Range(data), "HorizontalAlignment", X.xlCenter), False),
        ("WrapText", lambda w, X: setattr(w.Range(f"G2:G{last}"), "WrapText", True), False),
        ("a conditional format", lambda w, X: w.Range(data).FormatConditions.Add(X.xlCellValue, X.xlGreater, "=10"), False),
        ("a color scale", lambda w, X: w.Range(f"D2:D{last}").FormatConditions.AddColorScale(3), False),
        ("a list validation", lambda w, X: w.Range(f"C2:C{last}").Validation.Add(X.xlValidateList, X.xlValidAlertStop, X.xlBetween, "Buy,Sell"), False),
        ("300 notes", notes, False),
        # ---- sorting, filtering, the Data tab
        ("Sort by one key", lambda w, X: w.Range(whole).Sort(Key1=w.Range("E1"), Order1=X.xlDescending, Header=X.xlYes), False),
        ("Sort by two keys", lambda w, X: w.Range(whole).Sort(Key1=w.Range("B1"), Order1=X.xlAscending, Key2=w.Range("E1"), Order2=X.xlDescending, Header=X.xlYes), False),
        ("AutoFilter on a text", lambda w, X: w.Range(whole).AutoFilter(2, "S3"), False),
        ("AutoFilter on a number", lambda w, X: w.Range(whole).AutoFilter(4, ">25"), False),
        ("AutoFilter taken off", lambda w, X: (w.Range(whole).AutoFilter(2, "S3"), w.Range(whole).AutoFilter()), False),
        ("RemoveDuplicates", lambda w, X: w.Range(whole).RemoveDuplicates(2, X.xlYes), False),
        ("Subtotal, its level 2, RemoveSubtotal: the longest", subtotal, False),
        # ---- tables, names, sheets, charts
        ("ListObjects.Add", lambda w, X: w.ListObjects.Add(1, w.Range(whole), None, 1), False),
        ("a ListRow added at the end, inserted, deleted: the longest", list_rows, False),
        ("ShowTotals", lambda w, X: setattr(table(w, X), "ShowTotals", True), False),
        ("a name of the list", lambda w, X: (X.ActiveWorkbook.Names.Add("Data", f"='{w.Name}'!$A$1:$G${last}"), w.Range("Data").Rows.Count), False),
        ("Worksheet.Copy", sheet_copy, False),
        ("a chart of two columns", chart, False),
        ("Calculate", lambda w, X: X.Application.Calculate(), True),
    ]


class Run:
    def __init__(self, a):
        self.a, self.bad, self.missing = a, [], []
        self.p = self.c = self.w = None

    def start(self, state):
        import yc
        from yc import excel as X

        self.stop()
        self.p = yc.launch(hidden=True, exe=self.a.exe, lang="en", timeout=60)
        self.c = yc.connect(target=self.p.pid)
        n, w = self.a.rows, X.Worksheets(1)
        w.Range("A1:G1").Value = [HEAD]
        w.Range(f"A2:E{n + 1}").Value = [[46000 + i % 300, f"S{i % 97}", ("Buy", "Sell")[i * 7 % 5 < 2], i % 50, 1.5 + i % 97] for i in range(n)]
        table = state in ("table", "filtered-table")
        if table:
            w.ListObjects.Add(1, w.Range(f"A1:G{n + 1}"), None, 1)
        w.Range(f"F2:F{n + 1}").Formula = "=[@Qty]*[@Price]" if table else "=D2*E2"
        # (a conditional format and a list validation, as the lists people keep have)
        w.Range(f"A2:G{n + 1}").FormatConditions.Add(X.xlExpression, Formula1="=$D2>40").Interior.Color = 255
        w.Range(f"C2:C{n + 1}").Validation.Add(X.xlValidateList, X.xlValidAlertStop, X.xlBetween, "Buy,Sell")
        if state.startswith("filtered"):
            w.Range(f"A1:G{n + 1}").AutoFilter(3, "Buy")
        self.w = w
        w.Range("A1").Value2
        return X

    def stop(self):
        if self.p is None:
            return
        self.p.kill()
        self.p.wait(15)
        self.p = None

    def run(self) -> list[str]:
        todo = [c for c in calls(self.a.rows) if not self.a.only or any(x.lower() in c[0].lower() for x in self.a.only)]
        print(f"macro_speed: {len(todo)} calls on a list of {self.a.rows} rows: {', '.join(self.a.state)}", flush=True)
        t0 = time.time()
        for state in self.a.state:
            print(f" {state}", flush=True)
            X = None
            for name, call, keeps in todo:
                label = f"{name} ({state})"
                try:
                    if X is None:
                        X = self.start(state)
                    self.c.timeout = self.a.wait
                    t = time.time()
                    part = call(self.w, X)
                    self.w.Range("A1").Value2  # answered once the engine has done it
                    took = part if isinstance(part, Longest) else time.time() - t  # (several steps: the longest of them)
                    if took > self.a.limit:
                        self.bad.append(label)
                    if took > 1:
                        print(f"  {'FAIL' if took > self.a.limit else 'slow'} {name:58s} {took:7.2f} s", flush=True)
                    if not keeps:
                        X = None
                except (AttributeError, NotImplementedError, TypeError) as e:
                    self.missing.append(f"{label}: {type(e).__name__} {str(e)[:70]}")
                    X = None
                except Exception as e:  # noqa: BLE001
                    ended = self.p is None or self.p.poll() is not None
                    waited = "TIMEOUT" in str(e) or "timed out" in str(e).lower()
                    if ended or waited:
                        self.bad.append(label)
                        print(f"  FAIL {name:58s} {'YCGrid ended' if ended else f'no answer in {self.a.wait} s'}", flush=True)
                    else:  # an error the call answers with (a refusal, a member that takes other arguments): not a wait
                        self.missing.append(f"{label}: {type(e).__name__} {str(e)[:70]}")
                    X = None
        self.stop()
        print(f"macro_speed: {len(todo) * len(self.a.state)} calls in {time.time() - t0:.0f} s, {len(self.bad)} failed"
              f"{': ' + '; '.join(self.bad) if self.bad else ''}")
        if self.missing:
            print(f" {len(self.missing)} calls answered with an error (a member that isn't there, or a refusal):")
            for m in self.missing:
                print("   " + m)
        return self.bad


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--rows", type=int, default=300000)
    ap.add_argument("--limit", type=float, default=3, help="seconds a call may take")
    ap.add_argument("--wait", type=int, default=120, help="seconds until a call counts as not answered")
    ap.add_argument("--only", default="", help="calls whose name holds one of these, comma separated")
    ap.add_argument("--state", default="plain,filtered,table,filtered-table", help="the list as it stands, filtered, as a table, as a filtered table")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--list", action="store_true")
    a = ap.parse_args()
    a.only = [x for x in a.only.split(",") if x]
    a.state = [x for x in a.state.split(",") if x]
    if a.list:
        print("\n".join(c[0] for c in calls(10)))
        return 0
    a.exe = os.path.abspath(a.exe)
    sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    return 1 if Run(a).run() else 0


if __name__ == "__main__":
    sys.exit(main())
