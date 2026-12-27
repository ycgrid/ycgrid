# SPDX-License-Identifier: Apache-2.0
r"""How long everyday operations take on a long list: which ones make a person wait (docs/random-testing.md).

    <YCGrid>\runtime\python\python.exe -E -s scripts\everyday_speed.py [--rows 300000] [--shape table|list] [--only sort,delete] [--cores 2]
        [--exe path]

The list is one people keep: calculated columns, a filter, a conditional format that reads its own row, a list validation,
totals and a dynamic array beside it. Each operation is done with its keys on all of the rows, then on the rows a filter
shows, and undone. An operation or its Undo that takes more than --limit seconds (3), and a frame of more than one second,
is a failure: what goes a row at a time through a filtered list is quick on 400 rows and never ends on 300,000.
--cores runs YCGrid on that many processor cores, as a small laptop does: 24 of them hide work that grows with the
square of the rows.
"""
from __future__ import annotations

import argparse
import ctypes
import os
import sys
import tempfile
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
HEAD = ["Date", "Symbol", "Side", "Qty", "Price", "Amount", "Note"]


class Run:
    def __init__(self, a, table: bool):
        import yc

        self.a, self.table, self.bad = a, table, []
        self.p = yc.launch(hidden=True, exe=a.exe, lang="en")
        self.c = yc.connect(target=self.p.pid)
        self.only = [x for x in a.only.split(",") if x]

    def inp(self, script: str):
        done = self.c.request("ui.input", {"script": script, "timeout_ms": 100000}, timeout=110)
        self.c.request("ui.input", {"script": "w:2", "timeout_ms": 100000}, timeout=110)
        return done

    def settle(self):
        from yc import excel as X

        X.ActiveSheet.Range("A1").Value2   # answered once the engine has done what was asked before

    def step(self, name: str, work, undo: bool = True, limit: float = 0.0):
        if self.only and not any(x in name for x in self.only):
            return
        limit = limit or self.a.limit
        first, t = self.c.request("perf.stats", {})["frames"], time.time()
        try:
            work()
            self.settle()
        except Exception as e:  # noqa: BLE001
            self.bad.append(name)
            print(f"  FAIL {name}: after {time.time() - t:.1f} s: {str(e)[:200]}", flush=True)
            if self.p.poll() is not None or "TIMEOUT" in str(e):
                raise
            return
        took = time.time() - t
        frames = self.c.request("perf.stats", {})["frames"] - first
        frame = self.c.request("perf.stats", {"last": max(1, frames)})["frame_cpu_max_ms"] / 1000
        back = 0.0
        if undo:
            t = time.time()
            self.inp("k:c-Z")
            self.settle()
            back = time.time() - t
        slow = took > limit or back > limit or frame > 1.0
        if slow:
            self.bad.append(name)
        print(f"  {'FAIL' if slow else 'ok  '} {name:30s} {took:6.2f} s   undo {back:5.2f} s   longest frame {frame:5.2f} s", flush=True)

    def build(self):
        from yc import excel as X

        n, w = self.a.rows, X.Worksheets(1)
        w.Range("A1:G1").Value = [HEAD]
        w.Range(f"A2:E{n + 1}").Value = [[46000 + i % 300, f"S{i % 97}", ("Buy", "Sell")[i * 7 % 5 < 2], i % 50, 1.5 + i % 97] for i in range(n)]
        if self.table:
            w.ListObjects.Add(1, w.Range(f"A1:G{n + 1}"), XlListObjectHasHeaders=1)
        w.Range(f"F2:F{n + 1}").Formula = "=[@Qty]*[@Price]" if self.table else "=D2*E2"
        w.Range("I1").Formula = f"=SUM(F2:F{n + 1})"
        w.Range("I2").Formula = f'=SUMIFS(F2:F{n + 1},B2:B{n + 1},"S3")'
        w.Range("K1").Formula2 = f"=UNIQUE(B2:B{n + 1})"
        w.Range(f"A2:G{n + 1}").FormatConditions.Add(X.xlExpression, Formula1="=$D2>40").Interior.Color = 255
        w.Range(f"C2:C{n + 1}").Validation.Add(X.xlValidateList, X.xlValidAlertStop, X.xlBetween, "Buy,Sell")
        return w

    def edits(self, w, filtered: bool):
        from yc import excel as X

        last = self.a.rows + 1

        def to_new_sheet():
            self.inp(f"g:A1:G{last}|k:c-C|w:2")
            X.Worksheets.Add()
            self.inp("g:A1|k:c-V|w:3|k:Escape")

        self.step("type a cell", lambda: self.inp("g:D5|t:7|k:Enter"))
        self.step("clear a column", lambda: self.inp(f"g:D2:D{last}|k:Delete"))
        self.step("type into all with Ctrl+Enter", lambda: self.inp(f"g:G2:G{last}|t:x|k:c-Enter"))
        self.step("bold", lambda: self.inp(f"g:A2:G{last}|k:c-B"))
        self.step("number format", lambda: setattr(w.Range(f"E2:E{last}"), "NumberFormat", "0.00"))
        self.step("borders", lambda: setattr(w.Range(f"A2:G{last}").Borders, "LineStyle", 1))
        self.step("copy to a new sheet", to_new_sheet, undo=False)
        X.Application.DisplayAlerts = False
        if X.ActiveSheet.Name != w.Name:
            X.ActiveSheet.Delete()
        w.Activate()
        self.step("copy, paste values", lambda: self.inp(f"g:D2:D{last}|k:c-C|g:G2|x:PasteValues|w:3|k:Escape"))
        self.step("fill down", lambda: self.inp(f"g:G2:G{last}|k:c-D"))
        self.step("fill a formula", lambda: self.inp(f"g:G2:G{last}|t:=D2+1|k:c-Enter"))
        self.step("paste a cell over a column", lambda: self.inp(f"g:D2|k:c-C|g:D2:D{last}|k:c-V|w:2|k:Escape"))
        # (beside a count and a balance for each row every column it changes is calculated again: macro_speed times the
        # paste alone)
        self.step("paste a row over the list", lambda: self.inp(f"g:A2:G2|k:c-C|g:A3:G{last}|k:c-V|w:2|k:Escape"), limit=max(8, self.a.limit))
        if filtered:  # (beside it: a table is asked whether it grows, once for all the runs the filter leaves)
            self.step("a formula beside it with Ctrl+Enter", lambda: self.inp(f"g:H2:H{last}|t:=D2*2|k:c-Enter"))
        self.step("sort", lambda: self.inp("g:E3|x:SortAscending"), limit=max(5, self.a.limit))
        self.step("insert a row", lambda: self.inp("g:20:20|k:c-S-Equal"))
        self.step("insert a column", lambda: self.inp("g:C:C|k:c-S-Equal"))
        self.step("delete a column", lambda: self.inp("g:C:C|k:c-Minus"))
        self.step("hide rows", lambda: self.inp("g:10:5000|x:HideRows"))
        self.step("replace all", lambda: w.Range(f"B2:B{last}").Replace("S3", "Z3"))
        self.step("autofit", lambda: w.Columns("A:G").AutoFit())
        if self.table and not filtered:  # (rows of the table by their cells: each run of them is one move of the cells)
            self.step("insert 200 table rows", lambda: self.inp("g:A50:G249|x:InsertTableRowsAbove"))
            self.step("delete 200 table rows", lambda: self.inp("g:A50:G249|x:DeleteTableRows"))
            self.step("totals for every row (AutoSum)", lambda: self.inp(f"g:A1:G{last}|x:AutoSum"))
        self.step("delete rows", lambda: self.inp(f"g:50:{last - 50}|k:c-Minus"))
        if not filtered:
            self.step("remove duplicates", lambda: w.Range(f"A1:G{last}").RemoveDuplicates(2, 1))

    def whole(self, w):
        """What is made from the list, and its files."""
        from yc import excel as X

        n = self.a.rows
        last = n + 1
        self.step("a count for each row", lambda: setattr(w.Range(f"M2:M{last}"), "Formula", f"=COUNTIFS($B$2:$B${last},B2)"))
        self.step("a lookup for each row", lambda: setattr(w.Range(f"M2:M{last}"), "Formula", f"=XLOOKUP(B2,$B$2:$B${last},$E$2:$E${last})"))
        self.step("a running count", lambda: setattr(w.Range(f"M2:M{last}"), "Formula", "=COUNTIF(B$2:B2,B2)"))
        self.step("a running total", lambda: setattr(w.Range(f"M2:M{last}"), "Formula", "=SUM(D$2:D2)"))

        self.step("a window of dates", lambda: setattr(w.Range(f"M2:M{last}"), "Formula",
                                                       f'=SUMIFS($D$2:$D${last},$A$2:$A${last},">="&A2,$A$2:$A${last},"<="&A2)'))

        # two functions in one formula, and totals over a running balance: what one shares, the other may not
        for name, formula in (
            ("a cumulative share", f"=SUM(D$2:D2)/SUM(D$2:D${last})"),
            ("a drawdown and a count", f"=MAX(O$2:O2)-O2+COUNTIF(C$2:C${last},C2)"),
            ("a total at each first", f'=IF(COUNTIF(B$2:B2,B2)=1,SUMIF(B$2:B${last},B2,O$2:O${last}),"")'),
            ("a total for each row", f"=SUMIF(C$2:C${last},C2,O$2:O${last})"),
            ("a position by symbol", '=SUMIFS(D$2:D2,B$2:B2,B2,C$2:C2,"Buy")-SUMIFS(D$2:D2,B$2:B2,B2,C$2:C2,"Sell")'),
            ("a rank in its symbol", f'=COUNTIFS(C$2:C${last},C2,O$2:O${last},">"&O2)+1'),
            ("a total the old way", f"=SUMPRODUCT((B$2:B${last}=B2)*D$2:D${last})"),
            ("a rank the old way", f"=SUMPRODUCT((C$2:C${last}=C2)*(O$2:O${last}>O2))+1"),
            ("the price before, the old way", "=IFERROR(LOOKUP(2,1/(B$1:B1=B2),E$1:E1),0)"),
            ("the symbols so far", "=ROWS(UNIQUE(B$2:B2))"),
            ("the last quote before", f'=XLOOKUP(O2-0.5,O$2:O${last},D$2:D${last},"",-1)'),
            ("the number of a row shown", "=SUBTOTAL(3,B$2:B2)"),
            ("the middle price so far", "=MEDIAN(E$2:E2)"),
            ("the deviation so far", "=STDEV.S(E$2:E2)"),
            ("a total up to its date", f'=SUMIFS(F$2:F${last},A$2:A${last},"<="&A2)'),
        ):
            def together(f=formula):
                w.Range(f"O2:O{last}").Formula = '=N(O1)+IF(C2="Buy",-D2,D2)'
                w.Range(f"M2:M{last}").Formula = f
                w.Range("D2").Value = 3   # the balance and all that reads it, at once

            self.step(name, together, undo=False, limit=10)   # (three calculations)

        def windows():   # the average, the place between the high and the low, the rank, of the last 200 rows
            w.Range(f"M201:M{last}").Formula = "=AVERAGE(E2:E201)"
            w.Range(f"N201:N{last}").Formula = "=(E201-MIN(E2:E201))/(MAX(E2:E201)-MIN(E2:E201))"
            w.Range(f"O201:O{last}").Formula = "=RANK(E201,E2:E201)+SUM(E$2:E201)"

        def manual():
            X.Application.Calculation = X.xlCalculationManual
            w.Range(f"M2:M{last}").Formula = "=SUM(D$2:D2)"
            w.Range(f"N2:N{last}").Formula = f"=COUNTIFS($B$2:$B${last},B2)"
            w.Range("D2").Value = 5
            w.Calculate()
            X.Application.Calculation = X.xlCalculationAutomatic

        self.step("windows of 200 rows", windows, undo=False)
        self.step("all of them again", lambda: w.Range(f"E2:E{last}").Replace("1", "2"), undo=False, limit=10)
        self.step("manual calculation", manual, undo=False)
        w.Range(f"M2:O{last}").ClearContents()

        def pivot():
            pt = X.ActiveWorkbook.PivotCaches().Create(X.xlDatabase, f"'{w.Name}'!R1C1:R{last}C7").CreatePivotTable(w.Range("P3"), "P1")
            pt.PivotFields("Symbol").Orientation = X.xlRowField
            pt.PivotFields("Side").Orientation = X.xlColumnField
            pt.AddDataField(pt.PivotFields("Qty"), "Sum of Qty", X.xlSum)

        def chart():
            w.ChartObjects().Add(600, 20, 400, 250).Chart.SetSourceData(w.Range(f"D1:E{last}"))
            self.inp("w:5")

        self.step("a PivotTable", pivot, undo=False)
        self.step("a chart", chart, undo=False)
        folder = tempfile.mkdtemp(prefix="yc_speed_")
        for ext in ("ycg", "xlsx", "csv"):
            path = os.path.join(folder, "list." + ext)
            self.step(f"save .{ext}", lambda p=path: X.ActiveWorkbook.SaveCopyAs(p), undo=False, limit=15)
            self.step(f"open .{ext}", lambda p=path: X.Workbooks.Open(p), undo=False, limit=15)
            if os.path.exists(os.path.join(folder, "list.ycg")):   # (--only may have left it out)
                X.Workbooks.Open(os.path.join(folder, "list.ycg"))

    def run(self) -> list[str]:
        try:
            print(f"{'table' if self.table else 'list'} of {self.a.rows} rows", flush=True)
            w = self.build()
            self.settle()
            self.edits(w, False)
            print(" the rows a filter shows", flush=True)
            self.step("filter", lambda: w.Range(f"A1:G{self.a.rows + 1}").AutoFilter(3, "Buy"), undo=False)
            self.edits(w, True)
            self.step("show all", lambda: w.Range(f"A1:G{self.a.rows + 1}").AutoFilter(3), undo=False)
            print(" beside a count, a running total and a balance for each row", flush=True)
            last = self.a.rows + 1
            w.Range(f"M2:M{last}").Formula = f"=COUNTIFS($B$2:$B${last},B2)"
            w.Range(f"N2:N{last}").Formula = "=SUM(D$2:D2)"
            w.Range(f"O2:O{last}").Formula = '=N(O1)+IF(C2="Buy",-D2,D2)'
            self.settle()
            self.edits(w, False)
            print(" and the rows a filter shows beside them", flush=True)
            w.Range(f"A1:G{last}").AutoFilter(3, "Buy")
            self.edits(w, True)
            w.Range(f"A1:G{last}").AutoFilter(3)
            w.Range(f"M2:O{last}").ClearContents()
            # a macro's way to drop what a filter shows: the rows go in one shift, not a run of them at a time (on a copy of
            # the sheet: the list stays whole for what is made from it)
            from yc import excel as X

            w.Copy(After=w)
            twin = X.Worksheets(w.Index + 1)
            self.step("filter, then Rows.Delete from Python", lambda: (twin.Range(f"A1:G{last}").AutoFilter(3, "Buy"), twin.Rows(f"2:{last}").Delete()), undo=False)
            X.Application.DisplayAlerts = False
            twin.Delete()
            w.Activate()
            print(" made from the list", flush=True)
            self.whole(w)
        except Exception as e:  # noqa: BLE001
            self.bad.append("stopped")
            print(f"  FAIL stopped: {'YCGrid ended' if self.p.poll() is not None else str(e)[:300]}", flush=True)
        finally:
            self.p.terminate()
            self.p.wait(10)
        return self.bad


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--rows", type=int, default=300000)
    ap.add_argument("--shape", choices=["table", "list", "both"], default="both")
    ap.add_argument("--only", default="", help="operations whose name holds one of these, comma separated")
    ap.add_argument("--limit", type=float, default=5)
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--cores", type=int, default=0, help="processor cores YCGrid may use (0: all)")
    ap.add_argument("--first-core", type=int, default=0, help="the first of them, for runs side by side")
    a = ap.parse_args()
    a.exe = os.path.abspath(a.exe)
    sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if a.cores:   # YCGrid inherits it
        k = ctypes.WinDLL("kernel32", use_last_error=True)
        k.GetCurrentProcess.restype = ctypes.c_void_p
        k.SetProcessAffinityMask.argtypes = [ctypes.c_void_p, ctypes.c_size_t]
        if not k.SetProcessAffinityMask(k.GetCurrentProcess(), ((1 << a.cores) - 1) << a.first_core):
            raise ctypes.WinError(ctypes.get_last_error())
    bad = []
    for shape in ("table", "list"):
        if a.shape in (shape, "both"):
            bad += [f"{shape}: {x}" for x in Run(a, shape == "table").run()]
    print(f"everyday_speed: {len(bad)} slow{': ' + '; '.join(bad) if bad else ''}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
