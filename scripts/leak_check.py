# SPDX-License-Identifier: Apache-2.0
r"""What an everyday operation leaves behind when it is done hundreds of times: memory, handles, threads, GDI objects.

    <YCGrid>\runtime\python\python.exe -E -s scripts\leak_check.py [--times 300] [--rows 3000] [--only sort,chart] [--exe path]

A trader keeps YCGrid open all day. An operation that keeps a little memory, a handle or a thread each time it is done
is nothing in a test that does it once, and the end of the afternoon in real use. Each operation here is done and taken
back (typed and undone, a chart made and deleted, a copy saved), or is what a feed does all day (prices pushed, a live
table's rows updated), --times times on a list of --rows rows,
in one hidden YCGrid, and the program's private bytes, handles, threads, GDI and USER objects are read every tenth
time. What still goes up over the second half of the run is a leak: the first half lets caches and pools fill.

A count (handles, threads, GDI, USER) fails when it grew by more than one every ten times; memory when it grew by more
than --kb KB each time and by 2 MB in all (less is the heap finding its size, which a short run takes for growth; the
Undo list keeps what it is given, up to its limit: the operations undo what they do, so it stays as long as it was). Memory that looks kept is read again 70 s later: a closed window's buffers are given back
after a minute, and what the Undo list drops is freed on another thread. Prints the growth of each, and exits 1 when
one fails.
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
    def __init__(self, a):
        self.a = a
        sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
        import psutil
        import yc

        self.p = yc.launch(hidden=True, exe=a.exe, lang="en")
        self.c = yc.connect(target=self.p.pid)
        self.proc = psutil.Process(self.p.pid)
        k = ctypes.WinDLL("kernel32", use_last_error=True)
        k.OpenProcess.restype = ctypes.c_void_p
        self.handle = k.OpenProcess(0x0400, False, self.p.pid)   # PROCESS_QUERY_INFORMATION
        self.user32 = ctypes.WinDLL("user32", use_last_error=True)
        self.user32.GetGuiResources.argtypes = [ctypes.c_void_p, ctypes.c_uint]
        self.folder = tempfile.mkdtemp(prefix="yc_leak_")
        self.bad: list[str] = []
        self.turn = 0

    def inp(self, script: str):
        self.c.request("ui.input", {"script": script, "timeout_ms": 100000}, timeout=110)
        self.c.request("ui.input", {"script": "w:1", "timeout_ms": 100000}, timeout=110)

    def settle(self):
        from yc import excel as X

        X.ActiveSheet.Range("A1").Value2   # answered once the engine has done what was asked before

    def counts(self) -> dict[str, float]:
        m = self.proc.memory_info()
        return {"KB": m.private / 1024, "handles": self.proc.num_handles(), "threads": self.proc.num_threads(),
                "GDI": self.user32.GetGuiResources(self.handle, 0), "USER": self.user32.GetGuiResources(self.handle, 1)}

    def build(self):
        from yc import excel as X

        n, w = self.a.rows, X.Worksheets(1)
        w.Range("A1:G1").Value = [HEAD]
        w.Range(f"A2:E{n + 1}").Value = [[46000 + i % 300, f"S{i % 97}", ("Buy", "Sell")[i * 7 % 5 < 2], i % 50, 1.5 + i % 97] for i in range(n)]
        w.Range(f"F2:F{n + 1}").Formula = "=D2*E2"
        w.Range("I1").Formula = f"=SUM(F2:F{n + 1})"
        w.Range("I2").Formula = f'=SUMIFS(F2:F{n + 1},B2:B{n + 1},"S3")'
        X.Application.DisplayAlerts = False
        return w

    def operations(self, w):
        from yc import excel as X
        import yc

        n = self.a.rows + 1
        block = [[i, f"x{i}", i * 0.5] for i in range(200)]

        def chart():
            co = w.ChartObjects().Add(600, 20, 400, 250)
            co.Chart.SetSourceData(w.Range("D1:E200"))
            self.inp("w:2")
            co.Delete()

        def chart_of_list():
            # (what a chart read stays as it was while the list goes on changing: a chart that is gone must not keep it)
            co = w.ChartObjects().Add(600, 20, 400, 250)
            co.Chart.SetSourceData(w.Range(f"D1:E{n}"))
            self.inp("w:2")
            w.Range(f"E2:E{n}").Value = [[1.5 + (i + self.turn) % 97] for i in range(n - 1)]
            self.turn += 1
            self.inp("k:c-Z|w:1")
            co.Delete()

        def pivot():
            ws = X.Worksheets.Add()
            pt = X.ActiveWorkbook.PivotCaches().Create(X.xlDatabase, f"'{w.Name}'!R1C1:R{n}C7").CreatePivotTable(ws.Range("A3"), "P1")
            pt.PivotFields("Symbol").Orientation = X.xlRowField
            pt.AddDataField(pt.PivotFields("Qty"), "Sum of Qty", X.xlSum)
            ws.Delete()
            w.Activate()

        def sheet():
            X.Worksheets.Add().Delete()
            w.Activate()

        def figure():
            from yc import plot

            fig = plot.figure("leak", size=(400, 300))
            fig.axes().line(list(range(500)), [i * 0.5 for i in range(500)])
            self.inp("w:2")
            fig.close()

        def table():
            lo = w.ListObjects.Add(1, w.Range("K1:M60"), XlListObjectHasHeaders=1)
            self.inp("w:1")
            lo.Unlist()

        def rule():
            fc = w.Range(f"A2:G{n}").FormatConditions.Add(X.xlExpression, Formula1="=$D2>40")
            fc.Interior.Color = 255
            self.inp("w:1")
            fc.Delete()

        # what a feed does all day: prices pushed to bound cells and to =QUOTE cells, a live table's rows updated by key
        topics = X.Application.Topics
        ids = topics.Register([f"leak{i}" for i in range(200)])
        w.Range("O2:O201").BindTopics(ids)
        w.Range("P2:P201").Formula = '=QUOTE("leak"&ROW()-2)*2'
        keys = list(range(200))
        from yc import data

        live = data.bind(w, {"id": keys, "bid": [0.0] * 200, "seen": [""] * 200}, key="id", name="LeakLive", at="R1", record=False)

        def pushed():
            self.turn += 1
            topics.Push(ids, [self.turn + i * 0.01 for i in range(200)])

        def fed():
            self.turn += 1
            live.update({"id": keys, "bid": [self.turn + i * 0.5 for i in range(200)], "seen": [f"09:{self.turn % 60:02d}:{i % 60:02d}.{self.turn}" for i in range(200)]}, wait=True)

        return [
            ("prices pushed to bound and =QUOTE cells", pushed),
            ("a live table's rows updated", fed),
            ("type a cell, undo", lambda: self.inp("g:D5|t:7|k:Enter|k:c-Z")),
            ("sort, undo", lambda: self.inp("g:E3|x:SortAscending|k:c-Z")),
            ("filter on and off", lambda: (w.Range(f"A1:G{n}").AutoFilter(3, "Buy"), w.Range(f"A1:G{n}").AutoFilter(3))),
            ("copy, paste, undo", lambda: self.inp("g:A2:G200|k:c-C|g:K2|k:c-V|k:Escape|k:c-Z")),
            ("insert a row, undo", lambda: self.inp("g:20:20|k:c-S-Equal|k:c-Z")),
            ("bold, undo", lambda: self.inp(f"g:A2:G{n}|k:c-B|k:c-Z")),
            ("fill a formula, undo", lambda: self.inp(f"g:H2:H{n}|t:=D2+1|k:c-Enter|k:c-Z")),
            ("write a block, undo", lambda: (setattr(w.Range("K2:M201"), "Value", block), self.inp("k:c-Z"))),
            ("read the list", lambda: w.Range(f"A1:G{n}").Value),
            ("calculate everything", lambda: X.Application.CalculateFull()),
            ("a chart made and deleted", chart),
            ("a chart of the list, the list changed", chart_of_list),
            ("a PivotTable made and removed", pivot),
            ("a sheet added and deleted", sheet),
            ("a table made and taken back", table),
            ("a conditional format, deleted", rule),
            ("a shape made and deleted", lambda: w.Shapes.AddShape(1, 300, 40, 120, 60).Delete()),
            ("a name defined and deleted", lambda: X.ActiveWorkbook.Names.Add("Leak_1", "=Sheet1!$A$1").Delete()),
            ("a note written and cleared", lambda: (w.Range("K5").AddComment("a note"), w.Range("K5").ClearComments())),
            ("save a copy", lambda: X.ActiveWorkbook.SaveCopyAs(os.path.join(self.folder, "copy.ycg"))),
            ("save an Excel copy", lambda: X.ActiveWorkbook.SaveCopyAs(os.path.join(self.folder, "copy.xlsx"))),
            ("a dialog opened and closed", lambda: self.inp("g:D5|x:FormatCellsFontDialog|w:3|k:Escape")),
            ("a picture of the window", lambda: yc.ui.screenshot(os.path.join(self.folder, "shot.png"))),
            # (last: a closed window's buffers go a minute later, while the next operation would be measured)
            ("a figure made and closed", figure),
        ]

    def one(self, name: str, work) -> None:
        samples: list[dict[str, float]] = []
        t0 = time.time()
        for i in range(self.a.times):
            work()
            if i % 10 == 9:
                self.settle()
                samples.append(self.counts())
        half = samples[len(samples) // 2:]
        times = 10 * (len(half) - 1)
        growth = {k: (half[-1][k] - half[0][k]) / max(1, times) for k in half[0]}
        leaks = [k for k in ("handles", "threads", "GDI", "USER") if growth[k] > 0.1 and half[-1][k] - half[0][k] >= 3]
        later = ""
        kept = lambda: growth["KB"] > self.a.kb and growth["KB"] * times > 2048   # noqa: E731
        if kept():
            time.sleep(70)
            self.inp("w:5")
            now = self.counts()["KB"]
            growth["KB"] = (now - half[0]["KB"]) / max(1, times)
            later = "  (read again after 70 s)"
            if kept():
                leaks.append("KB")
        if leaks:
            self.bad.append(name)
        print(f"  {'FAIL' if leaks else 'ok  '} {name:34s} each time: {growth['KB']:+8.2f} KB  {growth['handles']:+6.2f} handles  {growth['threads']:+5.2f} threads  "
              f"{growth['GDI']:+5.2f} GDI  {growth['USER']:+5.2f} USER   ({time.time() - t0:.0f} s){later}{'   <- ' + ', '.join(leaks) if leaks else ''}", flush=True)

    def run(self) -> list[str]:
        try:
            w = self.build()
            only = [x for x in self.a.only.split(",") if x]
            first = self.counts()
            print(f"a list of {self.a.rows} rows, each operation {self.a.times} times; at the start {first['KB'] / 1024:.0f} MB, {first['handles']:.0f} handles, "
                  f"{first['threads']:.0f} threads", flush=True)
            for name, work in self.operations(w):
                if only and not any(x in name for x in only):
                    continue
                try:
                    self.one(name, work)
                except Exception as e:  # noqa: BLE001
                    self.bad.append(name)
                    print(f"  FAIL {name}: {'YCGrid ended' if self.p.poll() is not None else str(e)[:200]}", flush=True)
                    if self.p.poll() is not None:
                        break
            last = self.counts()
            print(f"at the end {last['KB'] / 1024:.0f} MB, {last['handles']:.0f} handles, {last['threads']:.0f} threads", flush=True)
        finally:
            self.p.terminate()
        return self.bad


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--times", type=int, default=300)
    ap.add_argument("--rows", type=int, default=3000)
    ap.add_argument("--kb", type=float, default=8.0, help="memory an operation may keep each time, in KB")
    ap.add_argument("--only", default="", help="operations whose name holds one of these, comma separated")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    a = ap.parse_args()
    bad = Run(a).run()
    print(f"leak_check: {len(bad)} leaking{': ' + ', '.join(bad) if bad else ''}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
