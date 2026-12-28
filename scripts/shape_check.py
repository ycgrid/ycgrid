# SPDX-License-Identifier: Apache-2.0
r"""What is drawn from data of awkward shapes: every kind of chart, sparkline and data bar (docs/random-testing.md).

    <YCGrid>\runtime\python\python.exe -E -s scripts\shape_check.py [--rows 1,2,3000,300000] [--shapes zeros,same]
        [--only 3D,Pie] [--limit 5] [--exe path] [--list]

A picture is worked out from its data's lowest and highest value, their difference, their sum: zeros, one value all
the way down, nothing, text, errors and numbers too large for a pixel are where that goes wrong, and it goes wrong in
every frame the picture is on screen (a 3-D area chart of a column of zeros stopped the window for 40 s a frame). Each
shape of data is written down a column, at each length, and every kind of chart is inserted from it as its button
does, then a sparkline of each type beside it, then data bars, a color scale and an icon set over it. A kind fails
when YCGrid ends or doesn't answer in --limit seconds, when a frame with it on screen takes more than 150 ms, or when a
drawing check of ImGui fails.
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))

# a column of n values of that shape
SHAPES = {
    "zeros": lambda n: [0] * n,
    "same": lambda n: [7.5] * n,
    "empty": lambda n: [None] * n,
    "text": lambda n: ["x"] * n,
    "errors": lambda n: ["=NA()"] * n,
    "negative": lambda n: [-(i % 50) - 1 for i in range(n)],
    "both_signs": lambda n: [(i % 21) - 10 for i in range(n)],
    "back_to_zero": lambda n: [i % 50 for i in range(n)],  # every 50th is zero (so is every 150th, which a thinned chart takes)
    "huge": lambda n: [1e300 * (i % 3 + 1) for i in range(n)],
    "tiny": lambda n: [1e-300 * (i % 3 + 1) for i in range(n)],
    "one_spike": lambda n: [1e9 if i == n // 2 else 0 for i in range(n)],
    "mixed": lambda n: [(None, 3, "a", -2, 0, "=1/0", True)[i % 7] for i in range(n)],
    "dates": lambda n: [46000 + i for i in range(n)],
    "ends_empty": lambda n: [i % 9 + 1 if i < max(1, n // 100) else None for i in range(n)],  # a few values, then nothing
}
# the conditional formats that draw a picture in the cell
PICTURES = {
    "data bars": lambda r, X: r.FormatConditions.AddDatabar(),
    "color scale": lambda r, X: r.FormatConditions.AddColorScale(3),
    "icon set": lambda r, X: r.FormatConditions.AddIconSetCondition(),
}


class Run:
    def __init__(self, a):
        self.a, self.bad, self.done, self.nothing = a, [], 0, 0
        self.p = self.c = self.w = None

    def start(self, values):
        import yc
        from yc import excel as X

        self.stop()
        self.p = yc.launch(hidden=True, exe=self.a.exe, lang="en", timeout=60)
        self.c = yc.connect(target=self.p.pid)
        self.w = X.Worksheets(1)
        n = len(values)
        self.w.Range("B1").Value2 = "v"
        formulas = [v for v in values[:8] if isinstance(v, str) and v.startswith("=")]
        if formulas:  # (a column of formulas: written as such)
            self.w.Range(f"B2:B{n + 1}").Formula = [[v if isinstance(v, str) and v.startswith("=") else ("" if v is None else v)] for v in values]
        else:
            self.w.Range(f"B2:B{n + 1}").Value = [[v] for v in values]
        self.w.Range("A1").Value2
        self.n = n

    def stop(self):
        if self.p is None:
            return
        self.p.kill()
        self.p.wait(15)
        self.p = None

    def inp(self, script, seconds=None):
        seconds = seconds or self.a.limit
        done = self.c.request("ui.input", {"script": script, "timeout_ms": int(seconds * 1000)}, timeout=seconds + 5)
        if not done.get("done", True):
            raise TimeoutError(f"no answer in {seconds:g} s")

    def frames(self):
        """The longest of the frames drawn now, and the drawing checks that failed since the last call."""
        first = self.c.request("perf.stats", {}, timeout=self.a.limit)["frames"]
        self.inp("w:6")
        s = self.c.request("perf.stats", {}, timeout=self.a.limit)
        got = self.c.request("perf.stats", {"last": max(1, s["frames"] - first), "each": True}, timeout=self.a.limit)
        each = sorted(got.get("frame_cpu_each_ms") or [got["frame_cpu_max_ms"]])  # (a YCGrid from before "each": the longest)
        st = self.c.request("ui.state", {}, timeout=self.a.limit)
        return each[max(0, len(each) - 4)], int(st.get("imgui_asserts", 0)), str(st.get("imgui_assert_last", ""))

    def one(self, name, values, make, undo, there=None):
        """make() puts the picture on the sheet; undo() takes it off again; there() says whether it is on the sheet."""
        self.done += 1
        try:
            if self.p is None or self.p.poll() is not None:
                self.start(values)
            _, asserts0, _ = self.frames()
            t = time.time()
            make()
            self.w.Range("A1").Value2
            frame, asserts, last = self.frames()
            took = time.time() - t
            if there and not there():
                self.nothing += 1  # (a kind that asks first, or that such data gives nothing to draw)
            why = ""
            if took > self.a.limit:
                why = f"took {took:.1f} s"
            elif frame > 150:
                why = f"a frame of {frame:.0f} ms with it on screen"
            elif asserts != asserts0:
                why = f"a drawing check failed: {last[:160]}"
            if why:
                self.bad.append(name)
                print(f"  FAIL {name}: {why}", flush=True)
            undo()
        except Exception as e:  # noqa: BLE001
            ended = self.p is None or self.p.poll() is not None
            self.bad.append(name)
            print(f"  FAIL {name}: {'YCGrid ended' if ended else 'YCGrid stopped answering: ' + str(e)[:120]}", flush=True)
            self.stop()

    def run(self) -> list[str]:
        import yc
        from yc import excel as X
        from yc import ui

        p = yc.launch(hidden=True, exe=self.a.exe, lang="en", timeout=60)
        try:
            yc.connect(target=p.pid)
            kinds = sorted(c["id"] for c in ui.commands() if c["id"].startswith("InsertChart") and not re.search(r"Menu$|Dialog$|Object$|Sheet$|More", c["id"]))
        finally:
            p.terminate()
            p.wait(15)
        if self.a.only:
            kinds = [k for k in kinds if any(x in k for x in self.a.only)]
        shapes = [s for s in SHAPES if not self.a.shapes or s in self.a.shapes]
        print(f"shape_check: {len(kinds)} kinds of chart, 3 of sparkline and {len(PICTURES)} of picture in a cell, from {len(shapes)} shapes of data "
              f"of {', '.join(str(n) for n in self.a.rows)} rows", flush=True)
        t0 = time.time()
        for n in self.a.rows:
            for shape in shapes:
                values = SHAPES[shape](n)
                where = f"{shape} x {n}"
                self.start(values)
                sel = f"B1:B{n + 1}"
                for kind in kinds:
                    self.one(f"{kind} of {where}", values, lambda k=kind: self.inp(f"g:{sel}|w:2|x:{k}|w:4"),
                             lambda: (self.inp("k:Escape|w:1"), [co.Delete() for co in list(self.w.ChartObjects())]),
                             lambda: self.w.ChartObjects().Count > 0)
                if self.a.only:
                    continue
                rows = min(n, 400)  # a sparkline for each of the first rows, each of the column's first cells across
                for k, kind in enumerate((X.xlSparkLine, X.xlSparkColumn, X.xlSparkColumnStacked100)):
                    self.one(f"sparkline {k + 1} of {where}", values,
                             lambda kd=kind: self.w.Range("D2").SparklineGroups.Add(kd, f"B2:B{rows + 1}"),
                             lambda: self.w.Range("D2").SparklineGroups.ClearGroups())
                for label, make in PICTURES.items():
                    self.one(f"{label} of {where}", values, lambda mk=make: (mk(self.w.Range(f"B2:B{n + 1}"), X), self.inp("g:B2|w:2")),
                             lambda: self.w.Range(f"B2:B{n + 1}").FormatConditions.Delete())
        self.stop()
        print(f"shape_check: {self.done} pictures in {time.time() - t0:.0f} s ({self.nothing} charts weren't made), {len(self.bad)} failed"
              f"{': ' + '; '.join(self.bad) if self.bad else ''}")
        return self.bad


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--rows", default="1,2,3000,300000", help="the lengths of the column, comma separated")
    ap.add_argument("--shapes", default="", help="shapes of data, comma separated (--list names them)")
    ap.add_argument("--only", default="", help="kinds of chart whose command holds one of these, comma separated (and no sparklines or cell pictures)")
    ap.add_argument("--limit", type=float, default=5, help="seconds a picture may take to appear")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--list", action="store_true")
    a = ap.parse_args()
    if a.list:
        print("\n".join(SHAPES))
        return 0
    a.exe = os.path.abspath(a.exe)
    a.rows = [int(x) for x in a.rows.split(",") if x]
    a.shapes = [x for x in a.shapes.split(",") if x]
    a.only = [x for x in a.only.split(",") if x]
    unknown = [x for x in a.shapes if x not in SHAPES]
    if unknown:
        print("no such shape: " + ", ".join(unknown))
        return 2
    sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    return 1 if Run(a).run() else 0


if __name__ == "__main__":
    sys.exit(main())
