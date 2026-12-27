# SPDX-License-Identifier: Apache-2.0
r"""Every command on a long list: which ones make a person wait (docs/random-testing.md).

    <YCGrid>\runtime\python\python.exe -E -s scripts\command_speed.py [--rows 300000] [--shape list|table] [--limit 3]
        [--memory 300] [--only Sort,Subtotal] [--where list,block] [--accept] [--filtered] [--kept] [--tab Home]
        [--shard 0/4] [--exe path] [--list]

A command that goes through its cells or its groups one at a time is quick on the forty rows it was written on and
takes half a minute on the list a person has. Every command YCGrid has (one of each family: the first chart type, the
first paper size) is run as its button runs it, on a list of --rows rows: with a cell of it selected, a column of it,
the whole list, 200 rows of it, 200 whole rows and two whole columns (--where). A dialog or a menu it opens is closed
with Escape, and what it changed is taken back with Undo. --accept presses Enter in what it opens instead (a dialog's
OK with what it proposes: the work behind Sort, Subtotal or Remove Duplicates), --filtered runs it all on the rows a
filter shows (a run of shown rows for every two or three rows: what goes a run at a time shows here).
The command, or its Undo, fails when it takes more than --limit seconds, when YCGrid ends, or when it doesn't answer.
A command that can't be taken back (a new sheet, a view) gets a new YCGrid and a new list after it. A command after
which YCGrid holds --memory MB more than before it, Undo done, is named too (not a failure: what holds it is looked at
by hand).

It says how long, not whether the result is right: basics.py --commands checks that on small sheets.
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
HEAD = ["Date", "Symbol", "Side", "Qty", "Price", "Amount", "Note"]
# what leaves the session, prints, writes files, installs, records, or opens another program (as basics.py --tab others)
SKIP = re.compile(r"(Quit|Exit|FileClose|CloseAll|FileOpen|SaveAs|^Save$|FileSave|FileNew|NewWindow|Print|Install|Uninstall|"
                  r"Register|Update|Shutdown|Restart|Reload|Registry|Kill|OperatorMode|Record|Replay|LayoutSave|LayoutLoad|"
                  r"VSCode|ViewCode|ExportPdf|ExportCsv|Screenshot|^Share$|OpenProgramLocation|Mail|Browse|Help|About)", re.I)


def family(cid: str) -> str:
    return "InsertFn_" if cid.startswith("InsertFn_") else re.sub(r"\d+$", "", cid)


class Run:
    def __init__(self, a):
        self.a, self.bad, self.slow, self.lists = a, [], [], 0
        self.p = self.c = self.w = None

    def start(self):
        import yc
        from yc import excel as X

        self.stop()
        self.lists += 1
        self.p = yc.launch(hidden=True, exe=self.a.exe, lang="en", timeout=60)
        self.c = yc.connect(target=self.p.pid)
        n, w = self.a.rows, X.Worksheets(1)
        w.Range("A1:G1").Value = [HEAD]
        w.Range(f"A2:E{n + 1}").Value = [[46000 + i % 300, f"S{i % 97}", ("Buy", "Sell")[i * 7 % 5 < 2], i % 50, 1.5 + i % 97] for i in range(n)]
        if self.a.shape == "table":
            w.ListObjects.Add(1, w.Range(f"A1:G{n + 1}"), XlListObjectHasHeaders=1)
        w.Range(f"F2:F{n + 1}").Formula = "=[@Qty]*[@Price]" if self.a.shape == "table" else "=D2*E2"
        w.Range("I1").Formula = f"=SUM(F2:F{n + 1})"
        # (a conditional format that reads its own row and a list validation, as the lists people keep have: what makes
        # way in a rule's ranges for each cell or run of rows shows with them)
        w.Range(f"A2:G{n + 1}").FormatConditions.Add(X.xlExpression, Formula1="=$D2>40").Interior.Color = 255
        w.Range(f"C2:C{n + 1}").Validation.Add(X.xlValidateList, X.xlValidAlertStop, X.xlBetween, "Buy,Sell")
        if self.a.filtered:
            w.Range(f"A1:G{n + 1}").AutoFilter(3, "Buy")
        self.w = w
        self.settle()
        self.first = self.mark()

    def stop(self):
        if self.p is None:
            return
        self.p.terminate()
        try:
            self.p.wait(15)
        except Exception:  # noqa: BLE001
            self.p.kill()
        self.p = None

    def inp(self, script: str, seconds: int = 100):
        done = self.c.request("ui.input", {"script": script, "timeout_ms": seconds * 1000}, timeout=seconds + 20)
        if not done.get("done", True):
            raise TimeoutError(f"the keys didn't finish in {seconds} s")

    def settle(self):
        self.w.Range("A1").Value2  # answered once the engine has done what was asked before

    def made(self) -> int:
        return int(self.c.request("ui.state", {})["undo"]["made"])

    def memory(self) -> float:
        return float(self.c.request("perf.stats", {}).get("private_mb", 0))

    def mark(self):
        """What must be there again after the Undo: a few cells of the list's two ends, its size and its sheet."""
        from yc import excel as X

        n = self.a.rows
        table = self.w.ListObjects(1).Range.Address if self.a.shape == "table" and self.w.ListObjects.Count else ""
        return {"sheets": X.Worksheets.Count, "sheet": X.ActiveSheet.Name, "used range": self.w.UsedRange.Address, "first rows": repr(self.w.Range("A1:G3").Value),
                "last rows": repr(self.w.Range(f"A{n}:G{n + 1}").Value), "hidden rows": bool(self.w.Rows(5).Hidden), "view": int(X.ActiveWindow.View),
                "table": table, "tables": self.w.ListObjects.Count, "charts": self.w.ChartObjects().Count,
                "protected": bool(self.w.ProtectContents), "filter": bool(self.w.AutoFilterMode)}

    def one(self, cid: str, where: str, sel: str):
        name = f"{cid} on {where}"
        try:
            self.inp(f"g:{sel}|w:2")
            held = self.memory()
            before, t = self.made(), time.time()
            self.inp(f"x:{cid}|w:6|{'k:Enter|w:6|' if self.a.accept else ''}k:Escape|w:2|k:Escape|w:2")
            self.settle()
            took = time.time() - t
            steps, back = self.made() - before, 0.0
            if steps > 0:
                t = time.time()
                self.inp("|".join(["k:c-Z"] * min(steps, 8)) + "|w:3")
                self.settle()
                back = time.time() - t
            now = self.mark()
            same = now == self.first
            more = self.memory() - held
            if more > self.a.memory:
                print(f"  more {name:55s} {more:6.0f} MB held after it ({held + more:.0f} MB in all)", flush=True)
        except Exception as e:  # noqa: BLE001
            ended = self.p.poll() is not None
            self.bad.append(name)
            print(f"  FAIL {name}: {'YCGrid ended' if ended else str(e)[:200]}", flush=True)
            self.start()
            return
        if took > self.a.limit or back > self.a.limit:
            self.bad.append(name)
        if took > 1 or back > 1:
            self.slow.append(name)
            print(f"  {'FAIL' if name in self.bad else 'slow'} {name:55s} {took:6.2f} s   undo {back:5.2f} s", flush=True)
        if not same:  # a sheet, a view, a filter: what Undo doesn't take back
            if self.a.kept:
                print(f"  kept {name}: " + ", ".join(f"{k} {str(self.first[k])[:40]} -> {str(v)[:40]}" for k, v in now.items() if v != self.first[k]), flush=True)
            self.start()

    def run(self) -> list[str]:
        from yc import ui

        self.start()
        seen, ids = set(), []
        for c in sorted(ui.commands(), key=lambda c: c["id"]):
            cid = c["id"]
            if SKIP.search(cid) or family(cid) in seen or (self.a.tab and c.get("tab") != self.a.tab):
                continue
            if self.a.only and not any(x in cid for x in self.a.only):
                continue
            seen.add(family(cid))
            ids.append(cid)
        if self.a.shard:
            k, n = (int(x) for x in self.a.shard.split("/"))
            ids = ids[k::n]
        last = self.a.rows + 1
        places = {"cell": ("a cell", "D5"), "column": ("a column of the list", f"D2:D{last}"), "list": ("the list", f"A1:G{last}"),
                  "block": ("200 rows of the list", "A50:G249"), "rows": ("200 whole rows", "50:249"), "columns": ("two whole columns", "D:E")}
        places = [places[k] for k in self.a.where]
        print(f"command_speed: {len(ids)} commands on a {'filtered ' if self.a.filtered else ''}{self.a.shape} of {self.a.rows} rows, {len(places)} selections each"
              f"{', Enter in what each opens' if self.a.accept else ''}", flush=True)
        t0 = time.time()
        try:
            for where, sel in places:
                print(f" with {where} selected ({sel})", flush=True)
                for cid in ids:
                    self.one(cid, where, sel)
        finally:
            self.stop()
        print(f"command_speed: {len(ids) * len(places)} runs in {time.time() - t0:.0f} s on {self.lists} lists, {len(self.slow)} over a second, "
              f"{len(self.bad)} failed{': ' + '; '.join(self.bad) if self.bad else ''}")
        return self.bad


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--rows", type=int, default=300000)
    ap.add_argument("--shape", choices=["list", "table"], default="list")
    ap.add_argument("--limit", type=float, default=3, help="seconds a command or its Undo may take")
    ap.add_argument("--memory", type=float, default=300, help="MB more held after a command and its Undo that are worth a line")
    ap.add_argument("--only", default="", help="commands whose id holds one of these, comma separated")
    ap.add_argument("--kept", action="store_true", help="name what each command leaves changed after its Undo (a new list follows it)")
    ap.add_argument("--accept", action="store_true", help="Enter in the dialog or menu a command opens, before the Escapes")
    ap.add_argument("--filtered", action="store_true", help="the list filtered on its Side column: a run of shown rows every few rows")
    ap.add_argument("--where", default="cell,column,list,block,rows,columns",
                    help="the selections each command is run with: cell, column, list, block (200 rows of the list), rows, columns")
    ap.add_argument("--tab", default="", help="the commands of one ribbon tab (its English name)")
    ap.add_argument("--shard", default="", help="k/n: every n-th command from the k-th")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--list", action="store_true")
    a = ap.parse_args()
    a.exe = os.path.abspath(a.exe)
    a.only = [x for x in a.only.split(",") if x]
    a.where = [x for x in a.where.split(",") if x]
    if any(x not in ("cell", "column", "list", "block", "rows", "columns") for x in a.where):
        print("--where takes cell, column, list, block, rows, columns")
        return 2
    sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if a.list:
        import yc
        from yc import ui

        p = yc.launch(hidden=True, exe=a.exe, lang="en", timeout=60)
        try:
            yc.connect(target=p.pid)
            seen = set()
            for c in sorted(ui.commands(), key=lambda c: c["id"]):
                if not SKIP.search(c["id"]) and family(c["id"]) not in seen:
                    seen.add(family(c["id"]))
                    print(c["id"], c.get("tab") or "-")
        finally:
            p.terminate()
            p.wait(15)
        return 0
    return 1 if Run(a).run() else 0


if __name__ == "__main__":
    sys.exit(main())
