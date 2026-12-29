# SPDX-License-Identifier: Apache-2.0
r"""Random edits against a hidden YCGrid, checked against what the answer must be (see
docs/random-testing.md).

    <YCGrid>\runtime\python\python.exe -E -s scripts\calc_fuzz.py --mode recalc|undo|files [--names] [--tables] [--data] [--lists] [--edits] [--arrays] [--sheets] [--live]
        [--udf] [--manual] [--seed N] [--steps S] [--exe path]

recalc: Python writes values and formulas (sums, lookups, whole columns and rows, OFFSET, ROW(), dynamic arrays,
        other sheets) and inserts / deletes rows, columns and cells, cuts, copies, clears, copies and deletes sheets.
        The values the engine calculated step by step must equal CalculateFull's: a formula the dependency index
        missed shows an old value. Asked after every third step or so, since a full calculation repairs what the
        engine keeps between calculations (--every: after each step, to find the step once a seed fails). At the end the workbook is saved as .ycg and as .xlsx and
        opened again: the same values and formulas (with --tables or --data the .ycg alone: an .xlsx copy has no
        tables and no filter). --names: formulas that read defined names (fixed cells, a
        constant, a name that reads a name, a sheet's own), and the names defined again and deleted between the steps.
        --tables: formulas that read tables (structured references, a table's name alone), and tables made, grown by
        what is written under or beside them, resized, filtered, sorted and removed between the steps.
        --data: SUBTOTAL and AGGREGATE over the rows shown, and ranges sorted, filtered, cleared of duplicates, rows
        and columns hidden and shown between the steps.
        --lists: 150 rows with columns of formulas filled down (this row's cells, the list so far, the whole list
        looked up and counted), filled again, sorted, pasted over and filled by the handle: enough formulas that a
        full calculation goes in parallel waves, which the steps' own calculations mostly don't.
        --edits: cells changed in bulk: fills in the four directions, Replace, Paste Special (values, formulas, an
        operation, transposed, blanks skipped), cells merged and unmerged, text split into columns, a series.
        --arrays: dynamic arrays whose size follows the data (FILTER, SORT, UNIQUE, a range times two), and what
        reads them by their cells or as A1#.
        --sheets: sheets renamed and moved, references through several sheets (Sheet1:Sheet3!A1), INDIRECT.
        --live: =QUOTE cells and formulas over them, with values pushed to their topics between the steps: each
        =QUOTE cell must show the last value pushed, wherever the steps moved it.
        --udf: formulas that call Python functions of the workbook's project, one of them slow: its answers come
        while the next steps move the cells that asked. No cell may wait for good, and each shows what its
        function gives for the cell it reads.
        --manual: calculation is manual and several steps wait together for Calculate (F9), so what waits has to
        move with the rows, columns and cells that are inserted, deleted, cut and sorted meanwhile.
undo:   the same kinds of changes made in the UI (typing, Insert / Delete rows and columns, Ctrl+D, Delete, copy and
        cut with paste, sorting; --edits: the other fills, merged cells, Paste Values / Formulas / Transpose, Clear
        All, Ctrl+Enter over a selection; --manual: one to three steps, then F9; --live: values pushed every few steps); Ctrl+Z must give back exactly the cells before each step, Ctrl+Y the cells after
        it, and the calculated values must equal CalculateFull's. Ends with save / reopen: the same cells.
files:  cells of every kind (numbers, text, TRUE, errors, dates, formulas of many functions, dynamic arrays, other
        sheets, number formats) saved as .ycg and as .xlsx and opened again: the same values, formulas and formats.

Circular references are taken out as soon as they appear (Worksheet.CircularReference). Exit code 1 when a step
went wrong; the log names the steps before it (a seed replays a run).
"""
from __future__ import annotations

import argparse
import os
import random
import re
import sys
import tempfile
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
UNDO_LIMIT = 100  # Document::undo_limit
COLS = "ABCDEFGH"


class Fuzz:
    def __init__(self, a):
        import yc

        self.a = a
        self.rnd = random.Random(a.seed)
        self.problems = 0
        self.log = []
        self.rows = 150 if a.lists else 30
        # when the cells are compared with a full calculation: a full calculation reads every formula again, which repairs
        # what a step left wrong in what the engine keeps between calculations (which cells a topic or a name has, which
        # arrays wait). After every step, such a mistake never met the step that shows it
        self.check = random.Random(a.seed * 7919 + 1)
        self.pushed = {}   # --live: topic -> the last value pushed
        self.p = yc.launch(self.project() if a.udf else None, hidden=True, exe=a.exe, lang="en", size=(1600, 900))
        self.conn = yc.connect(target=self.p.pid)
        self.waited = False   # --udf: a cell that waited for good was reported
        if a.udf:   # the Python host is up when a function answers
            ws = yc.excel.Worksheets(1)
            ws.Range("Z200").Formula = "=PyTwice(21)"
            end = time.time() + 60
            while time.time() < end and ws.Range("Z200").Value2 != 42:
                time.sleep(0.2)
            if ws.Range("Z200").Value2 != 42:
                raise RuntimeError("the workbook's Python host didn't answer in 60 s")
            ws.Range("Z200").ClearContents()

    def project(self):
        """--udf: a workbook in a project of its own, whose main.py holds the functions the formulas call."""
        import shutil
        import subprocess

        import yc

        proj = os.path.join(tempfile.gettempdir(), f"calc_fuzz_udf{self.a.seed}")
        shutil.rmtree(proj, ignore_errors=True)
        lib = os.path.join(os.path.dirname(os.path.abspath(self.a.exe)), "python")
        subprocess.run([sys.executable, "-E", "-s", "-c", f"import sys;sys.path.insert(0,r'{lib}');from yc.cli import main;sys.exit(main())",
                        "init", proj, "--sheet", "Sheet1=Sheet1"], check=True, capture_output=True)
        with open(os.path.join(proj, "main.py"), "w", encoding="utf-8") as f:
            f.write("from yc.excel import *\nimport time\n\n\n@udf\ndef PyTwice(x):\n    return x * 2\n\n\n"
                    "@udf\ndef PySlow(x):\n    time.sleep(0.05)\n    return x + 1\n")
        book = os.path.join(proj, "Book.ycg")
        p0 = yc.launch(hidden=True, exe=self.a.exe, lang="en")
        try:
            yc.connect(target=p0.pid)
            yc.excel.ThisWorkbook.SaveAs(book)
        finally:
            p0.terminate()
            p0.wait(10)
        return book

    # ---- what to write ----
    def cell(self):
        return f"{self.rnd.choice(COLS)}{self.rnd.randint(1, self.rows)}"

    def rng(self):
        c1, c2 = sorted(self.rnd.sample(range(len(COLS)), 2))
        r1, r2 = sorted(self.rnd.sample(range(1, self.rows + 1), 2))
        return f"{COLS[c1]}{r1}:{COLS[c2]}{r2}"

    def col(self):
        return f"{self.rnd.choice(COLS)}:{self.rnd.choice(COLS)}"

    def formula(self):
        from yc import excel as X

        r = self.rnd
        if self.a.names and r.random() < 0.3:  # (asked first: without --names the stream of a seed stays as it was)
            return r.choice(["=Rate*2", "=SUM(Band)", f"=IFERROR(VLOOKUP({r.randint(1, 50)},Band,2,FALSE),-1)", "=Twice+Fixed",
                             f"=IFERROR(INDEX(Band,{r.randint(1, 9)},1),0)", "=COUNT(Band)+Rate", "=ROWS(Band)*Fixed",
                             f"=IF({self.cell()}>20,Rate,Twice)"])
        if self.a.tables and r.random() < 0.3:
            return self.table_formula()
        if self.a.udf and r.random() < 0.3:
            return r.choice([f"=PyTwice({self.cell()})", f"=PySlow({self.cell()})", f"=PyTwice({self.cell()})", f"=PySlow({self.cell()})+PyTwice({self.cell()})",
                             f"=IFERROR(PyTwice(SUM({self.rng()})),0)", f"=IFERROR(PySlow({self.cell()})*2,-1)"])
        if self.a.live and r.random() < 0.3:
            t, u = r.randint(0, 15), r.randint(0, 15)
            return r.choice([f"=QUOTE(BQT{t}BQ)", f"=QUOTE(BQT{t}BQ)", f"=QUOTE(BQT{t}BQ)*2+{self.cell()}",
                             f"=IFERROR(QUOTE(BQT{t}BQ)/QUOTE(BQT{u}BQ),0)", f"=SUM({self.rng()})+QUOTE(BQT{t}BQ)",
                             f"=IF(QUOTE(BQT{t}BQ)>20,{self.cell()},QUOTE(BQT{u}BQ))"]).replace("BQ", chr(34))
        if self.a.arrays and r.random() < 0.35:
            return self.array_formula()
        if self.a.sheets and r.random() < 0.3:
            return self.sheets_formula()
        if self.a.data and r.random() < 0.3:  # what the rows shown decide
            g, c = self.rng(), self.col()
            return r.choice([f"=SUBTOTAL(109,{g})", f"=SUBTOTAL(103,{c})", f"=SUBTOTAL(9,{g})", f"=AGGREGATE(9,5,{g})",
                             f"=AGGREGATE(4,7,{c})", f"=SUBTOTAL(101,{g})+SUBTOTAL(2,{c})", f"=IFERROR(SUBTOTAL(105,{g}),0)"])
        n = r.randint(0, 17)
        s = f"'{r.choice([w.Name for w in X.Worksheets])}'!" if r.random() < 0.3 else ""
        return [f"={s}{self.cell()}+{self.cell()}", f"=SUM({s}{self.rng()})", f"=AVERAGE({s}{self.rng()})*2",
                f"=IFERROR(MATCH({r.randint(1, 50)},{s}{self.col()},1),-1)", f"=IFERROR(INDEX({s}{self.col()},{r.randint(1, self.rows)}),0)",
                "=ROW()*10+COLUMN()", f"=SUMIF({s}{self.rng()},\">10\")", f"=COUNTIF({s}{self.col()},\">5\")",
                f"=IFERROR(VLOOKUP({r.randint(1, 50)},{s}{self.rng()},1,TRUE),-1)", f"=OFFSET({s}{self.cell()},1,1)",
                f"=SUM({s}{r.randint(1, self.rows)}:{r.randint(1, self.rows)})", f"=SEQUENCE({r.randint(1, 3)},{r.randint(1, 3)},{r.randint(1, 9)})",
                f"=MAX({s}{self.rng()})-MIN({s}{self.rng()})",
                f"=SUMPRODUCT({s}{r.choice(COLS)}1:{r.choice(COLS)}5,{s}{r.choice(COLS)}6:{r.choice(COLS)}10)",
                f"=ROWS({s}{self.rng()})+COLUMNS({s}{self.rng()})",
                f"=IFERROR(XLOOKUP({r.randint(1, 50)},{s}{self.col()},{s}{self.col()}),0)", f"=COUNT({s}{self.col()})",
                "=SHEET()+SHEETS()"][n]

    def small(self):
        c, r1 = self.rnd.randint(0, len(COLS) - 3), self.rnd.randint(1, self.rows - 4)
        return f"{COLS[c]}{r1}:{COLS[c + self.rnd.randint(0, 2)]}{r1 + self.rnd.randint(0, 3)}"

    def array_formula(self):
        """--arrays: an array as large as the data makes it, or a formula that reads one: by a cell of it, or all of it (A1#)."""
        r, n = self.rnd, self.rows
        c, d, v, a, g, s = r.choice(COLS), r.choice(COLS), r.randint(0, 40), self.cell(), self.rng(), self.small()
        r1 = r.randint(1, n - 9)
        return r.choice([f"=FILTER({c}{r1}:{c}{r1 + 8},{d}{r1}:{d}{r1 + 8}>{v},-1)", f"=SORT({c}{r1}:{c}{r1 + r.randint(1, 6)})",
                         f"=UNIQUE({c}{r1}:{c}{r1 + 8})", f"=SORTBY({c}{r1}:{c}{r1 + 5},{d}{r1}:{d}{r1 + 5})", f"=TRANSPOSE({s})",
                         f"={s}*2", f"=IFERROR(SUM({a}#),-1)", f"=IFERROR(INDEX({a}#,2),-2)", f"=IFERROR(ROWS({a}#)*10+COLUMNS({a}#),-3)",
                         f"=TAKE(SORT({c}1:{c}{n},1,-1),{r.randint(1, 4)})", f"=SEQUENCE(COUNTIF({c}{r1}:{c}{r1 + 8},\">{v}\")+1)",
                         f"=VSTACK({c}{r1}:{c}{r1 + 2},{d}{r1}:{d}{r1 + 1})", f"=HSTACK({c}{r1}:{c}{r1 + 2},{d}{r1}:{d}{r1 + 2})",
                         f"=IFERROR(CHOOSECOLS({s},1),-4)", f"=LET(x,{g},SUM(x)+COUNT(x))",
                         f"=SUM(FILTER({c}1:{c}{n},{d}1:{d}{n}>{v},0))", f"=BYROW({s},LAMBDA(x,SUM(x)))", f"=TOCOL({s})",
                         f"=IFERROR(COUNT({a}#)+{self.cell()},-5)", f"=IFERROR(MAX(UNIQUE({c}{r1}:{c}{r1 + 8})),0)"])

    def sheets_formula(self):
        """--sheets: a formula that reads through several sheets, or a sheet by its name in a text."""
        from yc import excel as X

        r = self.rnd
        names = [w.Name for w in X.Worksheets]
        a, b = r.choice(names), r.choice(names)
        return r.choice([f"=SUM('{a}:{b}'!{self.cell()})", f"=COUNT('{a}:{b}'!{self.rng()})", f"=AVERAGE('{a}:{b}'!{self.small()})",
                         f"=MAX('{a}:{b}'!{self.rng()})", f"=IFERROR(INDIRECT(\"'{a}'!{self.cell()}\"),-1)",
                         f"=IFERROR(SUM(INDIRECT(\"'{a}'!{self.small()}\")),-2)", f"=IFERROR(SHEET('{a}'!A1),-3)",
                         f"=SHEETS('{a}:{b}'!A1)", f"=IFERROR(INDIRECT(\"{self.cell()}\")+1,0)"])

    # ---- checks ----
    def snap(self):
        from yc import excel as X

        if self.a.udf:   # the cells are read once the Python functions asked so far have answered
            end = time.time() + 15
            while time.time() < end:
                state = X.Application.CalculationState
                if state == 0:
                    break
                if state == 2:   # manual calculation: the cells an answer came for wait for F9, and may ask again
                    X.Application.Calculate()
                time.sleep(0.02)
        out = {}
        for ws in X.Worksheets:
            r = ws.Range(f"A1:L{self.rows + 15}")
            out[ws.Name] = (r.Value2, r.Formula)
        if self.a.udf:
            # (the cells that call a function: a waiting value pasted as a value stays one, and so does what reads it)
            waits = [f"{n}!{chr(65 + j)}{i + 1} ({f[i][j]})" for n, (v, f) in out.items() for i, row in enumerate(v) for j, x in enumerate(row)
                     if type(x).__name__ == "Pending" and "Py" in str(f[i][j])]
            # (a =QUOTE of a topic nothing was pushed to waits too, and what reads it: Replace makes T48 of T4)
            unknown = any(m not in self.pushed for n, (v, f) in out.items() for row in f for x in row if isinstance(x, str) and "QUOTE(" in x
                          for m in re.findall(r'QUOTE\("([^"]*)"', x))
            # (and so does what reads a circular reference: it keeps the value it has, a waiting one too)
            unknown = unknown or (waits and any(w.CircularReference is not None for w in X.Worksheets))
            if waits and not unknown and not self.waited:   # (reported once: it stays)
                self.waited = True
                self.problem("UDF: a cell still waits for a Python function that has answered", waits)
            self.functions_answer(out)
        return out

    def functions_answer(self, cells):
        """--udf: a cell that holds =PyTwice(B3) or =PySlow(B3) alone shows what the function gives for the number in B3."""
        lines = []
        for n, (values, formulas) in cells.items():
            for i, row in enumerate(formulas):
                for j, f in enumerate(row):
                    m = re.fullmatch(r"=Py(Twice|Slow)\(([A-L])([0-9]+)\)", f) if isinstance(f, str) and f[:3] == "=Py" else None
                    if not m or int(m.group(3)) > len(values):
                        continue
                    x = values[int(m.group(3)) - 1][ord(m.group(2)) - 65]
                    if isinstance(x, bool) or not isinstance(x, (int, float)):
                        continue
                    want = x * 2 if m.group(1) == "Twice" else x + 1
                    if values[i][j] != want:
                        lines.append(f"{n}!{chr(65 + j)}{i + 1} {f} shows {values[i][j]!r} beside {x!r} in {m.group(2)}{m.group(3)}")
        if lines:
            self.problem("UDF: a cell doesn't show its Python function's answer", lines)

    @staticmethod
    def diff(a, b, what):
        lines = []
        for n in sorted(set(a) | set(b)):
            if n not in a or n not in b:
                lines.append(f"{what}: sheet {n} only on one side")
                continue
            for k in (0, 1):
                va, vb = a[n][k], b[n][k]
                for i in range(len(va)):
                    for j in range(len(va[i])):
                        x, y = va[i][j], vb[i][j]
                        if x != y and not (isinstance(x, float) and isinstance(y, float) and abs(x - y) < 1e-9 * max(1, abs(x))):
                            # the cell's formula too: a value that differs says little without what computes it
                            f = a[n][1][i][j] if k == 0 else ""
                            lines.append(f"{what}: {n}!{chr(65 + j)}{i + 1} {'value' if k == 0 else 'formula'} {x!r} vs {y!r}"
                                         + (f" ({f})" if isinstance(f, str) and f.startswith("=") else ""))
        return lines

    @staticmethod
    def cycle_cells():
        """The cells of each sheet's circular reference, a spill's whole range: names as diff() writes them."""
        from yc import excel as X
        out = set()
        for w in X.Worksheets:
            c = w.CircularReference
            if c is None:
                continue
            area = c.SpillingToRange if c.HasSpill else c
            for cell in area.Cells:
                out.add(f"{w.Name}!{cell.Address(False, False)}")
        return out

    def problem(self, title, lines, last=14):
        self.problems += 1
        print(f"!!! {title}")
        for ln in self.log[-last:]:
            print("    step:", ln)
        for ln in lines[:12]:
            print("   ", ln)

    def no_cycles(self):
        from yc import excel as X

        for n in range(300):   # a column filled down can be in one with all its rows
            found = False
            for w in X.Worksheets:
                cr = w.CircularReference
                if cr is not None:
                    if n < 3:
                        self.log[-1] += f" (circular at {w.Name}!{cr.Address()}: cleared)"
                    (cr.MergeArea if cr.MergeCells else cr).ClearContents()   # (a merged cell is cleared whole, as in Excel)
                    found = True
            if not found:
                return
            if self.a.manual:
                X.Application.Calculate()

    def quotes_show_the_last_push(self, cells):
        """--live: a cell that holds =QUOTE("Tn") alone shows the last value pushed to Tn."""
        lines = []
        for n, (values, formulas) in cells.items():
            for i, row in enumerate(formulas):
                for j, f in enumerate(row):
                    m = re.fullmatch(r'=QUOTE\("(T[0-9]+)"\)', f) if isinstance(f, str) and f.startswith("=QUOTE") else None
                    if m and m.group(1) in self.pushed and values[i][j] != self.pushed[m.group(1)]:
                        lines.append(f"{n}!{chr(65 + j)}{i + 1} shows {values[i][j]!r}, the last value pushed to {m.group(1)} is {self.pushed[m.group(1)]!r}")
        if lines:
            self.problem("LIVE: a =QUOTE cell doesn't show the last value pushed", lines)

    def full_equals_incremental(self):
        from yc import excel as X

        a = self.snap()
        if self.a.live:
            self.quotes_show_the_last_push(a)
        X.Application.CalculateFull()
        b = self.snap()
        d = self.diff(a, b, "step by step vs CalculateFull")
        if d:
            self.problem("RECALC: a value differs from a full recalculation", d)
        return b

    def setup(self):
        from yc import excel as X

        X.Application.DisplayAlerts = False
        X.Worksheets.Add()
        for ws in X.Worksheets:
            ws.Range(f"A1:H{self.rows}").Value = [[self.rnd.randint(0, 50) for _ in range(8)] for _ in range(self.rows)]
        # names and a table on each sheet from the start (the undo mode makes none of its own)
        if self.a.names:
            first, names = X.Worksheets(1).Name, X.ActiveWorkbook.Names
            names.Add("Rate", f"='{first}'!$B$2")
            names.Add("Band", f"='{first}'!$A$3:$C$9")
            names.Add("Twice", "=Rate*2")
            names.Add("Fixed", "=3")
        if self.a.tables:
            for ws in X.Worksheets:
                ws.Range("J2:L2").Value = [["qa", "qb", "qc"]]
                ws.Range("J3:L8").Value = [[self.rnd.randint(0, 50) for _ in range(3)] for _ in range(6)]
                ws.ListObjects.Add(1, ws.Range("J2:L8"), None, 1)
        if self.a.lists:
            for ws in X.Worksheets:
                for c in COLS[4:]:
                    ws.Range(f"{c}1:{c}{self.rows}").Formula = self.family(c, 1)
        if self.a.live:   # every topic has a value: with a Python host a =QUOTE waits for its first one, as a function's cell does
            from yc import ui

            names = [f"T{i}" for i in range(16)]
            vals = [float(i + 1) for i in range(16)]
            topics = X.Application.Topics
            topics.Push(topics.Register(names), vals)
            ui._rq("sync")
            self.pushed.update(zip(names, vals))

    # ---- recalc: Python changes ----
    def name_step(self, ws):
        """--names: a name defined again (fixed cells, a constant, a name that reads a name, a sheet's own) or deleted.
        A formula that reads cells through a name is calculated when they change, and when what the name stands for does."""
        from yc import excel as X

        r = self.rnd
        names, at = X.ActiveWorkbook.Names, f"'{ws.Name}'!"
        k = r.randint(0, 6)
        if k == 0:
            ref = f"${r.choice(COLS)}${r.randint(1, self.rows)}"
            names.Add("Rate", f"={at}{ref}")
            return f"name Rate = {ws.Name}!{ref}"
        if k in (1, 2):
            c1, c2 = sorted(r.sample(range(len(COLS)), 2))
            r1, r2 = sorted(r.sample(range(1, self.rows + 1), 2))
            ref = f"${COLS[c1]}${r1}:${COLS[c2]}${r2}"
            names.Add("Band", f"={at}{ref}")
            return f"name Band = {ws.Name}!{ref}"
        if k == 3:
            names.Add("Twice", "=Rate*2")
            return "name Twice = Rate*2"
        if k == 4:
            v = r.randint(1, 9)
            names.Add("Fixed", f"={v}")
            return f"name Fixed = {v}"
        if k == 5:
            ref = f"${r.choice(COLS)}${r.randint(1, self.rows)}"
            ws.Names.Add("Rate", f"={at}{ref}")
            return f"name {ws.Name}!Rate = {ws.Name}!{ref}"
        n = r.choice(["Rate", "Band", "Twice", "Fixed"])
        names(n).Delete()
        return f"name {n} deleted"

    def table_formula(self):
        """--tables: a formula that reads a table: a column of it, all of it, its rows, the formula's own row of it."""
        from yc import excel as X

        r = self.rnd
        tables = [lo for ws in X.Worksheets for lo in ws.ListObjects]
        if not tables:
            return "=ROW()"
        lo = r.choice(tables)
        n, cols = lo.Name, [c.Name for c in lo.ListColumns]
        a, b = r.choice(cols), r.choice(cols)
        return r.choice([f"=SUM({n}[{a}])", f"=ROWS({n})", f"=COUNTA({n}[#All])", f"=SUM({n})", f"=IFERROR({n}[@{a}]*2,-1)",
                         f"=IFERROR(INDEX({n}[{a}],{r.randint(1, 9)}),0)", f"=SUMIFS({n}[{a}],{n}[{b}],\">10\")",
                         f"=COUNT({n}[[#Data],[{a}]])+COUNTA({n}[#Headers])", f"=IFERROR(MAX({n}[{a}])-MIN({n}[{b}]),0)",
                         f"=SUBTOTAL(109,{n}[{a}])", f"=SUM({n}[[{a}]:[{b}]])", f"=IFERROR(VLOOKUP({r.randint(1, 50)},{n},2,FALSE),-1)"])

    def table_step(self, ws):
        """--tables: a table made, grown by what is written under or beside it, resized, given and losing rows, columns
        and a totals row, filtered, sorted, turned back into a range. A formula that reads it is calculated again when
        the cells it stands for change, whichever way they came to."""
        from yc import excel as X

        r = self.rnd
        los = list(ws.ListObjects)
        k = r.randint(0, 15)
        if not los or (k == 0 and len(los) < 2):
            c1 = r.randint(0, len(COLS) - 3)
            c2 = min(len(COLS) - 1, c1 + r.randint(1, 3))
            r1 = r.randint(1, 20)
            r2 = r1 + r.randint(2, 6)
            g = f"{COLS[c1]}{r1}:{COLS[c2]}{r2}"
            ws.Range(f"{COLS[c1]}{r1}:{COLS[c2]}{r1}").Value = [[f"h{r.randint(1, 99)}c{j}" for j in range(c2 - c1 + 1)]]
            lo = ws.ListObjects.Add(1, ws.Range(g), None, 1)
            return f"{ws.Name} table {lo.Name} over {g}"
        lo = r.choice(los)
        name, rng = lo.Name, lo.Range
        top, left, rows, cols = rng.Row, rng.Column, rng.Rows.Count, rng.Columns.Count
        col = lambda j: COLS[j - 1] if j <= len(COLS) else X.Cells(1, j).Address(False, False).rstrip("1")  # noqa: E731
        under = top + rows
        if k in (1, 2, 3):
            c, v = left + r.randint(0, cols - 1), r.randint(-5, 50)
            ws.Cells(under, c).Value = v
            return f"{ws.Name} {col(c)}{under} = {v} (under {name})"
        if k == 4:
            ws.Range(ws.Cells(under, left), ws.Cells(under, left + cols - 1)).Value = [[r.randint(0, 50) for _ in range(cols)]]
            return f"{ws.Name} a row written under {name}"
        if k == 5:
            at = r.choice([None, r.randint(1, max(1, rows - 1))])
            lo.ListRows.Add(at) if at else lo.ListRows.Add()
            return f"{name}.ListRows.Add({at or ''})"
        if k == 6:
            i = r.randint(1, max(1, rows - 1))
            lo.ListRows(i).Delete()
            return f"{name}.ListRows({i}).Delete()"
        if k == 7:
            more = r.randint(-2, 3) or 1
            last = max(top + 1, top + rows - 1 + more)
            g = f"{col(left)}{top}:{col(left + cols - 1)}{last}"
            lo.Resize(ws.Range(g))
            return f"{name}.Resize({g})"
        if k == 8:
            lo.ListColumns.Add()
            return f"{name}.ListColumns.Add()"
        if k == 9:
            on = not lo.ShowTotals
            lo.ShowTotals = on
            return f"{name}.ShowTotals = {on}"
        if k == 10:
            c, v = left + cols, r.randint(0, 50)
            row = top + r.randint(1, max(1, rows - 1))
            ws.Cells(row, c).Value = v
            return f"{ws.Name} {col(c)}{row} = {v} (beside {name})"
        if k == 11:
            if r.random() < 0.5:
                lo.Unlist()
                return f"{name}.Unlist()"
            lo.Delete()
            return f"{name}.Delete()"
        if k in (12, 13):
            c, row = left + r.randint(0, cols - 1), top + r.randint(1, max(1, rows - 1))
            v = r.randint(-5, 50) if r.random() < 0.7 else self.table_formula()
            if isinstance(v, str):
                ws.Cells(row, c).Formula = v
            else:
                ws.Cells(row, c).Value = v
            return f"{ws.Name} {col(c)}{row} = {v} (in {name})"
        if k == 14:
            field = r.randint(1, cols)
            if r.random() < 0.4:
                rng.AutoFilter(field)
                return f"{name} filter of column {field} cleared"
            rng.AutoFilter(field, f">{r.randint(0, 40)}")
            return f"{name} filtered by column {field}"
        key = ws.Cells(top, left + r.randint(0, cols - 1))
        rng.Sort(Key1=key, Order1=r.choice([X.xlAscending, X.xlDescending]), Header=X.xlYes)
        return f"{name} sorted by {key.Address(False, False)}"

    def data_step(self, ws):
        """--data: a range sorted, a filter set and cleared, rows and columns hidden and shown, duplicates removed. The
        formulas that move keep reading what they read, and what counts the rows shown follows them."""
        from yc import excel as X

        r = self.rnd
        k = r.randint(0, 9)
        if k in (0, 1, 2):
            g = self.rng()
            key = g.split(":")[0]
            order = r.choice([X.xlAscending, X.xlDescending])
            header = r.choice([X.xlNo, X.xlYes])
            ws.Range(g).Sort(Key1=ws.Range(key), Order1=order, Header=header)
            return f"{ws.Name} sort {g} by {key} {'down' if order == X.xlDescending else 'up'}{' with a header' if header == X.xlYes else ''}"
        if k in (3, 4):
            if ws.AutoFilterMode and r.random() < 0.5:
                ws.AutoFilterMode = False
                return f"{ws.Name} filter off"
            field, v = r.randint(1, len(COLS)), r.randint(0, 40)
            ws.Range(f"A1:{COLS[-1]}{self.rows}").AutoFilter(field, f">{v}")
            return f"{ws.Name} filter column {field} > {v}"
        if k in (5, 6):
            a, n = r.randint(1, self.rows), r.randint(1, 4)
            hide = r.random() < 0.6
            ws.Rows(f"{a}:{a + n - 1}").Hidden = hide
            return f"{ws.Name} rows {a}:{a + n - 1} {'hidden' if hide else 'shown'}"
        if k == 7:
            c = r.choice(COLS)
            hide = r.random() < 0.6
            ws.Columns(f"{c}:{c}").Hidden = hide
            return f"{ws.Name} column {c} {'hidden' if hide else 'shown'}"
        if k == 8:
            g = self.rng()
            ws.Range(g).RemoveDuplicates(1, X.xlNo)
            return f"{ws.Name} remove duplicates of {g}"
        ws.Rows(f"1:{self.rows + 15}").Hidden = False
        return f"{ws.Name} every row shown"

    def family(self, c, a):
        """--lists: the formula of row a of a column filled down from there, as people write them: this row's cells, the
        list so far, the whole list looked up or counted. It reads the columns to its left."""
        r, n = self.rnd, self.rows
        left = COLS[:COLS.index(c)]
        x, y = r.choice(left), r.choice(left)
        k = r.randint(0, 21)
        if k == 0 and a > 1:
            return f"=IFERROR({c}{a - 1}+{x}{a},0)"
        return [f"={x}{a}+{y}{a}*2", f"=SUM({x}${a}:{x}{a})", f"=COUNTIF({x}${a}:{x}{a},{x}{a})",
                f"=IFERROR(VLOOKUP({x}{a},$A$1:$D${n},{r.randint(2, 4)},FALSE),-1)", f"=SUMIFS({y}:{y},{x}:{x},{x}{a})",
                f"=IFERROR(INDEX({y}:{y},MATCH({x}{a},{y}:{y},0)),0)", f"=AVERAGE({x}${a}:{x}{a})",
                f"=MAX({x}${a}:{x}{a})-MIN({y}${a}:{y}{a})", f"=IFERROR(RANK({x}{a},{x}$1:{x}${n}),0)",
                f"=IF({x}{a}>AVERAGE({x}:{x}),1,0)", f"=COUNTIFS({x}:{x},\">\"&{x}{a},{y}:{y},\"<=\"&{y}{a})",
                f"=IFERROR(XLOOKUP({x}{a},{y}:{y},{x}:{x}),0)", f"=SUMPRODUCT(({x}$1:{x}${n}={x}{a})*({y}$1:{y}${n}))",
                f"=IFERROR(STDEV({x}${a}:{x}{a}),0)", f"=IFERROR(MEDIAN({x}${a}:{x}{a}),0)", f"=SUMSQ({x}${a}:{x}{a})",
                f"=COUNT({x}${a}:{x}{a})", f"=IFERROR(MATCH({x}{a},{y}$1:{y}${n},0),0)", f"=COUNTIF({x}:{x},{x}{a})",
                f"=SUM({x}${a}:{x}{a})-SUM({y}${a}:{y}{a})", f"=IFERROR(SUBTOTAL(109,{x}${a}:{x}{a}),0)",
                f"=IFERROR(AVERAGEIFS({y}:{y},{x}:{x},{x}{a}),0)"][k]

    def list_step(self, ws):
        """--lists: what is done to a list a column or a block at a time: a column of formulas filled again, rows of
        data written, the list sorted, a block filled down, by the handle, copied or cleared."""
        from yc import excel as X

        r, n = self.rnd, self.rows
        a, b = sorted(r.sample(range(1, n + 1), 2))
        k = r.randint(0, 9)
        if k in (0, 1, 2):
            c = r.choice(COLS[2:])
            if r.random() < 0.5:
                a, b = 1, n
            f = self.family(c, a)
            ws.Range(f"{c}{a}:{c}{b}").Formula = f
            return f"{ws.Name} {c}{a}:{c}{b} filled with {f}"
        if k == 3:
            b = min(b, a + 40)
            ws.Range(f"A{a}:B{b}").Value = [[r.randint(0, 50) for _ in range(2)] for _ in range(b - a + 1)]
            return f"{ws.Name} A{a}:B{b} written"
        if k == 4:
            x = r.choice(COLS)
            order = r.choice([X.xlAscending, X.xlDescending])
            ws.Range(f"A1:{COLS[-1]}{n}").Sort(Key1=ws.Range(f"{x}1"), Order1=order, Header=X.xlNo)
            return f"{ws.Name} the list sorted by {x} {'down' if order == X.xlDescending else 'up'}"
        if k == 5:
            c1, c2 = sorted(r.sample(range(len(COLS)), 2))
            g = f"{COLS[c1]}{a}:{COLS[c2]}{b}"
            ws.Range(g).FillDown()
            return f"{ws.Name} fill down {g}"
        if k == 6:
            x = r.choice(COLS)
            b = min(b, a + 20)
            ws.Range(f"{x}{a}:{x}{b}").ClearContents()
            return f"{ws.Name} clear {x}{a}:{x}{b}"
        if k == 7:
            x, v = r.choice("AB"), r.randint(0, 50)
            ws.Range(f"{x}{a}:{x}{b}").Value = v
            return f"{ws.Name} {x}{a}:{x}{b} = {v}"
        if k == 8:
            c = r.choice(COLS)
            b = max(b, a + 2)
            ws.Range(f"{c}{a}:{c}{a + 1}").AutoFill(ws.Range(f"{c}{a}:{c}{b}"))
            return f"{ws.Name} {c}{a}:{c}{a + 1} filled by the handle to row {b}"
        d = r.randint(1, n)
        b = min(b, a + 30)
        ws.Range(f"A{a}:{COLS[-1]}{b}").Copy(Destination=ws.Range(f"A{d}"))
        return f"{ws.Name} rows {a}:{b} copied to row {d}"

    def edit_step(self, ws):
        """--edits: cells changed in bulk: fills in the four directions, Replace, Paste Special, merged cells, cells
        inserted and deleted the other way, text split into columns, a series."""
        from yc import excel as X
        from yc import constants as C

        r = self.rnd
        g = self.rng()
        k = r.randint(0, 15)
        if k < 4:
            how = ["FillDown", "FillRight", "FillUp", "FillLeft"][k]
            getattr(ws.Range(g), how)()
            return f"{ws.Name} {how} {g}"
        if k == 4:
            a, b = r.randint(0, 9), r.randint(0, 50)
            whole = r.random() < 0.5
            ws.Range(g).Replace(str(a), str(b), LookAt=C.xlWhole if whole else C.xlPart)
            return f"{ws.Name} replace {a} with {b} in {g}{', whole cells' if whole else ''}"
        if k in (5, 6, 7, 8):
            d = self.cell()
            paste = r.choice(["xlPasteValues", "xlPasteFormulas", "xlPasteAll", "xlPasteValuesAndNumberFormats", "xlPasteFormats"])
            op = r.choice(["xlPasteSpecialOperationNone"] * 3 + ["xlPasteSpecialOperationAdd", "xlPasteSpecialOperationSubtract",
                                                                 "xlPasteSpecialOperationMultiply", "xlPasteSpecialOperationDivide"])
            skip, across = r.random() < 0.25, r.random() < 0.25
            g = self.small() if r.random() < 0.6 else g
            ws.Range(g).Copy()
            try:
                ws.Range(d).PasteSpecial(Paste=getattr(C, paste), Operation=getattr(C, op), SkipBlanks=skip, Transpose=across)
            finally:
                X.Application.CutCopyMode = False
            return (f"{ws.Name} copy {g}, {paste[7:]} at {d}{' ' + op[23:] if not op.endswith('None') else ''}"
                    f"{', blanks skipped' if skip else ''}{', transposed' if across else ''}")
        if k == 9:
            g = self.small()
            across = r.random() < 0.3
            ws.Range(g).Merge(across)
            return f"{ws.Name} merge {g}{' across' if across else ''}"
        if k in (10, 11):
            if r.random() < 0.5:
                g = f"A1:L{self.rows + 15}"
            ws.Range(g).UnMerge()
            return f"{ws.Name} unmerge {g}"
        if k == 12:
            ws.Range(g).Insert(Shift=X.xlShiftToRight)
            return f"{ws.Name} insert cells {g}, shift right"
        if k == 13:
            ws.Range(g).Delete(Shift=X.xlShiftUp)
            return f"{ws.Name} delete cells {g}, shift up"
        if k == 14:
            c, r1 = r.randint(0, len(COLS) - 3), r.randint(1, self.rows - 5)
            g = f"{COLS[c]}{r1}:{COLS[c]}{r1 + r.randint(0, 4)}"
            ws.Range(g).Value = [[f"{r.randint(0, 50)},{r.randint(0, 50)}"] for _ in range(ws.Range(g).Rows.Count)]
            ws.Range(g).TextToColumns(Comma=True)
            return f"{ws.Name} {g} written as pairs and split into columns"
        c, r1 = r.choice(COLS), r.randint(1, self.rows - 8)
        g = f"{c}{r1}:{c}{r1 + r.randint(2, 7)}"
        step = r.randint(1, 4)
        ws.Range(g).DataSeries(Step=step)
        return f"{ws.Name} a series by {step} down {g}"

    def sheets_step(self, ws):
        """--sheets: a sheet renamed (formulas name it), moved (what a reference through several sheets takes in changes),
        hidden and shown."""
        from yc import excel as X

        r = self.rnd
        k = r.randint(0, 5)
        if k in (0, 1):
            old = ws.Name
            new = r.choice([f"S{r.randint(1, 999)}", f"My Sheet {r.randint(1, 99)}", f"O'Neil {r.randint(1, 99)}", f"Q{r.randint(1, 9)}-data"])
            ws.Name = new
            return f"sheet {old} renamed {new}"
        if k in (2, 3, 4):
            other = r.choice(list(X.Worksheets))
            if r.random() < 0.5:
                ws.Move(Before=other)
                return f"sheet {ws.Name} moved before {other.Name}"
            ws.Move(After=other)
            return f"sheet {ws.Name} moved after {other.Name}"
        show = not ws.Visible
        ws.Visible = show
        return f"sheet {ws.Name} {'shown' if show else 'hidden'}"

    def py_step(self):
        from yc import excel as X

        r = self.rnd
        ws = r.choice(list(X.Worksheets))
        if self.a.names and r.random() < 0.12:
            return self.name_step(ws)
        if self.a.data and r.random() < 0.2:
            return self.data_step(ws)
        if self.a.tables and r.random() < 0.22:
            return self.table_step(ws)
        if self.a.lists and r.random() < 0.2:
            return self.list_step(ws)
        if self.a.live and r.random() < 0.3:   # a few topics tick
            from yc import ui
            names = r.sample([f"T{i}" for i in range(16)], r.randint(1, 6))
            vals = [r.randint(1, 99) + r.choice([0, 0.5]) for _ in names]
            topics = X.Application.Topics
            topics.Push(topics.Register(names), vals)
            ui._rq("sync")
            self.pushed.update(zip(names, vals))
            return f"pushed {dict(zip(names, vals))}"
        if self.a.edits and r.random() < 0.25:
            return self.edit_step(ws)
        if self.a.sheets and r.random() < 0.08:
            return self.sheets_step(ws)
        k = r.random()
        if k < 0.25:
            c, v = self.cell(), r.randint(-5, 50)
            ws.Range(c).Value = v
            return f"{ws.Name}!{c} = {v}"
        if k < 0.50:
            c, f = self.cell(), self.formula()
            ws.Range(c).Formula = f
            return f"{ws.Name}!{c} := {f}"
        if k < 0.58:
            a, n = r.randint(1, self.rows), r.randint(1, 3)
            ws.Range(f"{a}:{a + n - 1}").EntireRow.Insert()
            return f"{ws.Name} insert rows {a} x{n}"
        if k < 0.66:
            a, n = r.randint(1, self.rows), r.randint(1, 3)
            ws.Range(f"{a}:{a + n - 1}").EntireRow.Delete()
            return f"{ws.Name} delete rows {a} x{n}"
        if k < 0.71:
            c = r.choice(COLS)
            ws.Range(f"{c}:{c}").EntireColumn.Insert()
            return f"{ws.Name} insert column {c}"
        if k < 0.76:
            c = r.choice(COLS)
            ws.Range(f"{c}:{c}").EntireColumn.Delete()
            return f"{ws.Name} delete column {c}"
        if k < 0.80:
            g = self.rng()
            ws.Range(g).Insert(Shift=X.xlShiftDown)
            return f"{ws.Name} insert cells {g}, shift down"
        if k < 0.84:
            g = self.rng()
            ws.Range(g).Delete(Shift=X.xlShiftToLeft)
            return f"{ws.Name} delete cells {g}, shift left"
        if k < 0.88:
            g = self.rng()
            ws.Range(g).ClearContents()
            return f"{ws.Name} clear {g}"
        if k < 0.92:
            g, d = self.rng(), self.cell()
            ws.Range(g).Cut(Destination=ws.Range(d))
            return f"{ws.Name} cut {g} to {d}"
        if k < 0.95:
            g, d = self.rng(), self.cell()
            ws.Range(g).Copy(Destination=ws.Range(d))
            return f"{ws.Name} copy {g} to {d}"
        if k < 0.97 and X.Worksheets.Count < 4:
            ws.Copy(After=ws)
            return f"copy sheet {ws.Name}"
        if X.Worksheets.Count > 2:
            n = ws.Name
            ws.Delete()
            return f"delete sheet {n}"
        X.Worksheets.Add()
        return "add sheet"

    def run_recalc(self):
        from yc import excel as X

        if self.a.manual:
            X.Application.Calculation = X.xlCalculationManual
        waiting = 0
        for i in range(self.a.steps):
            try:
                what = self.py_step()
            except Exception as e:  # noqa: BLE001 - a refused change (a part of an array...) is a step too
                what = f"(refused: {type(e).__name__}: {str(e)[:120]})"
            self.log.append(f"{i}: {what}")
            if self.p.poll() is not None:
                self.problem("CRASH", [])
                return
            if self.a.manual:
                waiting += 1
                if waiting < 8 and i + 1 < self.a.steps and self.rnd.random() < 0.7:
                    continue
                waiting = 0
                X.Application.Calculate()
            self.no_cycles()
            if self.a.every or i + 1 == self.a.steps or self.check.random() < 0.3:
                self.full_equals_incremental()
            elif self.a.live:
                self.quotes_show_the_last_push(self.snap())
            if self.problems > 3:
                return
        # (a workbook opened again has no feed: its =QUOTE cells show #CONNECT!; and a copy saved elsewhere has no project)
        if not self.problems and not self.a.live and not self.a.udf:
            self.reopened_equals()

    def reopened_equals(self):
        """What the steps left, saved as .ycg and as .xlsx and opened by another YCGrid: the same values and formulas."""
        import yc
        from yc import excel as X

        X.Application.CalculateFull()
        # an .xlsx copy has no tables (their formulas are written as the cells they name) and no filter, so what counts
        # the rows shown counts others there (ADR 0004): only the .ycg is checked then
        for ext in ("ycg",) if self.a.tables or self.a.data else ("ycg", "xlsx"):
            saved = self.snap()
            if ext == "xlsx":   # a reference to a deleted sheet is written without its cells (Excel refuses #REF!A1 in a file)
                dead = re.compile(r"#REF!\$?[A-Z]*\$?[0-9]*(:\$?[A-Z]*\$?[0-9]*)?")
                saved = {n: (v, [[dead.sub("#REF!", x) if isinstance(x, str) and "#REF!" in x else x for x in row] for row in f])
                         for n, (v, f) in saved.items()}
            path = os.path.join(tempfile.gettempdir(), f"calc_fuzz{self.a.seed}.{ext}")
            if os.path.exists(path):
                os.remove(path)
            X.ActiveWorkbook.SaveAs(path)
            q = yc.launch(path, hidden=True, exe=self.a.exe, lang="en")
            try:
                yc.connect(target=q.pid)
                got = self.snap()
            finally:
                q.terminate()
                q.wait(10)
                yc.connect(target=self.p.pid)
            # a range of one cell whose ends differ in $ (=SUM(A$5:A5) in the first row of a running total) is written
            # with either end first: the cells that share the formula keep one order, as in Excel, and which one it is
            # goes by the cell it is read from
            one = re.compile(r"(\$?[A-Z]{1,3}\$?[0-9]+):(\$?[A-Z]{1,3}\$?[0-9]+)")

            def ends(m):
                a, b = m.group(1), m.group(2)
                return ":".join(sorted((a, b))) if a.replace("$", "") == b.replace("$", "") else m.group(0)

            def texts(cells):
                return {n: (v, [[one.sub(ends, x) if isinstance(x, str) and "$" in x else x for x in row] for row in f])
                        for n, (v, f) in cells.items()}

            d = self.diff(texts(saved), texts(got), f".{ext} opened again")
            if d:
                self.problem(f"FILES: the workbook saved as .{ext} comes back with other cells", d, last=4)

    # ---- undo: UI changes ----
    def inp(self, script):
        self.conn.request("ui.input", {"script": script, "timeout_ms": 8000}, timeout=30)

    def ui_edit_step(self, ws):
        """--edits: fills the other three ways, cells merged and unmerged, Paste Values / Formulas / Transpose, Clear All,
        an entry ended with Ctrl+Enter over the selection."""
        from yc import ui

        r = self.rnd
        g = self.rng()
        k = r.randint(0, 10)
        if k < 3:
            how = ["k:c-R", "x:FillUp", "x:FillLeft"][k]
            self.inp(f"g:{g}|w:2|{how}|w:3")
            return f"{ws.Name} {['fill right', 'fill up', 'fill left'][k]} {g}"
        if k in (3, 4):
            g = self.small()
            how = "MergeCenter" if k == 3 else "MergeAcross"
            self.inp(f"g:{g}|w:2|x:{how}|w:3")
            if ui.state().get("dialog"):   # only the upper-left value is kept: OK
                self.inp("k:Enter|w:3")
            return f"{ws.Name} {how} {g}"
        if k == 5:
            self.inp(f"g:{g}|w:2|x:UnmergeCells|w:3")
            return f"{ws.Name} unmerge {g}"
        if k in (6, 7, 8):
            d = self.cell()
            how = ["PasteValues", "PasteFormulas", "PasteTranspose"][k - 6]
            g = self.small() if r.random() < 0.6 else g
            self.inp(f"g:{g}|w:2|k:c-C|w:2|g:{d}|w:2|x:{how}|w:3|k:Escape")
            return f"{ws.Name} copy {g}, {how} at {d}"
        if k == 9:
            self.inp(f"g:{g}|w:2|x:ClearAll|w:3")
            return f"{ws.Name} Clear All {g}"
        v = self.formula() if r.random() < 0.5 else r.randint(-5, 50) + 0.5
        self.inp(f"g:{g}|w:2|t:{v}|k:c-Enter|w:3")
        return f"{ws.Name} {v} entered over {g} with Ctrl+Enter"

    def ui_step(self):
        from yc import excel as X

        r = self.rnd
        ws = r.choice(list(X.Worksheets))
        ws.Activate()
        if self.a.edits and r.random() < 0.3:
            return self.ui_edit_step(ws)
        k = r.random()
        if k < 0.30:
            c, v = self.cell(), r.randint(-5, 50) + 0.5   # never the value already there
            self.inp(f"g:{c}|t:{v}|k:Enter|w:2")
            return f"{ws.Name} type {c} {v}"
        if k < 0.50:
            c, f = self.cell(), self.formula()
            self.inp(f"g:{c}|t:{f}|k:Enter|w:2")
            return f"{ws.Name} type {c} {f}"
        if k < 0.58:
            a, n = r.randint(1, self.rows), r.randint(1, 3)
            self.inp(f"g:{a}:{a + n - 1}|w:2|x:InsertRows|w:3")
            return f"{ws.Name} insert rows {a} x{n}"
        if k < 0.66:
            a, n = r.randint(1, self.rows), r.randint(1, 3)
            self.inp(f"g:{a}:{a + n - 1}|w:2|x:DeleteRows|w:3")
            return f"{ws.Name} delete rows {a} x{n}"
        if k < 0.71:
            c = r.choice(COLS)
            self.inp(f"g:{c}:{c}|w:2|x:InsertColumns|w:3")
            return f"{ws.Name} insert column {c}"
        if k < 0.76:
            c = r.choice(COLS)
            self.inp(f"g:{c}:{c}|w:2|x:DeleteColumns|w:3")
            return f"{ws.Name} delete column {c}"
        if k < 0.81:
            g = self.rng()
            self.inp(f"g:{g}|w:2|k:c-D|w:3")
            return f"{ws.Name} fill down {g}"
        if k < 0.85:
            g = self.rng()
            self.inp(f"g:{g}|w:2|k:Delete|w:3")
            return f"{ws.Name} Delete {g}"
        if k < 0.90:
            g, d = self.rng(), self.cell()
            self.inp(f"g:{g}|w:2|k:c-C|w:2|g:{d}|w:2|k:c-V|w:3|k:Escape")
            return f"{ws.Name} copy {g}, paste at {d}"
        if k < 0.94:
            g, d = self.rng(), self.cell()
            self.inp(f"g:{g}|w:2|k:c-X|w:2|g:{d}|w:2|k:c-V|w:3")
            return f"{ws.Name} cut {g}, paste at {d}"
        g = f"A{r.randint(1, 10)}:{r.choice(COLS)}{r.randint(12, self.rows)}"
        self.inp(f"g:{g}|w:2|x:SortAscending|w:4|k:Escape")
        return f"{ws.Name} sort {g}"

    def run_undo(self):
        from yc import excel as X, ui

        manual = self.a.manual
        if manual:
            X.Application.Calculation = X.xlCalculationManual

        def settle():   # manual calculation: what the steps left waiting is calculated (F9) before the cells are compared
            if manual:
                self.inp("k:F9|w:3")

        first = self.snap()
        # (what, cells before, cells after, entries) of the steps on the undo list, oldest first. entries: a formula typed
        # into a table's column is two, the typing and the column it fills (Excel's Calculated Column)
        steps = []

        def check(want, what):
            settle()
            got = self.snap()
            d = self.diff(want, got, what)
            if d:
                self.problem(f"UNDO: {what} doesn't give back the cells", d, last=4)

        for i in range(self.a.steps):
            r = self.rnd.random()
            if steps and r < 0.25:
                n = 1 if r < 0.18 else self.rnd.randint(1, min(4, len(steps)))
                presses = sum(s[3] for s in steps[-n:])
                self.inp("|".join(["k:c-Z|w:3"] * presses))
                self.log.append(f"{i}: Ctrl+Z x{n} (back over {[s[0] for s in steps[-n:]]})")
                check(steps[-n][1], f"Ctrl+Z x{n}")
                self.inp("|".join(["k:c-Y|w:3"] * presses))
                self.log.append(f"{i}: Ctrl+Y x{n}")
                check(steps[-1][2], f"Ctrl+Y x{n}")
                if self.problems > 3:
                    return
                continue
            if i % 50 == 49:   # Python inserting rows drops the steps undone with their whole version (not all of them)
                ws0 = X.Worksheets(1)
                X.Application.CutCopyMode = False   # (with cells copied, Insert would insert them, as in Excel)
                ws0.Rows(300).Insert()
                ws0.Rows(300).Delete()
                settle()
                first, steps = self.snap(), []
                self.log.append(f"{i}: (the undo list cleared)")
            if self.a.live and i % 8 == 7:
                # a few topics tick: each =QUOTE cell shows the last value pushed, wherever the steps, Undo and Redo took
                # it. The cells are other cells from here on: the steps before aren't gone back over
                names = self.rnd.sample([f"T{k}" for k in range(16)], self.rnd.randint(1, 6))
                vals = [self.rnd.randint(1, 99) + self.rnd.choice([0, 0.5]) for _ in names]
                topics = X.Application.Topics
                topics.Push(topics.Register(names), vals)
                ui._rq("sync")
                self.pushed.update(zip(names, vals))
                settle()
                first, steps = self.snap(), []
                self.log.append(f"{i}: pushed {dict(zip(names, vals))}")
                self.quotes_show_the_last_push(first)
            before = steps[-1][2] if steps else first
            u0 = ui.state()["undo"]
            depth0, made0 = u0["depth"], u0.get("made")
            try:
                what = self.ui_step()
                for _ in range(self.rnd.randint(0, 2) if manual else 0):   # several steps wait together for F9
                    what += "; " + self.ui_step()
            except Exception as e:  # noqa: BLE001
                what = f"(client: {type(e).__name__}: {str(e)[:120]})"
            settle()
            if any(w.CircularReference is not None for w in X.Worksheets):   # typed or pasted: taken back
                if ui.state().get("dialog"):   # Excel's circular reference warning (the first time): OK
                    self.inp("k:Enter|w:3")
                entries = max(1, ui.state()["undo"]["made"] - made0) if made0 is not None else 1
                self.inp("|".join(["k:c-Z|w:3"] * entries))
                settle()
                what += " (circular: undone)"
            st = ui.state()
            if st.get("dialog"):
                what += f" (a dialog stayed open: {st.get('status')!r}; Escape)"
                self.inp("k:Escape|w:3")
            self.log.append(f"{i}: {what}")
            if self.p.poll() is not None:
                self.problem("CRASH", [])
                return
            if manual and any(w.CircularReference is not None for w in X.Worksheets):
                # with manual calculation a formula that reads itself is met when it is next calculated, not when it is
                # entered (Excel says so at once): it came with an earlier step and is still there. Its cells are cleared,
                # and the steps so far aren't gone back over
                self.no_cycles()
                first, steps = self.snap(), []
                continue
            after = self.full_equals_incremental() if self.a.every or self.check.random() < 0.3 else self.snap()
            # at the undo list's limit (100) a new step drops the oldest and the depth stays: Python's writes leave the
            # steps undone by their cells, so the list fills up (seed 3028 reported a typed cell as no step). The count
            # of steps made tells: taking a step there for any action, a sort that made none was "undone" by taking
            # back the typing before it (seed 3130)
            u1 = ui.state()["undo"]
            made = u1["made"] > made0 if made0 is not None else (u1["depth"] > depth0 or depth0 >= UNDO_LIMIT)
            if "(circular: undone)" in what:   # its step was taken back here: the list is as it was
                made = False
            if made:   # clearing empty cells is a step too
                steps = (steps + [(what, before, after, max(1, u1["made"] - made0) if made0 is not None else 1)])[-30:]
            elif self.diff(before, after, "same"):
                lines = self.diff(before, after, "changed")
                if "(circular: undone)" in what:
                    # what a circular reference calculated stays when the entry that made it is taken back: Excel 16
                    # keeps a cycle's values (measured 2026-12-16: an XLOOKUP spilling over its own lookup column once
                    # a count it reads reached the value keeps its spill when the count goes back, and at a full
                    # calculation; seed 6580)
                    kept = self.cycle_cells()
                    lines = [ln for ln in lines if ln.split(" ")[1] not in kept]
                if lines:
                    self.problem("UNDO: the cells changed without a step on the undo list",
                                 lines + [f"undo depth {depth0} -> {ui.state()['undo']['depth']}"])
            if self.problems > 3:
                return
        # save / reopen
        if self.a.live or self.a.udf:   # (a workbook opened again has no feed: its =QUOTE cells show #CONNECT!)
            return
        import yc

        path = os.path.join(tempfile.gettempdir(), f"calc_fuzz{self.a.seed}.ycg")
        saved = self.snap()
        X.ActiveWorkbook.SaveAs(path)
        self.p.terminate()
        self.p.wait(10)
        self.p = yc.launch(path, hidden=True, exe=self.a.exe, lang="en")
        yc.connect(target=self.p.pid)
        d = self.diff(saved, self.snap(), "save / reopen")
        if d:
            self.problem("SAVE: the reopened workbook has other cells", d)


# ---- files: save and open again ----
FILE_FORMULAS = ["=SUM(A1:A5)", "=AVERAGE(B1:B9)", "=IF(A1>5,\"big\",\"small\")", "=VLOOKUP(3,A1:C9,2,FALSE)",
                 "=TEXT(A1,\"0.00\")", "=A1&\" \"&B1", "=ROUND(PI()*A1,3)", "=IFERROR(1/0,\"div\")",
                 "=COUNTIFS(A1:A9,\">2\",B1:B9,\"<50\")", "=SUMPRODUCT(A1:A3,B1:B3)", "=INDEX(A1:C9,2,3)", "=MATCH(4,A1:A9,0)",
                 "=DATE(2026,10,30)", "=EDATE(DATE(2026,1,31),1)", "=LEFT(\"hello\",2)", "=SUBSTITUTE(\"a-b-c\",\"-\",\"+\")",
                 "=MAX(A:A)", "=SUM(Sheet2!A1:B3)", "=XLOOKUP(5,A1:A9,B1:B9,\"none\")", "=LET(x,A1,x*x+1)", "=SEQUENCE(2,2)",
                 "=FILTER(A1:A9,A1:A9>3)", "=SORT(B1:B5)", "=UNIQUE(C1:C9)", "=TEXTJOIN(\",\",TRUE,A1:A4)",
                 "=IFS(A1>3,1,TRUE,2)", "=SWITCH(A2,1,\"one\",\"other\")", "=$A$1+A$2+$B3", "=SUM(A1:A3 B2:B4)", "=-2^2",
                 "=10%", "=\"a\"\"b\"", "=TRUE", "=NA()", "=ROWS(A:A)", "=SUM(1:1)", "=AND(A1>0,OR(B1<0,C1=\"x\"))"]
FILE_VALUES = [0, 1, -1, 3.5, 1e-10, 123456789012, "text", "台積電", True, False, "'0012", 0.1 + 0.2]
FILE_FORMATS = ["0.00", "#,##0", "yyyy-mm-dd", "0%", "@", "General", "[Red]0.0;[Blue]-0.0"]


def run_files(f):
    import yc
    from yc import excel as X

    r = f.rnd
    ws1 = X.Worksheets(1)
    X.Worksheets.Add(After=ws1)
    for ws in X.Worksheets:
        ws.Range("A1:C9").Value = [[r.randint(0, 9) for _ in range(3)] for _ in range(9)]
        for _ in range(f.a.steps):
            c = f"{r.choice('ABCDEF')}{r.randint(1, 15)}"
            v = r.choice(FILE_FORMULAS) if r.random() < 0.6 else r.choice(FILE_VALUES)
            try:
                if isinstance(v, str) and v.startswith("="):
                    ws.Range(c).Formula = v
                else:
                    ws.Range(c).Value = v
            except Exception:  # noqa: BLE001 - a refused formula is a step too
                pass
            f.log.append(f"{ws.Name}!{c} {v!r}")
            if r.random() < 0.3:
                ws.Range(c).NumberFormat = r.choice(FILE_FORMATS)
    for _ in range(50):   # circular references give other values at every calculation
        cr = [x for x in (w.CircularReference for w in X.Worksheets) if x is not None]
        if not cr:
            break
        for x in cr:
            x.ClearContents()

    def cells():
        # each cell's format: a range's NumberFormat is one value (None when its cells differ), as in Excel
        def formats(ws):
            return [[ws.Cells(i, j).NumberFormat for j in range(1, 7)] for i in range(1, 16)]

        return {ws.Name: (ws.Range("A1:F15").Value2, ws.Range("A1:F15").Formula, formats(ws)) for ws in X.Worksheets}

    for ext in ("ycg", "xlsx"):
        before = cells()
        path = os.path.join(tempfile.gettempdir(), f"calc_fuzz_files{f.a.seed}.{ext}")
        if os.path.exists(path):
            os.remove(path)
        X.ActiveWorkbook.SaveAs(path)
        q = yc.launch(path, hidden=True, exe=f.a.exe, lang="en")
        try:
            yc.connect(target=q.pid)
            after = cells()
        finally:
            q.terminate()
            q.wait(10)
            yc.connect(target=f.p.pid)
        lines = []
        for n, (va, fa, na) in before.items():
            if n not in after:
                lines.append(f"{ext}: sheet {n} missing")
                continue
            for k, what in enumerate(("value", "formula", "format")):
                a, b = before[n][k], after[n][k]
                for i in range(len(a)):
                    for j in range(len(a[i])):
                        x, y = a[i][j], b[i][j]
                        if x != y and not (isinstance(x, float) and isinstance(y, float) and abs(x - y) <= 1e-12 * max(1, abs(x))):
                            lines.append(f"{ext}: {n}!{'ABCDEF'[j]}{i + 1} {what}: {x!r} -> {y!r} (formula {fa[i][j]!r})")
        if lines:
            f.problem(f"FILES: the reopened .{ext} has other cells", lines, last=0)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--mode", choices=["recalc", "undo", "files"], default="recalc")
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--steps", type=int, default=300)
    ap.add_argument("--names", action="store_true", help="defined names too; recalc: defined again and deleted along the way")
    ap.add_argument("--tables", action="store_true", help="tables too; recalc: grown, resized, filtered, sorted and removed along the way")
    ap.add_argument("--data", action="store_true", help="recalc: ranges sorted, filtered and cleared of duplicates, rows and columns hidden and shown")
    ap.add_argument("--lists", action="store_true", help="recalc: 150 rows with columns of formulas filled down, filled again, sorted and pasted over")
    ap.add_argument("--edits", action="store_true", help="fills, Paste Special, merged cells; recalc: Replace, text split into columns too")
    ap.add_argument("--arrays", action="store_true", help="dynamic arrays whose size follows the data, and what reads them")
    ap.add_argument("--sheets", action="store_true", help="references through several sheets and INDIRECT; recalc: sheets renamed and moved")
    ap.add_argument("--live", action="store_true", help="=QUOTE cells, with values pushed to their topics between the steps")
    ap.add_argument("--udf", action="store_true", help="formulas that call Python functions, one of them slow")
    ap.add_argument("--manual", action="store_true", help="calculation is manual, several steps wait together for Calculate")
    ap.add_argument("--every", action="store_true", help="compare with a full calculation after every step: finds the step of a failing seed")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    a = ap.parse_args()
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(a.exe)), "python"))
    f = Fuzz(a)
    t0 = time.time()
    try:
        f.setup()
        if a.mode == "recalc":
            f.run_recalc()
        elif a.mode == "undo":
            f.run_undo()
        else:
            run_files(f)
    finally:
        try:
            f.p.terminate()
        except Exception:  # noqa: BLE001
            pass
    print(f"{a.mode} seed {a.seed}: {len(f.log)} steps in {time.time() - t0:.0f}s, problems: {f.problems}")
    return 1 if f.problems else 0


if __name__ == "__main__":
    sys.exit(main())
