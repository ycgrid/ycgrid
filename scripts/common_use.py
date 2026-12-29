# SPDX-License-Identifier: Apache-2.0
r"""Everyday work on realistic workbooks in a hidden YCGrid, every value checked (docs/random-testing.md).

    <YCGrid>\runtime\python\python.exe -E -s scripts\common_use.py [--seed N] [--count K] [--tasks T] [--big] [--exe path]

A scenario (one seed) is a workbook people keep: a trade list with calculated columns, a price list it looks names up in,
a summary by symbol (SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, positions and P&L), and a sheet of common functions over the
list. Its shape varies as people's do: a plain list or a table; US tickers, Taiwan's numeric codes or codes kept as text;
VLOOKUP, XLOOKUP or INDEX / MATCH; fixed ranges, whole columns or the table's names; 40 to 400 rows, or 300,000 with --big.

On it a person works for T tasks, drawn by how common they are: typing trades and changes, filling a formula down, sorting,
filtering and what is done to the rows shown, copying, inserting and deleting rows and columns, Find and Replace, Undo and
Redo, a PivotTable, a chart, a new sheet, renaming, formats, AutoSum, Remove Duplicates, columns of running totals,
ranks and counts beside a list, a report laid out, saving and opening (.ycg, .xlsx, .csv). The keys and commands are the ones people use. A plain Python model does the same work beside it.

After every task every cell of every sheet must hold the model's value. A task is also wrong when YCGrid ends, shows an
error or leaves a dialog open, or its window stands still for more than --slow seconds (3). A difference is
printed with the tasks before it; the seed replays it. Exit code 1 when a scenario failed.
"""
from __future__ import annotations

import argparse
import bisect
import collections
import datetime
import heapq
import math
import os
import random
import re
import statistics
import sys
import tempfile
import time
import traceback

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
EPOCH = datetime.date(1899, 12, 30)

US = [("AAPL", "Apple"), ("MSFT", "Microsoft"), ("NVDA", "Nvidia"), ("TSM", "TSMC ADR"), ("AMD", "AMD"), ("META", "Meta Platforms"),
      ("GOOG", "Alphabet"), ("INTC", "Intel")]
TW = [(2330, "台積電"), (2317, "鴻海"), (2454, "聯發科"), (2412, "中華電"), (1301, "台塑"), (2882, "國泰金"), (3008, "大立光")]
TEXT = [("0050", "元大台灣50"), ("0056", "元大高股息"), ("00878", "國泰永續高股息"), ("2330", "台積電"), ("2317", "鴻海"), ("6488", "環球晶")]
NOTES = ["", "", "", "hedge", "roll to June", "停損", "client, urgent", "50% of the order", "a \"block\" trade"]
DATE, SYM, SIDE, QTY, PRICE, NOTE = range(6)
FIELDS = {"Date": DATE, "Symbol": SYM, "Side": SIDE, "Qty": QTY, "Price": PRICE, "Note": NOTE}


class Failed(Exception):
    """The workbook isn't what the model says."""


def letter(i: int) -> str:
    s = ""
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def excel_round(x: float, n: int) -> float:
    f = 10.0 ** n
    return math.copysign(math.floor(float(repr(abs(x) * f)) + 0.5 + 1e-9), x) / f


class State:
    """What the workbook holds. Rows are tuples, so a copy of the lists is a copy of the state."""

    def __init__(self):
        self.cols: list[str] = []
        self.rows: list[tuple] = []
        self.symbols: list[tuple] = []   # code, name, last, previous close
        self.sheet = "Trades"
        self.extra: dict[str, list[list]] = {}   # the other sheets' cells, by name

    def copy(self) -> "State":
        s = State()
        s.cols, s.rows, s.symbols, s.sheet = list(self.cols), list(self.rows), list(self.symbols), self.sheet
        s.extra = {k: [list(r) for r in v] for k, v in self.extra.items()}
        return s


class Columns:
    """What the formulas of task_row_formulas give beside the rows (symbol, side, quantity, price)."""

    def __init__(self, rows: list[tuple]):
        self.a, self.s, self.q, self.p = (list(c) for c in zip(*rows))
        self.of: dict = {}
        for i, a in enumerate(self.a):
            self.of.setdefault(a, []).append(i)

    def each(self, f) -> list:
        of = {a: f(g) for a, g in self.of.items()}
        return [of[a] for a in self.a]

    def running(self, f, by=False) -> list:
        sums, out = {}, []
        for i, a in enumerate(self.a):
            k = a if by else None
            sums[k] = sums.get(k, 0) + f(i)
            out.append(sums[k])
        return out

    def nth(self) -> list:
        return self.running(lambda i: 1, by=True)

    def pairs(self) -> list:
        n = collections.Counter(zip(self.a, self.s))
        return [n[k] for k in zip(self.a, self.s)]

    def ranks(self, by=False) -> list:
        out = [0] * len(self.p)
        for g in self.of.values() if by else [range(len(self.p))]:
            up = sorted(self.p[i] for i in g)
            for i in g:
                out[i] = len(up) - bisect.bisect_right(up, self.p[i]) + 1
        return out

    def medians(self) -> list:
        low, high, out = [], [], []   # the lower half (negated) and the upper one
        for p in self.p:
            heapq.heappush(high, -heapq.heappushpop(low, -p))
            if len(high) > len(low):
                heapq.heappush(low, -heapq.heappop(high))
            out.append(-low[0] if len(low) > len(high) else (high[0] - low[0]) / 2)
        return out

    def deviations(self) -> list:
        n = s = q = 0
        out = []
        for p in self.p:
            c = round(p * 100)   # (whole cents: exact)
            n, s, q = n + 1, s + c, q + c * c
            out.append(math.sqrt((n * q - s * s) / (n * n)) / 100)
        return out

    def below(self) -> list:
        up = sorted(self.p)
        return [bisect.bisect_left(up, v) / len(up) for v in self.p]

    def lower(self) -> list:
        up = [0] + sorted(set(self.p))
        return [up[bisect.bisect_left(up, v) - 1] for v in self.p]

    def before(self) -> list:
        last, out = {}, []
        for a, p in zip(self.a, self.p):
            out.append(last.get(a, ""))
            last[a] = p
        return out

    def again(self) -> list:
        seen, out = set(), []
        for k in zip(self.a, self.q):
            out.append("again" if k in seen else "")
            seen.add(k)
        return out

    def balance(self) -> list:
        return self.running(lambda i: self.q[i] if self.s[i] == "Buy" else -self.q[i])

    def drawdown(self) -> list:
        high, out = -math.inf, []
        for b, n in zip(self.balance(), self.each(len)):
            high = max(high, b)
            out.append(high - b + n)
        return out

    def at_first(self) -> list:
        b = self.balance()
        return [v if n == 1 else "" for v, n in zip(self.each(lambda g: sum(b[i] for i in g)), self.nth())]

    def by_side(self) -> list:
        sums: dict = {}
        for s, b in zip(self.s, self.balance()):
            sums[s] = sums.get(s, 0) + b
        return [sums[s] for s in self.s]


class Scenario:
    def __init__(self, a, seed: int):
        self.a, self.seed = a, seed
        self.r = random.Random(seed)
        r = self.r
        self.codes = r.choice([US, TW, TEXT])
        self.table = r.random() < 0.45
        self.lookup = r.choice(["vlookup", "xlookup", "index"])
        self.refs = "table" if self.table and r.random() < 0.6 else r.choice(["fixed", "column"])
        self.lang = "zh-TW" if r.random() < 0.3 else "en"
        self.big = a.big
        self.st = State()
        self.log: list[str] = []
        self.undo: list[tuple] = []      # (how many steps, the state before, the state after) of the newest tasks made by hand
        self.filter = None               # (field, what is shown) while the list is filtered
        self.p = None
        self.path = None
        self.dir = tempfile.mkdtemp(prefix="yc_common_")
        self.slowest = (0.0, "")
        self.worst = (0.0, "")           # the longest frame, and its task

    # ---- YCGrid ----
    def start(self, path=None):
        import yc

        self.p = yc.launch(path, hidden=True, exe=self.a.exe, lang=self.lang, size=(1920, 1080), timeout=60)
        self.conn = yc.connect(target=self.p.pid)
        ask = self.conn.request

        def timed(method, params=None, *a, **k):
            t0 = time.time()
            try:
                return ask(method, params, *a, **k)
            finally:
                dt = time.time() - t0
                if dt > 1.0 and self.a.verbose:
                    print(f"      {dt:.1f} s {method} {str(params)[:150]}", flush=True)

        self.conn.request = timed

    def stop(self):
        if self.p:
            try:
                self.p.terminate()
                self.p.wait(10)
            except Exception:  # noqa: BLE001
                pass

    def inp(self, script: str):
        done = self.conn.request("ui.input", {"script": script, "timeout_ms": 60000}, timeout=90)
        if isinstance(done, dict) and done.get("done") is False:
            raise Failed(f"the keys weren't taken in a minute: {script[:120]}")

    # ---- the list ----
    def col(self, name: str) -> str:
        return letter(self.st.cols.index(name) + 1)

    @property
    def last(self) -> int:
        return len(self.st.rows) + 1

    def ws(self):
        from yc import excel as X

        return X.Worksheets(self.st.sheet)

    def rng(self, name: str, absolute=True) -> str:
        """A column of the list as the summary's formulas name it when they are written."""
        c = self.col(name)
        if self.refs == "table":
            return f"Trades[{name}]"
        if self.refs == "column":
            return f"{self.st.sheet}!${c}:${c}"
        return f"{self.st.sheet}!${c}$2:${c}${self.fixed_end}"

    def calc_formula(self, name: str, row: int) -> str:
        q, p, s, y = (f"{self.col(c)}{row}" for c in ("Qty", "Price", "Side", "Symbol"))
        if name == "Amount":
            return f"={q}*{p}"
        if name == "Signed":
            return f'=IF({s}="Buy",{q},-{q})'
        if name == "Fee":
            return f"=ROUND({self.col('Amount')}{row}*0.001425,2)"
        if self.lookup == "vlookup":
            return f"=VLOOKUP({y},Symbols!$A$2:$D$50,2,FALSE)"
        if self.lookup == "xlookup":
            return f'=XLOOKUP({y},Symbols!$A$2:$A$50,Symbols!$B$2:$B$50,"?")'
        return f"=INDEX(Symbols!$B$2:$B$50,MATCH({y},Symbols!$A$2:$A$50,0))"

    def calc_value(self, name: str, row: tuple, names: dict):
        amount = row[QTY] * row[PRICE]
        if name == "Amount":
            return amount
        if name == "Signed":
            return row[QTY] if row[SIDE] == "Buy" else -row[QTY]
        if name == "Fee":
            return excel_round(amount * 0.001425, 2)
        return names[row[SYM]]

    def new_row(self) -> tuple:
        r = self.r
        code = r.choice(self.codes)[0]
        last = next(s[2] for s in self.st.symbols if s[0] == code)
        return (46000 + r.randint(0, 340), code, r.choice(["Buy", "Sell"]), r.choice([1, 2, 5, 10, 100, 1000, 2000]) * r.randint(1, 9),
                round(last * r.uniform(0.9, 1.1), r.choice([0, 1, 2])), r.choice(NOTES))

    def setup(self):
        from yc import excel as X

        r, st = self.r, self.st
        X.Application.DisplayAlerts = False
        st.symbols = [(c, n, round(r.uniform(20, 900), 2), round(r.uniform(20, 900), 2)) for c, n in self.codes]
        n = 300000 if self.big else r.choice([40, 80, 150, 400])
        st.rows = [self.new_row() for _ in range(n)]
        base = ["Date", "Symbol", "Side", "Qty", "Price", "Note"]
        if r.random() < 0.3:
            base = ["Symbol", "Date", "Side", "Price", "Qty", "Note"]
        st.cols = base[:5] + ["Amount", "Name", "Signed"] + base[5:]
        self.fixed_end = n + (5000 if self.big else 1000)
        ws = X.Worksheets(1)
        ws.Name = "Trades"
        sy = X.Worksheets.Add(After=ws)
        sy.Name = "Symbols"
        su = X.Worksheets.Add(After=sy)
        su.Name = "Summary"
        fn = X.Worksheets.Add(After=su)
        fn.Name = "Checks"
        if self.codes is TEXT:
            ws.Columns(self.col("Symbol")).NumberFormat = "@"
            sy.Columns("A").NumberFormat = "@"
            su.Columns("A").NumberFormat = "@"
        sy.Range("A1:E1").Value = [["Code", "Name", "Last", "Prev", "Change"]]
        k = len(st.symbols)
        sy.Range(f"A2:D{k + 1}").Value = [list(s) for s in st.symbols]
        sy.Range(f"E2:E{k + 1}").Formula = "=C2/D2-1"
        sy.Range(f"E2:E{k + 1}").NumberFormat = "0.00%"
        ws.Range(f"A1:{letter(len(st.cols))}1").Value = [st.cols]
        for i, c in enumerate(st.cols, 1):
            if c in FIELDS:
                ws.Range(f"{letter(i)}2:{letter(i)}{n + 1}").Value = [[row[FIELDS[c]] or None] for row in st.rows]
        for c in ("Amount", "Name", "Signed"):
            ws.Range(f"{self.col(c)}2:{self.col(c)}{n + 1}").Formula = self.calc_formula(c, 2)
        ws.Range(f"{self.col('Date')}2:{self.col('Date')}{n + 1}").NumberFormat = "yyyy/m/d"
        ws.Range(f"{self.col('Price')}2:{self.col('Amount')}{n + 1}").NumberFormat = "#,##0.00"
        ws.Rows(1).Font.Bold = True
        if self.table:
            ws.ListObjects.Add(X.xlSrcRange, ws.Range(f"A1:{letter(len(st.cols))}{n + 1}"), None, X.xlYes).Name = "Trades"
        elif r.random() < 0.5:
            X.ActiveWorkbook.Names.Add("Qtys", f"={self.st.sheet}!${self.col('Qty')}$2:${self.col('Qty')}${self.fixed_end}")
            self.named = True
        # the summary by symbol
        q, s, d, a, p = (self.rng(c) for c in ("Qty", "Symbol", "Side", "Amount", "Price"))
        su.Range("A1:I1").Value = [["Symbol", "Bought", "Sold", "Net", "Trades", "Avg price", "Highest", "Cash", "P&L"]]
        for i, sm in enumerate(st.symbols, 2):
            su.Range(f"A{i}").Value = sm[0]
            su.Range(f"B{i}:I{i}").Formula = [[
                f'=SUMIFS({q},{s},$A{i},{d},"Buy")', f'=SUMIFS({q},{s},$A{i},{d},"Sell")', f"=B{i}-C{i}", f"=COUNTIFS({s},A{i})",
                f"=IFERROR(AVERAGEIFS({p},{s},A{i}),0)", f"=MAXIFS({p},{s},A{i})",
                f'=SUMIFS({a},{s},A{i},{d},"Sell")-SUMIFS({a},{s},A{i},{d},"Buy")', f"=H{i}+D{i}*VLOOKUP(A{i},Symbols!$A$2:$D$50,3,FALSE)"]]
        t = k + 2
        su.Range(f"A{t}").Value = "Total"
        su.Range(f"B{t}:I{t}").Formula = [[f"=SUM({c}2:{c}{t - 1})" for c in "BCDEFGHI"]]
        self.checks = self.check_formulas(q, s, d, a, p, self.rng("Date"), self.rng("Note"))
        for i, (label, f, _) in enumerate(self.checks, 1):
            fn.Range(f"A{i}").Value = label
            fn.Range(f"B{i}").Formula2 = f
        ws.Activate()
        self.log.append(f"setup: {n} rows, {'table' if self.table else 'list'}, {self.lookup}, {self.refs} references, "
                        f"{self.lang}, columns {st.cols}")

    # ---- common functions over the list, each with its answer ----
    def check_formulas(self, q, s, d, a, p, dt, nt):
        S = statistics
        code = self.codes[0][0]
        lit = f'"{code}"' if isinstance(code, str) else str(code)
        rows = lambda: self.st.rows  # noqa: E731
        amt = lambda: [x[QTY] * x[PRICE] for x in rows()]  # noqa: E731
        qty = lambda: [x[QTY] for x in rows()]  # noqa: E731
        px = lambda: [x[PRICE] for x in rows()]  # noqa: E731
        shown = lambda: [x for x in rows() if self.is_shown(x)]  # noqa: E731
        day = lambda x: EPOCH + datetime.timedelta(x[DATE])  # noqa: E731
        header = 1 if self.refs == "column" else 0
        out = [
            ("sum", f"=SUM({a})", lambda: math.fsum(amt())),
            ("average", f"=AVERAGE({p})", lambda: S.fmean(px())),
            ("count", f"=COUNT({q})", lambda: len(rows())),
            ("counta", f"=COUNTA({s})", lambda: len(rows()) + header),
            ("max", f"=MAX({p})", lambda: max(px())),
            ("min", f"=MIN({p})", lambda: min(px())),
            ("median", f"=MEDIAN({p})", lambda: S.median(px())),
            ("stdev", f"=STDEV.S({p})", lambda: S.stdev(px())),
            ("large", f"=LARGE({q},3)", lambda: sorted(qty())[-3]),
            ("small", f"=SMALL({p},2)", lambda: sorted(px())[1]),
            ("percentile", f"=PERCENTILE.INC({p},0.9)", lambda: self.percentile(px(), 0.9)),
            ("sumif", f'=SUMIF({d},"Buy",{q})', lambda: sum(x[QTY] for x in rows() if x[SIDE] == "Buy")),
            ("countif", f'=COUNTIF({q},">=1000")', lambda: sum(v >= 1000 for v in qty())),
            ("averageif", f'=IFERROR(AVERAGEIF({s},{lit},{p}),0)', lambda: self.mean([x[PRICE] for x in rows() if x[SYM] == code])),
            ("minifs", f'=MINIFS({p},{d},"Sell")', lambda: min([x[PRICE] for x in rows() if x[SIDE] == "Sell"] or [0])),
            ("countifs dates", f'=COUNTIFS({dt},">="&DATE(2026,3,1),{dt},"<"&DATE(2026,6,1))',
             lambda: sum(datetime.date(2026, 3, 1) <= day(x) < datetime.date(2026, 6, 1) for x in rows())),
            ("sumifs wildcard", f'=COUNTIF({nt},"*o*")', lambda: sum("o" in x[NOTE].lower() for x in rows()) + header),
            ("subtotal", f"=SUBTOTAL(109,{q})", lambda: sum(x[QTY] for x in shown())),
            ("subtotal count", f"=SUBTOTAL(3,{s})", lambda: len(shown()) + header),
            ("subtotal average", f"=IFERROR(SUBTOTAL(1,{p}),0)", lambda: self.mean([x[PRICE] for x in shown()])),
            ("round", f"=ROUND(SUM({a})/3,2)", lambda: excel_round(math.fsum(amt()) / 3, 2)),
            ("rank", f"=RANK.EQ(MAX({q}),{q})", lambda: 1),
            ("first", f"=INDEX({q},{1 + header})", lambda: qty()[0]),
            ("match", f"=IFERROR(MATCH({lit},{s},0),0)", lambda: next((i for i, x in enumerate(rows(), 1 + header) if x[SYM] == code), 0)),
            ("xlookup last", f'=XLOOKUP({lit},{s},{q},0,0,-1)', lambda: next((x[QTY] for x in reversed(rows()) if x[SYM] == code), 0)),
            ("month", f"=TEXT(MIN({dt}),\"yyyy-mm\")", lambda: min(day(x) for x in rows()).strftime("%Y-%m")),
            ("eomonth", f"=EOMONTH(MAX({dt}),0)", lambda: self.eomonth(max(day(x) for x in rows()))),
            ("workdays", f"=NETWORKDAYS(MIN({dt}),MAX({dt}))", lambda: self.workdays(min(day(x) for x in rows()), max(day(x) for x in rows()))),
            ("text", f'="Total "&TEXT(SUM({q}),"#,##0")&" / "&COUNT({q})', lambda: f"Total {sum(qty()):,} / {len(rows())}"),
        ]
        if self.refs != "column":   # arrays: over the filled rows, as people write them
            out += [
                ("sumproduct", f"=SUMPRODUCT({q},{p})", lambda: math.fsum(amt())),
                ("sumproduct if", f'=SUMPRODUCT(({d}="Sell")*{q}*{p})', lambda: math.fsum(x[QTY] * x[PRICE] for x in rows() if x[SIDE] == "Sell")),
                ("unique", f'=TEXTJOIN("|",TRUE,SORT(UNIQUE(FILTER({s},{s}<>""))))', lambda: "|".join(str(c) for c in sorted({x[SYM] for x in rows()}))),
                ("filter", f'=SUM(FILTER({q},({d}="Buy")*({q}>100),0))', lambda: sum(x[QTY] for x in rows() if x[SIDE] == "Buy" and x[QTY] > 100)),
            ]
        if getattr(self, "named", False):
            out.append(("name", "=SUM(Qtys)", lambda: sum(qty())))
        return out

    @staticmethod
    def mean(v):
        return statistics.fmean(v) if v else 0

    @staticmethod
    def percentile(v, k):
        v = sorted(v)
        x = (len(v) - 1) * k
        i = int(x)
        return v[i] + (v[min(i + 1, len(v) - 1)] - v[i]) * (x - i)

    @staticmethod
    def eomonth(d):
        n = datetime.date(d.year + d.month // 12, d.month % 12 + 1, 1)
        return (n - datetime.timedelta(1) - EPOCH).days

    @staticmethod
    def workdays(a, b):
        full, rest = divmod((b - a).days + 1, 7)
        return full * 5 + sum((a + datetime.timedelta(i)).weekday() < 5 for i in range(rest))

    def is_shown(self, row) -> bool:
        return self.filter is None or self.filter[1](row)

    # ---- the check: every cell of every sheet ----
    def expected(self) -> dict[str, list[list]]:
        st = self.st
        names = {s[0]: s[1] for s in st.symbols}
        idx = [(FIELDS.get(c), c) for c in st.cols]
        out = {st.sheet: [list(st.cols)] + [[(row[i] if row[i] != "" else None) if i is not None else self.calc_value(c, row, names)
                                              for i, c in idx] for row in st.rows]}
        out["Symbols"] = [["Code", "Name", "Last", "Prev", "Change"]] + [[*s, s[2] / s[3] - 1] for s in st.symbols]
        by: dict = {s[0]: [] for s in st.symbols}
        for row in st.rows:
            by[row[SYM]].append(row)
        lines = []
        for code, _name, last, _prev in st.symbols:
            rs = by[code]
            buy, sell = sum(x[QTY] for x in rs if x[SIDE] == "Buy"), sum(x[QTY] for x in rs if x[SIDE] == "Sell")
            # added one by one from the top, as SUMIFS does (sum() makes up for what is rounded off): two sums of 2E10 that
            # leave 27,011 differ from the exact answer in its 4th decimal
            total = {"Buy": 0.0, "Sell": 0.0}
            for x in rs:
                total[x[SIDE]] += x[QTY] * x[PRICE]
            cash = total["Sell"] - total["Buy"]
            lines.append([code, buy, sell, buy - sell, len(rs), self.mean([x[PRICE] for x in rs]), max([x[PRICE] for x in rs] or [0]), cash,
                          cash + (buy - sell) * last])
        out["Summary"] = [["Symbol", "Bought", "Sold", "Net", "Trades", "Avg price", "Highest", "Cash", "P&L"]] + lines + [
            ["Total"] + [math.fsum(x[i] for x in lines) for i in range(1, 9)]]
        out["Checks"] = [[label, f()] for label, _, f in self.checks]
        out.update(st.extra)
        return out

    @staticmethod
    def same(want, got) -> bool:
        if want is None or want == "":
            return got is None or got == ""
        if isinstance(want, (int, float)) and not isinstance(want, bool):
            if isinstance(got, bool) or not isinstance(got, (int, float)):
                return False
            return want == got or abs(want - got) <= 1e-9 * max(1.0, abs(want), abs(got)) or abs(want - got) < 1e-6 and abs(want) > 1e4
        return want == got

    def verify(self, what="after the task"):
        from yc import excel as X

        want = self.expected()
        names = [w.Name for w in X.Worksheets]
        if sorted(names) != sorted(want):
            raise Failed(f"{what}: the sheets are {names}, expected {list(want)}")
        for name, rows in want.items():
            ws = X.Worksheets(name)
            w = max(len(x) for x in rows)
            got = ws.Range(f"A1:{letter(w + 1)}{len(rows) + 3}").Value2   # and that nothing lies beside or under them
            bad = []
            for i in range(len(rows) + 3):
                line = got[i]
                wl = rows[i] if i < len(rows) else []
                for j in range(w + 1):
                    x = wl[j] if j < len(wl) else None
                    if not self.same(x, line[j]):
                        f = ws.Range(f"{letter(j + 1)}{i + 1}").Formula
                        bad.append(f"{name}!{letter(j + 1)}{i + 1} is {line[j]!r}, expected {x!r}" + (f"   {f}" if str(f).startswith("=") else ""))
                        if len(bad) >= 8:
                            break
                if len(bad) >= 8:
                    break
            if bad:
                raise Failed(what + ":\n      " + "\n      ".join(bad))

    # ---- tasks ----
    def typed(self, field: int, v) -> str:
        """How a person types a value."""
        if field == DATE:
            d = EPOCH + datetime.timedelta(v)
            return self.r.choice([f"{d.year}/{d.month}/{d.day}", f"{d.month}/{d.day}/{d.year}", d.isoformat()])
        if field in (QTY, PRICE) and v >= 1000 and self.r.random() < 0.3:
            return f"{v:,}"
        return str(v)

    def task_type_trade(self):
        """A new trade under the list, Tab from cell to cell, then the calculated columns."""
        st, n = self.st, self.last + 1
        row = self.new_row()
        keys = [f"g:A{n}"]
        for c in st.cols:
            if c in FIELDS and row[FIELDS[c]] != "":
                keys.append("t:" + self.typed(FIELDS[c], row[FIELDS[c]]))
            keys.append("k:Tab")
        keys[-1] = "k:Enter"
        if not self.table:   # a table fills its calculated columns itself; under a list people press Ctrl+D
            for c in st.cols:
                if c not in FIELDS:
                    keys += [f"g:{self.col(c)}{n - 1}:{self.col(c)}{n}", "k:c-D"]
        self.inp("|w:1|".join(keys) + "|w:2")
        st.rows.append(row)
        return f"typed a trade in row {n}: {row}"

    def task_edit(self):
        """A value typed over another."""
        st = self.st
        i = self.r.randrange(len(st.rows))
        f = self.r.choice([QTY, QTY, PRICE, PRICE, SIDE, SYM, DATE, NOTE])
        row = list(st.rows[i])
        new = self.new_row()
        row[f] = new[f] or "note"
        name = next(k for k, v in FIELDS.items() if v == f)
        cell = f"{self.col(name)}{i + 2}"
        key = self.r.choice(["Enter", "Tab"])
        if self.table and i == len(st.rows) - 1 and name == st.cols[-1]:
            key = "Enter"   # Tab in a table's last cell adds a row to it
        self.inp(f"g:{cell}|w:1|t:{self.typed(f, row[f])}|k:{key}|w:2")
        st.rows[i] = tuple(row)
        return f"typed {row[f]!r} in {cell}"

    def task_price(self):
        """A price changed in the price list."""
        i = self.r.randrange(len(self.st.symbols))
        s = self.st.symbols[i]
        v = round(self.r.uniform(20, 900), 2)
        from yc import excel as X

        X.Worksheets("Symbols").Activate()
        self.inp(f"g:C{i + 2}|w:1|t:{v}|k:Enter|w:2")
        self.st.symbols[i] = (s[0], s[1], v, s[3])
        self.ws().Activate()
        return f"typed {v} for {s[0]}'s price"

    def task_delete_cells(self):
        """Notes cleared with Delete."""
        a = self.r.randrange(len(self.st.rows))
        b = min(len(self.st.rows) - 1, a + self.r.randint(0, 5))
        c = self.col("Note")
        self.inp(f"g:{c}{a + 2}:{c}{b + 2}|w:1|k:Delete|w:2")
        for i in range(a, b + 1):
            self.st.rows[i] = self.st.rows[i][:NOTE] + ("",)
        return f"cleared the notes of rows {a + 2} to {b + 2}"

    def task_sort(self):
        """Sort A to Z or Z to A from a cell of a column."""
        name, desc = self.r.choice(["Date", "Symbol", "Qty", "Price", "Amount"]), self.r.random() < 0.5
        cell = f"{self.col(name)}{self.r.randint(2, self.last)}"
        self.inp(f"g:{cell}|w:1|x:{'SortDescending' if desc else 'SortAscending'}|w:4")
        # (amounts that differ in the last bit only show the same 15 digits: one value to a sort)
        key = (lambda x: float(f"{x[QTY] * x[PRICE]:.15g}")) if name == "Amount" else (lambda x, f=FIELDS[name]: x[f])
        self.st.rows.sort(key=key, reverse=desc)   # stable both ways, as Excel's
        return f"sorted by {name} {'Z to A' if desc else 'A to Z'} from {cell}"

    def task_sort_two(self):
        """The Sort dialog's two keys, through Range.Sort."""
        from yc import excel as X

        ws = self.ws()
        ws.Range(f"A1:{letter(len(self.st.cols))}{self.last}").Sort(
            Key1=ws.Range(self.col("Symbol") + "1"), Order1=X.xlAscending, Key2=ws.Range(self.col("Qty") + "1"), Order2=X.xlDescending, Header=X.xlYes)
        self.st.rows.sort(key=lambda x: x[QTY], reverse=True)
        self.st.rows.sort(key=lambda x: x[SYM])
        self.undo.clear()
        return "sorted by Symbol, then Qty from the largest"

    def task_insert_row(self):
        """A row inserted inside the list and a trade typed into it."""
        n = self.r.randint(3, self.last)
        row = self.new_row()
        keys = [f"g:{n}:{n}|w:1|x:InsertRows|w:3"]
        for c in self.st.cols:
            if c in FIELDS:
                if row[FIELDS[c]] != "":
                    keys.append(f"g:{self.col(c)}{n}|w:1|t:{self.typed(FIELDS[c], row[FIELDS[c]])}|k:Enter")
        for c in self.st.cols:
            if c not in FIELDS and not self.table:
                keys.append(f"g:{self.col(c)}{n - 1}:{self.col(c)}{n}|w:1|k:c-D")
        self.inp("|w:1|".join(keys) + "|w:2")
        self.st.rows.insert(n - 2, row)
        return f"inserted row {n} and typed {row}"

    def task_delete_rows(self):
        """Rows deleted with Ctrl+-."""
        k = self.r.randint(1, 3)
        if len(self.st.rows) < 20:
            return None
        n = self.r.randint(3, self.last - k)
        self.inp(f"g:{n}:{n + k - 1}|w:1|k:c-Minus|w:3")
        del self.st.rows[n - 2:n - 2 + k]
        return f"deleted rows {n} to {n + k - 1}"

    def task_fee_column(self):
        """A calculated column added at the right: a header, a formula, filled down; or taken away."""
        st = self.st
        if "Fee" in st.cols:
            c = self.col("Fee")
            self.inp(f"g:{c}:{c}|w:1|k:c-Minus|w:3")
            st.cols.remove("Fee")
            return "deleted the Fee column"
        c = letter(len(st.cols) + 1)
        f = f"=ROUND({self.col('Amount')}2*0.001425,2)"
        fill = "" if self.table else f"|g:{c}2:{c}{self.last}|w:1|k:c-D|w:2"
        self.inp(f"g:{c}1|w:1|t:Fee|k:Enter|w:2|g:{c}2|w:1|t:{f}|k:Enter|w:3{fill}")
        st.cols.append("Fee")
        return f"added the Fee column in {c}"

    def task_insert_column(self):
        """A column inserted inside the list, for a moment: every formula follows, then it goes again."""
        i = self.r.randint(2, len(self.st.cols))
        c = letter(i)
        self.inp(f"g:{c}:{c}|w:1|x:InsertColumns|w:3")
        from yc import excel as X

        got = X.Worksheets("Summary").Range(f"A2:I{len(self.st.symbols) + 2}").Value2
        want = self.expected()["Summary"][1:]
        for a, b in zip(want, got):
            if not all(self.same(x, y) for x, y in zip(a, b)):
                raise Failed(f"after a column inserted at {c} the summary reads {list(b)}, expected {a}")
        self.inp(f"g:{c}:{c}|w:1|x:DeleteColumns|w:3")
        self.undo.clear()
        return f"inserted a column at {c} and deleted it"

    def task_move_column(self):
        """Note cut and inserted before another column (Insert Cut Cells)."""
        st = self.st
        if self.table:
            return None
        i = st.cols.index("Note") + 1
        to = self.r.randint(1, len(st.cols) - 1)
        if to in (i, i + 1):
            return None
        self.inp(f"g:{letter(i)}:{letter(i)}|w:1|k:c-X|w:2|g:{letter(to)}:{letter(to)}|w:1|k:c-s-Equal|w:3|k:Escape")
        st.cols.remove("Note")
        st.cols.insert(to - 1 if to < i else to - 2, "Note")
        return f"moved the Note column from {letter(i)} before {letter(to)}"

    def task_replace(self):
        """Replace All in the Side or Note column."""
        from yc import excel as X

        name, a, b = self.r.choice([("Note", "hedge", "cover"), ("Note", "client", "Client A"), ("Side", "Buy", "Sell"), ("Note", "停損", "停利")])
        f = FIELDS[name]
        c = self.col(name)
        self.ws().Range(f"{c}2:{c}{self.last}").Replace(What=a, Replacement=b, LookAt=X.xlPart, MatchCase=False)
        self.st.rows = [r[:f] + (re.sub(re.escape(a), b, r[f], flags=re.I),) + r[f + 1:] for r in self.st.rows]
        self.undo.clear()
        return f"replaced {a!r} with {b!r} in {name}"

    # ---- the filter, and what is done to the rows shown ----
    def set_filter(self):
        r = self.r
        kind = r.choice(["symbol", "side", "qty", "list"])
        from yc import excel as X

        ws = self.ws()
        rng = ws.Range(f"A1:{letter(len(self.st.cols))}{self.last}")
        if not self.table and ws.AutoFilterMode and ws.AutoFilter.Range.Column > 1:
            ws.AutoFilterMode = False   # a column moved before the list isn't in its filter, in Excel too
        at = lambda n: self.st.cols.index(n) + 1  # noqa: E731
        if kind == "symbol":
            code = r.choice(self.st.rows)[SYM]
            rng.AutoFilter(at("Symbol"), str(code))
            self.filter = (f"Symbol = {code}", lambda x: x[SYM] == code)
        elif kind == "side":
            rng.AutoFilter(at("Side"), "Sell")
            self.filter = ("Side = Sell", lambda x: x[SIDE] == "Sell")
        elif kind == "qty":
            v = r.choice([100, 1000, 5000])
            rng.AutoFilter(at("Qty"), f">={v}")
            self.filter = (f"Qty >= {v}", lambda x: x[QTY] >= v)
        else:
            codes = {c[0] for c in r.sample(self.codes, 3)}
            rng.AutoFilter(at("Symbol"), [str(c) for c in codes], X.xlFilterValues)
            self.filter = (f"Symbol in {sorted(codes)}", lambda x: x[SYM] in codes)
        self.undo.clear()

    def clear_filter(self):
        self.inp(f"g:A2|w:1|x:ClearFilter|w:3")
        self.filter = None
        if self.r.random() < 0.5 and not self.table:
            self.ws().AutoFilterMode = False
        self.undo.clear()

    def task_filter(self):
        """Filter, check what is shown, do something to it, and clear the filter."""
        from yc import excel as X

        if self.st.cols[-1] == "Note" and not self.st.rows:
            return None
        self.set_filter()
        what = f"filtered {self.filter[0]}"
        self.verify(what)
        ws, st, r = self.ws(), self.st, self.r
        shown = [i for i, x in enumerate(st.rows) if self.is_shown(x)]
        if shown and not self.big:
            got = [ws.Rows(i + 2).Hidden for i in range(len(st.rows))]
            want = [not self.is_shown(x) for x in st.rows]
            if got != want:
                i = next(k for k in range(len(want)) if got[k] != want[k])
                raise Failed(f"{what}: row {i + 2} {'is hidden' if got[i] else 'shows'}: {st.rows[i]}")
        do = r.choice(["look", "copy", "copy", "delete", "type", "sum", "sort"])
        width = letter(len(st.cols))
        if not shown:
            do = "look"
        if do == "delete" and len(shown) > len(st.rows) - 15:
            do = "copy"
        if do == "copy":   # the rows shown, to a new sheet
            self.inp(f"g:A1:{width}{self.last}|w:1|k:c-C|w:2")
            out = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
            out.Name = "Picked"
            self.inp("g:A1|w:1|x:PasteValues|w:3|k:Escape")
            full = self.expected()[st.sheet]
            want = [full[0]] + [full[i + 1] for i in shown]
            got = out.Range(f"A1:{width}{len(want) + 2}").Value2
            for i, line in enumerate(want):
                if not all(self.same(a, b) for a, b in zip(line, got[i])):
                    raise Failed(f"{what}, copied: row {i + 1} is {list(got[i])}, expected {line}")
            if any(v is not None for v in got[len(want)]):
                raise Failed(f"{what}, copied: more rows than were shown: {list(got[len(want)])}")
            out.Delete()
            ws.Activate()
            what += f", copied the {len(shown)} rows shown"
        elif do == "delete":   # the rows shown, and only those
            self.inp(f"g:{shown[0] + 2}:{shown[-1] + 2}|w:1|k:c-Minus|w:4")
            if ui_dialog(self):
                self.inp("k:Enter|w:4")
            keep = self.filter[1]
            st.rows = [x for x in st.rows if not keep(x)]
            what += f", deleted the {len(shown)} rows shown"
        elif do == "type":   # a note typed into all the rows shown with Ctrl+Enter
            c = self.col("Note")
            some = "k:a-Semicolon|w:2|" if len(shown) > 1 else ""   # (over one cell it selects the sheet's)
            self.inp(f"g:{c}{shown[0] + 2}:{c}{shown[-1] + 2}|w:1|{some}t:checked|k:c-Enter|w:3")
            for i in shown:
                st.rows[i] = st.rows[i][:NOTE] + ("checked",)
            what += ", typed a note in the rows shown"
        elif do == "sort":   # by a column, the rows shown among themselves
            self.inp(f"g:{self.col('Price')}{shown[0] + 2}|w:1|x:SortAscending|w:4")
            sub = sorted((st.rows[i] for i in shown), key=lambda x: x[PRICE])
            for i, x in zip(shown, sub):
                st.rows[i] = x
            what += ", sorted the rows shown by Price"
        elif do == "sum" and not self.table:   # AutoSum under the list adds the rows shown
            c = self.col("Qty")
            self.inp(f"g:{c}{self.last + 1}|w:1|k:a-Equal|w:2|k:Enter|w:2")
            got, f = ws.Range(f"{c}{self.last + 1}").Value2, ws.Range(f"{c}{self.last + 1}").Formula
            want = sum(st.rows[i][QTY] for i in shown)
            if got != want:
                raise Failed(f"{what}, AutoSum under Qty: {f} is {got}, the rows shown add up to {want}")
            ws.Range(f"{c}{self.last + 1}").ClearContents()
            what += ", AutoSum"
        self.verify(what)
        self.clear_filter()
        return what + ", cleared the filter"

    def task_undo(self):
        """Ctrl+Z over the last tasks, then Ctrl+Y or not."""
        from yc import ui

        # the list keeps the newest steps that fit its budget: on a long list, a few of those that move every row
        depth = ui.state()["undo"]["depth"]
        while self.undo and sum(u[0] for u in self.undo) > depth:
            del self.undo[0]
        if not self.undo:
            return None
        k = self.r.randint(1, min(3, len(self.undo)))
        steps = sum(u[0] for u in self.undo[-k:])
        self.inp("|".join(["k:c-Z|w:2"] * steps))
        after = self.st
        self.st = self.undo[-k][1].copy()
        self.verify(f"Ctrl+Z over {k} tasks ({steps} steps)")
        if self.r.random() < 0.6:
            self.inp("|".join(["k:c-Y|w:2"] * steps))
            self.st = after
            self.ws().Activate()   # Undo and Redo go to the sheet of what they change
            return f"Ctrl+Z x{steps}, then Ctrl+Y"
        del self.undo[-k:]
        self.ws().Activate()
        return f"Ctrl+Z x{steps} ({k} tasks)"

    def task_autosum(self):
        """Alt+= under a column, looked at, then cleared; the status bar's functions through it."""
        if self.table:
            return None
        name = self.r.choice(["Qty", "Amount"])
        c = self.col(name)
        self.inp(f"g:{c}{self.last + 1}|w:1|k:a-Equal|w:2|k:Enter|w:2")
        cell = self.ws().Range(f"{c}{self.last + 1}")
        want = math.fsum(x[QTY] if name == "Qty" else x[QTY] * x[PRICE] for x in self.st.rows)
        if not self.same(want, cell.Value2):
            raise Failed(f"AutoSum under {name}: {cell.Formula} is {cell.Value2}, expected {want}")
        self.inp(f"g:{c}{self.last + 1}|w:1|k:Delete|w:2")
        self.undo.clear()
        return f"AutoSum under {name}, then deleted it"

    def task_total_row(self):
        """The table's total row on, read with a filter's values, and off."""
        if not self.table:
            return None
        from yc import excel as X

        lo = self.ws().ListObjects(1)
        lo.ShowTotals = True
        lo.ListColumns("Qty").TotalsCalculation = X.xlTotalsCalculationSum
        got = lo.ListColumns("Qty").Total.Value2
        if got != sum(x[QTY] for x in self.st.rows):
            raise Failed(f"the total row's Qty is {got}, expected {sum(x[QTY] for x in self.st.rows)}")
        lo.ShowTotals = False
        self.undo.clear()
        return "the total row on and off"

    def task_copy_sheet(self):
        """The rows copied as values to a new sheet, sorted there, then the sheet deleted."""
        from yc import excel as X

        width = letter(len(self.st.cols))
        self.inp(f"g:A1:{width}{self.last}|w:1|k:c-C|w:2")
        out = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
        self.inp("g:B2|w:1|k:c-V|w:3|k:Escape")
        want = self.expected()[self.st.sheet]
        got = out.Range("B2").Resize(len(want), len(want[0])).Value2
        for i, line in enumerate(want):
            if not all(self.same(a, b) for a, b in zip(line, got[i])):
                raise Failed(f"the list pasted at B2 of a new sheet: row {i + 2} is {list(got[i])}, expected {line}")
        out.Delete()
        self.ws().Activate()
        self.undo.clear()
        return "copied the list to a new sheet"

    def task_copy_to_workbook(self):
        """The list copied to another workbook, which is another YCGrid: what its cells hold, and their formats."""
        import yc
        from yc import excel as X

        if self.big:
            return None
        ws, width = self.ws(), letter(len(self.st.cols))
        want = self.expected()[self.st.sheet]
        formats = [ws.Range(f"{letter(j + 1)}2").NumberFormat for j in range(len(self.st.cols))] if self.st.rows else []
        wb = X.Workbooks.Add()
        try:
            there = wb.Worksheets(1)
            ws.Range(f"A1:{width}{self.last}").Copy(there.Range("B2"))
            got = there.Range("B2").Resize(len(want) + 1, len(want[0])).Value2
            for i, line in enumerate(want):
                if not all(self.same(a, b) for a, b in zip(line, got[i])):
                    raise Failed(f"the list copied to another workbook: row {i + 2} is {list(got[i])}, expected {line}")
            if any(v is not None for v in got[len(want)]):
                raise Failed(f"the list copied to another workbook: more rows than the list has: {list(got[len(want)])}")
            there_formats = [there.Range(f"{letter(j + 2)}3").NumberFormat for j in range(len(formats))]
            if there_formats != formats:
                raise Failed(f"the list copied to another workbook: the number formats are {there_formats}, the list's {formats}")
        finally:
            wb.Close(False)
            self.conn = yc.connect(target=self.p.pid)
        return "copied the list to another workbook"

    def task_pivot(self):
        """A PivotTable of Qty by Symbol and Side, its values and totals, refreshed after a change."""
        from yc import excel as X

        src = "Trades" if self.table else f"{self.st.sheet}!A1:{letter(len(self.st.cols))}{self.last}"
        out = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
        pt = X.ActiveWorkbook.PivotCaches.Create(X.xlDatabase, src).CreatePivotTable(out.Range("A3"), "P1")
        pt.PivotFields("Symbol").Orientation = X.xlRowField
        pt.PivotFields("Side").Orientation = X.xlColumnField
        pt.AddDataField(pt.PivotFields("Qty"), "Sum of Qty", X.xlSum)

        def check(when):
            sums: dict = {}
            for x in self.st.rows:
                sums[(x[SYM], x[SIDE])] = sums.get((x[SYM], x[SIDE]), 0) + x[QTY]
            for (sym, side), v in sums.items():
                got = pt.GetPivotData("Qty", "Symbol", sym, "Side", side)
                if got != v:
                    raise Failed(f"the PivotTable {when}: {sym} {side} is {got}, expected {v}")
            total = pt.GetPivotData("Qty")
            if total != sum(sums.values()):
                raise Failed(f"the PivotTable {when}: the grand total is {total}, expected {sum(sums.values())}")

        check("made")
        i = self.r.randrange(len(self.st.rows))
        row = self.st.rows[i]
        self.ws().Range(f"{self.col('Qty')}{i + 2}").Value = row[QTY] + 7
        self.st.rows[i] = row[:QTY] + (row[QTY] + 7,) + row[QTY + 1:]
        pt.RefreshTable()
        check("refreshed")
        out.Delete()
        self.ws().Activate()
        self.undo.clear()
        return "a PivotTable of Qty by Symbol and Side"

    def task_chart(self):
        """A chart of the summary: its values follow the cells."""
        from yc import excel as X

        su = X.Worksheets("Summary")
        n = len(self.st.symbols) + 1
        ch = su.Shapes.AddChart2(-1, self.r.choice([X.xlColumnClustered, X.xlLine, X.xlPie, X.xlBarClustered]), 600, 20, 400, 250)
        # codes that are numbers would be a series of their own, in Excel too
        ch.Chart.SetSourceData(su.Range(f"{'B' if self.codes is TW else 'A'}1:B{n}"))
        got = [float(v or 0) for v in ch.Chart.SeriesCollection(1).Values]
        want = [float(x[1]) for x in self.expected()["Summary"][1:-1]]
        ch.Delete()
        self.undo.clear()
        if got != want:
            raise Failed(f"the chart's values are {got}, expected {want}")
        return "a chart of the summary"

    def task_rename(self):
        """The list's sheet renamed: formulas follow."""
        new = self.r.choice(["Trades", "Trades 2026", "交易", "Trades (old)"])
        if new == self.st.sheet:
            return None
        self.ws().Name = new
        old, self.st.sheet = self.st.sheet, new
        self.undo.clear()
        return f"renamed the sheet {old} to {new}"

    def task_format(self):
        """Bold, a fill, a number format, a column width; the text a cell shows."""
        c, i = self.col("Price"), self.r.randrange(len(self.st.rows))
        self.inp(f"g:{c}{i + 2}|w:1|k:c-B|w:1|k:c-s-1|w:2")
        cell = self.ws().Range(f"{c}{i + 2}")
        want = f"{excel_round(self.st.rows[i][PRICE], 2):,.2f}"
        if cell.Text.strip() != want:
            raise Failed(f"{c}{i + 2} shows {cell.Text!r} after Ctrl+Shift+1, expected {want!r}")
        return f"formatted {c}{i + 2}"

    def task_remove_duplicates(self):
        """Two trades copied below, then Remove Duplicates over every column."""
        from yc import excel as X

        st = self.st
        width = len(st.cols)
        for i in sorted(self.r.sample(range(len(st.rows)), 2)):
            n = self.last + 1
            self.ws().Range(f"A{i + 2}:{letter(width)}{i + 2}").Copy(self.ws().Range(f"A{n}"))
            st.rows.append(st.rows[i])
        self.verify("two rows copied under the list")
        self.ws().Range(f"A1:{letter(width)}{self.last}").RemoveDuplicates(Columns=list(range(1, width + 1)), Header=X.xlYes)
        seen, keep = set(), []
        for x in st.rows:
            k = tuple(v.lower() if isinstance(v, str) else v for v in x)
            if k not in seen:
                seen.add(k)
                keep.append(x)
        st.rows = keep
        if self.codes is TEXT:   # the rows it empties lose their formats, in Excel too
            self.ws().Columns(self.col("Symbol")).NumberFormat = "@"
        self.undo.clear()
        return "copied two trades and removed the duplicates"

    def task_paste_block(self):
        """A block of new trades written under the list, as a script or a paste brings them."""
        st, k = self.st, self.r.randint(2, 12)
        rows, n = [self.new_row() for _ in range(k)], self.last + 1
        ws = self.ws()
        for c in st.cols:
            if c in FIELDS:
                ws.Range(f"{self.col(c)}{n}:{self.col(c)}{n + k - 1}").Value = [[x[FIELDS[c]] or None] for x in rows]
        for c in st.cols:
            if c not in FIELDS:
                ws.Range(f"{self.col(c)}{n}:{self.col(c)}{n + k - 1}").Formula = self.calc_formula(c, n)
        st.rows += rows
        self.undo.clear()
        return f"wrote {k} trades under the list"

    def task_save(self):
        """Saved, closed and opened again; work goes on in the opened workbook."""
        from yc import excel as X

        self.path = os.path.join(self.dir, f"book{len(self.log)}.ycg")
        X.ActiveWorkbook.SaveAs(self.path)
        self.stop()
        self.start(self.path)
        X.Application.DisplayAlerts = False
        self.ws().Activate()
        self.undo.clear()
        return "saved as .ycg, closed and opened"

    def task_xlsx(self):
        """A copy saved as .xlsx and opened: the same cells."""
        import yc
        from yc import excel as X

        path = os.path.join(self.dir, f"copy{len(self.log)}.xlsx")
        X.ActiveWorkbook.SaveCopyAs(path)
        q = yc.launch(path, hidden=True, exe=self.a.exe, lang=self.lang, timeout=60)
        try:
            yc.connect(target=q.pid)
            X.Application.CalculateFull()
            self.verify("the .xlsx copy opened")
        finally:
            q.terminate()
            q.wait(10)
            self.conn = yc.connect(target=self.p.pid)
        return "saved a copy as .xlsx and opened it"

    def task_csv(self):
        """The list exported as .csv and read back: the texts the cells show."""
        import csv
        from yc import excel as X

        path = os.path.join(self.dir, f"list{len(self.log)}.csv")
        self.ws().Activate()
        X.ActiveWorkbook.SaveCopyAs(path)
        with open(path, encoding="utf-8-sig", newline="") as f:
            got = list(csv.reader(f))
        while got and not any(got[-1]):   # cells with only a format of their own are lines too, as Excel's
            got.pop()
        if len(got) != len(self.st.rows) + 1:
            raise Failed(f"the .csv has {len(got)} lines, expected {len(self.st.rows) + 1}")
        for i, row in enumerate(self.st.rows, 1):
            for name in ("Symbol", "Side", "Note"):
                if got[i][self.st.cols.index(name)] != str(row[FIELDS[name]]):
                    raise Failed(f"line {i + 1} of the .csv is {got[i]}, expected {row}")
        return "exported the list as .csv"

    # ---- on a sheet beside the list, deleted afterwards ----
    def scratch(self):
        from yc import excel as X

        return X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))

    def leave(self, sheet):
        sheet.Delete()
        self.ws().Activate()
        self.undo.clear()

    def holds(self, ws, a1: str, want: list, what: str):
        got = ws.Range(a1).Value2
        got = [list(r) for r in got] if isinstance(got, (list, tuple)) else [[got]]
        for i, line in enumerate(want):
            for j, v in enumerate(line):
                if not self.same(v, got[i][j]):
                    raise Failed(f"{what}: row {i + 1}, column {j + 1} of {a1} is {got[i][j]!r}, expected {v!r}")

    def task_fill_series(self):
        """1, 2 / a date / Q1 / a formula filled down with the fill handle's series."""
        ws, n = self.scratch(), self.r.randint(5, 60)
        self.inp("g:A1|w:1|t:5|k:Enter|t:8|k:Enter|w:2|g:B1|w:1|t:2026/1/30|k:Enter|w:2|g:C1|w:1|t:Q1|k:Enter|w:2|g:D1|w:1|t:=A1*2+ROW()|k:Enter|w:2"
                 "|g:E1|w:1|t:Item 1|k:Enter|w:2")
        ws.Range("A1:A2").AutoFill(ws.Range(f"A1:A{n}"))
        for c in "BCDE":
            ws.Range(f"{c}1").AutoFill(ws.Range(f"{c}1:{c}{n}"))
        d0 = (datetime.date(2026, 1, 30) - EPOCH).days
        self.holds(ws, f"A1:E{n + 1}", [[5 + 3 * i, d0 + i, f"Q{i % 4 + 1}", (5 + 3 * i) * 2 + i + 1, f"Item {i + 1}"] for i in range(n)] + [[None] * 5], "the filled series")
        self.leave(ws)
        return f"filled series down {n} rows"

    def task_paste_special(self):
        """Values, transposed, and multiplied by a cell."""
        from yc import excel as X

        ws = self.scratch()
        a = [[self.r.randint(1, 99) for _ in range(3)] for _ in range(4)]
        ws.Range("A1:C4").Value = a
        ws.Range("D1:D4").Formula = "=SUM(A1:C1)"
        ws.Range("A1:D4").Copy()
        ws.Range("F1").PasteSpecial(Paste=X.xlPasteValues, Transpose=True)
        full = [r + [sum(r)] for r in a]
        self.holds(ws, "F1:I4", [list(c) for c in zip(*full)], "pasted as values, transposed")
        ws.Range("K1").Value = 1000
        ws.Range("K1").Copy()
        ws.Range("A1:C4").PasteSpecial(Paste=X.xlPasteAll, Operation=X.xlPasteSpecialOperationMultiply)
        self.holds(ws, "A1:D4", [[v * 1000 for v in r] for r in full], "multiplied by a cell")
        X.Application.CutCopyMode = False
        self.leave(ws)
        return "Paste Special: values, transpose, multiply"

    def task_move_cells(self):
        """Cells that formulas read cut and pasted elsewhere: the formulas follow; copied: relative references move."""
        ws = self.scratch()
        self.inp("g:A1|w:1|t:5|k:Enter|t:7|k:Enter|w:1|g:B1|w:1|t:=A1*10|k:Enter|t:=SUM($A$1:A2)|k:Enter|w:2|g:B1:B2|w:1|k:c-C|w:1|g:D4|w:1|k:c-V|w:2|k:Escape"
                 "|g:A1:A2|w:1|k:c-X|w:1|g:F9|w:1|k:c-V|w:2")
        got = [ws.Range(c).Formula for c in ("B1", "B2", "D4", "D5", "F9", "F10")]
        if got != ["=F9*10", "=SUM($F$9:F10)", "=C4*10", "=SUM($A$1:C5)", 5, 7] and [str(v) for v in got] != ["=F9*10", "=SUM($F$9:F10)", "=C4*10", "=SUM($A$1:C5)", "5", "7"]:
            raise Failed(f"cells cut from A1:A2 to F9, B1:B2 copied to D4: {got}")
        self.holds(ws, "B1:B2", [[50], [12]], "the formulas of moved cells")
        self.leave(ws)
        return "cut and pasted cells that formulas read"

    def task_copy_whole_sheet(self):
        """The sheet itself copied: its cells the same, then deleted."""
        from yc import excel as X

        if self.big:
            return None
        want = self.expected()[self.st.sheet]
        self.ws().Copy(After=X.Worksheets(X.Worksheets.Count))
        ws = X.Worksheets(X.Worksheets.Count)
        self.holds(ws, f"A1:{letter(len(want[0]))}{len(want)}", want, "the copied sheet")
        self.leave(ws)
        return "copied the sheet"

    def task_subtotal(self):
        """Data > Subtotal over a sorted copy of the list, its totals, and Remove All."""
        from yc import excel as X

        ws = self.scratch()
        rows = sorted(([x[SYM], x[QTY]] for x in self.st.rows[:2000]), key=lambda x: x[0])
        if self.codes is TEXT:
            ws.Columns("A").NumberFormat = "@"
        ws.Range(f"A1:B{len(rows) + 1}").Value = [["Symbol", "Qty"]] + rows
        ws.Range(f"A1:B{len(rows) + 1}").Subtotal(GroupBy=1, Function=X.xlSum, TotalList=[2])
        codes = sorted({r[0] for r in rows})
        n = len(rows) + len(codes) + 2
        got = ws.Range(f"A1:B{n}").Value2
        f = ws.Range(f"B1:B{n}").Formula
        totals = [got[i][1] for i in range(n) if str(f[i][0]).startswith("=SUBTOTAL")]
        want = [sum(q for c, q in rows if c == code) for code in codes] + [sum(q for _, q in rows)]
        if totals != want:
            raise Failed(f"Subtotal's totals are {totals}, expected {want}")
        ws.Range(f"A1:B{n}").RemoveSubtotal()
        self.holds(ws, f"A1:B{len(rows) + 2}", [["Symbol", "Qty"]] + rows + [[None, None]], "Subtotal removed")
        self.leave(ws)
        return "Subtotal by symbol, and removed"

    def task_text_to_columns(self):
        """Lines pasted from elsewhere split at their commas."""
        from yc import excel as X

        ws = self.scratch()
        rows = [[self.r.choice(US)[0], self.r.randint(1, 9000), self.r.choice(["Buy", "Sell"]), round(self.r.uniform(1, 900), 2)] for _ in range(12)]
        ws.Range("A1:A12").Value = [[",".join(str(v) for v in r)] for r in rows]
        ws.Range("A1:A12").TextToColumns(Destination=ws.Range("A1"), DataType=X.xlDelimited, Comma=True)
        self.holds(ws, "A1:E12", [r + [None] for r in rows], "Text to Columns")
        self.leave(ws)
        return "Text to Columns"

    def task_validation(self):
        """A list of allowed entries: one typed stays, another is refused."""
        from yc import excel as X, ui

        ws = self.scratch()
        ws.Range("A1:A5").Validation.Add(X.xlValidateList, X.xlValidAlertStop, X.xlBetween, "Buy,Sell")
        # a hidden window answers the message with Cancel and lists it in Error Log
        self.inp("g:A1|w:1|t:Buy|k:Enter|w:2|t:Hold|k:Enter|w:4")
        said = ui.errors(errors_only=True)
        ui.clear_errors()
        if len(said) != 1:
            raise Failed(f"Hold typed where only Buy and Sell are allowed: the messages were {[e.get('text') for e in said]}")
        self.holds(ws, "A1:A2", [["Buy"], [None]], "a refused entry")
        self.leave(ws)
        return "typed into cells with a list validation"

    def task_cond_format(self):
        """Quantities over a limit colored: the color follows the values."""
        from yc import excel as X

        ws = self.scratch()
        v = [self.r.randint(1, 100) for _ in range(20)]
        ws.Range("A1:A20").Value = [[x] for x in v]
        ws.Range("A1:A20").FormatConditions.Add(X.xlCellValue, X.xlGreater, "=50").Interior.Color = 255
        i = self.r.randrange(20)
        v[i] = 101 - v[i]
        self.inp(f"g:A{i + 1}|w:1|t:{v[i]}|k:Enter|w:2")
        got = [ws.Range(f"A{k + 1}").DisplayFormat.Interior.Color == 255 for k in range(20)]
        if got != [x > 50 for x in v]:
            raise Failed(f"the rule > 50 over {v} colors {got}")
        self.leave(ws)
        return "a conditional format"

    def task_formulas(self):
        """Formulas typed into cells of their own, wanting the list's answers."""
        ws = self.scratch()
        code, side, rows = self.r.choice(self.codes)[0], self.r.choice(["Buy", "Sell"]), self.st.rows
        q, s, d, p = (self.rng(c) for c in ("Qty", "Symbol", "Side", "Price"))
        if " " in self.st.sheet or "(" in self.st.sheet:
            q, s, d, p = (x.replace(self.st.sheet, f"'{self.st.sheet}'") for x in (q, s, d, p))
        lit = f'"{code}"' if isinstance(code, str) else str(code)
        bought = [x for x in rows if x[SYM] == code and x[SIDE] == side]
        todo = [(f'=SUMIFS({q},{s},{lit},{d},"{side}")', sum(x[QTY] for x in bought)),
                (f'=IF(COUNTIFS({s},{lit})>5,"many","few")', "many" if sum(x[SYM] == code for x in rows) > 5 else "few"),
                (f"=ROUND(AVERAGE({p}),1)&\" avg\"", None),
                (f"=SUM({q})/COUNT({q})", sum(x[QTY] for x in rows) / len(rows)),
                ("=IFERROR(1/0,\"n/a\")", "n/a"), ("=TEXT(DATE(2026,2,28)+1,\"yyyy/mm/dd\")", "2026/03/01"),
                ("=EDATE(DATE(2026,1,31),1)", (datetime.date(2026, 2, 28) - EPOCH).days), ("=2^10-MOD(17,5)", 1022),
                ('=LEFT("TSM US",3)&LEN("abc")', "TSM3"), ("=LET(x,3,x*x)", 9), ("=SUM({1,2;3,4})", 10), ("=0.1+0.2=0.3", True)]
        if self.refs != "column":   # how many symbols, the way people counted them before UNIQUE
            todo.insert(1, (f'=ROUND(SUMPRODUCT(({s}<>"")/COUNTIF({s},{s}&"")),6)', len({x[SYM] for x in rows})))
        if self.big:
            todo = todo[:3]
        self.inp("g:B2|w:1|" + "|".join(f"t:{f}|k:Enter|w:1" for f, _ in todo) + "|w:3")
        for i, (f, want) in enumerate(todo, 2):
            got = ws.Range(f"B{i}").Value2
            if want is not None and not self.same(want, got) and got is not want:
                raise Failed(f"typed {f} in B{i}: {got!r} ({ws.Range(f'B{i}').Formula}), expected {want!r}")
        self.leave(ws)
        return "typed formulas"

    def task_live_prices(self):
        """Prices coming in from Python many times a second while the list is sorted and edited."""
        import threading
        from yc import excel as X

        k = len(self.st.symbols)
        updates = [[round(self.r.uniform(20, 900), 2) for _ in range(k)] for _ in range(20 if self.big else 60)]
        sheet = X.Worksheets("Symbols")
        failed = []

        def feed():
            try:
                for u in updates:
                    sheet.Range(f"C2:C{k + 1}").Value = [[v] for v in u]
                    time.sleep(0.01)
            except Exception as e:  # noqa: BLE001
                failed.append(e)

        t = threading.Thread(target=feed)
        t.start()
        said = [getattr(self, "task_" + n)() for n in self.r.sample(["sort", "edit", "type_trade"], 2)]
        t.join(120)
        if failed or t.is_alive():
            raise Failed(f"the price feed failed: {failed}")
        self.st.symbols = [(c, n, v, prev) for (c, n, _, prev), v in zip(self.st.symbols, updates[-1])]
        self.undo.clear()
        return "live prices while: " + "; ".join(said)

    def task_quote_board(self):
        """A quote board a feed writes (cells bound to topics, =QUOTE cells, a table updated by key), sorted and taken
        back while prices come in: each row shows its own symbol's last price."""
        from yc import data, excel as X

        n = 40 if self.big else 12
        tag = len(self.log)
        syms = [f"Q{tag}_{i:02d}" for i in range(n)]
        ws = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
        topics = X.Application.Topics
        ids = topics.Register([s + ".px" for s in syms])
        px = {s: round(self.r.uniform(20, 900), 2) for s in syms}
        bid = dict(px)
        ws.Range("A1:C1").Value = [["Symbol", "Bound", "Quote"]]
        ws.Range(f"A2:A{n + 1}").Value = [[s] for s in syms]
        ws.Range(f"B2:B{n + 1}").BindTopics(ids)
        ws.Range(f"C2:C{n + 1}").Formula = '=QUOTE(A2&".px")'
        table = data.bind(ws, {"Symbol": syms, "Bid": [bid[s] for s in syms]}, key="Symbol", name=f"Live{tag}", at="F1", record=False)

        def push():
            some = self.r.sample(range(n), self.r.randint(1, n))
            for i in some:
                px[syms[i]] = round(px[syms[i]] + self.r.choice([-0.5, 0.5, 1.0]), 2)
            topics.Push([ids[i] for i in some], [px[syms[i]] for i in some])
            some = self.r.sample(syms, self.r.randint(1, n))
            for s in some:
                bid[s] = round(bid[s] + self.r.choice([-0.5, 0.5]), 2)
            table.update({"Symbol": some, "Bid": [bid[s] for s in some]}, wait=True)   # (only what changed, as a feed sends it)

        def check(what):
            for sym, bound, quote in ws.Range(f"A2:C{n + 1}").Value2:
                if bound != px.get(sym) or quote != px.get(sym):
                    raise Failed(f"the quote board, {what}: {sym} shows {bound!r} (bound) and {quote!r} (=QUOTE), the last price pushed is {px.get(sym)!r}")
            for sym, b in ws.Range(f"F2:G{n + 1}").Value2:
                if b != bid.get(sym):
                    raise Failed(f"the quote board, {what}: the live table shows {b!r} beside {sym}, the feed's last is {bid.get(sym)!r}")

        topics.Push(ids, [px[s] for s in syms])   # every symbol has a price before the board is looked at
        push()
        check("bound")
        for _ in range(3):
            col, down = self.r.choice("ABFG"), self.r.random() < 0.5
            self.inp(f"g:{col}{self.r.randint(2, n + 1)}|w:1|x:{'SortDescending' if down else 'SortAscending'}|w:4")
            push()
            check(f"sorted by {col}")
            if self.r.random() < 0.7:
                self.inp("k:c-Z|w:3")
                check(f"Ctrl+Z of the sort by {col}")   # before the next push: the latest prices, each beside its own symbol
                push()
                check("a push after Ctrl+Z")
                if self.r.random() < 0.5:
                    self.inp("k:c-Y|w:3")
                    check("Ctrl+Y")
                    push()
                    check("a push after Ctrl+Y")
        table.unbind(delete=True)
        self.leave(ws)
        return "a quote board sorted and taken back while prices came in"

    def task_hide_columns(self):
        """Columns hidden and shown, rows grouped and collapsed: the values stay."""
        ws = self.ws()
        c, n = self.col("Name"), self.r.randint(3, 20)
        self.inp(f"g:{c}:{c}|w:1|x:HideColumns|w:2")
        if not ws.Columns(c).Hidden:
            raise Failed(f"Hide Columns left {c} shown")
        self.verify("a hidden column")
        ws.Columns(c).Hidden = False
        ws.Rows(f"3:{n}").Group()
        ws.Outline.ShowLevels(RowLevels=1)
        if not ws.Rows(3).Hidden:
            raise Failed("the outline's level 1 left its rows shown")
        ws.Outline.ShowLevels(RowLevels=2)
        ws.Rows(f"3:{n}").Ungroup()
        if ws.Rows(3).Hidden or ws.Columns(c).Hidden:
            raise Failed("shown again, a row or column is still hidden")
        self.undo.clear()
        return "hid and showed a column, grouped rows"

    def task_pdf(self):
        """The summary printed to a PDF."""
        from yc import excel as X

        path = os.path.join(self.dir, f"summary{len(self.log)}.pdf")
        X.Worksheets("Summary").ExportAsFixedFormat(X.xlTypePDF, path)
        with open(path, "rb") as f:
            data = f.read()
        if not data.startswith(b"%PDF") or len(data) < 2000:
            raise Failed(f"the PDF has {len(data)} bytes")
        return "printed the summary to a PDF"

    # ---- columns of formulas beside a list, each reading the whole of it or all above ----
    # name: (the formula in row 2, its values, whether it names the row above or a few rows below: filled down again
    # after rows come or go). {e} is the last row the totals name; W, X.. are the columns of the names used.
    ROW_FORMULAS = {
        "running total": ("=SUM(C$2:C2)", lambda t: t.running(lambda i: t.q[i]), False),
        "running count": ("=COUNTIF(A$2:A2,A2)", lambda t: t.nth(), False),
        "count": ("=COUNTIF(A$2:A${e},A2)", lambda t: t.each(len), False),
        "count of two": ("=COUNTIFS(A$2:A${e},A2,B$2:B${e},B2)", lambda t: t.pairs(), False),
        "sum": ("=SUMIFS(C$2:C${e},A$2:A${e},A2)", lambda t: t.each(lambda g: sum(t.q[i] for i in g)), False),
        "running sum": ("=SUMIFS(C$2:C2,A$2:A2,A2)", lambda t: t.running(lambda i: t.q[i], by=True), False),
        "highest": ("=MAXIFS(D$2:D${e},A$2:A${e},A2)", lambda t: t.each(lambda g: max(t.p[i] for i in g)), False),
        "average": ("=AVERAGEIFS(D$2:D${e},A$2:A${e},A2)", lambda t: t.each(lambda g: math.fsum(t.p[i] for i in g) / len(g)), False),
        "share": ("=C2/SUM(C$2:C${e})", lambda t: (lambda total: [v / total for v in t.q])(sum(t.q)), False),
        "share of its symbol": ("=C2/SUMIFS(C$2:C${e},A$2:A${e},A2)", lambda t: [v / w for v, w in zip(t.q, t.each(lambda g: sum(t.q[i] for i in g)))], False),
        "rank": ("=RANK.EQ(D2,D$2:D${e})", lambda t: t.ranks(), False),
        "rank in its symbol": ('=COUNTIFS(A$2:A${e},A2,D$2:D${e},">"&D2)+1', lambda t: t.ranks(by=True), False),
        "below it": ('=COUNTIF(D$2:D${e},"<"&D2)/COUNT(D$2:D${e})', lambda t: t.below(), False),
        "first price": ("=INDEX(D$2:D${e},MATCH(A2,A$2:A${e},0))", lambda t: t.each(lambda g: t.p[g[0]]), False),
        "last price": ('=XLOOKUP(A2,A$2:A${e},D$2:D${e},"",0,-1)', lambda t: t.each(lambda g: t.p[g[-1]]), False),
        "price before": ('=XLOOKUP(A2,A$1:A1,D$1:D1,"",0,-1)', lambda t: t.before(), True),
        "seen before": ('=IF(COUNTIFS(A$2:A2,A2,C$2:C2,C2)>1,"again","")', lambda t: t.again(), False),
        "label": ('=A2&"-"&COUNTIF(A$2:A2,A2)', lambda t: [f"{a}-{n}" for a, n in zip(t.a, t.nth())], False),
        "next five": ("=AVERAGE(D2:D6)", lambda t: [math.fsum(t.p[i:i + 5]) / len(t.p[i:i + 5]) for i in range(len(t.p))], True),
        "filled so far": ("=COUNTA(B$2:B2)", lambda t: list(range(1, len(t.a) + 1)), False),
        "middle price so far": ("=MEDIAN(D$2:D2)", lambda t: t.medians(), False),
        "deviation so far": ("=STDEV.P(D$2:D2)", lambda t: t.deviations(), False),
        "squares so far": ("=SUMSQ(C$2:C2)", lambda t: t.running(lambda i: t.q[i] ** 2), False),
        "number shown": ("=SUBTOTAL(3,A$2:A2)", lambda t: list(range(1, len(t.a) + 1)), False),
        "number": ("=MAX({o}$1:{o}1)+1", lambda t: list(range(1, len(t.a) + 1)), True),
        "sum the old way": ("=SUMPRODUCT((A$2:A${e}=A2)*C$2:C${e})", lambda t: t.each(lambda g: sum(t.q[i] for i in g)), False),
        "rank the old way": ("=SUMPRODUCT((A$2:A${e}=A2)*(D$2:D${e}>D2))+1", lambda t: t.ranks(by=True), False),
        "price before, the old way": ('=IFERROR(LOOKUP(2,1/(A$1:A1=A2),D$1:D1),"")', lambda t: t.before(), True),
        "symbols so far": ("=ROWS(UNIQUE(A$2:A2))", lambda t: t.running(lambda i, n=t.nth(): n[i] == 1), False),
        "sum of a filter": ("=SUM(FILTER(C$2:C${e},A$2:A${e}=A2))", lambda t: t.each(lambda g: sum(t.q[i] for i in g)), False),
        "next lower price": ("=XLOOKUP(D2-0.005,D$2:D${e},D$2:D${e},0,-1)", lambda t: t.lower(), False),
        "balance": ('=N({o}1)+IF(B2="Buy",C2,-C2)', lambda t: t.balance(), True),
        "drawdown and count": ("=MAX({b}$2:{b}2)-{b}2+COUNTIF(A$2:A${e},A2)", lambda t: t.drawdown(), True),
        "balance at each first": ('=IF(COUNTIF(A$2:A2,A2)=1,SUMIF(A$2:A${e},A2,{b}$2:{b}${e}),"")', lambda t: t.at_first(), True),
        "balance of its side": ("=SUMIF(B$2:B${e},B2,{b}$2:{b}${e})", lambda t: t.by_side(), True),
    }

    def task_row_formulas(self):
        """Columns of formulas filled down beside a list, then the list edited, sorted, grown and cut under them."""
        from yc import excel as X

        r, ws = self.r, self.scratch()
        rows = [(x[SYM], x[SIDE], x[QTY], x[PRICE]) for x in self.st.rows]
        if not self.big and r.random() < 0.3:
            rows = [(x[SYM], x[SIDE], x[QTY], x[PRICE]) for x in (self.new_row() for _ in range(3000))]
        if self.codes is TEXT:
            ws.Columns("A").NumberFormat = "@"
        ws.Range("A1:D1").Value = [["Symbol", "Side", "Qty", "Price"]]
        ws.Range(f"A2:D{len(rows) + 1}").Value = [list(x) for x in rows]
        end = len(rows) + 60
        names = r.sample(sorted(self.ROW_FORMULAS), min(len(self.ROW_FORMULAS), r.randint(2, 5)))
        reads = [n for n in names if "{b}" in self.ROW_FORMULAS[n][0]]
        if reads and "balance" not in names:
            names.append("balance")
        at = {n: letter(5 + i) for i, n in enumerate(names)}
        right = letter(4 + len(names))
        refill = any(self.ROW_FORMULAS[n][2] for n in names)
        for n in names:
            f = self.ROW_FORMULAS[n][0].replace("{e}", str(end)).replace("{o}", at[n]).replace("{b}", at.get("balance", ""))
            self.inp(f"g:{at[n]}2|w:1|t:{f}|k:Enter|w:1|g:{at[n]}2:{at[n]}{len(rows) + 1}|w:1|k:c-D|w:2")

        def check(what):
            t = Columns(rows)
            t0 = time.time()
            got = ws.Range(f"A1:{right}{len(rows) + 2}").Value2
            took = time.time() - t0
            for n in names:
                j = names.index(n) + 4
                for i, want in enumerate(self.ROW_FORMULAS[n][1](t), 1):
                    if not self.same(want, got[i][j]):
                        raise Failed(f"{n} beside {len(rows)} rows ({', '.join(names)}), {what}: {at[n]}{i + 1} is {got[i][j]!r}, expected {want!r}   "
                                     f"{ws.Range(f'{at[n]}{i + 1}').Formula}")
            if any(v is not None for v in got[len(rows) + 1]):
                raise Failed(f"{what}: something is under the list: {got[len(rows) + 1]}")
            if took > 20:
                raise Failed(f"{', '.join(names)} beside {len(rows)} rows, {what}: {took:.0f} s to calculate")

        check("filled down")
        done = []
        for _ in range(r.randint(2, 5)):
            do = r.choice(["type", "type", "type", "sort", "delete", "insert", "add", "undo"])
            i, before = r.randrange(5, len(rows)), list(rows)   # (row 2's formula reads down to row 6)
            x = self.new_row()
            x = (x[SYM], x[SIDE], x[QTY], x[PRICE])
            again = f"g:E2:{right}{{n}}|w:1|k:c-D|w:2"
            if do == "type" or do == "undo":
                j = r.randrange(4)
                rows[i] = rows[i][:j] + (x[j],) + rows[i][j + 1:]
                self.inp(f"g:{'ABCD'[j]}{i + 2}|w:1|t:{x[j]}|k:Enter|w:2")
                if do == "undo":
                    check(f"{done}, {x[j]!r} typed in {'ABCD'[j]}{i + 2}")
                    self.inp("k:c-Z|w:2")
                    rows[:] = before
            elif do == "sort":
                j = r.randrange(4)
                ws.Range(f"A1:D{len(rows) + 1}").Sort(Key1=ws.Range(f"{'ABCD'[j]}1"), Order1=X.xlAscending, Header=X.xlYes)
                rows.sort(key=lambda v: v[j])
            elif do == "delete":
                k = min(r.randint(1, 4), len(rows) - i)
                self.inp(f"g:{i + 2}:{i + 1 + k}|w:1|k:c-Minus|w:2")
                del rows[i:i + k]
                if refill:
                    self.inp(again.format(n=len(rows) + 1))
            elif do == "insert":
                self.inp(f"g:{i + 2}:{i + 2}|w:1|x:InsertRows|w:2")
                ws.Range(f"A{i + 2}:D{i + 2}").Value = [list(x)]
                rows.insert(i, x)
                self.inp(again.format(n=len(rows) + 1) if refill else f"g:E{i + 1}:{right}{i + 2}|w:1|k:c-D|w:2")
            else:
                ws.Range(f"A{len(rows) + 2}:D{len(rows) + 2}").Value = [list(x)]
                rows.append(x)
                self.inp(f"g:E{len(rows)}:{right}{len(rows) + 1}|w:1|k:c-D|w:2")
            done.append(f"{do} at row {i + 2}")
            check(", ".join(done))
        self.leave(ws)
        return f"{', '.join(names)} beside {len(rows)} rows: {', '.join(done)}"

    def task_dress(self):
        """A report sheet laid out by hand, saved and opened elsewhere: all of its look is there."""
        import yc
        from yc import excel as X

        r, ws = self.r, self.scratch()
        ws.Name = "Report"
        n = r.randint(5, 30)
        ws.Range("A1").Value = "Positions"
        ws.Range("A1:E1").Merge()
        ws.Range("A1").Font.Size, ws.Range("A1").HorizontalAlignment = r.choice([14, 16, 20]), X.xlCenter
        ws.Range("A2:E2").Value = [["Symbol", "Qty", "Price", "Value", "Share"]]
        ws.Range("A2:E2").Interior.Color = r.choice([0xC07000, 0x50B000, 0xD9D9D9])
        ws.Range("A2:E2").Font.Color = 0xFFFFFF
        ws.Range(f"A3:C{n + 2}").Value = [[f"S{i}", r.randint(-900, 900), round(r.uniform(5, 900), 2)] for i in range(n)]
        ws.Range(f"D3:D{n + 2}").Formula, ws.Range(f"E3:E{n + 2}").Formula = "=B3*C3", f"=D3/SUM(D$3:D${n + 2})"
        ws.Range(f"D3:D{n + 2}").NumberFormat, ws.Range(f"E3:E{n + 2}").NumberFormat = "#,##0;[Red]-#,##0", "0.0%"
        ws.Range(f"A2:E{n + 2}").Borders.LineStyle = X.xlContinuous
        ws.Range(f"D3:D{n + 2}").FormatConditions.Add(X.xlCellValue, X.xlLess, "=0").Font.Color = 255
        ws.Range(f"A3:A{n + 2}").Validation.Add(X.xlValidateList, X.xlValidAlertStop, X.xlBetween, "S1,S2,S3")
        ws.Columns("A").ColumnWidth, ws.Rows(1).RowHeight, ws.Columns("G").Hidden = r.randint(9, 30), r.randint(20, 40), True
        ws.Range("C3").AddComment("checked by phone")
        ws.Hyperlinks.Add(ws.Range("A3"), "https://example.com/")
        ws.Range("A3").Select()
        X.ActiveWindow.FreezePanes = True
        X.ActiveWindow.DisplayGridlines = False
        ws.PageSetup.PrintArea, ws.PageSetup.Orientation, ws.PageSetup.PrintTitleRows = f"$A$1:$E${n + 2}", X.xlLandscape, "$2:$2"
        ws.Range(f"A2:E{n + 2}").AutoFilter(2, ">0")

        ext = r.choice(["ycg", "ycg", "xlsx"])

        def look():
            s = X.Worksheets("Report")
            s.Activate()
            w, h = X.ActiveWindow, s.Range("A2")
            c, d = s.Range("D3"), s.PageSetup
            out = {"values": s.Range(f"A1:E{n + 2}").Value2, "formulas": s.Range(f"A1:E{n + 2}").Formula, "merged": s.Range("A1").MergeArea.Address,
                   "title": (s.Range("A1").Font.Size, s.Range("A1").HorizontalAlignment), "head": (h.Interior.Color, h.Font.Color),
                   "formats": (c.NumberFormat, s.Range("E3").NumberFormat, c.Text), "borders": c.Borders(X.xlEdgeBottom).LineStyle,
                   "sizes": (s.Columns("A").ColumnWidth, s.Rows(1).RowHeight, s.Columns("G").Hidden), "area": d.PrintArea,
                   "hidden": [s.Rows(i).Hidden for i in range(1, n + 4)]}
            if ext == "ycg":   # (an .xlsx copy leaves these out, and says so: ADR 0004)
                out |= {"rule": (s.Cells.FormatConditions.Count, c.FormatConditions(1).Formula1, c.FormatConditions(1).Font.Color),
                        "allowed": s.Range("A4").Validation.Formula1,
                        "note": s.Range("C3").Comment.Text(), "link": s.Hyperlinks(1).Address, "panes": (w.FreezePanes, w.SplitRow, w.SplitColumn, w.DisplayGridlines),
                        "page": (d.Orientation, d.PrintTitleRows), "filter": s.AutoFilter.Range.Address}
            return out

        want = look()
        path = os.path.join(self.dir, f"report{len(self.log)}.{ext}")
        X.ActiveWorkbook.SaveCopyAs(path)
        q = yc.launch(path, hidden=True, exe=self.a.exe, lang=self.lang, timeout=60)
        try:
            yc.connect(target=q.pid)
            got = look()
        finally:
            q.terminate()
            q.wait(10)
            self.conn = yc.connect(target=self.p.pid)
        for k, v in want.items():
            if got[k] != v:
                raise Failed(f"the report in the .{ext} opened: its {k}: {got[k]!r}, saved {v!r}")
        self.leave(X.Worksheets("Report"))
        return f"a report laid out, saved as .{ext} and opened"

    COMMON = [("type_trade", 12), ("edit", 14), ("price", 8), ("delete_cells", 3), ("sort", 9), ("sort_two", 3), ("insert_row", 5), ("delete_rows", 6),
              ("fee_column", 4), ("insert_column", 2), ("move_column", 2), ("replace", 4), ("filter", 14), ("undo", 10), ("autosum", 3),
              ("total_row", 2), ("copy_sheet", 3), ("copy_to_workbook", 3), ("pivot", 4), ("chart", 2), ("rename", 1), ("format", 4), ("remove_duplicates", 2),
              ("paste_block", 5), ("save", 3), ("xlsx", 2), ("csv", 1), ("fill_series", 3),
              ("paste_special", 2), ("move_cells", 3), ("copy_whole_sheet", 2), ("subtotal", 2), ("text_to_columns", 1), ("validation", 2),
              ("cond_format", 2), ("formulas", 5), ("live_prices", 4), ("quote_board", 3), ("hide_columns", 2), ("pdf", 1),
              ("row_formulas", 6), ("dress", 2)]

    def made(self) -> int:
        from yc import ui

        return ui.state()["undo"].get("made", 0)

    def check_health(self, what: str):
        from yc import ui

        if self.p.poll() is not None:
            raise Failed(f"{what}: YCGrid ended with exit code {self.p.returncode}")
        s = ui.state()
        if s.get("dialog"):
            raise Failed(f"{what}: a dialog is open: {s.get('dialog')!r} {s.get('status')!r}")
        errs = ui.errors(errors_only=True)
        if errs:
            ui.clear_errors()
            raise Failed(f"{what}: the Error Log says {errs[-1].get('title')}: {str(errs[-1].get('text'))[:300]}")
        if s.get("imgui_asserts"):
            raise Failed(f"{what}: ImGui assertion {s.get('imgui_assert_last')}")

    def run(self) -> bool:
        what = "setup"
        try:
            self.start()
            self.setup()
            self.verify("the new workbook")
            names, weights = zip(*self.COMMON)
            done = 0
            while done < self.a.tasks:
                what = self.r.choices(names, weights)[0]
                if self.a.only and what not in self.a.only.split(","):
                    continue
                before, made, held = self.st.copy(), self.made(), len(self.undo)
                pid, frames = self.p.pid, self.conn.request("perf.stats", {})["frames"]
                t0 = time.time()
                said = getattr(self, "task_" + what)()
                dt = time.time() - t0
                if said is None:   # doesn't apply to this workbook
                    done += 0.2
                    continue
                done += 1
                self.log.append(said)
                self.check_health(said)
                stats = self.conn.request("perf.stats", {})
                if self.p.pid != pid:   # opened again: all of its frames
                    frames = 0
                stats = self.conn.request("perf.stats", {"last": max(1, stats["frames"] - frames)})
                frozen = stats["frame_cpu_max_ms"] / 1000
                if frozen > self.worst[0]:
                    self.worst = (frozen, said)
                if frozen > self.a.slow:
                    raise Failed(f"{said}: the window stood still for {frozen:.1f} s")
                self.verify(said)
                if what not in ("undo",) and len(self.undo) == held and what in ("type_trade", "edit", "price", "delete_cells", "sort", "insert_row",
                                                                                 "delete_rows", "fee_column", "move_column", "format"):
                    steps = self.made() - made
                    if steps > 0:
                        self.undo.append((steps, before, self.st.copy()))
                if dt > self.slowest[0]:
                    self.slowest = (dt, said)
            return True
        except Exception as e:  # noqa: BLE001
            crashed = self.p is not None and self.p.poll() is not None
            print(f"FAIL seed {self.seed}: {'YCGrid ended: ' if crashed else ''}{e if isinstance(e, Failed) else traceback.format_exc()}")
            print(f"    the task: {what}; the tasks before it:")
            for ln in self.log[:1] + self.log[1:][-12:]:
                print("     ", ln[:300])
            if not crashed and self.p is not None:
                try:
                    from yc import excel as X, ui

                    p = os.path.join(self.dir, "failed.ycg")
                    X.ActiveWorkbook.SaveCopyAs(p)
                    ui.screenshot(os.path.join(self.dir, "failed.png"))
                    print(f"    the workbook: {p}")
                except Exception:  # noqa: BLE001
                    pass
            return False
        finally:
            self.stop()


def ui_dialog(_s) -> bool:
    from yc import ui

    return bool(ui.state().get("dialog"))


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--count", type=int, default=10, help="scenarios: seeds N, N+1...")
    ap.add_argument("--tasks", type=int, default=25)
    ap.add_argument("--only", default="", help="task names, comma separated")
    ap.add_argument("--big", action="store_true", help="a list of 300,000 rows")
    ap.add_argument("--slow", type=float, default=3.0, help="the longest frame allowed, in seconds")
    ap.add_argument("--verbose", action="store_true", help="print every request of more than a second")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    a = ap.parse_args()
    a.exe = os.path.abspath(a.exe)
    sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    failed = []
    for seed in range(a.seed, a.seed + a.count):
        t0 = time.time()
        s = Scenario(a, seed)
        ok = s.run()
        print(f"{'ok  ' if ok else 'FAIL'} seed {seed}: {len(s.log)} tasks in {time.time() - t0:.0f} s, slowest {s.slowest[0]:.1f} s ({s.slowest[1][:60]}), longest frame {s.worst[0]:.2f} s ({s.worst[1][:60]})", flush=True)
        if not ok:
            failed.append(seed)
    print(f"common_use: {a.count} scenarios, {len(failed)} failed{': ' + str(failed) if failed else ''}")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
