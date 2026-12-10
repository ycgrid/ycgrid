# SPDX-License-Identifier: Apache-2.0
r"""The same operation over random data in a hidden Excel of the script's own and in a hidden YCGrid, compared.

    <YCGrid>\runtime\python\python.exe -E -s scripts\data_diff.py excel  OUT.json [--sections a,b] [--seed N] [--cases N]
    <YCGrid>\runtime\python\python.exe -E -s scripts\data_diff.py ycgrid OUT.json [--sections a,b] [--seed N] [--cases N]
    <YCGrid>\runtime\python\python.exe -E -s scripts\data_diff.py compare EXCEL.json YCGRID.json
    <YCGrid>\runtime\python\python.exe -E -s scripts\data_diff.py fixture tests\data\excel_data_measured.json EXCEL.json...

excel_diff.py runs many calls over one list; this runs one operation over many lists: the kinds of data in the cells
(numbers, texts, blanks, dates, percents, logicals, errors, formulas), the headers, the settings. What a fill did with
"AAPL, 10" filled down (11, 12; YCGrid repeated 10) no call over one list ever showed.

Sections: fill (Range.AutoFill of blocks), filter (AutoFilter criteria), find (Find and Replace), sort (headers guessed,
two keys, orders, orientation), cf (conditional formats read through DisplayFormat), dv (Validation.Value), chart (which
series a range becomes), table (ListObjects.Add's headers), dedupe (RemoveDuplicates), ttc (TextToColumns), copy
(Range.Copy Destination), series (Range.DataSeries), region (CurrentRegion, End, SpecialCells).

The Excel side needs comtypes in a folder given with --comtypes (see excel_diff.py). It uses no clipboard.
"""
from __future__ import annotations

import argparse
import json
import os
import random
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "python"))

# typed as a person types them (the Excel side types in en-US through Range.Formula)
NUMS = ["10", "20", "5", "-3", "0", "12.5", "1000", "7", "3.14159", "1e6"]
TEXTS = ["AAPL", "MSFT", "aapl", "abc", "ab", "a*c", "b", "Item1", "Item2", "x y", "10a", "Mon", "~q", "Total"]
DATES = ["1/5/2026", "2/5/2026", "12/31/2025", "1/5/2026 8:30"]
OTHERS = ["12%", "$5", "8:30", "TRUE", "FALSE", "'10", "'20"]
FORMULAS = ["=1+9", "=\"AA\"&\"PL\"", "=1/0", "=NA()", "=\"\"", "=10>5", "=ROW()"]


def cell(rng, kinds):
    k = rng.choice(kinds)
    if k == "n":
        return rng.choice(NUMS)
    if k == "t":
        return rng.choice(TEXTS)
    if k == "d":
        return rng.choice(DATES)
    if k == "o":
        return rng.choice(OTHERS)
    if k == "f":
        return rng.choice(FORMULAS)
    return ""


def kinds_of(rng):
    return rng.choice([["n"], ["t"], ["n", "n", "n", ""], ["t", "t", ""], ["n", "t"], ["n", "t", "", "o"], ["d"], ["d", "n", ""],
                       ["n", "t", "d", "o", "f", ""], ["f", "n"], ["o", "n"]])


def grid(rng, rows, cols):
    ks = [kinds_of(rng) for _ in range(cols)]
    return [[cell(rng, ks[c]) for c in range(cols)] for _ in range(rows)]


def headed(rng, rows, cols):
    return [[f"H{c + 1}" for c in range(cols)]] + grid(rng, rows, cols)


def put(ws, g, r0=1, c0=1):
    for r, row in enumerate(g):
        for c, v in enumerate(row):
            if v != "":
                ws.Cells(r0 + r, c0 + c).Formula = v


def formulas(ws, rows, cols):
    f = ws.Range(ws.Cells(1, 1), ws.Cells(rows, cols)).Formula
    return [[str(x) for x in row] for row in f]


def num(v):
    return float(f"{v:.12g}") if isinstance(v, (int, float)) and not isinstance(v, bool) else v


def val(v):
    return num(v) if isinstance(v, (int, float, bool, str)) or v is None else str(v)


# ---- sections: (make a case from rng, run it) --------------------------------------------------------------------
def mk_fill(rng):
    pool = NUMS[:6] + TEXTS + DATES[:3] + OTHERS[:3] + ["", "=A1", "Jan", "Q1", "1st", "Item10", "Item07", "Mon", "Tue"]
    r, c = rng.choice([(1, 1), (1, 2), (1, 3), (2, 1), (2, 2), (3, 1), (3, 2), (1, 4), (4, 1)])
    return {"g": [[rng.choice(pool) for _ in range(c)] for _ in range(r)], "dir": rng.choice(["down", "down", "right", "up", "left"]),
            "n": rng.randint(1, 5)}


def run_fill(ws, q, M):
    g, n = q["g"], q["n"]
    put(ws, g, 7, 7)
    r, c = len(g), len(g[0])
    a, b, x, y = 7, 7, 6 + r, 6 + c
    A, B, X, Y = a, b, x, y
    if q["dir"] == "down":
        X += n
    elif q["dir"] == "right":
        Y += n
    elif q["dir"] == "up":
        A -= n
    else:
        B -= n
    ws.Range(ws.Cells(a, b), ws.Cells(x, y)).AutoFill(ws.Range(ws.Cells(A, B), ws.Cells(X, Y)), 0)
    return formulas(ws, 14, 14)


def mk_fillm(rng):
    """A fill and a copy over merged cells."""
    g = [[str(10 * r + c) if rng.random() < .8 else rng.choice(["", "a", "Mon"]) for c in range(6)] for r in range(8)]
    m = []
    for _ in range(rng.choice([1, 1, 2, 3])):
        r, c = rng.randint(1, 7), rng.randint(1, 5)
        x = [r, c, r + rng.randint(0, 2), c + rng.randint(0, 2)]
        if (x[2] > r or x[3] > c) and all(x[0] > y[2] or x[2] < y[0] or x[1] > y[3] or x[3] < y[1] for y in m):
            m.append(x)
    r, c = rng.randint(1, 4), rng.randint(1, 4)
    src = [r, c, r + rng.randint(0, 1), c + rng.randint(0, 1)]
    dst = list(src)
    d = rng.choice([0, 1, 2, 3])
    dst[[2, 3, 0, 1][d]] += [1, 1, -1, -1][d] * rng.randint(1, 4)
    dst[0], dst[1] = max(1, dst[0]), max(1, dst[1])
    return {"g": g, "m": m, "src": src, "dst": dst, "op": rng.choice(["fill", "fill", "copy", "down", "right"]), "to": [rng.randint(1, 7), rng.randint(1, 5)]}


def run_fillm(ws, q, M):
    put(ws, q["g"])
    for a, b, c, d in q["m"]:
        ws.Range(ws.Cells(a, b), ws.Cells(c, d)).Merge()
    rg = lambda x: ws.Range(ws.Cells(x[0], x[1]), ws.Cells(x[2], x[3]))  # noqa: E731
    src, dst = rg(q["src"]), rg(q["dst"])
    err = False
    try:
        if q["op"] == "fill":
            src.AutoFill(dst, 0)
        elif q["op"] == "copy":
            src.Copy(ws.Cells(q["to"][0], q["to"][1]))
        elif q["op"] == "down":
            dst.FillDown()
        else:
            dst.FillRight()
    except Exception:  # noqa: BLE001
        err = True
    out = formulas(ws, 9, 8)
    return [err, sorted({ws.Cells(i, j).MergeArea.Address() for i in range(1, 10) for j in range(1, 9) if ws.Cells(i, j).MergeCells})] + out


CRIT = ["=10", ">5", "<>10", "<>", "=", "a*", "=*c", "<>aapl", "=1/5/2026", ">=1/5/2026", "=AAPL", ">=b", "=a~*c", "=?b", "<=12.5", "=TRUE", "=#N/A",
        "=12%", ">0", "<0", "10", "aapl", "=*1*", "<>*a*", "=$5", "=8:30", ""]


def mk_filter(rng):
    q = {"g": [["H"]] + [[x[0]] for x in grid(rng, 10, 1)], "op": rng.choice([0, 0, 0, 1, 2, 3, 4, 5, 6, 7, 11]), "c1": rng.choice(CRIT), "c2": rng.choice(CRIT[:20])}
    if q["op"] in (3, 4):
        q["c1"] = rng.choice(["1", "3", "5"])
    elif q["op"] in (5, 6):
        q["c1"] = rng.choice(["10", "30", "50"])
    elif q["op"] == 7:
        q["c1"] = rng.sample(["10", "AAPL", "aapl", "=", "20", "TRUE", "5", "1/5/2026", "12.5", "Mon"], rng.randint(1, 4))
    elif q["op"] == 11:
        q["c1"] = rng.choice([33, 34])
    return q


def run_filter(ws, q, M):
    put(ws, q["g"])
    n = len(q["g"])
    r = ws.Range(ws.Cells(1, 1), ws.Cells(n, 1))
    op = q["op"]
    if op == 0:
        r.AutoFilter(1, q["c1"])
    elif op in (1, 2):
        r.AutoFilter(1, q["c1"], op, q["c2"])
    else:
        r.AutoFilter(1, q["c1"], op)
    return [bool(ws.Rows(i).Hidden) for i in range(1, n + 1)]


def mk_find(rng):
    return {"g": grid(rng, 5, 4), "what": rng.choice(["10", "a", "AAPL", "*a*", "?b", "~*", "1", "TRUE", "5/2026", "=", "0", "", "a*c", "12%", "$5", "#", "%", "x y", "10 "]),
            "lookin": rng.choice([-4163, -4123]), "lookat": rng.choice([1, 2]), "order": rng.choice([1, 2]), "dir": rng.choice([1, 2]), "case": rng.choice([True, False]),
            "after": rng.choice(["A1", "B2", "D5", "C3"]), "to": rng.choice(["", "Z", "99", "=1", "1/6/2026"])}


def run_find(ws, q, M):
    put(ws, q["g"])
    r = ws.Range("A1:D5")
    f = r.Find(q["what"], ws.Range(q["after"]), q["lookin"], q["lookat"], q["order"], q["dir"], q["case"], False)
    out = [None if f is None else f.Address()]
    if q["what"]:
        r.Replace(q["what"], q["to"], q["lookat"], q["order"], q["case"], False)
    return out + formulas(ws, 5, 4)


def mk_sort(rng):
    rows, cols = rng.randint(3, 7), rng.randint(1, 3)
    g = grid(rng, rows, cols)
    h = rng.random()
    if h < 0.5:
        g = [[rng.choice(["Name", "Qty", "2024", "", "10"]) for _ in range(cols)]] + g
    return {"g": g, "header": rng.choice([0, 1, 2]), "o1": rng.choice([1, 2]), "o2": rng.choice([1, 2]), "k1": rng.randint(1, cols), "k2": rng.choice([0, rng.randint(1, cols)]),
            "case": rng.choice([False, False, True]), "orient": rng.choice([1, 1, 1, 2])}


def run_sort(ws, q, M):
    g = q["g"]
    put(ws, g)
    n, m = len(g), len(g[0])
    r = ws.Range(ws.Cells(1, 1), ws.Cells(n, m))
    k = lambda i: ws.Cells(1, i) if q["orient"] == 1 else ws.Cells(min(i, n), 1)  # noqa: E731
    r.Sort(k(q["k1"]), q["o1"], k(q["k2"]) if q["k2"] else M, M, q["o2"], M, M, q["header"], 1, q["case"], q["orient"])
    return formulas(ws, n, m)


def mk_cf(rng):
    kind = rng.choice(["cell", "cell", "cell", "expr", "top", "avg", "uniq", "text", "blank", "noblank", "err", "noerr"])
    v = lambda: rng.choice(["10", "5", "12.5", "\"AAPL\"", "\"b\"", "=$C$1", "0", "=A1", "TRUE", "46027"])  # noqa: E731
    return {"g": grid(rng, 9, 1), "kind": kind, "op": rng.randint(1, 8), "a": v(), "b": v(), "c1": rng.choice(["10", "AAPL", ""]),
            "rank": rng.choice([1, 3, 5]), "pct": rng.random() < .4, "bottom": rng.random() < .4, "avg": rng.choice([0, 1, 2, 3, 4, 5]), "dup": rng.choice([0, 1]),
            "text": rng.choice(["a", "AAPL", "1", "10", "x y", "T"]), "top_": rng.choice([0, 1, 2, 3]), "expr": rng.choice(["=A1>5", "=A1=\"AAPL\"", "=ISNUMBER(A1)", "=MOD(ROW(),2)=0", "=A1", "=LEN(A1)", "=A1<>\"\""])}


def run_cf(ws, q, M):
    put(ws, q["g"])
    ws.Range("C1").Formula = q["c1"]
    r = ws.Range("A1:A9")
    r.Select()
    k = q["kind"]
    fc = r.FormatConditions
    if k == "cell":
        f = fc.Add(1, q["op"], "=" + q["a"].lstrip("="), "=" + q["b"].lstrip("=")) if q["op"] in (1, 2) else fc.Add(1, q["op"], "=" + q["a"].lstrip("="))
    elif k == "expr":
        f = fc.Add(2, M, q["expr"])
    elif k == "top":
        f = fc.AddTop10()
        f.TopBottom = 0 if q["bottom"] else 1
        f.Rank = q["rank"]
        f.Percent = q["pct"]
    elif k == "avg":
        f = fc.AddAboveAverage()
        f.AboveBelow = q["avg"]
    elif k == "uniq":
        f = fc.AddUniqueValues()
        f.DupeUnique = q["dup"]
    elif k == "text":
        f = fc.Add(9, M, M, M, q["text"], q["top_"])
    else:
        f = fc.Add({"blank": 10, "noblank": 13, "err": 16, "noerr": 17}[k])
    f.Interior.Color = 255
    return [int(ws.Cells(i, 1).DisplayFormat.Interior.Color) == 255 for i in range(1, 10)]


def mk_dv(rng):
    t = rng.choice([1, 2, 3, 3, 4, 5, 6, 7])
    a = {1: ["1", "5", "0"], 2: ["1", "5.5", "0"], 3: ["10,20,AAPL", "AAPL, b,abc", "=$C$1:$C$4"], 4: ["=DATE(2026,1,1)", "=DATE(2025,12,1)"], 5: ["8:00", "0.1"], 6: ["2", "3", "0"],
         7: ["=A1>5", "=ISNUMBER(A1)", "=LEN(A1)=2", "=A1=\"AAPL\""]}[t]
    b = {1: "12", 2: "12.5", 4: "=DATE(2026,3,1)", 5: "9:00", 6: "4"}.get(t, "")
    return {"g": grid(rng, 8, 1), "c": grid(rng, 4, 1), "t": t, "op": rng.randint(1, 8), "a": rng.choice(a), "b": b, "blank": rng.choice([True, False])}


def run_dv(ws, q, M):
    put(ws, q["g"])
    put(ws, q["c"], 1, 3)
    r = ws.Range("A1:A8")
    ws.Range("A1").Select()
    if q["t"] in (3, 7):
        r.Validation.Add(q["t"], 1, 1, q["a"])
    elif q["op"] in (1, 2):
        r.Validation.Add(q["t"], 1, q["op"], q["a"], q["b"])
    else:
        r.Validation.Add(q["t"], 1, q["op"], q["a"])
    r.Validation.IgnoreBlank = q["blank"]
    return [bool(ws.Cells(i, 1).Validation.Value) for i in range(1, 9)]


def mk_chart(rng):
    rows, cols = rng.choice([(1, 1), (1, 4), (4, 1), (5, 2), (2, 5), (4, 4), (3, 6), (6, 3), (5, 3), (3, 3), (2, 2), (8, 2)])
    body = lambda: rng.choice(["10", "20", "5", "12.5", "7", "100"])  # noqa: E731
    g = [[body() for _ in range(cols)] for _ in range(rows)]
    top = rng.choice(["", "text", "text", "year", "date", "blank0"])
    left = rng.choice(["", "text", "text", "year", "date"])
    if top and rows > 1:
        for c in range(cols):
            g[0][c] = {"text": f"H{c}", "year": str(2020 + c), "date": f"1/{c + 1}/2026", "blank0": f"H{c}"}[top]
    if left and cols > 1:
        for r in range(rows):
            if r == 0 and top:
                continue
            g[r][0] = {"text": f"R{r}", "year": str(2020 + r), "date": f"2/{r + 1}/2026"}[left]
    if rng.random() < .5 and top and left:
        g[0][0] = ""
    if rng.random() < .15:
        g[rng.randrange(rows)][rng.randrange(cols)] = ""
    if rng.random() < .1:
        g[rng.randrange(rows)][rng.randrange(cols)] = "n/a"
    return {"g": g, "type": rng.choice([51, 4, 57, 5, -4169, 1, 65, 52, 15])}


def run_chart(ws, q, M):
    g = q["g"]
    put(ws, g)
    ws.Range("K20").Select()
    sh = ws.Shapes.AddChart2(-1, q["type"], 100, 100, 300, 200)
    ch = sh.Chart
    ch.SetSourceData(ws.Range(ws.Cells(1, 1), ws.Cells(len(g), len(g[0]))))
    out = []
    n = ch.SeriesCollection().Count
    for i in range(1, n + 1):
        out.append(ch.SeriesCollection(i).Formula.replace("'", "").replace("\u5de5\u4f5c\u88681!", "").replace("Sheet1!", ""))
    out.append(int(ch.PlotBy))
    sh.Delete()
    return out


def mk_table(rng):
    rows, cols = rng.randint(1, 5), rng.randint(1, 4)
    g = grid(rng, rows, cols)
    if rng.random() < .6:
        g = [[rng.choice(["Name", "Name", "Qty", "2024", "", "10", "1/5/2026", "TRUE", "=1+1", "12%"]) for _ in range(cols)]] + g
    return {"g": g, "yes": rng.choice([0, 1, 1, 2])}


def run_table(ws, q, M):
    # on a sheet of its own: xlGuess reads the used range, and Excel's keeps the cells earlier cases wrote after they are
    # cleared (three cases measured on the shared sheet kept a blank row or column a new sheet's table leaves out)
    home, ws = ws, ws.Parent.Worksheets.Add()
    try:
        g = q["g"]
        put(ws, g)
        r = ws.Range(ws.Cells(1, 1), ws.Cells(len(g), len(g[0])))
        lo = ws.ListObjects.Add(1, r, M, q["yes"])
        en = lambda x: x.replace(chr(0x6B04), "Column") if isinstance(x, str) else x  # noqa: E731 - a Chinese Excel's Column1
        out = [lo.Range.Address(), [en(val(lo.ListColumns(i).Name)) for i in range(1, lo.ListColumns.Count + 1)]]
        out += [[en(x) for x in row] for row in formulas(ws, len(g) + 2, len(g[0]))]
        lo.Delete()
        return out
    finally:
        ws.Delete()
        home.Activate()


def mk_dedupe(rng):
    cols = rng.randint(1, 3)
    pool = ["10", "20", "AAPL", "aapl", "", "12%", "0.12", "1/5/2026", "46027", "'10", "TRUE", "=1+9", "10.0000000001"]
    g = [[rng.choice(pool) for _ in range(cols)] for _ in range(rng.randint(3, 9))]
    if rng.random() < .4:
        g = [["H"] * cols] + g
    return {"g": g, "cols": sorted(rng.sample(range(1, cols + 1), rng.randint(1, cols))), "header": rng.choice([0, 1, 2])}


def run_dedupe(ws, q, M):
    g = q["g"]
    put(ws, g)
    r = ws.Range(ws.Cells(1, 1), ws.Cells(len(g), len(g[0])))
    r.RemoveDuplicates(q["cols"][0] if len(q["cols"]) == 1 else tuple(q["cols"]), q["header"])
    return formulas(ws, len(g), len(g[0]))


def mk_ttc(rng):
    pool = ["a,b", "a, b", "1,2,3", "\"x,y\",z", "2026/1/5,5", "a;b", "a  b", "12%,$5", "a,,b", ",a", "5-", "'x',1", "a\tb", "(5),-3", "00123,4", "1 2 3", ""]
    return {"g": [[rng.choice(pool)] for _ in range(4)], "type": rng.choice([1, 1, 1, 2]), "q": rng.choice([1, 2, -4142]), "consec": rng.choice([True, False]),
            "tab": rng.choice([True, False]), "semi": rng.choice([True, False]), "comma": rng.choice([True, True, False]), "space": rng.choice([True, False]),
            "other": rng.choice(["", "-", "/"])}


def run_ttc(ws, q, M):
    put(ws, q["g"])
    r = ws.Range("A1:A4")
    if q["type"] == 1:
        r.TextToColumns(ws.Range("A1"), 1, q["q"], q["consec"], q["tab"], q["semi"], q["comma"], q["space"], bool(q["other"]), q["other"] or M, M, M, M, True)
    else:
        r.TextToColumns(ws.Range("A1"), 2, q["q"], False, False, False, False, False, False, M, ((0, 1), (2, 1), (4, 1)), M, M, True)
    return formulas(ws, 4, 8)


def mk_copy(rng):
    r, c = rng.randint(1, 3), rng.randint(1, 3)
    pool = ["10", "a", "=A1", "=$A$1", "=SUM(A1:B2)", "", "=A$1+$B2", "12%", "1/5/2026", "=Z99"]
    d0, d1 = rng.randint(1, 8), rng.randint(1, 8)
    return {"g": [[rng.choice(pool) for _ in range(c)] for _ in range(r)], "at": [d0, d1], "size": [rng.randint(1, 6), rng.randint(1, 6)], "cut": rng.random() < .3}


def run_copy(ws, q, M):
    g = q["g"]
    put(ws, g, 3, 3)
    s = ws.Range(ws.Cells(3, 3), ws.Cells(2 + len(g), 2 + len(g[0])))
    a, b = q["at"]
    d = ws.Range(ws.Cells(a, b), ws.Cells(a + q["size"][0] - 1, b + q["size"][1] - 1))
    if q["cut"]:
        s.Cut(ws.Cells(a, b))
    else:
        s.Copy(d)
    return formulas(ws, 16, 16)


def mk_series(rng):
    return {"v": [rng.choice(["1", "2", "5", "1/5/2026", "1/31/2026", "", "a", "8:30", "3"]) for _ in range(rng.randint(1, 3))], "rc": rng.choice([1, 2]), "type": rng.choice([-4132, 2, 3, 4]),
            "unit": rng.choice([1, 2, 3, 4]), "step": rng.choice([1, 2, -1, 0.5, 7]), "stop": rng.choice([None, None, 20, 46100]), "trend": False,
            "block": rng.random() < .4}


def run_series(ws, q, M):
    v = q["v"]
    for i, x in enumerate(v):
        if q["rc"] == 2:
            ws.Cells(1 + i, 1).Formula = x
        else:
            ws.Cells(1, 1 + i).Formula = x
        if q["block"]:
            (ws.Cells(1 + i, 2) if q["rc"] == 2 else ws.Cells(2, 1 + i)).Formula = "4"
    k = 2 if q["block"] else 1
    r = ws.Range(ws.Cells(1, 1), ws.Cells(8, k)) if q["rc"] == 2 else ws.Range(ws.Cells(1, 1), ws.Cells(k, 8))
    r.DataSeries(q["rc"], q["type"], q["unit"], q["step"], M if q["stop"] is None else q["stop"], q["trend"])
    return formulas(ws, 9, 9)


def cells_of(address):
    """The cells of an address of several areas: Excel lists them joined down the columns first, YCGrid across."""
    import re
    for part in address.replace("$", "").split(","):
        a = re.fullmatch(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", part)
        if not a:
            yield part
            continue
        c0, r0, c1, r1 = a[1], int(a[2]), a[3] or a[1], int(a[4] or a[2])
        for c in range(ord(c0), ord(c1) + 1):
            for r in range(r0, r1 + 1):
                yield f"{chr(c)}{r}"


def mk_region(rng):
    g = [[cell(rng, ["n", "t", "", "", "f"]) for _ in range(6)] for _ in range(8)]
    return {"g": g, "at": [rng.randint(1, 8), rng.randint(1, 6)]}


def run_region(ws, q, M):
    put(ws, q["g"])
    c = ws.Cells(*q["at"])
    out = [c.CurrentRegion.Address()] + [c.End(d).Address() for d in (-4162, -4121, -4159, -4161)]
    for kind, v in ((2, 1), (2, 2), (2, 4), (2, 16), (-4123, 1), (-4123, 2), (-4123, 16), (4, None)):
        try:
            x = ws.Range("A1:F8").SpecialCells(kind, v) if v else ws.Range("A1:F8").SpecialCells(kind)
            out.append(sorted({a for a in cells_of(x.Address())}))
        except Exception:  # noqa: BLE001 - no cells
            out.append("none")
    return out


def mk_axis(rng):
    lo, span = rng.choice([0, 0, 1, 10, 95, 100, 998, -5, -100, 0.001, 1e6, 23.4, 17500]), rng.choice([0, 0.5, 1, 3, 7, 10, 25, 99, 400, 1e4, 0.002])
    v = [round(lo + span * rng.random(), rng.choice([0, 1, 2, 4])) for _ in range(rng.choice([1, 2, 4, 6]))]
    return {"v": v, "type": rng.choice([51, 51, 4, 65, -4169, 1, 57, 52, 53, 63]), "two": rng.random() < .3, "x": [round(rng.uniform(0, rng.choice([1, 10, 250])), 1) for _ in range(6)]}


def run_axis(ws, q, M):
    n = len(q["v"])
    for i, v in enumerate(q["v"]):
        ws.Cells(1 + i, 1).Value2 = q["x"][i]
        ws.Cells(1 + i, 2).Value2 = v
        if q["two"]:
            ws.Cells(1 + i, 3).Value2 = v / 2 + 1
    ws.Range("K20").Select()
    sh = ws.Shapes.AddChart2(-1, q["type"], 100, 100, 360, 216)
    ch = sh.Chart
    if q["type"] == -4169:
        ch.SetSourceData(ws.Range(ws.Cells(1, 1), ws.Cells(n, 2)), 2)
    else:
        ch.SetSourceData(ws.Range(ws.Cells(1, 2), ws.Cells(n, 3 if q["two"] else 2)), 2)
    a = ch.Axes(2)
    out = [num(a.MinimumScale), num(a.MaximumScale), num(a.MajorUnit)]
    if q["type"] == -4169:
        a = ch.Axes(1)
        out += [num(a.MinimumScale), num(a.MaximumScale), num(a.MajorUnit)]
    return out


def mk_pivot(rng):
    n = rng.randint(3, 9)
    g = [["Sym", "Side", "Qty"]] + [[rng.choice(["AAPL", "MSFT", "TSM", "aapl", "", "10", "1/5/2026"]), rng.choice(["B", "S", "S", ""]), rng.choice(["10", "20", "5", "", "a", "1.5"])] for _ in range(n)]
    return {"g": g, "rows": rng.choice([["Sym"], ["Side"], ["Sym", "Side"], []]), "col": rng.choice(["", "", "Side"]), "fn": rng.choice([-4157, -4157, -4112, -4106, -4136]),
            "layout": rng.choice([0, 1, 2])}


def run_pivot(ws, q, M):
    put(ws, q["g"])
    wb = ws.Parent
    pc = wb.PivotCaches().Create(1, ws.Range(ws.Cells(1, 1), ws.Cells(len(q["g"]), 3)))
    pt = pc.CreatePivotTable(ws.Range("E3"), "PT")
    try:
        for i, f in enumerate(q["rows"]):
            pf = pt.PivotFields(f)
            pf.Orientation = 1
            pf.Position = i + 1
        if q["col"] and q["col"] not in q["rows"]:
            pt.PivotFields(q["col"]).Orientation = 2
        pt.AddDataField(pt.PivotFields("Qty"), "V", q["fn"])
        pt.RowAxisLayout(q["layout"])
        a = pt.TableRange1
        out = [a.Address()]
        for r in range(a.Row, a.Row + a.Rows.Count):
            out.append([val(ws.Cells(r, c).Value2) for c in range(a.Column, a.Column + a.Columns.Count)])
        return [x if isinstance(x, str) else [label(y) for y in x] for x in out]
    finally:
        pt.TableRange2.Clear()


# a Chinese Excel's labels, in English
LABELS = {"\u5217\u6a19\u7c64": "Row Labels", "\u6b04\u6a19\u7c64": "Column Labels", "\u7e3d\u8a08": "Grand Total", "(\u7a7a\u767d)": "(blank)", "\u5408\u8a08": "Total"}


def label(x):
    if not isinstance(x, str):
        return x
    if x.startswith("VARIANT("):
        return "#DIV/0!"
    for k, v in LABELS.items():
        x = x.replace(k, v)
    return x


def mk_subtotal(rng):
    n = rng.randint(3, 8)
    ks = sorted(rng.choice(["A", "B", "C", ""]) for _ in range(n)) if rng.random() < .7 else [rng.choice(["A", "B"]) for _ in range(n)]
    g = [["K", "L", "V"]] + [[k, rng.choice(["x", "y"]), rng.choice(["10", "20", "5", "", "a"])] for k in ks]
    return {"g": g, "by": rng.choice([1, 1, 2]), "fn": rng.choice([-4157, -4112, -4106, -4136]), "cols": rng.choice([[3], [3], [2, 3], [1]]), "above": rng.choice([1, 1, 0])}


def run_subtotal(ws, q, M):
    put(ws, q["g"])
    r = ws.Range(ws.Cells(1, 1), ws.Cells(len(q["g"]), 3))
    r.Subtotal(q["by"], q["fn"], tuple(q["cols"]) if len(q["cols"]) > 1 else (q["cols"][0],), True, False, q["above"])
    names = [("\u7e3d\u8a08\u6700\u5927\u503c", "Grand Max"), ("\u7e3d\u8a08\u5e73\u5747\u6578", "Grand Average"), ("\u7e3d\u8a08\u5e73\u5747\u503c", "Grand Average"), ("\u7e3d\u8a08\u6578", "Grand Count"), ("\u7e3d\u8a08", "Grand Total"), ("\u6700\u5927\u503c", "Max"), ("\u6700\u5927", "Max"), ("\u5e73\u5747\u503c", "Average"), ("\u5e73\u5747", "Average"), ("\u8a08\u6578", "Count"), ("\u5408\u8a08", "Total")]

    def en(x):
        for a, b in names:
            x = x.replace(a, b)
        return x

    f = formulas(ws, len(q["g"]) * 2 + 4, 4)
    return [[en(x) for x in row] for row in f] + [int(ws.Rows(i).OutlineLevel) for i in range(1, len(f) + 1)]


def mk_names(rng):
    g = [[rng.choice(["Price", "Qty", "2024", "A1", "a b", "", "x-y", "10", "Total", "R1C1", "c"]) for _ in range(3)] for _ in range(3)]
    return {"g": g, "t": rng.random() < .6, "l": rng.random() < .6, "b": rng.random() < .2, "r": rng.random() < .2}


def run_names(ws, q, M):
    put(ws, q["g"])
    wb = ws.Parent
    # names an earlier case or section left (a run of every section once raised "The syntax of this name isn't
    # correct" in all 400 cases, each section with names alone none): the case starts without any
    for i in range(wb.Names.Count, 0, -1):
        try:
            wb.Names(i).Delete()
        except Exception:
            pass
    ws.Range("A1:C3").CreateNames(q["t"], q["l"], q["b"], q["r"])
    out = []
    for i in range(wb.Names.Count, 0, -1):
        n = wb.Names(i)
        out.append([n.Name, n.RefersTo.replace("\u5de5\u4f5c\u88681", "Sheet1")])
        n.Delete()
    return sorted(out)


def mk_scale(rng):
    return {"g": grid(rng, 6, 1), "three": rng.random() < .5, "t1": rng.choice([1, 0, 3, 5]), "t2": rng.choice([2, 0, 3, 5]), "v1": rng.choice([0, 5, 10, 20]), "v2": rng.choice([80, 90, 50])}


def run_scale(ws, q, M):
    put(ws, q["g"])
    r = ws.Range("A1:A6")
    cs = r.FormatConditions.AddColorScale(3 if q["three"] else 2)
    n = 3 if q["three"] else 2
    if q["t1"] != 1:
        cs.ColorScaleCriteria(1).Type = q["t1"]
        cs.ColorScaleCriteria(1).Value = q["v1"]
    if q["t2"] != 2:
        cs.ColorScaleCriteria(n).Type = q["t2"]
        cs.ColorScaleCriteria(n).Value = q["v2"]
    for i, c in enumerate([0x0000FF, 0x00FF00, 0xFF0000][:n]):
        cs.ColorScaleCriteria(i + 1).FormatColor.Color = c
    return [int(ws.Cells(i, 1).DisplayFormat.Interior.Color) if ws.Cells(i, 1).DisplayFormat.Interior.ColorIndex != -4142 else None for i in range(1, 7)]


def mk_advfilter(rng):
    g = [["Sym", "Qty"]] + [[rng.choice(["AAPL", "MSFT", "aapl", "AAPLX", ""]), rng.choice(["10", "20", "5", "", "a"])] for _ in range(7)]
    crit = [rng.choice([["Sym", "Qty"], ["Qty", "Sym"], ["Sym", ""], ["Qty", "Qty"]])] + [[rng.choice(["AAPL", "=\"=AAPL\"", ">5", "a*", "<>AAPL", "", "10", "="]) for _ in range(2)] for _ in range(rng.randint(1, 2))]
    return {"g": g, "c": crit, "copy": rng.random() < .5, "uniq": rng.random() < .4}


def run_advfilter(ws, q, M):
    put(ws, q["g"])
    put(ws, q["c"], 1, 5)
    n = len(q["g"])
    r, c = ws.Range(ws.Cells(1, 1), ws.Cells(n, 2)), ws.Range(ws.Cells(1, 5), ws.Cells(len(q["c"]), 6))
    if q["copy"]:
        r.AdvancedFilter(2, c, ws.Range("H1"), q["uniq"])
    else:
        r.AdvancedFilter(1, c, M, q["uniq"])
    return formulas(ws, n, 9) + [bool(ws.Rows(i).Hidden) for i in range(1, n + 1)]


def mso(ws, excel_id, yc_id, M):
    """A ribbon command over the selection."""
    if M is None:
        from yc import ui

        if not ui.command(yc_id):  # grayed: ExecuteMso raises for a command Excel grays
            raise RuntimeError(f"{yc_id} is disabled")
        if ui.state().get("dialog_text"):  # a question: its default, as Excel's with DisplayAlerts off
            from yc import _conn

            _conn.current().request("ui.input", {"script": "k:Enter|w:3"})
        return
    ws.Application.CommandBars.ExecuteMso(excel_id)


NUMFMT = ["General", "0", "0.00", "#,##0", "#,##0.00", "0%", "0.0%", "$#,##0.00", "m/d/yyyy", "h:mm", "0.00E+00", "# ?/?", "@", "0.0;-0", "0.0\" kg\"", "0.###", "#,##0_);(#,##0)"]


def en_format(f):
    """A number format as US Excel writes it (a Chinese Excel: General's own name, its color names, minus signs for
    parentheses)."""
    f = str(f).replace("G/"+"".join(map(chr, (0x901A, 0x7528, 0x683C, 0x5F0F))), "General").replace(chr(0x7D05) + chr(0x8272), "Red")
    f = f.replace('_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-')
    for d in ("", ".0", ".00", ".000", ".0000"):
        f = f.replace(f"$#,##0{d}_);[Red]($#,##0{d})", f"$#,##0{d};[Red]-$#,##0{d}")
        f = f.replace(f'_(* #,##0{d}_);_(* (#,##0{d});_(* "-"??_);_(@_)', f'_-* #,##0{d}_-;-* #,##0{d}_-;_-* "-"??_-;_-@_-')
    return f


def mk_entry(rng):
    return {"e": [[rng.choice(NUMFMT + ["m/d/yy h:mm", "mmm-yy", "$#,##0", "0.00%", "# ??/??", "##0.0E+0"]),
                   rng.choice(["5", "1.50", "1e-6", "12%", "12.5%", "$5", "$5.25", "1/5/2026", "Jan-26", "8:30", "1 1/2", "1,234", "1,234.5", "(5)", "-3", "TRUE", "abc", "-b", "+1+2", "=1+1", "=A9", "1/5/2026 8:30", "0.5", "007", "1e3"])]
                  for _ in range(6)]}


def run_entry(ws, q, M):
    out = []
    for i, (f, v) in enumerate(q["e"]):
        ws.Cells(1 + i, 1).NumberFormat = f
        ws.Cells(1 + i, 1).Formula = v
        out.append([en_format(ws.Cells(1 + i, 1).NumberFormat), str(ws.Cells(1 + i, 1).Formula)])
    return out


def mk_numcmd(rng):
    return {"v": [rng.choice(["1", "1.5", "0.333", "1234.5", "-2.25", "12%", "$5", "0", "abc", "1e-6", "=1/3", "100", ""]) for _ in range(3)], "f": [rng.choice(NUMFMT + ["", "", ""]) for _ in range(3)],
            "cmd": [rng.choice(["inc", "inc", "dec", "dec", "pct", "comma"]) for _ in range(rng.randint(1, 4))], "sel": rng.choice(["A1", "A1:A3", "A2:A3"])}


def run_numcmd(ws, q, M):
    for i in range(3):
        if q["f"][i]:
            ws.Cells(1 + i, 1).NumberFormat = q["f"][i]
        if q["v"][i]:
            ws.Cells(1 + i, 1).Formula = q["v"][i]
    ws.Range(q["sel"]).Select()
    for c in q["cmd"]:
        mso(ws, {"inc": "DecimalsIncrease", "dec": "DecimalsDecrease", "pct": "PercentStyle", "comma": "CommaStyle"}[c],
            {"inc": "DecimalIncrease", "dec": "DecimalDecrease", "pct": "PercentStyle", "comma": "CommaStyle"}[c], M)
    return [en_format(ws.Cells(i, 1).NumberFormat) for i in range(1, 4)]


def mk_flash(rng):
    first, last = ["Ann", "Bob", "Carl", "Dee", "Eve"], ["Lee", "Wang", "Chen", "Ng", "Smith"]
    kind = rng.randrange(6)
    rows = []
    for i in range(5):
        f, l, n = rng.choice(first), rng.choice(last), rng.randint(1, 999)
        rows.append([[f"{f} {l}", f], [f"{f} {l}", l], [f"{f} {l}", f"{l}, {f}"], [f"{l}-{n:03d}", f"{n:03d}"], [f"{f.lower()}.{l.lower()}@x.com", f], [f"2026/{1 + i}/{n % 28 + 1:02d} {f}", f]][kind])
    return {"g": rows, "ex": rng.choice([1, 1, 2])}


def run_flash(ws, q, M):
    for i, (a, b) in enumerate(q["g"]):
        ws.Cells(1 + i, 1).Value2 = a
        if i < q["ex"]:
            ws.Cells(1 + i, 2).NumberFormat = "@"
            ws.Cells(1 + i, 2).Value2 = b
    ws.Range(f"B{q['ex'] + 1}").Select()
    if M is None:
        mso(ws, "FlashFill", "FlashFill", M)
    else:
        ws.Range(ws.Cells(q["ex"] + 1, 2), ws.Cells(5, 2)).FlashFill()
    return formulas(ws, 6, 2)


def mk_addr(rng):
    c = lambda: rng.choice(["A1", "b2", "$C$3", "D$4", "E5", "XFD1"])  # noqa: E731
    k = rng.randrange(9)
    return {"t": [f"{c()}:{c()}", f"{c()},{c()}", f"{c()}:{c()} {c()}:{c()}", "B:D", "3:5", f"{c()}:{c()}:{c()}", f"{c()},B:B", "C:A", f"({c()},{c()})"][k], "op": rng.choice(["", "", "offset", "resize", "entirerow", "cells", "union", "rows", "end"]),
            "n": [rng.randint(-1, 3), rng.randint(-1, 3)]}


def run_addr(ws, q, M):
    r = ws.Range(q["t"])
    a, b = q["n"]
    o = q["op"]
    if o == "offset":
        r = r.Offset(a, b)
    elif o == "resize":
        r = r.Resize(a, b)
    elif o == "entirerow":
        r = r.EntireRow
    elif o == "cells":
        r = r.Cells(a, b)
    elif o == "union":
        r = ws.Application.Union(r, ws.Range("B2:B3"))
    elif o == "rows":
        r = r.Rows(a)
    elif o == "end":
        r = r.Cells(1, 1).End(-4121)
    return [r.Address(), r.Address(False, False), int(r.Areas.Count), int(r.Row), int(r.Column)]


def mk_dates(rng):
    return {"f": rng.choice(["DATE", "EDATE", "EOMONTH", "WORKDAY", "NETWORKDAYS", "DATEDIF", "WEEKNUM", "YEARFRAC", "TEXT"]), "a": [rng.randint(1890, 2100), rng.randint(-3, 15), rng.randint(-5, 40)], "k": rng.randint(-400, 400),
            "t": rng.choice(["yyyy-mm-dd", "dddd", "mmm d", "m/d/yy h:mm AM/PM", "[h]:mm", "q", "0.00", "ddd", "e"])}


def run_dates(ws, q, M):
    y, m, d = q["a"]
    base = f"DATE({y},{m},{d})"
    k = q["k"]
    f = {"DATE": base, "EDATE": f"EDATE({base},{k})", "EOMONTH": f"EOMONTH({base},{k % 30})", "WORKDAY": f"WORKDAY({base},{k})", "NETWORKDAYS": f"NETWORKDAYS({base},{base}+{k})",
         "DATEDIF": f"DATEDIF({base},{base}+{abs(k)},\"ym\")", "WEEKNUM": f"WEEKNUM({base},{[1, 2, 11, 15, 21][k % 5]})", "YEARFRAC": f"YEARFRAC({base},{base}+{k},{k % 5})", "TEXT": f"TEXT({base}+{abs(k) / 800},\"{q['t']}\")"}[q["f"]]
    ws.Range("A1").Formula = "=" + f
    v = ws.Range("A1").Value2
    if hasattr(v, "vt") or type(v).__name__ == "XlError":
        return [ws.Range("A1").Text]  # an error value
    return [num(v) if not isinstance(v, (str, type(None))) and not hasattr(v, "_") else str(v)]


def mk_sortlist(rng):
    return {"v": [rng.choice(["Mon", "Wed", "Fri", "Sun", "Tue", "Jan", "Mar", "a10", "a2", "A2", "z", "10", "9", "TRUE", "", "#N/A", "_x", "-b", "b-c", "bc", "b c", "\u4e2d", "\u5317"]) for _ in range(8)], "o": rng.choice([1, 2]), "case": rng.choice([False, True]), "list": rng.choice([1, 1, 2, 4])}


def run_sortlist(ws, q, M):
    for i, v in enumerate(q["v"]):
        if v:
            ws.Cells(1 + i, 1).Formula = "=NA()" if v == "#N/A" else v
    # every argument given: Excel keeps a left-out Orientation from the call before (a sort section's by rows left this
    # column unsorted in all 300 cases of a run of every section, data_diff seed 906)
    ws.Range("A1:A8").Sort(ws.Range("A1"), q["o"], M, M, M, M, M, 2, q["list"], q["case"], 1)
    return [x[0] for x in formulas(ws, 8, 1)]


# ribbon commands over a selection: Excel's name, YCGrid's
CMDS = {
    "Bold": "Bold", "Italic": "Italic", "Underline": "Underline", "UnderlineDouble": "UnderlineDouble", "Strikethrough": "Strikethrough",
    "BordersAll": "BorderAll", "BorderOutside": "BorderOutside", "BorderNone": "BorderNone", "BorderBottomNoToggle": "BorderBottom",
    "BorderTopNoToggle": "BorderTop", "BorderLeftNoToggle": "BorderLeft", "BorderRightNoToggle": "BorderRight", "BorderThickOutside": "BorderThickOutside",
    "BorderDoubleBottom": "BorderDoubleBottom", "BorderThickBottom": "BorderThickBottom", "BorderTopAndBottom": "BorderTopBottom",
    "BorderTopAndThickBottom": "BorderTopThickBottom", "BorderTopAndDoubleBottom": "BorderTopDoubleBottom",
    "AlignLeft": "AlignLeft", "AlignCenter": "AlignCenter", "AlignRight": "AlignRight", "AlignTopExcel": "AlignTop", "AlignMiddleExcel": "AlignMiddle",
    "AlignBottomExcel": "AlignBottom", "WrapText": "WrapText", "IndentIncreaseExcel": "IndentIncrease", "IndentDecreaseExcel": "IndentDecrease",
    "MergeCenter": "MergeCenter", "MergeCellsAcross": "MergeAcross", "MergeCells": "MergeCells", "UnmergeCells": "UnmergeCells",
    "FontSizeIncrease": "FontSizeIncrease", "FontSizeDecrease": "FontSizeDecrease", "PercentStyle": "PercentStyle", "CommaStyle": "CommaStyle",
    "DecimalsIncrease": "DecimalIncrease", "DecimalsDecrease": "DecimalDecrease", "SheetRowsInsert": "InsertRows", "SheetColumnsInsert": "InsertColumns",
    "SheetRowsDelete": "DeleteRows", "SheetColumnsDelete": "DeleteColumns", "FillDown": "FillDown", "FillRight": "FillRight", "FillUp": "FillUp", "FillLeft": "FillLeft",
    "RowsHide": "HideRows", "ColumnsHide": "HideColumns", "RowsUnhide": "UnhideRows", "ColumnsUnhide": "UnhideColumns",
}
# the ribbon's toggles: through ExecuteMso a hidden Excel follows the ribbon's last drawn state, which nothing redraws
# there, not the selection (a second Center kept a cell centered, data_diff seed 906): they are measured by keys
# (key_diff), never drawn here. The cases kept from before still replay through CMDS
TOGGLES = {"Bold", "Italic", "Underline", "UnderlineDouble", "Strikethrough", "AlignLeft", "AlignCenter", "AlignRight", "AlignTopExcel",
           "AlignMiddleExcel", "AlignBottomExcel", "WrapText", "MergeCenter"}
CMD_DRAWN = [c for c in CMDS if c not in TOGGLES]
CMD_FORMAT = [c for c in CMD_DRAWN if not c.startswith(("Sheet", "Fill", "Rows", "Columns"))]


def mk_cmd(rng):
    state = rng.choice(["list", "list", "merged", "table", "filter", "fmt"])
    n = rng.randint(1, 4)
    steps = []
    # (in a table the ribbon's Delete Sheet Rows / Columns open a question ExecuteMso waits on: the probe hung)
    drawn = [c for c in CMD_DRAWN if state != "table" or not c.endswith("Delete")]
    for _ in range(n):
        c = rng.choice(drawn if rng.random() < 0.5 else CMD_FORMAT)
        sels = ["B2", "B2:C4", "A1:D6", "C3", "B2:B5", "A3:D3", "E5:F6", "B3:C4", "A1:D1", "B2,D4", "A1:A2,C1:C2"]
        steps.append([rng.choice(sels if "erge" in c else sels + ["2:3", "B:C"]), c])  # (Excel merges or unmerges a million rows for minutes)
    return {"state": state, "steps": steps}


def run_cmd(ws, q, M):
    for i, row in enumerate([["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, "=B2*C2"], ["MSFT", 20, 2.25, "=B3*C3"], ["TSMC", 30, 3, "=B4*C4"], ["NVDA", 40, 4.75, "=B5*C5"], ["AMZN", 50, 5, "=B6*C6"]]):
        for j, v in enumerate(row):
            ws.Cells(1 + i, 1 + j).Formula = v
    ws.Cells.EntireColumn.Hidden = False
    area = ws.Range("A1:P20")
    area.Font.Size = 11
    area.VerticalAlignment = -4107
    area.ColumnWidth = 12
    st = q["state"]
    if st == "merged":
        ws.Range("B3:C4").Merge()
    elif st == "table":
        ws.ListObjects.Add(1, ws.Range("A1:D6"), M, 1)
    elif st == "filter":
        ws.Range("A1:D6").AutoFilter(2, ">15")
    elif st == "fmt":
        ws.Range("B2:C3").Font.Bold = True
        ws.Range("B2").HorizontalAlignment = -4108
        ws.Range("C2:D4").NumberFormat = "0.0%"
        ws.Range("A1:D1").Borders(9).LineStyle = 1
        ws.Range("C4").IndentLevel = 1
    for sel, c in q["steps"]:
        # a border command over exactly the table's range does nothing through ExecuteMso in a hidden Excel, where a
        # person's click draws the lines (A1:D5 or A1:E6 work there too): a probe limit, skipped on both sides
        # (data_diff seed 930)
        if st == "table" and sel == "A1:D6" and c.startswith("Border"):
            continue
        ws.Range(sel).Select()
        mso(ws, c, CMDS[c], M)
    out = []
    for i in range(1, 9):
        for j in range(1, 8):
            x = ws.Cells(i, j)
            b = [int(x.Borders(k).LineStyle or 0) if x.Borders(k).LineStyle != -4142 else 0 for k in (7, 8, 9, 10)]
            w = [int(x.Borders(k).Weight) if b[n] else 0 for n, k in enumerate((7, 8, 9, 10))]
            f = x.Formula
            f = formula_text(f) if "formula_text" in globals() else str(f if f is not None else "")
            out.append(f"{x.Address(False, False) if M is None else 'ABCDEFGH'[j - 1] + str(i)} {f}|{en_format(x.NumberFormat)}|{int(bool(x.Font.Bold))}{int(bool(x.Font.Italic))}{int(bool(x.Font.Strikethrough))} u{x.Font.Underline} s{num(x.Font.Size)}"
                       f"|h{x.HorizontalAlignment} v{x.VerticalAlignment} w{int(bool(x.WrapText))} i{x.IndentLevel} o{x.Orientation}|{b}{w}|{int(bool(x.MergeCells))}")
    plain = "|General|000 u-4142 s11.0|h1 v-4107 w0 i0 o-4128|[0, 0, 0, 0][0, 0, 0, 0]|0"
    out = [x.replace(plain, "") for x in out]
    out.append("rows " + ",".join(str(i) for i in range(1, 9) if ws.Rows(i).Hidden))
    out.append("cols " + ",".join(str(i) for i in range(1, 8) if ws.Columns(i).Hidden))
    return out


SECTIONS = {n[3:]: (globals()[n], globals()["run_" + n[3:]]) for n in list(globals()) if n.startswith("mk_")}


def cases_of(section, seed, count):
    return [SECTIONS[section][0](random.Random(f"{section}/{seed}/{i}")) for i in range(count)]


HANG_SECONDS = 120  # a case Excel spends longer on (a question ExecuteMso waits on, minutes over whole lines) is hung


def excel_pid(hwnd):
    import ctypes

    pid = ctypes.c_ulong()
    ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(hwnd), ctypes.byref(pid))
    return pid.value


def run(side, out, args):
    xl = proc = None
    hwnd = 0
    if side == "excel":
        sys.path.insert(0, args.comtypes)
        import comtypes.client
        en_us_dispatch()
        from comtypes.automation import VARIANT

        missing = VARIANT.missing

        def start():
            x = comtypes.client.CreateObject("Excel.Application", dynamic=True)
            x.DisplayAlerts = False
            x.EnableAnimations = False
            w = x.Workbooks.Add()
            return x, w, w.Worksheets(1), int(x.Hwnd)

        xl, wb, ws, hwnd = start()
    else:
        import yc
        from yc import excel

        os.environ.setdefault("YCGRID_EXE", os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(sys.executable)))), "ycgrid.exe"))
        proc = yc.launch(hidden=True, lang="en")
        missing = None
        ws = excel.ActiveSheet
    res = {}
    try:
        given = None
        if args.queries:  # cases written by hand: {section: [case, ...]}, to measure one layout
            with open(args.queries, encoding="utf-8") as fh:
                given = json.load(fh)
        for section in (list(given) if given else args.sections):
            rec = []
            for q in given[section] if given else cases_of(section, args.seed, args.cases):
                if xl is None:
                    rec.append({"q": q, "r": one(ws, section, q, missing)})
                    continue
                # a watchdog ends an Excel that answers nothing, and the cases go on in a new one: a question
                # ExecuteMso waited on hung a whole run's Excel side for an hour (data_diff seed 908, cmd section)
                import threading

                fired = []
                pid = excel_pid(hwnd)
                timer = threading.Timer(HANG_SECONDS, lambda: (fired.append(1), os.system(f"taskkill /F /PID {pid} >nul 2>nul")))
                timer.start()
                try:
                    r = one(ws, section, q, missing)
                except Exception as e:  # noqa: BLE001
                    if not fired:
                        raise
                    r = {"error": str(e)[:100]}
                timer.cancel()
                if fired:
                    print("hung:", section, json.dumps(q)[:200], flush=True)
                    r = {"hung": True}
                    xl, wb, ws, hwnd = start()
                rec.append({"q": q, "r": r})
            res[section] = rec
            print(section, len(rec), flush=True)
            with open(out, "w", encoding="utf-8") as fh:
                json.dump(res, fh, default=str)
    finally:
        if xl is not None:
            try:
                wb.Close(False)
                xl.Quit()
            except Exception:  # noqa: BLE001
                os.system(f"taskkill /F /PID {excel_pid(hwnd)} >nul 2>nul")
        elif proc is not None:
            proc.terminate()


PART_BYTES = 15_000_000  # a fixture past this goes on in another file (check_boundary reports a tracked file past 20 MB)


def fixture_parts(out):
    """The files of a fixture, in order: OUT, then OUT_2, OUT_3... (each kept under PART_BYTES)."""
    stem, ext = os.path.splitext(out)
    parts, n = [out], 2
    while os.path.exists(f"{stem}_{n}{ext}"):
        parts.append(f"{stem}_{n}{ext}")
        n += 1
    return parts


def load_fixture(out):
    """[(path, cases)] of every file of the fixture."""
    got = []
    for path in fixture_parts(out):
        if os.path.exists(path):
            with open(path, encoding="utf-8") as fh:
                got.append((path, json.load(fh)))
    return got


def fixture(out, files):
    """Measured cases for tests.test_excel_data: section, case, Excel's result. `known` marks those YCGrid doesn't match
    (or a regional setting decides); written by the test run with YC_DATA_MARK=1. The cases already in the fixture stay,
    with their marks: the new ones are added after them (key_diff's fixture once threw 4,009 measured cases away), in
    its last file, or a new one once that holds PART_BYTES."""
    parts = load_fixture(out) or [(out, [])]
    seen = {c["section"] + json.dumps(c["q"]) for _, cases in parts for c in cases}
    new = []
    for f in files:
        with open(f, encoding="utf-8") as fh:
            data = json.load(fh)
        for section, rec in data.items():
            for x in rec:
                key = section + json.dumps(x["q"])
                if key in seen or (isinstance(x["r"], dict) and x["r"].get("hung")):
                    continue
                seen.add(key)
                new.append({"section": section, "q": x["q"], "r": {"error": ""} if isinstance(x["r"], dict) else x["r"]})
    path, cases = parts[-1]
    size = sum(len(json.dumps(c, ensure_ascii=True, separators=(",", ":"))) + 2 for c in cases)
    stem, ext = os.path.splitext(out)
    for c in new:
        n = len(json.dumps(c, ensure_ascii=True, separators=(",", ":"))) + 2
        if cases and size + n > PART_BYTES:
            save_cases(path, cases)
            path, cases, size = f"{stem}_{len(parts) + 1}{ext}", [], 0
            parts.append((path, cases))
        cases.append(c)
        size += n
    save_cases(path, cases)
    print(sum(len(c) for _, c in parts), "cases")


def save_cases(out, cases):
    with open(out, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("[\n" + ",\n".join(json.dumps(c, ensure_ascii=True, separators=(",", ":")) for c in cases) + "\n]\n")


def reset(ws):
    if ws.AutoFilterMode:
        ws.AutoFilterMode = False
    if ws.FilterMode:
        ws.ShowAllData()
    ws.Cells.ClearOutline()
    ws.Cells.Clear()
    ws.Cells.EntireRow.Hidden = False
    # and the columns: a command case (Hide Columns over E5:F6) left E:F hidden, and the region cases replayed after it
    # in a shard of tests.test_excel_data went from E3 past them to XFD3 (measured in another order, Excel never met it)
    ws.Cells.EntireColumn.Hidden = False
    # and the widths a case's format widened: Increase Decimal on General reads what the column shows, and a case after
    # one that widened column A gave 8 decimals instead of 6 (seed 926's case 36805 gave 6, 8 or 9 replayed three times)
    ws.Columns("A:J").Delete()
    # and the rows' heights: a bigger font merged over A1:D6 leaves rows 1:6 taller and used after Cells.Clear (Excel 16
    # as YCGrid, measured 2026-12-08), each Subtotal after it inserts rows that take that height, and a block grown to
    # 159 rows reached the blank rows the filter cases test (data_diff seed 930 in tests.test_excel_data's shard 2)
    ws.Rows("1:1000").Delete()
    # and Excel works its used range out again only when it is read: a case after one that wrote column F or row 8 found
    # blanks in F1:F8 or A8:F8 through SpecialCells (seed 929's region cases differed in a run and matched alone)
    ws.UsedRange
    # a YCGrid sheet a case grew past 1,048,576 rows (a spill, an insertion over the last row) keeps its rows when cleared:
    # End(xlDown) in the cases after it went to row 2,097,152 (seed 904's fixture replay)
    # Rows of a height of their own out there are used, as Excel's on a sheet without cells: they go with their rows first
    if type(ws).__module__.startswith("yc") and ws.RowLimit > 1048576:
        ws.Rows(f"1048577:{ws.RowLimit}").Delete()
        ws.RowLimit = 1048576


def one(ws, section, q, missing):
    """One case on a sheet cleared first: its result, or {"error": text}."""
    if os.environ.get("YC_DATA_DIFF_LOG"):
        print(section, q, flush=True)  # (the case a hung Excel waits in)
    reset(ws)
    try:
        r = SECTIONS[section][1](ws, q, missing)
    except Exception as e:  # noqa: BLE001 - a refusal is a result
        r = {"error": str(e)[:160]}
    for k in range(ws.ListObjects.Count, 0, -1):
        ws.ListObjects(k).Delete()
    for k in range(ws.Shapes.Count, 0, -1):
        ws.Shapes(k).Delete()
    return r


def same(a, b):
    if isinstance(a, dict) and isinstance(b, dict):
        return "error" in a and "error" in b
    return a == b


def compare(a, b, limit, width):
    ea, yb = (json.load(open(p, encoding="utf-8")) for p in (a, b))
    for section in ea:
        if section not in yb:
            continue
        hung = lambda r: isinstance(r, dict) and r.get("hung")  # noqa: E731 (a case Excel hung on: not measured)
        diff = [(x["q"], x["r"], y["r"]) for x, y in zip(ea[section], yb[section]) if not hung(x["r"]) and not same(x["r"], y["r"])]
        print(f"== {section}: {len(diff)} of {len(ea[section])} differ")
        for q, x, y in diff[:limit]:
            print("  ", json.dumps(q, ensure_ascii=False)[:width])
            if isinstance(x, list) and isinstance(y, list) and len(x) == len(y):
                for i, (u, v) in enumerate(zip(x, y)):
                    if u != v:
                        print("      ", i, "excel", json.dumps(u, ensure_ascii=False)[:width], "yc", json.dumps(v, ensure_ascii=False)[:width])
            else:
                print("       excel", json.dumps(x, ensure_ascii=False)[:width], "\n       yc   ", json.dumps(y, ensure_ascii=False)[:width])



def en_us_dispatch():
    """comtypes' dynamic dispatch in en-US (LCID 0x409), as macros are written: with its default LCID 0 a Taiwan Excel
    reads and writes NumberFormat in its own codes, and m/d/yyyy or h:mm set that way is a custom code there, not US
    Excel's built-in (feature walk f7-1, measured 2026-12-10)."""
    import comtypes.automation as ca

    if getattr(ca.IDispatch.Invoke, "_en_us", False):
        return
    plain_invoke = ca.IDispatch.Invoke

    def invoke(self, dispid, *args, **kw):
        kw.setdefault("_lcid", 0x409)
        return plain_invoke(self, dispid, *args, **kw)

    def invoke_lazy(self, memid, invkind, lcid, *args):  # (lazybind's properties and methods: their LCID is 0)
        return plain_lazy(self, memid, invkind, lcid or 0x409, *args)

    plain_lazy = ca.IDispatch._invoke
    invoke._en_us = True
    ca.IDispatch.Invoke = invoke
    ca.IDispatch._invoke = invoke_lazy


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("side", choices=("excel", "ycgrid", "compare", "fixture"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--sections", default=",".join(SECTIONS))
    ap.add_argument("--seed", default="1")
    ap.add_argument("--cases", type=int, default=60)
    ap.add_argument("--comtypes", default="")
    ap.add_argument("--limit", type=int, default=12)
    ap.add_argument("--width", type=int, default=200)
    ap.add_argument("--queries", default="", help="a JSON file of cases by section ({\"chart\": [{...}]}) instead of random ones")
    args = ap.parse_args()
    args.sections = args.sections.split(",")
    if args.side == "compare":
        compare(args.files[0], args.files[1], args.limit, args.width)
    elif args.side == "fixture":
        fixture(args.files[0], args.files[1:])
    else:
        run(args.side, args.files[0], args)


if __name__ == "__main__":
    main()
