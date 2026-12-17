# SPDX-License-Identifier: Apache-2.0
r"""AutoSum over a selection whose total column mixes numbers, texts, blanks, references and SUMs (subtotals of their own
column or of another, of several areas, of a row), in a hidden Excel of the script's own (CommandBars.ExecuteMso) and in a
hidden YCGrid (ui.command), compared cell by cell.

  autosum_diff.py excel OUT [--seed S --layouts N | --single] --comtypes DIR
  autosum_diff.py ycgrid OUT [--seed S --layouts N | --single]
  autosum_diff.py compare EXCEL YCGRID
  autosum_diff.py fixture tests/data/excel_autosum_measured.json EXCEL [YCGRID]   (adds; YCGRID marks what differs "known")

A layout is the kinds of D2:D6 under the header row A1:D1, with numbers in B2:C6; --single puts one cell of each kind at
each place in a column of numbers. A one-cell AutoSum opens the cell editor, which COM can't read: the selections here
all hold several cells. tests.test_excel_autosum replays the fixture."""
import argparse
import ctypes
import json
import os
import random
import sys
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
KINDS = {
    "n": lambda r: str(r * 10),
    "t": lambda r: "x",
    "ref": lambda r: f"=C{r}",
    "own": lambda r: f"=SUM(D2:D{r - 1})" if r > 2 else "=SUM(C2)",
    "oth": lambda r: "=SUM(B2:B4)",
    "two": lambda r: f"=SUM(D{r - 1},C{r})" if r > 2 else "=SUM(C2,C3)",
    "twoo": lambda r: "=SUM(B2,C3)",
    "row": lambda r: f"=SUM(B{r}:C{r})",
    "e": lambda r: "",
}
SELS = ["D1:D7", "D2:D7", "C1:D7", "C2:D7", "B1:D7"]
READ = [c + str(r) for r in range(1, 10) for c in "ABCDEFG"]


def layouts(seed, n, single):
    if single:
        out = []
        for k in ["t", "e", "ref", "own", "oth", "two", "twoo", "row"]:
            for pos in range(5):
                lay = ["n"] * 5
                lay[pos] = k
                out.append(lay)
        return out
    rng = random.Random(seed)
    return [[rng.choice(list(KINDS)) for _ in range(5)] for _ in range(n)]


def cells(lay):
    out = {"A1": "Name", "B1": "Qty", "C1": "Price", "D1": "Total"}
    for r in range(2, 7):
        out[f"B{r}"], out[f"C{r}"] = str(r), str(r + 0.5)
        v = KINDS[lay[r - 2]](r)
        if v:
            out[f"D{r}"] = v
    return out


def excel(cases, out, comtypes_dir):
    if comtypes_dir:
        sys.path.insert(0, comtypes_dir)
    import comtypes.client
    xl = comtypes.client.CreateObject("Excel.Application", dynamic=True)
    pid = ctypes.c_ulong()
    ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(xl.Hwnd), ctypes.byref(pid))
    res = []
    try:
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Add()
        for lay, sel in cases:
            old = wb.ActiveSheet
            ws = wb.Worksheets.Add()  # a sheet of its own: the used range of the case before stays on a cleared one
            old.Delete()
            base = cells(lay)
            for a, v in base.items():
                ws.Range(a).Formula = v
            ws.Range(sel).Select()
            xl.CommandBars.ExecuteMso("AutoSum")
            time.sleep(0.05)
            got = {a: ws.Range(a).Formula for a in READ}
            res.append({"lay": lay, "sel": sel, "got": {k: v for k, v in got.items() if v and k not in base}, "after": xl.Selection.Address(False, False)})
        wb.Close(False)
        xl.Quit()
    finally:
        del xl
        time.sleep(2)
        os.system(f"taskkill /F /PID {pid.value} >nul 2>&1")  # this script's own Excel only
    with open(out, "w", encoding="utf-8") as fh:
        json.dump(res, fh, indent=0)


def replay(lay, sel):
    """One case in the YCGrid connected: the cells AutoSum wrote and the selection after it."""
    from yc import excel as X, ui
    ws = X.ActiveSheet
    ws.Cells.Clear()
    base = cells(lay)
    for a, v in base.items():
        ws.Range(a).Formula = v
    ws.Range(sel).Select()
    ui.command("AutoSum")
    ui.state()
    got = {a: ws.Range(a).Formula for a in READ}
    return {"got": {k: v for k, v in got.items() if v and k not in base}, "after": X.Selection.Address(False, False)}


def ycgrid(cases, out, exe):
    sys.path.insert(0, os.path.join(ROOT, "python"))
    import yc
    proc = yc.launch(hidden=True, exe=exe, lang="en")
    res = []
    try:
        for lay, sel in cases:
            res.append({"lay": lay, "sel": sel, **replay(lay, sel)})
    finally:
        proc.kill()
    with open(out, "w", encoding="utf-8") as fh:
        json.dump(res, fh, indent=0)


def load(path):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def compare(e, y):
    bad = [(a, b) for a, b in zip(load(e), load(y)) if a["got"] != b["got"]]
    for a, b in bad:
        print(a["sel"], " ".join(f"{k:4}" for k in a["lay"]), "excel", a["got"], "yc", b["got"])
    print(len(bad), "differ")


def fixture(out, e, y):
    cases = load(out) if os.path.exists(out) else []
    seen = {(tuple(c["lay"]), c["sel"]) for c in cases}
    ys = {(tuple(b["lay"]), b["sel"]): b for b in load(y)} if y else {}
    for a in load(e):
        key = (tuple(a["lay"]), a["sel"])
        if key in seen:
            continue
        seen.add(key)
        c = {"lay": a["lay"], "sel": a["sel"], "got": a["got"]}
        if key in ys and ys[key]["got"] != a["got"]:
            c["known"] = True
        cases.append(c)
    with open(out, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("[\n" + ",\n".join(json.dumps(c, ensure_ascii=False) for c in cases) + "\n]\n")
    print(len(cases), "cases,", sum(1 for c in cases if c.get("known")), "known")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("what", choices=("excel", "ycgrid", "compare", "fixture"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--layouts", type=int, default=40)
    ap.add_argument("--single", action="store_true", help="one cell of each kind at each place in a column of numbers")
    ap.add_argument("--comtypes", default="")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    a = ap.parse_args()
    if a.what == "compare":
        compare(a.files[0], a.files[1])
    elif a.what == "fixture":
        fixture(a.files[0], a.files[1], a.files[2] if len(a.files) > 2 else None)
    else:
        sels = ["D1:D7", "C1:D7"] if a.single else SELS
        cases = [(lay, sel) for lay in layouts(a.seed, a.layouts, a.single) for sel in sels]
        if a.what == "excel":
            excel(cases, a.files[0], a.comtypes)
        else:
            ycgrid(cases, a.files[0], a.exe)


if __name__ == "__main__":
    main()
