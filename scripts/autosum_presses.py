# SPDX-License-Identifier: Apache-2.0
r"""The AutoSum button's functions pressed one after another (Sum, then Average, then Max; Average twice), in a hidden Excel
of the script's own (CommandBars.ExecuteMso) and in a hidden YCGrid (ui.command).

  autosum_presses.py excel OUT --comtypes DIR [--part K/N]
  autosum_presses.py ycgrid OUT [--part K/N]
  autosum_presses.py compare EXCEL YCGRID
  autosum_presses.py fixture tests/data/excel_autosum_presses_measured.json EXCEL... [--ycgrid YCGRID...]

The sheets are a list, the list with a column of formulas, that one filtered and that one as a table; a press selects the same cells again,
keeps the selection the press before left, or goes on to the cells under (beside) the totals. One cell's proposal is ended
with Enter, as a person does. --part K/N takes a part of the cases, so several run side by side (Excel needs about a second
a case). `fixture` writes the file anew from every part given; --ycgrid marks what differs "known".
tests.test_excel_autosum replays it."""
import argparse
import ctypes
import json
import os
import sys
import threading
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
# the button's functions: Excel's command, YCGrid's
FUNCTIONS = {"S": ("AutoSum", "AutoSum"), "A": ("AutoSumAverage", "AutoAverage"), "C": ("AutoSumCount", "AutoCount"),
             "X": ("AutoSumMax", "AutoMax"), "N": ("AutoSumMin", "AutoMin")}
PRESSES = ["SA", "AS", "SAX", "SS", "AA", "SC", "CXN", "SAS"]
READ = "A1:I12"


def all_cases():
    out = []
    for sheet in ("plain", "calc", "filter"):
        for seq in PRESSES:
            for sel in ("B2:D6", "B2:B6", "B2:D2", "B2:E6"):
                out.append((sheet, [[f, sel] for f in seq]))
                out.append((sheet, [[f, sel if i == 0 else None] for i, f in enumerate(seq)]))
            out.append((sheet, [[f, f"B{7 + i}"] for i, f in enumerate(seq)]))
            out.append((sheet, [[f, f"{'EFG'[i]}2"] for i, f in enumerate(seq)]))
            out.append((sheet, [[f, f"B{7 + i}:D{7 + i}"] for i, f in enumerate(seq)]))
            out.append((sheet, [[f, f"B2:D{7 + i}"] for i, f in enumerate(seq)]))
    # each function by itself under a table's columns, one and several, and in its data
    out += [("table", [[f, sel]]) for f in FUNCTIONS for sel in ("B7", "D7", "A7", "B7:D7", "A2:D7", "B4", "B3:C4")]
    return out


def fill(ws, sheet):
    """A1:D6: a label, a quantity, a price and a total (numbers on "plain", else formulas; "filter" hides row 2)."""
    rows = [["Name", "Qty", "Price", "Total"]]
    for r, name in enumerate(("AAPL", "MSFT", "TSMC", "NVDA", "AMZN"), 2):
        rows.append([name, str(r * 10), str(r + 0.25), str(r * 3) if sheet == "plain" else f"=B{r}*C{r}"])
    base = {}
    for r, row in enumerate(rows, 1):
        for c, v in zip("ABCD", row):
            ws.Range(f"{c}{r}").Formula = base[f"{c}{r}"] = v
    if sheet == "filter":
        ws.Range("A1:D6").AutoFilter(2, ">25")
    if sheet == "table":
        ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1).Name = "Tbl"
    return base


def result(ws, app, base):
    got = {}
    for r, row in enumerate(ws.Range(READ).Formula, 1):
        for c, v in zip("ABCDEFGHI", row):
            if v not in ("", None) and base.get(f"{c}{r}") != str(v):
                got[f"{c}{r}"] = str(v)
    return {"got": got, "after": app.Selection.Address(False, False)}


def excel(cases, comtypes_dir):
    if comtypes_dir:
        sys.path.insert(0, comtypes_dir)
    import comtypes.client
    from key_diff import Keys
    xl = comtypes.client.CreateObject("Excel.Application", dynamic=True)
    pid = ctypes.c_ulong()
    ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(xl.Hwnd), ctypes.byref(pid))
    kill = f"taskkill /F /PID {pid.value} >nul 2>&1"  # this script's own Excel only
    kept = {n: getattr(xl, n) for n in ("DisplayFormulaAutoComplete", "DisplayFunctionToolTips", "EnableAnimations")}
    watchdog = threading.Timer(60 + 3 * len(cases), lambda: os.system(kill))
    watchdog.daemon = True
    watchdog.start()
    out = []
    try:
        xl.DisplayAlerts = False
        for n in kept:
            setattr(xl, n, False)
        wb = xl.Workbooks.Add()
        keys = Keys(xl, xl.Hwnd)
        for sheet, steps in cases:
            old = wb.ActiveSheet
            ws = wb.Worksheets.Add()  # a sheet of its own: the used range of the case before stays on a cleared one
            old.Delete()
            base, rec = fill(ws, sheet), []
            for f, sel in steps:
                if sel:
                    ws.Range(sel).Select()
                xl.CommandBars.ExecuteMso(FUNCTIONS[f][0])
                time.sleep(0.05)
                if not keys.ready(5):  # one cell: its proposal is in the editor
                    keys.chord(0x0D)
                    time.sleep(0.03)
                    if not keys.ready(20):
                        raise RuntimeError(f"Excel still edits after Enter: {sheet} {steps}")
                rec.append(result(ws, xl, base))
            out.append({"sheet": sheet, "steps": steps, "rec": rec})
        for n, v in kept.items():
            setattr(xl, n, v)
        wb.Close(False)
        xl.Quit()
    finally:
        watchdog.cancel()
        del xl
        time.sleep(1)
        os.system(kill)
    return out


def replay(sheet, steps):
    """One case in the YCGrid connected: the cells and the selection after each press."""
    from yc import excel as X, ui
    ws = X.ActiveSheet
    ws.AutoFilterMode = False
    for lo in list(ws.ListObjects):
        lo.Delete()
    ws.Cells.Clear()
    ws.Rows("1:20").Hidden = False
    base, rec = fill(ws, sheet), []
    for f, sel in steps:
        if sel:
            ws.Range(sel).Select()
        ui.command(FUNCTIONS[f][1])
        if ui.state().get("edit"):
            ui._rq("ui.input", script="k:Enter|w:3")
        rec.append(result(ws, X, base))
    return rec


def ycgrid(cases, exe):
    sys.path.insert(0, os.path.join(ROOT, "python"))
    import yc
    proc = yc.launch(hidden=True, exe=exe, lang="en")
    try:
        yc.connect(target=proc.pid)
        return [{"sheet": sheet, "steps": steps, "rec": replay(sheet, steps)} for sheet, steps in cases]
    finally:
        proc.kill()


def load(paths):
    out = {}
    for p in paths:
        with open(p, encoding="utf-8") as fh:
            out.update({json.dumps([c["sheet"], c["steps"]]): c for c in json.load(fh)})
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("what", choices=("excel", "ycgrid", "compare", "fixture"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--part", default="0/1")
    ap.add_argument("--comtypes", default="")
    ap.add_argument("--ycgrid", nargs="*", default=[])
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    a = ap.parse_args()
    if a.what == "compare":
        e, y = load(a.files[:1]), load(a.files[1:])
        bad = [k for k in e if k in y and e[k]["rec"] != y[k]["rec"]]
        for k in bad:
            print(k, "\n  excel", e[k]["rec"], "\n  yc   ", y[k]["rec"])
        print(len(bad), "of", len(e), "differ")
        return
    if a.what == "fixture":
        e, y = load(a.files[1:]), load(a.ycgrid)
        for k, c in e.items():
            if k in y and y[k]["rec"] != c["rec"]:
                c["known"] = True
        with open(a.files[0], "w", encoding="utf-8", newline="\n") as fh:
            fh.write("[\n" + ",\n".join(json.dumps(e[k], ensure_ascii=False) for k in sorted(e)) + "\n]\n")
        print(len(e), "cases,", sum(1 for c in e.values() if c.get("known")), "known")
        return
    k, n = (int(x) for x in a.part.split("/"))
    cases = all_cases()[k::n]
    out = excel(cases, a.comtypes) if a.what == "excel" else ycgrid(cases, a.exe)
    with open(a.files[0], "w", encoding="utf-8") as fh:
        json.dump(out, fh, indent=0)
    print(len(out), "cases")


if __name__ == "__main__":
    main()
