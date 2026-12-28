# SPDX-License-Identifier: Apache-2.0
r"""What a frame costs in the states people keep their sheets in (docs/random-testing.md).

    <YCGrid>\runtime\python\python.exe -E -s scripts\frame_cost.py [--rows 300000] [--only filtered,frozen] [--limit 8]
        [--hitch 150] [--exe path] [--against older\ycgrid.exe] [--shots folder] [--list]

A freeze is one long wait, and every other tool looks for it. This one looks for the other kind of slow: a sheet in a
state where every frame does work that grows with the sheet (a walk over its hidden rows, its rules, its merged cells),
so that the wheel, the arrow keys and typing all drag and nothing ever hangs. Each state is made on a list of --rows
rows in a YCGrid of its own. Then the window stands still, scrolls by the wheel, moves and extends the selection by
the keys, takes typing, and the mouse goes over the cells. A state fails when its frames in one of these take more
than --limit ms on average (a frame of an empty sheet takes 1 ms), or one frame takes more than --hitch ms. The three
longest frames of each don't count: every request of a script gives the window a new snapshot, and the frame after one
makes again what is kept from a snapshot to the next (a person's frames have no such snapshots).
--against prints the same for another YCGrid beside it. Run it alone: frames are timed by the clock.
"""
from __future__ import annotations

import argparse
import os
import sys
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
HEAD = ["Date", "Symbol", "Side", "Qty", "Price", "Amount", "Note"]


# ---------------------------------------------------------------------------
# States. Each gets the first sheet and the number of rows, and gives the cell the motions start from (None: A5) and
# whether the selection it made is part of the state (then the motions that select aren't done).
# ---------------------------------------------------------------------------


def _list(w, n, symbols=97, formula=True):
    w.Range("A1:G1").Value = [HEAD]
    w.Range(f"A2:E{n + 1}").Value = [[46000 + i % 300, f"S{i % symbols}", ("Buy", "Sell")[i * 7 % 5 < 2], i % 50, 1.5 + i % 97] for i in range(n)]
    if formula:
        w.Range(f"F2:F{n + 1}").Formula = "=D2*E2"


def st_empty(w, n, X):
    return None, False


def st_list(w, n, X):
    _list(w, n)
    return None, False


def st_filtered_few(w, n, X):  # 1 row in 97 shown
    _list(w, n)
    w.Range(f"A1:G{n + 1}").AutoFilter(2, "S3")
    return "B4", False


def st_filtered_runs(w, n, X):  # runs of one or two rows shown, as many hidden between
    _list(w, n)
    w.Range(f"A1:G{n + 1}").AutoFilter(3, "Buy")
    return "B4", False


def st_hidden_to_end(w, n, X):  # a report: the rows under it and the columns beside it hidden, so that it ends there
    _list(w, 30)
    w.Rows("32:1048576").Hidden = True
    w.Columns("H:XFD").Hidden = True
    return "B4", False


def st_hidden_runs(w, n, X):  # rows hidden by hand here and there
    _list(w, n)
    for r in range(10, min(n, 60000), 20):
        w.Rows(f"{r}:{r + 9}").Hidden = True
    return "B4", False


def st_frozen(w, n, X):
    _list(w, n)
    w.Range("C2").Select()
    X.ActiveWindow.FreezePanes = True
    return f"D{n // 2}", False


def st_split(w, n, X):
    _list(w, n)
    X.ActiveWindow.SplitRow = 8
    X.ActiveWindow.SplitColumn = 2
    return "D20", False


def st_grouped(w, n, X):  # subtotals for each symbol, collapsed to them
    _list(w, n, symbols=1, formula=False)
    per = 100
    w.Range(f"B2:B{n + 1}").Value = [[f"S{i // per:05d}"] for i in range(n)]
    w.Range(f"A1:E{n + 1}").Subtotal(2, X.xlSum, [4])
    w.Outline.ShowLevels(2)
    return "B4", False


def st_table(w, n, X):
    _list(w, n, formula=False)
    lo = w.ListObjects.Add(1, w.Range(f"A1:G{n + 1}"), None, 1)
    w.Range(f"F2:F{n + 1}").Formula = "=[@Qty]*[@Price]"
    lo.ShowTotals = True
    return "B4", False


def st_rules(w, n, X):  # conditional formats over the whole list
    _list(w, n)
    w.Range(f"D2:D{n + 1}").FormatConditions.AddColorScale(3)
    w.Range(f"E2:E{n + 1}").FormatConditions.AddDatabar()
    w.Range(f"A2:G{n + 1}").FormatConditions.Add(X.xlExpression, Formula1="=$D2>40").Interior.Color = 255
    w.Range(f"F2:F{n + 1}").FormatConditions.Add(X.xlCellValue, X.xlGreater, "=1000").Font.Bold = True
    return "D4", False


def st_merged(w, n, X):
    _list(w, n)
    for r in range(2, 2 + 4 * 2500, 4):
        w.Range(f"I{r}:J{r + 1}").Merge()
    return "I4", False


def st_notes(w, n, X):
    _list(w, n)
    for r in range(2, 2 + 3 * 2500, 3):
        w.Range(f"G{r}").AddComment(f"note {r}")
    return "G4", False


def st_formats(w, n, X):
    _list(w, n)
    r = w.Range(f"A2:G{n + 1}")
    r.Borders.LineStyle = 1
    w.Range(f"B2:B{n + 1}").Interior.Color = 0xCCFFCC
    w.Range(f"D2:D{n + 1}").Font.Bold = True
    w.Range(f"E2:F{n + 1}").NumberFormat = "#,##0.00"
    w.Range(f"A2:A{n + 1}").NumberFormat = "yyyy-mm-dd"
    return "D4", False


def st_row_heights(w, n, X):  # every row a height of its own, and wrapped notes
    _list(w, n)
    w.Rows(f"2:{n + 1}").RowHeight = 27
    w.Range(f"G2:G{min(n, 20000) + 1}").Value = [["a note that is longer than its column is wide"]] * min(n, 20000)
    w.Range(f"G2:G{n + 1}").WrapText = True
    return "D4", False


def st_zoom_small(w, n, X):
    _list(w, n)
    X.ActiveWindow.Zoom = 40
    return "D40", False


def st_selected_all(w, n, X):
    _list(w, n)
    w.Range(f"A1:G{n + 1}").Select()
    return None, True


def st_areas_shown(w, n, X):  # the cells a filter shows, selected as Alt+; selects them: an area for each run of rows
    _list(w, n)
    w.Range(f"A1:G{n + 1}").AutoFilter(3, "Buy")
    w.Range(f"D2:E{n + 1}").SpecialCells(X.xlCellTypeVisible).Select()
    return None, True


def st_chart_long(w, n, X):  # a chart of the whole list beside it
    _list(w, n)
    w.ChartObjects().Add(700, 40, 520, 300).Chart.SetSourceData(w.Range(f"E1:E{n + 1}"))
    return "B4", False


def st_charts_many(w, n, X):
    _list(w, n)
    for k in range(12):
        co = w.ChartObjects().Add(620 + 260 * (k % 4), 30 + 190 * (k // 4), 250, 180)
        co.Chart.SetSourceData(w.Range(f"E{2 + k * 2000}:E{2001 + k * 2000}"))
    return "B4", False


def st_validation(w, n, X):
    _list(w, n)
    w.Range(f"C2:C{n + 1}").Validation.Add(X.xlValidateList, X.xlValidAlertStop, X.xlBetween, "Buy,Sell")
    return "C4", False


def st_show_formulas(w, n, X):
    _list(w, n)
    X.ActiveWindow.DisplayFormulas = True
    return "F4", False


def st_page_breaks(w, n, X):
    _list(w, n)
    X.ActiveWindow.View = X.xlPageBreakPreview
    return "B4", False


def st_page_layout(w, n, X):
    _list(w, n)
    X.ActiveWindow.View = X.xlPageLayoutView
    return "B4", False


def st_sheets_many(w, n, X):
    _list(w, min(n, 20000))
    X.Worksheets.Add(After=w, Count=150)
    w.Activate()
    return "B4", False


def st_spill(w, n, X):  # a dynamic array as long as the list, the active cell in it
    _list(w, n)
    w.Range("I2").Formula2 = f"=SORT(B2:E{n + 1},3)"
    return "J5", False


def st_wide(w, n, X):  # a matrix of many columns
    rows, cols = 2000, 1000
    w.Range(w.Cells(1, 1), w.Cells(rows, cols)).Value = [[(r * 31 + c) % 997 / 10 for c in range(cols)] for r in range(rows)]
    return "ALA40", False


def st_overflow(w, n, X):  # texts longer than their column, over the empty cells beside them
    _list(w, n)
    w.Range(f"I2:I{n + 1}").Value = [["a text that goes on over the empty cells beside it, as a remark does"]] * n
    return "I4", False


def st_links(w, n, X):
    _list(w, n)
    for r in range(2, 2 + 2 * 2000, 2):
        w.Hyperlinks.Add(w.Range(f"G{r}"), "https://example.com/" + str(r), TextToDisplay="site")
    return "G5", False


def st_shapes(w, n, X):
    _list(w, n)
    for k in range(300):
        w.Shapes.AddShape(1, 600 + 60 * (k % 10), 20 + 40 * (k // 10), 50, 30)
    return "B4", False


def st_pivot(w, n, X):
    _list(w, n, formula=False)
    pt = X.ActiveWorkbook.PivotCaches().Create(X.xlDatabase, f"'{w.Name}'!R1C1:R{n + 1}C5").CreatePivotTable(w.Range("I3"), "P1")
    pt.PivotFields("Symbol").Orientation = X.xlRowField
    pt.PivotFields("Side").Orientation = X.xlColumnField
    pt.AddDataField(pt.PivotFields("Qty"), "Sum of Qty", X.xlSum)
    return "J6", False


# With a dialog, a menu or a pane open over the list. The third item says how it is opened, after the list is made: keys,
# or ("click", a button's label). The window then stands still, and the mouse and the wheel go over what is open.


def st_open_find_all(w, n, X):  # Find All's list of 6,000 cells found
    _list(w, n)
    return "A1", True, ["x:Find|w:6|t:S3|w:3", ("click", "Find All"), "w:10"]


def st_open_filter_menu(w, n, X):  # the filter's menu on a column where every entry is another
    _list(w, n)
    w.Range(f"G2:G{n + 1}").Value = [[f"note {i}"] for i in range(n)]
    w.Range(f"A1:G{n + 1}").AutoFilter()
    return "G1", True, ["g:G1|w:2|k:a-Down|w:10"]


def st_open_names(w, n, X):  # the Name Manager with 1,500 names
    _list(w, n)
    for k in range(1500):
        X.ActiveWorkbook.Names.Add(f"Name_{k:04d}", f"='{w.Name}'!$D${k + 2}:$E${k + 40}")
    return "B4", True, ["x:NameManager|w:10"]


def st_open_rules(w, n, X):  # the rules manager with 150 conditional formats
    _list(w, n)
    for k in range(150):
        w.Range(f"D{2 + k * 1000}:D{1001 + k * 1000}").FormatConditions.Add(X.xlCellValue, X.xlGreater, f"={k}").Font.Bold = True
    return "D4", True, ["x:CfManageRules|w:10"]


def st_open_sort(w, n, X):
    _list(w, n)
    return "B4", True, ["g:B4|w:2|x:CustomSort|w:10"]


def st_open_selection_pane(w, n, X):  # the Selection Pane beside 300 shapes
    _list(w, n)
    for k in range(300):
        w.Shapes.AddShape(1, 600 + 60 * (k % 10), 20 + 40 * (k // 10), 50, 30)
    return "B4", True, ["x:SelectionPane|w:10"]


def st_open_list_choices(w, n, X):  # the choices of a list validation that reads the whole column
    _list(w, n)
    w.Range("I2").Validation.Add(X.xlValidateList, X.xlValidAlertStop, X.xlBetween, f"=$B$2:$B${n + 1}")
    return "I2", True, ["g:I2|w:2|k:a-Down|w:10"]


def st_open_functions(w, n, X):  # a formula being typed: the list of functions, then pointing at the whole column
    _list(w, n)
    return "I2", True, [f"g:I2|w:2|t:=S|w:6|t:UM(D2:D{n + 1}|w:6"]


STATES = {
    "empty": st_empty, "list": st_list, "filtered_few": st_filtered_few, "filtered_runs": st_filtered_runs,
    "hidden_to_end": st_hidden_to_end, "hidden_runs": st_hidden_runs, "frozen": st_frozen, "split": st_split,
    "grouped": st_grouped, "table": st_table, "rules": st_rules, "merged": st_merged, "notes": st_notes,
    "formats": st_formats, "row_heights": st_row_heights, "zoom_small": st_zoom_small, "selected_all": st_selected_all,
    "areas_shown": st_areas_shown, "chart_long": st_chart_long, "charts_many": st_charts_many, "validation": st_validation,
    "show_formulas": st_show_formulas, "page_breaks": st_page_breaks, "page_layout": st_page_layout,
    "sheets_many": st_sheets_many, "spill": st_spill, "wide": st_wide, "overflow": st_overflow, "links": st_links,
    "shapes": st_shapes, "pivot": st_pivot, "open_find_all": st_open_find_all, "open_filter_menu": st_open_filter_menu,
    "open_names": st_open_names, "open_rules": st_open_rules, "open_sort": st_open_sort,
    "open_selection_pane": st_open_selection_pane, "open_list_choices": st_open_list_choices,
    "open_functions": st_open_functions,
}

# ---------------------------------------------------------------------------
# Motions: what a person does all day, as the keys and the mouse. (name, changes the selection, script from a point
# in the cells)
# ---------------------------------------------------------------------------


def _rep(step, times):
    return "|".join([step] * times)


MOTIONS = [
    ("still", False, lambda x, y: "w:20"),
    ("wheel", False, lambda x, y: f"m:{x},{y}|" + _rep("W:-3|w:1", 12) + "|" + _rep("W:3|w:1", 12)),
    ("hover", False, lambda x, y: "|".join(f"m:{x + 45 * k},{y + 22 * k}|w:1" for k in range(12))),
    ("keys", True, lambda x, y: "|".join([_rep("k:Down", 12), _rep("k:PageDown", 5), _rep("k:PageUp", 5), _rep("k:Right", 4), _rep("k:Left", 4)])),
    ("extend", True, lambda x, y: "|".join([_rep("k:s-Down", 12), _rep("k:s-PageDown", 3), _rep("k:s-Up", 6), "k:Left"])),
    ("type", True, lambda x, y: "t:1234|w:3|k:Escape|t:=A1+|w:3|k:Escape"),
    ("ends", True, lambda x, y: "k:c-End|w:10|k:c-Home|w:6"),  # a list's last rows: totals, the grand total, what was added last
]


OWN_FRAMES = 3  # the frames after the snapshots the tool's own requests make, in each motion


class Problem(Exception):
    pass


def measure(exe, name, rows, only_motions, shots=""):
    """One state in a YCGrid of its own: {motion: (average ms, longest ms, frames)}, and how long the state took to make."""
    import yc
    from yc import excel as X
    from yc import ui

    p = yc.launch(hidden=True, exe=exe, lang="en", timeout=60)
    try:
        c = yc.connect(target=p.pid)

        def inp(script, seconds=120):
            done = c.request("ui.input", {"script": script, "timeout_ms": seconds * 1000}, timeout=seconds + 30)
            if not done.get("done", True):
                raise Problem(f"the keys didn't finish in {seconds} s: {script[:60]}")

        def click(label):
            for _ in range(4):
                for it in ui.items():
                    if it.get("label") == label and it.get("rect") and not it.get("disabled"):
                        q = it["rect"]
                        inp(f"c:{int((q[0] + q[2]) / 2)},{int((q[1] + q[3]) / 2)}|w:6")
                        return
                inp("w:3")
            raise Problem(f"no button {label!r} on the screen")

        w = X.Worksheets(1)
        t0 = time.monotonic()
        at, keep, *more = STATES[name](w, rows, X)
        w.Range("A1").Value2  # answered once the engine has done it all
        made = time.monotonic() - t0
        if not keep:
            inp(f"g:{at or 'A5'}|w:4")
        for step in more[0] if more else []:
            click(step[1]) if isinstance(step, tuple) else inp(step)
        inp("w:6")  # what a state draws once (a chart's first frame, a layout) isn't what every frame costs
        r = ui.cell_rect("C12") if keep and not more else ui.cell_rect(at or "A5") if not keep else [700, 420, 760, 460]
        x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
        out = {}
        for motion, selects, script in MOTIONS:
            if (keep and selects) or (only_motions and motion not in only_motions):
                continue
            first = c.request("perf.stats", {})["frames"]
            inp(script(x, y))
            s = c.request("perf.stats", {})
            frames = s["frames"] - first
            each = c.request("perf.stats", {"last": max(1, frames), "each": True})["frame_cpu_each_ms"]
            each = sorted(each)[:max(1, len(each) - OWN_FRAMES)]
            out[motion] = (sum(each) / len(each), each[-1], frames)
        if shots:
            ui.screenshot(os.path.join(shots, name + ".png"))
        return out, made
    finally:
        p.terminate()
        try:
            p.wait(20)
        except Exception:  # noqa: BLE001
            p.kill()


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--rows", type=int, default=300000)
    ap.add_argument("--only", default="", help="states, comma separated (--list names them)")
    ap.add_argument("--motions", default="", help="motions, comma separated: " + ", ".join(m[0] for m in MOTIONS))
    ap.add_argument("--limit", type=float, default=8, help="ms a frame may take on average in a motion")
    ap.add_argument("--hitch", type=float, default=150, help="ms one frame may take")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--against", default="", help="another ycgrid.exe, measured beside it")
    ap.add_argument("--shots", default="", help="a folder for a picture of each state as it was measured")
    ap.add_argument("--list", action="store_true")
    a = ap.parse_args()
    if a.list:
        print("\n".join(STATES))
        return 0
    a.exe = os.path.abspath(a.exe)
    sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    names = [x for x in a.only.split(",") if x] or list(STATES)
    unknown = [x for x in names if x not in STATES]
    if unknown:
        print("no such state: " + ", ".join(unknown))
        return 2
    motions = [x for x in a.motions.split(",") if x]
    bad, t_all = [], time.monotonic()
    print(f"frame_cost: {len(names)} states of {a.rows} rows; a frame may take {a.limit:g} ms on average, {a.hitch:g} ms once", flush=True)
    for name in names:
        runs = []
        for exe in [a.exe] + ([os.path.abspath(a.against)] if a.against else []):
            try:
                runs.append(measure(exe, name, a.rows, motions, os.path.abspath(a.shots) if a.shots and exe == a.exe else ""))
            except Exception as e:  # noqa: BLE001
                runs.append(None)
                bad.append(f"{name}: stopped")
                print(f"  FAIL {name:15s} stopped: {str(e)[:300]}", flush=True)
        if runs[0] is None:
            continue
        out, made = runs[0]
        slow = [m for m, (avg, longest, _) in out.items() if avg > a.limit or longest > a.hitch]
        cells = "  ".join(f"{m} {avg:5.1f}/{longest:5.1f}" for m, (avg, longest, _) in out.items())
        print(f"  {'FAIL' if slow else 'ok  '} {name:15s} {cells}   (made in {made:.1f} s)", flush=True)
        if len(runs) > 1 and runs[1] is not None:
            print(f"       {'against':15s} " + "  ".join(f"{m} {avg:5.1f}/{longest:5.1f}" for m, (avg, longest, _) in runs[1][0].items()), flush=True)
        if slow:
            bad.append(f"{name}: " + ", ".join(f"{m} {out[m][0]:.0f} ms a frame, {out[m][1]:.0f} ms the longest" for m in slow))
    print(f"frame_cost: {len(names)} states in {time.monotonic() - t_all:.0f} s, {len(bad)} slow{': ' + '; '.join(bad) if bad else ''}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
