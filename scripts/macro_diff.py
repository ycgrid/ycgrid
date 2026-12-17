# SPDX-License-Identifier: Apache-2.0
r"""The same macro lines run in a hidden Excel of its own and in a hidden YCGrid, and the state after every line compared:
the active sheet's cells, the selection, formats, tables, rules and reports.

    <YCGrid>\runtime\python\python.exe -E -s scripts\macro_diff.py lines OUT.txt [--cases N] [--seed S] [--lists]
    <YCGrid>\runtime\python\python.exe -E -s scripts\macro_diff.py excel LINES.txt OUT.json --comtypes <dir>
    <YCGrid>\runtime\python\python.exe -E -s scripts\macro_diff.py ycgrid LINES.txt OUT.json [--exe ycgrid.exe]
    <YCGrid>\runtime\python\python.exe -s scripts\macro_diff.py compare EXCEL.json YCGRID.json
    <YCGrid>\runtime\python\python.exe -s scripts\macro_diff.py keep EXCEL.json tests\data\excel_macros.json [--skip PATTERN]

`keep` adds measured cases to the ones tests.test_excel_macros replays.

A line is Python as YCGrid runs it (`Range(Selection, Selection.End(xlDown)).Select()`), so Excel needs an object that
takes the same line: XlObject below calls IDispatch with named arguments. `lines` writes random sequences over a small
list; a file of one's own works too, a case starting at each line that begins with `Sheets.Add`.

Lines that would touch Windows' clipboard (Copy, Cut or Paste without a Destination), print, save or protect are left
out: the clipboard is the user's. The Excel it starts is in a job of 6 GB: a formula over the whole sheet took 226 GB and
the machine's memory. It needs comtypes (pip install comtypes --target <dir>), as scripts\excel_diff.py does.
"""
from __future__ import annotations

import argparse
import json
import os
import random
import re
import runpy
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "python"))

COLS = "ABCDEFGHIJKLMNOP"
SKIP = re.compile(r"\.(Copy|Cut|Paste|PasteSpecial|CopyPicture|Duplicate)\(\s*(Paste|xl|\))|ExportAs|SaveAs|SaveCopyAs|Print|CutCopyMode|Protect|SendKeys|WindowState")
GLOBALS = ("Range", "Cells", "Rows", "Columns", "ActiveCell", "Selection", "ActiveSheet", "ActiveWorkbook", "ActiveWindow", "ActiveChart", "Sheets",
           "Worksheets", "Workbooks", "Names", "WorksheetFunction", "Union", "Intersect", "Charts", "Evaluate")
FORMATS = ("A1", "B1", "D1", "A2", "B2", "C3", "D4", "G1", "E2")


# ---- random lines ----
def make_lines(seed, cases, lists=False):
    r = random.Random(seed)

    def cell():
        return f"{COLS[r.randint(0, 6)]}{r.randint(1, 9)}"

    def rng():
        a, b = sorted((r.randint(1, 9), r.randint(1, 9)))
        x, y = sorted((r.randint(0, 6), r.randint(0, 6)))
        k = r.randint(0, 9)
        if k < 5:
            return f"{COLS[x]}{a}:{COLS[min(y, x + 3)]}{min(b, a + 4)}"
        if k < 7:
            return cell()
        if k == 7:
            return f"{COLS[x]}:{COLS[min(y, x + 1)]}"
        if k == 8:
            return f"{a}:{min(b, a + 1)}"
        return f"{COLS[x]}{a},{COLS[min(6, x + 2)]}{min(9, a + 2)}:{COLS[min(6, x + 3)]}{min(9, a + 3)}"

    def pick(*of):
        return r.choice(of)

    steps = [
        lambda: f'Range("{rng()}").Select()', lambda: f'Range("{rng()}").Select()', lambda: f'Range("{rng()}").Select()',
        lambda: "Selection.CurrentRegion.Select()", lambda: f'Selection.End({pick("xlDown", "xlUp", "xlToRight", "xlToLeft")}).Select()',
        lambda: f'Range(Selection, Selection.End({pick("xlDown", "xlToRight")})).Select()',
        lambda: f"ActiveCell.Offset({r.randint(-1, 2)}, {r.randint(-1, 2)}).Select()",
        lambda: f"ActiveCell.Resize({r.randint(1, 4)}, {r.randint(1, 3)}).Select()",
        lambda: "Selection.Value = " + pick("1", "2.5", "-3", '"x"', '"12%"', "True"),
        lambda: "ActiveCell.Value = " + pick("7", '"Jan"', '"2024/1/5"', '"a1"'),
        lambda: f'ActiveCell.Formula = "={pick("A1+1", "SUM(A1:B3)", "$B$2*2", "B2&C3", "IF(A1>2,A1,0)", "COUNT(A:A)", "MAX(1:3)", "ROW()")}"',
        lambda: f'Selection.FormulaR1C1 = "={pick("R[-1]C", "RC[1]+1", "R1C1", "SUM(R1C:R[-1]C)", "RC[-1]&R[1]C")}"',
        lambda: "Selection.ClearContents()", lambda: "Selection.Clear()", lambda: "Selection.FillDown()", lambda: "Selection.FillRight()",
        lambda: "Selection.FillUp()", lambda: "Selection.FillLeft()",
        lambda: f'Selection.Insert(Shift={pick("xlDown", "xlToRight")})', lambda: f'Selection.Delete(Shift={pick("xlUp", "xlToLeft")})',
        lambda: "Selection.EntireRow.Insert()", lambda: "Selection.EntireRow.Delete()", lambda: "Selection.EntireColumn.Insert()",
        lambda: "Selection.EntireColumn.Delete()", lambda: "Selection.Merge()", lambda: "Selection.UnMerge()", lambda: "Selection.Merge(True)",
        lambda: f'Selection.Copy(Destination=Range("{cell()}"))', lambda: f'Selection.Cut(Destination=Range("{cell()}"))',
        lambda: f'Range("{rng()}").Copy(Destination=Range("{rng()}"))',
        lambda: f"Selection.AutoFill(Destination=Selection.Resize(Selection.Rows.Count + {r.randint(1, 3)}))",
        lambda: f"ActiveCell.AutoFill(Destination=ActiveCell.Resize(1, {r.randint(2, 4)}))",
        lambda: f'Selection.Sort(Key1=ActiveCell, Order1={pick("xlAscending", "xlDescending")}, Header={pick("xlNo", "xlYes")})',
        lambda: "Selection.Font.Bold = True", lambda: f'Selection.Interior.Color = {pick("vbRed", "vbYellow")}', lambda: "Selection.ClearFormats()",
        lambda: 'Selection.NumberFormat = "0.00"',
        lambda: f'Selection.Borders({pick("xlEdgeBottom", "xlEdgeLeft", "xlInsideVertical")}).LineStyle = xlContinuous',
        lambda: "Selection.Borders.LineStyle = xlNone", lambda: "Selection.HorizontalAlignment = xlCenter",
        lambda: f'Selection.EntireRow.Hidden = {pick("True", "False")}', lambda: "Cells.EntireRow.Hidden = False",
        lambda: f'Selection.SpecialCells({pick("xlCellTypeConstants", "xlCellTypeBlanks", "xlCellTypeFormulas", "xlCellTypeVisible")}).Select()',
        lambda: f'Intersect(Selection, Range("{rng()}")).Select()', lambda: f'Union(Selection, Range("{cell()}")).Select()',
        lambda: "Selection.Cells(2).Select()", lambda: "Selection.Rows(1).Select()", lambda: "Selection.Columns(1).Select()",
        lambda: "Selection.Offset(1, 1).Select()", lambda: "ActiveSheet.UsedRange.Select()",
        lambda: "Selection.RemoveDuplicates(Columns=1, Header=xlNo)", lambda: f'Range("{cell()}").Activate()', lambda: "Selection.Areas(1).Select()",
        lambda: f"Rows({r.randint(1, 9)}).Select()", lambda: f"Columns({r.randint(1, 6)}).Select()",
    ]
    if lists:  # a list's commands: filters, tables, subtotals, outlines, names, notes, columns and rows
        steps = steps[:12] + [
            lambda: f'Selection.AutoFilter(Field={r.randint(1, 3)}, Criteria1={pick("1", chr(34) + ">2" + chr(34), chr(34) + "a" + chr(34), chr(34) + "x" + chr(34), chr(34) + "=" + chr(34))})',
            lambda: "Selection.AutoFilter()", lambda: "ActiveSheet.ShowAllData()", lambda: "ActiveSheet.AutoFilterMode = False",
            lambda: "ActiveSheet.ListObjects.Add()", lambda: f'ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:{pick("D6", "E6", "C4")}"), None, {pick("xlYes", "xlNo")})',
            lambda: "ActiveSheet.ListObjects(1).ShowTotals = True", lambda: "ActiveSheet.ListObjects(1).ListRows.Add()", lambda: "ActiveSheet.ListObjects(1).ListColumns.Add()",
            lambda: f"ActiveSheet.ListObjects(1).ListRows({r.randint(1, 4)}).Delete()", lambda: f"ActiveSheet.ListObjects(1).ListColumns({r.randint(1, 3)}).Delete()",
            lambda: f'ActiveSheet.ListObjects(1).Range.AutoFilter(Field={r.randint(1, 3)}, Criteria1="{pick(">2", "a", "x")}")', lambda: "ActiveSheet.ListObjects(1).Unlist()",
            lambda: "ActiveSheet.ListObjects(1).DataBodyRange.Select()", lambda: "ActiveSheet.ListObjects(1).HeaderRowRange.Select()",
            lambda: f"Selection.Subtotal(GroupBy={r.randint(1, 2)}, Function={pick('xlSum', 'xlCount')}, TotalList={r.randint(2, 3)})", lambda: "Selection.RemoveSubtotal()",
            lambda: "Selection.Rows.Group()", lambda: "Selection.Columns.Group()", lambda: "Selection.Rows.Ungroup()", lambda: "Cells.ClearOutline()",
            lambda: f"ActiveSheet.Outline.ShowLevels({r.randint(1, 2)})", lambda: "Selection.EntireRow.Hidden = True", lambda: "Cells.EntireRow.Hidden = False",
            lambda: f'Selection.Sort(Key1=ActiveCell, Order1={pick("xlAscending", "xlDescending")}, Header={pick("xlNo", "xlYes", "xlGuess")})',
            lambda: f"Selection.RemoveDuplicates(Columns={r.randint(1, 2)}, Header={pick('xlNo', 'xlYes')})",
            lambda: f'Selection.TextToColumns(Destination=ActiveCell, DataType=xlDelimited, Comma=True)',
            lambda: 'Selection.AddComment("note")', lambda: "Selection.ClearComments()", lambda: "Selection.ClearNotes()",
            lambda: f'Range("A1:B{r.randint(2, 5)}").Name = "nm"', lambda: "Selection.CreateNames(Top=True)",
            lambda: f'ActiveCell.Formula = "={pick("SUM(nm)", "SUBTOTAL(9,B:B)", "SUBTOTAL(109,B2:B6)", "AGGREGATE(9,5,B2:B6)", "SUM(B2:B6)")}"',
            lambda: "Selection.EntireRow.Delete()", lambda: "Selection.EntireRow.Insert()", lambda: "Selection.EntireColumn.Insert()", lambda: "Selection.EntireColumn.Delete()",
            lambda: "Selection.SpecialCells(xlCellTypeVisible).Select()", lambda: "Selection.DataSeries()", lambda: "Selection.FillDown()", lambda: "Selection.ClearContents()",
            lambda: 'Selection.FormatConditions.Add(Type=xlCellValue, Operator=xlGreater, Formula1="2")', lambda: "Selection.FormatConditions.Delete()",
            lambda: 'Selection.Validation.Add(Type=xlValidateWholeNumber, AlertStyle=xlValidAlertStop, Operator=xlBetween, Formula1="1", Formula2="9")',
            lambda: "Selection.Validation.Delete()", lambda: f"Selection.Copy(Destination=Range(\"{cell()}\"))", lambda: f"Selection.Cut(Destination=Range(\"{cell()}\"))",
        ]
    out = []
    for k in range(cases):
        out.append(f'Sheets.Add().Name = "S{k}"')
        out.append('Range("A1:D6").Value = [["h1","h2","h3","h4"],["b",3,1.5,"x"],["a",1,2.5,None],["c",2,None,"y"],["a",5,4.5,"z"],["d",4,5.5,"x"]]')
        out.append('Range("E2:E6").Formula = "=B2*2"')
        if r.random() < .3:
            out.append(f'Range("{rng()}").Merge()')
        out += [r.choice(steps)() for _ in range(r.randint(5, 9))]
    return out


# ---- Excel, as Python objects that take YCGrid's lines ----
def val(v):
    return v._value() if isinstance(v, XlMember) else v


def plain(v):
    v = val(v)
    if isinstance(v, XlObject):
        return v._d
    return [plain(x) for x in v] if isinstance(v, (list, tuple)) else v


def invoke(d, name, flags, args, kw):
    """IDispatch.Invoke by name (or DISPID), the arguments left named as macros write them. flags: 3 call or get, 4 put."""
    import ctypes

    from comtypes import GUID
    from comtypes.automation import DISPID_PROPERTYPUT, DISPPARAMS, EXCEPINFO, VARIANT

    ids = d.GetIDsOfNames(*([name] + list(kw))) if isinstance(name, str) else [name]
    values = list(kw.values()) + list(reversed(args))
    arr = (VARIANT * max(len(values), 1))()
    for i, a in enumerate(values):
        a = plain(a)
        if isinstance(a, list):
            raise NotImplementedError("an array as an argument")  # (a list made into a VARIANT hung the call)
        if a is None:
            arr[i] = VARIANT.missing
        else:  # set in place: a VARIANT copied into the array shares its string, which is freed with it
            arr[i].value = float(a) if isinstance(a, int) and not isinstance(a, bool) and abs(a) > 2 ** 31 else a
    dp = DISPPARAMS()
    dp.rgvarg, dp.cArgs = arr, len(values)
    named = [DISPID_PROPERTYPUT] if flags & 4 else ids[1:]
    if named:
        na = (ctypes.c_long * len(named))(*named)
        dp.rgdispidNamedArgs, dp.cNamedArgs = ctypes.cast(na, type(dp.rgdispidNamedArgs)), len(named)
    res, ex, err = VARIANT(), EXCEPINFO(), ctypes.c_uint()
    # en-US (0x409): with LCID 0 a Taiwan Excel reads and writes NumberFormat in its own codes (G/..., its built-ins), and
    # m/d/yyyy or h:mm set that way is a custom code there (feature walk f7-1, measured 2026-12-10)
    d._IDispatch__com_Invoke(ids[0], ctypes.byref(GUID()), 0x409, flags, ctypes.byref(dp), ctypes.byref(res), ctypes.byref(ex), ctypes.byref(err))
    v = res.value
    v = getattr(v, "_comobj", v)
    return XlObject(v) if hasattr(v, "GetIDsOfNames") else v


class XlObject:
    def __init__(self, d):
        from comtypes.automation import IDispatch

        # always the plain IDispatch: a typed POINTER(Range) passed as an argument reached Excel as something it reads
        # the Count of, and Intersect(Selection, ...) over the whole sheet raised an overflow (macro_diff seed 702)
        object.__setattr__(self, "_d", d.QueryInterface(IDispatch))

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        return XlMember(self, name)

    def __setattr__(self, name, value):
        value = plain(value)
        if isinstance(value, list):  # an array of values: a cell at a time
            rows = value if value and isinstance(value[0], list) else [value]
            for i, row in enumerate(rows):
                for j, v in enumerate(row):
                    if v is not None:
                        invoke(invoke(self._d, "Cells", 3, [i + 1, j + 1], {})._d, name, 4, [v], {})
            return
        invoke(self._d, name, 4, [value], {})

    def __call__(self, *a, **k):
        return invoke(self._d, 0, 3, list(a), k)

    def __iter__(self):
        return (self(i) for i in range(1, int(val(self.Count)) + 1))

    def __bool__(self):
        return True


class XlMember:
    """obj.Name before it is known whether it is called (a method, a property with arguments) or read."""

    def __init__(self, parent, name):
        object.__setattr__(self, "_p", parent)
        object.__setattr__(self, "_n", name)
        object.__setattr__(self, "_v", None)

    def _value(self):
        if self._v is None:
            object.__setattr__(self, "_v", (invoke(self._p._d, self._n, 3, [], {}),))
        return self._v[0]

    def __call__(self, *a, **k):
        return invoke(self._p._d, self._n, 3, list(a), k) if a or k else self._value()

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        return getattr(self._value(), name)

    def __setattr__(self, name, value):
        setattr(self._value(), name, value)

    def __eq__(self, o):
        return self._value() == val(o)

    def __str__(self):
        return str(self._value())

    def __add__(self, o):
        return self._value() + val(o)

    def __radd__(self, o):
        return o + self._value()

    def __sub__(self, o):
        return self._value() - val(o)

    def __mul__(self, o):
        return self._value() * val(o)

    def __int__(self):
        return int(self._value())

    __index__ = __int__

    def __float__(self):
        return float(self._value())

    def __iter__(self):
        return iter(self._value())

    def __getitem__(self, k):
        return self._value()[k]

    def __bool__(self):
        return self._value() is not None


def cap_memory(pid, limit):
    """The process in a job that limits its memory."""
    import ctypes

    class Basic(ctypes.Structure):
        _fields_ = [("a", ctypes.c_int64), ("b", ctypes.c_int64), ("flags", ctypes.c_uint32), ("lo", ctypes.c_size_t), ("hi", ctypes.c_size_t),
                    ("n", ctypes.c_uint32), ("affinity", ctypes.c_size_t), ("priority", ctypes.c_uint32), ("scheduling", ctypes.c_uint32)]

    class Extended(ctypes.Structure):
        _fields_ = [("basic", Basic), ("io", ctypes.c_uint64 * 6), ("process", ctypes.c_size_t), ("job", ctypes.c_size_t),
                    ("peak_process", ctypes.c_size_t), ("peak_job", ctypes.c_size_t)]

    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.CreateJobObjectW.restype = k.OpenProcess.restype = ctypes.c_void_p
    job, info = k.CreateJobObjectW(None, None), Extended()
    info.basic.flags, info.process = 0x100 | 0x2000, limit  # JOB_OBJECT_LIMIT_PROCESS_MEMORY, KILL_ON_JOB_CLOSE
    process = k.OpenProcess(0x0101, False, pid)
    if not (k.SetInformationJobObject(ctypes.c_void_p(job), 9, ctypes.byref(info), ctypes.sizeof(info)) and
            k.AssignProcessToJobObject(ctypes.c_void_p(job), ctypes.c_void_p(process))):
        raise OSError(ctypes.get_last_error(), "the job for Excel")


class Names(dict):
    """The names a line uses; Excel's globals are asked of Excel each time."""

    def __init__(self, app, names):
        super().__init__(names)
        self.app = app

    def __missing__(self, name):
        if name in GLOBALS:
            return getattr(self.app, name)
        if name == "Application":
            return self.app
        raise KeyError(name)


# ---- the state after a line ----
def state(app, address, kept_only=False):
    """What a line left; kept_only: just what a kept case compares (KEPT), which the replay of 2,000 cases reads at each
    one (the formats of nine cells and every name were 70 requests a case, half the replay's time)."""
    out = {}
    ws = app.ActiveSheet
    try:
        out["sel"] = str(address(app.Selection))
    except Exception:  # noqa: BLE001 - a shape or a part of a chart
        out["sel"] = "object"
    try:
        cells = {}
        for i, row in enumerate(val(ws.Range("A1:P40").Formula)):
            for j, v in enumerate(row):
                if v not in (None, ""):
                    cells[f"{COLS[j]}{i + 1}"] = str(int(v) if isinstance(v, float) and v == int(v) else v)
        out["cells"] = cells
    except Exception as e:  # noqa: BLE001 - a chart sheet
        out["cells"] = str(e)[:40]
    for key, get in (("tables", lambda: ws.ListObjects.Count), ("rules", lambda: ws.Cells.FormatConditions.Count), ("reports", lambda: ws.PivotTables().Count)):
        if kept_only and key not in KEPT:
            continue
        try:
            out[key] = int(val(get()))
        except Exception:  # noqa: BLE001
            out[key] = None
    for key, get in (("filter", lambda: address(val(ws.AutoFilter.Range))), ("names", lambda: "|".join(sorted(str(val(n.RefersTo)) for n in ws.Parent.Names if val(n.Visible) and str(val(ws.Name)) + "!" in str(val(n.RefersTo))))),
                     ("hidden", lambda: "".join("x" if bool(val(ws.Rows(i).Hidden)) else "." for i in range(1, 13))),
                     ("levels", lambda: "".join(str(int(val(ws.Rows(i).OutlineLevel))) for i in range(1, 13))), ("notes", lambda: int(val(ws.Comments.Count)))):
        if kept_only and key not in KEPT:
            continue
        try:
            out[key] = get()
        except Exception:  # noqa: BLE001 - no filter
            out[key] = None
    for a in () if kept_only else FORMATS:
        try:
            r = ws.Range(a)
            out[a] = [int(val(r.Interior.Color)), bool(val(r.Font.Bold)), int(val(r.Font.Color)), int(val(r.HorizontalAlignment)),
                      int(val(r.Borders(9).LineStyle)), bool(val(r.EntireRow.Hidden)), bool(val(r.MergeCells))]
        except Exception:  # noqa: BLE001
            out[a] = None
    return out


def run(side, lines, out, comtypes_dir, exe):
    extra = {"vbRed": 255, "vbYellow": 65535, "vbBlue": 0xFF0000, "vbGreen": 65280, "Array": lambda *a: list(a), "RGB": lambda r, g, b: r | g << 8 | b << 16}
    if side == "excel":
        import ctypes

        if comtypes_dir:
            sys.path.insert(0, comtypes_dir)
        import comtypes.client

        app = XlObject(comtypes.client.CreateObject("Excel.Application", dynamic=True)._comobj)
        pid = ctypes.c_ulong()
        ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(int(app.Hwnd)), ctypes.byref(pid))
        cap_memory(pid.value, 6 << 30)
        consts = {k: v for k, v in runpy.run_path(os.path.join(ROOT, "python", "yc", "excel_constants.py")).items() if not k.startswith("_")}
        names = Names(app, {**consts, **extra})

        def address(o):
            return invoke(val(o)._d, "Address", 3, [], {})

        def end():
            os.system(f"taskkill /F /PID {pid.value} >nul 2>&1")
    else:
        import yc

        proc = yc.launch(hidden=True, exe=exe, lang="en")
        names = {}
        exec("from yc.excel import *\nfrom yc.constants import *", names)
        names.update(extra)
        app = names["Application"]

        def address(o):
            return o.Address

        def end():
            proc.kill()
    res = []
    try:
        app.DisplayAlerts = False
        if side == "excel":
            app.Workbooks.Add()
            app.ActiveSheet.Name = "Sheet1"
        for line in lines:
            line = line.strip()
            if not line or SKIP.search(line):
                continue
            print(line, file=sys.stderr, flush=True)  # the one a hang is in
            err = ""
            try:
                try:
                    code = compile(line, "macro", "eval")
                except SyntaxError:
                    exec(line, names)
                else:
                    val(eval(code, names))
            except Exception as e:  # noqa: BLE001
                err = f"{type(e).__name__} {e}"[:120]
            res.append({"line": line, "err": err, **state(app, address)})
            if len(res) % 20 == 0:
                with open(out, "w", encoding="utf-8") as fh:
                    json.dump(res, fh, default=str)
    finally:
        with open(out, "w", encoding="utf-8") as fh:
            json.dump(res, fh, default=str)
        end()


# the words Excel writes itself, in the UI language of this machine
WORDS = (("(\u5168\u90e8)", "(All)"), ("\u5217\u6a19\u7c64", "Row Labels"), ("\u6b04\u6a19\u7c64", "Column Labels"), ("\u6b04", "Column"), ("\u5408\u8a08", "Total"), ("\u7e3d\u8a08\u6578", "Grand Count"), ("\u7e3d\u8a08", "Grand Total"), ("\u8a08\u6578", "Count"), ("\u52a0\u7e3d", "Sum"))


def same(a, b):
    if isinstance(a, str):
        for w, e in WORDS:
            a = a.replace(w, e)
        a = re.sub(r"Column (?=[0-9])", "Column", a)
    try:
        return a == b or abs(float(a) - float(b)) < 1e-9
    except (TypeError, ValueError):
        return False


def differences(a, b, merged):
    out = []
    if bool(a["err"]) != bool(b["err"]):
        out.append(f"error: Excel {a['err'] or 'none'} | YCGrid {b['err'] or 'none'}")
    for k in a:
        if k in ("line", "err") or (k == "sel" and merged):  # Excel gives a merged cell's corner, YCGrid the merged cell
            continue
        if k == "cells" and isinstance(a[k], dict) and isinstance(b[k], dict):
            for c in sorted(set(a[k]) | set(b[k])):
                if not same(a[k].get(c), b[k].get(c)):
                    out.append(f"{c}: Excel {a[k].get(c)} | YCGrid {b[k].get(c)}")
        elif a[k] != b[k]:
            out.append(f"{k}: Excel {a[k]} | YCGrid {b[k]}")
    return out


def compare(excel, ycgrid):
    with open(excel, encoding="utf-8") as fh:
        x = json.load(fh)
    with open(ycgrid, encoding="utf-8") as fh:
        y = json.load(fh)
    case, told, cases, differ = [], False, 0, 0
    for a, b in zip(x, y):
        if a["line"].startswith("Sheets.Add") or not case:
            case, told = [], False
            cases += 1
        case.append(a["line"])
        if told:
            continue
        found = differences(a, b, any("Merge" in s for s in case))
        if found:
            told = True
            differ += 1
            print("---- " + " ; ".join(case[-12:]))
            for f in found[:6]:
                print("     " + f)
    print(f"{differ} of {cases} cases differ ({min(len(x), len(y))} lines)")


KEPT = ("sel", "cells", "filter", "hidden", "levels", "notes", "tables")  # what a kept case compares


def keep(excel, out, skip):
    """The measured cases as tests/data/excel_macros.json keeps them: the lines, whether the last one raised, the state after."""
    cases = {}
    if os.path.exists(out):
        with open(out, encoding="utf-8") as fh:
            cases = {tuple(c["lines"]): c for c in json.load(fh)}
    with open(excel, encoding="utf-8") as fh:
        x = json.load(fh)
    lines = []
    probe_failed = False
    for k, e in enumerate(x):
        if e["line"].startswith("Sheets.Add"):
            lines = [e["line"]]  # (its name: a reference to the sheet reads it)
            probe_failed = False
            continue
        lines.append(e["line"])
        probe_failed = probe_failed or "NotImplemented" in e["err"]  # a line the probe can't send: Excel never ran it
        last = k + 1 == len(x) or x[k + 1]["line"].startswith("Sheets.Add")
        if not last or any(re.search(p, line) for p in skip for line in lines) or probe_failed:
            continue
        text = json.dumps(e["cells"])
        for w, en in WORDS:
            text = text.replace(json.dumps(w)[1:-1], en)
        cases[tuple(lines)] = {"lines": list(lines), "raises": bool(e["err"]), **{f: e[f] for f in KEPT}, "cells": json.loads(text)}
    with open(out, "w", encoding="utf-8", newline="\r\n") as fh:
        fh.write("[\n" + ",\n".join(json.dumps(c) for c in cases.values()) + "\n]\n")
    print(f"{len(cases)} cases")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("what", choices=("lines", "excel", "ycgrid", "compare", "keep"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--cases", type=int, default=25)
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--lists", action="store_true", help="lines: a list's commands (filters, tables, subtotals, outlines) instead of cells'")
    ap.add_argument("--comtypes", default="")
    ap.add_argument("--skip", action="append", default=[], help="keep: a pattern of last lines left out (differences kept on purpose)")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    a = ap.parse_args()
    if a.what == "lines":
        with open(a.files[0], "w", encoding="utf-8") as fh:
            fh.write("\n".join(make_lines(a.seed, a.cases, a.lists)) + "\n")
    elif a.what == "keep":
        keep(a.files[0], a.files[1], a.skip)
    elif a.what == "compare":
        sys.stdout.reconfigure(encoding="utf-8")
        compare(a.files[0], a.files[1])
    else:
        with open(a.files[0], encoding="utf-8") as fh:
            lines = fh.read().splitlines()
        run(a.what, lines, a.files[1], a.comtypes, a.exe)


if __name__ == "__main__":
    main()
