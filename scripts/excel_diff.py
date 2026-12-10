# SPDX-License-Identifier: Apache-2.0
r"""The same object-model calls in a hidden Excel of the script's own and in a hidden YCGrid, compared.

    <YCGrid>\runtime\python\python.exe -E -s scripts\excel_diff.py excel  OUT.json [--state S] [--ranges R|R] [--ops calls|reads|more]
    <YCGrid>\runtime\python\python.exe -E -s scripts\excel_diff.py ycgrid OUT.json [--state S] [--ranges R|R] [--ops calls|reads|more]
    <YCGrid>\runtime\python\python.exe -E -s scripts\excel_diff.py compare EXCEL.json YCGRID.json

Each call runs on a sheet of its own holding a small list (A1:E6 with a formula column), set up in a state (plain,
table, filter, merged, protected, arrays, hidden), over each range given ("A1|B2:C3|B:B|A1:B2,D4:E5"). What is
recorded: whether the call raised, what it returned, and the formulas of A1:J12 after it. `compare` prints every
difference; the ones that matter are a call one side refuses, cells only one side changed, or a value read
differently. Expect noise to set aside: Excel's methods return True where YCGrid returns None, and a Chinese Excel's
regional defaults (row height 17, Calibri 11 vs PMingLiU 12, sheet names, NumberFormat in the UI's language), listed in
docs/excel-parity-backlog.md.

The Excel side needs comtypes (pure Python): install it into a folder, `pip install comtypes --target <dir>`, and give
the folder with --comtypes. The Excel is started hidden by the script and killed by its own process id at the end; it
uses no clipboard (Copy and Cut go to a Destination). Measured on 2026-11-20 this found 40-odd differences in ranges of
several areas, single cells, filtered lists, tables, merged cells, protected sheets and arrays (docs/random-findings.csv,
"excel_diff").
"""
from __future__ import annotations

import argparse
import json
import os
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "python"))

DATA = [["Name", "Qty", "Price", "Total", "When"], ["AAPL", 10, 1.5, None, 45000], ["MSFT", 20, 2.25, None, 45001],
        ["TSMC", 30, 3, None, 45002], ["NVDA", 40, 4.75, None, 45003], ["AMZN", 50, 5, None, 45004]]

CALLS = {
    "ClearContents": lambda ws, r: r.ClearContents(),
    "Clear": lambda ws, r: r.Clear(),
    "Value=5": lambda ws, r: setattr(r, "Value2", 5),
    "Formula=ROW()": lambda ws, r: setattr(r, "Formula", "=ROW()*10+COLUMN()"),
    "Formula rel": lambda ws, r: setattr(r, "Formula", "=A1"),
    "FillDown": lambda ws, r: r.FillDown(),
    "FillRight": lambda ws, r: r.FillRight(),
    "FillUp": lambda ws, r: r.FillUp(),
    "FillLeft": lambda ws, r: r.FillLeft(),
    "Merge": lambda ws, r: r.Merge(),
    "Delete": lambda ws, r: r.Delete(),
    "Delete up": lambda ws, r: r.Delete(-4162),
    "Delete left": lambda ws, r: r.Delete(-4159),
    "Insert": lambda ws, r: r.Insert(),
    "Insert right": lambda ws, r: r.Insert(-4161),
    "Insert down": lambda ws, r: r.Insert(-4121),
    "EntireRow.Delete": lambda ws, r: r.EntireRow.Delete(),
    "EntireColumn.Insert": lambda ws, r: r.EntireColumn.Insert(),
    "Replace": lambda ws, r: r.Replace("A", "#", 2),
    "Sort": lambda ws, r: r.Sort(r.Cells(1, 1)),
    "AutoFilter": lambda ws, r: r.AutoFilter(),
    "Copy to H1": lambda ws, r: r.Copy(ws.Range("H1")),
    "Cut to H1": lambda ws, r: r.Cut(ws.Range("H1")),
    "Calculate": lambda ws, r: r.Calculate(),
    "Address": lambda ws, r: r.Address(),
    "Count": lambda ws, r: r.Count,
    "Rows.Count": lambda ws, r: r.Rows.Count,
    "Columns.Count": lambda ws, r: r.Columns.Count,
    "Areas.Count": lambda ws, r: r.Areas.Count,
    "Value read": lambda ws, r: r.Value2,
    "Text read": lambda ws, r: r.Text,
    "Row": lambda ws, r: r.Row,
    "Column": lambda ws, r: r.Column,
    "EntireRow.Address": lambda ws, r: r.EntireRow.Address(),
    "Offset.Address": lambda ws, r: r.Offset(1, 1).Address(),
    "Resize.Address": lambda ws, r: r.Resize(2, 2).Address(),
    "CurrentRegion": lambda ws, r: r.CurrentRegion.Address(),
    "SpecialCells const": lambda ws, r: r.SpecialCells(2).Address(),
    "SpecialCells blanks": lambda ws, r: r.SpecialCells(4).Address(),
    "Cells(3).Address": lambda ws, r: r.Cells(3).Address(),
    "Item(2,2)": lambda ws, r: r.Item(2, 2).Address(),
    "HasFormula": lambda ws, r: r.HasFormula,
    "Bold=True": lambda ws, r: setattr(r.Font, "Bold", True),
    "Locked=False": lambda ws, r: setattr(r, "Locked", False),
    "Rows.Group": lambda ws, r: r.Rows.Group(),
    "Columns.Group": lambda ws, r: r.Columns.Group(),
    "Columns.AutoFit": lambda ws, r: r.Columns.AutoFit(),
    "Validation.Add": lambda ws, r: r.Validation.Add(1, 1, 1, "0", "10"),
    "FormatConditions.Add": lambda ws, r: r.FormatConditions.Add(1, 5, "=2"),
    "AddComment": lambda ws, r: r.AddComment("n"),
    "BorderAround": lambda ws, r: r.BorderAround(1, 2),
    "Select+Selection": lambda ws, r: (r.Select(), ws.Application.Selection.Address())[1],
    # formats and lines written, then read back through the range (what the cells hold isn't all a format changes)
    "NumberFormat=0.00": lambda ws, r: (setattr(r, "NumberFormat", "0.00"), r.NumberFormat)[1],
    "Interior.Color=255": lambda ws, r: (setattr(r.Interior, "Color", 255), r.Interior.Color)[1],
    "Font.Size=14": lambda ws, r: (setattr(r.Font, "Size", 14), r.Font.Size)[1],
    "HAlign=center": lambda ws, r: (setattr(r, "HorizontalAlignment", -4108), r.HorizontalAlignment)[1],
    "IndentLevel=2": lambda ws, r: (setattr(r, "IndentLevel", 2), r.IndentLevel)[1],
    "Bold then ClearFormats": lambda ws, r: (setattr(r.Font, "Bold", True), r.ClearFormats(), r.Font.Bold)[2],
    "EntireRow.Hidden": lambda ws, r: (setattr(r.EntireRow, "Hidden", True), r.EntireRow.Hidden)[1],
    "EntireColumn.Hidden": lambda ws, r: (setattr(r.EntireColumn, "Hidden", True), r.EntireColumn.Hidden)[1],
    "ColumnWidth=20": lambda ws, r: (setattr(r, "ColumnWidth", 20), r.ColumnWidth)[1],
    "RowHeight=30": lambda ws, r: (setattr(r, "RowHeight", 30), r.RowHeight)[1],
    "Rows.Group+Ungroup": lambda ws, r: (r.Rows.Group(), r.Rows.Ungroup(), ws.Rows(3).OutlineLevel)[2],
    "AutoFill down 2": lambda ws, r: r.AutoFill(r.Resize(r.Rows.Count + 2, r.Columns.Count)),
    "Find 3": lambda ws, r: (lambda f: None if f is None else f.Address())(r.Find("3")),
    "RemoveDuplicates": lambda ws, r: r.RemoveDuplicates(1, 2),
    "Formula2 SEQUENCE": lambda ws, r: setattr(r.Cells(1, 1), "Formula2", "=SEQUENCE(2,2)"),
    "FormulaArray": lambda ws, r: setattr(r, "FormulaArray", "=1+1"),
    "Hyperlinks.Add": lambda ws, r: (ws.Hyperlinks.Add(r, "https://example.com/"), r.Hyperlinks.Count)[1],
}

READS = {
    "Address rel": lambda ws, r: r.Address(False, False),
    "Address R1C1": lambda ws, r: r.Address(True, True, -4150),
    "Address R1C1 rel": lambda ws, r: r.Address(False, False, -4150, False, ws.Range("C3")),
    "FormulaR1C1 read": lambda ws, r: r.Cells(1, 1).FormulaR1C1,
    "End down": lambda ws, r: r.End(-4121).Address(),
    "End right": lambda ws, r: r.End(-4161).Address(),
    "End up": lambda ws, r: r.End(-4162).Address(),
    "End left": lambda ws, r: r.End(-4159).Address(),
    "MergeCells": lambda ws, r: r.MergeCells,
    "HasArray": lambda ws, r: r.HasArray,
    "Hyperlinks.Count": lambda ws, r: r.Hyperlinks.Count,
    "HorizontalAlignment": lambda ws, r: r.HorizontalAlignment,
    "WrapText": lambda ws, r: r.WrapText,
    "Font.Bold": lambda ws, r: r.Font.Bold,
    "Borders LineStyle": lambda ws, r: r.Borders(9).LineStyle,
    "Locked": lambda ws, r: r.Locked,
    "Cells(2,2)": lambda ws, r: r.Cells(2, 2).Address(),
    "Range(A1:B2) rel": lambda ws, r: r.Range("A1:B2").Address(),
    "Next": lambda ws, r: r.Next.Address(),
    "EntireColumn": lambda ws, r: r.EntireColumn.Address(),
    "Value2 of first": lambda ws, r: r.Cells(1, 1).Value2,
    "Text of first": lambda ws, r: r.Cells(1, 1).Text,
    "PrefixCharacter": lambda ws, r: r.Cells(1, 1).PrefixCharacter,
    "Dependents": lambda ws, r: r.Cells(1, 1).Dependents.Address(),
    "DirectPrecedents": lambda ws, r: r.Cells(1, 1).DirectPrecedents.Address(),
    "CountLarge": lambda ws, r: r.CountLarge,
    "Areas(1)": lambda ws, r: r.Areas(1).Address(),
    "NumberFormat": lambda ws, r: r.NumberFormat,
    "Font.Name": lambda ws, r: r.Font.Name,
    "Font.Color": lambda ws, r: r.Font.Color,
    "Interior.Pattern": lambda ws, r: r.Interior.Pattern,
    "VerticalAlignment": lambda ws, r: r.VerticalAlignment,
    "ShrinkToFit": lambda ws, r: r.ShrinkToFit,
    "Orientation": lambda ws, r: r.Orientation,
    "Style.Name": lambda ws, r: r.Style.Name,
    "ColumnWidth": lambda ws, r: r.ColumnWidth,
    "RowHeight": lambda ws, r: r.RowHeight,
    "EntireRow.Hidden": lambda ws, r: r.EntireRow.Hidden,
    "EntireColumn.Hidden": lambda ws, r: r.EntireColumn.Hidden,
    "OutlineLevel": lambda ws, r: r.Rows(1).OutlineLevel,
    "MergeArea": lambda ws, r: r.MergeArea.Address(),
    "Formula of first": lambda ws, r: r.Cells(1, 1).Formula,
    "Formula2 of first": lambda ws, r: r.Cells(1, 1).Formula2,
    "FormulaR1C1 of range": lambda ws, r: r.FormulaR1C1 if r.Count <= 100 else None,
    "Value2 of range": lambda ws, r: r.Value2 if r.Count <= 100 else None,
}
# what macros call often beyond CALLS (`--ops more`): fills by type, series, unmerging, styles, replaces and finds with
# their options, inserts that take formats from either side, typed text through Value2 (comtypes sets no Value,
# a property with an argument; a localized Excel names its styles in its language, so no Style by name)
MORE = {
    "UnMerge": lambda ws, r: r.UnMerge(),
    "ClearFormats": lambda ws, r: r.ClearFormats(),
    "ClearNotes": lambda ws, r: r.ClearNotes(),
    "DataSeries": lambda ws, r: r.DataSeries(),
    "AutoFill series": lambda ws, r: r.AutoFill(r.Resize(r.Rows.Count + 2, r.Columns.Count), 2),
    "AutoFill copy": lambda ws, r: r.AutoFill(r.Resize(r.Rows.Count + 2, r.Columns.Count), 1),
    "AutoFill formats": lambda ws, r: (setattr(r.Font, "Bold", True), r.AutoFill(r.Resize(r.Rows.Count + 2, r.Columns.Count), 3))[1],
    "AutoFill values": lambda ws, r: r.AutoFill(r.Resize(r.Rows.Count + 2, r.Columns.Count), 4),
    "AutoFill right": lambda ws, r: r.AutoFill(r.Resize(r.Rows.Count, r.Columns.Count + 2)),
    "WrapText=True": lambda ws, r: (setattr(r, "WrapText", True), r.WrapText)[1],
    "Orientation=90": lambda ws, r: (setattr(r, "Orientation", 90), r.Orientation)[1],
    "Italic+Underline": lambda ws, r: (setattr(r.Font, "Italic", True), setattr(r.Font, "Underline", 2), r.Font.Underline)[2],
    "ColorIndex=6": lambda ws, r: (setattr(r.Interior, "ColorIndex", 6), r.Interior.ColorIndex)[1],
    "Bottom border": lambda ws, r: (setattr(r.Borders(9), "LineStyle", 1), r.Borders(9).LineStyle)[1],
    "Formula=SUM(B:B)": lambda ws, r: setattr(r, "Formula", "=SUM(B:B)"),
    "Formula=$A$1": lambda ws, r: setattr(r, "Formula", "=$A$1&B$2"),
    "Value=TRUE": lambda ws, r: setattr(r, "Value2", True),
    "Value='=1+1": lambda ws, r: setattr(r, "Value2", "'=1+1"),
    "Value=00123": lambda ws, r: setattr(r, "Value2", "00123"),
    "Text then 00123": lambda ws, r: (setattr(r, "NumberFormat", "@"), setattr(r, "Value2", "00123"), r.Cells(1, 1).Value2)[2],
    "Value=2026/1/5": lambda ws, r: (setattr(r, "Value2", "2026/1/5"), r.Cells(1, 1).Value2)[1],
    "Value=12.5%": lambda ws, r: (setattr(r, "Value2", "12.5%"), r.Cells(1, 1).NumberFormat)[1],
    "Insert down from below": lambda ws, r: r.Insert(-4121, 1),
    "Insert right from right": lambda ws, r: r.Insert(-4161, 1),
    "EntireRow.Insert": lambda ws, r: r.EntireRow.Insert(),
    "EntireColumn.Delete": lambda ws, r: r.EntireColumn.Delete(),
    "Rows(1).Insert": lambda ws, r: r.Rows(1).Insert(),
    "Columns(1).Delete": lambda ws, r: r.Columns(1).Delete(),
    "Rows.AutoFit": lambda ws, r: r.Rows.AutoFit(),
    "Replace whole 10": lambda ws, r: r.Replace("10", "x", 1),
    "Replace in formulas": lambda ws, r: r.Replace("B", "C", 2),
    "Replace case": lambda ws, r: r.Replace("aapl", "z", 2, 1, True),
    "Find whole 10": lambda ws, r: (lambda f: None if f is None else f.Address())(r.Find("10", MISSING, -4163, 1)),
    "Find in formulas B": lambda ws, r: (lambda f: None if f is None else f.Address())(r.Find("B", MISSING, -4123, 2)),
    "Find after": lambda ws, r: (lambda f: None if f is None else f.Address())(r.Find("A", r.Cells(1, 1))),
    "Offset(-1,0)": lambda ws, r: r.Offset(-1, 0).Address(),
    "Resize(0,1)": lambda ws, r: r.Resize(0, 1).Address(),
    "Cells(0)": lambda ws, r: r.Cells(0).Address(),
    "AdvancedFilter unique": lambda ws, r: r.AdvancedFilter(1, MISSING, MISSING, True),
    "Sort desc header": lambda ws, r: r.Sort(r.Cells(1, 1), 2, MISSING, MISSING, MISSING, MISSING, MISSING, 1),
    "Sort by col 2": lambda ws, r: r.Sort(r.Columns(r.Columns.Count), 1),
    "Merge across": lambda ws, r: r.Merge(True),
    "Merge then Value": lambda ws, r: (r.Merge(), setattr(r, "Value2", 7))[1],
    "Range(A1).Value of merged": lambda ws, r: (r.Merge(), r.Cells(1, 1).Value2)[1],
    "Calculate sheet": lambda ws, r: ws.Calculate(),
    "UsedRange": lambda ws, r: (r.ClearContents(), ws.UsedRange.Address())[1],
    "SpecialCells formulas": lambda ws, r: r.SpecialCells(-4123).Address(),
    "SpecialCells visible": lambda ws, r: r.SpecialCells(12).Address(),
    "SpecialCells last": lambda ws, r: r.SpecialCells(11).Address(),
    "SpecialCells numbers": lambda ws, r: r.SpecialCells(2, 1).Address(),
}
MISSING = None  # VARIANT.missing on the Excel side

# reads whose answer for a whole column or row is a million values: left out there
BIG_READS = {"Value read", "Text read", "HasFormula"}


def norm(v):
    if v is None or isinstance(v, (bool, str)):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (list, tuple)):
        return [norm(x) for x in v]
    try:
        return [norm(x) for x in list(v)]
    except Exception:  # noqa: BLE001
        return "<object>"


def setup(ws, side, state, missing):
    if side == "ycgrid":
        ws.Range("A1:E6").Value2 = DATA
    else:  # comtypes takes no nested tuple as a 2-D array
        for ri, row in enumerate(DATA):
            for ci, v in enumerate(row):
                if v is not None:
                    ws.Cells(ri + 1, ci + 1).Value2 = v
    ws.Range("D2:D6").Formula = "=B2*C2"
    if state == "table":
        ws.ListObjects.Add(1, ws.Range("A1:E6"), missing, 1)
    elif state == "filter":
        ws.Range("A1:E6").AutoFilter(2, ">15")
    elif state == "merged":
        ws.Range("B3:C4").Merge()
    elif state == "protected":
        ws.Range("B:D").Locked = False
        ws.Protect()
    elif state == "arrays":
        ws.Range("G2:G4").FormulaArray = "=B2:B4*2"
        ws.Range("I2").Formula2 = "=SEQUENCE(3)"
    elif state == "hidden":
        ws.Rows(3).Hidden = True
        ws.Columns(3).Hidden = True
    elif state == "rules":  # what follows the cells beside their contents: validation, a rule, a note
        ws.Range("B2:B6").Validation.Add(3, 1, 1, "10,20,30,40,50")
        ws.Range("C2:C6").FormatConditions.Add(1, 5, "=2")
        ws.Range("B3").AddComment("n")


def marks(ws):
    """state "rules": for A1:F8, which cells have validation (V), a conditional format (F) and a note (N)."""
    out = []
    for r in range(1, 9):
        row = []
        for c in range(1, 7):
            cell = ws.Cells(r, c)
            m = ""
            try:
                cell.Validation.Type
                m += "V"
            except Exception:  # noqa: BLE001 (no validation: Excel raises on Type)
                pass
            try:
                if cell.FormatConditions.Count:
                    m += "F"
            except Exception:  # noqa: BLE001
                pass
            try:
                if cell.Comment is not None:
                    m += "N"
            except Exception:  # noqa: BLE001
                pass
            row.append(m)
        out.append(row)
    return out


def run(side, out, state, ranges, ops, comtypes_dir, exe):
    res = {}
    if side == "excel":
        import ctypes

        if comtypes_dir:
            sys.path.insert(0, comtypes_dir)
        import comtypes.client
        en_us_dispatch()
        from comtypes.automation import VARIANT

        missing = VARIANT.missing
        global MISSING
        MISSING = missing
        xl = comtypes.client.CreateObject("Excel.Application", dynamic=True)
        xl.Visible = False
        xl.DisplayAlerts = False
        pid = ctypes.c_ulong()
        ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(xl.Hwnd), ctypes.byref(pid))
        wb = xl.Workbooks.Add()
    else:
        import yc

        missing = None
        p = yc.launch(hidden=True, exe=exe, lang="en")
        yc.connect(target=p.pid)
        from yc import excel

        wb = excel.ActiveWorkbook
    try:
        for name, op in ops.items():
            for addr in ranges:
                whole = ":" in addr and addr.replace(":", "").replace(",", "").isalnum() and (addr.replace(":", "").isalpha() or addr.replace(":", "").isdigit())
                if whole and name in BIG_READS:
                    continue
                ws = wb.Worksheets.Add()
                setup(ws, side, state, missing)
                try:
                    ret, status = op(ws, ws.Range(addr)), "ok"
                except Exception:  # noqa: BLE001
                    ret, status = None, "error"
                try:
                    cells = norm(ws.Range("A1:J12").Formula)
                except Exception as e:  # noqa: BLE001
                    cells = "dump failed " + str(e)[:80]
                keep = not callable(ret) or hasattr(ret, "__iter__")  # YCGrid's VArray is callable and a value
                res[f"{name} | {addr}"] = {"status": status, "ret": norm(ret) if keep else None, "cells": cells}
                if state == "rules":
                    try:
                        res[f"{name} | {addr}"]["marks"] = marks(ws)
                    except Exception as e:  # noqa: BLE001
                        res[f"{name} | {addr}"]["marks"] = "marks failed " + str(e)[:80]
                try:
                    if side == "excel":
                        ws.Unprotect()
                    ws.Delete()
                except Exception:  # noqa: BLE001
                    pass
            print(name, flush=True)
    finally:
        if side == "excel":
            try:
                wb.Close(False)
                xl.Quit()
            except Exception:  # noqa: BLE001
                pass
            os.system(f"taskkill /F /PID {pid.value} >nul 2>&1")
        else:
            p.kill()
    with open(out, "w", encoding="utf-8") as f:
        json.dump(res, f, indent=0, default=str)


def compare(a, b):
    with open(a, encoding="utf-8") as f:
        ex = json.load(f)
    with open(b, encoding="utf-8") as f:
        yc_ = json.load(f)
    diffs = 0
    for k, e in ex.items():
        y = yc_.get(k)
        if y is None:
            continue
        why = []
        if e["status"] != y["status"]:
            why.append(f"status excel={e['status']} yc={y['status']}")
        elif e["status"] == "ok" and e["ret"] != y["ret"] and not (e["ret"] is True and y["ret"] is None):
            why.append(f"returned excel={str(e['ret'])[:80]} yc={str(y['ret'])[:80]}")
        if e["status"] == y["status"] and isinstance(e["cells"], list) and isinstance(y["cells"], list):
            cells = []
            for ri in range(min(len(e["cells"]), len(y["cells"]))):
                for ci in range(min(len(e["cells"][ri]), len(y["cells"][ri]))):
                    x, z = e["cells"][ri][ci], y["cells"][ri][ci]
                    if x != z and not (x in (None, "") and z in (None, "")):
                        cells.append(f"{chr(65 + ci)}{ri + 1}: excel={x!r} yc={z!r}")
            if cells:
                why.append("cells " + "; ".join(cells[:6]))
        if e.get("marks") != y.get("marks") and isinstance(e.get("marks"), list) and isinstance(y.get("marks"), list):
            ms = [f"{chr(65 + ci)}{ri + 1}: excel={e['marks'][ri][ci]!r} yc={y['marks'][ri][ci]!r}" for ri in range(len(e["marks"]))
                  for ci in range(len(e["marks"][ri])) if e["marks"][ri][ci] != y["marks"][ri][ci]]
            why.append("rules " + "; ".join(ms[:6]))
        if why:
            diffs += 1
            print(k, "::", " / ".join(why))
    print("differences:", diffs, "of", len(ex))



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
    ap.add_argument("side", choices=("excel", "ycgrid", "compare"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--state", default="", help="plain (default), table, filter, merged, protected, arrays, hidden, rules")
    ap.add_argument("--ranges", default="A1|B2:C3|B:B|2:3|A1:B2,D4:E5", help="ranges separated by |")
    ap.add_argument("--ops", default="calls", choices=("calls", "reads", "more"))
    ap.add_argument("--comtypes", default="", help="the folder comtypes was installed into (pip install comtypes --target)")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--names", default="", help="only the operations whose name matches this regular expression")
    a = ap.parse_args()
    if a.side == "compare":
        compare(a.files[0], a.files[1])
    else:
        ops = {"calls": CALLS, "reads": READS, "more": MORE}[a.ops]
        if a.names:
            import re

            ops = {k: v for k, v in ops.items() if re.search(a.names, k)}
        run(a.side, a.files[0], a.state, a.ranges.split("|"), ops, a.comtypes, a.exe)


if __name__ == "__main__":
    main()
