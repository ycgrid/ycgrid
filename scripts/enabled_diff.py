# SPDX-License-Identifier: Apache-2.0
r"""Which ribbon commands Excel offers in a state and which YCGrid does, compared: Excel's CommandBars.GetEnabledMso in a
hidden Excel of the script's own, YCGrid's ui.commands() in a hidden YCGrid, over the same states.

    <YCGrid>\runtime\python\python.exe -E -s scripts\enabled_diff.py excel  X.json --comtypes DIR
    <YCGrid>\runtime\python\python.exe -E -s scripts\enabled_diff.py ycgrid Y.json [--exe ycgrid.exe]
    <YCGrid>\runtime\python\python.exe -E -s scripts\enabled_diff.py compare X.json Y.json

A state is a sheet set up and a selection: plain cells, several areas, a table's cell, two grouped sheets, and a protected
sheet under each permission (Protect's arguments) with the selection locked and unlocked. Excel grays far more than a
person notices one button at a time: a protected sheet grays AutoSum, Data Validation and Define Name whatever is allowed,
and the Insert tab's objects unless Edit Objects is (measured 2026-12-14, the first run of this script found 30 such
commands enabled in YCGrid). A command Excel's hidden instance reports off in the plain state too (Insert PivotTable,
Increase Indent: it has no window to be on) says nothing and is left out.
"""
from __future__ import annotations

import argparse
import ctypes
import json
import os
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "python"))

# Excel's control id -> YCGrid's command id
MAP = {
    "SortAscendingExcel": "SortAscending", "SortDescendingExcel": "SortDescending", "SortCustomExcel": "CustomSort",
    "Filter": "ToggleFilter", "AdvancedFilterDialog": "AdvancedFilter", "TableInsertExcel": "InsertTable",
    "FormatAsTableGallery": "FormatAsTable", "ConditionalFormattingMenu": "ConditionalFormatting", "DataValidation": "DataValidation",
    "DataValidationCircleInvalid": "CircleInvalidData", "DataValidationClearValidationCircles": "ClearValidationCircles",
    "MergeCenter": "MergeCenter", "MergeCells": "MergeCells", "RemoveDuplicates": "RemoveDuplicates", "OutlineSubtotals": "Subtotal",
    "OutlineGroup": "GroupOutline", "OutlineUngroup": "UngroupOutline", "OutlineSettings": "OutlineSettings", "OutlineClear": "ClearOutline",
    "PictureInsertFromFile": "InsertPicture", "ShapesInsertGallery": "InsertShapesMenu", "SymbolInsert": "InsertSymbol",
    "HyperlinkInsert": "InsertHyperlink", "ReviewNewComment": "NewComment", "ChartInsert": "InsertChartDialog",
    "ChartTypeColumnInsertGallery": "InsertChartColumnMenu", "WordArtInsertGallery": "InsertWordArtMenu", "SlicerInsert": "InsertSlicer",
    "SheetProtect": "ProtectSheet", "NameDefine": "DefineName", "NameManager": "NameManager", "FunctionWizard": "InsertFunction",
    "AutoSum": "AutoSum", "FillDown": "FillDown", "FillRight": "FillRight", "FillUp": "FillUp", "FillLeft": "FillLeft",
    "ClearAll": "ClearAll", "ClearFormats": "ClearFormats", "Copy": "Copy", "Cut": "Cut", "FormatPainter": "FormatPainter",
    "WhatIfAnalysisMenu": "WhatIfMenu", "GoalSeek": "GoalSeek", "ScenarioManager": "ScenarioManager", "DataTable": "DataTableDialog",
    "TracePrecedents": "TracePrecedents", "TraceDependents": "TraceDependents", "TraceError": "TraceError", "ErrorChecking": "ErrorChecking",
    "SelectionPane": "SelectionPane", "SheetBackground": "SheetBackground", "PrintAreaMenu": "PrintAreaMenu",
    "WrapText": "WrapText", "Bold": "Bold", "PercentStyle": "PercentStyle", "AlignCenter": "AlignCenter", "CellFillColorPicker": "FillColor",
    "FontColorPicker": "FontColor", "CellStylesGallery": "CellStyles", "NumberFormatsDialog": "FormatCellsNumberDialog",
    "FormatCellsDialog": "FormatCellsDialog", "ShowFormulas": "ShowFormulas", "FreezePanes": "FreezePanes", "Spelling": "Spelling",
    "CellsInsertDialog": "InsertCells", "CellsDelete": "DeleteCells", "SheetRowsInsert": "InsertSheetRows",
    "SheetColumnsInsert": "InsertSheetColumns", "RowHeight": "RowHeight", "ColumnWidth": "ColumnWidth", "GoTo": "GoTo",
    "GoToSpecial": "GoToSpecial", "FindDialogExcel": "Find", "ReplaceDialog": "Replace", "SheetRename": "RenameSheet",
    "SheetInsert": "InsertSheet", "SheetDelete": "DeleteSheet", "ReviewProtectWorkbook": "ProtectWorkbook", "PrintTitles": "PrintTitles"}

DATA = [["k", "v"], ["x", 1], ["y", 2]]
ALL = {"DrawingObjects": False, "Scenarios": False, "AllowFormattingCells": True, "AllowFormattingColumns": True,
       "AllowFormattingRows": True, "AllowInsertingColumns": True, "AllowInsertingRows": True, "AllowInsertingHyperlinks": True,
       "AllowDeletingColumns": True, "AllowDeletingRows": True, "AllowSorting": True, "AllowFiltering": True, "AllowUsingPivotTables": True}
PERMISSIONS = {"default": {}, "objects": {"DrawingObjects": False}, "hyperlinks": {"AllowInsertingHyperlinks": True},
               "format_cells": {"AllowFormattingCells": True}, "sorting": {"AllowSorting": True}, "all": ALL}
ORDER = ["Password", "DrawingObjects", "Contents", "Scenarios", "UserInterfaceOnly", "AllowFormattingCells", "AllowFormattingColumns",
         "AllowFormattingRows", "AllowInsertingColumns", "AllowInsertingRows", "AllowInsertingHyperlinks", "AllowDeletingColumns",
         "AllowDeletingRows", "AllowSorting", "AllowFiltering", "AllowUsingPivotTables"]
DEFAULTS = {"Password": "", "DrawingObjects": True, "Contents": True, "Scenarios": True, "UserInterfaceOnly": False}


def states():
    """(name, setup) pairs: setup(side) builds the state; side has put, select, protect, unprotect, table, group, locked."""
    out = [("plain", lambda x: x.select("A1:B3")), ("multi", lambda x: x.select("A1:A2,C4:C5")),
           ("table", lambda x: (x.table("E1:F2"), x.select("E2"))), ("grouped", lambda x: (x.group(), x.select("A1:B3"))),
           ("rows", lambda x: x.select("2:3")), ("columns", lambda x: x.select("B:C")), ("sheet", lambda x: x.select("A1:XFD1048576")),
           ("filtered", lambda x: (x.filter("A1:B3"), x.select("A2"))), ("chart", lambda x: x.chart()),
           ("shape", lambda x: x.shape()), ("merged", lambda x: (x.merge("D5:E6"), x.select("D5"))),
           ("note", lambda x: (x.note("D5"), x.select("D5"))), ("page_layout", lambda x: (x.view(2), x.select("A1:B3"))),
           ("pivot", lambda x: (x.pivot(), x.select("H4")))]
    for locked in (True, False):
        for name, kw in PERMISSIONS.items():
            out.append((f"protected_{name}_{'locked' if locked else 'unlocked'}",
                        lambda x, kw=kw, locked=locked: (x.locked("A1:B3", locked), x.protect(kw), x.select("A1:B3"))))
    return out


def run_excel(out, comtypes_dir):
    sys.path.insert(0, comtypes_dir)
    import comtypes.client

    xl = comtypes.client.CreateObject("Excel.Application", dynamic=True)
    pid = ctypes.c_ulong()
    ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(xl.Hwnd), ctypes.byref(pid))
    results = {}
    try:
        xl.DisplayAlerts = False
        for name, setup in states():
            wb = xl.Workbooks.Add()
            while wb.Worksheets.Count < 2:
                wb.Worksheets.Add()
            ws = wb.Worksheets(1)
            ws.Activate()

            def VIEW(v):
                xl.ActiveWindow.View = v

            def PIVOT():
                pc = wb.PivotCaches().Create(1, ws.Range("A1:B3"))
                pc.CreatePivotTable(ws.Range("H3"), "P1")
                pt = ws.PivotTables("P1")
                pt.PivotFields("k").Orientation = 1
                pt.AddDataField(pt.PivotFields("v"))
            for i, row in enumerate(DATA):
                for j, v in enumerate(row):
                    ws.Cells(i + 1, j + 1).Formula = str(v)

            class Side:
                def select(self, a):
                    ws.Range(a).Select()

                def table(self, a):
                    for i, row in enumerate([["h1", "h2"], [3, 4]]):
                        for j, v in enumerate(row):
                            ws.Range(a).Cells(i + 1, j + 1).Formula = str(v)
                    ws.ListObjects.Add(1, ws.Range(a), None, 1)

                def group(self):
                    ws.Select()
                    wb.Worksheets(2).Select(False)

                def locked(self, a, v):
                    ws.Range(a).Locked = v

                def protect(self, kw):
                    ws.Protect(*[kw.get(k, DEFAULTS.get(k, False)) for k in ORDER])

                def filter(self, a):
                    ws.Range(a).AutoFilter(1, "x")

                def chart(self):
                    co = ws.ChartObjects().Add(200, 20, 200, 120)
                    co.Chart.SetSourceData(ws.Range("A1:B3"))
                    co.Select()

                def shape(self):
                    ws.Shapes.AddShape(1, 200, 20, 100, 50).Select()

                def merge(self, a):
                    ws.Range(a).Merge()

                def note(self, a):
                    ws.Range(a).AddComment("x")

                def view(self, v):
                    VIEW(v)

                def pivot(self):
                    PIVOT()

            setup(Side())
            got = {}
            for m in MAP:
                try:
                    got[m] = bool(xl.CommandBars.GetEnabledMso(m))
                except Exception:  # noqa: BLE001 - an id this Excel doesn't know
                    got[m] = None
            results[name] = got
            if ws.ProtectContents:
                ws.Unprotect("")
            wb.Close(False)
            print(name, flush=True)
    finally:
        try:
            xl.Quit()
        except Exception:  # noqa: BLE001
            pass
        os.system(f"taskkill /F /PID {pid.value} >nul 2>&1")
    with open(out, "w", encoding="utf-8") as fh:
        json.dump(results, fh, indent=0)


def run_ycgrid(out, exe):
    import yc
    from yc import excel, ui

    results = {}
    for name, setup in states():
        p = yc.launch(hidden=True, exe=exe, lang="en")
        try:
            excel.Worksheets.Add(After=excel.ActiveSheet)
            ws = excel.Worksheets(1)  # (not ActiveSheet: that proxy follows the sheet Add activates)
            ws.Activate()

            def VIEW(v):
                excel.ActiveWindow.View = v

            def PIVOT():
                pc = excel.ActiveWorkbook.PivotCaches().Create(1, ws.Range("A1:B3"))
                pc.CreatePivotTable(ws.Range("H3"), "P1")
                pt = ws.PivotTables("P1")
                pt.PivotFields("k").Orientation = 1
                pt.AddDataField(pt.PivotFields("v"))
            ws.Range("A1:B3").Value = DATA

            class Side:
                def select(self, a):
                    ws.Range(a).Select()

                def table(self, a):
                    ws.Range(a).Value = [["h1", "h2"], [3, 4]]
                    ws.ListObjects.Add(1, ws.Range(a), XlListObjectHasHeaders=1)

                def group(self):
                    excel.ActiveWorkbook.Worksheets([ws.Name, excel.Worksheets(2).Name]).Select()

                def locked(self, a, v):
                    ws.Range(a).Locked = v

                def protect(self, kw):
                    ws.Protect(**kw)

                def filter(self, a):
                    ws.Range(a).AutoFilter(1, "x")

                def chart(self):
                    co = ws.ChartObjects().Add(200, 20, 200, 120)
                    co.Chart.SetSourceData(ws.Range("A1:B3"))
                    co.Select()

                def shape(self):
                    ws.Shapes.AddShape(1, 200, 20, 100, 50).Select()

                def merge(self, a):
                    ws.Range(a).Merge()

                def note(self, a):
                    ws.Range(a).AddComment("x")

                def view(self, v):
                    VIEW(v)

                def pivot(self):
                    PIVOT()

            setup(Side())
            ui._rq("ui.input", script="w:6")
            have = {c["id"]: c.get("enabled") for c in ui.commands()}
            results[name] = {m: have.get(y) for m, y in MAP.items()}
        finally:
            p.kill()
        print(name, flush=True)
    with open(out, "w", encoding="utf-8") as fh:
        json.dump(results, fh, indent=0)


def compare(fx, fy):
    with open(fx, encoding="utf-8") as fh:
        x = json.load(fh)
    with open(fy, encoding="utf-8") as fh:
        y = json.load(fh)
    plain = x.get("plain", {})
    n = 0
    for state in x:
        for m, want in x[state].items():
            got = y.get(state, {}).get(m)
            if want is None or got is None or plain.get(m) is not True:
                continue  # an id this Excel doesn't know, a command YCGrid hasn't, or one off already in the plain state
            if want != got:
                n += 1
                print(f"{state}: {MAP[m]} ({m}) Excel {'on' if want else 'off'}, YCGrid {'on' if got else 'off'}")
    print(f"{n} difference(s)")
    return 1 if n else 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("side", choices=("excel", "ycgrid", "compare"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--comtypes", default="")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    a = ap.parse_args()
    if a.side == "excel":
        run_excel(a.files[0], a.comtypes)
    elif a.side == "ycgrid":
        run_ycgrid(a.files[0], a.exe)
    else:
        return compare(a.files[0], a.files[1])
    return 0


if __name__ == "__main__":
    sys.exit(main())
