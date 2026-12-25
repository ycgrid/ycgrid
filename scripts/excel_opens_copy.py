# SPDX-License-Identifier: Apache-2.0
r"""The copies YCGrid saves as .xlsx, opened in Excel itself.

    <YCGrid>\runtime\python\python.exe -E -s scripts\excel_opens_copy.py [--only books,codes,formulas,from_excel] [--exe path]

Excel calls a whole workbook damaged for one thing in it that its reader doesn't take (a number format code, a text of
more than 255 characters in a formula, a link to a workbook it has no list of), and a copy nobody can open is worse
than none. Four parts, with a hidden YCGrid and a hidden Excel of the script's own (never one the person runs; ended
by its own process id):

  books     workbooks with one kind of thing each (values and texts of every kind, the limits of a cell, a row and a
            formula, validation, conditional formats, tables, names, printing, outlines, protection, views, notes,
            hyperlinks, shapes, charts, filters, a long list with a PivotTable) and the compatibility workbook
            (tests/compat): each opens, and the cells noted hold what YCGrid's held
  codes     every number format code of tests/data/excel_format_codes.json (what people type, and each character and
            mark in each place: some 1,850 that YCGrid takes), in workbooks of 150; for a workbook Excel refuses, its
            codes again one a workbook, which names the code
  formulas  every formula measured in Excel (measure_excel_functions.py) and the shapes those don't have (a table's
            columns, names, 3-D references, LET and LAMBDA, spills): Excel recalculates the copy and has YCGrid's
            values; and the formulas past Excel's limits (a text of 600 characters, 70 functions deep), which open
  from_excel  workbooks Excel makes, opened in YCGrid, which shows what Excel showed: one that reads another workbook
            ([1]Data!A1, a name, a range), whose copy also opens in Excel; a Strict Open XML Spreadsheet, whose dates
            are ISO texts; one with the formulas of the part above, as Excel writes them; and one whose formulas
            are written plain (no array formulas, as before Excel 365), each of which Excel reads for one value

Exit code 1 when Excel refuses a copy or reads a cell differently, 2 when there is no Excel on this machine.
"""
import argparse
import json
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import measure_excel_functions as M  # noqa: E402

# Opens every workbook of plan.json and writes what its cells hold (recalculated first where the plan says so). An
# Excel that was already running is somebody's: when it answers in place of a new one, nothing is done with it.
PS = r"""param([string]$Dir)
Add-Type @"
using System; using System.Runtime.InteropServices;
public class W32x { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); }
"@
$plan = Get-Content -Raw -Encoding UTF8 (Join-Path $Dir 'plan.json') | ConvertFrom-Json
$sw = New-Object IO.StreamWriter((Join-Path $Dir 'excel.jsonl'), $false, (New-Object Text.UTF8Encoding($false)))
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
try { $xl = New-Object -ComObject Excel.Application } catch { $sw.WriteLine('{"none":true}'); $sw.Close(); exit 2 }
$xlpid = [uint32]0
[void][W32x]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlpid)
if ($before -contains $xlpid) { $sw.WriteLine('{"busy":true}'); $sw.Close(); exit 3 }
function Shown($v) {
  if ($v -is [object[,]]) { $v = $v[1, 1] }
  if ($null -eq $v) { return [ordered]@{ kind = 'empty'; value = '' } }
  if ($v -is [int]) { return [ordered]@{ kind = 'error'; value = [string]$v } }
  if ($v -is [double]) { return [ordered]@{ kind = 'number'; value = $v.ToString('R', [Globalization.CultureInfo]::InvariantCulture) } }
  if ($v -is [bool]) { return [ordered]@{ kind = 'bool'; value = [string]$v } }
  return [ordered]@{ kind = 'string'; value = [string]$v }
}
try {
  $xl.DisplayAlerts = $false
  $xl.AutomationSecurity = 3
  $sw.WriteLine((ConvertTo-Json -Compress -InputObject ([ordered]@{ excel = ([string]$xl.Version + ' build ' + [string]$xl.Build) })))
  foreach ($f in $plan.files) {
    $o = [ordered]@{ name = $f.name; ok = $true; why = ''; values = @(); texts = @() }
    try { $wb = $xl.Workbooks.Open((Join-Path $Dir $f.name), 0, $true) } catch {
      $o.ok = $false; $o.why = $_.Exception.Message
      $sw.WriteLine((ConvertTo-Json -Compress -Depth 5 -InputObject $o)); continue
    }
    try {
      if ($f.recalc) { $xl.CalculateFullRebuild() }
      $vals = @(); $texts = @()
      foreach ($c in $f.cells) {
        $cell = $wb.Worksheets.Item([int]$c.s).Range([string]$c.a)
        $vals += ,(Shown $cell.Value2)
        if ($f.recalc) { $texts += [string]$cell.Formula2 }
      }
      $o.values = $vals; $o.texts = $texts
    } catch { $o.why = 'read: ' + $_.Exception.Message }
    $wb.Close($false)
    $sw.WriteLine((ConvertTo-Json -Compress -Depth 5 -InputObject $o))
  }
} finally {
  $sw.Close()
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep 2
  if ($xlpid -ne 0) { Stop-Process -Id $xlpid -Force -ErrorAction SilentlyContinue }
}
"""


class NoExcel(Exception):
    pass


def excel_reads(folder: str, files: list[dict]) -> dict[str, dict]:
    """What Excel reads of each {name, cells: [{s, a}], recalc}: {name: {ok, why, values, texts}}."""
    with open(os.path.join(folder, "plan.json"), "w", encoding="utf-8") as f:
        json.dump({"files": files}, f, ensure_ascii=False)
    script = os.path.join(folder, "read.ps1")
    with open(script, "w", encoding="utf-8-sig") as f:
        f.write(PS)
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, "-Dir", folder], capture_output=True, timeout=600 + 4 * len(files), check=False)
    out: dict[str, dict] = {}
    with open(os.path.join(folder, "excel.jsonl"), encoding="utf-8-sig") as f:
        for line in f:
            if not line.strip():
                continue
            g = json.loads(line)
            if g.get("none"):
                raise NoExcel("there is no Excel on this machine: nothing was checked")
            if g.get("busy"):
                raise NoExcel("an Excel that was already running answered: it is left as it is, and nothing was checked (close it, or run this again)")
            if "name" in g:
                for v in g["values"]:
                    if v["kind"] == "error":
                        v["value"] = M.ERRORS.get(int(v["value"]), v["value"])
                out[g["name"]] = g
    return out


def plain(v):
    return v if isinstance(v, (int, float, str, bool, type(None))) else str(v)


def agrees(excel: dict, here) -> bool:
    if excel["kind"] == "number" and isinstance(here, str):  # (a decimal number of more digits than a double holds)
        try:
            here = float(here)
        except ValueError:
            pass
    return M.agrees(excel, here)


class Tries:
    """The calls a builder makes: one that YCGrid refuses (a row 5,000 points high) is noted, and the workbook goes on."""

    def __init__(self):
        self.log = []

    def __call__(self, label, f):
        try:
            f()
            self.log.append((label, "ok"))
            return True
        except Exception as e:  # noqa: BLE001
            self.log.append((label, f"{type(e).__name__}: {str(e)[:90]}"))
            return False


def S(obj, name, value):
    return lambda: setattr(obj, name, value)


def grid(ws, rows=6, cols=4):
    ws.Range("A1").Resize(rows, cols).Value = [[(r + 1) * 10 + c for c in range(cols)] for r in range(rows)]


OUT = ""       # the folder of this run
BUILDERS = {}  # name -> function(X, ws, t), which may return the cells of the first sheet to compare


def build(f):
    BUILDERS[f.__name__] = f
    return f


# ---- values, formats, a long list
@build
def values(X, ws, t):
    ws.Name = "Values \u503c's"
    rows = [["text", "'0050", "line1\nline2", "tab\there", 'quote "q"', "<&>", "  spaces  ", "\U0001f600 emoji", "\uff83\uff7d\uff84", "x" * 300],
            [1, -2.5, 1e-300, 1e300, 0.1 + 0.2, 123456789012345, 0, 1 / 3, 2**53, -0.0],
            [True, False, "=1/0", "=NA()", '=""', "=A2+B2", "=SUM(A2:J2)", '=IF(A3,"y","n")', "=TODAY()>0", "=A1&B1"]]
    ws.Range("A1:J3").Formula = rows
    ws.Range("A5").Value = "cr\r\nlf"
    ws.Range("B5").Value = "bell\x07"
    ws.Range("C5").Value = "_x000D_ literal"
    ws.Range("D5").Value = "\ufffe\uffff marks"
    ws.Range("A7").Formula2 = "=SEQUENCE(3,2)"
    ws.Range("D7").Formula2 = "=LET(a,A2,b,B2,a*b)"
    ws.Range("E7").Formula2 = "=LAMBDA(x,x*2)(21)"
    ws.Range("A11").Formula = '=TS_PART(1729658400.123456789,"ns")'
    ws.Range("B11").Formula = "=DECIMAL.SCALE(1.25,2)"
    ws.Range("C11").Formula = '=PY("1+1")'
    return ["A1", "B1", "C1", "E1", "F1", "G1", "A2", "B2", "F2", "H2", "A5", "C5"]


@build
def formats(X, ws, t):
    ws.Name = "Formats"
    ws.Range("A1:A8").Value = [[1234.5678]] * 8
    for i, f in enumerate(["0.00", "#,##0", "0.0%", "0.00E+00", "yyyy/m/d h:mm", '"NT$"#,##0.00', "[Red]0.0;[Blue]-0.0", "# ?/?"]):
        ws.Range(f"A{i + 1}").NumberFormat = f
    r = ws.Range("C1:E3")
    r.Value = [[1, 2, 3], [4, 5, 6], [7, 8, 9]]
    r.Font.Bold = True
    r.Font.Size = 14
    r.Font.Color = 255
    r.Interior.Color = 65535
    r.Borders.LineStyle = 1
    ws.Range("C5:E5").Merge()
    ws.Range("C5").Value = "merged"
    ws.Range("G1").Value = "wrap this long text please"
    ws.Range("G1").WrapText = True
    ws.Rows("8:9").Hidden = True
    ws.Columns("I").Hidden = True
    ws.Range("C1:E3").FormatConditions.Add(1, 5, "=4").Interior.Color = 255
    ws.Range("K1").Validation.Add(3, 1, 1, "Buy,Sell")
    ws.Range("K2").AddComment("a note")
    ws.Hyperlinks.Add(ws.Range("K3"), "https://example.com/", TextToDisplay="link")
    ws.Range("A12:B12").Value = [["h1", "h2"]]
    ws.Range("A13:B15").Value = [[1, "a"], [2, "b"], [3, "c"]]
    ws.ListObjects.Add(1, ws.Range("A12:B15"), XlListObjectHasHeaders=1)
    ws.Range("D13").Formula = "=SUM(Table1[h1])"
    X.ActiveWorkbook.Names.Add("Rate", "=0.05")
    X.ActiveWorkbook.Names.Add("Block", "=Formats!$C$1:$E$3")
    ws.Range("G5").Formula = "=SUM(Block)*Rate"
    ws2 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    ws2.Name = "hidden sheet"
    ws2.Range("A1").Value = 5
    ws2.Visible = False
    ws3 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    ws3.Name = "\u7a7a\u767d \u8868"
    ws3.Range("B2").Formula = "='hidden sheet'!A1+Formats!C1"
    return ["A1", "C1", "E3", "C5", "A13", "B15", "D13", "G5"]


@build
def long_list(X, ws, t):
    ws.Name = "Trades"
    r = random.Random(3)
    n = 20000
    ws.Range("A1:G1").Value = [["Date", "Symbol", "Side", "Qty", "Price", "Amount", "Note"]]
    ws.Range(f"A2:E{n + 1}").Value = [[46000 + i % 300, f"S{r.randrange(97)}", r.choice(["Buy", "Sell"]), r.randint(1, 900), round(r.uniform(10, 900), 2)] for i in range(n)]
    ws.Range(f"F2:F{n + 1}").Formula = "=D2*E2"
    ws.Range(f"A2:A{n + 1}").NumberFormat = "yyyy/m/d"
    ws.Range("I1").Formula = f'=SUMIFS(F2:F{n + 1},B2:B{n + 1},"S3")'
    ws.Range("I2").Formula2 = f"=UNIQUE(B2:B{n + 1})"
    ws.Range(f"A1:G{n + 1}").AutoFilter(3, "Buy")
    pt = X.ActiveWorkbook.PivotCaches().Create(1, f"'Trades'!R1C1:R{n + 1}C7").CreatePivotTable(ws.Range("L3"), "P1")
    pt.PivotFields("Symbol").Orientation = 1
    pt.AddDataField(pt.PivotFields("Qty"), "Sum of Qty", -4157)
    ws.ChartObjects().Add(600, 20, 400, 250).Chart.SetSourceData(ws.Range("D1:E200"))
    return ["A1", "B1", "D1", "D2", "F2", f"F{n + 1}", "I1"]


# ---- limits
@build
def wide_col(X, ws, t):
    grid(ws)
    for w, col in ((255, "B"), (256, "C"), (300, "D"), (1000, "E"), (0, "F"), (0.5, "G")):
        t(f"ColumnWidth {w}", S(ws.Columns(col), "ColumnWidth", w))
    t("read back", lambda: t.log.append(("widths", str([ws.Columns(c).ColumnWidth for c in "BCDEFG"]))))


@build
def tall_row(X, ws, t):
    grid(ws)
    for h, row in ((409.5, 2), (410, 3), (600, 4), (5000, 5), (0, 6), (0.3, 7)):
        t(f"RowHeight {h}", S(ws.Rows(row), "RowHeight", h))
    t("read back", lambda: t.log.append(("heights", str([ws.Rows(r).RowHeight for r in range(2, 8)]))))


@build
def big_font(X, ws, t):
    grid(ws)
    for i, size in enumerate((409, 410, 500, 1, 0.5, 1000)):
        t(f"Font.Size {size}", S(ws.Range(f"A{i + 1}").Font, "Size", size))
    t("long font name", S(ws.Range("B1").Font, "Name", "F" * 120))
    t("font name marks", S(ws.Range("B2").Font, "Name", 'A<&"\'>B'))
    t("font name cjk", S(ws.Range("B3").Font, "Name", "\u5fae\u8edf\u6b63\u9ed1\u9ad4"))
    t("font name empty", S(ws.Range("B4").Font, "Name", ""))


@build
def indent_orient(X, ws, t):
    grid(ws)
    for i, v in enumerate((15, 250, 251, 300)):
        t(f"IndentLevel {v}", S(ws.Range(f"A{i + 1}"), "IndentLevel", v))
    for i, v in enumerate((90, -90, 45, -4166, -4170, -4171, -4128, 180, 255)):
        t(f"Orientation {v}", S(ws.Range(f"B{i + 1}"), "Orientation", v))
    for i, v in enumerate((-4108, -4131, -4152, 5, -4130, 7, -4117, 1)):
        t(f"HorizontalAlignment {v}", S(ws.Range(f"C{i + 1}"), "HorizontalAlignment", v))
    for i, v in enumerate((-4108, -4160, -4107, -4130, -4117)):
        t(f"VerticalAlignment {v}", S(ws.Range(f"D{i + 1}"), "VerticalAlignment", v))
    t("ShrinkToFit", S(ws.Range("A1"), "ShrinkToFit", True))
    t("ReadingOrder", S(ws.Range("A2"), "ReadingOrder", -5004))
    t("AddIndent", S(ws.Range("A3"), "AddIndent", True))


@build
def zoom(X, ws, t):
    grid(ws)
    for v in (400, 10, 500, 5, 100.5):
        t(f"Zoom {v}", S(X.ActiveWindow, "Zoom", v))
    t("zoom now", lambda: t.log.append(("zoom", str(X.ActiveWindow.Zoom))))


@build
def zoom_small(X, ws, t):
    grid(ws)
    t("Zoom 10", S(X.ActiveWindow, "Zoom", 10))


@build
def long_text(X, ws, t):
    t("32767", S(ws.Range("A1"), "Value", "x" * 32767))
    t("40000", S(ws.Range("A2"), "Value", "y" * 40000))
    t("REPT 32767", S(ws.Range("A3"), "Formula", '=REPT("z",32767)'))
    t("REPT 40000", S(ws.Range("A4"), "Formula", '=REPT("z",40000)'))
    t("emoji 20000", S(ws.Range("A5"), "Value", "\U0001f600" * 20000))
    t("cjk 32767", S(ws.Range("A6"), "Value", "\u5b57" * 32767))
    return {"A1": "x" * 32767}


@build
def long_formula(X, ws, t):
    t("8000 chars", S(ws.Range("A1"), "Formula", "=" + "+".join(["1"] * 4000)))
    t("10000 chars", S(ws.Range("A2"), "Formula", "=" + "+".join(["1"] * 5000)))
    t("nesting 70", S(ws.Range("A3"), "Formula", "=" + "(" * 70 + "1" + ")" * 70))
    t("300 args", S(ws.Range("A4"), "Formula", "=SUM(" + ",".join(["1"] * 300) + ")"))
    t("IF nesting 70", S(ws.Range("A5"), "Formula", "=" + "IF(1," * 70 + "1" + ",0)" * 70))
    t("long string in formula", S(ws.Range("A6"), "Formula", '="' + "a" * 300 + '"'))
    t("300 unions", S(ws.Range("A7"), "Formula", "=SUM(" + ",".join(f"B{i}" for i in range(1, 301)) + ")"))


@build
def extreme_numbers(X, ws, t):
    for i, v in enumerate((1.7976931348623157e308, 9.99999999999999e307, 5e-324, 1e-310, -1e-320, 2.2250738585072014e-308, -0.0, 1e15, 123456789012345678, 0.1 + 0.2, 4.35 * 100)):
        t(f"number {v!r}", S(ws.Range(f"A{i + 1}"), "Value2", v))
    t("date max", S(ws.Range("B1"), "Value2", 2958465.99999))
    t("date past max", S(ws.Range("B2"), "Value2", 2958466))
    t("negative date", S(ws.Range("B3"), "Value2", -1))
    t("date formats", S(ws.Range("B1:B3"), "NumberFormat", "yyyy/m/d h:mm:ss"))
    t("big formula", S(ws.Range("C1"), "Formula", "=1E307*10"))
    t("tiny formula", S(ws.Range("C2"), "Formula", "=1E-307/1E10"))


@build
def errors_all(X, ws, t):
    for i, f in enumerate(("=1/0", "=NA()", "=#REF!", "=#NULL!", "=#NUM!", "=#NAME?", "=#VALUE!", "=nosuchname", "=SQRT(-1)", "=A1:A2 C1:C2", "=SEQUENCE(3)", "=LAMBDA(x,x)",
                           "=FILTER(A1:A2,A1:A2>9)", '=PY("1/0")', '=PY("x = ")', "=NOSUCHFN(1)", "=INDIRECT(\"zz\")", "=VLOOKUP(1,A1:B2,5,0)", "=#SPILL!", "=#CALC!",
                           "=#GETTING_DATA", "=#N/A", "=#DIV/0!", "=#FIELD!", "=#BLOCKED!", "=#CONNECT!", "=#BUSY!", "=#UNKNOWN!", "=#PYTHON!", "=#EXTERNAL!")):
        t(f"formula {f}", S(ws.Range(f"B{i + 1}"), "Formula2", f))
    ws.Range("B12").Value = "blocks the spill"
    for i, v in enumerate(("#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!", "#GETTING_DATA", "#PYTHON!", "#CONNECT!", "#BLOCKED!", "#FIELD!", "#BUSY!")):
        t(f"typed {v}", S(ws.Range(f"D{i + 1}"), "Value", v))


@build
def sheet_names(X, ws, t):
    names = ["a" * 31, "b" * 32, "a/b", "a:b", "[x]", "x?", "x*", "x\\y", "'lead", "trail'", "mid'dle", "History", "  spaces  ", "", "\u5de5\u4f5c\u8868 1", "A1", "R1C1", "TRUE", "1", "#REF!",
             "a!b", "a,b", "a;b", "a&b", "a<b>", 'a"b', "a.b", "a-b", "a=b", "a+b", "(a)", "a b", "\U0001f600", "x" * 31 + "\u5b57", "=sum", "@x", "tab\there", "nl\nx"]
    for n in names:
        s = None

        def add():
            nonlocal s
            s = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
            s.Name = n
            s.Range("A1").Value = 1
        ok = t(f"name {n!r}", add)
        if not ok and s is not None:
            t("  (kept as)", lambda: t.log.append(("kept", repr(s.Name))))
    t("formula across", S(ws.Range("A1"), "Formula", "=SUM('mid''dle'!A1,'a b'!A1,'a-b'!A1)"))


@build
def many_sheets(X, ws, t):
    for i in range(120):
        s = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
        s.Range("A1").Value = i


# ---- validation
@build
def dv_each(X, ws, t):
    V = lambda a: ws.Range(a).Validation  # noqa: E731
    t("whole between", lambda: V("A1").Add(1, 1, 1, "1", "10"))
    t("whole not between", lambda: V("A2").Add(1, 2, 2, "1", "10"))
    t("decimal greater", lambda: V("A3").Add(2, 3, 5, "0.5"))
    t("list literal", lambda: V("A4").Add(3, 1, 1, "Buy,Sell,Hold"))
    t("list range", lambda: V("A5").Add(3, 1, 1, "=$F$1:$F$3"))
    t("date between", lambda: V("A6").Add(4, 1, 1, "2026/1/1", "2026/12/31"))
    t("time less", lambda: V("A7").Add(5, 1, 6, "12:00"))
    t("text length", lambda: V("A8").Add(6, 1, 8, "5"))
    t("custom", lambda: V("A9").Add(7, 1, 1, '=AND(LEN(A9)>1,A9<>"x")'))
    t("input only", lambda: V("A10").Add(0))
    t("formula bounds", lambda: V("A11").Add(1, 1, 1, "=MIN($F$1:$F$3)", "=MAX($F$1:$F$3)+100"))
    t("messages", lambda: (setattr(V("A4"), "InputTitle", "Side"), setattr(V("A4"), "InputMessage", "Buy or Sell\nline 2 <&>"), setattr(V("A4"), "ErrorTitle", "No"),
                           setattr(V("A4"), "ErrorMessage", 'Pick "one"'), setattr(V("A4"), "ShowInput", True), setattr(V("A4"), "ShowError", True)))
    t("no dropdown", S(V("A5"), "InCellDropdown", False))
    t("ignore blank off", S(V("A1"), "IgnoreBlank", False))
    t("warning", lambda: V("B1").Add(1, 2, 1, "1", "10"))
    t("information", lambda: V("B2").Add(1, 3, 1, "1", "10"))
    t("whole column", lambda: ws.Range("H:H").Validation.Add(3, 1, 1, "a,b"))
    t("many areas", lambda: ws.Range("J1:J3,K5,L7:M9").Validation.Add(1, 1, 1, "1", "5"))
    ws.Range("F1:F3").Value = [[1], [2], [3]]


@build
def dv_long_list(X, ws, t):
    t("list of 300 chars", lambda: ws.Range("A1").Validation.Add(3, 1, 1, ",".join(f"S{i:03d}" for i in range(60))))
    t("list of 2000 chars", lambda: ws.Range("A2").Validation.Add(3, 1, 1, ",".join(f"S{i:04d}" for i in range(330))))
    t("list with quotes", lambda: ws.Range("A3").Validation.Add(3, 1, 1, 'a "b",c\'d,<e>&f'))
    t("list cjk", lambda: ws.Range("A4").Validation.Add(3, 1, 1, "\u8cb7,\u8ce3"))


@build
def dv_long_msgs(X, ws, t):
    t("add", lambda: ws.Range("A1").Validation.Add(1, 1, 1, "1", "10"))
    v = ws.Range("A1").Validation
    t("InputTitle 40", S(v, "InputTitle", "T" * 40))
    t("InputMessage 300", S(v, "InputMessage", "M" * 300))
    t("ErrorTitle 40", S(v, "ErrorTitle", "E" * 40))
    t("ErrorMessage 300", S(v, "ErrorMessage", "R" * 300))
    t("read back", lambda: t.log.append(("lengths", str([len(v.InputTitle), len(v.InputMessage), len(v.ErrorTitle), len(v.ErrorMessage)]))))


@build
def dv_other_sheet(X, ws, t):
    s = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    s.Name = "Lists here"
    s.Range("A1:A3").Value = [["x"], ["y"], ["z"]]
    t("list other sheet", lambda: ws.Range("A1").Validation.Add(3, 1, 1, "='Lists here'!$A$1:$A$3"))
    t("name", lambda: X.ActiveWorkbook.Names.Add("Sides", "='Lists here'!$A$1:$A$3"))
    t("list by name", lambda: ws.Range("A2").Validation.Add(3, 1, 1, "=Sides"))
    t("list INDIRECT", lambda: ws.Range("A3").Validation.Add(3, 1, 1, '=INDIRECT("Sides")'))


# ---- conditional formats
@build
def cf_values(X, ws, t):
    grid(ws, 12, 6)
    F = ws.Range("A1:F12").FormatConditions
    for op in range(1, 9):
        t(f"cell value op {op}", lambda op=op: setattr(F.Add(1, op, "=20", "=60").Interior, "Color", 255 + op * 4000))
    t("expression", lambda: setattr(F.Add(2, None, "=MOD(ROW(),2)=0").Font, "Bold", True))
    t("expression with quotes", lambda: setattr(F.Add(2, None, '=$A1&""="<&>"').Font, "Italic", True))
    t("font color", lambda: setattr(F.Add(1, 5, "=100").Font, "Color", 16711680))
    t("border", lambda: setattr(F.Add(1, 6, "=15").Borders, "Color", 255))
    t("number format", lambda: setattr(F.Add(1, 5, "=50"), "NumberFormat", "0.00"))
    t("own number format", lambda: setattr(F.Add(1, 5, "=55"), "NumberFormat", "[mul=100]0.0"))
    t("stop if true", lambda: setattr(F.Add(1, 5, "=58"), "StopIfTrue", False))


@build
def cf_kinds(X, ws, t):
    grid(ws, 12, 6)
    ws.Range("G1:G4").Value = [["apple"], ["banana"], [""], ["=1/0"]]
    ws.Range("H1:H4").Value = [[46000], [46380], [46381], [46390]]
    R = ws.Range
    for i, op in enumerate((0, 1, 2, 3)):
        t(f"text op {op}", lambda i=i, op=op: setattr(R("G1:G4").FormatConditions.Add(9, String="an", TextOperator=op).Interior, "Color", 65535 - i * 100))
    for i, op in enumerate(range(0, 10)):
        t(f"time period {op}", lambda i=i, op=op: setattr(R("H1:H4").FormatConditions.Add(11, DateOperator=op).Interior, "Color", 255 + i * 1000))
    for kind in (10, 13, 16, 17):
        t(f"type {kind}", lambda kind=kind: setattr(R("G1:G4").FormatConditions.Add(kind).Interior, "Color", 12345 + kind))

    def top(rank, pct, bottom):
        c = R("A1:A12").FormatConditions.AddTop10()
        c.Rank = rank
        c.Percent = pct
        c.TopBottom = 0 if bottom else 1
        c.Interior.Color = 5000 + rank
    t("top 3", lambda: top(3, False, False))
    t("bottom 20%", lambda: top(20, True, True))

    def avg(ab, sd=None):
        c = R("B1:B12").FormatConditions.AddAboveAverage()
        c.AboveBelow = ab
        if sd:
            c.NumStdDev = sd
        c.Interior.Color = 7000 + ab
    for ab in range(0, 6):
        t(f"average {ab}", lambda ab=ab: avg(ab, 2 if ab in (4, 5) else None))

    def uniq(d):
        c = R("C1:C12").FormatConditions.AddUniqueValues()
        c.DupeUnique = d
        c.Interior.Color = 9000 + d
    t("unique", lambda: uniq(0))
    t("duplicate", lambda: uniq(1))


@build
def cf_scales(X, ws, t):
    grid(ws, 12, 6)
    R = ws.Range
    t("2 colors", lambda: R("A1:A12").FormatConditions.AddColorScale(2))
    t("3 colors", lambda: R("B1:B12").FormatConditions.AddColorScale(3))

    def scale3():
        c = R("C1:C12").FormatConditions.AddColorScale(3)
        c.ColorScaleCriteria(1).Type = 0
        c.ColorScaleCriteria(1).Value = 15
        c.ColorScaleCriteria(2).Type = 5
        c.ColorScaleCriteria(2).Value = 50
        c.ColorScaleCriteria(3).Type = 4
        c.ColorScaleCriteria(3).Value = "=MAX($C$1:$C$12)"
        c.ColorScaleCriteria(1).FormatColor.Color = 255
    t("3 colors by number / percentile / formula", scale3)
    t("data bar", lambda: R("D1:D12").FormatConditions.AddDatabar())

    def bar():
        c = R("E1:E12").FormatConditions.AddDatabar()
        c.BarColor.Color = 255
        c.ShowValue = False
        c.MinPoint.Modify(0, 5)
        c.MaxPoint.Modify(3, 90)
        c.BarFillType = 0
        c.Direction = -4152
        c.NegativeBarFormat.Color.Color = 16711680
        c.AxisPosition = 1
        c.BarBorder.Type = 1
    t("data bar with settings", bar)
    for i, s in enumerate(range(1, 21)):
        def icons(s=s, i=i):
            c = R(f"F{1 + (i % 12)}").FormatConditions.AddIconSetCondition()
            c.IconSet = X.ActiveWorkbook.IconSets(s)
        t(f"icon set {s}", icons)

    def icons2():
        c = R("A1:A12").FormatConditions.AddIconSetCondition()
        c.ReverseOrder = True
        c.ShowIconOnly = True
        c.IconCriteria(2).Type = 0
        c.IconCriteria(2).Value = 30
        c.IconCriteria(2).Operator = 5
        c.IconCriteria(3).Type = 4
        c.IconCriteria(3).Value = "=$B$1"
    t("icon set with settings", icons2)


# ---- tables
def table(ws, addr="A1:C5", name=None):
    lo = ws.ListObjects.Add(1, ws.Range(addr), XlListObjectHasHeaders=1)
    if name:
        lo.Name = name
    return lo


@build
def tbl_headers_at_creation(X, ws, t):
    ws.Range("A1:H1").Value = [[5, "", "dup", "dup", 46000, True, "=1+1", "line1\nline2"]]
    ws.Range("E1").NumberFormat = "yyyy/m/d"
    ws.Range("A2:H4").Value = [[r * 8 + c for c in range(8)] for r in range(3)]
    t("table", lambda: table(ws, "A1:H4"))
    t("headers now", lambda: t.log.append(("headers", str(ws.Range("A1:H1").Value))))
    t("formula by header", S(ws.Range("J2"), "Formula", "=SUM(Table1[dup])"))


@build
def tbl_headers_edited(X, ws, t):
    ws.Range("A1:F1").Value = [["a", "b", "c", "d", "e", "f"]]
    ws.Range("A2:F4").Value = [[r * 6 + c for c in range(6)] for r in range(3)]
    t("table", lambda: table(ws, "A1:F4"))
    t("header number", S(ws.Range("A1"), "Value", 7))
    t("header blank", lambda: ws.Range("B1").ClearContents())
    t("header duplicate", S(ws.Range("C1"), "Value", "d"))
    t("header formula", S(ws.Range("E1"), "Formula", "=1+1"))
    t("header date", lambda: (setattr(ws.Range("F1"), "Value", 46000), setattr(ws.Range("F1"), "NumberFormat", "yyyy/m/d")))
    t("headers now", lambda: t.log.append(("headers", str(ws.Range("A1:F1").Value))))
    t("columns now", lambda: t.log.append(("columns", str([c.Name for c in ws.ListObjects(1).ListColumns]))))


@build
def tbl_headers_special(X, ws, t):
    ws.Range("A1:H1").Value = [["a[b]", "c#d", "e'f", "g@h", "i,j", " k ", "<&>\"", "\u6578\u91cf"]]
    ws.Range("A2:H4").Value = [[r * 8 + c for c in range(8)] for r in range(3)]
    t("table", lambda: table(ws, "A1:H4"))
    t("ref bracket", S(ws.Range("J2"), "Formula", "=SUM(Table1['[b']])"))
    t("ref escaped", S(ws.Range("J3"), "Formula", "=SUM(Table1[a'[b']])"))
    t("ref hash", S(ws.Range("J4"), "Formula", "=SUM(Table1[c'#d])"))
    t("ref cjk", S(ws.Range("J5"), "Formula", "=SUM(Table1[\u6578\u91cf])"))
    t("this row", S(ws.Range("K2"), "Formula", "=Table1[@[ k ]]*2"))


@build
def tbl_totals(X, ws, t):
    ws.Range("A1:D1").Value = [["Sym", "Qty", "Price", "Amt"]]
    ws.Range("A2:C6").Value = [[f"S{r}", r * 10, r + 0.5] for r in range(5)]
    lo = None

    def mk():
        nonlocal lo
        lo = table(ws, "A1:D6", "Trades")
    t("table", mk)
    t("calculated column", S(ws.Range("D2"), "Formula", "=[@Qty]*[@Price]"))
    t("totals", S(lo, "ShowTotals", True))
    for i, fn in enumerate((1, 2, 3, 4, 5, 6, 7, 8, 9, 0)):
        t(f"total fn {fn}", lambda fn=fn: setattr(lo.ListColumns(2 + (fn % 3)), "TotalsCalculation", fn))
    t("total label", S(ws.Range("A7"), "Value", "All"))
    t("style", S(lo, "TableStyle", "TableStyleMedium9"))
    t("banded columns", S(lo, "ShowTableStyleColumnStripes", True))
    t("first column", S(lo, "ShowTableStyleFirstColumn", True))
    t("no header arrows", S(lo, "ShowAutoFilterDropDown", False))
    t("filtered", lambda: lo.Range.AutoFilter(2, ">10"))
    t("outside ref", S(ws.Range("F2"), "Formula", "=Trades[[#Totals],[Qty]]+SUM(Trades[Amt])"))


@build
def tbl_no_header_row(X, ws, t):
    ws.Range("A1:C1").Value = [["a", "b", "c"]]
    ws.Range("A2:C4").Value = [[1, 2, 3], [4, 5, 6], [7, 8, 9]]
    lo = None

    def mk():
        nonlocal lo
        lo = table(ws, "A1:C4")
    t("table", mk)
    t("hide headers", S(lo, "ShowHeaders", False))
    t("second table without headers", lambda: ws.ListObjects.Add(1, ws.Range("F1:G3"), XlListObjectHasHeaders=2))
    t("odd name", S(lo, "Name", "T_\u8868.1"))
    t("one-row table", lambda: ws.ListObjects.Add(1, ws.Range("J1:K1"), XlListObjectHasHeaders=1))
    t("one-cell table", lambda: ws.ListObjects.Add(1, ws.Range("M1"), XlListObjectHasHeaders=1))


# ---- names
@build
def names_odd(X, ws, t):
    grid(ws)
    N = X.ActiveWorkbook.Names
    for n in ("_x", "x.y", "\\abc", "\u540d\u7a31", "A_1", "Rate2", "a?b", "ABCD1x", "R1C1x", "TRUEx", "x" * 255):
        t(f"valid {n[:20]!r}", lambda n=n: N.Add(n, "=Sheet1!$A$1"))
    for n in ("A1", "XFD1", "R1C1", "R", "C", "TRUE", "1abc", "a b", "a-b", "a!b", "a,b", "x" * 256, "", "a(b)", "a'b", "a+b", "\u540d \u7a31", "AAAA1", "XFE1", "rc"):
        t(f"bad for Excel {n[:20]!r}", lambda n=n: N.Add(n, "=Sheet1!$A$1"))
    t("constant", lambda: N.Add("K_const", "=0.05"))
    t("text", lambda: N.Add("K_text", '="a ""quoted"" <&>"'))
    t("array", lambda: N.Add("K_array", "={1,2;3,4}"))
    t("lambda", lambda: N.Add("K_lambda", "=LAMBDA(x,y,x+y)"))
    t("ref error", lambda: N.Add("K_ref", "=#REF!"))
    t("formula", lambda: N.Add("K_dyn", "=OFFSET(Sheet1!$A$1,0,0,COUNTA(Sheet1!$A:$A),1)"))
    t("union", lambda: N.Add("K_union", "=Sheet1!$A$1:$A$2,Sheet1!$C$1"))
    t("relative", lambda: N.Add("K_rel", "=Sheet1!A2"))
    t("local", lambda: ws.Names.Add("K_local", "=Sheet1!$B$1"))
    t("same name local and global", lambda: (N.Add("Both", "=1"), ws.Names.Add("Both", "=2")))
    t("hidden", lambda: N.Add("K_hidden", "=1", Visible=False))
    t("comment", lambda: setattr(N("K_const"), "Comment", "a <comment> & more"))
    t("use", S(ws.Range("F1"), "Formula", "=K_const+SUM(K_array)+K_lambda(1,2)+Both"))


@build
def external_refs(X, ws, t):
    t("book and sheet", S(ws.Range("A1"), "Formula", "=[other.xlsx]Sheet1!A1"))
    t("quoted with path", S(ws.Range("A2"), "Formula", "='C:\\data\\[other book.xlsx]Sheet 1'!$A$1"))
    t("range", S(ws.Range("A3"), "Formula", "=SUM([other.xlsx]Sheet1!A1:A3)"))
    t("name", S(ws.Range("A4"), "Formula", "=[other.xlsx]!SomeName"))
    t("two books", S(ws.Range("A5"), "Formula", "=[a.xlsx]S!A1+[b.xlsx]S!A1"))
    t("url", S(ws.Range("A6"), "Formula", "='https://example.com/x/[book.xlsx]Sheet1'!A1"))
    t("csv", S(ws.Range("A7"), "Formula", "='C:\\data\\[list.csv]list'!B2"))
    t("ycg", S(ws.Range("A8"), "Formula", "='C:\\data\\[book.ycg]Sheet1'!B2"))
    t("name to external", lambda: X.ActiveWorkbook.Names.Add("Ext", "=[other.xlsx]Sheet1!$A$1"))


# ---- printing
@build
def print_setup(X, ws, t):
    grid(ws, 80, 12)
    P = ws.PageSetup
    for name, v in (("Orientation", 2), ("PaperSize", 9), ("Zoom", 85), ("LeftMargin", 30), ("RightMargin", 30), ("TopMargin", 40), ("BottomMargin", 40), ("HeaderMargin", 15),
                    ("FooterMargin", 15), ("CenterHorizontally", True), ("CenterVertically", True), ("PrintGridlines", True), ("PrintHeadings", True), ("BlackAndWhite", True),
                    ("Draft", True), ("Order", 2), ("FirstPageNumber", 5), ("PrintComments", 1), ("PrintErrors", 2), ("PrintArea", "$A$1:$F$40"), ("PrintTitleRows", "$1:$2"),
                    ("PrintTitleColumns", "$A:$A"), ("LeftHeader", "&D &T"), ("CenterHeader", '&"Arial,Bold"&14Title &A'), ("RightHeader", "Page &P of &N"),
                    ("LeftFooter", "&F &Z"), ("CenterFooter", "&&amp <x> \"q\""), ("RightFooter", "&KFF0000red&S&U&E"), ("OddAndEvenPagesHeaderFooter", True),
                    ("DifferentFirstPageHeaderFooter", True), ("ScaleWithDocHeaderFooter", False), ("AlignMarginsHeaderFooter", False)):
        t(f"PageSetup.{name}", S(P, name, v))
    t("page break row", lambda: ws.HPageBreaks.Add(ws.Range("A20")))
    t("page break column", lambda: ws.VPageBreaks.Add(ws.Range("E1")))


@build
def print_fit(X, ws, t):
    grid(ws, 80, 12)
    P = ws.PageSetup
    t("Zoom False", S(P, "Zoom", False))
    t("FitToPagesWide", S(P, "FitToPagesWide", 1))
    t("FitToPagesTall", S(P, "FitToPagesTall", False))
    t("two print areas", S(P, "PrintArea", "$A$1:$C$10,$E$1:$F$10"))
    t("zoom 400", S(P, "Zoom", 400))
    t("zoom 10", S(P, "Zoom", 10))
    t("paper 256", S(P, "PaperSize", 256))
    t("margins 0", S(P, "LeftMargin", 0))
    t("big margins", S(P, "TopMargin", 5000))


@build
def print_long_header(X, ws, t):
    grid(ws)
    P = ws.PageSetup
    t("header 255", S(P, "CenterHeader", "h" * 255))
    t("header 300", S(P, "LeftHeader", "H" * 300))
    t("footer 1000", S(P, "CenterFooter", "f" * 1000))
    t("lengths", lambda: t.log.append(("lengths", str([len(P.CenterHeader), len(P.LeftHeader), len(P.CenterFooter)]))))


# ---- outline, protection, views
@build
def outline(X, ws, t):
    grid(ws, 40, 10)
    t("group rows", lambda: ws.Rows("3:10").Group())
    t("group inner", lambda: ws.Rows("4:6").Group())
    for k in range(6):
        t(f"deeper {k}", lambda: ws.Rows("5:5").Group())
    t("group columns", lambda: ws.Columns("B:D").Group())
    t("collapse", lambda: ws.Outline.ShowLevels(1, 1))
    t("summary above", S(ws.Outline, "SummaryRow", 0))
    t("summary left", S(ws.Outline, "SummaryColumn", -4131))
    t("hidden rows", S(ws.Rows("20:22"), "Hidden", True))
    t("subtotal", lambda: ws.Range("A1:D19").Subtotal(1, -4157, [2, 3]))


@build
def protect_sheet(X, ws, t):
    grid(ws)
    t("unlock", S(ws.Range("A1:B2"), "Locked", False))
    t("formula hidden", S(ws.Range("C1"), "FormulaHidden", True))
    t("allow edit range", lambda: ws.Protection.AllowEditRanges.Add("Inputs", ws.Range("D1:D5"), "pw2"))
    t("allow edit range 2", lambda: ws.Protection.AllowEditRanges.Add("Free <&> \u5340", ws.Range("A5:B6")))
    t("protect", lambda: ws.Protect("s3cret \u5bc6", True, True, True, False, True, True, True, True, True, True, True, True, True, True, True))
    s = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    t("protect without password", lambda: s.Protect())
    t("selection", S(s, "EnableSelection", 1))


@build
def protect_book(X, ws, t):
    grid(ws)
    X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    t("protect structure", lambda: X.ActiveWorkbook.Protect("book pw", True, False))


@build
def protect_book_windows(X, ws, t):
    grid(ws)
    t("protect structure and windows", lambda: X.ActiveWorkbook.Protect(None, True, True))


@build
def views(X, ws, t):
    grid(ws, 60, 20)
    W = X.ActiveWindow
    t("select", lambda: ws.Range("C5").Select())
    t("freeze", S(W, "FreezePanes", True))
    t("gridlines", S(W, "DisplayGridlines", False))
    t("headings", S(W, "DisplayHeadings", False))
    t("zeros", S(W, "DisplayZeros", False))
    t("formulas", S(W, "DisplayFormulas", True))
    t("zoom", S(W, "Zoom", 85))
    t("tab color", S(ws.Tab, "Color", 255))
    t("scroll", lambda: (setattr(W, "ScrollRow", 30), setattr(W, "ScrollColumn", 8)))
    t("multi selection", lambda: ws.Range("E7:F9,H12,J3:J4").Select())
    s = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    grid(s, 30, 8)
    t("split", lambda: (s.Range("D6").Select(), setattr(X.ActiveWindow, "Split", True)))
    t("rtl", S(s, "DisplayRightToLeft", True))
    t("page break preview", S(X.ActiveWindow, "View", 2))
    s3 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    t("page layout", S(X.ActiveWindow, "View", 3))
    t("tab theme color", S(s3.Tab, "ThemeColor", 5))
    t("center columns", S(X.ActiveWindow, "CenterColumns", "C"))


@build
def hidden_sheets(X, ws, t):
    grid(ws)
    s2 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    s3 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    s4 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    s2.Range("A1").Value = 2
    t("activate third", lambda: s3.Activate())
    t("hide first", S(ws, "Visible", False))
    t("very hidden second", S(s2, "Visible", 2))
    t("select two", lambda: X.Worksheets([3, 4]).Select())


# ---- text, notes, links
@build
def rich_text(X, ws, t):
    ws.Range("A1").Value = "plain bold red small super sub strike"
    C = lambda a, b: ws.Range("A1").Characters(a, b).Font  # noqa: E731
    t("bold", S(C(7, 4), "Bold", True))
    t("color", S(C(12, 3), "Color", 255))
    t("size", S(C(16, 5), "Size", 8))
    t("super", S(C(22, 5), "Superscript", True))
    t("sub", S(C(28, 3), "Subscript", True))
    t("strike", S(C(32, 6), "Strikethrough", True))
    t("font", S(C(1, 5), "Name", "Courier New"))
    t("underline", S(C(1, 5), "Underline", 2))
    ws.Range("A2").Value = "line1\nline2 <&> \"q\" \U0001f600 \u4e2d\u6587"
    t("rich with newline", S(ws.Range("A2").Characters(1, 5).Font, "Italic", True))
    t("rich on emoji", S(ws.Range("A2").Characters(20, 3).Font, "Bold", True))
    ws.Range("A3").Value = "  lead and trail  "
    t("rich with spaces", S(ws.Range("A3").Characters(1, 3).Font, "Bold", True))
    ws.Range("A4").Value = "_x000D_ text"
    t("rich with escape", S(ws.Range("A4").Characters(1, 3).Font, "Bold", True))
    return {"A1": "plain bold red small super sub strike", "A3": "  lead and trail  ", "A4": "_x000D_ text"}


@build
def notes(X, ws, t):
    grid(ws)
    t("note", lambda: ws.Range("A1").AddComment("plain"))
    t("note marks", lambda: ws.Range("A2").AddComment("<&> \"q\" 'a'\nline 2\ttab \U0001f600 \u4e2d\u6587"))
    t("note long", lambda: ws.Range("A3").AddComment("n" * 40000))
    t("note visible", lambda: setattr(ws.Range("A1").Comment, "Visible", True))
    t("note sized", lambda: (setattr(ws.Range("A2").Comment.Shape, "Width", 300), setattr(ws.Range("A2").Comment.Shape, "Height", 120)))
    t("note on merged", lambda: (ws.Range("C1:D2").Merge(), ws.Range("C1").AddComment("merged")))
    t("note far", lambda: ws.Range("XFD1048576").AddComment("far"))
    t("threaded", lambda: ws.Range("B1").AddCommentThreaded("threaded <&>"))
    t("reply", lambda: ws.Range("B1").CommentThreaded.AddReply("reply"))
    t("note control chars", lambda: ws.Range("A4").AddComment("bell\x07 cr\r\nlf"))


@build
def links(X, ws, t):
    H = ws.Hyperlinks
    R = ws.Range
    t("web", lambda: H.Add(R("A1"), "https://example.com/a?b=1&c=2#frag", TextToDisplay="web"))
    t("place", lambda: H.Add(R("A2"), "", "Sheet1!C5", TextToDisplay="place"))
    t("place quoted", lambda: H.Add(R("A3"), "", "'Sheet1'!A1:B2", ScreenTip="tip <&> \"q\"", TextToDisplay="quoted"))
    t("mail", lambda: H.Add(R("A4"), "mailto:someone@example.com?subject=Hi there", TextToDisplay="mail"))
    t("file", lambda: H.Add(R("A5"), "C:\\data\\my file.xlsx", TextToDisplay="file"))
    t("unc", lambda: H.Add(R("A6"), "\\\\server\\share\\a b.pdf", TextToDisplay="unc"))
    t("cjk and spaces", lambda: H.Add(R("A7"), "https://example.com/\u8def\u5f91/a b.html", TextToDisplay="cjk"))
    t("range", lambda: H.Add(R("C1:D3"), "https://example.com/", TextToDisplay="range"))
    t("long tip", lambda: H.Add(R("A8"), "https://example.com/", ScreenTip="t" * 300, TextToDisplay="tip"))
    t("relative", lambda: H.Add(R("A9"), "other.xlsx", "Sheet1!A1", TextToDisplay="rel"))
    t("function", S(R("A10"), "Formula", '=HYPERLINK("https://example.com/?q=<&>","fn")'))
    t("typed url", S(R("A11"), "Value", "https://example.com/typed"))
    t("odd", lambda: H.Add(R("A12"), "not a url at all <>\"", TextToDisplay="odd"))
    t("empty", lambda: H.Add(R("A13"), "", "", TextToDisplay="empty"))
    t("bad place", lambda: H.Add(R("A14"), "", "NoSuchSheet!A1", TextToDisplay="bad place"))
    t("name place", lambda: H.Add(R("A15"), "", "SomeName", TextToDisplay="name"))


@build
def links_long(X, ws, t):
    t("url 2079", lambda: ws.Hyperlinks.Add(ws.Range("A1"), "https://example.com/" + "a" * 2059, TextToDisplay="2079"))
    t("url 2080", lambda: ws.Hyperlinks.Add(ws.Range("A2"), "https://example.com/" + "b" * 2060, TextToDisplay="2080"))
    t("url 5000", lambda: ws.Hyperlinks.Add(ws.Range("A3"), "https://example.com/" + "c" * 5000, TextToDisplay="5000"))
    t("function 5000", S(ws.Range("A4"), "Formula", '=HYPERLINK("https://example.com/' + "d" * 240 + '","x")'))


# ---- objects
@build
def shapes(X, ws, t):
    grid(ws)
    Sh = ws.Shapes
    for i, kind in enumerate((1, 5, 9, 7, 13, 92, 33, 183)):
        t(f"shape {kind}", lambda i=i, kind=kind: Sh.AddShape(kind, 10 + i * 60, 120, 50, 40))
    t("text", lambda: setattr(Sh.AddShape(1, 10, 200, 160, 50).TextFrame2.TextRange, "Text", "text <&> \"q\"\nline 2 \u4e2d\u6587"))
    t("textbox", lambda: setattr(Sh.AddTextbox(1, 200, 200, 160, 50).TextFrame.Characters(), "Text", "box"))
    t("line", lambda: Sh.AddLine(10, 280, 200, 300))
    t("connector", lambda: Sh.AddConnector(2, 10, 320, 200, 360))
    t("named", lambda: setattr(Sh.AddShape(1, 300, 280, 50, 40), "Name", "Odd <&> \"name\" \u5f62"))
    t("alt text", lambda: setattr(Sh.AddShape(1, 380, 280, 50, 40), "AlternativeText", "alt <&> " + "x" * 600))
    t("macro", lambda: setattr(Sh.AddShape(1, 460, 280, 50, 40), "OnAction", "Module1.Run <&>"))
    t("fill and line", lambda: (lambda s: (setattr(s.Fill.ForeColor, "RGB", 255), setattr(s.Line, "Weight", 3), setattr(s.Line, "DashStyle", 4)))(Sh.AddShape(9, 10, 380, 60, 40)))
    t("rotated", lambda: setattr(Sh.AddShape(1, 100, 380, 60, 40), "Rotation", 33.5))
    t("off sheet", lambda: Sh.AddShape(1, -50, -50, 30, 30))
    t("tiny", lambda: Sh.AddShape(1, 200, 380, 0, 0))
    t("huge", lambda: Sh.AddShape(1, 300, 380, 100000, 100000))
    t("group", lambda: Sh.Range([1, 2]).Group())


@build
def controls(X, ws, t):
    grid(ws)
    for i, kind in enumerate(range(0, 10)):
        t(f"control {kind}", lambda i=i, kind=kind: ws.Shapes.AddFormControl(kind, 10 + (i % 5) * 110, 120 + (i // 5) * 50, 100, 30))
    t("linked cell", lambda: setattr(ws.Shapes.AddFormControl(1, 10, 240, 100, 20).ControlFormat, "LinkedCell", "$F$1"))
    t("list fill", lambda: (lambda s: (setattr(s.ControlFormat, "ListFillRange", "$A$1:$A$6"), setattr(s.ControlFormat, "LinkedCell", "$F$2")))(ws.Shapes.AddFormControl(2, 130, 240, 100, 20)))
    t("caption", lambda: setattr(ws.Shapes.AddFormControl(0, 250, 240, 100, 24).TextFrame.Characters(), "Text", "Go <&> \"now\""))


@build
def pictures(X, ws, t):
    import base64
    png = os.path.join(OUT, "dot.png")
    with open(png, "wb") as f:
        f.write(base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAFklEQVR42mP8z8Dwn4GBgYGJAQoAHgQCAQ5v1iIAAAAASUVORK5CYII="))
    grid(ws)
    t("picture", lambda: ws.Shapes.AddPicture(png, False, True, 10, 120))
    t("picture sized", lambda: ws.Shapes.AddPicture(png, False, True, 60, 120, 80, 60))
    t("picture twice", lambda: ws.Shapes.AddPicture(png, False, True, 160, 120, 20, 20))


@build
def sparklines(X, ws, t):
    grid(ws, 8, 8)
    for i, kind in enumerate((1, 2, 3)):
        t(f"sparkline {kind}", lambda i=i, kind=kind: ws.Range(f"{'JKL'[i]}1:{'JKL'[i]}8").SparklineGroups.Add(kind, "A1:H8"))

    def styled():
        g = ws.Range("M1:M8").SparklineGroups.Add(1, "A1:H8")
        g.SeriesColor.Color = 255
        g.LineWeight = 2.5
        g.Points.Highpoint.Visible = True
        g.Points.Negative.Visible = True
        g.Points.Markers.Visible = True
    t("styled", styled)
    s = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    t("from another sheet", lambda: s.Range("A1:A3").SparklineGroups.Add(1, "Sheet1!A1:H3"))


@build
def charts(X, ws, t):
    ws.Range("A1:D1").Value = [["Day", "Open <&>", 'Close "q"', "\u91cf"]]
    ws.Range("A2:D13").Value = [[46000 + r, 100 + r, 101 + r * 1.5, 1000 * (r % 4 + 1)] for r in range(12)]
    kinds = (51, 52, 53, 57, 58, 4, 65, 5, -4120, -4169, 72, 74, 1, 76, 15, -4151, 88, 89, 90, 83, 119, 117, 118, 120, 121, 122, 123)
    for i, k in enumerate(kinds):
        def add(i=i, k=k):
            co = ws.ChartObjects().Add(300 + (i % 4) * 210, 10 + (i // 4) * 160, 200, 150)
            co.Chart.SetSourceData(ws.Range("A1:D13"))
            co.Chart.ChartType = k
        t(f"chart type {k}", add)

    def titled():
        ch = ws.ChartObjects().Add(10, 300, 280, 200).Chart
        ch.SetSourceData(ws.Range("A1:C13"))
        ch.HasTitle = True
        ch.ChartTitle.Text = "Title <&> \"q\"\nline 2 \u4e2d\u6587"
        ch.Axes(1).HasTitle = True
        ch.Axes(1).AxisTitle.Text = "x <&>"
        ch.Axes(2).HasTitle = True
        ch.Axes(2).AxisTitle.Text = "y \u8ef8"
        ch.HasLegend = True
        ch.SeriesCollection(1).Name = "=\"named <&>\""
        ch.Axes(2).MinimumScale = 90
        ch.Axes(2).MaximumScale = 130
        ch.Axes(2).ScaleType = -4133
        ch.SeriesCollection(1).HasDataLabels = True
        ch.SeriesCollection(1).Trendlines().Add()
    t("chart with titles", titled)
    t("chart of nothing", lambda: ws.ChartObjects().Add(10, 520, 200, 150))
    t("chart of one cell", lambda: ws.ChartObjects().Add(220, 520, 200, 150).Chart.SetSourceData(ws.Range("H50")))
    t("chart sheet", lambda: X.Charts.Add())


# ---- formats
@build
def borders_fills(X, ws, t):
    grid(ws, 16, 8)
    for i, ls in enumerate((1, -4115, 4, 5, -4118, -4119, 13, -4142)):
        for j, w in enumerate((1, 2, -4138, 4)):
            def b(i=i, ls=ls, j=j, w=w):
                br = ws.Cells(i + 1, j + 1).Borders
                br.LineStyle = ls
                if ls != -4142:
                    br.Weight = w
                    br.Color = 255 * (j + 1)
            t(f"border {ls} weight {w}", b)
    t("diagonal down", lambda: setattr(ws.Range("F1").Borders(5), "LineStyle", 1))
    t("diagonal up", lambda: setattr(ws.Range("F2").Borders(6), "LineStyle", -4119))
    for i, pat in enumerate((1, -4124, -4125, -4126, 17, 18, -4128, -4166, -4121, -4127, 9, 10, 11, 12, 13, 14, 15, 16, -4162)):
        def f(i=i, pat=pat):
            it = ws.Cells(i + 1, 7).Interior
            it.Pattern = pat
            it.PatternColor = 255
            it.Color = 65535
        t(f"pattern {pat}", f)
    t("theme color", lambda: (setattr(ws.Range("H1").Interior, "ThemeColor", 5), setattr(ws.Range("H1").Interior, "TintAndShade", 0.4)))
    t("font theme", lambda: (setattr(ws.Range("H2").Font, "ThemeColor", 2), setattr(ws.Range("H2").Font, "TintAndShade", -0.25)))
    t("color index", S(ws.Range("H3").Interior, "ColorIndex", 6))
    t("gradient", lambda: (setattr(ws.Range("H4").Interior, "Pattern", 4000), setattr(ws.Range("H4").Interior.Gradient, "Degree", 45)))
    for i, u in enumerate((2, -4119, 4, 5, -4142)):
        t(f"underline {u}", S(ws.Cells(i + 1, 6).Font, "Underline", u))
    t("strike", S(ws.Range("H5").Font, "Strikethrough", True))
    t("superscript", S(ws.Range("H6").Font, "Superscript", True))
    t("outline font", S(ws.Range("H7").Font, "OutlineFont", True))
    t("shadow", S(ws.Range("H8").Font, "Shadow", True))


@build
def cell_styles(X, ws, t):
    grid(ws)
    for i, n in enumerate(("Good", "Bad", "Neutral", "Heading 1", "Title", "Total", "Input", "Calculation", "Note", "Comma", "Currency", "Percent", "20% - Accent1", "Hyperlink")):
        t(f"style {n}", S(ws.Cells(i + 1, 6), "Style", n))

    def own(name):
        st = X.ActiveWorkbook.Styles.Add(name)
        st.Font.Bold = True
        st.Interior.Color = 65535
        st.NumberFormat = "0.000"
        ws.Range("H1").Style = name
    t("own style", lambda: own("Mine"))
    t("own style odd name", lambda: own("My <style> & \"q\" \u6a23\u5f0f"))
    t("own style long name", lambda: own("L" * 255))
    t("own style too long name", lambda: own("M" * 300))
    t("own style with own format", lambda: setattr(X.ActiveWorkbook.Styles.Add("Stamp"), "NumberFormat", "[epoch]yyyy-mm-dd hh:mm:ss.000000"))
    t("changed Normal", lambda: setattr(X.ActiveWorkbook.Styles("Normal").Font, "Size", 12))


# ---- data
@build
def filters(X, ws, t):
    ws.Range("A1:F1").Value = [["Sym", "Side", "Qty", "Price", "Day", "Note"]]
    ws.Range("A2:F41").Value = [[f"S{r % 7}", "Buy" if r % 2 else "Sell", r * 10, 100 + r / 4, 46300 + r * 3, "" if r % 5 == 0 else f"n{r}"] for r in range(40)]
    ws.Range("E2:E41").NumberFormat = "yyyy/m/d"
    ws.Range("C5").Interior.Color = 255
    ws.Range("C6").Font.Color = 16711680
    R = ws.Range("A1:F41")
    t("values list", lambda: R.AutoFilter(1, ["S1", "S3", "S5"], 7))
    t("custom and", lambda: R.AutoFilter(3, ">50", 1, "<300"))
    t("wildcard or", lambda: R.AutoFilter(6, "=n1*", 2, "=*9"))
    t("dates dynamic", lambda: R.AutoFilter(5, 1, 11))
    s2 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    s2.Range("A1:C1").Value = [["a", "b", "c"]]
    s2.Range("A2:C21").Value = [[r, r % 3, "" if r % 4 == 0 else f"t{r}"] for r in range(20)]
    s2.Range("A5").Interior.Color = 65535
    R2 = s2.Range("A1:C21")
    t("top 10", lambda: R2.AutoFilter(1, "5", 3))
    t("blanks", lambda: R2.AutoFilter(3, "="))
    s3 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    s3.Range("A1:C1").Value = [["a", "b", "c"]]
    s3.Range("A2:C21").Value = [[r, r % 3, f"t{r}"] for r in range(20)]
    s3.Range("A5").Interior.Color = 65535
    R3 = s3.Range("A1:C21")
    t("by color", lambda: R3.AutoFilter(1, 65535, 8))
    t("above average", lambda: R3.AutoFilter(2, 33, 11))
    t("sort", lambda: R3.Sort(s3.Range("B1"), 2, Header=1))
    s4 = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
    s4.Range("A1:B1").Value = [["a", "b"]]
    s4.Range("A2:B9").Value = [[r, f"t{r}"] for r in range(8)]
    t("sort object", lambda: (s4.Sort.SortFields.Add(s4.Range("A1:A9"), 0, 2), s4.Sort.SetRange(s4.Range("A1:B9")), setattr(s4.Sort, "Header", 1), s4.Sort.Apply()))
    t("filter without criteria", lambda: s4.Range("A1:B9").AutoFilter())


@build
def arrays(X, ws, t):
    grid(ws, 6, 3)
    t("legacy array one cell", S(ws.Range("E1"), "FormulaArray", "=SUM(A1:A6*B1:B6)"))
    t("legacy array block", S(ws.Range("E3:E8"), "FormulaArray", "=A1:A6*2"))
    t("dynamic", S(ws.Range("G1"), "Formula2", "=A1:C6*2"))
    t("spill blocked", lambda: (setattr(ws.Range("L3"), "Value", "x"), setattr(ws.Range("K1"), "Formula2", "=SEQUENCE(5,3)")))
    t("spill ref", S(ws.Range("P1"), "Formula2", "=SUM(G1#)"))
    t("implicit intersection", S(ws.Range("Q2"), "Formula", "=@A:A"))
    t("data table", lambda: (setattr(ws.Range("S1"), "Value", 5), setattr(ws.Range("T2"), "Formula", "=S1*2"), ws.Range("S2:T6").Table(ColumnInput=ws.Range("S1"))))
    t("constants in array", S(ws.Range("V1"), "Formula2", '={1,"a",TRUE;#N/A,2.5,"b ""q"""}'))


@build
def merges(X, ws, t):
    grid(ws, 20, 10)
    t("merge block", lambda: ws.Range("B2:D4").Merge())
    t("merge across", lambda: ws.Range("F2:H5").Merge(True))
    t("merge row", lambda: ws.Range("A10:XFD10").Merge())
    t("merge column", lambda: ws.Range("J1:J1048576").Merge())
    t("merge with wrap", lambda: (setattr(ws.Range("B2"), "WrapText", True), setattr(ws.Range("B2"), "Value", "wrapped text in a merged block\nline 2")))
    t("center across", S(ws.Range("A15:D15"), "HorizontalAlignment", 7))


@build
def whole_lines(X, ws, t):
    t("column format", S(ws.Columns("C"), "NumberFormat", "0.00"))
    t("row format", S(ws.Rows(5).Interior, "Color", 65535))
    t("all cells font", S(ws.Cells.Font, "Name", "Arial"))
    t("last cell", S(ws.Range("XFD1048576"), "Value", "end"))
    t("first cell", S(ws.Range("A1"), "Value", "start"))
    t("hidden columns to the end", S(ws.Range("H:XFD").EntireColumn, "Hidden", True))
    t("hidden rows to the end", S(ws.Range("30:1048576").EntireRow, "Hidden", True))
    t("default width", S(ws, "StandardWidth", 20))
    return {"A1": "start", "XFD1048576": "end"}


@build
def live_cells(X, ws, t):
    for i, f in enumerate(('=PY("1+1")', '=PY("[1,2,3]")', "=TS_PART(1729658400.123456789,\"ns\")", "=DECIMAL.SCALE(1.25,2)", "=NOW()", "=RAND()", "=TODAY()", "=RANDARRAY(2,2)",
                           '=RTD("yc.live",,"x")', '=YC.STREAM("x")', '=WEBSERVICE("https://example.com/")', '=STOCKHISTORY("MSFT",46000)', '=IMAGE("https://example.com/a.png")',
                           '=CELL("filename")', '=INFO("directory")', "=CUBEVALUE(\"x\",\"y\")", '=FILTERXML("<a><b>1</b></a>","//b")', '=ENCODEURL("a b")')):
        t(f"formula {f[:30]}", S(ws.Range(f"A{i + 1}"), "Formula2", f))


# ---- formulas
EXTRA = [
    # shapes of formulas the measured cases don't have
    "SUM(Trades[Qty])", "SUM(Trades[[Qty]:[Price]])", "COUNTA(Trades[#All])", "COUNTA(Trades[#Headers])", "INDEX(Trades[Price],2)",
    "SUM(Sheet2:Sheet3!B2)", "SUM('Other sheet''s'!A1:A3)", "Rate*100", "SUM(Block)", "Twice(21)", "LocalName+1",
    "LET(x,2,y,x*3,x+y)", "LAMBDA(a,b,a*b)(6,7)", "SUM(MAP($H$2:$H$4,LAMBDA(v,v*2)))", "REDUCE(0,$H$2:$H$11,LAMBDA(acc,v,acc+v))",
    "BYROW($H$2:$I$4,LAMBDA(r,SUM(r)))", "SUM($H$2:$H$11 $H$5:$I$5)", "SUM(($H$2:$H$3,$I$2:$I$3))", "SUM($H:$H)", "SUM($2:$2)",
    "IF(1,\"a\"\"b\",\"c\")", "\"<&>\"&CHAR(10)&\"x\"", "10%+5%", "-2^2", "2^-1", "1=1", "\"a\"<>\"A\"", "{1,2;3,4}", "SUM({1,2;3,4}*2)",
    "INDEX($H$2:$I$11,2,2)", "OFFSET($H$2,1,1)", "INDIRECT(\"H3\")", "SUM(INDIRECT(\"H2:H4\"))", "@$H$2:$H$4", "SUM($M$3#)", "ROWS($M$3#)",
    "SEQUENCE(3,2)", "SORT($H$2:$H$11,,-1)", "UNIQUE($A$2:$A$11)", "FILTER($C$2:$C$11,$A$2:$A$11=\"S1\")", "XLOOKUP(\"S3\",$A$2:$A$11,$D$2:$D$11)",
    "TEXT(46381.5,\"yyyy-mm-dd hh:mm\")", "TEXT(0.256,\"0.0%\")", "TEXT(1234.5,\"#,##0.00\")", "IFERROR(1/0,\"e\")", "ISERROR(#N/A)", "#N/A", "1/0",
    "TRUE", "N(TRUE)+1", "SUMPRODUCT(($A$2:$A$11=\"S1\")*$C$2:$C$11)", "SUBTOTAL(109,$C$2:$C$11)", "AGGREGATE(9,6,$C$2:$C$11)",
    "VLOOKUP(\"S2\",$A$2:$D$11,4,FALSE)", "MATCH(300,$C$2:$C$11,0)", "COUNTIFS($A$2:$A$11,\"S1\",$B$2:$B$11,\"Buy\")", "SUMIFS($C$2:$C$11,$A$2:$A$11,\"S?\",$C$2:$C$11,\">=100\")",
    "TEXTSPLIT(\"a,b;c,d\",\",\",\";\")", "VSTACK($H$2:$H$3,$I$2:$I$3)", "TAKE($H$2:$I$11,2)", "TOCOL($H$2:$I$3)", "CHOOSECOLS($A$2:$D$4,1,3)",
    "ISOMITTED(1)", "SWITCH(2,1,\"a\",2,\"b\")", "IFS(FALSE,1,TRUE,2)", "MAXIFS($C$2:$C$11,$A$2:$A$11,\"S1\")", "TEXTJOIN(\"|\",TRUE,$A$2:$A$4)",
    "CONCAT($A$2:$A$4)", "NUMBERVALUE(\"1.234,5\",\",\",\".\")", "DAYS(46000,45000)", "ISOWEEKNUM(46000)", "XOR(TRUE,FALSE)", "IFNA(#N/A,5)",
    "FORMULATEXT($M$1)", "SHEET()", "SHEETS()", "ISFORMULA($M$1)", "STDEV.S($H$2:$H$11)", "PERCENTILE.INC($H$2:$H$11,0.3)", "RANK.EQ(9,$H$2:$H$11)",
    "NORM.S.INV(0.9)", "T.DIST.2T(1.5,10)", "CEILING.MATH(4.3)", "FLOOR.MATH(-4.3)", "WORKDAY.INTL(46000,5)", "NETWORKDAYS.INTL(46000,46030)",
    "UNICHAR(8364)", "UNICODE(\"A\")", "BITAND(12,10)", "BASE(255,16)", "DECIMAL(\"FF\",16)", "ARABIC(\"XIV\")", "COT(1)", "SEC(1)",
    "MAKEARRAY(2,2,LAMBDA(r,c,r*c))", "SCAN(0,$H$2:$H$4,LAMBDA(a,v,a+v))", "BYCOL($H$2:$I$4,LAMBDA(c,MAX(c)))", "WRAPROWS($H$2:$H$7,3)", "EXPAND($H$2:$H$3,3,2,0)",
    "DROP($H$2:$H$11,8)", "HSTACK($H$2:$H$3,$I$2:$I$3)", "TOROW($H$2:$I$3)", "CHOOSEROWS($A$2:$D$4,1,3)", "XMATCH(9,$H$2:$H$11)", "SORTBY($A$2:$A$4,$C$2:$C$4)",
    "TEXTBEFORE(\"a-b-c\",\"-\")", "TEXTAFTER(\"a-b-c\",\"-\",-1)", "VALUETOTEXT(1.5)", "ARRAYTOTEXT($H$2:$H$4)", "LET(f,LAMBDA(x,x+1),f(1))",
    "SUM(IF($A$2:$A$11=\"S1\",$C$2:$C$11))", "MMULT({1,2;3,4},{5;6})", "TRANSPOSE($H$2:$H$4)", "FREQUENCY($H$2:$H$11,{5,10})", "MODE.MULT({1,2,2,3,3})",
    "TREND($I$2:$I$11,$H$2:$H$11)", "LINEST($I$2:$I$11,$H$2:$H$11)", "RANDARRAY(2,2)*0", "ROW()", "COLUMN()", "CELL(\"address\",$H$2)",
    "PERCENTOF(SUM($H$2:$H$3),SUM($H$2:$H$11))", "GROUPBY($A$2:$A$11,$C$2:$C$11,SUM)", "PIVOTBY($A$2:$A$11,$B$2:$B$11,$C$2:$C$11,SUM)", "TRIMRANGE($H$1:$H$40)",
    "REGEXTEST(\"abc1\",\"[0-9]\")", "REGEXEXTRACT(\"abc123\",\"[0-9]+\")", "REGEXREPLACE(\"a1b2\",\"[0-9]\",\"#\")",
]


def books_part() -> int:
    import yc

    files, want, bad = [], {}, 0
    for name, fn in BUILDERS.items():
        t = Tries()
        p = yc.launch(hidden=True, exe=EXE, lang="en")
        try:
            X = yc.excel
            ws = X.Application.ActiveSheet
            cells = fn(X, ws, t) or []
            want[name] = [plain(ws.Range(a).Value2) for a in cells]
            X.ActiveWorkbook.SaveAs(os.path.join(OUT, name + ".xlsx"), 51)
            files.append({"name": name + ".xlsx", "cells": [{"s": 1, "a": a} for a in cells], "recalc": False})
        except Exception as e:  # noqa: BLE001
            bad += 1
            print(f"FAILED {name}: YCGrid didn't make the workbook: {type(e).__name__}: {str(e)[:200]}", flush=True)
        finally:
            p.terminate()
        if VERBOSE:
            for label, how in t.log:
                if how != "ok":
                    print(f"      {name}: {label}: {how}", flush=True)
    p = yc.launch(os.path.join(ROOT, "tests", "compat", "ycg", "1.0", "features.ycg"), hidden=True, exe=EXE, lang="en", timeout=60)
    try:
        cells = ["A2", "C2", "D3"]
        want["features"] = [plain(yc.excel.Worksheets(1).Range(a).Value2) for a in cells]
        yc.excel.ActiveWorkbook.SaveCopyAs(os.path.join(OUT, "features.xlsx"))
        files.append({"name": "features.xlsx", "cells": [{"s": 1, "a": a} for a in cells], "recalc": False})
    finally:
        p.terminate()
    got = excel_reads(OUT, files)
    cells = 0
    for f in files:
        name = f["name"][:-5]
        g = got.get(f["name"])
        if not g or not g["ok"]:
            bad += 1
            print(f"REFUSED {f['name']}: {(g or {}).get('why', 'not read')[:120]}", flush=True)
            continue
        differ = [f"{c['a']}: YCGrid {w!r}, Excel {v['value']!r}" for c, w, v in zip(f["cells"], want[name], g["values"]) if not agrees(v, w)]
        cells += len(f["cells"])
        if g["why"] or differ or len(g["values"]) != len(f["cells"]):
            bad += 1
            print(f"DIFFERS {f['name']}: {g['why']} {'; '.join(differ[:4])}"[:400], flush=True)
    print(f"books: Excel opened {len(files)} of YCGrid's copies and read {cells} cells: {bad} with a problem", flush=True)
    return bad


def codes_part() -> int:
    import yc

    with open(os.path.join(ROOT, "tests", "data", "excel_format_codes.json"), encoding="utf-8") as f:
        codes = json.load(f)

    def copy_of(name: str, some: list[str]) -> int:
        """A workbook with a cell in each of the codes YCGrid takes: how many those are."""
        p = yc.launch(hidden=True, exe=EXE, lang="en")
        try:
            ws = yc.excel.Application.ActiveSheet
            taken = 0
            for c in some:
                cell = ws.Range(f"A{taken + 1}")
                try:
                    cell.NumberFormat = c
                except Exception:  # noqa: BLE001
                    cell.NumberFormat = "General"
                    continue
                cell.Value2 = 1234.5678
                taken += 1
            yc.excel.ActiveWorkbook.SaveAs(os.path.join(OUT, name), 51)
            return taken
        finally:
            p.terminate()

    groups = {f"codes_{k:02d}.xlsx": codes[i:i + 150] for k, i in enumerate(range(0, len(codes), 150))}
    taken = sum(copy_of(name, some) for name, some in groups.items())
    got = excel_reads(OUT, [{"name": name, "cells": [], "recalc": False} for name in groups])
    refused = [name for name in groups if not got.get(name, {}).get("ok")]
    named = []
    for name in refused:  # ... which of its codes is it
        singles = {f"{name[:-5]}_{k:03d}.xlsx": [c] for k, c in enumerate(groups[name])}
        singles = {n: c for n, c in singles.items() if copy_of(n, c)}
        again = excel_reads(OUT, [{"name": n, "cells": [], "recalc": False} for n in singles])
        named += [singles[n][0] for n in singles if not again.get(n, {}).get("ok")]
    for c in named:
        print(f"REFUSED a workbook with the number format {c!r}", flush=True)
    print(f"codes: {taken} of {len(codes)} number format codes taken by YCGrid, in {len(groups)} copies: Excel refused {len(refused)}"
          + (f" (for {len(named)} codes)" if refused else ""), flush=True)
    return len(refused)


def a1(r: int, c: int) -> str:
    s = ""
    c += 1
    while c:
        c, m = divmod(c - 1, 26)
        s = chr(65 + m) + s
    return f"{s}{r + 1}"


def formulas_part() -> int:
    import yc

    cases = [(name, f) for name, f in M.all_cases()] + [("", f) for f in EXTRA]
    where = [(1000 + (i // 4) * 105, 26 + (i % 4) * 30) for i in range(len(cases))]  # each with room for what it spills
    p = yc.launch(hidden=True, exe=EXE, lang="en")
    want = []
    try:
        X = yc.excel
        ws = X.Application.ActiveSheet
        ws.Name = "Sheet1"
        for a, v in M.GRID.items():
            if isinstance(v, str) and v.startswith("="):
                ws.Range(a).Formula2 = v
            else:
                ws.Range(a).Value2 = v
        ws.Range("M3").Formula2 = "=SEQUENCE(4)"
        ws.ListObjects.Add(1, ws.Range("A1:D11"), XlListObjectHasHeaders=1).Name = "Trades"
        for n in ("Sheet2", "Sheet3", "Other sheet's"):
            s = X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count))
            s.Name = n
            s.Range("A1:A3").Value = [[1], [2], [3]]
            s.Range("B2").Value = 10
        wb = X.ActiveWorkbook
        wb.Names.Add("Rate", "=0.05")
        wb.Names.Add("Block", "=Sheet1!$H$2:$I$4")
        wb.Names.Add("Twice", "=LAMBDA(x,x*2)")
        ws.Names.Add("LocalName", "=41")
        for (r, c), (_, f) in zip(where, cases):
            try:
                ws.Range(a1(r, c)).Formula2 = "=" + f
            except Exception:  # noqa: BLE001 (a formula YCGrid doesn't take isn't in the copy)
                pass
        for r, c in where:  # the cell, the one below and the one beside it: what a spill gives
            want.append([plain(ws.Range(a1(r + dr, c + dc)).Value2) for dr, dc in ((0, 0), (1, 0), (0, 1))])
        wb.SaveAs(os.path.join(OUT, "formulas.xlsx"), 51)
    finally:
        p.terminate()
    deep = "1"
    for _ in range(70):
        deep = "IF(TRUE," + deep + ",0)"
    limits = [('=LEN("' + "a" * 300 + '""' + "\u5b57" * 300 + '")', 601), ('=PY("' + "x = 1  # " + "y" * 400 + '")', None), ('=HYPERLINK("https://example.com/' + "d" * 300 + '","x")', None),
              ("=" + deep, 1), ('=LEN(INDEX({"' + "c" * 300 + '","d"},1))', 300), ("=IF(FALSE,#CALC!,5)", 5), ("=[1]Sheet1!A1", None), ("=SUM('[2]Other sheet'!A1:A2)", None),
              ("=" + "+".join(["1"] * 4096), 4096), ("=SUM(" + ",".join(["1"] * 255) + ")", 255)]
    p = yc.launch(hidden=True, exe=EXE, lang="en")
    try:
        ws = yc.excel.Application.ActiveSheet
        for i, (f, _) in enumerate(limits):
            ws.Range(f"A{i + 1}").Formula2 = f
        yc.excel.ActiveWorkbook.SaveAs(os.path.join(OUT, "formula_limits.xlsx"), 51)
    finally:
        p.terminate()
    cells = [{"s": 1, "a": a1(r + dr, c + dc)} for r, c in where for dr, dc in ((0, 0), (1, 0), (0, 1))]
    got = excel_reads(OUT, [{"name": "formulas.xlsx", "cells": cells, "recalc": True},
                            {"name": "formula_limits.xlsx", "cells": [{"s": 1, "a": f"A{i + 1}"} for i in range(len(limits))], "recalc": False}])
    bad = 0
    g = got.get("formulas.xlsx")
    same = newer = on_purpose = 0
    if not g or not g["ok"] or len(g["values"]) != len(cells):
        bad += 1
        print(f"REFUSED formulas.xlsx: {(g or {}).get('why', 'not read')[:160]}", flush=True)
    else:
        for i, (name, f) in enumerate(cases):
            vals, text = g["values"][3 * i:3 * i + 3], g["texts"][3 * i]
            if all(M.agrees(v, w) for v, w in zip(vals, want[i])):
                same += 1
            elif name in M.KNOWN:
                on_purpose += 1
            elif vals[0]["kind"] == "error" and vals[0]["value"] == "#NAME?" and "_xlfn." in text:
                newer += 1  # (a function this Excel doesn't have yet: written as Excel writes it)
            else:
                bad += 1
                print(f"DIFFERS ={f[:110]}: YCGrid {want[i]!r}, Excel {[v['value'] for v in vals]!r} (it reads {text[:110]})", flush=True)
    g = got.get("formula_limits.xlsx")
    if not g or not g["ok"]:
        bad += 1
        print(f"REFUSED formula_limits.xlsx: {(g or {}).get('why', 'not read')[:160]}", flush=True)
    else:
        for (f, value), v in zip(limits, g["values"]):
            if value is not None and not M.agrees(v, value):
                bad += 1
                print(f"DIFFERS {f[:60]}...: {value!r} here, Excel {v['value']!r}", flush=True)
    print(f"formulas: {len(cases)} formulas recalculated by Excel: {same} the same, {on_purpose} different on purpose, {newer} of functions this Excel doesn't know; "
          f"{len(limits)} past Excel's limits: {bad} with a problem", flush=True)
    return bad


# Excel makes a workbook that reads another (the file then has the links by their numbers, [1]Data!A1, and what the
# other workbook held in a part of its own) and one in the Strict Open XML format, and says what their cells show.
PS_LINKS = r"""param([string]$Dir)
Add-Type @"
using System; using System.Runtime.InteropServices;
public class W32y { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); }
"@
$sw = New-Object IO.StreamWriter((Join-Path $Dir 'links.jsonl'), $false, (New-Object Text.UTF8Encoding($false)))
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
try { $xl = New-Object -ComObject Excel.Application } catch { $sw.WriteLine('{"none":true}'); $sw.Close(); exit 2 }
$xlpid = [uint32]0
[void][W32y]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlpid)
if ($before -contains $xlpid) { $sw.WriteLine('{"busy":true}'); $sw.Close(); exit 3 }
function Shown($v) {
  if ($v -is [object[,]]) { $v = $v[1, 1] }
  if ($null -eq $v) { return [ordered]@{ kind = 'empty'; value = '' } }
  if ($v -is [int]) { return [ordered]@{ kind = 'error'; value = [string]$v } }
  if ($v -is [double]) { return [ordered]@{ kind = 'number'; value = $v.ToString('R', [Globalization.CultureInfo]::InvariantCulture) } }
  if ($v -is [bool]) { return [ordered]@{ kind = 'bool'; value = [string]$v } }
  return [ordered]@{ kind = 'string'; value = [string]$v }
}
try {
  $xl.DisplayAlerts = $false
  $src = $xl.Workbooks.Add()
  $s = $src.Worksheets.Item(1)
  $s.Name = 'Data'
  $s.Range('A1').Value2 = [double]5; $s.Range('A2').Value2 = [double]7; $s.Range('A3').Value2 = 'text'; $s.Range('B1').Value2 = [double]2.5
  [void]$src.Names.Add('Total', '=Data!$A$1:$A$2')
  $src.SaveAs((Join-Path $Dir 'link_source.xlsx'), 51)
  $wb = $xl.Workbooks.Add()
  $w = $wb.Worksheets.Item(1)
  $w.Name = 'Main'
  $w.Range('A1').Value2 = [double]1
  $w.Range('B1').Formula = '=[link_source.xlsx]Data!A1+4'
  $w.Range('B2').Formula = '=SUM([link_source.xlsx]Data!A1:A2)'
  $w.Range('B3').Formula = '=[link_source.xlsx]Data!A3&"!"'
  $w.Range('B4').Formula = '=B1*10'
  [void]$wb.Names.Add('Linked', '=[link_source.xlsx]Data!$B$1')
  $w.Range('B5').Formula = '=Linked*2'
  $w.Range('B6').Formula = '=SUM(link_source.xlsx!Total)'
  $w.Range('B7').Formula = '=A1+1'
  $wb.SaveAs((Join-Path $Dir 'linked_excel.xlsx'), 51)
  $vals = @()
  foreach ($a in 'B1', 'B2', 'B3', 'B4', 'B5', 'B6', 'B7') {
    $v = $w.Range($a).Value2
    if ($v -is [double]) { $vals += ,([ordered]@{ kind = 'number'; value = $v.ToString('R', [Globalization.CultureInfo]::InvariantCulture) }) }
    elseif ($v -is [int]) { $vals += ,([ordered]@{ kind = 'error'; value = [string]$v }) }
    else { $vals += ,([ordered]@{ kind = 'string'; value = [string]$v }) }
  }
  $sw.WriteLine((ConvertTo-Json -Compress -Depth 4 -InputObject ([ordered]@{ values = $vals })))
  $wb.Close($false)
  $src.Close($false)
  # ... and one saved as a Strict Open XML Spreadsheet, whose dates are ISO texts (2026-12-25T09:30:00.000)
  $wb = $xl.Workbooks.Add()
  $w = $wb.Worksheets.Item(1)
  $n = 0
  foreach ($c in @(@(46381, 'yyyy-mm-dd'), @(46381.395833333336, 'yyyy-mm-dd hh:mm:ss'), @(0.75, 'hh:mm:ss'), @(1234.5, '0.0'), @(46381.999988425923, 'm/d/yyyy h:mm'),
                   @(1, 'yyyy-mm-dd'), @(60, 'yyyy-mm-dd'), @(61, 'yyyy-mm-dd'), @(46381.123456789, 'yyyy-mm-dd hh:mm:ss.000'), @(2958465, 'yyyy-mm-dd'))) {
    $n++
    $w.Range("A$n").Value2 = [double]$c[0]
    $w.Range("A$n").NumberFormat = [string]$c[1]
  }
  $w.Range('A11').Formula = '=A1+1'
  $w.Range('A11').NumberFormat = 'yyyy-mm-dd'
  $w.Range('A12').Value2 = 'text'
  $wb.SaveAs((Join-Path $Dir 'strict_excel.xlsx'), 61)
  $vals = @()
  foreach ($i in 1..12) {
    $v = $w.Range("A$i").Value2
    if ($v -is [double]) { $vals += ,([ordered]@{ kind = 'number'; value = $v.ToString('R', [Globalization.CultureInfo]::InvariantCulture) }) }
    else { $vals += ,([ordered]@{ kind = 'string'; value = [string]$v }) }
  }
  $sw.WriteLine((ConvertTo-Json -Compress -Depth 4 -InputObject ([ordered]@{ values = $vals })))
  $wb.Close($false)
  # ... and one with every formula of formulas.json, written and calculated by Excel
  $job = Get-Content -Raw -Encoding UTF8 (Join-Path $Dir 'formulas.json') | ConvertFrom-Json
  $wb = $xl.Workbooks.Add()
  $w = $wb.Worksheets.Item(1)
  $w.Name = 'Sheet1'
  foreach ($c in $job.grid) {
    if ($c.v -is [string] -and $c.v.StartsWith('=')) { $w.Range($c.a).Formula2 = [string]$c.v }
    elseif ($c.v -is [string]) { $w.Range($c.a).Value2 = [string]$c.v }
    else { $w.Range($c.a).Value2 = [double]$c.v }
  }
  $w.Range('M3').Formula2 = '=SEQUENCE(4)'
  $lo = $w.ListObjects.Add(1, $w.Range('A1:D11'), $null, 1)
  $lo.Name = 'Trades'
  foreach ($n in 'Sheet2', 'Sheet3', "Other sheet's") {
    $s = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    $s.Name = $n
    $s.Range('A1').Value2 = [double]1; $s.Range('A2').Value2 = [double]2; $s.Range('A3').Value2 = [double]3; $s.Range('B2').Value2 = [double]10
  }
  [void]$wb.Names.Add('Rate', '=0.05')
  [void]$wb.Names.Add('Block', '=Sheet1!$H$2:$I$4')
  [void]$wb.Names.Add('Twice', '=LAMBDA(x,x*2)')
  [void]$w.Names.Add('LocalName', '=41')
  foreach ($f in $job.formulas) { try { $w.Range($f.a).Formula2 = '=' + [string]$f.f } catch { } }
  $xl.CalculateFull()
  $wb.SaveAs((Join-Path $Dir 'formulas_excel.xlsx'), 51)
  $vals = @()
  foreach ($f in $job.formulas) {
    $c = $w.Range($f.a)
    $vals += ,@((Shown $c.Value2), (Shown $c.Offset(1, 0).Value2), (Shown $c.Offset(0, 1).Value2))
  }
  $sw.WriteLine((ConvertTo-Json -Compress -Depth 5 -InputObject ([ordered]@{ values = $vals })))
  $wb.Close($false)
} finally {
  $sw.Close()
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep 2
  if ($xlpid -ne 0) { Stop-Process -Id $xlpid -Force -ErrorAction SilentlyContinue }
}
"""


# Formulas written plain (not as array formulas): the way Excel before 365 wrote every formula, and most libraries
# still do. Such a formula means one value; Excel shows an @ where it takes the cell of the formula's own row or column.
PLAIN = [
    "$H$2:$H$11", "H:H", "H:H*2", "$H:$H+$I:$I", "-H:H", "H:H%", "(H:H)", "H:H&\"x\"", "H:H>5", "H2:H11*I2:I11", "Qty*Price", "Qty", "Rate*2",
    "One+1", "Sym&\"!\"", "VLOOKUP(A:A,$A$2:$D$11,4,FALSE)", "VLOOKUP(Sym,$A$2:$D$11,3,FALSE)", "IF(H:H>5,I:I,0)", "IF(H:H>5,\"big\",\"small\")",
    "SUMIF(A:A,A:A,C:C)", "COUNTIF(A:A,A:A)", "INDEX(H:H,0)", "INDEX(H2:I11,0,1)", "INDEX(H2:H11,3)", "OFFSET(H1,1,0,3,1)", "OFFSET(H1,2,0)",
    "ABS(J:J)", "TEXT(H:H,\"0.0\")", "ROUND(I:I,0)", "LEN(A:A)", "SUM(H:H)*I:I", "SUM(H2:H11)", "SUMPRODUCT(H2:H11*I2:I11)",
    "SUMPRODUCT(H2:H11,I2:I11)", "SUM(H2:H11*I2:I11)", "MAX(IF(H2:H11>5,I2:I11))", "AND(H2:H11>0)", "ROW(H2:H11)", "ROW(H:H)", "COLUMN(H2:I2)",
    "MATCH(H:H,I2:I11,1)", "MATCH(9,H:H,0)", "IFERROR(H:H/I:I,0)", "CHOOSE(1,H:H,I:I)", "ISNUMBER(H:H)", "N(H:H)", "H2:H11 I5:J5", "H2:H11 H5:J5",
    "SUM(H2:H11 H5:J5)", "LOOKUP(9,H:H,I:I)", "MIN(H:H,I:I)", "AVERAGE(Qty)", "SUM(Qty*Price)", "Qty*Rate", "H:H+One", "YEAR(L:L)", "LEFT(A:A,1)",
    "A:A=\"S1\"", "IF(A:A=\"S1\",C:C*D:D,0)", "CONCATENATE(A:A,B:B)", "A:A&B:B", "MID(A:A,2,1)", "VALUE(C:C)", "INT(D:D)", "MOD(C:C,7)",
    "POWER(H:H,2)", "H:H^2", "SQRT(H:H)", "DATE(2026,L:L,1)", "TRANSPOSE(H2:H4)", "MMULT(H2:I3,H2:I3)", "FREQUENCY(H2:H11,{5,10})",
    "LINEST(I2:I11,H2:H11)", "TREND(I2:I11,H2:H11)", "INDIRECT(\"H2:H11\")", "INDIRECT(\"H\"&ROW())", "SUM(INDIRECT(\"H2:H11\"))", "COUNT(H:H)",
    "COUNTA(A:A)", "H:H*{1,2}", "{1,2,3}", "{1,2,3}*2", "SUM({1,2,3}*2)", "_xlfn.XLOOKUP(A:A,$A$2:$A$11,$D$2:$D$11)",
    "_xlfn._xlws.FILTER(H2:H11,H2:H11>5)", "_xlfn._xlws.SORT(H2:H11)", "_xlfn.UNIQUE(A2:A11)", "_xlfn.SEQUENCE(3)", "SUM({1,2,3}*H2:H4)",
    "SUM(LEN(A2:A11))", "AVERAGE(IF(H2:H11>5,I2:I11))", "COUNT(1/(H2:H11>5))", "SUM(--(H2:H11>5))", "OR(H2:H11>100)", "PRODUCT(1+J2:J11)",
    "MAX(H2:H11-I2:I11)", "MIN(ABS(J2:J11))", "SUM(INDEX(H2:I11,0,2))", "SUM(OFFSET(H1,1,0,3,1))", "SUM(IF(A2:A11=\"S1\",C2:C11))",
    "MEDIAN(H2:H11*2)", "STDEV(H2:H11*1)", "SMALL(H2:H11*1,2)", "INDEX(I:I,MATCH(1,INDEX((H:H=9)*(I:I>0),0),0))", "LOOKUP(2,1/(H2:H11=9),I2:I11)",
    "SUMPRODUCT(--(A2:A11=\"S1\"),C2:C11)", "COUNTIF(A:A,\"S1\")", "SUMIFS(C:C,A:A,A:A)", "RANK(H3,H:H)", "TEXT(SUM(H:H),\"0\")",
    "IF(ISNUMBER(H:H),H:H*2,\"\")", "IFERROR(VLOOKUP(A:A,$A$2:$D$11,4,0),\"\")", "ROUND(SUM(H2:H11)/COUNT(I:I),2)", "SUM(H:H,I:I)",
    "SUM(H2:H11)/SUM(I2:I11)", "COUNTA(A:A)-1", "MAX(H:H)-MIN(H:H)", "AVERAGE(H2:H11)*COUNT(H:H)", "SUM((H2:H11>5)*I2:I11)",
    "SUMPRODUCT((H2:H11>5)*I2:I11)", "VAR(H2:H11*1)", "AND(H3>0,I2:I11>0)", "NOT(H:H>5)", "IF(AND(H:H>5,I:I>5),1,0)",
    "INDEX($D$2:$D$11,MATCH(A:A,$A$2:$A$11,0))", "INDEX(H2:I11,MATCH(9,H2:H11,0),2)", "CHOOSE(2,H3,I3)", "IF(H3>5,H:H,I:I)",
    "HLOOKUP(\"Qty\",$A$1:$D$11,H:H,FALSE)", "SUBTOTAL(9,H:H)", "_xlfn.AGGREGATE(9,6,H:H)", "NPV(0.1,H2:H11)", "IRR(J2:J11)",
    "CORREL(H2:H11,I2:I11)", "SLOPE(I2:I11,H2:H11)", "FORECAST(20,I2:I11,H2:H11)", "PERCENTILE(H:H,0.5)", "QUARTILE(H2:H11,H:H)", "SUMSQ(H2:H11-1)",
    "COUNTBLANK(H:H)", "ISBLANK(H:H)", "T(A:A)", "TRIM(A:A)", "EXACT(A:A,B:B)", "A:A<>B:B",
]


def plain_workbook(path: str) -> list[str]:
    """A workbook with each of PLAIN in a row among the data's and in one outside them; the cells' addresses."""
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pack = "http://schemas.openxmlformats.org/package/2006"

    def esc(s):
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def number(col):
        n = 0
        for ch in col:
            n = n * 26 + ord(ch) - 64
        return n

    cells: dict[int, dict[str, str]] = {}
    for a, v in M.GRID.items():
        col, row = re.match(r"([A-Z]+)([0-9]+)", a).groups()
        if isinstance(v, str) and v.startswith("="):
            x = f'<c r="{a}"><f>{esc(v[1:])}</f></c>'
        elif isinstance(v, str):
            x = f'<c r="{a}" t="inlineStr"><is><t>{esc(v)}</t></is></c>'
        else:
            x = f'<c r="{a}"><v>{v!r}</v></c>'
        cells.setdefault(int(row), {})[col] = x
    where = []
    for i, f in enumerate(PLAIN):
        for r in (3, 50):
            a = a1(r - 1, 26 + i)
            where.append(a)
            cells.setdefault(r, {})[re.match(r"[A-Z]+", a)[0]] = f'<c r="{a}"><f>{esc(f)}</f></c>'
    rows = "".join(f'<row r="{r}">' + "".join(cells[r][c] for c in sorted(cells[r], key=number)) + "</row>" for r in sorted(cells))
    names = ('<definedName name="One">Sheet1!$H$2</definedName><definedName name="Price">Sheet1!$D:$D</definedName><definedName name="Qty">Sheet1!$C:$C</definedName>'
             '<definedName name="Rate">0.05</definedName><definedName name="Sym">Sheet1!$A$2:$A$11</definedName>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", f'<Types xmlns="{pack}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" '
                   'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" '
                   'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr("_rels/.rels", f'<Relationships xmlns="{pack}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", f'<workbook xmlns="{main}" xmlns:r="{rel}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><definedNames>{names}</definedNames>'
                   '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="{pack}/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{main}"><sheetData>{rows}</sheetData></worksheet>')
    return where


def from_excel_part() -> int:
    import yc

    cases = [(name, f) for name, f in M.all_cases()] + [("", f) for f in EXTRA]
    where = [(1000 + (i // 4) * 105, 26 + (i % 4) * 30) for i in range(len(cases))]
    with open(os.path.join(OUT, "formulas.json"), "w", encoding="utf-8") as f:
        json.dump({"grid": [{"a": a, "v": v} for a, v in M.GRID.items()], "formulas": [{"a": a1(r, c), "f": f} for (r, c), (_, f) in zip(where, cases)]}, f, ensure_ascii=False)
    script = os.path.join(OUT, "links.ps1")
    with open(script, "w", encoding="utf-8-sig") as f:
        f.write(PS_LINKS)
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, "-Dir", OUT], capture_output=True, timeout=1200, check=False)
    with open(os.path.join(OUT, "links.jsonl"), encoding="utf-8-sig") as f:
        made = json.loads(f.readline() or "{}")
        strict = (json.loads(f.readline() or "{}")).get("values") or []
        written = (json.loads(f.readline() or "{}")).get("values") or []
    if made.get("none") or made.get("busy"):
        raise NoExcel("there is no Excel on this machine: nothing was checked" if made.get("none") else
                      "an Excel that was already running answered: it is left as it is, and nothing was checked (close it, or run this again)")
    excel = made.get("values") or []
    for v in excel:
        if v["kind"] == "error":
            v["value"] = M.ERRORS.get(int(v["value"]), v["value"])
    cells = ["B1", "B2", "B3", "B4", "B5", "B6", "B7"]
    bad = 0
    if len(excel) != len(cells):
        print("FAILED from_excel: Excel didn't make the workbook with the links", flush=True)
        return 1
    # ... YCGrid opens it: every cell shows what Excel's shows, the cells that read the other workbook too
    p = yc.launch(os.path.join(OUT, "linked_excel.xlsx"), hidden=True, exe=EXE, lang="en", timeout=60)
    try:
        ws = yc.excel.Worksheets(1)
        here = [plain(ws.Range(a).Value2) for a in cells]
        yc.excel.ActiveWorkbook.SaveCopyAs(os.path.join(OUT, "linked.xlsx"))
    finally:
        p.terminate()
    for a, v, h in zip(cells, excel, here):
        if not agrees(v, h):
            bad += 1
            print(f"DIFFERS linked_excel.xlsx {a}: Excel {v['value']!r}, YCGrid {h!r}", flush=True)
    # ... and the copy YCGrid saves of it opens in Excel, with the same
    g = excel_reads(OUT, [{"name": "linked.xlsx", "cells": [{"s": 1, "a": a} for a in cells], "recalc": False}]).get("linked.xlsx")
    if not g or not g["ok"] or len(g["values"]) != len(cells):
        bad += 1
        print(f"REFUSED linked.xlsx: {(g or {}).get('why', 'not read')[:160]}", flush=True)
    else:
        for a, v, back in zip(cells, excel, g["values"]):
            if back != v and not (v["kind"] == "number" and back["kind"] == "number" and M.close(float(v["value"]), float(back["value"]), 1e-9)):
                bad += 1
                print(f"DIFFERS linked.xlsx {a}: Excel's workbook {v['value']!r}, the copy {back['value']!r}", flush=True)
    # ... and the Strict Open XML workbook: its dates are the dates Excel has
    if not strict:
        bad += 1
        print("FAILED from_excel: Excel didn't make the Strict Open XML workbook", flush=True)
    else:
        p = yc.launch(os.path.join(OUT, "strict_excel.xlsx"), hidden=True, exe=EXE, lang="en", timeout=60)
        try:
            ws = yc.excel.Worksheets(1)
            here = [plain(ws.Range(f"A{i + 1}").Value2) for i in range(len(strict))]
        finally:
            p.terminate()
        for i, (v, h) in enumerate(zip(strict, here)):
            if not agrees(v, h):
                bad += 1
                print(f"DIFFERS strict_excel.xlsx A{i + 1}: Excel {v['value']!r}, YCGrid {h!r}", flush=True)
    # ... and the formulas as Excel writes them (its prefixes, its arrays): YCGrid reads the file and calculates the same
    same = newer = on_purpose = 0
    if len(written) != len(cases):
        bad += 1
        print("FAILED from_excel: Excel didn't make the workbook with the formulas", flush=True)
    else:
        p = yc.launch(os.path.join(OUT, "formulas_excel.xlsx"), hidden=True, exe=EXE, lang="en", timeout=120)
        try:
            ws = yc.excel.Worksheets(1)
            here = [[plain(ws.Range(a1(r + dr, c + dc)).Value2) for dr, dc in ((0, 0), (1, 0), (0, 1))] for r, c in where]
            texts = [ws.Range(a1(r, c)).Formula2 for r, c in where]
        finally:
            p.terminate()
        for (name, f), vals, h, text in zip(cases, written, here, texts):
            for v in vals:
                if v["kind"] == "error":
                    v["value"] = M.ERRORS.get(int(v["value"]), v["value"])
            if all(agrees(v, x) for v, x in zip(vals, h)):
                same += 1
            elif name in M.KNOWN:
                on_purpose += 1
            elif vals[0]["kind"] == "error" and vals[0]["value"] == "#NAME?":
                newer += 1  # (a function this Excel doesn't have: its file holds no value of it)
            else:
                bad += 1
                print(f"DIFFERS ={f[:110]}: Excel {[v['value'] for v in vals]!r}, YCGrid {h!r} (it reads {str(text)[:110]})", flush=True)
    # ... and the formulas written plain: Excel reads each for one value, and so does YCGrid
    where = plain_workbook(os.path.join(OUT, "plain.xlsx"))
    g = excel_reads(OUT, [{"name": "plain.xlsx", "cells": [{"s": 1, "a": a} for a in where], "recalc": True}]).get("plain.xlsx")
    if not g or not g["ok"] or len(g["values"]) != len(where):
        bad += 1
        print(f"REFUSED plain.xlsx: {(g or {}).get('why', 'not read')[:160]}", flush=True)
    else:
        p = yc.launch(os.path.join(OUT, "plain.xlsx"), hidden=True, exe=EXE, lang="en", timeout=120)
        try:
            ws = yc.excel.Worksheets(1)
            here = [(plain(ws.Range(a).Value2), ws.Range(a).Formula2) for a in where]
        finally:
            p.terminate()
        for k, (a, v, (h, text)) in enumerate(zip(where, g["values"], here)):
            if not agrees(v, h):
                bad += 1
                print(f"DIFFERS plain.xlsx ={PLAIN[k // 2]} in row {a[-2:].lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ')}: Excel {v['value']!r} ({g['texts'][k]}), YCGrid {h!r} ({text})", flush=True)
    print(f"from_excel: a workbook that reads another ({len(cells)} cells, and its copy), a Strict Open XML workbook ({len(strict)} cells), {len(cases)} formulas as "
          f"Excel writes them ({same} the same, {on_purpose} different on purpose, {newer} of functions this Excel doesn't know) and {len(PLAIN)} written plain: "
          f"{bad} with a problem", flush=True)
    return bad


def main() -> int:
    global OUT, EXE, VERBOSE
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--only", default="books,codes,formulas,from_excel", help="the parts to run, with commas")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--verbose", action="store_true", help="also the calls YCGrid refused while a workbook was built")
    args = ap.parse_args()
    EXE, VERBOSE = args.exe, args.verbose
    sys.path.insert(0, os.path.join(os.path.dirname(EXE), "python"))
    sys.stdout.reconfigure(encoding="utf-8")
    parts = {"books": books_part, "codes": codes_part, "formulas": formulas_part, "from_excel": from_excel_part}
    bad = 0
    for name in args.only.split(","):
        if name not in parts:
            print(f"no part {name!r}: {', '.join(parts)}")
            return 2
        OUT = tempfile.mkdtemp(prefix=f"yc_excel_opens_{name}_")
        try:
            n = parts[name]()
        except NoExcel as e:
            print(e)
            shutil.rmtree(OUT, ignore_errors=True)
            return 2
        bad += n
        if n:
            print(f"   (the workbooks are in {OUT})")
        else:
            shutil.rmtree(OUT, ignore_errors=True)
    return 1 if bad else 0


EXE = ""
VERBOSE = False

if __name__ == "__main__":
    sys.exit(main())
