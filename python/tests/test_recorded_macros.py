# SPDX-License-Identifier: Apache-2.0
"""Macros as Excel records them and as people write them (from yc.excel import *, the active objects, every argument the
recorder writes): each line runs, or the macro stops there. Most tests name every cell in full, so what a macro leans on
(Range(Selection, Selection.End(xlDown)), ActiveChart, Selection.ShapeRange, With Selection.Borders...) went untested."""
import os
import shutil
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")

RECORDED = r"""
Range("A1").Select()
ActiveCell.FormulaR1C1 = "Name"
Range("B1").Select()
ActiveCell.FormulaR1C1 = "Qty"
ActiveCell.Offset(0,1).Range("A1").Select()
ActiveCell.Value = "Price"
Range("A2:C6").Value = [["b",3,1.5],["a",1,2.5],["c",2,3.5],["a",5,4.5],["d",4,5.5]]
Range("D1").Select()
ActiveCell.FormulaR1C1 = "Total"
Range("D2").Select()
ActiveCell.FormulaR1C1 = "=RC[-2]*RC[-1]"
Selection.AutoFill(Destination=Range("D2:D6"), Type=xlFillDefault)
Range("D2:D6").Select()
Selection.AutoFill(Destination=Range("D2:D8"))
Selection.ClearContents()
Range("D2:D6").FormulaR1C1 = "=RC[-2]*RC[-1]"
Range("A1:D1").Select()
Selection.Font.Bold = True
Selection.Interior.Pattern = xlSolid
Selection.Interior.PatternColorIndex = xlAutomatic
Selection.Interior.ThemeColor = xlThemeColorAccent1
Selection.Interior.TintAndShade = 0.599993896298105
Selection.Interior.PatternTintAndShade = 0
Selection.Borders(xlDiagonalDown).LineStyle = xlNone
Selection.Borders(xlDiagonalUp).LineStyle = xlNone
Selection.Borders(xlEdgeLeft).LineStyle = xlContinuous
Selection.Borders(xlEdgeLeft).ColorIndex = 0
Selection.Borders(xlEdgeLeft).TintAndShade = 0
Selection.Borders(xlEdgeLeft).Weight = xlThin
Selection.Borders(xlInsideVertical).LineStyle = xlNone
Selection.HorizontalAlignment = xlCenter
Selection.VerticalAlignment = xlBottom
Selection.WrapText = False
Selection.Orientation = 0
Selection.AddIndent = False
Selection.IndentLevel = 0
Selection.ShrinkToFit = False
Selection.ReadingOrder = xlContext
Selection.MergeCells = False
Selection.Font.Name = "Calibri"
Selection.Font.Size = 14
Selection.Font.Strikethrough = False
Selection.Font.Superscript = False
Selection.Font.Subscript = False
Selection.Font.OutlineFont = False
Selection.Font.Shadow = False
Selection.Font.Underline = xlUnderlineStyleNone
Selection.Font.ThemeColor = xlThemeColorLight1
Selection.Font.TintAndShade = 0
Selection.Font.ThemeFont = xlThemeFontMinor
Selection.Font.Color = -16776961
Selection.Font.FontStyle = "Bold Italic"
Selection.NumberFormat = "@"
Selection.NumberFormat = "General"
Selection.Style = "Currency"
Selection.NumberFormat = "_($* #,##0.0_);_($* (#,##0.0);_($* ""-""??_);_(@_)"
Selection.Style = "Normal"
Selection.FormatConditions.Add(Type=xlCellValue, Operator=xlGreater, Formula1="=3")
Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority()
Selection.FormatConditions(1).Font.Color = -16383844
Selection.FormatConditions(1).Interior.PatternColorIndex = xlAutomatic
Selection.FormatConditions(1).Interior.Color = 13551615
Selection.FormatConditions(1).Interior.TintAndShade = 0
Selection.FormatConditions(1).StopIfTrue = False
Selection.FormatConditions.AddColorScale(ColorScaleType=3)
Selection.FormatConditions(1).ColorScaleCriteria(1).Type = xlConditionValueLowestValue
Selection.FormatConditions(1).ColorScaleCriteria(1).FormatColor.Color = 7039480
Selection.FormatConditions(1).ColorScaleCriteria(2).Type = xlConditionValuePercentile
Selection.FormatConditions(1).ColorScaleCriteria(2).Value = 50
Selection.FormatConditions.AddDatabar()
Selection.FormatConditions(Selection.FormatConditions.Count).ShowValue = True
Selection.FormatConditions(Selection.FormatConditions.Count).MinPoint.Modify(newtype=xlConditionValueAutomaticMin)
Selection.FormatConditions(Selection.FormatConditions.Count).BarColor.Color = 13012579
Selection.FormatConditions(Selection.FormatConditions.Count).BarFillType = xlDataBarFillGradient
Selection.FormatConditions(Selection.FormatConditions.Count).Direction = xlContext
Selection.FormatConditions(Selection.FormatConditions.Count).AxisPosition = xlDataBarAxisAutomatic
Selection.FormatConditions.AddIconSetCondition()
Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority()
Selection.FormatConditions(1).ReverseOrder = False
Selection.FormatConditions(1).ShowIconOnly = False
Selection.FormatConditions(1).IconSet = ActiveWorkbook.IconSets(xl3Arrows)
Selection.FormatConditions(1).IconCriteria(2).Type = xlConditionValuePercent
Selection.FormatConditions(1).IconCriteria(2).Value = 33
Selection.FormatConditions(1).IconCriteria(2).Operator = 7
Selection.FormatConditions.AddTop10()
Selection.FormatConditions.AddAboveAverage()
Selection.FormatConditions.AddUniqueValues()
Cells.FormatConditions.Delete()
Columns("A:A").Select()
Selection.ColumnWidth = 12.5
Columns("A:D").EntireColumn.AutoFit()
Rows("1:1").RowHeight = 20
Rows("1:1").EntireRow.AutoFit()
Selection.EntireRow.Hidden = True
Cells.EntireRow.Hidden = False
Rows("3:3").Select()
Selection.Insert(Shift=xlDown, CopyOrigin=xlFormatFromLeftOrAbove)
Selection.Delete(Shift=xlUp)
Range("A1").Select()
Selection.CurrentRegion.Select()
Range(Selection, Selection.End(xlDown)).Select()
Range(Selection, Selection.End(xlToRight)).Select()
Range(Selection, ActiveCell.SpecialCells(xlLastCell)).Select()
Selection.Copy()
Range("G1").Select()
ActiveSheet.Paste()
Selection.PasteSpecial(Paste=xlPasteValues, Operation=xlNone, SkipBlanks=False, Transpose=False)
Application.CutCopyMode = False
Selection.Clear()
Range("A1:D6").Copy(Destination=Range("G1"))
ActiveWorkbook.ActiveSheet.Sort.SortFields.Clear()
ActiveWorkbook.ActiveSheet.Sort.SortFields.Add2(Key=Range("G2:G6"), SortOn=xlSortOnValues, Order=xlAscending, DataOption=xlSortNormal)
ActiveWorkbook.ActiveSheet.Sort.SetRange(Range("G1:J6"))
ActiveWorkbook.ActiveSheet.Sort.Header = xlYes
ActiveWorkbook.ActiveSheet.Sort.MatchCase = False
ActiveWorkbook.ActiveSheet.Sort.Orientation = xlTopToBottom
ActiveWorkbook.ActiveSheet.Sort.SortMethod = xlPinYin
ActiveWorkbook.ActiveSheet.Sort.Apply()
assert Range("G2").Value=="a", Range("G2:G6").Value
Range("G1").Select()
Selection.AutoFilter()
ActiveSheet.Range("$G$1:$J$6").AutoFilter(Field=1, Criteria1="=a", Operator=xlOr, Criteria2="=b")
ActiveSheet.Range("$G$1:$J$6").AutoFilter(Field=2, Criteria1=">1", Operator=xlAnd)
ActiveSheet.ShowAllData()
ActiveSheet.Range("$G$1:$J$6").AutoFilter(Field=1, Criteria1=["a","c"], Operator=xlFilterValues)
ActiveSheet.AutoFilter.ShowAllData()
Selection.AutoFilter()
ActiveSheet.Range("$G$1:$J$6").RemoveDuplicates(Columns=1, Header=xlYes)
ActiveSheet.Range("$G$1:$J$6").RemoveDuplicates(Columns=[1,2], Header=xlYes)
Range("G1:J6").Select()
ActiveSheet.ListObjects.Add(xlSrcRange, Range("$G$1:$J$6"), None, xlYes).Name = "Table1"
ActiveSheet.ListObjects("Table1").TableStyle = "TableStyleMedium2"
ActiveSheet.ListObjects("Table1").ShowTotals = True
Range("Table1[[#Totals],[Total]]").Select()
Range("Table1[Qty]").Select()
ActiveSheet.ListObjects("Table1").ListColumns("Qty").TotalsCalculation = xlTotalsCalculationAverage
ActiveSheet.ListObjects("Table1").ListRows.Add()
ActiveSheet.ListObjects("Table1").ListColumns.Add()
ActiveSheet.ListObjects("Table1").Range.AutoFilter(Field=1, Criteria1="a")
ActiveSheet.ListObjects("Table1").AutoFilter.ShowAllData()
ActiveSheet.ListObjects("Table1").Unlist()
ActiveWindow.FreezePanes = False
Range("B2").Select()
ActiveWindow.FreezePanes = True
ActiveWindow.SplitColumn = 0
ActiveWindow.SplitRow = 1
ActiveWindow.FreezePanes = False
ActiveWindow.SmallScroll(Down=3)
ActiveWindow.ScrollRow = 1
ActiveWindow.ScrollColumn = 1
ActiveWindow.LargeScroll(Down=1)
ActiveWindow.Zoom = 85
ActiveWindow.DisplayGridlines = False
ActiveWindow.DisplayHeadings = True
ActiveWindow.View = xlPageBreakPreview
ActiveWindow.View = xlNormalView
Sheets.Add(After=ActiveSheet)
Sheets(1).Select()
Sheets(1).Name = "Data"
Sheets("Data").Select()
Sheets("Data").Copy(Before=Sheets(1))
Sheets(1).Move(After=Sheets(2))
Sheets("Data").Select()
Sheets("Data").Tab.Color = 255
Sheets("Data").Tab.TintAndShade = 0
Sheets("Sheet2").Visible = False
Sheets("Sheet2").Visible = True
Sheets("Data").Activate()
Range("A1:D6").Select()
ActiveSheet.Shapes.AddChart2(227, xlLine).Select()
ActiveChart.SetSourceData(Source=Range("Data!$A$1:$B$6"))
ActiveChart.ChartTitle.Select()
ActiveChart.ChartTitle.Text = "My chart"
Selection.Format.TextFrame2.TextRange.Characters.Text = "My chart"
ActiveChart.Axes(xlValue).Select()
ActiveChart.Axes(xlValue).MaximumScale = 10
ActiveChart.Axes(xlValue).MinimumScale = 0
ActiveChart.Axes(xlValue).MajorUnit = 2
ActiveChart.SetElement(msoElementLegendBottom)
ActiveChart.SetElement(msoElementDataLabelOutSideEnd)
ActiveChart.FullSeriesCollection(1).Select()
ActiveChart.FullSeriesCollection(1).Name = "=Data!$B$1"
ActiveChart.SeriesCollection.NewSeries()
ActiveChart.FullSeriesCollection(2).Values = "=Data!$C$2:$C$6"
ActiveChart.FullSeriesCollection(2).XValues = "=Data!$A$2:$A$6"
ActiveChart.FullSeriesCollection(2).ChartType = xlColumnClustered
ActiveChart.FullSeriesCollection(2).AxisGroup = 2
ActiveChart.ChartArea.Select()
ActiveChart.ChartStyle = 233
ActiveChart.ClearToMatchStyle()
ActiveChart.ChartType = xlXYScatterSmooth
ActiveChart.ApplyLayout(3)
ActiveSheet.ChartObjects("Chart 1").Activate()
ActiveSheet.Shapes("Chart 1").IncrementLeft(10)
ActiveSheet.Shapes("Chart 1").ScaleWidth(1.2, msoFalse, msoScaleFromTopLeft)
ActiveChart.PlotArea.Select()
ActiveChart.Location(Where=xlLocationAsNewSheet)
Sheets("Data").Select()
ActiveSheet.Shapes.AddShape(msoShapeRectangle, 10, 10, 100, 50).Select()
Selection.ShapeRange.Fill.ForeColor.RGB = 255
Selection.ShapeRange.Fill.Visible = msoTrue
Selection.ShapeRange.Fill.Transparency = 0
Selection.ShapeRange.Fill.Solid()
Selection.ShapeRange.Line.Visible = msoFalse
Selection.ShapeRange.TextFrame2.TextRange.Text = "Hi"
Selection.ShapeRange.IncrementRotation(45)
Selection.ShapeRange.Flip(msoFlipHorizontal)
Selection.Delete()
Range("A1").Select()
Range("A2").AddComment()
Range("A2").Comment.Visible = False
Range("A2").Comment.Text(Text="note")
Range("A2").Comment.Delete()
ActiveSheet.Hyperlinks.Add(Anchor=Selection, Address="https://a.example", TextToDisplay="x")
Selection.Hyperlinks(1).Delete()
Range("E2").Select()
Selection.Validation.Delete()
Selection.Validation.Add(Type=xlValidateList, AlertStyle=xlValidAlertStop, Operator=xlBetween, Formula1="a,b,c")
Selection.Validation.IgnoreBlank = True
Selection.Validation.InCellDropdown = True
Selection.Validation.InputTitle = ""
Selection.Validation.ErrorTitle = ""
Selection.Validation.InputMessage = ""
Selection.Validation.ErrorMessage = ""
Selection.Validation.IMEMode = xlIMEModeNoControl
Selection.Validation.ShowInput = True
Selection.Validation.ShowError = True
ActiveWorkbook.Names.Add(Name="rng", RefersToR1C1="=Data!R1C1:R6C4")
ActiveWorkbook.Names("rng").Comment = ""
Application.Goto(Reference="rng")
assert Selection.Address=="$A$1:$D$6", Selection.Address
Range("A2:A6").Select()
Selection.TextToColumns(Destination=Range("A2"), DataType=xlDelimited, TextQualifier=xlDoubleQuote, ConsecutiveDelimiter=False, Tab=True, Semicolon=False, Comma=False, Space=False, Other=False, FieldInfo=[1,1], TrailingMinusNumbers=True)
Cells.Replace(What="a", Replacement="z", LookAt=xlPart, SearchOrder=xlByRows, MatchCase=False, SearchFormat=False, ReplaceFormat=False, FormulaVersion=0)
Cells.Find(What="z", After=ActiveCell, LookIn=xlFormulas2, LookAt=xlPart, SearchOrder=xlByRows, SearchDirection=xlNext, MatchCase=False, SearchFormat=False).Activate()
Cells.FindNext(After=ActiveCell).Activate()
Selection.SpecialCells(xlCellTypeConstants, 23).Select()
Range("A1:D6").Select()
Selection.Subtotal(GroupBy=1, Function=xlSum, TotalList=[4], Replace=True, PageBreaks=False, SummaryBelowData=True)
ActiveSheet.Outline.ShowLevels(RowLevels=2)
Selection.RemoveSubtotal()
Range("A20:C23").Value = [["Name","Qty","Px"],["a",1,2],["b",2,3],["a",3,4]]
ActiveWorkbook.PivotCaches().Create(SourceType=xlDatabase, SourceData="Data!R20C1:R23C3", Version=8).CreatePivotTable(TableDestination="Data!R30C1", TableName="PivotTable1", DefaultVersion=8)
ActiveSheet.PivotTables("PivotTable1").PivotFields("Name").Orientation = xlRowField
ActiveSheet.PivotTables("PivotTable1").PivotFields("Name").Position = 1
ActiveSheet.PivotTables("PivotTable1").AddDataField(ActiveSheet.PivotTables("PivotTable1").PivotFields("Qty"), "Sum of Qty", xlSum)
ActiveSheet.PivotTables("PivotTable1").PivotCache().Refresh()
ActiveSheet.PivotTables("PivotTable1").PivotSelect("", xlDataAndLabel, True)
ActiveSheet.PageSetup.PrintTitleRows = "$1:$1"
ActiveSheet.PageSetup.PrintArea = "$A$1:$D$10"
ActiveSheet.PageSetup.LeftHeader = ""
ActiveSheet.PageSetup.CenterFooter = "&P"
ActiveSheet.PageSetup.LeftMargin = Application.InchesToPoints(0.7)
ActiveSheet.PageSetup.Orientation = xlLandscape
ActiveSheet.PageSetup.PaperSize = xlPaperA4
ActiveSheet.PageSetup.Zoom = False
ActiveSheet.PageSetup.FitToPagesWide = 1
ActiveSheet.PageSetup.FitToPagesTall = 0
ActiveSheet.PageSetup.PrintQuality = 600
ActiveSheet.PageSetup.OddAndEvenPagesHeaderFooter = False
ActiveSheet.PageSetup.EvenPage.LeftHeader.Text = ""
ActiveSheet.PageSetup.FirstPage.RightFooter.Text = ""
Application.PrintCommunication = False
Application.PrintCommunication = True
ActiveSheet.HPageBreaks.Add(Before=ActiveCell)
ActiveSheet.ResetAllPageBreaks()
ActiveSheet.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
ActiveSheet.Unprotect()
ActiveWorkbook.Protect(Structure=True, Windows=False)
ActiveWorkbook.Unprotect()
Range("F1").Select()
ActiveCell.Formula2R1C1 = "=SORT(RC[-5]:R[5]C[-5])"
Selection.FormulaArray = "=R1C1:R3C1"
Selection.ClearContents()
Range("B8").Select()
Range("A1:C1").Merge()
Selection.UnMerge()
Range("A1:C1").UnMerge()
Selection.Borders.LineStyle = xlNone
Selection.BorderAround(xlContinuous, xlMedium)
Range("A1:A3").Select()
Selection.Group()
Selection.Rows.Group()
Selection.Rows.Ungroup()
Selection.Rows.Ungroup()
Selection.Columns.Group()
Selection.Columns.Ungroup()
Selection.ClearFormats()
Selection.ClearComments()
Selection.ClearHyperlinks()
Selection.Insert(Shift=xlToRight)
Selection.Delete(Shift=xlToLeft)
Selection.FillDown()
Selection.DataSeries(Rowcol=xlColumns, Type=xlLinear, Date=xlDay, Step=1, Trend=False)
ActiveCell.Characters(Start=1, Length=1).Font.Bold = True
Application.Calculate()
Application.ScreenUpdating = False
Application.ScreenUpdating = True
Application.Calculation = xlManual
Application.Calculation = xlAutomatic
Application.DisplayAlerts = False
Application.EnableEvents = True
Application.StatusBar = "x"
Application.StatusBar = False
Application.WindowState = xlMaximized
ActiveWindow.WindowState = xlNormal
ActiveWindow.SelectedSheets.Count
ActiveSheet.Next.Select()
ActiveSheet.Previous.Select()
ActiveSheet.Columns("B:B").Hidden = True
Columns("A:C").Select()
Selection.EntireColumn.Hidden = False
Range("A65536").End(xlUp).Select()
Cells(Rows.Count, "A").End(xlUp).Offset(1, 0).Select()
Range("A1").Resize(3,2).Select()
Range("A" + str(Rows.Count)).End(xlUp).Row
Range("A1:" + Cells(3,3).Address).Select()
Range(Cells(1, 1), Cells(Rows.Count, 1).End(xlUp)).Select()
Range("A1", Range("A1").End(xlDown)).Select()
ActiveSheet.UsedRange.SpecialCells(xlCellTypeLastCell).Row
ActiveSheet.UsedRange.Rows.Count
ActiveSheet.UsedRange.Columns(1).Select()
Range("A:A,C:C").Select()
Union(Range("A1"), Range("C1")).Select()
Intersect(Selection, ActiveSheet.UsedRange).Select()
Selection.Areas.Count
Selection.Areas(1).Address
Selection.Cells(1,1).Value
Selection.Cells(1).Select()
Selection.Count
Selection.Rows(1).Select()
Selection.Columns(1).Address
Selection.Row
Selection.Address(False, False)
Selection.Address(RowAbsolute=False, ColumnAbsolute=False, ReferenceStyle=xlA1)
ActiveCell.Address(0,0)
ActiveCell.EntireRow.Select()
ActiveCell.EntireColumn.Address
ActiveCell.CurrentRegion.Rows.Count
ActiveCell.NumberFormat
ActiveCell.HasFormula
ActiveCell.Text
Selection.Value = Selection.Value
Selection.Value2 = Selection.Value2
Selection.Formula = "=1+1"
Selection.Calculate()
"""

WRITTEN = r"""
ws = ThisWorkbook.Worksheets(1)
wb = ActiveWorkbook
ws.Range("A1:D1").Value = Array("Date","Sym","Qty","Px")
ws.Range("A2:D6").Value = [["2024-01-02","AAPL",10,1.5],["2024-01-03","MSFT",20,2.5],["2024-01-04","AAPL",30,3.5],["2024-01-05","TSM",40,4.5],["2024-01-08","MSFT",50,5.5]]
lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
assert lastRow==6
lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
assert lastCol==4
lastRow = ws.UsedRange.Rows(ws.UsedRange.Rows.Count).Row
lastRow = ws.Cells.Find("*", SearchOrder=xlByRows, SearchDirection=xlPrevious).Row
assert lastRow==6
lastCol = ws.Cells.Find(What="*", After=ws.Range("A1"), LookIn=xlValues, LookAt=xlPart, SearchOrder=xlByColumns, SearchDirection=xlPrevious).Column
lastRow = ws.Range("A1").CurrentRegion.Rows.Count
lastRow = ws.Range("A1").SpecialCells(xlCellTypeLastCell).Row
for c in ws.Range("C2:C6"): c.Value = c.Value * 2
for c in ws.Range("C2:C6").Cells: c.Offset(0, 2).Value = c.Value
for r in ws.Range("A2:D6").Rows: r.Cells(1, 5).Value = r.Cells(1,3).Value + r.Cells(1,4).Value
for r in ws.UsedRange.Rows: x = r.Row
for col in ws.UsedRange.Columns: x = col.Column
for a in Union(ws.Range("A1:A2"), ws.Range("C3")).Areas: x = a.Address
for sh in wb.Worksheets: x = sh.Name
for sh in wb.Sheets: x = sh.Name
for i in range(1, wb.Worksheets.Count + 1): x = wb.Worksheets(i).Name
for n in wb.Names: x = n.Name
for lo in ws.ListObjects: x = lo.Name
for sp in ws.Shapes: x = sp.Name
for ch in ws.ChartObjects(): x = ch.Name
for w in Application.Windows: x = w.Caption
arr = ws.Range("A1:D6").Value
assert UBound(arr, 1) == 6, UBound(arr,1)
assert LBound(arr, 1) == 1
ws.Range("G1").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
ws.Range("G1:J6").ClearContents()
x = Application.WorksheetFunction.VLookup("MSFT", ws.Range("B2:D6"), 2, False)
assert x==40, x
x = Application.VLookup("ZZZ", ws.Range("B2:D6"), 2, False)
assert IsError(x)
x = Application.Match("TSM", ws.Range("B:B"), 0)
assert x==5
x = Application.WorksheetFunction.Match("TSM", ws.Columns(2), 0)
x = Application.Index(ws.Range("A1:D6"), 2, 2)
assert x=="AAPL", x
x = WorksheetFunction.CountIf(ws.Range("B2:B6"), "AAPL")
x = WorksheetFunction.SumIfs(ws.Range("C2:C6"), ws.Range("B2:B6"), "AAPL")
assert x==80, x
x = WorksheetFunction.Max(ws.Range("C2:C6"), 1000)
x = WorksheetFunction.Transpose(ws.Range("A1:D1"))
x = WorksheetFunction.RoundUp(1.23, 1)
x = WorksheetFunction.Text(45000, "yyyy-mm-dd")
x = Application.Sum(ws.Range("C2:C6"))
x = Application.Average(Array(1,2,3))
assert x==2
x = Application.Evaluate("SUM(C2:C6)")
x = Evaluate("SUM(C2:C6)")
x = ws.Evaluate("SUM(C2:C6)")
x = Application.Min(1,2,3)
assert Application.CountA(ws.Cells) > 0
x = Application.International(xlDecimalSeparator)
x = Application.UserName
x = Application.Version
x = Application.OperatingSystem
x = Application.PathSeparator
x = Application.ThisWorkbook.Name
x = Application.ActiveWorkbook.Path
x = wb.FullName
x = wb.Saved
x = Format(1234.5, "#,##0.00")
assert x=="1,234.50", x
x = Format(DateSerial(2024,1,2), "yyyy-mm-dd")
assert x=="2024-01-02", x
x = Left("abc", 2) + Right("abc", 1) + Mid("abc", 2, 1)
x = InStr("abcabc", "ca")
assert x==3
x = InStr(2, "abcabc", "a")
assert x==4
x = Split("a,b,c", ",")
assert UBound(x)==2
x = Join(Array("a","b"), "-")
x = Replace("abc", "b", "x")
x = UCase("a") + LCase("B") + Trim(" a ")
x = Len("abc")
x = CStr(1) ; y = CLng("2") ; z = CDbl("1.5")
x = IsNumeric("1.5")
x = IsEmpty(ws.Range("Z99").Value)
assert x
x = IsDate("2024-01-01")
x = Now(); x = Date(); x = Time(); x = Timer()
x = Year(Now()); x = Month(Now()); x = Day(Now()); x = Weekday(Now())
x = DateAdd("d", 1, Now())
x = DateDiff("d", DateSerial(2024,1,1), DateSerial(2024,1,5))
assert x==4
x = DateValue("2024-01-01")
x = TimeValue("10:30")
x = RGB(255,0,0)
x = Int(1.5); x = Fix(-1.5); x = Abs(-1); x = Round(1.235, 2); x = Sqr(4); x = Rnd()
x = Asc("a"); x = Chr(97); x = Val("12abc"); x = String(3, "x"); x = Space(2); x = StrReverse("abc"); x = StrComp("a","b")
x = IIf(True, 1, 2)
ws.Range("A2:A6").NumberFormat = "yyyy-mm-dd"
ws.Range("C:C").NumberFormat = "#,##0"
ws.Columns("A").ColumnWidth = 15
ws.Columns(2).ColumnWidth = 10
ws.Columns("C:D").AutoFit()
ws.Rows(1).Font.Bold = True
ws.Rows("1:2").RowHeight = 20
ws.Range("A1").EntireRow.Font.Italic = True
ws.Range("A1").EntireColumn.AutoFit()
ws.Cells.Font.Name = "Arial"
ws.Cells.Font.Size = 10
ws.Cells.Interior.ColorIndex = xlNone
ws.Cells.HorizontalAlignment = xlGeneral
ws.Cells.EntireColumn.AutoFit()
ws.Cells(1,1).Interior.Color = RGB(255,255,0)
ws.Cells(1,1).Interior.Color = vbYellow
ws.Cells(1,1).Interior.Color = rgbLightBlue
ws.Cells(1,1).Font.Color = vbRed
ws.Cells(1,"B").Value = "Sym"
ws.Range("A1").Borders.LineStyle = xlContinuous
ws.Range("A1:D6").Borders(xlInsideHorizontal).Weight = xlThin
ws.Range("A1:D6").Sort(Key1=ws.Range("B1"), Order1=xlAscending, Key2=ws.Range("C1"), Order2=xlDescending, Header=xlYes)
ws.Range("A1:D6").Sort(ws.Range("A1"), xlAscending, Header=xlYes)
ws.Range("A1:D6").AutoFilter(2, "AAPL")
x = ws.AutoFilter.Range.Columns(1).SpecialCells(xlCellTypeVisible).Cells.Count - 1
assert x==2, x
ws.Range("A1:D6").SpecialCells(xlCellTypeVisible).Copy(ws.Range("L1"))
assert ws.Range("M3").Value=="AAPL" and ws.Range("M4").Value is None
ws.AutoFilter.Range.Offset(1,0).SpecialCells(xlCellTypeVisible).EntireRow.Address
ws.AutoFilterMode = False
ws.Range("L:O").Delete()
ws.Range("A1:D6").AdvancedFilter(Action=xlFilterCopy, CopyToRange=ws.Range("L1"), Unique=True)
ws.Range("L:O").Clear()
ws.Range("B1:B6").AdvancedFilter(xlFilterCopy, None, ws.Range("L1"), True)
assert ws.Range("L4").Value is not None
ws.Range("L:L").Delete(xlToLeft)
ws.Range("A7").EntireRow.Insert()
ws.Rows(7).Delete()
ws.Range("B1").EntireColumn.Insert(xlToRight)
ws.Columns(2).Delete()
ws.Range("A3:D3").Delete(xlUp)
ws.Range("A3:D3").Insert(xlDown)
ws.Range("F2").Formula = "=C2*D2"
ws.Range("F2:F6").FillDown()
ws.Range("F2").AutoFill(ws.Range("F2:F6"))
ws.Range("F2:F6").Formula = "=C2*D2"
ws.Range("F2:F6").Value = ws.Range("F2:F6").Value
ws.Range("G2:G6").FormulaR1C1 = "=RC[-4]+1"
ws.Range("H2").Formula2 = "=UNIQUE(B2:B6)"
ws.Range("H2").ClearContents()
ws.Range("F2:G6").Copy()
ws.Range("N1").PasteSpecial(xlPasteValues)
ws.Range("N1").PasteSpecial(Paste=xlPasteFormats)
ws.Range("N10").PasteSpecial(xlPasteAll, Transpose=True)
Application.CutCopyMode = False
ws.Range("N:Z").Clear()
ws.Range("A1:D1").Copy(Destination=ws.Range("N1"))
ws.Range("N1:Q1").Cut(ws.Range("N5"))
ws.Range("N5:Q5").ClearContents()
ws.Range("A1").AddComment("hi")
ws.Range("A1").Comment.Shape.Visible = False
x = ws.Range("A1").Comment.Text()
ws.Range("A1").ClearComments()
ws.Range("A1").Name = "myname"
x = ws.Range("myname").Address
wb.Names.Add("total", "=SUM(Sheet1!$C$2:$C$6)") if ws.Name=="Sheet1" else wb.Names.Add("total", "=1")
x = wb.Names("myname").RefersToRange.Address
wb.Names("myname").Delete()
ws2 = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
ws2.Name = "Report"
ws.Copy(After=ws2)
Application.DisplayAlerts = False
ActiveSheet.Delete()
ws2.Delete()
Application.DisplayAlerts = True
x = [s.Name for s in wb.Worksheets]
assert "Report" not in x, x
wb.Worksheets.Add().Name = "S2"
wb.Worksheets("S2").Visible = xlSheetHidden
wb.Worksheets("S2").Visible = xlSheetVeryHidden
wb.Worksheets("S2").Visible = True
wb.Sheets("S2").Move(Before=wb.Sheets(1))
wb.Worksheets("S2").Range("A1").Value = wb.Worksheets(2).Range("A1").Value
ws.Activate()
ws.Range("A1").Select()
ActiveCell.Offset(1,1).Select()
ActiveCell.End(xlDown).Select()
ActiveCell.Resize(2,2).Select()
Application.Goto(ws.Range("A1"), True)
ActiveWindow.ScrollRow = 1
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
Application.EnableEvents = False
Application.Calculation = xlCalculationAutomatic
Application.EnableEvents = True
Application.ScreenUpdating = True
Application.StatusBar = False
co = ws.ChartObjects().Add(10, 10, 300, 200)
co.Name = "c1"
co.Chart.ChartType = xlLine
co.Chart.SetSourceData(ws.Range("A1:B6"))
co.Chart.SetSourceData(Source=ws.Range("C1:D6"), PlotBy=xlColumns)
co.Chart.HasTitle = True
co.Chart.ChartTitle.Text = "T"
co.Chart.ChartTitle.Characters.Text = "T2"
co.Chart.HasLegend = False
s = co.Chart.SeriesCollection().NewSeries()
s.Name = "n"
s.Values = ws.Range("C2:C6")
s.XValues = ws.Range("A2:A6")
s.Format.Line.ForeColor.RGB = RGB(255,0,0)
s.MarkerStyle = xlMarkerStyleCircle
s.HasDataLabels = True
s.Delete()
co.Chart.Axes(xlCategory).HasTitle = True
co.Chart.Axes(xlCategory).AxisTitle.Text = "x"
co.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Characters.Text = "x2"
co.Chart.Axes(xlValue).TickLabels.NumberFormat = "0.0"
co.Chart.Axes(xlValue).HasMajorGridlines = False
co.Chart.PlotArea.Interior.Color = RGB(240,240,240)
co.Chart.ChartArea.Border.LineStyle = xlNone
co.Chart.Export(os.path.join(T,"c.png"))
co.Left = ws.Range("H2").Left; co.Top = ws.Range("H2").Top; co.Width = 200; co.Height = 100
co.Delete()
shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, 10, 10, 100, 30)
shp.TextFrame.Characters.Text = "hi"
shp.TextFrame2.TextRange.Text = "hi"
shp.TextFrame.Characters().Font.Bold = True
shp.Fill.ForeColor.RGB = RGB(1,2,3)
shp.Line.Weight = 2
shp.Name = "tb"
ws.Shapes("tb").Delete()
lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D6"), XlListObjectHasHeaders=xlYes)
lo.Name = "Trades"
x = lo.DataBodyRange.Rows.Count
x = lo.ListColumns("Qty").DataBodyRange.Address
x = lo.HeaderRowRange.Value
for lr in lo.ListRows: x = lr.Range.Cells(1,1).Value
r = lo.ListRows.Add()
r.Range.Value = Array("2024-01-09","X",1,2)
r.Range.Cells(1,2).Value = "Y"
lo.ListColumns.Add().Name = "New"
lo.ListColumns("New").DataBodyRange.Formula = "=[@Qty]*2"
lo.ListColumns("New").Delete()
lo.ShowTotals = True
lo.ListColumns(3).TotalsCalculation = xlTotalsCalculationSum
lo.ShowTotals = False
lo.Range.AutoFilter(2, "AAPL")
lo.AutoFilter.ShowAllData()
lo.Sort.SortFields.Clear()
lo.Sort.SortFields.Add(Key=lo.ListColumns("Qty").Range, SortOn=xlSortOnValues, Order=xlDescending)
lo.Sort.Apply()
lo.Resize(ws.Range("A1:D8"))
ws.Range("Trades[Qty]").Select()
x = ws.Range("Trades[[Sym]:[Qty]]").Address
x = ws.Range("Trades[#Headers]").Address
x = Range("Trades[[#Headers],[Qty]]").Address
x = Range("Trades").Address
lo.Unlist()
wb.SaveAs(os.path.join(T,"a.xlsx"), FileFormat=xlOpenXMLWorkbook)
wb.SaveCopyAs(os.path.join(T,"b.xlsx"))
x = wb.Name
ws.ExportAsFixedFormat(xlTypePDF, os.path.join(T,"a.pdf"))
wb.ExportAsFixedFormat(Type=xlTypePDF, Filename=os.path.join(T,"b.pdf"), Quality=xlQualityStandard, IncludeDocProperties=True, IgnorePrintAreas=False, OpenAfterPublish=False)
x = wb.BuiltinDocumentProperties("Author").Value
wb.BuiltinDocumentProperties("Title").Value = "t"
ws.Protect("pw")
ws.Unprotect("pw")
ws.Range("A1").Locked = False
x = ws.ProtectContents
ws.Calculate()
Application.CalculateFull()
x = ws.Range("A1").HasFormula; x = ws.Range("A1").Text; x = ws.Range("A1").Value2; x = ws.Range("A1").Formula
x = ws.Range("A1:B2").MergeCells
ws.Range("A10:B10").Merge(True)
x = ws.Range("A10").MergeArea.Address
ws.Range("A10:B10").UnMerge()
x = Intersect(ws.Range("A1:B2"), ws.Range("C1")) is None
x = ws.Range("B2").Address(False, False)
x = ws.Cells(2,3).Address(RowAbsolute=False)
x = Split(ws.Cells(1, 28).Address, "$")[1]
assert x=="AB", x
x = ws.Range("A1").Column; x = ws.Range("AB1").Column
x = ws.Columns("AB").Column
x = ws.Range("A1:C3").Cells(2, 2).Address
x = ws.Range("A1:C3").Item(5).Address
x = ws.Range("A1:C3")(5).Address
x = ws.Range("A1:C3")(2,2).Address
x = ws.Range("A1:C3").Rows(2).Address
x = ws.Range("A1:C3").Columns(2).Cells(3).Address
x = ws.Range("A1:C3").Count
x = ws.Range("A1", "C3").Address
x = ws.Range(ws.Cells(1,1), ws.Cells(3,3)).Address
x = ws.Range("A" + CStr(2) + ":C" + CStr(5)).Address
x = ws.Range("A1").Offset(2).Address
x = ws.Range("A1").Offset(ColumnOffset=2).Address
x = ws.Range("A1").Parent.Name
x = ws.Range("A1").Worksheet.Name
x = ws.Parent.Name
x = ws.Index; x = ws.CodeName; x = ws.Type
x = ws.Next.Name if ws.Next is not None else ""
"""

CHARTS_AND_SHAPES = r"""
Range("A1:C6").Value = [["m","v","w"],["a",1,10],["b",2,20],["c",3,30],["d",4,40],["e",5,50]]
Range("A1:C6").Select()
ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select()
ActiveChart.SetSourceData(Source=Range("Sheet1!$A$1:$C$6"))
ActiveSheet.Shapes("Chart 1").Left = 200
ActiveSheet.ChartObjects("Chart 1").Activate()
ActiveChart.FullSeriesCollection(1).Select()
Selection.Format.Fill.Visible = msoTrue
Selection.Format.Fill.ForeColor.ObjectThemeColor = msoThemeColorAccent2
Selection.Format.Fill.ForeColor.TintAndShade = 0
Selection.Format.Fill.ForeColor.Brightness = 0
Selection.Format.Fill.ForeColor.RGB = RGB(255, 0, 0)
Selection.Format.Fill.Transparency = 0
Selection.Format.Fill.Solid()
Selection.Format.Line.Visible = msoTrue
Selection.Format.Line.ForeColor.ObjectThemeColor = msoThemeColorAccent1
Selection.Format.Line.ForeColor.RGB = RGB(0, 0, 255)
Selection.Format.Line.Transparency = 0
Selection.Format.Line.Weight = 2.25
Selection.Format.Line.DashStyle = msoLineSysDash
Selection.Format.Line.DashStyle = msoLineDash
Selection.Format.Line.Visible = msoFalse
ActiveChart.FullSeriesCollection(1).ApplyDataLabels()
ActiveChart.FullSeriesCollection(1).HasDataLabels = True
ActiveChart.FullSeriesCollection(1).DataLabels().Select()
Selection.ShowValue = True
Selection.ShowCategoryName = False
Selection.ShowSeriesName = False
Selection.NumberFormat = "0.0"
Selection.Position = xlLabelPositionInsideEnd
Selection.Format.TextFrame2.TextRange.Font.Size = 12
Selection.Format.TextFrame2.TextRange.Font.Bold = msoTrue
Selection.Format.TextFrame2.TextRange.Font.Fill.Visible = msoTrue
Selection.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 0, 0)
ActiveChart.ChartGroups(1).GapWidth = 100
ActiveChart.ChartGroups(1).Overlap = 10
ActiveChart.Axes(xlValue).Select()
Selection.TickLabels.NumberFormat = "#,##0"
Selection.TickLabels.Font.Size = 8
ActiveChart.Axes(xlValue).MinimumScaleIsAuto = True
ActiveChart.Axes(xlValue).MajorUnitIsAuto = True
ActiveChart.Axes(xlValue).MajorGridlines.Select()
Selection.Delete()
ActiveChart.Axes(xlCategory).Select()
ActiveChart.Axes(xlCategory).TickLabelPosition = xlLow
ActiveChart.Axes(xlCategory).ReversePlotOrder = True
ActiveChart.Axes(xlCategory).CategoryType = xlCategoryScale
ActiveChart.Axes(xlCategory).TickLabelSpacing = 1
ActiveChart.Legend.Select()
ActiveChart.Legend.Position = xlLegendPositionBottom
Selection.Position = xlBottom
Selection.Delete()
ActiveChart.HasLegend = True
ActiveChart.Legend.LegendEntries(1).Select()
ActiveChart.SetElement(msoElementLegendRight)
ActiveChart.SetElement(msoElementChartTitleAboveChart)
ActiveChart.ChartTitle.Select()
ActiveChart.ChartTitle.Text = "T"
Selection.Format.TextFrame2.TextRange.Characters.Text = "T2"
Selection.Format.TextFrame2.TextRange.Font.Size = 20
Selection.Format.TextFrame2.TextRange.Characters(1, 1).Font.Bold = msoTrue
Selection.Format.TextFrame2.TextRange.Characters(1, 2).ParagraphFormat.Alignment = msoAlignCenter
Selection.Font.Size = 18
Selection.Left = 10
ActiveChart.PlotArea.Select()
Selection.Format.Fill.ForeColor.RGB = RGB(240, 240, 240)
Selection.Width = 200
Selection.Height = 100
ActiveChart.ChartArea.Select()
Selection.Format.Fill.Visible = msoFalse
Selection.Format.Line.Visible = msoFalse
ActiveChart.FullSeriesCollection(2).ChartType = xlLine
ActiveChart.FullSeriesCollection(2).AxisGroup = 2
ActiveChart.FullSeriesCollection(2).MarkerStyle = 8
ActiveChart.FullSeriesCollection(2).MarkerSize = 7
ActiveChart.FullSeriesCollection(2).Smooth = True
ActiveChart.FullSeriesCollection(2).Trendlines().Add(Type=xlLinear)
ActiveChart.FullSeriesCollection(2).Trendlines(1).Select()
Selection.DisplayEquation = True
Selection.DisplayRSquared = True
Selection.Type = xlMovingAvg
Selection.Period = 2
ActiveChart.FullSeriesCollection(2).Points(2).Select()
Selection.Format.Fill.ForeColor.RGB = RGB(0, 255, 0)
Selection.MarkerBackgroundColor = 255
ActiveChart.FullSeriesCollection(2).Delete()
ActiveChart.PlotBy = xlRows
ActiveChart.PlotBy = xlColumns
ActiveChart.ChartColor = 11
ActiveChart.ChartStyle = 209
ActiveChart.DisplayBlanksAs = xlNotPlotted
ActiveChart.PlotVisibleOnly = True
ActiveChart.Parent.Height = 200
ActiveChart.Parent.Name = "Mine"
ActiveSheet.ChartObjects("Mine").Placement = xlMoveAndSize
ActiveSheet.Shapes.Range(Array("Mine")).Select()
Selection.ShapeRange.Height = 220
Range("E1").Select()
ActiveSheet.Shapes.AddShape(msoShapeRoundedRectangle, 10, 150, 100, 50).Select()
Selection.ShapeRange.Fill.ForeColor.ObjectThemeColor = msoThemeColorAccent6
Selection.ShapeRange.Fill.ForeColor.Brightness = 0.4
Selection.ShapeRange.Fill.Transparency = 0.5
Selection.ShapeRange.Line.ForeColor.ObjectThemeColor = msoThemeColorText1
Selection.ShapeRange.Line.Weight = 1.5
Selection.ShapeRange.Line.DashStyle = msoLineSysDot
Selection.ShapeRange(1).TextFrame2.TextRange.Characters.Text = "hi"
Selection.ShapeRange(1).TextFrame2.TextRange.Characters(1, 2).Font.Size = 14
Selection.ShapeRange.TextFrame2.VerticalAnchor = msoAnchorMiddle
Selection.ShapeRange.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
Selection.ShapeRange.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(1, 2, 3)
Selection.ShapeRange.TextFrame2.WordWrap = msoTrue
Selection.ShapeRange.TextFrame2.AutoSize = msoAutoSizeNone
Selection.ShapeRange.ScaleWidth(1.5, msoFalse, msoScaleFromTopLeft)
Selection.ShapeRange.IncrementLeft(10)
Selection.ShapeRange.IncrementTop(-5)
Selection.ShapeRange.Rotation = 0
Selection.ShapeRange.ZOrder(msoBringToFront)
Selection.ShapeRange.Name = "box"
Selection.ShapeRange.AlternativeText = "alt"
Selection.ShapeRange.LockAspectRatio = msoTrue
Selection.Placement = xlMove
Selection.PrintObject = msoTrue
Selection.Locked = True
ActiveSheet.Shapes("box").Select()
ActiveSheet.Shapes.AddLine(10, 10, 100, 100).Select()
Selection.ShapeRange.Line.EndArrowheadStyle = msoArrowheadTriangle
ActiveSheet.Shapes.AddConnector(msoConnectorStraight, 10, 10, 50, 50).Select()
ActiveSheet.Shapes.AddTextbox(msoTextOrientationHorizontal, 300, 10, 100, 30).Select()
Selection.ShapeRange(1).TextFrame2.TextRange.Characters.Text = "tb"
ActiveSheet.Shapes.Range(Array("box", "Mine")).Select()
Selection.ShapeRange.Align(msoAlignLefts, msoFalse)
Selection.ShapeRange.Group().Select()
Selection.ShapeRange.Ungroup().Select()
Selection.Delete()
Range("A1").Select()
"""


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class RecordedMacrosTest(unittest.TestCase):
    def setUp(self):
        self.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=self.proc.pid)
        self.folder = tempfile.mkdtemp()

    def tearDown(self):
        self.proc.kill()
        self.proc.wait(10)
        shutil.rmtree(self.folder, ignore_errors=True)

    def run_lines(self, text):
        names = {"T": self.folder, "os": os}
        exec("from yc.excel import *\nfrom yc.constants import *", names)
        bad = []
        for line in text.strip().splitlines():
            try:
                exec(line, names)
            except Exception as e:  # noqa: BLE001
                bad.append(f"{line}\n    {type(e).__name__}: {e}")
        self.assertEqual(bad, [], "\n" + "\n".join(bad))

    def test_recorded_macros_run(self):
        self.run_lines(RECORDED)

    def test_recorded_charts_and_shapes_run(self):
        self.run_lines(CHARTS_AND_SHAPES)

    def test_theme_colors_are_excels(self):
        from yc.excel import Range

        # xlThemeColorDark1 (1) is the background, white, and xlThemeColorLight1 (2) the text, black (Excel 16, measured)
        got = []
        for i in (1, 2, 5):
            Range("A1").Interior.ThemeColor = Range("A1").Font.ThemeColor = Range("A1").Borders(9).ThemeColor = i
            got.append((Range("A1").Interior.Color, Range("A1").Font.Color, Range("A1").Borders(9).Color, Range("A1").Interior.ThemeColor))
        self.assertEqual(got[:2], [(16777215, 16777215, 16777215, 1), (0, 0, 0, 2)])
        Range("A1").Interior.TintAndShade = 0.4
        Range("A1").Interior.ThemeColor = 5  # without the tint of the color before it
        self.assertEqual((Range("A1").Interior.TintAndShade, Range("A1").Interior.Color), (0, got[2][0]))

    def test_formulas_are_entered_as_excel_enters_them(self):
        # Excel 16, measured 2026-12-02: Range.Formula closes one function's parenthesis, takes R1C1, and refuses the rest
        from yc.excel import Range
        from yc.errors import YcError

        for text, want in (("=SUM(A1:A3", "=SUM(A1:A3)"), ('=IF(A1=1,"x","y"', '=IF(A1=1,"x","y")'), ("=R1C1", "=$A$1"), ("=RC", "=H2"),
                           ("=(1+2", None), ("=SUM((A1:A3", None), ("=1+", None), ("=$A$1$", None), ("=IF(1)", None)):
            Range("H2").ClearContents()
            try:
                Range("H2").Formula = text
                got = Range("H2").Formula
            except YcError:
                got = None
            self.assertEqual(got, want, text)

    def test_a_sort_by_a_key_outside_the_data_raises(self):
        # Excel 16, measured 2026-12-02
        from yc.excel import Range
        from yc.errors import YcError

        Range("A1:C5").Value = [[(7 * i + 3 * j) % 5 + j for j in range(3)] for i in range(5)]
        for rng, key in (("A1:C5", "D1"), ("A1", "D1"), ("D2", "D2"), ("E9", "E9"), ("A2:B4", "C1"), ("A:C", "D1")):
            with self.assertRaises(YcError, msg=f"{rng} by {key}"):
                Range(rng).Sort(Range(key), 1)
        for rng, key in (("A1:C5", "A9"), ("A1", "B2"), ("D2", "A1"), ("E9:F10", "E9"), ("A:C", "B3")):
            Range(rng).Sort(Range(key), 1)

    def test_the_list_around_a_blank_cell_beside_it(self):
        # Excel 16, measured 2026-12-02: every command that looks for the list around one cell takes B3:D8 from the blank
        # cells around it, without the blank row and column the cell adds (Remove Duplicates emptied the list from A3)
        from yc import ui
        from yc.errors import YcError
        from yc.excel import ActiveSheet, Range, Sheets, xlYes

        rows = [["h1", "h2", "h3"], ["b", 3, "x"], ["a", 1, "x"], ["b", 2, "y"], ["a", 1, "x"], ["d", 4, "x"]]

        def sheet(cell):
            Sheets.Add()
            Range("B3:D8").Value = rows
            Range(cell).Select()

        def column(c):
            return "".join(str(v[0] or ".") for v in Range(f"{c}3:{c}8").Value)

        for cell in ("A3", "A5", "B2", "C2", "E5", "B9", "A2", "E9", "E2", "A9", "C5"):
            sheet(cell)
            Range(cell).RemoveDuplicates(Columns=1, Header=xlYes)
            self.assertEqual(column("B"), "h1bad..", cell)
            sheet(cell)
            Range(cell).AutoFilter()
            self.assertEqual(ActiveSheet.AutoFilter.Range.Address, "$B$3:$D$8", cell)
            sheet(cell)
            self.assertEqual(ActiveSheet.ListObjects.Add().Range.Address, "$B$3:$D$8", cell)
            sheet(cell)
            Range(cell).Subtotal(1, -4157, [2])
            self.assertEqual(ActiveSheet.UsedRange.Address, "$B$3:$D$14", cell)
            sheet(cell)
            Range(cell).Sort(Range("B3"), 1, Header=xlYes)
            self.assertEqual(column("B"), "h1aabbd", cell)
            sheet(cell)
            ch = ActiveSheet.Shapes.AddChart2(201, 51).Chart
            self.assertEqual(ch.SeriesCollection(1).Formula.replace(ActiveSheet.Name + "!", ""), "=SERIES($B$8:$C$8,$D$3:$D$7,$D$8,1)", cell)
            for command in ("SortAscending", "SortDescending"):  # the key is the active cell's column, else the list's first one
                sheet(cell)
                ui.command(command)
                down = {"b": [3, 2], "a": [1, 1], "d": [4]}
                keys = "aabbd" if command == "SortAscending" else "dbbaa"
                if cell in ("C2", "C5"):
                    self.assertEqual([v[0] for v in Range("C4:C8").Value], [1, 1, 2, 3, 4] if command == "SortAscending" else [4, 3, 2, 1, 1], cell)
                else:
                    self.assertEqual([v[0] for v in Range("B4:C8").Value], list(keys), cell)
                self.assertEqual([v for v in Range("B3:D3").Value[0]], ["h1", "h2", "h3"], cell)
                self.assertTrue(all(c in down[b] for b, c, _ in Range("B4:D8").Value))
            sheet(cell)
            ui.command("ToggleFilter")
            self.assertEqual(ActiveSheet.AutoFilter.Range.Address, "$B$3:$D$8", cell)
        for cell in ("F9", "A1"):  # nothing around it
            sheet(cell)
            for act in (lambda: Range(cell).AutoFilter(), lambda: Range(cell).RemoveDuplicates(1), lambda: Range(cell).TextToColumns(Range("H1")),
                        lambda: Range(cell).CreateNames(Top=True)):
                with self.assertRaises(YcError, msg=cell):
                    act()
            self.assertEqual(column("B"), "h1babad")
        # one cell given as a table's source is that cell's table
        sheet("C5")
        self.assertEqual(ActiveSheet.ListObjects.Add(1, Range("C5")).Range.Address, "$C$5:$C$6")

    def test_a_table_over_merged_cells_unmerges_them(self):
        # Excel 16, measured 2026-12-02: the table grows over merged cells it cuts; they were refused
        from yc.excel import ActiveSheet, Range, Sheets

        rows = [["h1", "h2", "h3"], ["b", 3, "x"], ["a", 1, "x"], ["b", 2, "y"], ["a", 1, "x"], ["d", 4, "x"]]
        for merged, source, table in (("B2:C3", None, "$A$1:$C$6"), ("B2:C3", "A1:C6", "$A$1:$C$6"), ("A1:B1", "A1:C6", "$A$1:$C$7"),
                                      ("C2:D2", "A1:C6", "$A$1:$D$6"), ("A6:C8", "A1:C6", "$A$1:$C$8"), ("B:C", "A1:C6", "$A:$C")):
            Sheets.Add()
            Range("A1:C6").Value = rows
            Range(merged).Merge()
            t = ActiveSheet.ListObjects.Add() if source is None else ActiveSheet.ListObjects.Add(1, Range(source))
            self.assertEqual((t.Range.Address, Range(merged).MergeCells), (table, False), merged)
        # xlGuess looks at the part that is used: whole columns, and blank rows and columns around the list
        for source, table in (("B:D", "$B$3:$D$8"), ("A1:F12", "$B$3:$D$8"), ("B3:E10", "$B$3:$D$8"), ("B4:E10", "$B$4:$D$9"), ("3:8", "$B$3:$D$8")):
            Sheets.Add()
            Range("B3:D8").Value = rows
            self.assertEqual(ActiveSheet.ListObjects.Add(1, Range(source)).Range.Address, table, source)
        Sheets.Add()
        Range("B3:D8").Value = [[1, 2, 3]] * 6
        self.assertEqual(ActiveSheet.ListObjects.Add(1, Range("B:D")).Range.Address, "$B:$D")
        # measured 2026-12-03, a new sheet a case: without a header found, the part that is used only when the list goes
        # on outside the range, else the range with a header row added; a value elsewhere widens what is used
        for top, source, far, table in ((3, "B4:E10", None, "$B$4:$D$9"), (4, "B4:E10", None, "$B$4:$E$11"), (4, "B4:E8", None, "$B$4:$E$9"),
                                        (4, "B4:E10", "D2", "$B$4:$E$11"), (4, "B4:E10", "H20", "$B$4:$E$11"), (3, "B3:E10", "H20", "$B$3:$E$10")):
            Sheets.Add()
            Range(f"B{top}:D{top + 5 - (top == 4)}").Value = rows if top == 3 else rows[1:]
            if far:
                Range(far).Value = 9
            self.assertEqual(ActiveSheet.ListObjects.Add(1, Range(source)).Range.Address, table, (top, source, far))
        for column, table in ((["Name", "$5", 7], "$A$1:$A$3"), (["h1", "a", "b"], "$A$1:$A$5")):
            Sheets.Add()
            Range("A1:A3").Value = [[v] for v in column]
            self.assertEqual(ActiveSheet.ListObjects.Add(1, Range("A1:A4")).Range.Address, table, column)

    def test_filters_of_a_table_and_of_a_list_beside_it(self):
        # Excel 16, measured 2026-12-02: Range.AutoFilter on the list gives the sheet's filter and leaves the table its own;
        # AutoFilter, FilterMode and ShowAllData of the sheet are the table's with the active cell in it
        from yc.errors import YcError
        from yc.excel import ActiveSheet, Range, Rows, Sheets

        rows = [["h1", "h2", "h3"], ["b", 3, "x"], ["a", 1, "x"], ["b", 2, "y"], ["a", 1, "x"], ["d", 4, "x"]]

        def sheet():
            Sheets.Add()
            Range("A1:C6").Value = rows
            Range("F1:H6").Value = rows
            return ActiveSheet.ListObjects.Add(1, Range("A1:C6"), None, 1)

        def hidden():
            return "".join("x" if Rows(i).Hidden else "." for i in range(1, 8))

        t = sheet()
        for cell, has in (("A1", "$A$1:$C$6"), ("B3", "$A$1:$C$6"), ("J9", None)):
            Range(cell).Select()
            f = ActiveSheet.AutoFilter
            self.assertEqual((f and f.Range.Address, ActiveSheet.AutoFilterMode), (has, False), cell)
        Range("G3").AutoFilter(1, "a")
        self.assertEqual((hidden(), ActiveSheet.AutoFilterMode, t.ShowAutoFilter), (".x.x.x.", True, True))
        Range("A3").Select()
        with self.assertRaises(YcError):  # the table's filter hides nothing
            ActiveSheet.ShowAllData()
        Range("G3").Select()
        self.assertTrue(ActiveSheet.FilterMode)
        ActiveSheet.ShowAllData()
        self.assertEqual(hidden(), ".......")
        Range("G3").AutoFilter()
        self.assertEqual((ActiveSheet.AutoFilterMode, t.ShowAutoFilter), (False, True))
        Range("A2").AutoFilter(1, "a")
        self.assertEqual((hidden(), ActiveSheet.AutoFilterMode), (".x.x.x.", False))
        Range("A2").Select()
        self.assertTrue(ActiveSheet.FilterMode)
        ActiveSheet.ShowAllData()
        Range("A1:C6").AutoFilter()
        self.assertFalse(t.ShowAutoFilter)
        Range("A2").AutoFilter()
        self.assertTrue(t.ShowAutoFilter)
        with self.assertRaises(YcError):
            Range("J20").AutoFilter()

    def test_borders_of_several_areas(self):
        from yc.excel import Range, xlContinuous, xlEdgeBottom, xlNone

        Range("B2:C2").Borders(xlEdgeBottom).LineStyle = xlContinuous
        for a in ("A1,C6", "A1:B2,D4:E5", "B2:C2,B4:C4", "A7:B8,D7"):
            Range(a).Borders(xlEdgeBottom).LineStyle = xlContinuous
            self.assertEqual(Range(a).Borders(xlEdgeBottom).LineStyle, xlContinuous, a)
        self.assertIsNone(Range("A7:B8,H9").Borders(xlEdgeBottom).LineStyle)
        self.assertEqual(Range("A20:B21,H19").Borders(xlEdgeBottom).LineStyle, xlNone)

    def test_macros_people_write_run(self):
        self.run_lines(WRITTEN)

    def test_what_the_recorder_writes_does_what_it_says(self):
        from yc.excel import ActiveCell, ActiveChart, ActiveSheet, Application, Range, Selection, xlContinuous, xlEdgeLeft, xlLine, xlNone

        Range("A1:B5").Value = [["m", "v"], ["a", 1], ["b", 2], ["c", 3], ["d", 4]]
        Range("B2:C3").Select()
        Selection.Borders(xlEdgeLeft).LineStyle = xlContinuous
        Selection.Borders(xlEdgeLeft).ColorIndex = 0  # automatic, as recorded; it was the palette's last gray
        self.assertEqual((Selection.Borders(xlEdgeLeft).Color, Selection.Borders(xlEdgeLeft).ColorIndex), (0, -4105))
        self.assertEqual((Selection.Borders.LineStyle, Selection.Borders.ColorIndex), (None, xlNone))
        Selection.Borders.ColorIndex = 3
        self.assertEqual((Selection.Borders.LineStyle, Selection.Borders.Color, Selection.Borders.ColorIndex), (xlContinuous, 255, 3))
        Selection.Interior.ColorIndex = 0
        self.assertEqual(Selection.Interior.ColorIndex, xlNone)
        Range("B2").FormulaArray = "=R1C1"
        self.assertEqual(Range("B2").Formula, "=$A$1")
        Range("D4").AddComment()
        self.assertIsNotNone(Range("D4").Comment)
        Range("A1:B5").Select()
        self.assertFalse(ActiveChart)
        ActiveSheet.Shapes.AddChart2(227, xlLine).Select()
        self.assertTrue(ActiveChart)
        ActiveChart.HasTitle = True
        ActiveChart.ChartTitle.Select()
        Selection.Format.TextFrame2.TextRange.Characters.Text = "Volume"
        self.assertEqual(ActiveChart.ChartTitle.Text, "Volume")
        ActiveChart.FullSeriesCollection(1).Select()
        self.assertEqual(Selection.Name, "v m")
        left = ActiveSheet.Shapes(1).Left
        ActiveSheet.Shapes(1).IncrementLeft(12)
        self.assertAlmostEqual(ActiveSheet.Shapes(1).Left, left + 12, delta=1)
        Range("A1").Select()
        self.assertFalse(ActiveChart)
        ActiveSheet.Shapes.AddShape(1, 10, 10, 60, 30).Select()
        Selection.ShapeRange.Fill.ForeColor.RGB = 255
        self.assertEqual(ActiveSheet.Shapes(2).Fill.ForeColor.RGB, 255)
        self.assertEqual(Application.ActiveWindow.RangeSelection.Address, "$A$1")
        Selection.Delete()
        self.assertEqual((ActiveSheet.Shapes.Count, Selection.Address, ActiveCell.Address), (1, "$A$1", "$A$1"))

    def test_objects_refuse_members_they_do_not_have(self):
        from yc.excel import ActiveSheet, Range, xlLine

        Range("A1:A3").Value = [[1], [2], [3]]
        chart = ActiveSheet.Shapes.AddChart2(227, xlLine).Chart
        for obj in (Range("A1").Borders, Range("A1").Borders(7), chart, chart.Axes(2), chart.ChartTitle, ActiveSheet.Sort, ActiveSheet.Tab,
                    ActiveSheet.Shapes(1), ActiveSheet.PageSetup, Range("A1").Font):
            with self.assertRaises(AttributeError, msg=repr(obj)):
                obj.NoSuchMember = 1


if __name__ == "__main__":
    unittest.main()
