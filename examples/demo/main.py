# SPDX-License-Identifier: Apache-2.0
"""YCGrid demo project: quote table, button, combo box, charts, custom panel, conditional formatting, data validation, filter, live updates.

This file = Excel's ThisWorkbook. When YCGrid opens demo.ycg in this folder it loads
main.py -> sheets\\*.py -> modules\\*.py, then calls Workbook_Open().
Save after editing and YCGrid reloads automatically (no restart needed).
"""
import random

from yc.excel import *

UI_VERSION = 3  # bump the version to rebuild the whole UI (see build_ui)
PRODUCTS = [("2330", "TSMC", 1050.0), ("2317", "Hon Hai", 205.0), ("2454", "MediaTek", 1380.0), ("2308", "Delta", 395.0),
            ("2412", "Chunghwa Tel", 128.5), ("2881", "Fubon FHC", 92.3), ("2882", "Cathay FHC", 66.8), ("3711", "ASE", 168.0),
            ("2603", "Evergreen", 210.5), ("1301", "Formosa Plastics", 48.2)]

running = True
pending = False  # a tick is scheduled (Application.OnTime): pausing and resuming within a second must not add one


def Workbook_Open():
    if ThisWorkbook.Store.get("ui.version") != UI_VERSION:
        build_ui()
        ThisWorkbook.Store["ui.version"] = UI_VERSION
    Application.StatusBar = "Demo project loaded: press \"Randomize\" or use the panel on the right"
    schedule_tick()


def build_ui():
    ws = Worksheets(1)
    ws.Name = "Quotes"
    ws.Range("A1:J30").FormatConditions.Delete()
    ws.Range("A1:J30").Validation.Delete()
    ws.Range("A1:J30").Clear()
    ws.Range("A1:G1").Value = [["Symbol", "Name", "Price", "Change", "Qty", "Amount", "Side"]]
    for i, (code, name, price) in enumerate(PRODUCTS, start=2):
        ws.Range(f"A{i}:E{i}").Value = [["'" + code, name, price, 0, random.randint(1, 50) * 10]]
        ws.Range(f"F{i}").Formula = f"=C{i}*E{i}"
    ws.Range("A1:G1").Font.Bold = True
    ws.Range("A1:G1").Interior.Color = RGB(221, 235, 247)
    ws.Range("A1:G11").Borders.LineStyle = xlContinuous
    ws.Range("C2:C11").NumberFormat = "#,##0.00"
    ws.Range("D2:D11").NumberFormat = "0.00%;[Red]-0.00%"
    ws.Range("E2:F11").NumberFormat = "#,##0"
    ws.Range("A13").Value = "Total"
    ws.Range("F13").Formula = "=SUM(F2:F11)"
    ws.Range("F13").NumberFormat = "#,##0"
    ws.Range("A13:F13").Font.Bold = True
    ws.Range("A1").AddComment("Quotes update every second (tick in main.py)")

    # conditional formatting: color scale for the change, data bars for the quantity
    ws.Range("D2:D11").FormatConditions.AddColorScale(3)
    ws.Range("E2:E11").FormatConditions.AddDatabar()
    # data validation: Side can only be Buy / Sell / Hold
    v = ws.Range("G2:G11").Validation
    v.Add(xlValidateList, Formula1="Buy,Sell,Hold")
    v.InputTitle = "Side"
    v.InputMessage = "Pick Buy, Sell or Hold from the list"
    # AutoFilter
    ws.Range("A1:G11").AutoFilter()
    # column widths: AutoFit after AutoFilter so the filter buttons are counted,
    # then leave room for prices, changes and the total that grow while live
    ws.Columns("A:G").AutoFit()
    ws.Columns("C:D").ColumnWidth = 11
    ws.Columns("F:F").ColumnWidth = 12

    # controls (their events are in sheets\Sheet1.py)
    for o in list(ws.OLEObjects):
        o.Delete()
    btn = ws.OLEObjects.Add("Forms.CommandButton.1", Left=10, Top=230, Width=100, Height=26)
    btn.Caption = "Randomize"
    cb = ws.OLEObjects.Add("Forms.ComboBox.1", Left=120, Top=232, Width=110, Height=22)
    cb.List = ["All", "Up", "Down"]
    cb.LinkedCell = "I2"
    cb.Style = fmStyleDropDownList
    ws.Range("I1").Value = "Show"
    ws.Range("I2").Value = "All"

    # charts: column chart of the amounts, line chart of the live price
    for c in list(ws.ChartObjects):
        c.Delete()
    bar = ws.ChartObjects.Add(530, 0, 360, 200, Name="Amount")
    bs = bar.Chart.SeriesCollection.NewSeries()
    bs.Values = "Quotes!$F$2:$F$11"
    bs.XValues = "Quotes!$B$2:$B$11"
    bs.Name = "Amount"
    bar.Chart.ChartType = xlColumnClustered
    bar.Chart.HasTitle = True
    bar.Chart.ChartTitle.Text = "Amount by Stock"
    live = ws.ChartObjects.Add(530, 210, 360, 200, Name="Live")
    s = live.Chart.SeriesCollection.NewSeries()
    s.Name = "TSMC"
    s.SetData(y=[PRODUCTS[0][2]], Capacity=300)
    live.Chart.ChartType = xlLine
    live.Chart.HasTitle = True
    live.Chart.ChartTitle.Text = "TSMC Live Price"

    # custom panel
    if "Console" in Application.Panels:
        Application.Panels("Console").Delete()
    p = Application.Panels.Add("Console", Caption="Demo Console", Dock=ycDockRight, Width=240)
    p.Controls.Add(ycLabel, "Info", Caption="Showing: ", LinkedCell="I2")
    p.Controls.Add(ycButton, "Pause", Caption="Pause / Resume Live Updates", OnAction=toggle_running)
    p.Controls.Add(ycSlider, "Volatility", Caption="Volatility (%)", Min=0, Max=5, Value=1)
    p.Controls.Add(ycSeparator, "Line", Caption="Tips")
    p.Controls.Add(ycLabel, "Tips", Caption="Alt+F11 opens the code in VS Code; saving main.py reloads it automatically.")


def toggle_running(ctrl=None):
    global running
    running = not running
    Application.StatusBar = "Live updates: " + ("running" if running else "paused")
    if running and not pending:  # a tick still waiting from before the pause goes on: never a second chain
        schedule_tick()


def volatility():
    try:
        return float(Application.Panels("Console").Volatility.Value) / 100.0
    except Exception:  # noqa: BLE001
        return 0.01


def randomize(scale=None):
    """Every price drifts randomly; the change is computed from the opening price."""
    ws = Worksheets("Quotes")
    scale = volatility() if scale is None else scale
    opens = {code: price for code, _name, price in PRODUCTS}
    rows = []
    # by symbol, wherever it is: the user may have sorted the rows or put one in (a blank row in the list stopped the
    # tick for good, finder f21-4)
    cells = ws.Range("A2:C40").Value
    at = [i for i, (code, _name, now) in enumerate(cells) if str(code) in opens and isinstance(now, (int, float))]
    if not at:
        return rows
    block = ws.Range(f"C{at[0] + 2}:D{at[-1] + 2}")
    out = [list(r) for r in block.Formula]  # (one write a tick; the rows between keep what they hold)
    for i in at:
        code, _name, now = cells[i]
        price = float(now) * (1 + random.uniform(-scale, scale))
        out[i - at[0]] = [round(price, 2), round(price / opens[str(code)] - 1, 4)]
        rows.append([str(code)] + out[i - at[0]])
    block.Formula = out
    return rows


def tick():
    global pending
    pending = False
    if not running:
        return
    try:
        rows = randomize()
        ws = Worksheets("Quotes")
        tsmc = [r[1] for r in rows if r[0] == PRODUCTS[0][0]]  # TSMC's row, wherever a sort put it
        if tsmc:
            ws.ChartObjects("Live").Chart.SeriesCollection(1).AppendData(y=tsmc[0])
    finally:
        schedule_tick()  # (an error in one tick doesn't end the quotes)


def schedule_tick():
    global pending
    pending = True
    Application.OnTime(Now() + TimeValue("00:00:01"), "tick")


def Workbook_BeforeClose(Cancel):
    global running
    running = False
