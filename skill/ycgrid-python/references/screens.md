# Trading screens and research from the pieces

YCGrid builds in the pieces only it has: live tables fed through shared memory, fast plots with events and handles,
click actions, alerts, the safety layer, record and replay. Screens (option chains, ladders, blotters, reports) and
research maths are made of those pieces plus numpy / pandas or any package (statsmodels, scipy, pandas-ta,
vectorbt...): there are no ready-made screens to configure.

**Trading itself is the developer's code, never YCGrid's**: market data feeds, bars, a simulator or backtester, order
management, risk limits, positions and P&L. Every market differs (lot steps of 0.001 BTC or whole futures lots, tick
tables, open / close positions, hedging accounts, order types, fees), so YCGrid ships no simulator, order manager,
risk manager or feed handler: it shows and operates the screen that code drives. The examples carry small versions of
their own in `examples/lib` (`ex_sim`, `ex_bars`, `ex_orders`) only so they have something to show. The examples
(project folders in YCGrid's `examples` folder) show each screen in full; read the one closest to what the user wants
before writing it.

## The pieces

| Piece | Where | Use |
|---|---|---|
| Bound table | `yc.data.bind(ws, df, key=..., formats=..., flash=..., stale_after=...)`, `.update` / `.sync` / `.replace` | any live grid: quotes, chains, ladders, blotters, positions ([data-binding.md](data-binding.md)) |
| Column renderers | `bind(render={"Size": "bar", "Chg": "bar2", "Px": {"type": "trend"}})` | size bars, two-sided bars, heat, progress, trend lines drawn every frame |
| Conditional formats | `Range.FormatConditions.Add(xlExpression, Formula1=...)`, `AddColorScale`, `AddDatabar` | the last price's row, ITM shading, profit red / loss green, limits beyond 100% |
| Formulas over tables | `=GROUPBY(Pos[[#All],[Expiry]], CHOOSECOLS(Pos[#All], ...), SUM, 3)` | totals by group, recalculated as the table changes |
| Click actions, hotkeys | `yc.interact.on_click(range, fn)`, `on_key("^b", fn)`, `Application.OnKey` | click-to-trade, cancel by clicking your order |
| Alerts | `yc.alerts.add(name, ref, ">", value, ...)` | thresholds that highlight, beep, pop up and call Python |
| Plot blocks | `candles`, `signals` (buy / sell marks), `rects` (footprint, profiles, zones), `barh`, `errorbar`, `polygon`, `arrows`, `annotate`, `line(tag=True)` | charts of any indicator or tool ([plot.md](plot.md)) |
| Plot interaction | `drag_line` / `drag_point` handles, `fig.on("click" / "hover" / "select" / "drag" / "release")`, `sync_cursor`, `link_table` | order lines dragged on the chart, region statistics, linked crosshairs |
| Big data | `yc.data.save_columns`, `yc.data.view` (Data View), `Axes.plot_files` | tens of millions of rows or points without passing through cells |
| Live candles | `Axes.candles_live(topic, seconds, volume_topic=...)` | candles YCGrid builds from a topic's updates, also while Python is busy |
| Safety | `yc.safety.heartbeat`, operator mode, kill switch, parameter cells, change log, alarms ([safety.md](safety.md)) | live trading guards your order code asks |
| Record / replay | `yc.replay.record(everything=True)`, `mark`, `pin`, `compare` | the time machine |
| Python in cells | `=PY("x.describe()", A1:C200)` | pandas on ranges, spilled |

## Screen layout rules

Each rule comes from a trader looking at a screen that "worked". Check them on a screenshot at the user's window size
(often 1920x1080) before calling a screen done.

- **A header is aligned like its numbers.** Numeric columns (Bid, Ask, IV, Delta, P&L) are right-aligned, and so are
  their headers; text columns are left-aligned with their headers; the T layout's center column (Strike) is centered,
  header and values. A left header over right numbers makes neighbouring columns look shifted.
- **One alignment per form column.** In a ticket (labels in A, inputs in B), every input in B is aligned the same way
  (left), whether it holds a number, a symbol or a choice.
- **Decimals from the tick.** `#,##0.####` shows a whole number as `5.`: give prices a fixed number of decimals from
  the tick size (`#,##0.0` for 0.1, `#,##0.00` for 0.01), quantities from the lot step.
- **The key figure where the eye goes.** On an option chain that is the underlying's price: put it on the header rows
  right above the strike column (bold, larger), not in a corner. Don't hide the rows that hold it to make room.
- **Nothing important at the left edge of a T layout.** With `CenterColumns`, columns left of the center scroll away
  (only whole columns are shown; the outer ones that don't fit are left out); titles and status go in the center
  columns or in the panel.
- **Size the chain to fit.** Column widths from each field's widest value (a position column needs 5, Gamma 9), so
  the whole chain fits the user's screen beside the panel; uniform wide columns pushed the open interest off screen.
- **Choosers on top, around the center.** The underlying and expiry are cells with a list (`Validation`) on the frozen
  top row next to the center column (`標的 [BTCUSDT]  指數 | 80,743.20 | 到期 [261027]`): the trader switches
  without scrolling the panel, by typing or with Alt+Down.
- **Panels: what the user presses first comes first.** Order ticket and Buy / Sell at the top, settings and lists
  below; `FontSize` big enough to read at the target resolution (16-18 at 1920x1080), and a width that shows the
  longest label. Every primary action is visible without scrolling.
- **Messages show the values used**: "BUY 2 BTC-261030-70000-C @ 1,250.0 sent", with the price after rounding to the
  tick, not the text typed.
- **Say what is live**: label simulated or delayed data on screen ("PAPER", "delayed 15 min"), and a LIVE account in
  red.
- **Lock the screen** so a stray drag can't take it apart (a dragged strike column, an undocked ticket). Python
  decides what is locked; Python itself still lays it out:
  ```python
  def _lock_screen():                                   # end of RebuildUI and in Workbook_Open (see below)
      ThisWorkbook.Protect(Structure=True, Windows=True)          # no window moves, docks, resizes or closes
      ws = Worksheets("Chain")
      ws.Unprotect()
      ws.Cells.Locked = True
      ws.Range("I4,M4").Locked = False                              # the inputs the trader types into
      ws.Protect(UserInterfaceOnly=True)                            # no typing, moving or column widths; Python writes
  ```
  `UserInterfaceOnly` isn't saved (like Excel): call it in `Workbook_Open` and `Workbook_AfterReload`, and
  `Unprotect()` before rebuilding. Clicks on locked cells still select them (click-to-trade keeps working). Lock only
  one window with `Panel.Locked`, `Container.Locked`, `fig.Locked`. Turning drag and drop off everywhere is
  `Application.CellDragAndDrop = False` (the user's setting: put it back in `Workbook_BeforeClose`).
  Docked windows show their tab: give panels and figures short captions (the tab is their name on screen). The lock
  is for the workbook's windows only: a YCGrid window the user docks into the locked screen (Error Log...) still
  comes out by its tab.

## Recipes (each is an example to read)

### Option chain (calls | strike | puts) - `options_desk.py`

A bound table keyed by "Strike" with columns `C Delta, C IV, C Bid, C Ask, C Last, Strike, P Last, ...`; flash on
Bid / Ask / Last; `stale_after=3`. The underlying goes in a cell above the strikes; conditional formats on the call
and put blocks shade the in-the-money sides (`=strike < spot` / `> spot`) and mark the at-the-money row. The
examples' simulator (`ex_sim.Market.option_chain(strikes, days)`) returns columns with these names, so
`table.update(pd.DataFrame(...))` feeds it; your market data does the same with its own columns.
`ActiveWindow.CenterColumns = <the strike column>` keeps the strike in the middle when the window is narrower than the
chain: the call side scrolls outward on the left as the put side does on the right (set `SplitRow` first to keep the
header rows on top).

### Price ladder with click-to-trade - `dom_ladder.py`

A bound table keyed by "Price" (`My Bid | Bid | Price | Ask | My Ask`), recentred with `.replace({"Price": prices})`
when the last trade comes near an edge; conditional formats for the last price's row and red / green prices above /
below it; `interact.on_click` on the Bid column sends a buy at that price through your order code (the example's
`om.submit("TXF", "buy", 1, price)`), on My Bid cancels. Click
actions run in the YCGrid host only (`_util.in_host()`).

### Blotter and positions - `examples/lib/ex_util.py`

`blotter(ws, om, at, name)`: a bound table keyed by order id, fed by the order code's `on_order` callback, rows colored
by status with conditional formats. `positions(ws, at, name)`: a bound table keyed by contract (Contract, Qty, Avg, Last, PnL) that
it only creates: the caller keeps it up to date with `.update(...)` (from `om.position` / `om.avg_cost`, e.g. in an
`on_fill` callback).

### Backtest and its report - `backtest_report.py`, `strategy_lab.py`, `pairs_trading.py`

The backtest is pandas: a target position per bar, held from the next open, P&L from the opens, costs on changes
(`positions_backtest`). `report(ws, equity, trades, prices)` writes the statistics, monthly returns with a color scale
and the trade list (a bound table), and opens candles with `signals`, equity and drawdown, linked with
`fig.link_table(name, "Time")`. The sweep is a loop with a heatmap; walk-forward is a loop over windows.

### From research to live - `live_strategy.py`

On each completed bar (the example's `ex_bars` returns it), the backtest's own rule decides the target; the difference
goes to the order code. The decisions are a bound table; the chart shows the candles, the averages and `signals` per order.

### Execution algorithms - `execution_algos.py`

A TWAP and an iceberg are classes of ten lines with a `step()` called from the loop; children go through the
example's order code; progress, average price and slippage are a bound table; fills are `signals` on the chart.

### Order flow and quote boards - `order_flow.py`, `quote_board.py`, `depth_heatmap.py`

`rects` with labels draw footprint cells (sell x buy per price per bar), `barh` the volume profile, a `drag_line`
handle the limit order; column renderers draw size bars and trends in a quote table; `heatmap` with `extent` shows
resting liquidity over time.

## Research maths

The examples carry the maths they need in `examples/_math.py` (Black-Scholes price / Greeks / implied volatility,
an SVI fit, SMA / EMA / RSI, performance statistics, drawdown, monthly returns): copy them or use a package. Other
examples compute in place: rank IC and quintile portfolios (`factor_research.py`), Monte Carlo VaR / ES with
Cornish-Fisher (`monte_carlo_var.py`), a long-only frontier and Excel's Solver for maximum Sharpe
(`portfolio_optimizer.py`), a hedge ratio by the Analysis ToolPak and a half-life (`pairs_trading.py`), a scenario
grid by full revaluation (`risk_dashboard.py`, `options_desk.py`), an implied volatility surface (`vol_surface.py`).

## Orders, risk and market data: your code, YCGrid's guards

YCGrid has no order manager: the code that sends orders is yours (your broker's SDK, your risk rules, your positions),
and the screen follows it the way the examples follow theirs (`examples/lib/ex_orders.py`: read it, don't import it
into a real screen). What it takes from YCGrid are the guards only YCGrid can give:

```python
from yc import replay, safety

def send(order):                                        # your order code, before anything leaves
    if replay.is_replaying():                           # a replay owns the screen: recorded prices, never real orders
        raise RuntimeError("a replay is running")
    if not safety.operator_mode():                      # Trading > Operator Mode: the person unlocked live actions
        raise RuntimeError("operator mode is off")
    ...                                                 # your risk checks, then your broker's call
    safety.log("order", order_id, after=f"buy 2 TXF @ 23010")   # Trading > Change Log
    replay.mark(f"{order_id} buy 2 TXF @ 23010", "order")       # a marker in the recording, at this moment

safety.on_kill("orders.flatten_all")                    # the KILL SWITCH button (Ctrl+Alt+K) runs your macro
safety.alarm("reconcile", "broker shows 3 TXF, we have 2")      # a red alarm until safety.clear_alarm("reconcile")
```

- A click action runs on every click: an order button a double-click must not send twice refuses the same order
  within a short window, in your code (the example's `RiskLimits.duplicate_window`).
- Threads: your broker's callbacks run on its SDK's threads, `Topics.Subscribe` callbacks on the subscription's worker
  thread, macros, click actions and panel buttons on the host's event loop. A desk touched from all three needs one
  lock, taken in one order; never wait inside a callback for another order event.
- Market data: a feed is your code too. Heavy data goes in its own process (`[[python.feeds]]` in `ycgrid.toml`, which
  YCGrid starts with the host and restarts) that reads your API and calls `Topics.Push` or a bound table's `update` /
  `sync`; it beats `safety.heartbeat(name, timeout)`, and the binding's `stale_after` turns the table red when the
  data stop ([data-binding.md](data-binding.md)). A feed process imports what the project's code imports: the
  project folder, its `lib\` and the `[python] paths` of `ycgrid.toml` come first on its `sys.path`, as in the host
  (`examples/txo_market_maker/feeds/market.py` imports `ex_sim` from `examples/lib`).

## Click actions and hotkeys (`yc.interact`, `Application.OnKey`)

```python
from yc import interact

@interact.on_click("DOM!C4:C33", buttons=("left", "right"))
def hit(ctx):                       # ctx: sheet_name, address, row, col, value, text, table, column, record, button, ctrl...
    send("buy" if ctx.button == "left" else "sell", ctx.record["Price"])

interact.on_key("^b", lambda ctx: send("buy", ctx.record["Strike"]))     # Ctrl+B on a row of a chain
Application.OnKey("{F9}", "risk.hedge_all")                              # Excel's OnKey; "" disables, None restores
ctx = interact.cell_context()                                            # the active cell's context
```

- Click actions fire on a mouse click only, never on arrow keys: a press and a release on the same cell, as a button's,
  so a drag that starts on the range (selecting cells) fires nothing. A handled right click opens no context menu.
- `on_click(target, fn=None, buttons=("left",))` returns the function (its id in `fn.click_id`);
  `interact.off_click(fn or id)` removes it, `interact.off_key(key)` gives the key its built-in action back.
- `ctx` (a dict whose items are also attributes): `sheet`, `sheet_name`, `row`, `col` (0-based), `address`, `value`,
  `text`; in a table also `table`, `column`, `table_row`, `record` (the row by column name); clicks add `button`,
  `double`, `ctrl`, `shift`, `alt`, hotkeys `key`; `ctx.range` is the cell as a Range.
- Key text: `^` Ctrl, `+` Shift, `%` Alt, then a letter, a digit or `{F5}`, `{ENTER}`, `{ESC}`, `{DEL}`, `{UP}`...
- **Click mode** for a screen clicked all day (a T-quote chain, a ladder): `yc.ui.click_mode(True)` in `Workbook_Open`
  (or Review > Click Mode; the status bar shows `CLICK MODE`, a click on it turns it off). The fill handle, dragging
  cells and resizing columns or rows with the mouse are off, so a slip of the mouse moves nothing; clicks, click
  actions, typing and Python's writes work as usual. Don't protect the sheet for this: a protected sheet refuses
  Python's writes to its locked cells too, and the live table stops. It lasts for the session.

## Alerts (`yc.alerts`)

```python
from yc import alerts
alerts.add("Delta limit", "Risk!C5", ">", 500)
alerts.add("Spread wide", "Quotes[spread]", ">", 2.0, color="#ff9800", cooldown=10)
alerts.add("IV band", "Chain!C5:C40", "outside", 0.10, 0.60, sound=False)
alerts.add("Fill", "Blotter[Status]", "changed")
alerts.add("Margin", "Risk!F2", ">", 0.8, notify=True, flash_window=True)   # also a Windows notification

@alerts.on_alert
def on_alert(a):                    # a.name, a.message, a.address, a.value, a.record...
    ...
```

Conditions: `>`, `<`, `>=`, `<=`, `=`, `<>`, `between`, `outside`, `changed`. Rules are saved with the workbook and
evaluated by YCGrid (also without Python): cells meeting the condition are highlighted; once per `cooldown` a rule
beeps (`sound`), pops up inside YCGrid (`popup`), optionally flashes the taskbar button (`flash_window`) and shows a
Windows notification (`notify`), writes the change log and calls the handlers. Trading > Alert Rules shows the same
rules in a window.

## Simulated data and bars in the examples

The examples run on `examples/lib/ex_sim.py` (`Market`: a random walk on a tick, `option_chain(strikes, days)` with a
smile and Greeks, `book(levels)`) and build bars with `examples/lib/ex_bars.py` (`BarBuilder(seconds)`: time bars).
Both are example code standing in for your market data: copy and change them, or use pandas (`resample`) and your
own data. A chart fed by topics needs no bar code: `Axes.candles_live(topic, seconds)` builds the bars in YCGrid
([plot.md](plot.md)). Never point a screen at a live account without the user's consent.

## Examples (`examples\<name>`)

Complete screens to start from, each a project folder in YCGrid's `examples` folder (next to ycgrid.exe; `examples/` in
the source tree): open `examples\<name>\<name>.ycg` and its `Workbook_Open` builds the screen with simulated
data. `examples\README.md` lists them: `market_watch` (multi-symbol quotes in the terminal look: a bound table
with its header drawn in cells, colors against a Prev column, tabs as click actions), `option_chain` (the T-style
chain), `technical_chart` (candles, volume, MACD and KD as linked plots), `trading_desk` (one contract's trading
screen on one sheet), `backtest_report`, `vol_surface`, `factor_research`, `strategy_lab`,
`live_strategy`, `pairs_trading`, `portfolio_optimizer`, `monte_carlo_var`, `risk_dashboard`, `options_desk`,
`option_payoff`, `dom_ladder`, `execution_algos`, `depth_heatmap`, `live_candles`, `history_playback`, `tick_replay`,
`quick_plot`, `million_cells`, `order_flow`, `quote_board`, `big_data`, `py_cells`, `time_machine`. Read the closest
one's `main.py` before writing a similar screen. The code several share is in `examples\lib` (`ex_util`: the trading
look, sheet layout, blotter and positions tables; `ex_math`: Black-Scholes, implied volatility, SVI, performance
statistics, indicators; `ex_backtest`: the backtest and its report; `ex_trading`: the ladder and the option chain; `ex_sim`, `ex_bars`,
`ex_orders`: the simulated market, bars and order code the screens run on),
which each example's `ycgrid.toml` adds with `[python] paths = ["../lib"]`; a project of the user's own copies what it
needs into its own `lib\` (or names a shared folder the same way).
