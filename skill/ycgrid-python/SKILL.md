---
name: ycgrid-python
description: "Write, debug and test Python code that controls YCGrid (a C++ spreadsheet that closely mimics Excel): show live market data, scraped or other data in YCGrid; buttons / combo boxes and sheet events, per-cell OnChange, macros, UDFs, charts, custom panels and layouts; and port Excel macros to YCGrid Python. The API uses Excel's names. Use when the workspace has ycgrid.toml, main.py, sheets/*.py, or the user mentions YCGrid, porting macros, sheet events (Worksheet_Change etc.), button Click, combo box Change, macros, UDFs (user-defined functions), live quotes, scraping, data feed processes, Design Mode, charts, panels, containers, saving/loading files, packing a folder for distribution. Use together with the YCGrid MCP tools to inspect and verify the running UI."
---

# YCGrid Python development

## 1. The system you are working with

- YCGrid is a spreadsheet that closely mimics Excel; the program is `ycgrid.exe` (C++).
- The user only runs ycgrid.exe (or double-clicks a `.ycg`): it starts Python automatically, loads this folder's code starting from **`main.py`**, and reloads automatically after a `.py` file is saved. Never run module files yourself with `python`.
- **Always start reading the project at `main.py`**: it is the entry point (= Excel's ThisWorkbook), and `Workbook_Open` lives there.
- The most common jobs: show live market data or scraped data in YCGrid (data feed processes, §6), trigger actions with buttons, write sheet events.
- Python is **not** inside ycgrid.exe: the `.py` files of this folder are loaded and run by a separate **Python host process**. The two talk both ways over the YCP protocol:
  - Python drives the UI through an **Excel-compatible object model**.
  - The UI sends events, control Click / Change, per-cell OnChange, UDF calculations and stream subscriptions to Python.
- **Anything you can do in the Excel UI, Python can do too** (add and delete sheets, scroll, switch sheets, borders, fill colors, fonts, alignment, merging...), with the same names as Excel.
- Classes, members, parameter names and constant values of the API are the same as Excel's: `Range("A1").Value`, `Cells(r, c)`, `xlUp`.
- You inspect and operate the running YCGrid through the **YCGrid MCP tools** (`yc_*`). After writing code, always reload and verify with the tools.
- **Building an app (a desk, a quote board, a strategy, a screen)? Follow the workflow in [references/app-development.md](references/app-development.md) §0** (find out what the source streams -> structure -> screen -> data by push -> orders and risk -> test like the user -> go live -> report; each stage ends with a check you can show), then its sections: structure, threads, charts, orders, application settings, and common mistakes. Screen layout rules (alignment, the key figure, panels) are in [references/screens.md](references/screens.md). **Then test it like its user with [references/testing.md](references/testing.md)**: a hidden YCGrid on a copy, the same keys, clicks, drags and dialogs a person uses, and a screenshot review list.
- When unsure whether an API exists, look it up with `yc_api_lookup` or read [references/object-model.md](references/object-model.md). **Don't invent members.**
- To do from Python what a ribbon button or menu item does, look the command up in [references/ui-coverage.md](references/ui-coverage.md) (every UI command and its Python members); any command can also be run by id with `yc.ui.command(id)`.

## 2. Project structure (maps to an Excel macro project)

A workbook and its Python code live in the same folder. **Load order: `main.py` -> `sheets\*.py` -> `modules\*.py` -> call `Workbook_Open`.**

| File | Excel equivalent | What goes in it |
|---|---|---|
| `main.py` | ThisWorkbook module | entry point: workbook events such as `Workbook_Open`, startup settings, per-cell OnChange registration, building panels and UI |
| `sheets\Sheet1.py` (file name = the sheet's **CodeName**) | sheet module | sheet events such as `Worksheet_Change`, control events (`CommandButton1_Click`, `ComboBox1_Change`) |
| `modules\*.py` (e.g. `modules\Module1.py`) | standard modules, class modules | macros (public functions without parameters), `@udf`, `@stream`, classes, shared functions |
| `feeds\*.py` | — | data feed processes (live quotes, scrapers...): separate Python processes that YCGrid starts with the host once registered under `[[python.feeds]]` in `ycgrid.toml` (`name`, `script`, `restart = "always"` / `"never"`, `enabled`); their print() shows in the Immediate window (§6) |
| `lib\`, files starting with an underscore | — | helper code, not loaded automatically, can be imported |
| `ycgrid.toml`, `*.ycg` | — | settings and the workbook file (`.ycg` is a single file); never edit `.ycgrid/` by hand |
| `requirements.txt` | — | dependency list. After you add an import, YCGrid detects and installs missing packages and writes them back here |
| `runtime\python\` | — | this project's own portable Python 3.12 (other Pythons on the machine are not affected); never edit files inside it |

A CodeName is not the name on the sheet tab. Use `yc_get_workbook_info` to see each sheet's CodeName and module file.

**Trust (Excel's macro security).** A project runs without a prompt when YCGrid made it (Alt+F11 / the VS Code button), when its
folder is in a Trusted Location (YCGrid's `examples` and projects folder `Documents\YCGrid` by default; add your
own in File > Options > Trust Center Settings > Trusted Locations) or after someone clicked **Enable Content** once (a
Trusted Document). Anyone else's project opens with its code disabled and the yellow Message Bar: nothing runs, Python
functions show `#NAME?` and `=PY` `#BLOCKED!` until Enable Content. Scripts, `yc.launch` and the MCP tools open workbooks
with `Application.AutomationSecurity = msoAutomationSecurityLow` (their code runs, as in Excel); `yc_python_status`
reports `code_disabled` when a person's window kept it from running (ask the user to click Enable Content; never
enable it yourself).

**Module header** (copy it as is, don't leave it out):

```python
# sheet module (e.g. sheets/Sheet1.py)
from yc.excel import *
Me = SheetModule(__name__)
Range, Cells, Rows, Columns = Me.Range, Me.Cells, Me.Rows, Me.Columns   # an unqualified Range means this sheet, like Excel
```

```python
# standard modules in main.py and modules/
from yc.excel import *
```

- Every sheet's CodeName (e.g. `Sheet1`) is a global object in all modules: `Sheet1.Range("A1")`, `Sheet1.CommandButton1`, `Sheet1.ComboBox1.Value`.
- Never `import Sheet1`: that shadows the global object.

## 3. Golden rules

1. **Use Excel's names**: the object model is PascalCase with the same names as Excel. Collections and coordinates are 1-based: `Worksheets("Market")`, `Cells(2, 3)`.
2. **Spell out default properties**: `Range("A1").Value = 5`, not `Range("A1") = 5`; read with `.Value` too.
3. **Use arrays for large amounts of data**:
   - read at once: `v = Range("A2:F5001").Value`; write at once: `Range(...).Value = rows`.
   - numeric data: `ToNumpy()`, and pass numpy arrays directly when writing.
   - cell-by-cell loops only for small amounts (up to about 1,000 cells).
4. **Events must be fast** (target under 50 ms): no `time.sleep`, no network I/O, no `Application.Wait` in handlers. Put long work on a background thread or use `Application.OnTime`.
5. **Prevent recursion**: set `Application.EnableEvents = False` before writing cells inside an event, and set it back to True in `finally`.
6. **UDFs are pure functions**: they must not modify the workbook. Use `@udf(vectorize=True)` for ones called from many cells.
7. **Live market data goes through Topics**: `Range.BindTopics` (no formula cost) or `=QUOTE("name")` cells, and the data source calls `Application.Topics.Push`; never write quotes with `Range.Value` in a loop. Heavy market data and scrapers belong in separate data feed processes (§6), not in the host.
8. **Cancelling events**: Excel's `Cancel = True` is `Cancel.Value = True` or `return True` in a `Before*` handler.
9. **Blank values**: blank cells read as `None`; use `IsEmpty()`, `CDbl()`, `CStr()` before comparing or computing.
10. **Verify after changes**: after changing `.py` files always `yc_reload_python`, then confirm there are no errors with `yc_python_status` and `yc_read_console`.
11. **Safety**: this system may be connected to real trading. Without the user's explicit consent, never run, click or trigger macros, buttons or events that may send orders, change positions or connect to production. Ask when unsure.
12. **Portable**: the whole folder gets copied to other people.
    - Never hard-code absolute paths; base file paths on `ThisWorkbook.Path` (the folder of the workbook and its code).
    - When you need a third-party package just write the `import`: after saving, YCGrid detects and installs missing packages (or use `yc_install_packages`), and the package goes into `requirements.txt`. Don't use the system `pip`, and don't create a venv.
13. **Don't touch**: `ycgrid.exe`, files in `.ycgrid/` and `runtime/`, and modules the user didn't ask you to change.
14. **The UI must be rebuildable**: panels, controls, charts and containers created by code are saved in the workbook. When you change the code that builds the UI, bump `UI_VERSION` in `main.py` so `Workbook_Open` rebuilds the UI (`ThisWorkbook.Store` records the version; `KeepValues=True` keeps values the user entered). Put the same check in `Workbook_AfterReload(Files)`: saving the file then rebuilds the running screen, no Developer > Reload needed.
15. **This skill is YCGrid's**: the copies in a project (`ycgrid-python` in `.claude/skills`, `.agents/skills` and `.github/skills`) are replaced with the version of the YCGrid that opens the project. Write project notes in `AGENTS.md` / `CLAUDE.md`, never in the skill copy.

## 4. Development loop (follow it for every change)

1. **Understand the current state**: `yc_connect` -> `yc_get_workbook_info`; then `yc_read_range`, `yc_list_controls`, `yc_list_charts`, `yc_python_status` as needed.
2. **Confirm the API**: `yc_api_lookup("Range.Find")` and so on.
3. **Edit** the `.py` files.
4. **Reload**: YCGrid reloads automatically after a `.py` file is saved; call `yc_reload_python` to wait for it and get an error summary. Fix syntax errors until it is clean (with a syntax error the old code keeps running); then confirm with `yc_python_status` that macros, UDFs, events, control Click / Change and data feed processes are all fine.
5. **Test**:

   | What to test | Tool |
   |---|---|
   | macros | `yc_run_macro` |
   | button Click, combo box Change | `yc_trigger_control` |
   | per-cell OnChange | `yc_write_range` (write the target cell) or `yc_ui_input` |
   | charts | `yc_list_charts`, `yc_screenshot` |
   | scrolling, layout, panels | `yc_scroll_view`, `yc_manage_layout`, `yc_manage_panels` |
   | Worksheet_Change, SelectionChange, double-click, shortcuts | `yc_ui_input` |
   | UDFs and formulas | `yc_evaluate_formula` |
   | market data events and related formulas | `yc_topics` (action=push, push test values) |
   | live tables, their freshness and contents | `yc_bound_tables` |
   | recorded sessions (replay into the same screen) | `yc_replay` |
   | the whole UI state in one call (dialogs, alarms, figures, selection) | `yc_ui_state` |
   | a complete screen to start from | YCGrid's `examples` folder (`examples\README.md`, the closest `main.py`) |

6. **Check the results**: values with `yc_read_range`; styles and dependencies with `yc_inspect_cells`; output and exceptions with `yc_read_console`; layout and formatting visually with `yc_screenshot`. From a script, `yc.ui.state()` returns the whole state in one call and `yc.launch(hidden=True)` starts a YCGrid without a window for tests.
   **Look at every screenshot as the user would** (`#####`, cut labels, raw floats, a chart over its table, an empty plot): the review list is in [references/testing.md](references/testing.md) §6.
   For an app, write the user's session as a script ([references/testing.md](references/testing.md)) and rerun it after every change.
7. **Report**: what you changed, how you verified it, and what is still untested.

Operations without a dedicated tool (conditional formatting, data validation, defined names...): run object model code with `yc_exec_python`. Tool parameters are in [references/mcp-tools.md](references/mcp-tools.md).

## 5. Python differences from Excel, and YCGrid's extensions

Everything not listed here is written as in Excel (`.Formula`, `.Merge()`, `.NumberFormat`, `.Borders(xlEdgeBottom)`,
`Cells(Rows.Count, "A").End(xlUp).Row`, `WorksheetFunction.VLookup(...)`).

| Task | YCGrid Python |
|---|---|
| read / write a cell | `x = Range("A1").Value` / `Range("A1").Value = 5` (`.Value` is never implied) |
| read a block | `arr = Range("A2:F100").Value` -> `arr(i, j)`, 1-based; or `Range(...).ToNumpy()` |
| write a block | `Range("A2:C4").Value = rows` (list of lists, `VArray` or numpy) |
| colors | `RGB(255, 0, 0)`, or `"#FF0000"` |
| methods without arguments | need parentheses: `.ClearContents()`, `.AutoFit()` |
| not found, no intersection | `None`: `if Intersect(Target, Range("B:B")) is not None:` |
| timers | `Application.OnTime(Now() + TimeValue("0:00:05"), "Module1.Tick")` |

**YCGrid extensions [YC]**

| Purpose | How |
|---|---|
| push market data | `ids = Application.Topics.Register(names)`, `Application.Topics.Push(ids, values)` |
| show it in cells | `Range("B2:B1001").BindTopics(ids)` (or `=QUOTE("2330.last")` formulas) |
| a live table updated by key | `t = ws.bind(df, key="strike", formats=...)`, `t.update(changed_rows)` ([data-binding.md](references/data-binding.md)) |
| data refresh interval | `Application.PublishInterval = 250` |
| market data or recalculation changed cells | `def Worksheet_LiveChange(Target):` |
| per-cell OnChange | `Range("B2:B100").OnChange = "main.OnPrice"`, or `@Me.OnChange("B2:B100")` |
| built-in workbook KV | `ThisWorkbook.Store["ui.version"] = 3`, `ThisWorkbook.Store.get("k")` |
| nanosecond timestamps | `Range("A2").ValueNs = 1729658400123456789` |
| research and live plots | `yc.plot` ([plot.md](references/plot.md)) |
| click-to-trade, hotkeys, alerts | `yc.interact.on_click`, `yc.interact.on_key`, `yc.alerts` ([screens.md](references/screens.md)) |
| parameter cells, heartbeats, kill switch | `yc.safety` ([safety.md](references/safety.md)) |
| record and replay | `yc.replay` ([data-binding.md](references/data-binding.md)) |
| custom panels | `Application.Panels.Add("Risk", Dock=ycDockRight)`, `p.Controls.Add(ycButton, "btnGo", OnAction="Module1.Go")` |
| UserForms, form controls, ribbon tabs | `class OrderForm(UserForm)`, `ws.Shapes.AddFormControl(...)`, `customUI.xml` ([object-model.md](references/object-model.md) §14, §14B, §16A2) |
| floating windows and containers | `Worksheets("Quotes").Float(100, 100, 800, 500)`, `Application.Containers.Add("Monitor")`, `Application.Layout.Save("Trading")` |
| millions of rows | `yc.data.view(df)` (Data View), `Axes.plot_files`; `Worksheets("Log").RowLimit = 10_000_000` |
| pandas in cells | `=PY("x.describe()", A1:C200)` |

## 6. Macros, events, UDFs, streams, data feed processes

**Macros**: top-level functions in standard modules without required parameters whose names don't start with an
underscore. They appear in the Macros dialog and the Assign Macro list as `module.function`.

**Events**: a function with Excel's event name in the right module; there is no other registration step. Every event,
its order, and controls: [events-and-controls.md](references/events-and-controls.md).

```python
# main.py
def Workbook_Open(): ...                          # called every time the host connects: start timers and light market data here
def Workbook_BeforeClose(Cancel): ...             # Cancel.Value = True cancels closing
def Workbook_HostShutdown(): ...                  # [YC] before the host exits or reloads: close connections
def Workbook_AfterReload(Files): ...              # [YC] after saving code reloaded it in place (Workbook_Open doesn't rerun)

# sheets/Sheet1.py
def Worksheet_Change(Target): ...                 # fired by user edits and by code writes
def Worksheet_LiveChange(Target): ...             # [YC] market data or recalculation changes, at most once per cycle
def CommandButton1_Click(): ...                   # a button on this sheet; ComboBox1_Change() for a combo box
```

**UDFs**:

```python
@udf
def MidPrice(bid: float, ask: float) -> float:   # in a cell: =MidPrice(B2, C2)
    return (bid + ask) / 2

@udf(vectorize=True)                              # many cells: every parameter is a numpy array, called once per batch
def Spread(bid, ask):
    return ask - bid

@udf
def SumPositive(r: Range) -> float:               # Range parameters are read-only snapshots
    return sum(v for v in (c.Value for c in r) if isinstance(v, float) and v > 0)   # numeric cells read as float
```

**Streams**:

```python
@stream("QUOTE")                                  # in a cell: =QUOTE("TXO202610W2C23000", "bid")
class Quote:
    def subscribe(self, topic):   feed.subscribe(topic.Args, topic.Id)
    def unsubscribe(self, topic): feed.unsubscribe(topic.Id)
# when a quote arrives: Application.Topics.Push(topic_id, price)
```

**Data feed processes** keep sending live or scraped data into YCGrid. They are separate Python processes, started with
the host and restarted when they crash, so data keeps updating while the host reloads or is paused in the debugger:

```python
# feeds/quotes.py: registered in ycgrid.toml, YCGrid starts it with the Python host
#   [[python.feeds]]
#   name = "quotes"
#   script = "feeds/quotes.py"
import yc
from yc.excel import *

yc.connect()                                              # a separate process: it connects by itself
symbols = load_symbols()                                  # your symbol list, e.g. 1,000 symbols
names = [f"{s}.{f}" for s in symbols for f in ("bid", "ask", "last")]
ids = Application.Topics.Register(names)                  # the same name always gets the same id
Worksheets("Quotes").Range("B2:D1001").BindTopics([ids[i:i + 3] for i in range(0, len(ids), 3)])   # same shape as the range
for batch_ids, batch_values in quote_batches():           # your market data source, one batch at a time
    Application.Topics.Push(batch_ids, batch_values)      # never blocks (over 1 million cell updates / s)
```

- Tables and text of low frequency (news, an API polled every minute) are written as one block:
  `ws.Range("A2:C201").Value = rows`, padded with blank rows so old data goes; wrap the fetch in `try` and `print` the
  error (it shows in the Immediate window).
- A feed can't define events, UDFs or streams and has no CodeName globals: use `Worksheets("name")`.
- After the script is saved YCGrid restarts it; check it with `yc_python_status` and `yc_topics` (action=stats).
- Small amounts of data can come from a background thread started in `Workbook_Open`; stop it in `Workbook_HostShutdown`.

## 7. Performance rules

- Write-only loops are buffered and fast, and so is reading constants. Reading a **formula cell** affected by an
  earlier write waits for the recalculation: use arrays, or switch to manual calculation around the loop
  (`Application.Calculation = xlCalculationManual`, back to automatic in `finally`; `Application.Calculate()` to read
  results meanwhile).
- Every `WorksheetFunction` call in a loop is a round trip: read into an array or dict first and compute in Python.
- Reference Ranges directly, without `Select` / `Activate`.
- Heavy computation (pricing a whole chain): `@udf(vectorize=True)` with numpy, or formulas the engine computes in
  parallel; never Python cell by cell.

## 8. Porting Excel macros

Follow [excel-migration.md](references/excel-migration.md): `yc_extract_macros(path)` reads the modules without running
them, ThisWorkbook becomes `main.py`, sheet modules `sheets/<CodeName>.py`, standard and class modules a file in
`modules/`, UserForms classes deriving from `UserForm`; buttons are rebuilt with the same names. The usual mistakes: a
missing `.Value`; `ws = ActiveSheet` (it follows the active sheet: `ws = Application.ActiveSheet` keeps one); `None` where
Excel's Empty equals 0 and `""`; the upper bound of `range()`; `EnableEvents` not restored in `finally`.

## 9. Checklist before you finish

- [ ] `yc_reload_python` has no errors; `yc_python_status` shows no load errors, missing handlers or missing packages.
- [ ] Every changed macro, event, control, UDF and chart was tested, `yc_read_console` was checked and the screenshots
  were looked at.
- [ ] No cell-by-cell loops over large ranges; nothing blocks inside events; `EnableEvents` is restored in `finally`.
- [ ] Heavy market data lives in a feed process and comes by push.
- [ ] No API that doesn't exist, no hard-coded absolute path.
- [ ] Nothing that may place orders or change positions was triggered without consent.
- [ ] When the code that builds the UI changed, `UI_VERSION` was bumped and saving rebuilt the running screen.
- [ ] An app: every stage of [app-development.md](references/app-development.md) §0 ended with its check, a script drove
  it like its user in a hidden YCGrid ([testing.md](references/testing.md)), and `ui.errors()` is empty.
- [ ] The report says what changed, how it was verified and what wasn't.

## 10. Reference files (read when needed)

| File | Holds |
|---|---|
| [object-model.md](references/object-model.md) | every class, member, parameter, constant and exception (long: search it, or use `yc_api_lookup`) |
| [events-and-controls.md](references/events-and-controls.md) | event signatures and order, per-cell OnChange, controls |
| [app-development.md](references/app-development.md) | the app workflow, structure, threads, charts, market data, orders, going live, common mistakes |
| [screens.md](references/screens.md) | screen layout rules, a recipe per trading screen, click actions, alerts, the examples |
| [testing.md](references/testing.md) | testing an app like its user: inputs, dialogs, what to check, the screenshot review list |
| [data-binding.md](references/data-binding.md), [plot.md](references/plot.md), [safety.md](references/safety.md) | live tables and replay; `yc.plot`; safety for live trading |
| [excel-migration.md](references/excel-migration.md) | the Excel -> Python mapping, a complete port, the pitfall list |
| [mcp-tools.md](references/mcp-tools.md), [ui-coverage.md](references/ui-coverage.md) | every MCP tool; every UI command and its Python members |
