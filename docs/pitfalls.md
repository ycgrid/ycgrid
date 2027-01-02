# Pitfalls by area

Mistakes that crash YCGrid, lose data, freeze it or give wrong values, and that are easy to make again. Read the
section of the area you change; skip the rest. A rule here is one or two lines without its story (git has it), and the
file stays under 28 KB (`check_lessons.py`): to add one, merge or drop another. Rules a pattern can catch live in
`scripts/check_lessons.py` (`--list`) instead.

## Speed and size (most freezes)

- Never walk or copy a rectangle cell by cell: whole columns are 17 billion cells, and one cell left in the last row
  makes a list a million rows. Take the tiles or the rows that hold something (`ForEachCellInTiles`, `RowsHolding`),
  and clamp an end marker (`0xFFFFFFFF`, `kRowEnd`) to the sheet before any loop.
- Never run an operation once per row, per area or per filtered run when many are possible: shift, mark and calculate
  once for all of them (`DeleteRowRuns`, `InsertRowsAt`, `deferred_marks_`, `FillLinesInBulk`).
- Collect, then sort and `unique`; no `find` before every `push_back`. A time that grows with the square is a freeze.
- Formats of whole rows and columns are line styles (`row_styles`, `col_styles`), not one style a cell.
- A cap that gives up silently is a wrong answer. Remove it by walking what holds data, or refuse with the reason
  (`BlockReason::TooLarge`) before the first change. An operation that copies, clears and writes back must know that
  the copy worked: `Copy` returns nothing past `kMaxCopyCells`.
- `Sheet::used` is a grow-only estimate, a bound for a walk; what a person sees comes from `UsedArea`. A write grows it
  by the cells written, never by the rectangle asked for. It keeps what Excel's last cell keeps (Ctrl+End, a filter's
  list read it): work on whole rows or columns cuts them with `CutToUsed`, or a cell typed in XFD3 and cleared leaves
  every row 16,384 cells wide.
- A limit on an operation's size counts the cells it writes, not the cells it copies (`AutoFill`: one row copied, 17
  billion cells written). A command over many selected lines makes one call for a run of them, not one a line: each
  structural call moves the cells under it and builds again what reads the sheet (`TableInsertRows`).
- A list people keep has a conditional format, a validation rule and a filter at once. What makes way in a rule's
  ranges does it for all its areas in one pass (`ClearAreas`, `RunsRules`), and asks many ranges through `AreaLookup`.
- What runs every frame stays linear and small: draw only what is on screen, keep statistics across snapshots
  (`KeepStatsFrom`), thin a chart to its pixels (`LinePixels`, `PointPixels`), drop collinear points of a filled polygon
  (one whose points all lie on a line is its two ends: ImGui looks through it for a triangle without end). A lambda
  that takes all by value and names the view holds a copy of it, its selection's areas too.
- A change on one sheet rebuilds that sheet's dependencies (`RebuildForSheet`), not the workbook's (`RebuildAll`); a
  change that writes no value (hiding, a width) goes through `MarkRowsColsChanged`, never `MarkChanged`.
- Dropping large state (undo entries, snapshots) goes to a release thread (`release_later`, `ReleaseLater`) once the
  command that dropped it has ended. Undo is bounded by what its steps keep (`undo_cell_budget`): an entry weighs the
  tiles no later version shares, not only the cells its step names; what it keeps beside its version is shared.
- What is kept to save work (`RangeCache`, `SharedPivotSource`) is made only after the work it saves was done a few times,
  and is bounded by the cells it holds: a form for each window of `=AVERAGE(B2:B201)` filled 8 GB.
- A calculation over many formulas goes through `EvaluatePendingTogether`, in manual calculation and for one sheet too.
- What a stream is added to is bounded in bytes, not only in entries: one Error Log entry took every line a project
  logged, all day.
- Try a new command on 300,000 rows with formulas, on a filtered list with every other row hidden, on whole columns,
  with a value in XFD1048576, and on a wide list with a cell left in the last row (`scripts/scale_sweep.py`).

## Threads and the UI frame

- A key or click never waits in the frame for the engine: post the work and take the result on a later frame
  (`DeferWhileEngineBusy`, `ApplyPendingCopy`); an entry handed over keeps what its key does next, for a refusal.
- `Engine::Call` returns before its snapshot is published: code off the UI thread `Sync`s before reading `Current()`,
  and a request that reads what cells show calls `SettleForRead()` first.
- Work over a large file or dataset, a call into another process and anything per cell that is slow run on their own
  thread or in slices a frame, with something on screen saying so.
- A `std::thread` member is assigned and joined by one thread only; a thread's id is set before it starts working.
- A thread that reads its owner is ended before the owner goes: cancel the wait it sits in (`CancelIoEx` on its pipe)
  and join it. Detached, it reads the freed owner when the wait returns (a script still connected as YCGrid closes).
- The threads that calculate and draw never write into another process's pipe: the other side can stop reading (a
  hung or paused Python), and the window stands still with it. A writer thread takes it (`WriteFrame` to the host).
- The thread that draws asks the file system nothing by itself (a check every second, what a save needs): a network
  drive that stopped answering holds each question for 20 s. A file thread asks (`Looked<T>`, `AskFiles`, `workers.h`).
- A folder that can't be read now isn't a folder whose files are gone: nothing is restarted, reloaded or removed for it.
- A click action or an `on_click` handler in Python runs beside live loops: one lock around what both change.
- `formula::NeedCell` isn't a `std::exception`: code that evaluates outside the calculation loop catches it by name.
- An evaluation ends by `NeedCell` as a matter of course: what is raised around one (a depth, a flag) is put back by a
  destructor, never by a line after the call.
- Every workbook is a process, so what goes between two of them crosses Windows: a copy leaves as `io/clip_bytes.h`'s
  bytes, text is for other programs. What `ClipData` gains goes into the bytes (`yc_doc_fuzz --clip` fails otherwise).
- A frame is what does a script's request: no wait in the loop may be longer than a frame while one is waiting
  (minimized, or where Windows doesn't compose the window, each request took a second). `scripts\window_day.py`.
- A frame is shown only with the display's signal in hand (the swap chain's waitable): one shown without it leaves
  its signal to the next, and the frames after some requests come as fast as they are drawn (two clicks: a double-click).
- Windows takes the display device away (a driver update): a cache of textures asks `TexturesLost` before it uses one.

## The document: undo, structure, references

- Everything a command changes goes into its one Undo step: no second `Post` beside `PostUser`, and changes made
  through `.mut()` are noted (`NoteTouched`). Undo only the step your own action made (`StepsMade`).
- A command made of several writes asks for all of them (protection, arrays, tables, PivotTables, the sheet's edge)
  before the first change. Do the check in the Document, where every path meets.
- What the Document keeps beside the workbook about its cells (spills, blocked anchors, circular references, pending
  cells) is restored by Undo / Redo, made for a copied sheet, and moved by inserted rows. Empty the pending set only
  through `ClearPending`.
- A version that comes back (Undo with the whole workbook) brings all the workbook holds: what isn't a step (a dialog's
  setting, a script's or a feed's state) is kept in `RestoreFrom`, or ends those steps when it changes (`OutsideStep`).
- Every text that names cells is walked through `model/ref_texts.h`; every kept rectangle or cell gets its slot in
  `test_ref_registry.cpp`; every model field its line in `schema/model_fields.yaml`.
- Walks that move references ask `RefSpec::HasCells`, never `!bad`. A reference pushed past the sheet is #REF!, the same
  for a cell's formula, a rule and a name.
- A formula is what its text reads back as: what the writer produces, the parser must read to the same formula.
- Conditional formatting, validation and names are relative to a base cell: re-base their text when it changes.
- A copy-on-write table is read and changed in separate statements; a unit test holds a snapshot to catch the mistake.
- Two arrays, tables, merged areas or reports never share a cell: each new way to write cells asks `TableCantHold`,
  `SpillBlocked`, the array and PivotTable refusals.
- Values an array spilled are not typed values: leave them out of copies back, fills and saves.
- A filter hides rows from a person's command: clear, copy, delete, fill and formats act on the rows shown
  (`FilterShownRuns`, `FilterVisibleCells`), for the sheet's filter and each table's. The rows a filter hid are shown
  when it goes.
- A merged cell is one thing: a command that takes "one cell" accepts it (`SelRectOrCell`, `_one_cell`), one that cuts it
  refuses or unmerges.
- Grouped sheets get every edit made on the active one (`GroupTargets`).
- Rows and columns, one area and several, one cell and more than 100,000 (a path of its own) are separate code paths: a
  fix to one is looked for in the others.

## Calculation and formulas

- `excel_measured_formulas.inc`, `excel_measured_formats.inc` and the other measured tables are never edited to fit the
  code. Run the key replay and every doc_fuzz corpus after a change to cycles, arrays or spills.
- A circular reference keeps the values shown and is found by what a calculation reads; an array is one formula with
  many values. Bound the work per calculation, not per cell or per call.
- A volatile or dynamic read (OFFSET, INDIRECT, a name) records its dependencies when calculated.
- What is kept by a cell's place between calculations (what waits, a topic's cells, who asked a Python function) follows
  every way a cell moves or is copied: a shift, a copied sheet, a version that comes back, steps made before F9.
- What a name stands for is decided by the names, the sheets and the tables (`Document::NamesState`): a name that comes
  to depend on anything else is not steady (`NameInfoOf`), or its formulas keep an old value.
- Compare numbers at 15 digits (`Compare15`), text without case through `FoldCase`; wildcards step by UTF-8 character.
- Statistics and lookups pass on an error in their range; keeping only numeric cells hides a missing price.
- Clamp a number before it becomes an index or a count (1E+300, NaN, negative), and check it is finite before
  formatting it or searching its text.
- Guard recursion by the stack left (`core::StackLeft`), not by a count of levels; walk chains of operators in a loop.
- A function that returns part of a reference keeps it a reference (`EV::refs`, `FuncInfo::ref_mode`).

## Files

- A reader never trusts a size or offset from the file: cap allocations, do offsets in 64 bits, check products for
  overflow, and turn every failure into a message (`OpenWorkbook`'s `try`).
- Nor a number that names something: an enumerator or an id is kept only when it is one (`Checked` in `ycg.cpp`), and a
  list ends at its first failed read, whatever its count says. `yc_open_fuzz` tries them.
- `.ycg`: a map's entry count includes every key written, always; a stored value keeps its meaning forever.
- An importer writes with `kSrcFile`: values and formulas come back as saved, no format inference, no table growth, and
  text that looks like a formula in a CSV stays text.
- Writers walk `UsedArea`. Save through a temporary file and raise when it fails: a save that wrote nothing must never
  look done, from the UI or from Python.
- A recording reaches the disk as it runs (header at once, data every second).
- A `.xlsx` copy holds only what Excel's reader takes: Excel calls the whole workbook damaged for one format code,
  formula or character it doesn't (`formula::ExcelFormatCode`, `ExcelFormula`). After a change to the export: `scripts\excel_opens_copy.py`.
- A formula of an `.xlsx` that isn't written as an array formula means one value (`OneValue` puts Excel's `@`), and one
  that reads another workbook keeps the file's value. `excel_opens_copy.py --only from_excel` compares with Excel.

## ImGui and dialogs

- Dialogs go through `BeginModal` / `BeginDialog` / `BeginDlg`: Enter is OK, Escape and the close box are Cancel, only the
  top one takes them. One that stays open beside the sheet closes on Escape too.
- A popup held open by a flag ends when ImGui closes it. Call `OpenPopup` / `BeginPopupEx` from the same place, and push
  the UI font for a popup opened over the zoomed sheet.
- A window that appears on a click uses `NoFocusOnAppearing`; a hint over the cells takes no input. A pane that opens
  beside the work begins with `BeginSidePane`: the keyboard stays on the sheet, F6 goes to it, Escape comes back.
- Something sized by its own width shrinks frame after frame; a dialog keeps one width, and one height when its
  contents change. `ui.state()` names `shrinking_windows` and `clipped_windows`.
- `SetKeyboardFocusHere` works a frame later; the cell editor activates its box on the frame it opens. Test keys one
  frame apart, as a fast typist sends them.
- A finger holds a key six frames or more, a script's `k:` one: test what a key opens or starts with `K:`. In the frame
  after a focus request, `NavIdItemFlags` are still the last item's.
- A script's steps take a frame each and wait for the engine; a person's keys and clicks don't. What must come in order
  waits in the message loop (`FrameTakes`, `KeysWaitForCommand`), and its test posts the window's own messages.
- `io.WantTextInput` and the active item are the last frame's: a box that closes gives them up at once
  (`EditFieldClosed`), or the keys of the next frame are dropped.
- ImGui gives the box edited last its old caret back, and what is typed is added to its text. A box whose window
  opens again starts selected (`StartReopenedTextBoxAfresh`); a command for a window that stays open sets `fresh_text_box`.
- Ctrl and Alt with a character typed is AltGr: text, never a chord (`AltGrTyped`). An IME's composition goes where
  typed characters would (`UpdateIme`), not always into the active cell.
- Key global state by `ImHashStr`, not by `GetID` of the current window; use `GetCurrentWindowRead` outside a Begin.
- Combo boxes go through `ui::Combo` / `ui::BeginCombo`. Model colors are ARGB, the draw list's ABGR (`Col32`).
- `AddRect` / `AddPolyline` take thickness before flags here. ImGui's pixel size is a line height, not an em.
- `std::clamp` keeps NaN and is undefined with lo > hi: check `isfinite`, floor the upper bound.
- A shortcut is handled in one place; a grid key checks every modifier. A new menu opened by a key gets its letters.
- A state that takes over keys or clicks (editing, pointing, pen, KeyTips, read-only mode) must have a way out: Escape.
- Shorten text with `core::Utf8Prefix`, never `substr`; no `##` inside `TR` text.
- A hidden instance opens no window, sound, browser or program on the desktop (`OpenOnDesktop`).

## Charts

- Rebuilding a series keeps the user's formats (`KeepSeriesFormat`). Texts that refer to cells go through
  `ForEachChartRefText`. New enum values are appended.
- Hold an `engine::PaletteScope` around every drawing of a chart.

## The bridge and Python

- A request reads its parameters through `Need`, lists through `MVList`, and answers bad input with an error, never a
  crash (`scripts/request_fuzz.py`). Bound sizes, formats and indices in C++ as well as in Python.
- A failed request raises; False is only for a deliberate Cancel. No message box opens during one.
- Many cells or areas are one request (`_shown_areas`, `_set`); a whole range is sent, never its first cell only.
  The rows a filter shows are thousands of runs: one call of the engine does them all (`DeleteRowRuns`,
  `SetRowHeights`, `range.set`'s `many`), never a request, a snapshot or a shift a run (`scripts/macro_speed.py`).
- An object refuses a member it doesn't have (`yc/_guard.py`): an ignored assignment is a silent bug.
- Collections and active objects work as recorded macros use them: callable collections, arguments by position, R1C1
  text, `Range(Selection, ...)`.
- A property read back and written again changes nothing (`tests.test_object_sweep`). A range whose cells differ
  reads `None`.
- A new window is known by the process id it was started with; any other window can close at any moment.
- What a user's code sees in the host, a feed process and a test is the same path (`yc.env.add_project_paths`).

## C++

- Evaluate the widget first, then build the lambda: arguments have no set order. `cond ? *list : vector{}` copies.
- A `string_view` never outlives its string; a view is never made from a temporary.
- A loop over a container calls nothing that adds to it (walk a copy), and a function that reads its text again after
  rewriting it does so only when the text changed. `scripts\asan_check.py` and `yc_input_fuzz` find both.
- Read JSON from outside with `find` / `value`, never `operator[]`. `near` and `far` are macros.

## Tests

- Each test makes its own state: new sheet or workbook, no popup or edit left, the mouse parked (`m:2,2`). One that
  passes alone and fails in its class has met another's state: fix the dependency.
- Find controls by id (`ui.items`) and cells by `ui.cell_rect`, never by pixels. `ui.items` shows only what a person can
  see: when it is wrong, fix the recorder.
- GitHub's runners are English, developers' machines may not be: run unit tests with `YCGRID_LANG=en` and `zh-TW`.
- Timed checks run alone, and a time limit in a unit test goes through `Limit()`.
- A random tool doesn't calculate in full after every step: that repairs what the step left wrong before the next step
  can show it. Compare every few steps, or with a second document.
- `Workbooks.Add()` opens another YCGrid that the connection follows: use a hidden instance of its own.
- A screen, a dialog or a button is tried the way a person uses it, by mouse and keyboard, a failure and a double-click
  included.
- A test program of its own starts with `yctest::NoDialogs()` (`tests/no_dialogs.h`): a debug build's assertion is a
  dialog on the desktop otherwise.
- Windows' clipboard and desk are the person's on WinSta0. What needs them (a copy between windows, a window shown or
  minimized, windows of their own for what floats) runs on `scripts/own_station.py`'s station; a thread there joins its desktop first.
- A point in a posted mouse message is the window's own pixel only from a thread that counts as it does
  (`SetThreadDpiAwarenessContext(-4)`). A hidden window is told the pointer left after every move: post a click whole.

## Asking Excel

Only for a P0 / P1 question where the right value is in doubt (a common function's result, what a sort or paste keeps).

- Start an Excel of the script's own (`New-Object -ComObject Excel.Application`, or comtypes), hidden, with a time limit
  and 6 GB; close it by the process id of its own `Hwnd`. Never attach to the person's Excel or use the clipboard.
- Call in the en-US locale (LCID 0x409): with LCID 0 a localized Excel reads and writes its own format codes.
- Use a fresh sheet per case: the used range, row heights and last settings (Text to Columns, Find) carry over. Read back
  what the probe wrote. A surprising result is measured again in a new Excel before it is believed.
- Test `$null -ne $o`, never `$o -ne $null`, on a Range. Read blocks, not cells.

## Build and tools

- Build only through `scripts\build.cmd`: another code page loses header dependencies and gives garbage crashes.
- `LNK1318` on ycgrid.exe: delete `build\msvc-release\apps\ycgrid\ycgrid.pdb`. Staging fails while a hidden
  `ycgrid.exe` you left runs.
- Keep source files' CRLF; patch scripts read and write bytes as UTF-8. No backslashes through a Bash heredoc.
- In a `.cmd`, `for /f` with a quoted path and quoted arguments fails: leave the path unquoted.
