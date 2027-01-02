# Changelog

What changes in the next release of YCGrid, and what changed in the last one. Every release's notes, with install
steps, are on the [Releases](https://github.com/ycgrid/ycgrid/releases) page. Versions follow [Semantic Versioning](https://semver.org/);
while the version starts with 0, a minor version (0.x) may change the Python API, and the release notes say how.
`.ycg` workbooks stay readable by every later version (see [Compatibility](README.md#compatibility)).

## Unreleased

### Changed
- A pane that opens beside the work leaves the keyboard on the sheet. The Watch Window, the Error Log, the Clipboard,
  Comments, the Change Log, Heartbeats, Alert Rules, the Latency Monitor and Performance took the keyboard as they
  opened, from the ribbon, from Python or with a layout: the arrows and what was typed next went nowhere until a cell
  was clicked. They open in front of the other windows and the sheet keeps the keys; a click in a pane gives it the
  keyboard, as before. F6 and Shift+F6 now go round the sheet and the panes that show, the PivotTable Fields pane
  among them, as Excel's go to its task panes: there the arrows, Tab, Space and Enter work the pane's controls. With
  no pane open F6 shows the ribbon's KeyTips, as it did. Escape in a pane gives the keyboard back to the sheet.
  `yc.ui.state()["keyboard"]` names the window that has the keyboard.

### Fixed
- Delete in the Watch Window deletes the watch whose row was clicked, as in Excel. The key did nothing there, and only
  the Delete Watch button removed one.
- What is typed ahead of a busy window arrives whole. Keys typed while the window works (a calculation, a save, a long
  list) wait in Windows' queue, and the window reads them several to a frame when it comes back, as it reads what a
  barcode scanner, a macro keyboard or a text expander sends. The key after the Tab that ended an entry was lost then:
  12, Tab, 34, Tab, 56 left 12, 4 and 6 in the cells, without a word. The frame after an entry ended still counted its
  box as having the keyboard, and the grid left that frame's keys alone; Enter happened to be spared, Tab was not.
- Text that arrives without keys (what an input method commits, the emoji panel, a text expander's Chinese) goes into
  the cell it was typed in when Enter, Tab, an arrow or a click follows at once. Both were read in the same frame: the
  cell moved first and the text went into the next one, where it stayed in an open entry and the next text was joined
  to it.
- Keys typed after F2 wait for it. While the engine worked on a long command (a sort of a long list, a paste, an
  undo), F2 waited for the cell's contents and the keys typed next didn't: they replaced the contents F2 was to edit,
  and F2 then opened an entry that stayed open. On a 300,000-row list, sort, F2, 9, Enter left 9 where 19 was meant.
- What is typed after the key that opens a dialog goes into the dialog. A dialog is drawn a frame or two after its key
  and its first box has the keyboard a frame later; what was typed meanwhile went into the active cell or nowhere. F5,
  C7, Enter, 42, Enter typed ahead of a busy window (or sent by a macro tool) left C742 in the cell the keys were
  pressed on, and the first letters typed after Ctrl+F on a sheet that draws slowly were lost. The same for the box
  a click opens: a sheet's tab double-clicked and its new name typed at once left the name in the active cell.
- A press where the pointer has just arrived is taken, and a drag ends where the button is let go. The cells took a
  press only where the frame before had seen the pointer, so a click that came with its move (a window that was busy
  a moment, a tap over a remote desktop, a macro tool's click) selected nothing, and what was typed next went into
  the cell that was still the active one. A selection or a fill dragged fast and let go at once ended a cell short.
- A chart's title, a text box or a shape that is selected takes what an input method types, as it takes plain
  characters. The composition always began an entry in the active cell instead: a title typed in Chinese replaced
  that cell's contents and left the title as it was. Chinese that arrives without a composition was dropped by a
  selected title, and is typed into it now.
- A character typed with AltGr starts an entry, as every other character does. Windows reports AltGr as Ctrl and Alt
  held down, and YCGrid took the keys for a chord: on a European keyboard @, the euro sign and Polish letters typed on
  a selected cell went nowhere (a word lost its first letters), AltGr+A selected the whole sheet, and a chord that is a
  shortcut ran: Paste Special for the @ of a Hungarian or Czech keyboard, New Comment for a German keyboard's micro
  sign.
- What a script asks of a window that has just started is answered once the window has drawn its first frames. A
  cell's place (`ui.cell_rect`, a click on a cell) asked in the third or fourth frame was a row too low in one start
  of three, or no place at all, and the sheet was then scrolled to the cell that seemed out of sight.
- A window follows Windows' settings for the double-click and for a key held down. The clicks of a double-click had
  to come within 0.3 seconds whatever Settings > Mouse said (Windows' own time is 0.5), so a slower double-click
  edited no cell and fitted no column. A held key repeated after 0.275 seconds, 20 times a second, against Windows'
  0.5 seconds and 30: an arrow or Enter held a moment too long moved two cells, and a list scrolled by a held key
  went a third slower than in Excel.
- A search typed into Find a second time replaces the last one. The box came back with its caret after the old text
  and nothing selected: Ctrl+F, AAPL, Enter, Esc, then Ctrl+F, MSFT, Enter looked for AAPLMSFT and said it found
  nothing. A dialog's box now has its text selected each time the dialog opens, as in Excel, and Ctrl+F with the
  Find window still open selects the last search too. Solver's objective had the same fault.
- A sort of the whole sheet, or of whole columns, takes the time of the rows that hold something. With one cell left
  far down the sheet, every row between the list and that cell was copied and written: a list of 1,000 rows and 30
  columns with a value in the sheet's last row took 6 seconds to sort with everything selected, one of 300 columns a
  minute, and after Fill Right over the whole sheet the sort didn't come back. It takes 0.4 seconds. Remove Duplicates
  over such a sheet took 5 seconds for 60 columns and takes half a second. A PivotTable made from it took 3.4 seconds
  and Recommended PivotTables 5.5; both take half a second: the rows that hold nothing are read as one record of
  blanks, which gives the report the same (blank) item and the same totals (Show Details lists one empty row for them).
- Fill > Series opens with a step of 1 and no stop value, as in Excel. The dialog kept what the last series was filled
  with, also when it had been cancelled: a stop value of 5 typed for a series of numbers ended the next one at 5 too,
  and filled no date at all, without a word.
- A click on the PivotTable Name box or the Active Field box selects the name, as in Excel's ribbon and as the Name
  Box and a table's name do, and the name typed next replaces it. It went into the old name where the click fell:
  PT1Sales by Region.
- What is picked in a dialog and cancelled isn't picked the next time. Advanced Filter kept Unique records only and
  Copy to another location, so the next list lost its duplicates or the last place was written over; Protect Workbook
  kept Windows, Allow Edit Ranges its tick for a new workbook, and Go To Special the kind picked last. Each opens on
  Excel's choices; Advanced Filter keeps its ranges.

## 0.18.6 (2027-01-01)

YCGrid goes on when what is around it doesn't. A network drive that stops answering no longer holds the window or
ends a project's Python, and a Python that stops reading no longer holds the sheet. A save that fails keeps the
AutoRecover copy, and a save over a file that another window or program has written since asks first. Windows open
side by side keep each other's settings and recent workbooks, several workbooks opened together all open, and a
dialog opened with the Enter key takes what is typed next.

### Fixed
- A network drive that stops answering (a VPN that dropped, a server that restarts, a laptop taken off the dock) no
  longer holds the window, and no longer ends a project's Python. Windows takes about twenty seconds to say that such a
  drive is gone, each time it is asked, and YCGrid asked on the thread that draws: every second for a workbook opened
  from the drive (is there a customUI.xml? has the project's code changed?), every two seconds for a workbook whose
  formulas read another workbook there, and at every save. The window stood still for twenty seconds at a time for as
  long as the drive was away, without anybody touching it, and Windows offered to end the program with what wasn't
  saved. These questions are now asked on threads of their own, and so is everything a save asks: the window goes on,
  a save says "The network drive or folder doesn't answer, so the file is not saved", and the workbook stays to be
  saved.
- A project's folder that can't be read for a moment is no longer taken for code that was deleted. YCGrid told Python
  that code had been saved; Python found none of its files and restarted, into a project it couldn't read: a hiccup of
  the network ended the project's feeds and what it held in memory, and it didn't come back when the drive did. The
  code that runs now stays, and code saved after the drive is back is loaded as before.
- A project's ribbon (customUI.xml) stays as it is while its drive is away. A drive gone for a moment (a memory stick
  pulled out, a share unmounted) was a ribbon file that isn't there: the ribbon was loaded again when the drive came
  back, its `onLoad` with it. And the first look for that file, as a workbook opens, no longer holds the window when
  the drive stops answering just then.
- A save that fails no longer takes the AutoRecover copy with it. A save cleared "unsaved" before its file was written,
  and the copy of the unsaved work was deleted at that moment: when the save then failed (a network drive that
  didn't answer, a read-only file), or YCGrid ended while the file was being written, what had been typed since the
  last save that worked was neither in the file nor in a copy. The copy stays until a save is known to be written,
  and a new one is made at once when a save fails.
- A workbook whose formulas read other workbooks opens without waiting for them, and a large source saved again no
  longer holds the window while it is read: the sources are read on a thread of their own, the first time too (it
  was done in the window's first frame). A recent workbook on a drive that doesn't answer is left to the window that
  opens it: the click held the window, and the work in it, for twenty seconds, and then offered to take the workbook
  out of the Recent list.
- Save pressed again while a large workbook is still being written, and the window closed meanwhile, no longer hold
  the window until the first save is done: the second save follows the first, and the window closes once the file is
  written (it stays, with the reason, when the save fails). "Save changes?" answered with Save at closing writes the
  file the same way.
- A script's `SaveAs` to `.xlsx` or `.csv` writes the copy off the thread that draws, as its `Save` does: a million
  rows held the window for seconds.
- What one window saved in the settings stays when another window saves. Every workbook is a YCGrid of its own, and
  each wrote all the settings, and the list of recent workbooks, as it had read them when it started: an option
  changed in one window (the Quick Access Toolbar, AutoRecover, a trusted location) was put back by the next window
  that saved anything, such as a function inserted there, and the workbooks one window had opened went out of Recent
  when another saved one. A window now writes what it changed itself, and File > Open shows what the other windows
  have opened and pinned meanwhile.
- A save waits a second for a file that another program holds for a moment (a sync client that uploads the last save,
  a virus scanner, the search index) before it says "is it open in another program?".
- A dialog that the Enter key opens takes what is typed next. A finger holds Enter for a tenth of a second, and the
  dialog it had opened (a tool chosen in Data Analysis' list, for one) was drawn with the key still down: its first
  box didn't take the keyboard, what was typed first went nowhere, and what was typed after Tab landed a box early:
  Regression, given its two ranges, said that the X range wasn't valid.
- Several workbooks opened together (selected in Explorer and opened with Enter, or dropped on the window) all open.
  A window that already showed a workbook of that folder kept one name to open, and of three workbooks one or two
  opened; of several dropped on the window, the first.
- A double-clicked workbook that the running window didn't take within two seconds opens in the YCGrid started for
  it. It ended as if the file had been handed over, and nothing opened.
- No row is taller than 409.5 points, as in Excel, also one that fits its text: a note of 5,000 characters with Wrap
  Text made a row of 15,000 points (twenty screens), and a file pasted into one cell a row of a million pixels, whose
  copy border took hundreds of megabytes. A dashed border draws only the dashes that are on screen, and a very long
  wrapped text without line breaks no longer costs each frame more the longer it is (600,000 characters: half a
  second a frame).
- Reload pressed while the project's folder can't be read (its drive doesn't answer) leaves the Python that runs as it
  is, and says so in the Immediate window. It stopped Python first, and nothing could be started in its place.
- Reload Python, and closing, no longer wait three seconds for a Python that already hasn't answered for three.
- File > Info and Insert > Link's Current Folder no longer ask the file system with every frame, and a custom ribbon's
  pictures are looked for once instead of with every frame.
- A save over a file that another program has written since this window read it asks first: the same workbook open
  in a second window (a script's `yc.launch(file)`, another person on a shared folder), or a script that rewrote the
  file. The last to save replaced what the other had saved, without a word. Where nobody can answer (a hidden
  window, a script's `Save`) the save goes on and the Error Log has the notice.
- YCGrid stays usable when its project's Python stops reading what YCGrid tells it: hung in a library that keeps
  Python's lock, busy in one long call, stopped on a debugger's breakpoint. The threads that calculate and draw wrote
  straight into the pipe to Python. Once more waited for Python than the pipe holds (a megabyte: 12,000 function
  calls, a few seconds of a quote board whose formulas call Python functions while another script feeds it), the
  calculation waited for Python, the window stood still a second later, and no save, Reload or Close got through:
  only ending YCGrid did, with what wasn't saved. What YCGrid tells Python now waits in memory and a thread of its
  own writes it. The sheet goes on, the work can be saved, the banner says that Python isn't responding, and Reload
  starts it again. A Python that reads again gets what waited; past 256 MB the newest messages are dropped, and the
  cells that wait for its functions ask again.
- A script that waits for Python (a macro it ran, code it sent) is told at once when Python stops or starts again,
  instead of waiting for its own time limit. YCGrid closed meanwhile waited five seconds for that script's thread
  and then freed what the thread still used: a time limit that ended in that moment wrote into freed memory. So it
  was for the thread that asks Python for the names the Immediate window completes, and the one that starts the
  debugger. Every thread that works with the window's objects is now out of them before they go, and closing with
  a script waiting takes three seconds, not eight. One that still can't be ended in five seconds (a request at work
  that long) ends with the program, which has saved everything by then, instead of going on with freed memory.
- The Error Log keeps a bounded part of what a project logs. Python's `logging` writes to stderr, and lines less
  than 0.3 s apart count as one error: a project that logs every tick wrote into one entry for as long as YCGrid
  ran, 50 MB an hour at 200 lines a second, copied and laid out again in every frame while the Error Log was open
  and sent whole by `yc.ui.errors()`. An entry now takes 16 KB and the log a megabyte, the oldest entries going
  first; the daily log file still has every line.
- A Python function's cell no longer waits for good for a result that couldn't be shown. A pandas `Timestamp` with a
  time zone (the last tick's time, `df.index[-1]`) raised inside its conversion and a text with half a surrogate
  pair couldn't be sent: the cell stayed on `#GETTING_DATA` with the function long returned. Such a time now arrives
  as this machine's clock shows it, as a `datetime` with a zone does, and what can't be shown or sent gives
  `#PYTHON!` with the reason in the Error Log.
- A numpy time with nanoseconds that a Python function returns (a value of a pandas time column) shows its time. It
  arrived as its count of nanoseconds, 1.8E+18.
- A DataFrame a `@udf` function returns spills with its header, as `=PY` shows one. It arrived as its printed text,
  in one cell.
- A bound table shows a time zone's column by that zone's own clock, as the Data View does (`yc.data.bind`, `update`,
  `sync`). It showed UTC: 09:30 in Taipei as 01:30. A DataFrame that `=PY` or a function returns does the same.
- `Range.Value` takes a `Fraction` as its number (its text, 1/3, was read as a date) and pandas' `NA` as nothing.
- A `=WEBSERVICE` formula filled down a long list no longer takes a thread, and its memory, for every cell that
  waits its turn: 20,000 rows were 20,000 threads and 2.8 GB while four downloads at a time worked through them.
  The downloads wait in one list now, the pictures of `=IMAGE` with them; and YCGrid closed while a slow picture
  still loads no longer leaves a thread with the freed picture cache.
- Scripts that connect to one YCGrid at the same instant all get through (`Workbooks("Other.ycg")` from a host and
  its feed at once, extra connections a script opens): the pipe is busy for a moment while YCGrid takes one of them,
  and the others failed with "Invalid argument" instead of trying again.
- A change log that holds its 100,000 entries takes a new one as fast as an empty one. Each new entry moved the
  whole log down, 1.4 ms of the calculation's time: a script that logged 20,000 orders at once held every cell for
  half a minute.

## 0.18.5 (2026-12-30)

A screen that follows a feed all day stays right and keeps its memory. Memory no longer grows with every tick where
formulas call Python functions, with every formula a macro writes, or with every row inserted in a long list. Ctrl+Z
no longer brings old quotes back into a live table or leaves bound cells beside other rows, and it no longer takes back
what was never a step: a sheet's protection, alert rules, the kill switch's settings, the file's password. It goes on
working while a feed adds rows to a table.

### Changed
- `Application.CalculationState` is `xlCalculating` while Python functions the formulas called haven't answered yet, so
  a macro can wait for their cells. It was `xlDone` as soon as the request returned, and a cell that adds a waiting
  call to an error shows the error meanwhile, so the cells didn't tell either.

### Fixed
- Memory no longer grows with every call of a Python function whose arguments keep changing. A formula such as
  `=Greeks(QUOTE("TXF"), B2, C2)` makes a new call at every tick, and each call was remembered with its answer for
  as long as the workbook stayed open: 640 bytes a call, 320 MB after 500 cells had followed 1,000 ticks, 2 GB an
  hour at two ticks a second. A call no formula makes any more is now forgotten (the newest 20,000 of them keep
  their answers, for a value that comes back): 2.5 million calls stay at +25 MB.
- Memory no longer grows with every formula a macro writes. A macro that puts a number in the formula's text
  (`Range("C2").Formula = "=B2*" & rate`, at every tick) makes a new formula each time, and each was kept for as long
  as the workbook stayed open, a kilobyte apiece: 500 MB after 500 cells were written 1,000 times. The formulas no
  cell holds any more, in the workbook or in a step the Undo list can bring back, are now forgotten: two million of
  them leave memory where it was.
- Memory no longer grows with every step that moves a long list's rows. A row or a column inserted or deleted, or
  any other step taken back with the whole workbook, kept a copy of the sheet for Undo without counting it: a row
  inserted in a list of 300,000 rows and ten columns kept 97 MB, forty of them 3.9 GB, and the list keeps a hundred
  steps. So did every step made while a feed or a script rewrote a large table. What a step keeps now counts in the
  undo list's budget, which drops its oldest steps: memory stays level (under 400 MB there), and on such a list
  Ctrl+Z takes back the last few of those steps instead of a hundred.
- A script's write right after Ctrl+Z (a script that writes all the time, and a step taken back meanwhile) no longer
  reads a sheet that was already freed. The write drops the steps that would take it back, and the version of the
  sheet the write had started from could go with them while the write still read it: memory read after it was
  freed, which can end the program. What a command drops now lives until the command has ended.
- YCGrid closed while scripts are still connected (a feed that goes on pushing to a live table, a console left open)
  ends as it does alone. The threads that served those connections, and the one that applies the rows a feed has
  sent, went on while the window's objects were freed and used them: memory read and written after it was freed,
  which can end the program with an error as it closes. They now end before those objects go.
- Ctrl+Z works while a feed adds rows to a live table. A row added at the table's end (a new key, `append`), or a
  column at its right, ended every step the person had made: beside a blotter that gets a fill every few seconds,
  Ctrl+Z did nothing. Only the steps taken back with the whole workbook end now, which would take the new rows with
  them; the others stay. Rows deleted or replaced by the feed, and cells in the table's way pushed down, still end
  them all: the places below have moved.
- Ctrl+Z no longer takes back an alert rule, a parameter cell, the safety settings, the change log's lines or the
  file's password. None of them is a step, but a step made before them and taken back with the whole workbook (a row
  inserted, a rule, a name) brought the workbook back as it was then: an alert added since was gone without a word,
  the kill switch had no macro again, a parameter lost its limits, the change log its newest lines, and the next save
  wrote the file without its password. They stay now, whatever is taken back.
- A sheet's protection can't be taken off with Ctrl+Z. A step made before the sheet was protected (a row inserted,
  a rule, a name) and taken back afterwards brought the workbook back as it was then, unprotected, whatever the
  password; the other steps put earlier values back into locked cells. Protecting a sheet or the workbook's structure
  now ends the steps made before, as in Excel, through the dialog and through `Worksheet.Protect`.
- What a script keeps in `Worksheet.Store` stays when a step is taken back. Ctrl+Z of a row inserted, or of any step
  taken back with the whole workbook, took the sheet's store back to what it held when the step was made: the last
  order an app had handled, its settings. (`ThisWorkbook.Store` already stayed.)
- Ctrl+Z after a script cut cells to another place (`Range.Cut` with a destination) no longer puts an old value
  back where the cells had been. A value typed over 50, then moved by the script, left both in the list after
  Ctrl+Z: the typed one where the script had put it and 50 where it had been. The person's steps end when a script
  moves cells, as they do when it sorts or inserts rows: their places, and the places their formulas read, have moved.
- A table Python feeds by key (`ws.bind`, `update`, `sync`) keeps what the feed sent when a step is taken back. Ctrl+Z
  of a sort of the table, and of any step that is taken back with the whole workbook (rows inserted or deleted, a
  rule, a name, a chart, on any sheet), put the table's cells back as they were when the step was made: quotes and
  positions from before, which stayed until the feed sent each of them again, and a feed that sends only what
  changed (`sync`) never did. The rows go back and each shows its latest values, found by its key; a value typed
  into the table is still taken back, unless the feed has written the cell since.
- Cells bound to a feed (`Range.BindTopics`) are beside their own rows again after Ctrl+Z or Ctrl+Y of a sort, of a
  cut and paste, and of Remove Duplicates. The rows went back and the bindings stayed where the step had put them:
  on a quote board each row then showed another symbol's price, and went on showing it with every push. Remove
  Duplicates itself takes the bindings up with the rows it keeps: they stayed in place, beside other rows, and the
  cells it cleared under the list went on ticking.
- A formula that calls a slow Python function gets its answer though its cell moved while the function ran (a row or
  column inserted or deleted, cells inserted), and so do the cells of a copy made of its sheet meanwhile. The answer
  went to the place that had asked: the moved cell and the copy's kept waiting until something else calculated
  them. Moved cells and copies also follow when the project is loaded again and a function answers otherwise, and a
  step taken back after the answer came no longer leaves the cell waiting.
- A copied sheet's `=QUOTE` and `=STREAM` cells follow their feed. They kept the values the sheet was copied with,
  whatever was pushed since, while the sheet they came from went on: a copy of a quote board showed old prices until
  the workbook was calculated in full or opened again.
- `=QUOTE` cells go on following their feed after several steps are taken back or brought back at once (Ctrl+Z pressed
  twice before the first is calculated, steps chosen from the Undo list, Undo under manual calculation). The second
  step left the cells out of their topics: they kept the value they had, whatever was pushed since.
- Rows deleted through the header row of a filtered list show the rows the filter hid, and `SUBTOTAL` and `AGGREGATE`
  over them count them: they kept what they gave while the rows were hidden, and so did the formulas that read them,
  until the workbook was calculated in full.
- With manual calculation, formulas entered that read each other (one formula over a range with Ctrl+Enter, a macro's
  writes) followed at once by a row inserted or deleted are all calculated by F9: some kept the value they got as they
  were entered, from cells not calculated yet. So is a formula entered after the cells it reads were set to wait.
- With manual calculation, a step made while formulas wait and taken back after F9 leaves them calculated. A step
  over an array's cells is taken back by its whole version, which held the values the formulas showed before F9:
  they came back, and nothing calculated them again.
- With manual calculation, a sheet copied while formulas wait for F9 is calculated by F9 as the sheet it came from.
  The copy's formulas kept the values the sheet showed when it was copied, and its arrays their old sizes, until the
  cells they read changed again or the workbook was calculated in full (Ctrl+Alt+F9).
- An array that a merged cell keeps from spilling (`#SPILL!`) spills as soon as the cell is unmerged or cleared of
  its formats, also in a workbook where dozens of other arrays wait for room: with more than 64 of them it kept
  `#SPILL!` until a cell of its range changed.

## 0.18.4 (2026-12-29)

Long lists stay quick whatever is done to them. What works on the rows a filter shows (fills, pastes, clears,
deletions, a macro on the visible cells), tables that grow, formulas for every row and formulas that read defined names
take a second or two on 300,000 rows, where they took many seconds or never ended. Cells copied in one YCGrid window
paste into another with their formulas and formats, unsaved work is kept when Windows shuts down, and formulas that
read defined names no longer turn `#REF!`.

### Changed
- What Python asks of the window (`Range.Select`, `Activate`, `Selection`, `ActiveCell`, `ActiveWindow`, `yc.ui`) is
  answered at once. Each such call waited for the display's next frame, 8 ms on a 120 Hz display and 17 ms at 60 Hz, so
  a macro that selects cells or reads the selection in a loop ran ten to twenty times slower than one that writes
  ranges directly: `Range.Select` takes 0.2 ms where it took 8.3, `Selection.Address` 0.3 ms where it took 16.7.
- `yc.launch(hidden=True)` from a process that works on a window station of its own starts the YCGrid there, where it
  uses that station's clipboard instead of one of its own and makes windows of their own for what floats outside the
  main one: tests can check what crosses Windows' clipboard, and what a person's windows do, without touching the
  person's desk.

### Fixed
- Cells copied in one YCGrid window and pasted in another are what the copied cells hold, with their formulas and
  formats. Every workbook has a window of its own, and a copy crossed Windows' clipboard as the text the cells showed,
  typed again: 1,234.5678 shown with two decimals arrived as 1,234.57, the code `0050` as the number 50, a date shown as
  `5-Mar` as this year's, a formula as its value, and no format came along. A formula that reads another sheet or a name
  of its workbook arrives as the value it showed (Excel links such a formula to the first workbook). Paste Special and
  the Paste menu work on such a copy as on the window's own, also after the first window has closed. `Range.Copy` to a
  range of another workbook does the same from Python: it took formulas across without their formats.
- A copy made while another program holds the clipboard (a clipboard manager, Remote Desktop) waits for it, for up to a
  quarter of a second. When it stays held, the Error Log says that the cells aren't on the clipboard; they silently
  weren't, and a paste in another program gave what had been copied before.
- `ui.items`, `ui.ribbon_items` and the windows of `ui.state` give places in window pixels, as `ui.input` takes them. On
  a YCGrid a person sees they gave the screen's, so a click at them missed by where the window stood on the screen (a
  hidden YCGrid draws at the screen's corner, where the two are the same).
- A workbook that is already open comes to the front when it is opened again from Explorer. A double-click on the
  workbook a YCGrid window holds opened a second window on the same file, and so did one on a workbook that had been
  opened from File > Open: two windows on one file, and the one saved last silently took the other's work.
- A code written `="0050"` in a `.csv`, as exchanges and brokers write it to keep its zeros, opens as the text `0050`,
  as in Excel. It showed as `="0050"`. Any other formula in a `.csv` stays the text it is written as.
- A text file in UTF-16 without a byte order mark opens as its text. Each cell held its characters with zeros between
  them, and the lines broke apart.
- A saved workbook is on the disk before it replaces the one it was saved over. The new file took the old one's place
  while Windows still held its content in memory, so a power cut in the seconds after a save could leave a file of
  zeros and neither version.
- A script isn't slowed by a minimized YCGrid. What a script asks of the window (`Select`, `Activate`, `ui.state`, a
  screenshot, each key of `ui.input`) waited for the frame a minimized window draws four times a second, or for the
  next message after it: `ui.state` took 800 ms where it takes 18, three keys 7 s. The same where Windows doesn't
  compose the window at all (a session without a display): each frame waited a second for the display.
- YCGrid draws again after Windows takes the display device away (the graphics driver is updated or reset, the adapter
  goes). The window stayed as it was, or black, until YCGrid was closed, with the workbook still in it.
- Unsaved work is in its AutoRecover copy when Windows shuts down, restarts for an update, signs out or goes to sleep.
  Windows ends a program seconds after it asks, and what was typed since the last copy (up to ten minutes) went with it.
- A recovered workbook's AutoRecover copy stays until the workbook is saved or closed. It was deleted as the workbook
  opened, so recovered work that was lost again before the next copy (the same steps, the same end) was gone for good.
- Unsaved work is offered at the next start though another program has taken the process number of the YCGrid that
  ended: the copy was taken for one still being edited and left out, until that program ended too.
- A fill by the fill handle, the Series dialog's AutoFill or `Range.AutoFill` that would write more than 20,000,000
  cells is refused with the message Fill Down gives. It wrote the cells one by one: a whole row's handle dragged past
  hidden rows, on a sheet used to its last column, went on for hours and took the machine's memory.
- A sheet whose rows are hidden to its end (the rows under a report, hidden so that it ends there) draws and moves as
  fast as any other. Every frame went through the hidden rows one by one: 50 ms a frame for a million of them, where a
  frame takes 1 ms.
- The outline's level buttons and `Outline.ShowLevels` answer at once on a long list with subtotals. The button that
  shows the subtotals alone looked through the whole outline once for each of them: 24 s for 300,000 rows under 3,000
  subtotals, 0.2 s now.
- A 3-D area chart whose values all lie on its base (a column of zeros, 2,000 rows are enough) no longer stops the
  window: every frame the chart was on screen took 40 s or more. The 3-D charts, the funnel and the surface of more
  than 2,000 rows are drawn from the largest values of each group of rows, where they took every so-manieth row: a
  list that comes back to zero at regular rows (every 50th of 300,000) was drawn as a flat line.
- Whole rows and columns are as large as the data again after a cell typed far away by mistake was cleared or taken
  back with Undo. The sheet kept that cell as the end of its used range, so every whole row was 16,384 cells wide for
  what copies or charts it: 5,000 rows copied were refused as too large and the paste gave nothing, 200 rows held
  500 MB. Ctrl+End still goes as far as that cell, as in Excel.
- Several rows of a long table are inserted or deleted in one move of its cells (Insert > Table Rows Above, Delete >
  Table Rows, Ctrl+- over rows of a table). They went one at a time, each moving the rows under it and reading every
  formula of the sheet again: 50 rows of a 300,000-row table took 25 s, where 200 take 0.6 s now.
- AutoSum (and Average, Count, Max, Min) over a whole table writes its total for each row in two seconds for 300,000
  rows. Each total looked through the whole column it was written into, and YCGrid didn't answer for minutes.
- Python works on the rows a filter shows of a long list in one move. Each run of shown rows was a step of its own,
  and a list of 300,000 rows has 100,000 of them: `Rows.Delete` and `EntireRow.Delete` took 37 s for the shown rows
  of 20,000 and never ended for those of 300,000 (half a second now), `Range.Delete` shifting up took 20 s for 200
  rows, one value or formula written over a column (`Range.Value`, `Range.Formula`) 10 s, `Range.RowHeight` 10 s and
  `Rows.Hidden` 3 s; each takes under a second.
- The rows a filter shows of a table are deleted as whole sheet rows, in one move, as in Excel (Delete > Table Rows,
  Ctrl+- in the table): what stands beside those rows goes with them, and a range over them shrinks. YCGrid took the
  table's cells only, a run of shown rows at a time: 200 rows of a 300,000-row table took 39 s, and a whole column's
  shown rows never ended.
- A conditional format reads the same cells after its first cells are cleared of formats, pasted over or taken out of
  the rule. The rule kept the formula written for its old first cell: `=$B2>5` over A2:B10 stayed `=$B2>5` once A2:B3
  were cleared, so row 4 read row 2, and rows that were highlighted no longer were.
- Clear Formats and Clear All over the rows a filter shows of a list with a conditional format answer at once (a list of
  300,000 rows never did), and so does Clear Rules from Selected Cells. The rule that is left, a range for every run of
  hidden rows, no longer slows the window: every frame asked each of its 120,000 ranges for every cell (10 ms, 1 ms now).
- Ctrl+D, Ctrl+R, Fill Up and Fill Left over the rows a filter shows of a list with a conditional format or a
  validation rule take a second for 300,000 rows; they never answered (Fill Right over 200 whole rows took 12 s).
  Filled within its own list a rule stays the one range it was, and Fill Down brings the filled row's validation rule
  to the rows the filter shows, as in Excel (it brought none).
- A cell copied and pasted over a column of a list with a conditional format is pasted in half a second for 300,000
  rows. Each pasted cell made way in the rule and was taken in again, which cut the rule's range around it: 20,000
  rows took 14 s, 30,000 took 36 s, and a long list didn't answer for an hour. The rule is one range afterwards, as it
  was; pasted where the rule doesn't reach, the cells are one more range of it.
- Delete over a column of a filtered list beside running totals takes a second on 300,000 rows (6 s, with a frame of
  more than a second): the formulas that read each run of cleared rows were looked for run by run.
- Several runs of rows written beside a table at once grow nothing, as in Excel: an entry confirmed with Ctrl+Enter
  over the rows a filter shows, `Range.Value` over them, or several areas written from Python beside a table that
  isn't filtered (`Range("D2,D5").Value`). From Python the first run grew the table; by the keys each run was asked on
  its own, 27 s beside a filtered table of 300,000 rows. One run of rows still grows it.
- Convert to Range of a long table whose filter hides rows takes a second (5 s for 300,000 rows).
- Increase Font Size, Decrease Font Size and a font size chosen over a column of a filtered list answer in a second.
  The rows a bigger font grows were sized one at a time: on a list of 300,000 rows it took more than two minutes, during
  which the sheet took no other change. `Range.Font.Size` from Python did the same. Hide Rows and Unhide Rows over such
  a column take a tenth of a second (2.5 s and 4 s).
- The Name Manager of a workbook with many names works out the rows its list shows, not all of them in every frame
  (1,500 names: 10 ms a frame, 1 ms now).
- The cells a filter shows on a long list, selected with Alt+; (Go To Special > Visible cells only), no longer slow the
  window down: every frame copied the selection's areas several times and looked through them for each row and column
  on screen, 10 to 16 ms a frame with 120,000 areas, 3 ms now. Page Break Preview of a long list draws the page breaks
  the window shows, not all 6,500 of a 300,000-row list in every frame.
- Formulas that read defined names no longer turn `#REF!`. Where a name reads another name and is used above the
  cells it stands for, each edit of what those cells read left a count one higher, and after a few dozen such edits
  every formula of the workbook with a name in it showed `#REF!`, until the workbook was opened again.
- A formula that reads a defined name, or a table by its name alone, is calculated when the cells the name stands for
  change, not at every edit, and such formulas take a third of the memory. Beside 300,000 lookups in a named list a
  cell typed anywhere took 1 to 2 s and a row typed under a table 1.5 s (0.07 s now); calculating them all took 1.4 s
  (0.7 s now), and the workbook 2.9 GB of memory (0.9 GB now). A name of relative references, of `OFFSET` or
  `INDIRECT` or of a volatile function is calculated at every edit, as before and as in Excel.
- A formula beside a table that reads its own row of it (`=Table1[@Qty]*2`) is calculated when the table comes to lie
  beside it. Under the table's last row such a formula shows an error; a row added inside the table, cells inserted
  above it or the rows it was resized over left the error there until the workbook was calculated in full.
- A cell typed under a table as wide and as tall as the sheet no longer stops the window for good: a table made over a
  sheet used to its last cell (Ctrl+A, Ctrl+T after a cell typed far away by mistake) with a formula in its last column.
- A value typed under a long table, and `ListRows.Add`, no longer calculate every formula of the sheet again: each
  row added under 300,000 rows took 0.4 to 0.5 s, 0.1 s now. Several columns of a long table are inserted in one move
  (seven columns of a 300,000-row table: 3.4 s, 0.8 s now).
- Beside formulas for every row of a long list (a count, a running total and a balance down 300,000 rows), a paste, a
  sort, a deleted column and inserted or deleted table rows are calculated in 1.4 to 2.7 s, where they took 2.1 to 4.6 s.
- A row of a list copied and pasted over the list takes under a second for 300,000 rows with a conditional format and
  a validation rule (4.4 s); over the rows a filter shows it takes a second and a half, where it didn't answer in five
  minutes. The fill handle over two rows of such a list, dragged down its rows, takes 2 s (15 s). Merge Across over the
  rows of the list takes under a second: 30,000 rows took 21 s, and 300,000 never ended.
- A macro on the cells a filter shows of a long list (`SpecialCells(xlCellTypeVisible)`, 120,000 areas for 300,000
  rows) is answered in a second or two. `FillDown`, `FillUp`, `FillRight`, `FillLeft`, `Merge`, `Delete`,
  `Validation.Add`, `Validation.Delete`, `FormatConditions.Delete` and a copy of the rows never ended; `Value` took
  9 s, `Calculate`, `UnMerge`, `ClearComments`, `ClearHyperlinks`, `Locked`, `ClearFormats` and a read of
  `NumberFormat` or `HasFormula` 4 to 8 s, `EntireRow.Hidden` 13 s.
- The Data Validation dialog over the cells a filter shows, selected with Alt+;, writes one rule for all of them, and
  Merge Across, Merge & Center and Unmerge take them together: each area went through the rules the areas before it
  had left, their square for the 120,000 areas of a long list.
- `=Sales[]`, a name with empty brackets, is read as the name alone, as Excel keeps `Table1[]` as `Table1`. It showed
  `#REF!`, and something else once the file was opened again (`#NAME?`, or the value of a name or cell called so).
  `Table1[[]]` is refused, and so are two numbers joined by a colon that aren't rows (`=60.:100`, `=1e3:5`), as in
  Excel: they were kept as `#VALUE!` and came back from the file as whole rows.

## 0.18.3 (2026-12-26)

Workbooks go between YCGrid and Excel as they are. An Excel workbook opens with the values Excel shows, where formulas
that take one cell of a whole column, formulas that read another workbook and dates written as text showed other ones. A
copy saved as `.xlsx` opens in Excel whatever the workbook holds. YCGrid no longer ends on half-width katakana text, and
gives back the memory of a deleted chart.

### Changed
- Save As `.xlsx` of a long list takes half the time (300,000 rows of 20 columns: 3.4 s, 7.6 before): its parts are
  compressed on all the processor's cores. An Excel workbook whose formulas Excel filled down opens a tenth sooner.

### Fixed
- Text with half-width katakana letters (a Japanese name as a data feed writes it) typed, pasted, written from Python or
  read from a `.csv` no longer ends YCGrid: the reader of dates went round such a text without an end.
- The memory of a chart that was deleted is given back. It stayed for as long as YCGrid ran, with the list the chart had
  read as it was then: 70 MB for each chart of 200,000 rows made and deleted, and every chart of a workbook another was
  opened over.
- An Excel workbook whose formulas take one cell from a whole column or a named range (`=VLOOKUP(A:A,...)`, `=A:A&B:B`,
  `=Qty*Price` with names of columns: the way many older workbooks are written) opens with the values Excel shows. Such
  a formula isn't an array formula in the file and means one value, taken from the formula's own row or column. YCGrid
  read it as an array, which spilled over the sheet, was `#SPILL!` or `#VALUE!`, or showed another row's value. The
  formula now has the `@` that Excel shows there (`=VLOOKUP(@A:A,...)`).
- An Excel workbook that reads another workbook (`=[Book2.xlsx]Sheet1!A1`, a model that reads its data from other files)
  opens with the numbers Excel showed. The formulas that read the other workbook calculated as if it were empty,
  `=[Book2.xlsx]Sheet1!A1+4` showed 4 where Excel had 5, and so did every cell that reads them. Such a cell now keeps
  the value the file has, and what is said after the open counts them.
- A workbook saved as a Strict Open XML Spreadsheet in Excel, or written by a program that stores dates as text
  (`2026-12-25T09:30:00`), opens with its dates and times. Each was read as a number, its year: a cell with 2026-12-25
  held 2026, and the formulas that read it calculated from that.
- An Excel workbook whose elements are written with a prefix (`<x:worksheet>`, as the Open XML SDK and ClosedXML write
  them: the reports of many .NET systems) opens; YCGrid said it had no sheets.
- A text that Excel wrote with `_x000D_` (a carriage return: text with Windows line ends) shows its line break instead of
  `_x000D_`, and a carriage return in a text saved as `.xlsx` comes back. An `.xlsx` whose rows are written without their
  numbers is read; its sheet came in empty.
- A copy saved as `.xlsx` opens in Excel whatever the workbook holds. Excel calls a whole file damaged for one thing its
  reader doesn't take, and it refused a copy with: a number format of YCGrid's own (a timestamp `[epoch]`, a time zone,
  `[mul=]`, seconds past three places) or one that reads well here and not there (`NT$ #,##0` and `R$ 0.00` without
  quotes, a third condition, a color Excel doesn't know); a formula with a text of more than 255 characters (a script in
  `=PY("...")`, a long address in `HYPERLINK`), more than 64 functions deep, or with `#SPILL!` or `#CALC!` written in
  it; a link to another workbook in a workbook that came from Excel (`[1]Sheet1!A1`); a text with the characters U+FFFE
  or U+FFFF. The copy holds each in a form Excel reads (`"NT"$ #,##0`, `("..."&"...")`), the value alone where there is
  none, and says how many number formats show something else there.
- A date or time read from Python that another program wrote with 16 digits (openpyxl, pandas) is the time that was meant:
  09:30:00 came back as 09:30:00.000001.
- A number format with a decimal point and a fraction (`0.0 0/0`, `0.00 $/u`) no longer reads past the digits of its
  numerator: the cell showed stray characters. A pad or a fill whose character is a semicolon, a quote or a bracket
  (`_;0`) is one section, as in Excel.
- With Set precision as displayed, a step that rounds what it wrote no longer reads memory it has given back.
- A damaged `.ycg` or `.xlsx` file (cut short, changed by a disk or a sync error) opens as an error or as what can be read
  of it: some took all the memory, and a format's number that isn't one was read outside a table.
- Save As `.xlsx` of a sheet with a few cells far apart (one in XFD1, one in the last row) takes a moment; it took a minute.
- A workbook past the 4 GB an `.xlsx` file holds is refused with a message; it was written with lengths that no longer
  fitted, a file nothing could open.
- A number no cell can hold in a formula (`=1E999`) is refused, as in Excel: it was kept as `=INF`, `#NUM!` until the workbook
  was opened again and `#NAME?` after. A formula typed with two plus signs (`++5`, shown `=+5`) keeps its plus when the
  workbook is opened again.

## 0.18.2 (2026-12-25)

Formulas filled down a long list no longer take minutes, whichever function they use: all 521 functions were measured the
same way, and the everyday ones are answered without reading the list again at each row. The answers are the same.

### Fixed
- A position by symbol, a rank in its symbol and a total up to a date for each row of a long list
  (`=SUMIFS(C$2:C2,A$2:A2,A2)`, `=COUNTIFS(A:A,A2,D:D,">"&D2)+1`, `=SUMIFS(C:C,E:E,"<="&E2)`, and AVERAGEIFS, MAXIFS, MINIFS) take
  seconds for 300,000 rows; they took a minute and a half to several on a small computer.
- So do the older ways and the numbering people fill down: `=SUMPRODUCT((A$2:A$60001=A2)*C$2:C$60001)` and `SUM(FILTER(...))` (60,000 rows
  took a minute and a half), `=XLOOKUP(time,times,prices,"",-1)`, `=COUNTA(B$2:B2)`, `=SUBTOTAL(3,B$2:B2)` and `=MAX(A$1:A1)+1`.
- So do a growth, a deviation and a median up to each row (`=PRODUCT(B$2:B2)`, `=STDEV.S(B$2:B2)`, `=MEDIAN(B$2:B2)`, VAR, SUMSQ,
  GEOMEAN): 0.2 seconds for 120,000 rows, where they took 13 to 62. STDEV and VAR of a long column are also right to the
  last digit; their thirteenth could be off.
- So do a rank the old way (`=SUMPRODUCT((A$2:A$60001=A2)*(D$2:D$60001>D2))+1`), the price before (`=LOOKUP(2,1/(A$1:A1=A2),D$1:D1)`), lookups by
  two conditions (`=MATCH(1,(A$2:A2=A2)*(B$2:B2=B2),0)`, `=XLOOKUP(A2&B2,...)`), running weighted averages, MEDIAN, LARGE, PERCENTILE
  and RANK of any part of a column, `SUM`, `MAX` or `MEDIAN` of `IF(...)` or `FILTER(...)` so far, `=ROWS(UNIQUE(A$2:A2))`, FORECAST and TREND for each
  row, and nearly every other function over a whole list. All 521 functions were measured the same way.
- One formula that looks up or counts every row of a list (`=XLOOKUP(A2:A60001,...)`, `=SUMPRODUCT(1/COUNTIF(A2:A60001,A2:A60001))`)
  takes a tenth of a second for 60,000 rows; it took most of a minute.

## 0.18.1 (2026-12-23)

Everyday work on long lists: a count, a lookup, a running total or a time window for each row of 300,000, the
PivotTables and conditional formats over them, and deleting the rows a filter shows take seconds or less, where some
took minutes or never ended. Printing and exporting to PDF no longer stop the window or its live data.

### Changed
- A formula typed with `*`, `/`, `^`, `+` or `-` shows its result in the format Excel gives it: `=A1*2` over `$5` is `$10`,
  over a time a time, `=A1*5%` over 12.5% is 0.62500%. `Range.Formula` keeps its own rules, as Excel's does.
- A script outside YCGrid gets the answer to a request in about 0.03 ms instead of a whole millisecond, and what it does
  to the visible cells of a filtered list (`Copy`, `Value`, `Formula`, `AutoFit`, `Intersect`, `Union`) is one request.
- A few formulas that each read a long list are calculated side by side (300 `COUNTIFS` over a million rows in 2.8 s, 24 s
  before), and filtering or hiding rows calculates only what depends on hidden rows.
- Deleting the rows a filter shows takes 1.2 s for a million rows, and Save As to `.xlsx` or `.csv` leaves the window live.
- Formulas calculate over up to 20,000,000 cells at once (4,000,000 before).
- Charts, Subtotal, the duplicates rule and the outline's level buttons keep up with a list of 300,000 rows, and
  defining a name takes about a millisecond beside millions of formulas.

### Fixed
- A row typed under a table grows it also when one of its columns looks the first one up (`=XLOOKUP([@Symbol], ...)`): the
  row stayed outside, and the totals and lookups that name the table missed it.
- Formulas that name a table's columns (`=SUM(Trades[Qty])`) are calculated in an opened `.xlsx`, whose tables come in with it,
  and in a copy saved as `.xlsx`; they were `#REF!`.
- Deleting the rows a filter shows of a table, or of a list with a dynamic array beside it or a conditional format that reads
  its own row, takes a moment (10,000 rows took 10 s, 300,000 never ended).
- A count, a lookup, a sum or a running total for each row of a long list (`=COUNTIFS(B$2:B$300001,B2)`, `=XLOOKUP(...)`,
  `=SUM(D$2:D2)`, `=RANK(...)`) takes a second for 300,000 rows; 40,000 unique IDs took half a minute, 300,000 never ended.
- Two such functions in one formula (`=MAX(D$2:D2)-D2+COUNTIF(A$2:A$300001,A2)`), and totals by symbol over a running
  balance (`=SUMIF(A:A,A2,D:D)`), take seconds for 300,000 rows also on a computer with few processor cores; 50 totals
  beside 40,000 rows took 21 s.
- A conditional format that counts a long list for each row (`=COUNTIF($G$2:$G$300001,$G2)>1`) no longer slows scrolling
  to 16 s a screen, and a filter by its color ends.
- A cell typed at the top of a list with a running balance and a count for each row takes under a second (300,000 rows took
  18 s).
- A field put on a PivotTable of a list of 300,000 rows takes a tenth of a second (it took two to three, and the window
  stood still for one of them), and its panes read a changed list again without stopping the window.
- In manual calculation, a running total or a count filled down a long list is calculated in a moment (300,000 rows never
  ended), and so are `Range.Calculate` and `Worksheet.Calculate` over them.
- Export to PDF over a file that another program holds (the PDF still open in a reader) says so; it never ended, and every
  later print waited behind it. A PDF that Windows leaves empty is written once more instead of being called saved.
- A window of time or price for each row (`=SUMIFS(Qty,Time,">="&A2-0.01,Time,"<="&A2)`, and COUNTIFS, AVERAGEIFS, MAXIFS,
  MINIFS) takes about a second on 300,000 rows; it never ended.
- `Range.Copy` of nothing to several areas no longer ends YCGrid.
- Clearing, filling or pasting into the rows a filter shows, and Replace, take a moment in a column that thousands of
  formulas read (Replace beside 40,000 rows of them took 39 s, clearing the rows shown beside 20,000 took 10 s).
- An `.xlsx` with a formula over the list at each row opens in seconds (300,000 running totals took 3 min 40 s).
- The window goes on while a list changes under a PivotTable of it on the screen: each change stopped it for as long as
  the whole list takes to read (0.4 s for 300,000 rows).
- Sorting a filtered list with a conditional format takes a moment (100,000 rows took 44 s).
- The window and its live data go on while a PDF is written or a sheet printed; they stood still for 2 to 6 s a page.
- Rows added under a filtered list stay in the filter when a column is inserted.
- AutoSum's Average, Count Numbers, Max and Min under a table leave out the rows a filter hides, as its Sum does.
- A `.csv` saved after rows were deleted ends with the list's last row; empty lines followed it.
- AutoSum's Average, Count Numbers, Max and Min pressed again write a new total under the first, as Excel does; Average twice
  only redid the first.
- A formula of more than 256 terms was `#NUM!` and one of 1,500 ended YCGrid; a `LAMBDA` calling itself about 100 times
  deep was `#NUM!`. As in Excel, 8,192 characters and 4,000 calls are calculated now, and a longer formula is refused.
- A sort of more than 20,000,000 cells did nothing; a cut and Remove Duplicates over as many emptied the list.
- Find took the last area of a selection only, missed the other grouped sheets and gave up on very large sheets;
  Replace All changed the rows a filter hid; Print Selection printed the last area only.
- Go To Special, Visible cells only, Convert to Number, AutoFit, Apply Names and Merge & Center's question stopped at the
  first 10,000 areas, 100,000 rows or million cells of a selection, without a word.
- `LARGE`, `SMALL`, `RANK`, `PERCENTILE`, `SUBTOTAL` and `AGGREGATE` over several ranges were `#VALUE!`.
- A PivotTable without fields holds its place, 18 rows of 3 columns, as in Excel.
- Ctrl+], Ctrl+[ and `Range.Dependents` / `Precedents` over several areas list the cells in Excel's order, and every one of
  them (a chain stopped at 200,000 cells, the selection at 10,000 areas).
- A request without a parameter it needs (an older `yc` beside a newer YCGrid, a script speaking the protocol itself) ended
  YCGrid; it raises now.
- Opening an `.xlsx` and saving one keep the formats of whole rows and columns.
- A table over part of a filtered list is refused where Excel refuses it, and a filter's list goes on past a merged cell
  beside it.

Older versions: the [Releases](https://github.com/ycgrid/ycgrid/releases) page.
