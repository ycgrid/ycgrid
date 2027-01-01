# Finding problems, and when to stop

Two kinds of tools look for problems nobody thought of. What they find is judged by the table in
[AGENTS.md](../AGENTS.md#what-to-work-on): a crash, lost data or a wrong everyday value is fixed; a rare difference with
the right values is closed as `ignored`, without measuring it in Excel.

| Tool | What it does | What fails |
|---|---|---|
| `scripts/common_use.py` | an afternoon of ordinary work on a trade list, its price list, summary and common functions: typing, sorting, filtering, inserting, Undo, PivotTables, saving, `.xlsx`, `.csv`, a quote board a feed writes; 40 to 400 rows, or 300,000 with `--big` | any cell of any sheet that isn't what a Python model says, an error, a dialog left open, a window still for 3 s |
| `tests/fuzz/doc_fuzz.cpp` (`yc_doc_fuzz`) | the engine alone, thousands of random steps a second (`--more`, `--wide`, `--gaps`, `--xlsx`) | Undo / Redo or a saved file that doesn't give back the same content, an exception |
| `tests/fuzz/open_fuzz.cpp` (`yc_open_fuzz`) | damaged copies of workbook files, thousands a second: a change inside a `.ycg` chunk with its checksums made right, inside an `.xlsx` part, in a `.csv` | a crash, a hang, memory taken by a length the file gave |
| `tests/fuzz/input_fuzz.cpp` (`yc_input_fuzz`) | any text, a million a minute: typed into a cell, given to the functions that read text, as a number format, as a line of a file | a crash, a hang, a cell's value that a save doesn't give back |
| `scripts/asan_check.py` | the unit tests and the three fuzzers in the AddressSanitizer build (`scripts\build.cmd asan`) | a read or a write outside memory, or of freed memory, that the release build doesn't notice |
| `scripts/leak_check.py` | each everyday operation done and taken back 300 times in one YCGrid, and what a feed does all day (prices pushed, a live table updated), as in a day that never closes it | memory, handles, threads or GDI objects that go on growing |
| `scripts/clipboard_check.py` | what crosses Windows' clipboard, in a window station of its own: a list copied from one YCGrid window to another, text to and from other programs, a program that holds the clipboard | a pasted cell that isn't what the copied one holds, a window still for 3 s, a copy that silently isn't on the clipboard |
| `scripts/window_day.py` | what Windows does to the window, on a desktop nobody sees: minimized under a script, resized, its display device taken away; and a window that isn't hidden, as a person's: closed with changes and asked "Do you want to save?", Windows' double-click time and key repeat | a request that waits for a frame nobody draws, a window that doesn't draw what it drew, a Yes that doesn't write the file, a setting of Windows that isn't followed |
| `scripts/typed_ahead.py` | keys and clicks as Windows sends them (a script's steps take a frame each and wait for the engine; a person's don't): lists typed while the window is busy and read several keys to a frame, keys typed while a sort, a fill, a paste or an undo still runs, a press where the pointer has just arrived | a sheet that isn't what the same keys leave when each waits for the one before |
| `scripts/shape_check.py` | every kind of chart, sparkline and picture in a cell (data bars, color scale, icons) from a column of awkward data: zeros, one value, nothing, text, errors, negatives, numbers too large or too small, a spike, a few values then nothing; 1, 2, 3,000 and 300,000 rows | YCGrid ended or not answering, a frame of more than 150 ms with the picture on screen, a drawing check of ImGui that fails |
| `scripts/macro_speed.py` | the object model's calls a macro is made of (values read and written, rows deleted and inserted, the rows a filter shows, formats, sorting, fills, tables, the cells a filter shows: 87 calls), each on a 300,000-row list as it stands, filtered, as a table and as a filtered table | a call that takes more than 3 s, ends YCGrid or isn't answered: Python's way through the bridge isn't the window's |
| `scripts/command_speed.py` | every command there is, as its button runs it, on a 300,000-row list: a cell, a column, then the whole list selected, each taken back with Undo | a command or its Undo that takes more than 3 s, that ends YCGrid, or after which it doesn't answer |
| `scripts/frame_cost.py` | a 300,000-row list in the states people keep one in (filtered, rows hidden to the end, frozen, subtotals collapsed, a table, conditional formats, the page views, the cells a filter shows selected, charts, and with Find All's list, the filter's menu, the Name Manager or a list's choices open over it: 39 in all), each standing still, scrolled, moved through by the keys, typed in | a state whose every frame does work that grows with the sheet: 8 ms a frame where an empty sheet takes 1, so that nothing hangs and everything drags |
| `scripts/chaos.py` | a hurried person: clicks, keys, dialogs, docking, on the debug build | a crash, a freeze, an ImGui assertion, a stuck dialog |
| `scripts/basics.py --sequences` | basic operations in random order in every state | Undo / Redo not exact, a read-only sheet changed |
| `scripts/calc_fuzz.py` (`--names`, `--tables`, `--data`, `--edits`, `--arrays`, `--sheets`, `--live`, `--lists`, `--manual`: defined names, tables, sorts and filters, fills and Paste Special and merged cells, dynamic arrays, sheets renamed and moved, `=QUOTE` cells with values pushed, Python functions of which one is slow, long lists of formulas filled down, manual calculation), `formula_fuzz.py` | random edits, formulas and nestings | a value that a full recalculation, Undo or a reopened file (`.ycg`, `.xlsx`) changes; a `=QUOTE` cell that doesn't show the last value pushed, a cell that waits for good for a Python function that has answered; a formula that ends the process |
| `scripts/gaps_fuzz.py`, `request_fuzz.py` | the object model's members; every request with parameters missing or wrong | a wrong result; anything but an answer or an error |

`common_use.py` comes first: it does what people do and knows the right answers. When an everyday feature isn't in it, add
a task (a `task_<name>` method that does the work and changes the model the same way) rather than a tool.

## A round of work

```
python scripts/random_rounds.py run --snapshot --jobs 8     # fresh seeds; --snapshot: a build can run meanwhile
python scripts/random_rounds.py report
```

1. Look at each failed round (`%TEMP%\yc_rounds\<round>.txt`; a seed replays it) and say what it is by the table. The tool
   itself may be wrong: mend it, a tool that cries wolf is ignored. For `common_use.py`, ask Excel only when it isn't clear
   whose value is right.
2. P0, P1: a test that fails, the fix where every path meets, the same mistake looked for in the command's twins. A
   doc_fuzz stream (`--replay FILE --minimize` cuts it down) goes to `tests/fuzz/corpus/`, which check_all replays.
3. `python scripts/random_rounds.py triage <round> P0|P1|P2|ignored|tool "what it was"`, a P0 or P1 after its fix.

## When to stop

The rounds have converged when, since the last P0 or P1 was fixed, **10 hours of rounds and 500 scenarios of everyday work**
have passed, and no failed round waits for its triage. `report` says so; its log (`build/random-rounds.csv`) stays on the
machine. P2 and ignored findings don't count: they never end, and nobody waits for them.

Then stop. Run rounds again after a larger change to the engine, before a release, or when a person reports a bug these
tools should have found, which first gets its task in `common_use.py`.
