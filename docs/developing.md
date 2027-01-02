# Developing and testing YCGrid itself

For work on the YCGrid repository. Building an app on YCGrid is the skill's job
([SKILL.md](../skill/ycgrid-python/SKILL.md)); the rules are in [AGENTS.md](../AGENTS.md), the mistakes to avoid in
[pitfalls.md](pitfalls.md).

## Where things are

| Path | What |
|---|---|
| `apps/ycgrid/` | the program: UI (ImGui), commands, dialogs, the bridge to Python (`python_bridge*.cpp`; some requests are handled beside their UI: `errors.*` in `error_log.cpp`, `plot.*` in `figures_ui.cpp`) |
| `src/` | `core`, `model`, `engine` (document, calculation, undo), `formula`, `io` (`.ycg`, `.xlsx`, `.csv`), `render`, `ui`, `app` (file associations) |
| `python/yc/` | the Python package (`excel` is the object model); `python/yc/mcp/` the MCP server |
| `mcp/tools.json` | the source of the MCP tools; `mcp/gen_tools_doc.py` writes the skill's `mcp-tools.md` |
| `schema/` | `commands.yaml` (each UI command's Python entry point), `model_fields.yaml` (what keeps each saved field right), `excel_parity.toml` (Excel's members: YCGrid's, a gap, or not planned) |
| `i18n/zh-TW.json` | the UI translations; `src/core/i18n_zh.inc` is generated |
| `tests/unit/`, `tests/fuzz/`, `python/tests/` | Catch2 tests, the in-process fuzzer and its corpus, Python tests (most drive a hidden YCGrid) |
| `scripts/`, `tools/` | build, packaging, checks; the README's pictures |

## Build

- `scripts\build.cmd release /silent` (or `debug`) checks the versions in `third_party\deps.lock`, builds, runs the
  Catch2 tests (`build\<preset>\tests\yc_unit_tests.exe`, which takes a test name or `[tag]`) and stages
  `dist_release` / `dist_debug`. Don't call cmake or ninja yourself.
- `scripts\build.cmd asan [/notest]` is the release build with AddressSanitizer, in `build\msvc-asan` and `dist_asan`: a read
  or a write outside memory stops it with a report. `scripts\asan_check.py` runs the unit tests and the fuzzers in it.
- `build_release.cmd` at the root is the same build for a double-click. `scripts\make_sln.cmd [/open]` makes a Visual
  Studio solution, `scripts\package.cmd [--with-python]` the release zip, `scripts\build_wheel.cmd` the wheel,
  `scripts\setup_runtime.cmd` installs the portable Python.

## What a change brings with it

| Change | Comes with |
|---|---|
| engine, formula or file behavior | a Catch2 test in `tests/unit/` |
| a Python member | a Python test and its entry in the skill's `object-model.md` (`yc_api_lookup` reads it); an Excel member also leaves the gaps in `schema/excel_parity.toml` |
| a UI command | its line in `schema/commands.yaml` (`check_commands.py --write`), a check of its result in `scripts/feature_sections.py`, its texts translated |
| saved state | a new integer key or chunk, a round-trip test, its line in `schema/model_fields.yaml` |
| a text or rectangle that names cells | `src/model/ref_texts.h`, a slot in `tests/unit/test_ref_registry.cpp` |

Generated files are regenerated, never edited: the skill's `mcp-tools.md` (`python mcp\gen_tools_doc.py`) and
`ui-coverage.md` (`check_commands.py --write`), `docs/excel-object-model.md` (`check_excel_parity.py --write`).

## Tests

```bat
cd python
..\dist_release\runtime\python\python.exe -E -s -m unittest tests.test_core tests.test_live.UserFlowTest
```

- Without a running YCGrid (also run on GitHub): `test_core`, `test_mcp`, `test_data`, `test_plot`, `test_analysis`,
  `test_pure`, `test_example_lib`.
- `test_live*` drive a hidden YCGrid as a person does; `test_parity_*` and `test_round*` hold Excel's behavior by area;
  `test_excel_*` replay results measured in Excel (`tests/data`). A known difference there stays unless it is a P0 / P1.
  A date typed without its year is in the year the replay runs in: compare with `scripts\measured_year.py`.
- `scripts\check_parallel.py [--quick | --chaos] [--only name,...] [--list]` runs the slow jobs side by side, each with
  its own YCGrid and TEMP folder; logs in `%TEMP%\yc_check_<job>.txt`. New test modules are found by themselves.
- `scripts\check_all.cmd` is everything: the build, the static checks, `check_parallel.py`, the chaos seeds on the debug
  build. `/quick` stops after the Python tests.

## The checks one by one

| Script | Does |
|---|---|
| `common_use.py` | everyday work on realistic workbooks, every value checked ([random-testing.md](random-testing.md)) |
| `everyday_speed.py` | times everyday operations on a table and a list of 300,000 rows: 5 s at most, no frame over 1 s; `--cores 4` as on a laptop |
| `shape_check.py [--rows 1,2,3000,300000] [--shapes zeros,same] [--only 3D,Pie]` | every kind of chart (54), sparkline and picture in a cell from a column of each of 14 awkward shapes of data (zeros, one value, nothing, text, errors, huge, tiny, a spike...) at each length: YCGrid answers within 5 s, no frame over 150 ms, no ImGui check (20 minutes; 5 without the 300,000 rows). After a change to how a chart, a sparkline or a conditional format is laid out or drawn; a new kind is tried without a line here |
| `macro_speed.py [--only Delete,Sort] [--state plain,filtered,table,filtered-table]` | 68 calls of the object model that macros are made of, each on a 300,000-row list as it stands, with a filter on, as a table and as a filtered table: 3 s at most (a call the object model refuses or doesn't have is listed, not failed). After a change to a request of the bridge that takes a range, and for a new one: a line in its `calls` |
| `command_speed.py [--shape table] [--where list,block] [--filtered] [--accept] [--only Sort,...] [--shard k/n]` | every command (one of each family, 885) run as its button runs it on a 300,000-row list or table, with a cell, a column, the whole list, 200 rows of it, whole rows and whole columns selected, and taken back with Undo: 3 s at most for either (`--accept`: Enter in the dialog it opens; `--filtered`: on the rows a filter shows; `--kept`: what its Undo leaves changed). Four `--shard k/4` side by side take 4 minutes for three selections. After a new command, and after a change to what a command does with its selection |
| `frame_cost.py [--only state,...] [--against EXE]` | what a frame costs with a 300,000-row list in each of 39 states (filtered, hidden rows, frozen, grouped, page views, 100,000 selected areas, a dialog, menu or pane open over it...), while it stands still, scrolls, moves by the keys and takes typing: 8 ms a frame at most (170 s; run alone, frames are timed; `--shots folder` keeps a picture of each state). After a change to what the grid, the status bar, a view or a dialog's list draws; a new kind of thing a sheet can hold, or a new list in a dialog, gets a state in it |
| `formula_growth.py [--against EXE]` | every function that reads a list, filled down 3,000 and 12,000 rows: which take the square of the rows. A new function fails it until it says how it reads a list (`FORMULAS` or `VALUES`). `--against`: the same answers as an older program's |
| `random_rounds.py run / report` | rounds of the random tools with fresh seeds, and whether they still find P0 / P1 |
| `yc_doc_fuzz.exe` (`build\msvc-release\tests`) | the Document in-process: Undo / Redo exact, save and open equal; `--clip`: a copy read from the bytes another window gets pastes as the copy itself. `--replay FILE --minimize` cuts a failing stream down, `--every-step`, `--verbose` |
| `yc_open_fuzz.exe FILES...` (`build\msvc-release\tests`) | damaged copies of workbook files (`.ycg` with its checksums made right, `.xlsx`, `.csv`): an error or a workbook, never a crash, a hang or all the memory. `--seed S --only I` does one change again |
| `yc_input_fuzz.exe` | any text typed into a cell, given to the functions that read text, as a number format, as a line of a file: a value, a text or an error, never a crash or a hang; what the cells hold comes back from a save |
| `asan_check.py [--only unit,doc_fuzz,open_fuzz,input_fuzz,live]` | the unit tests and the three fuzzers in the AddressSanitizer build, and with `live` the Python tests against `dist_asan\ycgrid.exe`: after a change to how memory is held, and before a release |
| `leak_check.py [--times 300] [--only chart]` | each everyday operation done and taken back hundreds of times in one YCGrid: memory, handles, threads, GDI objects that still go up over the second half are a leak (a deleted chart kept the list it had read) |
| `chaos.py --seed N --minutes M [--station]` | a hurried person at random; seeds that found something are in `chaos_seeds.txt`. `--station`: on a window station of its own, where what floats outside the main window is a real window (elsewhere a hidden YCGrid draws all in one window) |
| `basics.py [--states ..] [--ops ..] [--only state:op] [--sequences N]` | every basic operation in every state: Undo and Redo exact, nothing left open |
| `calc_fuzz.py`, `formula_fuzz.py`, `gaps_fuzz.py`, `request_fuzz.py` | recalculation against a full one; formulas and object-model members against answers worked out in Python; bad requests |
| `feature_check.py [--only section]` | every command clicked where a person finds it, and its result |
| `ui_sweep.py [commands] [dialogs] [examples]` | every command (none leaves the keyboard in a pane that takes no typing), every dialog with Enter and Escape and opened again (its box's text selected, nothing that was ticked and cancelled still ticked), every example screen (opened, and closed with File > Close while it runs) |
| `trader_session.py`, `scale_sweep.py [--dense \| --wide]` | a day's work, timed; every command on 300,000 rows (`--dense`), on a wide list with a cell left in the last row (`--wide`) or the whole sheet |
| `check_commands.py`, `check_boundary.py`, `check_lessons.py`, `check_model_fields.py`, `check_excel_parity.py`, `i18n_build.py check` | the static checks |
| `measure_excel_functions.py [--measure] [--write] [--check]` | a few everyday calls of every function against values measured in Excel (`tests/data/excel_function_values.json`, replayed by the unit tests). `--check`: a function with no measured value fails until it has cases there |
| `xlsx_from_others.py [--packages DIR]` | workbooks as other programs write them (Java's zip, the Open XML SDK's prefixes, strings with `_x000D_`, rows without numbers; with `--packages`, openpyxl, XlsxWriter and pandas): every cell compared |
| `excel_opens_copy.py [--only books,codes,formulas,from_excel]` | YCGrid and Excel itself, each on the other's files (needs Excel; a hidden one of the script's own): the copies saved as `.xlsx` open in Excel (workbooks with one kind of thing each, 1,850 number format codes), their formulas recalculated by Excel give the same values, and workbooks Excel makes (one that reads another workbook, one in the Strict Open XML format) show the same in YCGrid. Excel refuses a whole workbook for one thing its reader doesn't take: after a change to what a copy holds or to what is read of an `.xlsx`, and before a release |
| `clipboard_check.py [--only between,large,others,busy] [--rows N]` | Windows' clipboard as two YCGrid windows and other programs use it, in a window station of the script's own (`own_station.py`: its clipboard isn't the person's, and the hidden YCGrids started there use it): a list copied in one window and pasted in another holds what the copied cells hold, with formulas and formats; 300,000 rows go across without a window standing still; the text given to and taken from other programs; a program that holds the clipboard. After a change to copying, pasting or the clipboard |
| `window_day.py [--only minimized,sizes,device,floating,panes,asked,settings]` | what Windows does to the window during a day, on a desktop nobody sees (`own_station.py`): minimized while a script works with it, restored, maximized, made small, its display device taken away (`debug.device_lost`), a dialog that doesn't fit in it (a window of its own there, as on a person's desk), a side pane that is a window of its own (opened, the cells keep the keyboard). After each, YCGrid answers at once and draws what it drew. A window that isn't hidden, as a person's (a hidden one has nobody to ask): closed with changes it asks "Do you want to save?", and Yes writes the file; it follows Windows' double-click time and key repeat. After a change to the main loop, the device, a cache of textures, or what a close or a save asks |
| `typed_ahead.py [--only window,engine,pointer] [--seeds 1-12]` | keys and clicks as Windows sends them, posted to a hidden YCGrid: a script's steps take a frame each and wait for the engine, a person's don't. Lists typed while the window is busy (several keys to a frame when it comes back), keys typed while a sort, a fill, a paste or an undo still runs, a press where the pointer has just arrived: the sheet is what the same keys leave when each waits for the one before. After a change to the main loop, the cell editor, or what a command waits for |
| `coverage.cmd` | line coverage of the Catch2 tests |
| `key_diff.py`, `macro_diff.py`, `data_diff.py`, `excel_diff.py`, `enabled_diff.py`, `autosum_*.py`, `measure_*.py` | the same steps in a hidden Excel and in YCGrid. For a P0 / P1 question only: run at random they find rare differences nobody meets |

## When something goes wrong

- **A crash**: a hidden instance's dumps are in `%TEMP%\ycgrid-dumps` (a normal one's in `%LOCALAPPDATA%\ycgrid\logs`);
  `scripts\dump_stack.py <file.dmp>` prints the stack. Without a dump (fast-fail `0xC0000409`),
  `scripts\crash_stack.py <pid>` attaches to the hidden instance.
- **A freeze or a stutter**: `perf.stats` gives each frame's work (`frame_cpu_max_ms`; every frame's with `each`),
  `scripts\ui_sampler.py <pid>` names the functions (`--thread yc-engine` for the engine), `debug.engine` the index
  sizes. Every request to the window gives it a new snapshot: the frame after one makes again what is kept from a
  snapshot to the next, which a person's frames don't (`frame_cost.py` leaves those frames out).
- **An ImGui check**: `ui.state()`'s `imgui_asserts`, `imgui_assert_last`, `imgui_assert_stack`
  (`dump_stack.py --offsets`). A debug build stops on the first one.
- **What changed**: `conn.request("debug.dump")` before and after a step.

## Pictures in the repository

`tools/make_readme_shots.py` and `tools/make_readme_gif.py` (needs Pillow) make the README's pictures in both languages;
run them again after a change to YCGrid's look. A picture must not show a user name or a personal path: look at each
one before committing it.
