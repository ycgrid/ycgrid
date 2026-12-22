# YCGrid development rules (for AI agents and contributors)

YCGrid is an Excel-like spreadsheet front end in C++ (Dear ImGui + ImPlot) controlled by Python. The main specification
is [docs/YCGRID_PLAN.md](docs/YCGRID_PLAN.md); design decisions that deviate from it are recorded as ADRs in
[docs/adr/](docs/adr/). Global settings are described in [docs/settings.md](docs/settings.md). People new to the project
start with [CONTRIBUTING.md](CONTRIBUTING.md); this file holds the rules in full and the lessons learned from bugs.

## Language

- Talk to the person you work with in the language they use with you.
- **Everything in the repository is English**: code, comments, identifiers, string literals, samples, templates, scripts,
  docs, MCP tool descriptions, skill docs and commit messages, so people anywhere can read and contribute.
- Chinese appears only in `i18n/zh-TW.json` (the UI translation table; `src/core/i18n_zh.inc` is generated from it with
  octal escapes), in `README.zh-TW.md` (the Traditional Chinese README, kept in step with `README.md`), in tests that
  check CJK behavior, and as escaped functional data (`\u...` / octal), e.g. Chinese date tokens.
- UI text is written as `TR("English")` / `TRW(L"English")`. After adding strings run
  `python scripts/i18n_build.py extract`, fill in `i18n/zh-TW.json`, then `python scripts/i18n_build.py build`;
  `python scripts/i18n_build.py check` must report 0 missing.

## Naming

The product is **YCGrid** (ADR 0014). Every name follows from it in one of five forms; pick from this table, don't
invent a sixth:

| Form | Where | Examples |
|---|---|---|
| `YCGrid` | text people read: UI, window titles, dialogs, docs, README, registry display names, ProgID, folders under Documents, Win32 object names | `YCGrid.Workbook`, `Software\YCGrid`, `Local\YCGrid.Instance.*` |
| `ycgrid` | file, folder, package and pipe names | `ycgrid.exe`, `apps/ycgrid/`, pip `ycgrid`, `ycgrid.toml`, `\\.\pipe\ycgrid.<pid>`, `%LOCALAPPDATA%\ycgrid`, skill `ycgrid-python` |
| `YCGRID_` | environment variables | `YCGRID_EXE`, `YCGRID_PYTHON`, `YCGRID_PID` |
| `yc` / `Yc` / `YC` | the prefix of code identifiers | `import yc`, `namespace yc::`, `YC_NUM`, `ycDockRight`, `YcError`, MCP tools `yc_*`, CMake targets `yc_*`, the doc marker `[YC]` |
| files and protocol | extensions, binary tags, protocol | workbook `.ycg` (header `YCG1`, encrypted `YCGE`), recordings `.yctape`, control protocol YCP |

- No name contains `cel`, `xcel` or `Excel`. Describing compatibility ("works like Excel", Excel's object model names)
  is fine; naming the product, a file type, a package or a logo after Excel is not.
- The brand is always one word, `YCGrid`: never "YC Grid", and never `YC` alone as the brand (it reads as
  Y Combinator). The two-letter code prefix is not the brand.
- Never use the word "VBA" anywhere: Python takes the place of Excel's macro language, and its module is `yc.excel`.

## Git

- Work on a branch from `dev` and bring it in through a pull request to `dev`, never a direct push; `main` holds the
  released versions and moves only through a pull request from `dev`. Every step (branch names, the pull request,
  waiting for CI, merging with a merge commit, the release) is in [docs/git-workflow.md](docs/git-workflow.md).
- Don't push, open a pull request or merge unless asked.
- Commit messages are English: a first line saying what changes for the user, then the details when they help. No
  `Co-Authored-By` trailer or any other AI-agent attribution.
- Every source file of YCGrid's own (C++, Python, `.cmd`, CMake) starts with `SPDX-License-Identifier: Apache-2.0`
  in a comment (in a `.cmd`, `rem` on line 3, after `chcp`); `check_boundary.py` fails without it. A generated file
  says "generated" in its first lines instead, and its generator doesn't write the line.

## Design rules

- **Excel parity converges.** Before listing how YCGrid differs from Excel, read "Kept on purpose" and "Not planned" in
  [docs/excel-parity-backlog.md](docs/excel-parity-backlog.md) and don't propose those again. What matters is Excel's
  habits and interface where people work every day (keys, KeyTips, menus, ribbon, dialogs) and basic features without
  bugs; a feature few traders or researchers need is added to "Not planned" with its reason instead of being built.
- **Building blocks only.** YCGrid ships low-level APIs and capabilities, never ready-made features on top of them.
  YCGrid is the UI and its speed, not the trading system: market data feed handlers, bar builders, simulators and
  backtesters, order managers, risk managers, positions and P&L are the developer's code and never part of `yc`
  (ADR 0015; `check_lessons.py`'s `trading-code`), since no one version fits every market (0.001 BTC or whole lots,
  open / close positions, order types, fees). Chart widgets that bundle trading logic, journals, desks, screens,
  scanners and the like are left to developers too, who build them from the blocks. A block belongs in YCGrid
  only when developers can't build it well themselves: it needs the C++ side (rendering, data paths, the engine), or
  speed, or stability that Python on top can't give. Every block must be fast and stable, and proven by tests and by
  an example that composes it into what a developer would build. When a request asks for a feature, provide the
  blocks it needs and show the composition in an example, not in the library. Examples are project folders in
  `examples/<name>` (its `.ycg`, a `main.py` whose `Workbook_Open` builds the screen, `ycgrid.toml`), listed in
  `examples/README.md`, with the code several share in `examples/lib` (`[python] paths`); never a package of `yc`
  or a gallery in the UI.
- **Anything the Excel UI can do, Python can do**: every feature is reachable from the UI through the
  `CommandRegistry` (ribbon, context menus, shortcuts), from Python with Excel's names, and from the MCP tools where
  one exists. A new UI command gets its Python entry point in `schema/commands.yaml`; `scripts/check_commands.py
  --write` checks the coverage (also run by `tests.test_core`) and regenerates
  `skill/ycgrid-python/references/ui-coverage.md`. New Python members are documented in
  `skill/ycgrid-python/references/object-model.md`.
- **Excel's object model is accounted for member by member**: every member Excel 16's type library lists for the
  objects in `schema/excel_parity.toml` (`tests/data/excel_object_model.json`, measured from EXCEL.EXE by
  `scripts/measure_excel_object_model.py`) is YCGrid's, not planned with its reason, or an open gap with its priority.
  `scripts/check_excel_parity.py` (run by `tests.test_core` and check_all) fails on a member in none of them and on a
  listed one YCGrid now has, so a new Python member takes its line off the gaps; `--write` regenerates the gap list,
  `docs/excel-object-model.md`. A missing Excel setting a person finds (Show page breaks) was in no check before: a new
  object a feature adds gets its line in `[objects]`, and its members are measured, not guessed.
- `.ycg` files stay backward compatible (hard rule 21): new saved state goes into new integer-keyed fields or new chunks
  (`preserve_if_unknown`), with a save / load round-trip test.
- Build and packaging details, version pinning (ImGui / ImPlot submodules, `third_party/deps.lock`) and the hard rules
  are in the PLAN; read §0 before larger changes.

## Building and testing

- Build only with `scripts\build.cmd release /silent` (or `debug`); `build_release.cmd` at the root is the same release
  build for a person (a double-click: it sets up the portable Python when missing and opens `dist_release`). It configures with the deps.lock version checks,
  builds, runs the Catch2 unit tests and stages `dist_release` / `dist_debug`.
- Python tests are the modules in `python/tests/`. Run one in `python\` with the bundled Python:
  `..\dist_release\runtime\python\python.exe -E -s -m unittest tests.test_core`. Those that need no running YCGrid
  (`test_core`, `test_mcp`, `test_data`, `test_plot`, `test_analysis`, `test_pure`, `test_example_lib`) also run on GitHub for every push and pull request.
- New engine or formula behavior gets Catch2 tests in `tests/unit/`; new Python client members get Python tests.
- Coverage: `scripts\coverage.cmd` (debug) runs the Catch2 tests under OpenCppCoverage and prints the per-directory
  line coverage with the least covered files of `src` (`build\coverage\debug\index.html` has every line); the
  `apps/ycgrid` UI has no unit tests and is covered by the live checks only. Python: `coverage` isn't bundled;
  install it to a folder (`pip install coverage --target <dir>`), then `PYTHONPATH=<dir>` and the bundled Python
  with `-s` (not `-E`): `-m coverage run --source=yc -m unittest tests.<module>`, one process per module (every
  module imported into one process stacks `tests\..` onto the exe path past 260 characters).
- Checks against a running YCGrid without a window: `yc.launch(hidden=True)`, `yc.ui.state()`, `yc.ui.screenshot()`.
  Verify UI changes in the running app with its own screenshots (`ycgrid.exe --screenshot`, or `ui.screenshot` over
  YCP). Never capture the user's screen.
- Use the UI the way a trader or researcher does before calling a feature done: keys, clicks, drags and dialogs in a
  hidden instance (`skill/ycgrid-python/references/testing.md`), and read the screenshots. After UI changes run
  `scripts\ui_sweep.py` (every command, every dialog with Enter / Escape, every example screen) with the bundled Python.
- **Basic operations come first, in every state.** Most bugs people meet are a basic operation in a state nobody
  tried it in (typing after read-only mode came on mid-edit, Undo after a paste into a filter). `scripts\basics.py`
  runs every basic operation (typing, F2, Enter / Tab / arrows, Delete, copy / cut / paste, Undo / Redo, fill, insert /
  delete, formats, merge, sort, the context menu, the fill handle, drags) in every state a person reaches (editing,
  pointing, ranges and whole rows, merged cells, a filter, frozen panes, protection, read-only mode, read-only mode
  switched on during an edit, grouped sheets, copy / cut mode, a table, a spill, an array, a shape selected, Page
  Layout, zoom, a value in the sheet's last cell) and checks what every operation must keep: no message Excel wouldn't show (`ALLOWED`, each with its
  reason), Undo gives back exactly what was there and Redo exactly what the operation made (`debug.dump`, from
  `io::ContentDump`), no change without an Undo step, read-only mode changes nothing, two Escapes leave no editor,
  dialog or menu, no ImGui check fails. `python/tests/test_excel_basics.py` replays 1,699 operations measured in Excel
  (`tests/data/excel_basics_measured.json`, cases in `scripts/excel_basics_cases.py`, measured by
  `scripts\measure_excel_basics.py`) and compares every cell's formula, value and format; `KNOWN_DIFFERENCES` there
  only shrinks.
  The matrix and its random sequences run in English and in the Traditional Chinese UI (`--lang zh-TW`, the messages
  read back into English through i18n/zh-TW.json), since that is the UI people use.
  `--commands` runs every command of the Home tab (`tab` in `ui.commands()`, from the ribbon itself) in the basic
  states: a command added to Home is tried without a line in basics.py; `--tab others` does the same for every other
  tab (job `basics_tabs`), one of each numbered family (Paper9, InsertShape12, InsertFn_SUM) and without what
  leaves the session, prints or writes files.
- **A bug in a basic operation is fixed so it stays fixed**: (1) make it a case first: the state it needed in
  `basics.py`'s `STATES`, the operation in `OPS`, a sequence (`--sequence state:op,op`, cut down to the steps that
  still fail), or a measured case in `excel_basics_cases.py`; (2) watch the case
  fail; (3) fix the cause where every path meets (the Document, not one key's handler); (4) run the whole matrix and
  the replay (`check_parallel.py --only basics:0/6,...,basics:5/6,python:test_excel_basics`): a fix for one state that
  breaks another is what this catches; (5) a lesson line below when the mistake could happen elsewhere. A new mode, a
  new kind of selection or a new place a person can be adds its state to `STATES`; a new basic operation adds itself to
  `OPS`; a message added to `ALLOWED` names the Excel behavior it matches.
- **A long list is a state too**: `scripts\scale_sweep.py --dense` runs one command of each family over 300,000 rows (a
  cell, the list, a column, a filter showing every third row) and fails a step over 3 s. Its first run found the charts,
  Subtotal and the duplicates rule (feature walks f37-40 to f37-42); run it after a change to what a command does over a
  list.
- **The sheet's limits are a state too**: `scripts\scale_sweep.py` runs every command over the whole sheet, whole
  columns, whole rows and B2:XFD1048576 (a value in the last cell), accepts its dialog, undoes it, and fails a step
  over 10 s; run it after a change to what a command does over a selection (it takes hours: `--only REGEX`). The
  freezes of borders, Merge, Fill Right and a format of the whole sheet were each one such step found late by random
  rounds.
- **Every feature is checked by its result, not only for not crashing**: `scripts\feature_check.py` clicks each command
  where the user finds it (tab, menu, submenu, gallery, dialog button, status bar chip) and checks what it did (cells,
  formats, files, windows, a recording that replays). A new command or feature gets its check in
  `scripts\feature_sections.py` with it; the run fails while any registered command has none.
- **Before every commit: `scripts\check_all.cmd`** (`/quick` for build, unit and Python tests, translations, command
  coverage, boundary, model fields and lessons only). The full run adds ui_sweep, feature_check, `scripts\trader_session.py` (a trader's and a
  researcher's day, timed: frozen screens, lost clicks) and a replay of `scripts\chaos_seeds.txt` on the debug build. A
  fix is done when it has a test that fails without it, and every check still passes: a fix that breaks something else
  is not a fix. A problem found by `scripts\chaos.py` adds its seed to `chaos_seeds.txt`.
- The slow checks run side by side: `scripts\check_parallel.py` (called by `check_all.cmd`) runs the Python test
  modules (test_live per class), feature_check in shards (`--shard K/N`, then one coverage check), ui_sweep and the
  fuzzers at once, each in its own process, hidden YCGrid and TEMP folder, then the timed trader_session alone.
  `--only python:test_live.UserFlowTest,feature` runs part of it; each job's log is `%TEMP%\yc_check_<job>.txt`.
  A new test module or test class is picked up by itself; tests must not depend on other tests or on shared files.
- Don't run the full check after every small change: finish the round of changes (with their tests), then run
  `check_all.cmd` once. While working, run only the tests of what you touched.
- **Random testing is a process with a stopping rule** ([docs/random-testing.md](docs/random-testing.md)): rounds are
  run with `scripts\random_rounds.py run` and logged in `docs/random-runs.csv`, every finding gets a line in
  `docs/random-findings.csv` (real or the tool's own, its severity, open or fixed), and `random_rounds.py report`
  draws the curve. **While it reports "not converged" (20 hours of rounds since the last real finding, none open), no
  new features**: fix the findings and close their classes. The fastest tool is `yc_doc_fuzz` (the Document
  in-process): `--replay FILE --minimize` cuts a failing stream down, the fix gets its case in
  `tests/unit/test_fuzz_found.cpp`, and the stream goes into `tests/fuzz/corpus/` (check_all replays it).
- **A bug is closed by closing its class.** Before calling a fix done, ask what else has its shape and make a check
  that fails for all of it, as these do: every reference kind against every operation (`model/ref_texts.h`,
  `test_ref_registry.cpp`), every model field saved or followed (`schema/model_fields.yaml`,
  `scripts/check_model_fields.py`, `test_model_roundtrip.cpp`), one table for what a write's source means
  (`engine::PolicyFor`), and the lessons below a pattern can catch (`scripts/check_lessons.py`, with
  `// lesson-ok: <rule> <why>` where a line breaks one on purpose). A lesson that can become a check becomes one.
- Before a release: `scripts\check_boundary.py --history` (no credentials, internal addresses or private files in the
  tree or in any commit of `main` / `dev`), and the release's entry at the top of `CHANGELOG.md`. Every step of a
  release (the version in five files, the zip and wheel with their SHA-256, the tag; nothing goes to PyPI) is in
  [docs/releasing.md](docs/releasing.md).
- A feature check uses every control a person uses in the window, not only the one that gets the result: Insert
  Symbol's check typed a code and pressed Insert, and a click on a character, the way people pick one, crashed
  (its code box called itself, chaos seed 5094). A debug build's failed CRT check writes an `assert` dump too.
- A crash dump is written by the watchdog's own thread (`yc-dump-writer`), never by the thread that crashed:
  MiniDumpWriteDump from the faulting thread left an empty file in chaos round 5093. `debug.crash` (a hidden
  instance only) checks it (`test_live.CrashDumpTest`).
- A crash without a dump (fast-fail, `0xC0000409`): the Application event log has the offset; a debugger attached to
  the hidden instance (`scripts\crash_stack.py <pid>`: dbghelp `StackWalk64` with `dist_*\ycgrid.pdb`) gives the stack.
  A dump (crash, hang, a debug build's assert or abort) reads without a debugger installed: `scripts\dump_stack.py
  <file.dmp>` walks it with the same pdb. A random round's dumps are in its own TEMP folder, deleted with the round:
  replay the seed with TEMP / TMP set to a folder that exists (a missing one was a crash of its own).
- A stutter or a freeze: `scripts\ui_sampler.py <pid>` samples the hidden instance's UI thread and names the functions
  it spends its frames in (`--thread yc-engine` samples the engine); a frame waiting in `Engine::Call` is behind the
  engine, so sample the engine next. `perf.stats` gives each frame's work (`frame_cpu_max_ms`), and
  `scripts\trader_session.py`'s big workbook times a million rows step by step. `debug.engine` gives the engine's
  index sizes (formula cells, dependencies live and stale, pending, spills): read them before and after the slow step,
  and against a fresh open of a copy saved just before it (`SaveCopyAs`). A chaos step that took 17.5 s was a
  Ctrl+Enter over four whole columns (four million formulas, from 127; Excel 16 took over five minutes, measured),
  not a stuck index: the click meant for I40 had closed a ribbon menu and the selection stayed.

## Scripts

- Build, packaging and installation scripts are `.cmd` only, never PowerShell `.ps1`.
- `.cmd` files: UTF-8 without BOM, CRLF line endings, `chcp 65001 >nul` on the second line, errors checked with
  `if not "!errorlevel!"=="0"` (linkers can return -1). See PLAN §13.16.

## Safety

- Don't close programs the user is running (for example `dist_debug\ycgrid.exe`); wait until they exit.
- Don't write the registry (only `ycgrid.exe --install` does, for file associations) and don't touch the system Python.

## Lessons from bugs (keep adding)

Every bug fixed gets a test that fails without the fix, and, when the mistake could happen again elsewhere, one line
here, under its area, saying how to avoid it. Read the area before changing it.

### Tests and checks

- UI tests: the mouse stays where the last step left it, and a menu opened by keyboard under it lights the item
  under the mouse. Park the mouse (`m:2,2`) before keyboard menu steps, and at the end of a test that drags.
- A check that resets the sheet between commands (ui_sweep's `sample`) undoes what a command may have done to it
  first: Hide Sheet left sheet 1 hidden, and `Activate` of a hidden sheet activates its nearest visible neighbour
  (right, else left; Excel 16, measured 2026-12-10, feature walk f9-7: "does nothing", measured with the right
  neighbour already active, held for that layout only; `Select` raises), so the sheet never came back; and it keeps
  the shapes
  and charts commands insert from piling up (every frame draws them all: the sweep slowed to seconds a command and ran
  past its 60 minutes).
- A check of the undo list counts on what fills it: Python's writes drop only the steps undone with their whole
  version, so the list reaches its 100 steps, where a new step drops the oldest and the depth stays (calc_fuzz seed
  3028 reported a typed cell as no step). At the limit the depth can't tell whether an action made a step: read
  `ui.state()["undo"]["made"]` (`Document::StepsMade`), or a sort that made none was "undone" by taking back the
  typing before it (seed 3130).
  doc_fuzz read the depth too: a Remove Duplicates over a table as large as the sheet made its step, the undo budget
  dropped the eight before it and the depth fell, read as a change without a step (seed 24032800017).
- A cache asked on every call of a formula is free on its hot path: `CompileFormat` took one mutex and made a string
  at every TEXT, and a calculation wave of 160,000 TEXT formulas spent most of its time waiting there (a per-thread
  last entry and a shared lock now; chaos seed 5043). Sample the engine (`ui_sampler.py --thread yc-engine`) before
  calling a slow step the workload's.
- Random runs given a time (`yc_doc_fuzz --seconds`) run as many cases as fit, from the seed up: runs side by side get
  seeds farther apart than one run's cases (about 18,000 in five minutes), or two of them run the same cases. A
  scenario tool draws each scenario from its own name and the seed (`gaps_fuzz`), so adding a scenario doesn't change
  what the old seeds replay; and two runs of a tool side by side are a test of their own (shared windows, files).
- A round of random testing tries what no round before it tried: a tool that derives many cases from one seed
  (basics' `--sequences N --seed S` runs S..S+N-1) is given seeds N apart (`random_rounds.py`), never consecutive
  ones. Given S, S+1, S+2, basics repeated 59 of its 60 sequences a round, and its hours counted toward convergence
  while they tried about one new sequence each.
- chaos runs the debug build for its asserts and the release build is what is timed: its time limits are 50 times
  wider on a debug build (`Chaos.slow_scale`), where a step of 3.6 s released took 412 s.
- A slow step means something only on a machine with CPU to spare: chaos counts a step that took too long only while
  the machine had idle CPU (`Chaos.busy_since`), since rounds beside a build reopened in 12.7 s that took 0.3 s alone.
  A frozen YCGrid spins one thread, under 10% of this machine, so a freeze still counts.
  And a step over a limit is timed in Excel before it is called slow: 3 million formulas that each read their own cell
  (=B1+1 filled over B:D) take YCGrid 18 s and Excel 16 19 s (basics seq822006, measured through `Range.Formula`).
- A floating ImGui window takes the mouse a few pixels outside its rectangle (its resize border): a UI test that
  grabs something beside one keeps clear of it by a margin, or the press resizes that window (chaos grabbed a docked
  tab 5 px above a floating window and reported the tab stuck).
- A test that passes alone but fails in its class depends on state another test left (mouse, selection, clipboard,
  an open popup): fix the dependency, don't reorder the tests.
- Unit tests share one process, and the engines' release thread (`ReleaseOnWorker`) frees what earlier tests'
  Documents dropped at any moment: a test that checks which pooled tile block comes back calls
  `engine::WaitForReleases()` and empties the pool first, or a tile freed in between is handed out instead (2% of
  runs, seen once on CI).
- A test run never takes the machine's memory: every random round runs inside a job object that limits each of its
  processes to 6 GB (`random_rounds.run_capped`; the YCGrid a script starts is in the job too), and a fuzzer started
  by hand gets such a limit too. Two `--wide` doc_fuzz rounds held 80 GB each, Windows ran out of memory and a YCGrid
  beside them died of an uncaught bad_alloc; the cause was one step (an array formula over the whole sheet, now
  refused past 20,000,000 cells), found by running the stream under the limit with `--verbose`, which names each
  operation before it runs.
- So does an Excel a probe starts (`macro_diff.py`'s `cap_memory`: a job of 6 GB): a random macro that wrote a formula
  over the whole sheet took 226 GB in it, Windows could start no process, and an example under test failed beside it.
- Stop every background check before starting another, and make sure no hidden `ycgrid.exe` is left: a second run
  competing for the CPU makes timing tests fail at random.
- UI tests never assume 4/3 pixels per point: a hidden instance may run at another screen scale; measure it from
  `ui.cell_rect` and `Range.Width`.
- A scripted click on a cell (`A:F2`) clicks only a cell the view shows: rows above the top of frozen panes can't be
  scrolled into view, the place worked out for F2 lay on the title bar's close button, and a chaos round closed
  YCGrid with it (seed 10166). It is skipped and noted in `ui.state()["key_trace"]`; `ui.cell_rect` still answers
  for measurements, so a test that clicks at a rect it read checks the rect is inside the window first.
- A hidden instance never asks Windows about the real mouse or keyboard: ImGui's Win32 backend calls WindowFromPoint
  at the cursor every frame, and on a desktop slow to answer it (the screen asleep at night) that took 500 ms, so
  every frame of every hidden instance did and trader_session reported frozen big workbooks. After its first frame
  it sets the window's size and time step itself (`HeadlessPlatformFrame`, main.cpp). Sample the UI thread
  (`ui_sampler.py`) before calling a slow frame YCGrid's: one spent in a system call is the system's.
- A hidden instance reads the user's settings.json: a personal UI choice (the ribbon's "Show tabs only") made tests fail
  on that machine only. Hidden instances start from what tests assume (the ribbon shown); add other such choices there.
- `Workbooks.Add()` in a test whose workbook holds data starts another YCGrid and the Python connection follows it: the
  later tests talk to the wrong instance. Test a new workbook in a hidden instance of its own (`YCGRID_SETTINGS` for
  its options), and reconnect (`yc.connect(target=...)`) after reading a second instance.
- Workbooks opened by scripts and every hidden instance follow `Application.AutomationSecurity` (Low: the project
  runs), a person's opens follow the Trust Center: a test of what a person sees (the Message Bar, Enable Content)
  launches with `yc.launch(..., automation_security=2)`, and code that starts the Python host for a folder goes through
  `StartPythonForWorkbook` / `trust::AllowProject`, never `StartHost` on the workbook's folder directly.
- When what Excel does is uncertain, measure it instead of guessing: a script can start a hidden Excel of its own
  through COM (PowerShell's `New-Object -ComObject Excel.Application` never attaches to one the user runs), write
  the inputs (`Range.Formula`), read `Value2`, `NumberFormat` and `Text`, close the workbook unsaved, release every
  COM object and quit that instance only (kill it by the process id of its own `Hwnd` if it stays). It reads with
  the machine's regional settings (Taiwan's: negatives as -$5, times as hh:mm, format codes in the UI language), so
  tell a regional choice from Excel's rule; YCGrid writes US Excel's codes. Typed formats guessed for months were
  wrong in three of four cases (`12.5%` got `0.0%`), and so were rules marked "as in Excel" without a measurement
  (`-0.4` in `0` shows `0`, not `-0`; `[DBNum1]` reads 12 with "one ten"): measure before writing "as Excel". A
  built-in format id (14, 20-22, 37-44) shows the region's own form while `NumberFormat` (en-US) reports US
  Excel's code: `m/d/yyyy` shows 2024/1/7 and `$#,##0_);($#,##0)` -$1 on Taiwan's Windows. Every such regional
  difference found is listed under "Regional settings, not differences" in docs/excel-parity-backlog.md: read it
  before reporting a difference, and add a new one there instead of changing YCGrid.
  NumberFormat is en-US only when the call says so: IDispatch with LCID 0 (macro_diff's invoke, comtypes' dynamic
  dispatch and its lazybind `_invoke`) reads and writes a Taiwan Excel's own codes (`G/...`, its built-ins), and
  `h:mm` set that way is a custom code there. The probes call in 0x409 (`en_us_dispatch` in data_diff.py and
  excel_diff.py, macro_diff's invoke); data_diff's 2,082 entry cases measured with LCID 0 turned 918 results round when
  measured again (feature walk f7-1). A probe of formats checks `NumberFormat` of a General cell reads `General`.
  In 0x409 the built-ins still act in the region's form (Increase Decimal on `#,##0_);(#,##0)` gives `#,##0.0;-#,##0.0`
  here): measured again, the 520 number-command cases with a time or date format were taken over only where the new
  result is YCGrid's (82), the rest left to their `known` marks.
- What Excel leaves in its cell editor (AutoSum's proposal) can't be read through COM, which refuses every call while
  a cell is edited: show the probe's own Excel (`Visible`, with the user's consent), run the command
  (`CommandBars.ExecuteMso`), read the formula bar through UI Automation (its TextPattern), then kill that Excel by
  its process id. A hidden Excel has no UI Automation tree (0 elements), and the formula bar's ValuePattern is empty:
  only `XLFormulaBarEditor`'s TextPattern gives the text.
- What a key does in Excel's cell editor and around it (typing, F2, F4, AutoSum, the keys that end an entry) is
  measured by posting the keys to the sheet window (`EXCEL7`) of a hidden Excel of the probe's own, then reading the
  cells through COM (`Application.Ready` is False while a cell is edited). Its ScreenTips, Formula AutoComplete list
  and Quick Analysis button are windows that show even when that Excel is hidden: turn them off for the run and put
  them back before it quits. Never send it Ctrl+C / X / V (Windows' clipboard is the user's), avoid entries that spill
  or make a circular reference (a callout or a modal state that eats later keys), warm it up on a new sheet (its first
  key with a modifier arrives without it), and type a percent cell one character a key (it lost the first one). Run
  the same keys in YCGrid three frames apart and one frame apart: a difference only at one frame is the editor's
  frame race, not a rule.
- A key with modifiers reaches a hidden Excel's sheet window (`EXCEL7`, found among `Application.Hwnd`'s child windows)
  when the probe attaches to its thread (`AttachThreadInput`), sets Ctrl / Shift in the shared keyboard state
  (`SetKeyboardState`), posts `WM_KEYDOWN` / `WM_KEYUP` and puts the state back. In PowerShell set
  `Application.CutCopyMode = False` by late binding (`InvokeMember`): the interop type refuses False and 0. Measuring a
  paste uses Windows' clipboard: ask the user first. Alt goes in the state too (VK_MENU) with `WM_SYSKEYDOWN` /
  `WM_SYSKEYUP`; try a chord whose effect is known first (Alt+PgDn moves a screen right).
- Keys posted to one Excel case after case carry state from case to case that selecting a cell through COM doesn't
  reset: after a Tab, Enter goes back to the column the Tabs started from (every Enter of a key matrix landed in
  column A), and a key right after a hidden cell was selected is lost. A difference that only shows after other cases
  is measured again in a fresh Excel before it is called Excel's (2026-11-28: 18 of 32 differences were this).
  So does a sheet cleared between cases (`Cells.Clear`): Excel's used range keeps the cells earlier cases wrote, and
  what reads it (ListObjects.Add's xlGuess, Ctrl+End) answered for them. data_diff's tables were measured that way,
  a fix followed them and broke a measurement made on new sheets: a case that reads the used range gets a sheet of
  its own (`run_table`), and two measurements that disagree are measured again on a new sheet before either is kept.
  So do the heights rows keep: a case that left rows 1:6 taller (a font, then a merge: kept by Excel too) let each
  Subtotal after it insert rows of that height, and the block grew to 159 rows by the filter cases far down the same
  shard, which then tested blank rows (seed 930; `reset` deletes rows 1:1000 as it deletes A:J). A difference that
  appears only in the full replay is found by printing what each case leaves (`wb.info`'s `used`) case by case.
  YCGrid's side keeps state too: a case that grew the sheet past 1,048,576 rows left it at 2,097,152 after the clear,
  and End(xlDown) in later cases went past Excel's last row (reset sets `RowLimit` back); columns a command case hid
  sent End(xlToRight) to XFD once the replay ran in shards, in another order than measured (reset unhides them). A case that passes alone and
  fails in the replay is such state: run the replay from the start up to it before marking it known. So do the widths
  a format widened (Increase Decimal on General reads what its column shows): one case replayed three times gave 6, 8
  and 9 decimals, and 181 of 1,351 measured cases changed once reset deleted the columns (data_diff seed 926). A case
  run twice in a row is the quickest test for such state.
  Some of it survives a new sheet: `Range.DataSeries` run case after case wrote #NUM! now and then into a series'
  second cell (5, 5 by 1 gave 5, #NUM!, 7), on the shared sheet and on sheets of their own alike, never in an Excel
  of its own (data_diff seed 910: 5 of 9 differences; written into the fixture, they were Excel's "results"). A
  difference that looks like noise is measured again in a fresh Excel (`--queries` with that case alone).
- A hidden Excel's menus and dialogs are windows of their own (`NetUIToolWindow` for the filter menu, `NUIDialog`
  for Sort, Remove Duplicates, the highlight rules) and are in UI Automation, though the sheet isn't: each entry's
  `AccessKey` is Excel's letter (the filter menu's S, O, T, C, I, F; Number Filters' E, N, G, O, L, Q, W, T, A, O, F),
  a submenu opens through `ExpandCollapsePattern.Expand`, and a dialog's OK or Cancel through `InvokePattern` from a
  second thread (a job) while `CommandBars.ExecuteMso` waits for it; read the result through COM after. Its edit
  boxes give no text: press OK and read what the command made (`FormatConditions(1).Formula1`). Compare names by
  character codes ([char]0x78BA): a script file PowerShell 5.1 reads without a BOM loses its Chinese.
- A change to the number format engine must keep every case of tests/unit/excel_measured_formats.inc (TEXT of 159
  codes x 18 values measured in Excel 16): a fix for one code that breaks another fails the build. A test that
  disagrees with a measurement is wrong, not Excel: change it only after measuring, and say "measured" beside it.
- A change to the evaluator or to a function must keep every case of tests/unit/excel_measured_formulas.inc (8,554
  formulas measured in Excel 16, each set entered together over one grid, as on a person's sheet). The table is only
  ever regenerated from measurements, never edited to fit YCGrid; a formula that still differs is a `YC_SKIP` and
  its reason is in docs/excel-parity-backlog.md. A difference far behind the decimal point is written there, not
  chased: guessing Excel's order of operations takes days, and nobody at a sheet sees it.
- Some of Excel's methods keep the last call's settings for the arguments left out (Text to Columns' delimiters, Find's
  and Replace's LookAt, SearchOrder, MatchByte): a measured case gives every one, or it inherits the case before it
  (six Text to Columns cases split at semicolons they never asked for).
- Python's writes are calculated together, Excel calculates after each: a replay of Excel's steps whose difference
  goes away with a read between two steps (`Value`) is that, not the rule under test (rand3_112: a formula written
  just before the write that closed a cycle showed 0). `YC_BASICS_ONLY=<id>,<id>` replays only those cases of
  test_excel_basics, `YCGRID_EXE` an older build to tell a regression from a difference that was always there.
- Compare whole families of object-model calls with Excel, not one call at a time: `scripts\excel_diff.py` runs the
  same calls in its own hidden Excel and a hidden YCGrid, over ranges and states (several areas, one cell, a filtered
  list, a table, merged cells, a protected sheet, arrays) and lists what differs. Its first runs found 40-odd
  differences the random rounds, converged, never reached (a fill over a merged cell emptying it, a whole column's
  formula through a table writing "0", Validation.Add on a protected sheet): run it for every state a new feature adds.
- Macros are compared line by line: `scripts\macro_diff.py` runs the same lines (`Range(Selection, Selection.End(xlDown))`,
  named arguments, active objects) in Excel and YCGrid and compares the state after each, random sequences or a file of
  one's own. The first files of recorded lines found what no case by full addresses had: theme colors the wrong way
  round, a copied sheet without its frozen panes, borders moved by a sort, constants that didn't exist.
- A tool that writes a file of measured cases adds to it (`key_diff.py fixture`, `macro_diff.py keep`): written from
  one run's files only, the fixture of 4,009 key sequences became 122 and the commit said "added". Read a data file's
  diff stat before committing it.
- A probe types every character it is given or says it can't: key_diff posted `^` and `>` as nothing, `=A1^2` was measured
  as `=A12` and `=IF(B1>0,A1,0)` as `=IF(B10,A1,0)`, and both looked like rules of Excel's (2026-12-22). Read back what the
  probe typed (the cell's formula) beside the result of every new kind of entry.
- What was measured by macro lines is kept (`macro_diff.py keep`, replayed by `tests.test_excel_macros`). A probe's own bug
  looks like Excel's rule: VARIANTs copied into the argument array shared their strings, freed before the call, and
  `Replace("a", "q")` "changed nothing" in Excel, `AutoFilter` "ignored" Criteria2. A measurement that contradicts an older
  one is checked through another path before either is believed. So does a read that fails: Value2 of a whole range gave
  an array's #NAME? as a value comtypes couldn't convert, and key_diff recorded a message Excel never showed (seed 14301);
  a "dialog" a probe reports is reproduced through another read (cell by cell, `Formula`) before it is called Excel's.
  So is an error it reports: macro_diff passed Selection as comtypes' typed `POINTER(Range)`, and `Intersect(Selection,
  ...)` over the whole sheet raised an overflow that Excel's own call doesn't (seed 702; arguments go as plain IDispatch).
- A ribbon command is compared with Excel's own (`CommandBars.ExecuteMso`, `data_diff.py`'s `cmd` section): a few random
  commands over random selections in several states, every cell's formats read after. Its first 240 cases found fifteen
  differences in commands every person uses (Thick Outside Borders, Fill Up, Merge & Center on one cell, Center on an
  indent) that each had a test of its own saying it worked. A command that opens a dialog, or one Excel runs for
  minutes over whole columns (Merge Across), hangs the probe: `YC_DATA_DIFF_LOG=1` prints the case it waits in.
- A toggle run through `CommandBars.ExecuteMso` in a hidden Excel follows the ribbon's last drawn state, which nothing
  redraws there: a second Center keeps a cell centered, and Center over C2:C4 after a centered cell changes nothing
  (measured 2026-12-03). A toggle's result read that way isn't Excel's rule: measure a toggle by keys, or set the state
  through the object model, and trust ExecuteMso only for commands that aren't toggles.
- An operation is measured over many kinds of data, not over one list: `scripts\data_diff.py` runs fills, sorts, filters,
  charts, tables, copies and rules over random cells (numbers, texts, dates, percents, blanks, errors, formulas, merged
  cells) in Excel and YCGrid. Its first run found the row "AAPL, 10" filled down repeating 10 and a chart's series guessed
  wrong in 72% of the blocks, both behind hundreds of cases over one clean list. A rule behind a guess (headers, a chart's
  labels) is found by measuring every combination of a few kinds (n, t, d, blank) and fitting a model to all of it until
  nothing is left over; one that fits 90% is the wrong rule. `tests.test_excel_data` replays what was measured.
- How Excel draws something is read from a PDF (`Worksheet.ExportAsFixedFormat`) while its windows can't be captured (the
  screen off, a hidden Excel): alignment, overflow, fonts. Two places that answer the same question ask one function
  (a typed list's items were split in the bridge and in the rule engine, and the fix reached one).
- A probe script releases COM objects with `if ($null -ne $o)`: `$o -ne $null` on a Range makes PowerShell walk
  every cell (a whole column: Excel hung for two hours at 1 GB). Run each probe with a time limit, a progress log
  and `Start-Process ... WaitForExit`, write values a row or column at a time (one `object[,]` for a block ran out
  of memory), and read `Formula` / `NumberFormat` with the en-US culture (`InvokeMember(..., [CultureInfo]'en-US')`).
- A unit test with a time limit (the whole-sheet fills and row operations in `test_basics_dims.cpp`) guards against a
  freeze of minutes, not a second: give the limit through `Limit()` there, which allows a debug build three times
  the release limit and nothing under a debugger (`IsDebuggerPresent`: the coverage runner debugs the tests and ran
  one case for 152 s). A limit written for the release build failed the debug build and every coverage run.
- A message box (`ShowMessage`) never opens in a hidden instance (nobody could close it): it is recorded in the Errors
  window as a message, so a test of what a message says reads `ui.errors()` there; a question (`AskYesNo`) does open
  and is answered with Enter / Escape. `ui.state()["dialog_text"]` gives the open message's or question's text.
- GitHub's runners are English Windows, this machine is Chinese: what a test gets from the system language differs. `i18n::SetCurrent(ZhTW)` built no Chinese table where YCGrid had started in English, and a translation test passed here and failed only on CI. Run the unit tests with `YCGRID_LANG=en` (and `zh-TW`) to see both.
- Every unit test case starts in English (`test_listener.cpp`, a Catch2 listener): Catch2 runs the cases in random
  order, and on a Chinese Windows a case that read UI text ("Sum of Sales") passed only when a case that switched to
  English ran before it (one seed in a few failed). A case that wants Chinese switches to it, back after.
- A reader that keeps a view (`MsgReader(std::string_view)`) is never built from a temporary string: the test
  `MsgReader deep(std::string(...) + ...)` read freed memory, passed by luck for months, and failed only under the
  coverage runner (a debugger's heap fills freed memory). Keep the string in a local; the same goes for any
  `string_view` member.
- A hidden instance keeps a clipboard of its own, so tests never overwrite the user's: test a Copy by pasting into a
  cell (`k:c-V`) and reading the cell, never by reading Windows' clipboard.
- A modal dialog dims the sheet behind it: a screenshot check of a live preview under a dialog compares the cell with
  a cell without the preview, not with the plain color.
- Tests that send input to ImGui (`ui.input`) don't pass through `WM_NCHITTEST`: check what Windows is told about the
  title bar (`ui.state()["titlebar_clickable"]`).
- An Excel cursor ImGui has no shape for is a `render::GridCursor` value passed to `ImGui::SetMouseCursor` (main.cpp
  shows it); `ui.state()["cursor"]` names the last frame's cursor, so a test hovers and checks it.

- A read over a merged cell answers for the merged cell: `SpecialCells(xlCellTypeAllValidation)` gives a merged area
  whole when its first cell has a rule, though the rule is on that cell only (UnMerge shows `$A$1`). f9-51 read the
  first as every cell taking the rule, against a measurement of 2026-11-29 (feature walk f9-51): measure what a cell
  holds after UnMerge, and how a read reports it while merged, apart.
- A probe reads the cells it set: a layout written past the rows it reads (B10:C11 read through a grid of seven rows)
  comes back empty, which looks like Excel clearing it. A test written from such a reading said Merge clears the
  lines between merged cells, where Excel 16 gives every cell the first cell's right and bottom lines (measured
  2026-12-06): measure a rule in the cells the probe reads, and print what it wrote beside what it read. And it reads
  them where the operation left them: Remove All deleted four total rows above a group made by hand, f8-36 read row 21
  where nothing was left and wrote that Remove All clears every row group, where Excel 16 keeps those outside the list
  (macro_diff seed 610).
- A probe's own reads change Excel's state: reading `UsedRange` through COM resets Excel's last cell, so a probe that
  read it before Ctrl+Shift+L on a blank row inserted over a list measured "no filter", where the keys alone filter
  B2:E4 (key cases 3979, 3987, measured again 2026-12-20). A probe that reads anything between a person's keys measures
  them once more without the read before its result is believed.
- A measurement tells two rules apart only where they predict different results: Range.Sort over part of a table was
  measured descending by a column whose text header sorts first either way, and written down as "the header stays"
  (tblsort_one_col); sorted ascending, Excel 16 sorts the header in as a record (macro_diff seed 726). Before a
  measurement is written down as a rule, ask which other rule gives the same cells, and measure the case where they part.
- A value a cell holds is checked as the value, never written out and read back: the validation of a held 8:30
  went through its 15-digit General text, read back as another number, and Circle Invalid Data circled a time that
  is in its list (`ValidateInput`'s `held`).

### The UI item recorder

- `ui.items` must see what a person sees: when a control can't be found by its label (tabs), fix the recorder, not the
  test. A `Title###id` window keeps its first title as ImGui's name: report the title noted with `NoteWindowTitle`
  (the Format pane goes from "Format Data Series" to "Format Axis").
- It reports only what a person can see: a control scrolled or clipped out of view (a sheet tab past the tab bar's
  end) is left out, or a test clicks something hidden behind it, and one cut by its window's edge is reported by its
  visible part (both `ui.items` and the ribbon's `Seen`: the middle of a long menu's last, half shown entry was outside
  the menu). So is a docked window's tab in `ui.windows` (`tab`): a tab wider than its narrow node,
  reported whole, had its middle on the splitter beside it (chaos seed 5338). Keep what the user works on in view (the active sheet's tab), as Excel does.
- ImGui's `DockIsActive` reads false for the only window of a node in a floating dock group while it shows there with its tab: the recorder tells a docked window by `InDock` (screenshot_ui.cpp) and `ui.windows()` marks a group that floats over the sheets (`floating`). Missing from the list, a floating Clipboard group over the Error Log's tab let chaos double-click a tab nobody could see and report it stuck.
- ImGui's implicit Debug window gets its title bar at every frame and is hidden at the frame's end when nothing was
  drawn into it: the recorder lists its items only while it is written to (`WriteAccessed`), or tests see a
  Debug window nobody can.
- ImGui combo boxes report no label: every one goes through `ui::Combo` / `ui::BeginCombo` (yc_ui_items.h), which
  name it, so tests find it by its id as a person finds it by its place (`check_lessons.py`'s `combo-name`: noted one
  by one, most were nameless, Data Validation's Allow among them). A range box is also listed as `##rb.<key>`.
- `ui.items` also lists each id-only button by its bare id (every sheet tab's `##sheettab`, at the tab's place):
  find a control by its whole id (`"Data##sheettab"`), never by a suffix alone, or a test picks the nameless twin
  whenever the map's order puts it first.
- A number box with - and + buttons is reported as the box a person types in, without them (`NoteUiItem` in
  print_ui.cpp): reported whole, its middle fell on - once the UI's text grew to Excel's size, and a test's typed
  margin went nowhere. Tests find a control by its id (`ui.ribbon_items`, `ui.items`) and a cell by `ui.cell_rect`,
  never by a position or a text width written in pixels: three tests did, and the font change broke them.
- A control without visible text (the formula bar's Cancel / Enter / fx) gets an id-only label (`##fb_cancel`): a
  label "Cancel" there is found by tests (sorted top to bottom) before the open dialog's Cancel.

### ImGui

- A popup a flag keeps open ends when ImGui closes it (a click outside): the command search reopened its popup
  whenever it found it closed (`if (!IsPopupOpen) OpenPopup`), so a click outside closed it and opened it again in the
  same frame, and every later click and key went to it; only Escape got out, not even closing YCGrid (reported: the
  search box clicked, `/`, Backspace). Note that it was shown and drop the flag once it is closed
  (`check_lessons.py`'s `popup-reopen`).
- `BeginPopupEx` on a closed popup clears `SetNextWindowPos`; draw each popup right after the button that opens it.
  When items overlap, the one submitted first gets the mouse: submit small handles before big objects.
- A window that appears because of a click (a pane following the active cell) takes the focus and closes the popup
  that click opened: give it `ImGuiWindowFlags_NoFocusOnAppearing`.
- State shared between a command and a window (an armed range box, an open dialog) is keyed by a global id
  (`ImHashStr("chart.range")`), not by `ImGui::GetID`, whose value depends on the window drawing it.
- Read the current window with `ImGui::GetCurrentWindowRead()`: `GetCurrentWindow()` marks it written, and outside
  every window (a helper called before its dialog opens) that makes ImGui's implicit Debug window appear over the
  sheet and take its clicks and drags (half the UI tests failed).
- A window that fits its contents (`AlwaysAutoResize`) must not size anything from its own width (`TextWrapped`,
  `SetNextItemWidth(-1)`, `SameLine(GetContentRegionAvail().x ...)`): it measures itself narrower every frame and the
  user watches it shrink. Dialogs go through `BeginModal`, which keeps the width they opened at; other windows call
  `KeepOpenedWidth` / `NoteOpenedWidth`. `ui.state()["shrinking_windows"]` names any that still do (ui_sweep fails).
- A dialog given a width (`SetNextWindowSize(ImVec2(w, 0))` before `BeginModal` with `AlwaysAutoResize`) keeps exactly
  that width and only its height follows the contents, as Excel's dialogs: a fitted width took the longest sentence's
  and stretched every full-width box (Encrypt Document opened twice too wide). Pick `w` near Excel's dialog and wide
  enough for its widest table or fixed-width box: `ui.state()["clipped_windows"]` names a dialog that cuts off its
  contents (the Sort dialog's table did; ui_sweep and feature_check fail on it). A dialog whose contents change with a
  choice (Data Validation's Allow) keeps one height: pad the changing part to its tallest, measured from that part's
  top, never from the window's height (that grows the window frame after frame). A resizable dialog (`BeginDialog`)
  gets its height from its contents when it opens (`ImVec2(w, 0)`), with lists of a fixed height inside: a height
  guessed in pixels left empty space under the buttons. A part of it that appears later (Name Manager's Refers to
  and its question, Insert Function's description) keeps one height too, or the dialog scrolls and hides its
  buttons; `clipped_windows` names a resizable dialog that shows a scroll bar, and a dialog's page (`##page`)
  that does. A new check is run over every case it covers the day it is added: the page check came with a fix to
  Format Cells' Number page, its test opened that page only, and the Border page, which had always scrolled, failed
  two chaos seeds of the release check (`test_every_format_cells_page_fits_without_scrolling`). Review dialogs by their pictures:
  `YCGRID_DIALOG_SHOTS=<folder>` makes feature_check save one of every dialog it opens.
- A question or message box fits its contents and can't be resized (`BeginDialog(..., ImGuiWindowFlags_AlwaysAutoResize)`):
  one that opens while the mouse is down (a formula typo found when a fill-handle drag ended the entry) took the drag
  as a resize of its own edge and shrank to its title bar, unanswerable (chaos seed 9496).
- `SameLine(x)` inside `BeginGroup` counts from the group's start, not the window's: label / box rows that must line
  up are laid out without groups.
- A failed ImGui check (`IM_ASSERT`) only prints in a release build and stops a debug build: tests read
  `ui.state()["imgui_asserts"]` (ui_sweep fails a command or dialog that raises it), and `imgui_assert_last` /
  `imgui_assert_stack` say which check and from where (`scripts\dump_stack.py --offsets`): a hidden instance's stderr
  reaches no test. A check that fails one run in ten is a value read from freed or foreign memory until shown
  otherwise: find where the bad value was stored, not where it was drawn. Never move the cursor
  (`SetCursorScreenPos`) without submitting an item after it, also after the last entry of a menu or list.
- A text box given the keyboard with `SetKeyboardFocusHere` takes it a frame later and starts with its caret at 0, so
  keys sent right after it opens are lost or land at the start. The cell editor activates its box on the frame it
  opens (`NavActivateId` around `InputTextMultiline`) and, when ImGui's text state is its own from before, reloads
  it (`WantReloadUserBuf`, `ReloadSelectionStart` / `End`) with the caret it wants before the box reads the keys;
  otherwise it hides that one frame's keys. ImGui runs one callback a frame (Edit when the text changed, else
  Always): what Always applies waits for a frame without typing.
- `AddConcavePolyFilled` cuts the polygon into triangles at every call, and a long run of points on one line (an area
  chart's base and the empty cells along its top) made it take minutes a frame: a polygon a chart builds from data
  drops its collinear vertices (`DropCollinear`), and a chart that draws a mark a category draws at most 2,000 of
  them (`Thinned`), as the radar draws 720. So does a polygon a script plots (`yc.plot` polygon: a channel over 5,000
  bars took 160 ms a frame, 20,000 points froze the window; feature walk f14-4): its fill takes vertices half a pixel
  apart, at most 1,000, and its outline every point.
- `ImDrawList::AddRect` and `AddPolyline` take thickness before flags in this ImGui version (`rounding, thickness,
  flags`; `col, thickness, flags`): the other order is a deleted overload.
- The model's colors are ARGB and the draw list's ABGR: a model color reaches `Add*` / `PushStyleColor` through
  IM_COL32 of its channels (`Col32`, `ToCol`), never as it is (`check_lessons.py`'s `argb-draw`): the Sort dialog's
  Cell Color box showed a red fill as blue. And what draws into a box only paints: an item drawn there (a list's
  `Dummy`) became the line's last item, and the box beside it (`SameLine`) moved over it and down.
- A `Selectable` takes the mouse half the item spacing past each side, whatever gap `SameLine` leaves: a grid of them
  laid closer than the spacing (`SameLine(0, 0)`) pushes `ItemSpacing.x` to the gap, or each cell's click reaches into
  the next (Insert Symbol's double-click on L's left part inserted K). `ui.items` reports the reach, so a test checks
  that neighbours' rectangles don't overlap.
- Every window is drawn inside the UI's font (`ui::F().ui` at `ui_size`): BuildFrame pushes it, and a window drawn
  after it returns (main.cpp's Draw* calls after `BuildFrame`) pushes it again, or it comes out in ImGui's default
  size. Parameter Cell, Change Log, Heartbeats, Alert Rules and Latency Monitor had text and buttons half again as
  large as the panes beside them (a 38 px button beside 26 px ones).
- ImGui's InputText pastes the clipboard through its character filter: tabs go (without `AllowTabInput`) and the line
  break that ends copied cells stays, so two copied cells 1, x pasted into the cell editor came in as `1x` and a
  copied value after `=1+` ended the formula on an empty line. The cell editor takes Ctrl+V and Shift+Insert itself
  (`paste` in grid_edit.cpp); a text box where pasted cells matter does the same.
- ImGui owns Ctrl+Tab / Ctrl+Shift+Tab (its window switcher, even without keyboard navigation) unless
  `ConfigNavWindowingKeyNext` / `Prev` are 0: YCGrid sets them to 0 so the keys switch workbook windows as in Excel.
- `IsWindowHovered` is false while any item is active, the window's own too: the grid's wheel waited for the end of
  its own selection drag. What must work during a drag or an entry (the wheel over the sheet) adds
  `ImGuiHoveredFlags_AllowWhenBlockedByActiveItem`.
- `IsWindowHovered(ImGuiHoveredFlags_ChildWindows)` is also true over a popup opened from that window (a chart's flyout
  opened by the sheet): add `ImGuiHoveredFlags_NoPopupHierarchy` where the window acts on the mouse (the sheet's wheel).
- The sheet calls its overlays (`opt.overlay`) inside its cells' font, zoomed: a menu or popup opened there (the filter
  menu, Paste Options, a slicer's menu) pushes the UI's font (`ui::F().ui`) around it, or it grows with the zoom (the
  Paste Options headings were 30 pixels high at 200%). What sits on the cells and zooms with them (a slicer, a shape's
  text) keeps the cells' font.
- ImGui scales a font so that ascent + descent equals its size: a font's real line height (rows that fit a taller
  font) comes from its file through GDI (`tmHeight` at a known em size, sheet_actions.cpp `LineHeightPerEm`), not
  `ImFontBaked`. So a size in pixels is a line, not an em: the UI's 12 px drew Segoe UI at an em of 9 px (6.8 pt),
  a quarter smaller than Excel's 9 pt ribbon and dialogs, for years, and a person found it hard to read. The UI's size
  comes from the font file's `hhea` (`ui::ImGuiLineHeightPerEm`: an em of 12 px is 16 px for Segoe UI, 12 px for
  Calibri), and a font merged into it (Microsoft JhengHei UI, 1.27) is drawn at the same em (`ExtraSizeScale`).

### Windows, dialogs and the ribbon

- A modal dialog (`BeginModal`) blocks the sheet: a box that takes cells must use `RefEdit` and let the user reach
  the sheet (a non-modal window, or the dialog shrunk to the box while picking).
- A range box takes a cell clicked on the sheet while it has the keyboard (Excel's RefEdit), not only through its
  button: the press the modal dialog kept is handed to the grid (`Pick::direct`, its click time reset so it isn't a
  double-click that edits the cell) and the dialog comes back when the button goes up.
- A letter taken from a label (a KeyTip without Excel's fixed key) comes from the English label
  (`i18n::SourceOf`): a Chinese label has none, and Alt, H, L, H, G reached nothing in the Chinese UI.
- Picking cells for a range box (RefEdit) puts the sheet's selection back afterwards, as Excel does, and the grid
  leaves a cell entry in progress alone meanwhile (Insert Function's arguments): a dialog that reads the selection
  at OK (Data Validation) applied its rule to the cells picked for its list, and a drag pointed in the cell's
  formula instead of filling the box.
- An Escape that closes a drop-down (a combo, a menu) over a dialog closes nothing else: main.cpp locks the key for
  the rest of that frame (`SetKeyOwner(..., LockThisFrame)`), since ImGui closes the drop-down inside NewFrame and
  every dialog's own Escape check then closed the dialog too. So does an Enter that picks a drop-down's entry: it
  pressed the dialog's OK under it (feature walk f10-4). A closed drop-down takes Excel's keys itself (`ComboKeys`
  in `ui::Combo`: Up / Down step, Alt+Down opens, a letter jumps), since ImGui's combo takes none of them: Data
  Validation's Allow couldn't be changed from the keyboard (f10-5).
- What a modal dialog gets, a dialog that isn't modal gets too: the lock above asked for a modal popup, so Escape in Find
  and Replace's open Look in list closed the whole window, and the arrows and Enter did nothing in it
  (`DropDownOverPlainDialog`, feature walk f37-8). A fix for "every dialog" is tried in Find and Replace, Symbol and
  Select Data Source.
- A box armed to take cell selections must let go when it isn't drawn and after one pick outside a dialog, or later
  clicks on the sheet silently change it.
- Live updates (a range box filled while the mouse drags) run on every frame of the drag: derive titles, legends and
  defaults from the final state, never from the first event.
- A dialog that leaves the sheet usable (a window, not `BeginModal`: Insert Symbol, Mark Parameter) closes on Escape
  like any dialog: both stayed open, since ui_sweep pressed Escape only on modal dialogs. Its dialogs pass also
  takes every new floating window with a Cancel or Close button and fails one Escape leaves open.
- Escape and the close box are a dialog's Cancel, also where Cancel does more than close: Goal Seek Status and Solver
  Results put the original values back, and a page shown over another (Add Constraint, Add Scenario) goes back to it.
  `BeginDlg(..., &cancel)` (whatif_ui.cpp) leaves the dialog open on Escape and sets `cancel` for the page to act on;
  closing every such dialog at once kept the values Goal Seek had found.
- A dialog's tabs go through `BeginDlgTabBar` (dialogs.cpp): Ctrl+Tab / Ctrl+PgDn and Ctrl+Shift+Tab / Ctrl+PgUp move
  between them as in Excel. Every dialog called `ImGui::BeginTabBar` itself and none took the keys (`check_lessons.py`'s
  `dlg-tabs`).
- A dialog opened over another (Confirm Password, New Range) takes Enter; the frames after it closes, the dialog under
  it must not take that Enter as its own OK (protect_ui's `ParentOk`), or both close at once.
- File > Options edits a copy that OK applies and Cancel drops: a new option binds to `cfg` (the copy) and gets its
  `YC_OPT(...)` line in the OK handler (file_ops.cpp), or OK doesn't apply it; side effects (engine posts) go in OK.
- Only windows that show a sheet pass typing to the cells (`KeyboardTarget`, main.cpp): a new sheet-like window is
  added to its list; every other pane keeps the keyboard when clicked, or a click on it then typing fills the selection.
  A window that only hosts others (a container) is not sheet-like: what it holds takes the focus when clicked, and a
  click on its free part then typing wrote the active cell behind it (chaos seed 5501, ten million cells by Ctrl+Enter).
- A hidden instance never shows its window: code that restores a window placement (`SetWindowPlacement` shows the
  window) or activates it checks `s.headless` first; a visible hidden window makes the next file dialog real and wait.
  Nor does it open another program's window (VS Code, Explorer): every test that ran Developer > VS Code left a VS
  Code window behind, and one VS Code process holds all its windows, so YCGrid can't close the ones it opened without
  the user's. It notes what it would open instead (`ui.state()["vscode_request"]`, the status bar), and tests read that.
  Nor does it list or activate the user's YCGrid windows (Switch Windows, Ctrl+F6): with the user's YCGrid open,
  Ctrl+F6 in a test went to it, and the test failed only on that machine. Every file, folder, web page or program
  opened on the desktop goes through `OpenOnDesktop` (settings.h; Python's `excel._open_on_desktop`), which opens
  nothing from a hidden instance: a click on the screenshot toast's picture opened the picture viewer from chaos
  rounds over and over and filled the user's screen. `check_lessons.py` fails on a `ShellExecute` or `startfile`
  anywhere else (`shell-open`, `py-startfile`). Nor does it make a sound: an alert rule's beep sounded on the
  person's machine whenever a test or a chaos round fired one; it counts it (`ui.state()["alert_sounds"]`, and
  `check_lessons.py`'s `sound`).
- A file written for as long as something runs (a recording) reaches the disk as it goes: its header at once and
  its data at least every second (`TapeWriter::flush_every_ns`), and it opens shared for reading. A 1 MB stdio
  buffer kept even the header of a recording whose YCGrid was ended, and the replay said it wasn't a recording.
- No fixed-size list for things the UI adds to (the title bar's clickable areas were `RECT[8]`): adding the Undo /
  Redo arrows pushed minimize and the X off the end, Windows took the X as caption and it no longer closed YCGrid.
- A ribbon button runs on the mouse release: a double-click is `IsMouseReleased(0) && io.MouseClickedLastCount[0] >= 2`
  (`IsMouseDoubleClicked` is only true on the second press, so the release saw a second plain click). A large split
  button opens its menu from its lower part; its middle runs the command.
- A check box on the ribbon is a command too: the command flips the setting (`Item::exec_toggles`), or the same button
  added to the Quick Access Toolbar and Python's `ui.command` do nothing (Gridlines, Headings and Formula Bar had an empty
  `execute`, feature walk f10-8). Test a command by its id as well as by its ribbon control. Its tick reaches the
  command too (`pressed`, from every check box of the ribbon at once in `SyncCommandState`): Headings and Formula Bar
  read unticked on the Quick Access Toolbar and in `ui.commands()` while the ribbon showed them ticked.
- The ribbon's app hooks (`menu_picture`, `menu_entry_height`, `tile_menu`, `submenu_body`) are shared by several
  files: always chain the one already set (`[prev = St().tile_menu]`, call `prev` for ids that aren't yours), never
  assign over it (Cell Styles' tile menu silently replaced Format as Table's).
- Excel's KeyTips (`FixedKeyTips`, `MenuKeyTips` in ribbon.cpp) are keyed by the command id the ribbon item or menu
  entry really uses (`ConditionalFormatting`, not a made-up `CondFormatMenu`): a wrong or renamed id silently falls
  back to two letters of the label. Test the sequence a person types (Alt, H, O, I), not the map.
- A modal dialog owns the keyboard: the ribbon's KeyTips stay off while one is open (`GetTopMostPopupModal`; the
  "visible" variant reads false there, since the ribbon draws before the dialog), or Alt, H in Paste Special ran Home's
  commands under it. Excel 2003's menu keys (Alt, E, S, V) are `LegacyKeys` in ribbon.cpp, taken when no tab has the
  letter; a test sends a dialog's letter as a key (`k:V`), since its options read keys, not typed characters.
  So does a dialog that isn't modal (Find and Replace, Select Data Source, Symbol) while it has the keyboard: it calls
  `NoteDialogKeyboard()` after its Begin, or Alt+A (Replace All) opened the Data tab's KeyTips behind it. Its options
  take Excel's letters through `DlgKey` (the letter alone off a text box, Alt+letter always): Ctrl+-, R, Enter and
  F5, Alt+S, K, Enter are how people delete a row and select the blanks.
- A state that takes the keys (the KeyTips) must not swallow a chord a person holds: YCGrid returned before every
  shortcut while the KeyTips showed, and Alt+F11 never opened VS Code for a person whose Alt brought them up first.
  Test a shortcut with the KeyTips showing too.
- A probe checks that it reached the state it measures before reading a result: keys posted to a hidden Excel don't
  bring its KeyTips up (an Alt tap, then H, 1 left the cell plain), so "Alt, then F11 makes a chart sheet" measured only
  F11 and was written down as Excel's KeyTips rule. Try a key whose effect in that state is known first.
  And it counts what it did after each answer it gives: key_diff counted the case's Undo steps before it answered
  Formula AutoCorrect's question, so the Ctrl+Z after an entry the answer made was left out, and the case was taken for
  a difference in where Undo puts the active cell (key_diff seed 18101).
- What a key does is compared with Excel by random sequences, not key by key: `scripts\key_diff.py` sends the same keys
  (and clicks: `--clicks`) to a hidden Excel and a hidden YCGrid and compares the cells, the selection, the hidden lines
  and the formats after every step. Its first 1,500 sequences differed in 40%, after 28 rounds of keys measured by hand:
  each hand-made matrix starts from a selected range with the active cell in its corner, and what people do comes after
  other keys (a Tab inside the selection, a merged cell entered from the side, whole rows, a filter). Run new seeds after
  a change to what keys do, and measure a difference as a matrix before fixing it; `tests.test_excel_keys` replays what
  was measured. Posting keys: `Application.Ready` after each is the barrier (it is refused while a cell is edited),
  `EnableAnimations = False` (the animation of inserted rows crashed a hidden Excel while the screen was off), clicks work
  by posted mouse messages, drags don't (they follow the real pointer), and an Excel whose script was stopped is ended by
  hand (`/automation` on its command line).
- KeyTips register while they show: a held Alt + a letter (Alt+W pressed together) turns them on and is matched the
  next frame, once the tabs' are there; matched at once against none, it did nothing. ui.input's chords hold the
  modifier keys too (`ImGuiKey_LeftAlt`), as Windows sends them: with only the flag, no test pressed Alt as a person.
- A menu people open from the keyboard takes Excel's letters (its underlined ones): Alt+Down, E, a few letters, Enter
  filters a list, Shift+F10, V and Ctrl+V, Ctrl, V paste values; the filter menu, the cell, column and row menus and
  the Paste Options pictures ignored every letter. A letter acts only while that menu has the keyboard (`IsWindowFocused`, no item active), and only a letter
  no other entry of the menu shares runs its entry (a shared one only moves Excel's highlight). A new menu a person
  opens with a key gets its letters, tested by the keys a person presses.
- ImGui opens a popup where the mouse is: a drop-down sets its place under its button before its Begin (the ribbon's
  `PopupBelow`), or one opened from the keyboard shows wherever the mouse was left (Alt, H, N put the Number Format
  list in the screen's corner). It takes the arrows and Enter too (`St().menu_frame` turns ImGui's keyboard
  navigation on while one shows), and the Enter that picks an entry is not the sheet's (the active cell moved down).
- A shortcut is handled in one place: Ctrl+F1 was switched by the ribbon's own key check and again by main.cpp's in
  the same frame, so the ribbon never collapsed (since the first release). Before adding a key, grep for its chord;
  test the key a person presses and that the state changed (`test_parity_habits.ShortcutsTest`). `check_lessons.py`'s
  `key-once` fails on a chord both main.cpp and a widget in src/ui take.
- `TR("text##id")` cuts the text at `##`: don't put `##` in UI text (number format examples like `#,##0`).
- zh-TW.json's keys and values are C string literals: a backslash in the text is written as two there, as in the key
  (`sheets\\\\`). One backslash before a Chinese comma escaped the comma's first byte, the status line after Alt+F11
  was invalid UTF-8 and every `ui.state()` in the Chinese UI failed to decode. `i18n_build.py check` fails on such an
  escape and `test_i18n.cpp` checks every translation is valid UTF-8.
- UI text an engine helper returns (error rule titles) is wrapped in `TR` where it is written, so
  `i18n_build.py extract` finds it; a `TR(variable)` at the caller is never extracted.
- Shortening text for the UI (`substr(0, n) + "..."`) must cut at a UTF-8 character boundary: half a Chinese
  character in a list entry (the built-in Chinese day lists) made `ui.items` fail to decode for every later call.
  Never `substr` a text by bytes: `core::Utf8Prefix` (bytes) / `core::Utf8First` (characters) in `core/utf8.h`; a
  limit Excel counts in characters (31 for a sheet name) is `core::Utf8Length`, not `size()` (a CSV's long Chinese
  name cut at 93 bytes made every Python request fail to decode, and 93 ASCII letters passed as a sheet name).
- A request that moves the active sheet away (deleting or hiding it) moves the focus within the same request (`OnUi`):
  `view.focus` follows only on the UI's next frame, and `ActiveSheet` read right after a delete raised "The sheet has
  been deleted" (Excel activates the next visible sheet to the right at once, else the left).
- A refusal a person meets while working a sheet built for use (a protected sheet, a protected workbook structure)
  opens no message box: `AppState::NoteRefusal` puts the message in the Error Log as an error and a red line beside
  its status bar entry (`ui.state()["error_log"]["refusal"]`), as read-only mode says its refusals on the status bar.
  A new refusal of that kind goes through it, not `ShowMessage` (a box at every touch of a locked cell, decided
  2026-11-25; kept on purpose in docs/excel-parity-backlog.md).
- A hidden Excel's question that DisplayAlerts = False answers by itself (Formula AutoCorrect's "We found a typo in
  your formula", Yes) is measured twice: with alerts off for what Yes makes, with them on for the question (its
  NUIDialog, found by `EnumWindows` over Excel's process, not its thread, its text and buttons read through UI
  Automation and answered by `InvokePattern`; a posted Enter doesn't reach it). With alerts off the corrections looked
  silent, and YCGrid had closed every open parenthesis without asking where Excel asks about all but a function's.
- A dialog's default choice is Excel's, measured, since Enter takes it: read which option a hidden Excel's dialog
  opens on through UI Automation (`SelectionItemPattern.IsSelected` of its radio buttons), over several selections
  and after an OK on another choice (does it remember?). Ctrl+-'s Delete dialog guessed Shift cells up from the
  selection's shape, and a test said so, where Excel 16 always opens on Shift cells left (30 selections measured).
- A dialog refuses a value outside Excel's range with Excel's message and keeps its text (`RefuseSize`), never
  clamps it silently: a row height of -5 clamped to 0 hid the rows. There is one modal at a time (`s.dialog`): a
  message shown from a dialog replaces it, so the dialog notes to come back (`g_dim_return`) once the message closes.
- A key never waits in the frame for the engine's earlier work: Ctrl+C asked `Engine::Call` for the copied cells,
  queued behind the million formulas filled a frame before, and the frame took 2.4 s (only when the keys came fast,
  once in a check_all). A busy engine (`BusySeconds`, `UserActionsPending`) gets the work posted and the UI takes the
  result on a later frame (`ApplyPendingCopy`, as `ApplyPendingCommit`); what needs that result waits in a
  continuation (`PasteAfterCopy`), never in the frame, and Python's requests, which wait for an answer anyway, wait
  (`WaitForPendingCopy`, `AppState::in_request`). Every `Engine::Call` a key or a click reaches has this shape: an
  entry under a cell with text (the Flash Fill preview asked the engine every frame), an array formula, a name in
  the Name Box, F9 in the editor, Format Painter and Trace Precedents each waited 1.4 s to 1.7 s; a command that
  needs the answer goes through `DeferWhileEngineBusy` (it runs once a marker posted after it comes back, and a
  script's next key waits for it, as typing ahead does in Excel), what is asked every frame is posted and shown
  when its answer comes. Time a key a frame after a heavy step, not only on an idle engine
  (`test_live.UserFlowTest.test_keys_that_ask_the_engine_keep_the_screen_live_while_it_works`).
  The other side of it: an entry handed to a busy engine isn't in the frame's snapshot yet, and the keys after it read
  the sheet from before it (F2 opened empty, Ctrl+Down went past the list just typed, Undo's selection came after the
  next typing, a percent cell's format set a moment before was missed, a refused formula was lost; finder f22-2 to
  f22-7). A script's next key waits until what was typed is on the screen (`UiWaitsForEngine`: entries handed over,
  `UserActionsPending`, an Undo's selection), what an entry reads of its cell is read in the engine's work (the percent
  format), and entries handed over queue in order, a refused one keeping those after it from being made.
  A refused entry given back to its editor keeps what the key that ended it does next (`PendingCommit::move`, `array`):
  -1) Enter right after 50% Enter was handed over, refused, and Yes to Formula AutoCorrect's fix stayed on the cell
  where an idle engine's moved down (key case 15477, three times in ten). A path that does the same work later carries
  everything the direct path knew when it began.
  It gives back the active cell too, within a selection as for one cell: the Enter that handed over A2 of 1:3 had moved it
  to A3, the refusal left it there, and Yes to the fix moved it on to B1, one run in eight (key_diff seed 17101). A race
  is shown by replaying the case a few dozen times, before and after the fix.
- A call into another process (Windows' spell checker through COM, a web request) is never made once a cell in a
  loop on the UI thread: F7 asked the spell checker for every text of the sheet in one frame and the window stood
  still past 30 s (chaos seed 9273, sampled in `CoWaitForMultipleHandles`). Such work goes in slices a frame
  (`SpellUi::scanning`) or to a thread, with something on screen saying it is working.
- Work that grows with the selection doesn't run on the UI thread for every key when nothing needs it yet: Ctrl+C of a
  million rows wrote their text out (1.5 s) for a clipboard nobody read. A large copy promises its text
  (`SetClipboardData(CF_UNICODETEXT, nullptr)`, written in `WM_RENDERFORMAT`) and keeps out of Windows' clipboard
  history, whose service would ask for it at once; the Clipboard pane collects only while it is shown, as Excel's
  Office Clipboard. Time a new command over a million rows (`trader_session.py`'s big workbook) before calling it done.
- A command grayed for a state of the selection (several areas, a table, grouped sheets) comes back when the state
  ends: `SyncCommandState` grays it through `gray()`, which puts it back the next frame. Format as Table, Table and
  Link grayed by `enable(id, false)` over A1:B2,D4:E5 stayed grayed for the session, and Ctrl+T did nothing on every
  sheet after (`check_lessons.py`'s `gray-once`). Test a grayed command in the state and again after it.
- What Excel grays is measured over every state at once, not command by command: `scripts\enabled_diff.py` reads
  `CommandBars.GetEnabledMso` in a hidden Excel and `ui.commands()` in a hidden YCGrid over plain cells, several
  areas, a table's cell, grouped sheets and a protected sheet under each permission with the selection locked and
  unlocked. Its first run found 30 commands a protected sheet grays whatever is allowed (AutoSum, Data Validation,
  Define Name, Spelling), the Insert tab's objects that follow Edit Objects, Format Painter grayed where Excel offers
  it, and four more a group grays; with more states, 40 cell commands a selected chart or shape grays and Insert
  Cells a filtering AutoFilter grays. Run it after adding a command or a state.

### The sheet: selection, editing, objects

- What a key does over merged cells is measured by the key, not through the object model: Ctrl+D and Ctrl+R act on
  the selection grown over the merged cells and copy the block a merged cell makes (`FillKeysOverMerges`), where
  `Range.FillDown` over part of one does nothing; the keys wrote through merged cells while Python matched Excel.
- Enter and Tab move the active cell; Shift reverses them and never extends the selection: a step helper that
  extends on Shift (`step_to`, for Shift+arrows) is called from Enter / Tab with `step_moves` set, or Shift+Enter
  on one cell selected two cells and stayed put.
- A shortcut written on a command (`Make("PickFromList", ..., "Alt+Down")`) is only its label: the key works once
  the shortcut table or a handler runs it. Test the key a person presses, not the menu: Alt+Down did nothing.
- An editor opened by a double-click must not treat that same click as "clicked away" on its first frame.
- A question's default button is Excel's, measured: the button Enter presses decides what a quick Enter does. A
  validation Warning offered Yes as its default and took an order size outside its rule, where Excel 16 defaults to
  No (its alert's buttons and focus read through UI Automation: `HasKeyboardFocus`). A hidden instance answers what
  Enter would, so a test sees the default.
- A switch that stops editing (read-only mode, whatever turns it on: the button, the idle timeout, Python) drops the
  entry in progress as Escape does, and offers no drags it would refuse: an entry left open took every later click as
  a reference and every key as text, and Enter only answered "There's a problem with this formula"; a drag asked
  "There's already data here" for a move that was then refused.
- Read-only mode refuses at two levels: every Document entry point that changes the workbook calls `Refuse`,
  `RefuseStructure` or, for what protection doesn't govern (rules, notes, names, protection itself, Undo),
  `RefuseReadOnly`; and the command guard (`ReadOnlyRefusesCommand`) keeps such commands' dialogs shut. A dialog
  open when the mode comes on asks `RefuseReadOnlyUi` at OK and never shows an empty `err`: the engine's refusal (0,
  false, "") read as a result said "No duplicate values found." or showed a blank message box. An in-place box (a
  tab's name, a note) doesn't open in read-only mode and closes unsaved when it comes on.
- What an entry does besides its value is part of the entry, not a command of its own: the number format a typed
  date or percent carries went through `ModifyStyle`, which a protected sheet refuses as Format Cells, so an unlocked
  input cell took 2026/1/5 as 46027 in General and said the sheet is protected (Excel 16 takes the format, measured).
  Such a write goes through `Document::EntryFormat` / `entry_format` once the entry was let in (Alt+Enter's wrap and
  the row it grows too: an unlocked cell kept one line); ask what else an
  entry writes (a table's growth, a link) whether its own check is the entry's. Whether that format replaces the
  cell's own is measured per format, not per kind: US Excel's built-in formats give way, the date and time ones too
  (m/d/yyyy, h:mm, h:mm:ss, h:mm AM/PM, mmm-yy, mm:ss), and a custom code stays whatever is typed (hh:mm)
  (`TypedFormatReplaces`). Seed 908 had measured the opposite through a probe that set the codes with LCID 0, where a
  Taiwan Excel reads m/d/yyyy and h:mm as custom codes of its own; measured in en-US, the rule turned round (feature
  walk f7-1). So is a Text cell: any code with an @ and no digit, date or time (`"ID-"@`, `@" pcs"`) keeps 00123 and
  =1+1 as typed (`formula::IsTextFormatCode`, f7-2), not only the code `@`.
  Ctrl+Enter types the entry into every cell, so every cell asks that question for itself (`FillEntryFormat`): taken
  from whether the active cell's format changed, 50% Ctrl+Entered from a cell already 0% left the others General.
- A link follows a click on its text, not on the cell: a click on the blank part beside the text selects the cell
  (Excel 16, measured by clicks posted to its sheet window), and the hand cursor shows over the text only. YCGrid
  followed a click anywhere in the cell, so a person selecting a wide link cell jumped away; tests that clicked a
  cell's middle to follow its link clicked its blank part. Click a cell's text where the text matters.
- A button floating over the cells (Paste Options, Auto Fill Options) goes away on Escape, as Excel's: left there it
  covered the cell below and to the right, and the next click on that cell opened its menu instead of selecting.
  And it is offered only for what was made: the UI sets it before the engine decides, and an insert refused through
  part of an array left Insert Options over B3, whose menu then took every click, arrow and key (key_diff seed 9301;
  a refused paste left Paste Options the same way). A button that follows an action asks the engine whether it was
  refused (`LastInsert::refused`, `LastPaste::blocks`); try each such button after a refusal.
  Nor does it lie over a cell's middle, where people click: Insert Options at E5's corner plus 3 px covered E5's middle,
  and a click there opened its menu where Excel 16 selects E5 (key_diff seed 10101); it is centered on its corner now.
- An in-place editor (a note's box, a sheet tab's name) takes the sheet's keyboard only while it has the focus, and
  Escape always closes it: one left open by a test that stopped half-way made every later typing test fail.
- The character that starts an entry is put into the editor, not typed into it: no edit event comes for it, so what
  reacts to typing (AutoComplete, `EditState::ac_first`) also runs once for it, or one Chinese character never
  completes. TRUE and FALSE in a column stop no AutoComplete: "t under TRUE stays t" was the list's header row taken
  out (Trade over TRUE), and a rule that TRUE makes t ambiguous kept t under TRUE in A1 over AAPL..AMZN, where Excel
  16 completes TSMC (key_diff seed 16201). A rule fitted to one case is measured with the value moved (first row,
  middle, last) before it is written down. Capitals posted to Excel's sheet window by key_diff arrived in lower case
  (no Shift), and ten of thirteen differences of seed 17301 were that: the probe posts a capital with Shift now. A
  limit of a probe written down as a lesson is fixed in the probe, or every later run repeats its noise.
- The text that starts an entry can be several characters (a Chinese IME commits `12.5%` in one frame): what the
  first character decides (automatic percent entry adds a %) looks at all of it, or 12.5% was the text 12.5%%. Test
  a typed entry as one `t:` step too, not only one character a step.
- The cell editor's keys work only while its `EditField` is drawn: keep it alive (invisible) when its cell scrolls out
  of view, as for any widget that owns a live entry.
- The editor's caret (`EditState::caret`) follows every change of its text in the same frame: InputText calls its
  Always callback before it inserts a typed character, so the Edit callback updates the caret too, and `SetEditText`
  sets it at once. An arrow the frame after a typed `,` read the caret before the comma and committed `=SUM(F2,)`
  instead of pointing. Test keys one frame apart, as a fast typist sends them (`t:,|k:UpArrow` in one script).
- A window drawn over the cells while a formula is typed (AutoComplete, argument hints) takes the clicks meant for
  pointing at cells: show it only when there is something to choose, and give a hint `ImGuiWindowFlags_NoInputs`.
- State the grid keeps for a reference being typed (its text span, `$` signs, whole rows / columns) is reset when the
  mouse is released, or the next keyboard pointing inherits it.
- A click on the sheet while a formula is typed takes the edit box's focus for a frame, and the box writes its own
  text back: what the click wrote into the text is lost and only what the drag writes again on the next frames stays.
  State the click adds (Ctrl+click's comma, `EditState::comma_at`) is kept until the mouse is released and put back.
- What the grid draws is what it keeps: a selection over a merged cell is stored grown to the whole merge (`expand_merges`
  at the frame's start), not only drawn so, or `Selection.Address` and the keys that extend it see a smaller area.
  What is grown at a frame's start is grown where the change is made too: `Range("A:B").Merge()` over the selected A1,
  then a table that unmerged A:B before the next frame, left the selection A1, and `Selection.Value = 1` wrote one cell
  where Excel 16 writes A:B (macro_diff seed 715; alone the case passed). The merge request and Python's Selection read
  call `GrowSelectionOverMerges`, the grid's own rule; a state a frame settles is never all a request after it reads.
- Keys that walk the sheet (Ctrl+arrows, `CtrlJump`, Enter / Tab in a selection) treat hidden rows and columns as if
  they weren't there; a walk that lands on a hidden cell leaves the active cell where nobody sees it. End, then Left or
  Right, is the exception: it walks hidden columns as shown ones and stops on the sheet's edge column hidden or not (A:C
  hidden, End Left from an empty D4 is A4 where Ctrl+Left stays; from 13, x in B6:C6 before a hidden D6 End Right
  stops on C6 where Ctrl+Right goes on), and a block that ends in a hidden column goes two columns on (10, 11 in C5:D5
  with D hidden: End Right is F5, empty or not; `CtrlJump`'s `see_hidden`), while End with Up or Down passes hidden
  rows over as Ctrl does (key_diff seed 9001). "End is Ctrl+arrow" held for every case measured without hidden lines: a
  rule about one key's twin is measured with each state that could tell them apart. The first two rules fitted passed
  the matrix they came from and failed cases the replay held: a candidate rule is fitted to every step measured
  (95 End steps with hidden columns, from all the probes' records) before it is written down.
  A table's last row is the other exception: a search past empty cells finds it though it is hidden (Ctrl+Down from the
  last shown row of a table whose last two rows are filtered out, or hidden by hand, stops on the last one, Ctrl+Up from
  under the table too), while a walk along shown cells still ends on the last shown one (macro_diff seed 705, measured
  by keys and End). The key probes had no filtered table: a state made of two (a table, a filter) gets its own sheet.
- Excel's "last cell" is three answers, each measured: `UsedRange` (cells, merges, rows of their own height or
  hidden, also on an empty sheet; no hidden columns), Ctrl+End's corner (that, out to the last hidden column:
  Ctrl+Shift+End reaches it, Ctrl+End shows the cell up and left of it) and `xlCellTypeLastCell` (the used corner
  moved up and left off hidden lines). One function each (`Sheet::used`, `engine::LastCell` / `LastShownCell`,
  `Special::LastCell`); a fourth reader asks which it is before reusing one (key_diff seed 7924). Lines hidden or
  sized to the sheet's edge, more than lie before them, count for none of the three (`Sheet::SizedLines`, as
  `LastStyledLine` for styles: every column hidden left Ctrl+Shift+End on A1 in Excel and took YCGrid to XFD, case
  3048), and Ctrl+End with no line shown up or left goes down or right, else to the sheet's last line: measure a rule
  about lines with a run to the edge and with every line hidden, not only with a few in the middle.
  Excel also keeps records nothing on the screen shows: a row group gives its rows and the row under it one, a column
  group its columns, and they stay after Ungroup; Ctrl+End and `xlCellTypeLastCell` reach them, UsedRange doesn't
  (`Sheet::outline_last_row` / `_col`, saved; key_diff seed 7938). So does a row or column a person inserts right
  beside the data (Shift+Space, Ctrl+Shift+= on row 7 under A1:D6 takes Ctrl+End to D7), where the object model's
  Rows(7).Insert leaves D6 (`RecordInsertedLines`, key_diff seed 16001): a rule about what a command leaves is
  measured through the keys and through the object model apart. A command that leaves Ctrl+End elsewhere than the
  cells say gets its last cell measured after it, and after its undoing command. What makes the used range bigger
  makes Ctrl+End's corner bigger too: `LastCell` read the grow-only estimate, which no line style grows, and stopped
  in A1 beside an underlined column B (key_diff seed 7956); a new thing `UsedArea` counts is counted in `LastCell`.
  So does what searches up to the last cell: Go To Special and SpecialCells from one cell stopped at the used range,
  short of a group's records (rows 5:6 grouped under A1:B2: Excel's blanks are A3:B7, macro_diff seed 575). Their
  three entry points ask `SearchCorner`, and a kind that clips again (Blanks) adds the records to its clip.
  A rule measured where cells already make a used range is measured on an empty sheet too: a line's own format
  counted for Ctrl+End only beside data, and row 8 struck through on an empty sheet left it on A1 where Excel 16
  goes to A8; and a run of formatted lines to the edge is dropped only when it is longer than the lines before it
  (`Rows("1048570:1048576")` bold is A1048570:A1048576, rows 3:1048576 are A1:A2; key_diff seed 17001).
- What Excel does by itself under a list (Extend data range formats and formulas, `ExtendList`) looks past empty
  columns: a formula column five empty columns from the typed one is extended, and nothing is under an empty cell
  above the typed one (Excel 16, measured by keys, key_diff seed 7956). The 30 layouts first measured were all one
  block with the typed column filled, and the rule fitted to them took the block's edge for the list's.
  A cell the formula reads must hold what the cell above holds, a value under a value: =+C3 in B7 under B6's 20 stops
  =B7*C7 though both are numbers (key_diff seed 10101); a rule about what a cell holds asks whether it is a formula too.
- A sheet may show no cell at all (every row or every column hidden): the grid still handles the keys, hosts the
  entry's invisible box and draws the headers, scroll bars and tabs (the blank main pane). An early return there
  when no pane had cells left every key going nowhere; code that needs a drawn cell checks `Pane::Valid()` instead.
  The arrows still walk the lines that are shown: with every row hidden Right and Left go to the next shown column,
  as Down and Up do to the next row with every column hidden (key_diff seed 7937). A comment said "no arrow moves,
  measured", from a measurement of Ctrl and Shift with the arrows only; measure a rule with each modifier apart.
  The same "no arrow moves" stood a second time, in the arrows that end an entry (`MoveActive`), where 7, Left in B1
  goes to A1 (seed 11201): a rule fixed on one path is looked for on the other paths that make the same move.
  And "with Shift no arrow moves" was measured with the whole sheet selected (Ctrl+A), where Shift had nothing left to
  take: from D1 Shift+Right is D1:E1 (seed 15101). A rule about a key that grows the selection is measured from a
  selection that has room to grow.
- A selection of several areas is what all of them are: the mode (`SelectMode::Rows`) is worked out from every area
  (`ModeOfAreas`), never set by the last click. A Ctrl+click on a row's header after cells made every area whole rows,
  and Ctrl+Enter wrote rows nobody selected. Whole rows and columns never grow over the merged cells they cut
  (`SelAreas`): Delete over row 4 that cuts a merged B3:C4 cleared rows 2:4. What acts on such an area leaves the cut
  merged cell alone (formats, Ctrl+Enter) or refuses (Delete), as Excel 16 (measured by clicks 2026-12-01). A block of
  cells that cuts one (B1:B6 Shift+clicked from column B over B3:C4) is no whole line: Ctrl+Enter writes the merged
  cell's first cell when the block holds it (key_diff seed 9001); "leaves it alone" had been taken for every cut.
  Python's formats of whole lines leave the cut merged cells alone too (`engine::WithoutCutMerges`, shared with the
  ribbon's `FormatAreas`; borders in `range.border`): `Columns("F").Interior` over F:G merged colored all of F.
  What a rule says about whole lines asks the area it acts in, not the selection's mode: Enter in F2:G3,F:F (mixed,
  so "cells") stopped on F2:G3's first cell where F:F cuts it, and Excel goes on to F4 (`StepInSelection`'s `a_whole`).
- An active cell never stays in a merged cell its whole rows or columns cut: Excel moves it under the merged cell (whole
  columns) or beside it (whole rows), when the selection is made, when a deletion brings a merged cell in, and when
  Enter or Shift+Enter lands in it (measured by keys 2026-12-07, key_diff seed 7936). The grid does it at the
  frame's start, where every path meets, and `StepInSelection` does it where the step lands. Among areas of cells the active
  area asks it when it is whole lines (Shift+click on column B from B3 of B3:C4 in D4,7:7,B3:C4 makes B5 active, key_diff
  seed 7958), and only it: after column F, Ctrl+click on F2 of F2:G3 leaves F2 active, its area the merged cell, though
  F:F also cuts it (case 6368, which a first fix asking every area broke). Two rules that move the
  active cell run in the order that keeps it in the selection: the merged cell's first cell (B3 of B3:C4) taken first
  left an AutoSum over row 4 with B3 active, outside the row (key_diff seed 7947).
  "Beside it for whole rows" holds for Tab and for making the selection; Enter, which walks down the columns, goes
  under it in the column it reached (B8 of 4:8 over B3:C4 merged, Enter is C5; key_diff seed 13301): a rule about
  where a step lands is measured for each key that steps.
- What Excel decides by "the selection" it may decide by its first area alone: Delete turns an AutoFilter off when the
  first area (Excel's order) holds its whole header row, and keeps it when the header row is in another area, the active
  one too (B6,A1:D1; Ctrl+A over the list with B6 deselected, which leaves A1:D5 last), measured by keys (key_diff seed
  8201). YCGrid asked every area. A rule about a selection is measured with its deciding area first and not first.
- Which area of a selection came first is Excel's order (`render::AreasInExcelOrder`), never `sel.areas[0]`: the grid keeps
  the active area last, so Shift+Tab into B6 of B6,B:B made B:B first, and Ctrl+U left the merged cell column B cuts
  plain, where Excel underlines it as for cells selected before the lines (key_diff seed 7932).
  The two lists change together: a command that reorders the areas (Ctrl+D / Ctrl+R lists them by place) sets
  `excel_order` and the grid's `areas`, that order turned so the active area is last. The fill set the first only, and
  Enter after it went on in the order as selected (D8 instead of C7; key_diff seed 14201).
- A selection has one shape: whole rows / columns are stored as full-width / full-height rectangles with the matching
  `SelectMode` (header click, Shift+Space, Name Box, Python alike), so the keys that extend them see the same thing.
- What a person does to the selection of a filtered list acts on the rows it shows (`engine::FilterShownRuns`):
  clearing, copying, Ctrl+Enter and Ctrl+D did, but deleting whole rows deleted the hidden rows between them. A new
  action on a selection asks whether a filter hides rows in it. So does Excel's object model on an AutoFilter's list
  (measured, `data14_` to `data16_` cases): one value or formula written, `ClearContents`, `Clear`, formats, `Replace`,
  `FillDown`, `FillRight` and `Rows.Delete` touch the rows it shows (a formula moved to each run of them); deleting
  cells shifted up takes the shown rows whole, and inserting cells that shift the list is refused. Rows hidden by
  hand get everything from the object model, and nothing from a person while the filter is on: the ribbon's formats
  and Ctrl+D / Ctrl+R skip every hidden row then (`FilterShownRuns(..., true)`, `Document::ui_fill`; Bold over A3:D5
  with row 4 hidden by hand, measured 2026-12-05). Hidden columns too: a person's Clear, formats, Delete Sheet Rows /
  Columns and fills act on the cells they can see while the filter is on, the whole selection when none is visible
  (`engine::FilterVisibleCells`; a hidden column's data was cleared and deleted, feature walks f4-1, f4-25, f4-12). A
  person's command on a filtered sheet asks which hidden lines are in it, rows and columns, by filter or by hand.
  "While the filter is on" means the sheet's filter, not the rows it hides in the selection: Delete cleared rows hidden by
  hand (its call left out `every_hidden`) and a hidden column of A4:D5 while the rows the filter hid lay elsewhere
  (key_diff seed 16601). A rule written for one command's path is looked for in each command's own call of it.
  Measure a filtered list's rule both ways. An array of values and `Copy Destination` are their own rules. A table other than the first
  filters with its own `Table::filter`, not the sheet's: `FilterShownRuns` reads both, and a new rule about filtered
  rows does too (Delete and Ctrl+D wiped a second table's hidden rows). "Python acts on every
  row, as Excel's" was written here without a measurement, and a script clearing a filtered column wiped the rows it
  hid. The rows a filter hid (`AutoFilter::hidden`) follow inserted and deleted rows (`ShiftSheet`).
  "The rows it shows" means the rows a person sees: Rows.Insert while a filter hides rows inserts as many as are
  visible, a row hidden by hand counting as hidden, in the list and under it (macro_diff seed 708); counted from the
  filter's own record, a row hidden by hand was taken as shown.
  And what stops a fill over merged cells is asked of the rows the fill takes: FillDown, FillUp and FillRight over a
  filtered list did nothing when a merged cell lay wholly in rows the filter hides, where Excel 16 fills the rows it
  shows (macro_diff seed 717); one in a row shown still stops it. A rule a command checks over its range is asked again
  of the part a filter leaves it.
  And the runs of whole rows a filter shows are whole rows still: rows 2:3 over A1:A2 merged select 1:3, the run of
  row 1 cuts A1:A2, and Excel 16 leaves it alone as whole rows do, where a whole column's runs are blocks of cells and
  format it (data_diff seed 2601, `FormatAreas`). A rule about a selection's shape is asked again of the parts a filter
  leaves. So does Unhide Rows: a selection whose every row is hidden shows them all, the filter's too, where one that
  holds a shown row keeps them hidden.
  Several areas on a filtered sheet are the runs of rows they show, for the keys too: Ctrl+D over B3:B4,A1:A3 with row 2
  filtered out fills B4 and leaves A1:A3 (A1 and A3, two lines with nothing to take), a line in row 1 among them stops
  nothing, and the areas keep their order, where an unfiltered sheet's fill reorders them (key_diff seed 8401). A
  rule measured over several areas is measured on a filtered sheet too.
  "A line in row 1 stops the fill" and "stops nothing" were both measured, and both hold: only the first area (Excel's
  order, as selected) without a line to take stops it, on a filtered sheet too, and a later one is passed over (A1,D:E
  fills nothing, 2:2,A1,4:4 fills both rows; key_diff seeds 9901, 10501). Two rules that disagree are one rule not yet
  measured in the case that tells them apart (the area's place in the order).
- A paste that repeats the copied cells over a selection goes through `Document::PasteRepeated` (Ctrl+V,
  `Worksheet.Paste`, `Range.Copy Destination`): one copied cell over a filtered list fills the rows the filter shows,
  a block of cells fills every row, hidden or not (Excel 16, measured all three ways). Each path tiled with a loop of
  its own and wrote the copied cell into the hidden rows too.
- Cut / copy mode is `CopyModeOn` (the outlined cells): code that pastes the copied cells checks it, and an action
  Excel ends it with (Esc, typing, insert / delete) calls `EndCopyMode`, or a later Ctrl+V moves cells the user let go.
  Measured in Excel 16: the ribbon's Insert / Delete Sheet Rows and Columns end it, and so do the object model's
  Rows / Columns / Range.Delete, while its Rows / Columns.Insert inserts the copied cells and keeps it (Python's
  Delete kept it until then). `Worksheet.Paste` without a Destination fills the selection (measured too).
- State kept for the button after a paste, a fill or an insert (`last_paste`, `last_fill`, `last_insert`) belongs to
  one sheet: code on another sheet checks `.sheet` too, or one paste blocks that corner on every sheet.
- Grouped sheets (`[Group]`) get every edit made on the active sheet: a command that changes cells, formats, rows or
  columns loops over `GroupTargets(s, sheet)`, or the other grouped sheets silently miss it. Each thing an entry does
  besides its value is measured grouped, one by one: Alt+Enter's wrap and the column a typed date widens reach every
  grouped sheet, while the link a typed address becomes, Extend data range formats and a table's growth happen on none of them (Excel
  16, measured by keys 2026-12-13); YCGrid did the first four on the active sheet only and grew every sheet's table.
- A drag the right button started ends on the right button's release: code that ends drags on `!IsMouseDown(Left)`
  checks the button the drag began with (`view.right_drag`), or a right-drag ends on its first frame.
- Page Layout view draws the printed pages, not the grid: what the grid does on cells (fill handle, drag and drop,
  selection, editing) is redone on the pages through `render::GridActions` / `HandleGridActions`, never by assuming
  the grid underneath sees the mouse.
- A shape's handle reads a drag on the same curve it is drawn on, and a handle dropped where it is changes nothing
  (`test_coverage_shapes.cpp` checks every handle of every shape): the Block Arc's thickness and the Circular
  Arrow's handles read the shape's own ellipse or a circle while they sat on an inset one, and jumped up to 7 points
  when they were only clicked on a shape wider than tall.
- A mode that takes the clicks on the cells (Draw Borders' pen) gets a drag of its own in the grid
  (`GridOptions::pen`), never the selection's drag with the selection put back afterwards: the cells drawn over
  showed as a selection that jumped back on release, where Excel 16 never changes the selection (reported by a user).
- The areas a command selects are Excel's areas, not a tidy cover of the same cells: Ctrl+[ joins the precedents of a
  row across, drops one inside another, then joins those of a column down, and keeps areas that only overlap
  (B2:B5,B3:C6; key_diff seed 15201). The order of the joins is the rule: joined down first, or with the inner ones
  dropped first, the same cells came out as other areas, and Enter walks the areas a person sees.
  And the joins measured for one level were not those of several: Ctrl+Shift+[ (every level) gave A4:B4,C3,A1:A3 where
  Excel 16 gives B4,C3,A1:A4, since Excel takes the cells found from the last one back, each joining the first area it
  fits, which for one level happens to agree with "across, then down" (check_all 2026-12-20). A rule fitted to the
  direct key is measured with the Shift key over chains of levels.
  And over one area or several: dependents came area by area where Excel lists each level's together, a row at a time, and
  the object model joined them by a rule of its own (key_diff seed 18601). The keys, Go To Special and Range.Precedents share
  `Document::TraceAreas` now, checked over 22 random sheets (`excel_measured_traces.inc`): a rule read off a dozen cases one
  at a time was replaced in an hour by a model fitted to 265 random ones at once. Fit the order of a list that way first.
  So is what stops it: Ctrl+[ with a value active does nothing, and that rule had been given to Ctrl+Shift+[ too, which
  lists every level of the selection's formulas whatever is active (B2:E6 from a 1 in B2 over =A1+A2 in E6 selects
  A1:A2; key_diff seed 17401).
- What a key does again depends on what did it the first time: a second Ctrl+A from a blank first row of the region
  keeps the region only when Ctrl+A selected it (`Selection::ctrl_a_region`), and the same cells selected by a
  Shift+click or Shift+arrows go on to the whole sheet (Excel 16, 56 cases measured by keys, key_diff seed 15301).
  A state kept for a key's repeat is noted by that key and cleared by every other selection (`SelectCell`,
  `SelectRange`), never read back from what the selection looks like. A key that moves nowhere is no other selection:
  Shift+Enter in row 1 kept the row Tab typed, and Enter after it went back to its first column (key_diff seed 16701).
- A key that acts on "the selection" reads every area (`sel.areas`), not `SelRect` (the active area): Ctrl+[ pressed
  again after it selected B4,C3 asked C3 alone and found nothing. Test a key after a key that leaves several areas.
- Code that runs while an object is selected (keys, ribbon commands) must act on the object, not on the hidden cells:
  route shortcuts through `ObjectShortcuts` and wrap Home's commands (Copy, Bold...) the way `RegisterShapeCommands`
  does.
- An object selection (chart, shape, slicer) belongs to its sheet: code that reads it for the ribbon or a command
  checks it is on the focus sheet, or a contextual tab and its commands stay on another sheet.
- State picked per frame from the active cell (the active PivotTable) must stay while a dialog or drop-down opened from
  an overlay button is open, or its OK acts on nothing.
- A view's frozen or split part starts at `frozen_top` / `frozen_left`, and `v.first` / `h.first` is the lower
  pane's: code that freezes, splits or unfreezes keeps the one and moves the other (`UnfreezeView` scrolls back to
  where the frozen part began). Reading the origin from `v.first` while panes were already split put rows 1:3 out of
  sight, and unfreezing left them there. Excel's `ScrollRow` is the scrolling pane's when frozen, the top-left pane's
  when split (measured).
- What acts on "the selection" for a sheet (the Name Box, Go To, Python's Select / Selection) takes
  `AppState::ViewFor(sheet)`, the focused window's view, never `Win(sheet).view`: with a second window (New Window,
  Side by Side) the Name Box selected in the first window while the keys typed into the second one's cell.
- A dialog that works on the selection asks the questions the object model's method asks: Find and Replace took the last
  area picked (`SelRect`) and called a merged title several cells, so it searched the title alone and found nothing; it
  missed the grouped sheets, and Replace All changed the rows a filter hid, while `Range.Find` and `Range.Replace` had
  been measured and right for a month (feature walk f37). They share `Document::FindInAreas` and `FilterShownRuns` now: a
  dialog with a search or a loop of its own beside the method's is the place to look.
- A merged cell selected alone is one cell to every command that takes the list or the sheet around one cell:
  `SelRectOrCell`, never `SelRect(s).IsCell()`, which is false for it (Go To Special said "No cells were found.", Find
  looked in the title alone, a chart and Advanced Filter took the merged cell; Excel 16 searches the sheet, measured
  through SpecialCells and Replace; f37-13).
- Print Selection and `Range.PrintOut` print the selection's areas, each on pages of its own, without the sheet's own
  print area (Excel 16, measured by the pages of ExportAsFixedFormat); Print Active Sheets prints every selected sheet.
  YCGrid printed the last area picked, with the rest of the print area behind it, and PrintOut's range never left the
  request: the bridge read it for the PDF only (f37-14 to f37-16). A parameter Python sends is checked at the other end.
- What a window keeps by cell (Find All's list, a watch, a validation circle, a click action) follows inserted and deleted
  lines through `FollowShift`, called from `FollowStructureChanges`, and shows the cells as they are now: Find All's list
  kept the places and values of the search, and a click after a row was inserted went to another cell (f37-5, f37-7).
- An event that follows a state the UI changes in many places (the selection, the active sheet) is found by comparing
  that state once per frame (`TrackSheetEvents`), not fired from each code path: a click, the Name Box and Python's
  `Select` each missed `SelectionChange`. A Before* event never makes the UI thread wait for Python: `AskThenAct`
  acts on the host's answer a few frames later (2 s at most), and runs at once when no handler exists.
- A total belongs to a row or to a column: AutoSum asks which (`total_of`), since a row's total is a plain number to the
  column it stands in (E7 under E2:E6 of =SUM(B2:D2) is =SUM(E2:E6)). A command people use from many places (one cell,
  cells picked one by one, under totals, beside numbers) is measured from each of them, not from its first case.
  A total of another range is one only when that range starts at or above the top of the numbers it stands among
  (=SUM(D:D) is, =SUM(7:7) under a 7 isn't; 102 layouts fitted, key_diff seed 9701), the next total is looked for above
  the cells one adds up (two =SUM(D:D) one over the other are one), and while a filter hides rows the totals are the
  SUBTOTAL(9, ...) ones AutoSum writes there and a SUM is a number (seed 10501). `total_text` says what a total is.
  And what a number is differs by the path: whole columns cut at the active cell count TRUE as one, where one cell's
  AutoSum stops at it (seed 10601): a rule about values is measured on each path that reads them.
  The range it proposes is a range like any other: it takes in the merged cells it cuts (B5 under B3:C4 is
  =SUM(B2:C4); seed 14201). A rectangle a command makes for a person is asked what a selection of it would be.
  And the totals one cell's proposal stops at stop a selection's totals too: over C1:D7 each column's total starts after
  the lowest subtotal in it (=SUM(D5:D6) under =SUM(D2:D3) in D4), where YCGrid summed every row from the top (seed 14401,
  `scripts\autosum_diff.py`). A rule found on one path of a command is measured on its other paths the day it is found,
  with layouts that hold one special cell at each place first, then random ones: random columns of five formulas
  differed in 66% and no rule could be read from them until one cell at a time showed it.
  And when a selection leaves no cell free for its totals (7 Ctrl+Entered over all of row 7), the active cell takes its
  own proposal in place, or is edited when it has none: YCGrid wrote nothing and moved the active cell (key_diff seed
  14701). A command's last resort ("nothing to write") is measured too, not only the cases where it writes.
  And a selection whose labels leave one number is that one cell: it is edited with its own proposal (MSFT, 20 in A3:B3
  proposes =SUM(B2) in B3), a line of labels edits its last cell (key_diff seed 16561, 139 blocks of a list); the
  search for a free column to the right was written for two numbers or more and wrote =SUM(B3) in E3.
  And where the selection is changes the rule: a block of filled cells in a table's data under its first row takes
  its first cell's =SUBTOTAL(109, ...) moved to each cell, over the values (A3:C3 of a table), where the same block
  of a plain list gets row totals beside it (key_diff seed 13101); five such cases sat in the fixture as known for
  days. A known difference is a rule not measured yet: measure its neighbours before marking it.
  A rule found for whole columns among other areas is measured for whole rows, not mirrored, and a rule fitted to one
  sheet is checked on another before it is kept: the rows' rule fitted to 48 cases on a list failed 20 of 36 on a
  second sheet (an empty row, the active cell outside it), and after a refit 3 of 36 on a third (key_diff seed 14901).
  What a total is depends on the question: while a filter hides rows only SUBTOTAL is one to add up (seed 10501), but
  a SUM still stops the numbers going up and is a total right above (D4 under =SUM(D3:D5) beside B4:C4 is
  =SUBTOTAL(9,B4:C4)), SUBTOTAL is one on a plain list, and a row's total stops plain numbers under it (=SUM(D3), not
  =SUM(D2:D3); key_diff seed 15601). One rule fitted to one question was read as the answer to all three: a rule
  about which cells count is measured for each use of it (the totals added, the run's end, the cell right above).
  And only a total of its own row stops them: the first fix stopped at any total, and nine measured cases with a
  =SUM(B2:B4) or =SUM(2:2) above a 7 (=SUM(A1:A2) in Excel) failed the replay; a fitted rule runs the whole replay.
  And its functions differ: only Sum has earlier totals to redo or step over (SUM, SUBTOTAL(9, ...)); to Average, Count
  Numbers, Max and Min every formula is a number, so Average pressed twice writes a second row (feature walk f4-18, 1,232
  sequences measured, `scripts\autosum_presses.py`). The rule measured for Sum had been written as "of the same function".
- A command that writes results beside the selection (AutoSum's totals) finds the cells it may write first and never
  writes over a value or another formula: AutoSum over B2:C4 wrote its totals over the label in B5 and over D4's
  formula. Measure where Excel puts them instead (the first free row, a total already there redone).
- A command over a selection is measured on whole columns, whole rows and the whole sheet too: AutoSum over the
  whole sheet wrote a total in every row and every column (a million formulas), where Excel 16 writes none and
  edits the active cell with that cell's own proposal (`=SUM(C5:C9)` in C10 under numbers, `=SUM()` in A1, read from
  its formula bar); whole columns get their totals in the last row, whole rows in the last column (measured,
  chaos seed 5324). Measuring it took a hidden Excel left editing: COM refuses every call then, and a posted
  Escape to its `EXCEL7` window ends the edit, so the probe could read what was written. Each of a command's cases
  is measured on them, not only its first: whole columns whose last one is empty got a row total in every row (a
  million again, chaos seed 5643), where Excel writes them as far as the data (`CommandBars.ExecuteMso("AutoSum")`
  in a hidden Excel writes a range's totals, readable through COM). Among other areas a whole column that holds the active cell gives
  no last-row total: the active cell gets one, from the column's first row to the cell above (F2,D:D with D2 active
  is =SUM(D1) in D2, key_diff seed 7958; measured through ExecuteMso, as the key probe never reads row 1,048,576). So did the filter key's search for a list's first row
  (Ctrl+Shift+L on whole columns, basics seq554339). Clamping a walk to the used range is no bound:
  a value in the sheet's last cell makes it the whole sheet, and AutoSum over D5:XFD1048576 asked 17 billion cells
  whether they held a number (basics seq539251). A question over a selection's cells asks the tiles that hold
  something (`ForEachCellInTiles`), never each cell of a rectangle.
  A rule widened from blocks to "any selection whose first cell..." is run over whole rows the day it widens: the
  table AutoSum rule took a row header's 16,384 cells and YCGrid froze (basics seq685234, the day after it merged).
  And a block to the sheet's end is no whole column: Ctrl+Shift+Down under 7 in A7, then Alt+=, writes =SUM(A7) down
  to A1048576 in Excel 16, where YCGrid stopped at the used range as for A:A (key_diff seed 16201); written as one
  formula filled down (`FillFrom`), never a million entries made one by one on the UI thread.
  It fills only under a number: B8:B1048576 under a blank B7 edits B8 and writes nothing (key_diff seed 17101). The
  first rule was measured with 7 right above the block, and a rule measured beside one neighbour is measured with
  that neighbour blank. And it is a column total's rule: F4:F1048576 beside numbers in A1:C6 takes a row's total down to
  the last row, measured the same day, and the fix edited F4 instead (check_all 2026-12-21). A rule added to one of a
  command's proposals asks which proposal it was measured for.
- A dialog and the object-model method behind it are measured apart, by keys and through COM: Ctrl+T's Create Table
  refuses a list its AutoFilter filters and proposes the region without a last row of totals, where
  `ListObjects.Add` takes the filtered list over (Excel 16, measured 2026-11-29); YCGrid's dialog had followed the
  object model's rule, and the totals row became a data row. So does a key and the method that makes the same thing:
  the row Tab adds in a table's last cell takes what each column's rows share, as a growth, where `ListRows.Add`'s takes
  the row above's (key_diff seed 16501); YCGrid's Tab called the method and left 0% under a lone 0% cell.
- A key the grid handles checks the modifiers a shortcut adds to it: Ctrl+PgDn switched the sheet (main.cpp) and the
  grid's PageDown, which asked only about Alt, paged the sheet it left a screen down at every switch, unseen until a
  person came back to it. Alt+Enter moved down as Enter and Alt+Home went to column A, where Excel 16 does nothing
  (measured by keys posted to its sheet window). Test a shortcut by the state it leaves behind as well as the one it
  makes, and measure a key with each modifier before letting it fall through to the plain key's action.
- Typing is not a command: F4 / Ctrl+Y repeat the last command (`AppState::repeat_id`, noted by
  `CommandRegistry::on_run`), and an entry is neither repeated nor ends what they repeat. A "Repeat Typing" written
  as Excel's without a measurement typed a cell's old value over the next cell after F2, Enter, F4.
- What a key does after an engine `Call` reads the sheet from before the call, or `Sync`s first: `Call` returns before its
  snapshot is out, and `Engine::Current()` right after it is the old or the new one by the machine's load. Tab after an entry
  that grew a table went along the table or past it, one time in five under load, and neither was Excel's rule for both
  directions of growth (`SheetToMoveOver`). A measured case that fails only when other checks run beside it is such a race:
  replay it from a dozen processes at once (`tests.test_excel_keys` 3101) before calling it a flake.
- A key that acts on the selection asks whether the selection is in a table: Excel gives a table its own steps
  (Ctrl+Space its column's data, then the column with its header and totals; Ctrl+A its data, then the table;
  Ctrl+- and Ctrl+Shift+= its rows or columns without a dialog, `SelectionTable` / `TableRowsCols`), all measured by
  keys. YCGrid had taken whole columns and opened the Delete dialog there since tables came in. Measure a new key in
  a table, and on its header and totals rows, before calling it done. "The selection is in a table" means its active
  area among several: F2,B3 with B3 in a table makes Shift+Space F2,A3:D3 and Ctrl+A F2,A2:D6 (key_diff seed 8301),
  where YCGrid asked the table question of one area only and took whole lines; measure a table key after a Ctrl+click.
- A rule measured on one cell is measured within a selection too, and a rule about a table's edge on its edge as shown:
  Enter left a hidden active cell alone only when one cell was selected, and within column D it went down (as far as
  C100004 from a hidden C3), and Shift+Tab wrapped from a table's column A but not from B with A hidden (key_diff seed
  7961; Excel 16 leaves the one and wraps from the other).
- Where Tab goes from one cell is `render::TabTarget`, for Tab on the sheet and Tab ending an entry (`MoveActive`)
  alike: a protected sheet's next unlocked cell, a table's next row from its last column, a row added from its last
  cell. Tab after an entry kept a rule of its own and went to the locked cell beside it, and neither knew tables.
- Enter and Tab move by one function (`render::StepInSelection`) on the sheet and after an entry, and Shift's keys by one
  (`extend` in grid.cpp): the edge that moves is worked out from the active cell, never from an anchor kept beside it.
  Whole lines that cut a merged cell take it in before the edge moves (B:B over B3:C4 is B:C, Shift+Right B:D; key_diff
  seed 7962): they are left uncut only while nothing extends them. So does a block a Shift+click left cutting one (A1:G3
  over B3:C4, Shift+Down is A1:G5, seed 11001): measured on whole lines first, the rule was written for them alone.
  Each had a copy that knew less: the entry's Enter went onto hidden rows, the anchor's Shift+Right left the active cell
  outside the selection. A merged cell is left along the row or column the keys came in by (`Selection::in_r`, read
  through `CameIn`, cleared by `SelectCell`). So is a merged cell pointed at with the arrows while a formula is typed
  (`EditState::kp_in_r`), and Excel makes the cell it came in by the start of later pointing, and gives the move after
  the entry its column (Enter) or row (Tab) (`kp_from_*`; key_diff seeds 7926 and 7929, 161 sequences measured): a rule
  about the active cell is measured for the pointed cell too, with each arrow, a click before it, and each key that ends
  the entry. A rule fitted to arrows alone ("across the arrow's way") held for 140 and failed the first clicks.
  All 161 started from one cell selected: within several cells (areas or a range) Enter and Tab move as usual, and the
  place stays with the selection, through Enter, Tab, Shift+arrows, typing and formats, for every arrow after it
  (`Selection::pt_r`; E6,D4, = click B2 Down into B3:C4 in D4, Enter, Up is B5; key_diff seed 8601, 168 sequences).
  A rule measured from one cell is measured within a selection too, and over the keys after the one that ends it.
  And over each way into the merged cell: a plain arrow's place stays through Ctrl+. (Right into B3:C4, Ctrl+., Down
  is B5), a Ctrl jump notes none (Ctrl+Right into it, Ctrl+., Down is C5; key_diff seed 14801, 193 sequences); a first
  fix that dropped the place at Ctrl+. passed the case found and broke 13 others.
  And the place the keys came in by is used up by the entry's first pointing: Left from D4 into B3:C4, then = Up points
  at C2, but =sum( Up , Left ) is =SUM(C2,A3) and Enter goes to B5 (key_diff seed 16561): a remembered place is
  measured for the second use as well as the first. A click is a pointing too: C2, Enter into B3:C4, = click E5, Enter
  is B5, where the fix for arrows alone left C5 (key_diff seed 16861); a rule about pointing is made where every way of
  pointing meets, or measured for each.
  And the place outlives the merged cell: a column inserted or deleted beside it, Ctrl+Space and Enter, or Tab take the
  active cell out of every merged cell, and the next arrow and a pointing arrow still go from the place (Left from D4
  into B3:C4, a column inserted, then = Left points at A4; key_diff seed 17001): a kept place is dropped by what makes
  a new one, never by leaving the merged cell.
  The merged cells that make the active cell's rows are those crossing its row itself, not those chained across them: B2:J4
  with B2 active over F2:G3 and B3:C4 is rows 2:3, and Ctrl+Shift+Up moves the bottom edge (key_diff seed 15801). A loop that
  grows a set "until nothing more joins" is a rule of its own, measured with a chain before it is written.
- A click that is not on a cell (a header, the corner) while an entry is typed ends the entry too, and while a formula is
  typed it points: each clickable part of the grid asks both (`pointing`, `edit.active`), or a typed value is lost.
- In Enter mode a key that moves on the sheet ends the entry, then does on the sheet what it does there
  (`GridActions::nav_key`, replayed through `GridView::nav_replay` once the editor is gone): the sheet's key code is
  the one place a move is made, never a copy of it in the editor (Ctrl+Home moved the caret, Shift+Right moved one
  cell and the next typing went into the wrong cell).

- What the grid noted while drawing (the active cell's shown text, `GridView::active_shown`) names the cell it was
  drawn for, and a reader checks it: an active cell a filter hides isn't drawn, and Increase Decimal took the text
  of the cell active before it (2.25) and gave 0.000 where Excel gives 0.0 (data_diff seed 913). A frame count alone
  says when it was drawn, not what.

### Engine, commands and the file format

- What only one workbook per YCGrid makes global (the 1904 date system, `formula::SetDate1904`; the calculation's
  thread limit) is set by the Engine from the Document it runs, never by every Document: an importer's temporary
  Document would set it back, and unit tests reset it in `test_listener.cpp` so one case's setting doesn't reach the
  next. It is set before the Document is made (`WithItsDateSystem`): the constructor calculates every formula, and a
  1904 workbook opened in a 1900 session kept =DATE(2024,1,1) at the 1900 system's number.
- A setting that changes what a number is (precision as displayed) is applied by every path that stores one: a typed
  value (`SetValue`, `SetValues`), a result (`StoreResult`), each cell an array spills (`UpdateSpill`) and a step's
  cells at Commit; turned off, it calculates the formulas again (Excel 16, measured). Rounding to what a cell shows
  reads the formatter's own digits (`RoundAsShown` through `SplitDigits`), never a second rounding of its own: the
  binary `round(x * 100)` stored -75.19 for a cell showing -75.20 (gaps_fuzz seed 61311).
- A value derived under a cell's format (precision as displayed rounds a result to what it shows) is derived again
  when the format changes, in the step and in its Undo and Redo (`CalculateUnderNewFormats`): a spilled value kept
  the old rounding until a reopen calculated the array again (doc_fuzz --xlsx --gaps seed 24006751937).
  So does an array entered with Ctrl+Shift+Enter, calculated at its anchor: a format on D6 alone
  of {=A1:B3*2} in C6:D8 kept the value rounded to the old one (doc_fuzz --gaps seed 24037631667); a rule found for
  dynamic arrays is asked of the other kind the day it is found.
- What a person's action leaves out is left out on the person's path, never in the shared primitive: a protected
  sheet's hidden formula copied off it is its value (Excel 16, measured), done in `CopyShown` (Ctrl+C, Range.Copy),
  since `Copy` also serves a sort, the fills and the tables, which would have lost the formulas they move (finder
  f26-16). So does printing: the blank pages after the last one that prints something are dropped by the print paths
  (`TrimTrailingBlankPages`), not by `LayoutPages`, which the Page Layout view draws and types into (finder f28-3).
- What only one path does goes where that path is, not where every path meets: a formula entered on a sheet whose
  calculation is off shows 0, and that 0 set in `RegisterFormulaCell` (Undo, moves, copies and inserts register
  formulas too) made Undo there show 0 (doc_fuzz --gaps 700022). Ask which paths reach the shared code first.
- The other way round, a rule measured for every path is not patched onto one: Python's Ungroup put back the hidden
  rows `Document::GroupOutline` had shown (the bridge's `HideAgain`), so Alt+Shift+Left kept showing them, and the
  same patch made Python's Clear Outline keep rows hidden that Excel shows. Measure the rule through the UI and the
  object model both, and change the Document.
- A calculation that stops part way (an interrupt) leaves nothing taken out half done: the cells a cycle set aside
  (`cycle_aborted_`, out of the pending set) wait again, or the calculation that goes on finds no circular reference
  (doc_fuzz --gaps 763382). A new early return from `Recalc` puts back what the pass took out.
  A cell put back to wait is not a cell that changed: `AddPending` also marks what reads it (`new_pending_`), and the
  arrays a cycle had just settled read the cell they had set aside, met each other again and set it aside again at
  every pass, so it kept a value from before Undo after 64 passes (doc_fuzz --more seed 24012051213). What waits again
  for a calculation already marked its readers comes out of `new_pending_`.
- The corpus is a test like any other: `check_parallel.py --only doc_fuzz,doc_fuzz_more,...` replays it in seconds,
  and a change to the calculation runs it before its commit; a stream that had passed failed unseen for days between
  full checks.
- What a report shows and what reads it are one computation: GETPIVOTDATA under a Top 10 summed every item while the
  report showed the filtered ones (`PivotReport::kept_records`). A new filter of the report is applied in the lookup
  too, and measured for drill-down apart (Show Details ignores value filters in Excel 16). Show Values As is read from
  the report's own cell (`PivotLookup`): worked out again from the sums, Difference From gave the month's sum.

- A choice the UI makes on what the engine will have done (F4 and Ctrl+Y: Redo or Repeat) reads
  `Engine::UserActionsPending` and the engine's latest snapshot, not the frame's: a format posted the frame before is
  in no snapshot yet, and a Redo "enabled because the frame is behind" swallowed the key.
- Undo only the step your own action made: read `Document::UndoDepth()` before `Begin` and after `Commit`; an action
  that failed changed nothing and left no step, and a blind `Undo()` takes back the user's previous edit.
- A counter read before and after a command (refusals, changes) is per Document: a command that replaces the workbook
  (`Engine::Replace`) starts a new one at 0, so compare the Document too or the unsigned difference reports old events.
- A result handed back across threads goes back after everything the caller reads with it is done: `Engine::Call`
  set its promise inside the command, before the engine added the command's refusals to the request's
  `BlockScope`, so the bridge sometimes saw 0 and a write refused by protection reached Python as done (a unit test
  failed only under the coverage runner). `Call` answers through `PostThen` now.
- A thread id that says "this is the worker thread" is set before the thread starts (`Engine::Start` stores
  `thread_.get_id()`), not inside it: until the new thread ran, the caller still counted as the engine, so a
  `Call` right after `Start` ran beside the engine and was never published.
- A merged cell is one thing to every operation, measured in Excel (`merge2_` cases): cells shifted across part of it
  unmerge it (`ShiftSheet`), a merge over part of it grows to take it (`Document::Merge`), the fill handle repeats it
  (`AutoFill`), and Python's ClearContents or FillDown over part of it is refused or does nothing. A new operation
  on a range asks what it does to a merge it cuts. So do the questions about a range: the current region counts a
  merged cell that holds something as filled throughout (`CurrentRegion`), Go To Special gives it as an area of its
  own, and a method that takes "one cell" for its list takes one merged cell too (`_one_cell`, not `_cell_count`).
  A rule about a merged cell is measured for each way it can lie against the operation: inside, across a near and a
  far side, thicker than the line read. FillUp from a line a merged cell crosses read it cell by cell, which Excel does
  only across the far side (across the near side the line starts at the merged cell, thicker it changes nothing;
  `range.fill`), and a cut kept merged a cell whose old place the destination covered, where Excel unmerges it
  (macro_diff seeds 407, 408). And one line deep is not every depth: Remove Duplicates was written from rows merged
  across ("the merges move with their rows") and was wrong for 2x2 blocks, where Excel leaves every merge in place and
  splits those reaching the cleared rows, while Sort moves such blocks as records; a fill's partial last repeat is
  refused for a deep merged cell and not for rows merged across (macro_diff seeds 503, 504). Measure a merged-cell
  rule with blocks one line and two lines deep along the operation.
- `Document::Merge` is Excel's command: the first value in reading order goes to the upper-left cell and every cell
  takes that value cell's formats (measured). An importer records a file's merged areas with `AddMergedArea`, never
  `Merge`, or the cells the file saved under a merge lose their values and formats.
- Sort, Remove Duplicates and filters find their range with `FindDataRange` (a table's data body, the AutoFilter's
  list, the region, the selection with Excel's Sort Warning): never a fresh `CurrentRegion` guess per command.
- A data tool is measured in all its modes before calling it done, not only its default: `scripts/excel_basics_cases.py`'s
  `data12_` cases found Subtotal's summaries above (the grand total's range, the formats of inserted rows), a second
  Subtotal kept beside the first (its grand total's place) and Advanced Filter's computed criteria (never worked out
  per record) wrong, and Consolidate's functions other than Sum wrote 0 where Excel leaves a blank.
- A tool that makes a new sheet (Forecast Sheet, reports) checks everything it can refuse before it adds the sheet:
  Forecast Sheet refused an early Forecast Start after adding its sheet, and an empty sheet stayed before the data's
  (where the next command on "the first sheet" then ran).
- What a command looks for in a list it asks of every row of it, the first one too: Remove All and Subtotal's Replace
  delete a row with a SUBTOTAL formula when it is the list's header or a total right above it (B1 =SUBTOTAL(9,B3:B7) over
  A2:C7 is part of the region; Excel 16, macro_diff seed 804). The loop started under the header, as a list's data does.
- A tool that inserts rows and writes formulas (Subtotal) inserts every row first, then writes the formulas at their
  final places: a formula written before an insertion above it moved but kept waiting for a calculation at its old
  place.
- A circular reference without iterative calculation isn't calculated: its cells keep the values they show, a formula
  typed (the one closing the cycle, or one reading it) shows 0 (`fresh_formulas_`), a formula copied or filled shows
  the value it was copied with, and what reads the cycle isn't calculated either (`cycle_block_`) and keeps its value
  (Excel 16, measured 2026-11-15: COUNTA, SUM and COUNT over their own cell are 0, ROWS isn't a cycle); otherwise
  each calculation read its own last value and `=C1+1` grew by one every time.
  It stays uncalculated at the later calculations too (`cycle_readers_`): a formula reading such a reader keeps its
  value when another of its inputs changes (D6 =SUM(D2:D5) over D5 =B5*C5 kept 220 after D3 changed, Excel 16
  measured); YCGrid blocked the readers for one calculation only, and a replay passed while the edit happened to be
  calculated with the step before it (basics rand_043). A rule about a cycle is measured over two edits, not one.
  A cycle is what a calculation reads, not what a formula names: a range read in reading order stops at the first
  error before its own cell (SUM, not COUNT), so `=SUM(2:4)` under an error in row 2 shows that error, and an array
  with a formula that read each other's other values settles value by value (`SettleArraysTogether` takes formulas of
  one cell). A test that a cell shows 0 for a cycle reads its text: `N()` of an error value is 0 too.
  So does a range through which the cycle would close at another cell: B5 =SUM(D:D) with D5 =B5*C5 under D3's #VALUE!
  shows #VALUE! (Excel 16, key_diff seed 9301), where YCGrid calculated the waiting D5 first and met B5. The formula a
  cycle closes at is calculated once more reading its ranges in reading order (`ordered_waits`) before the cycle is
  believed; done for every read, it would walk a range again at each cell that waits in it. Only a try that gives a value
  says "no cycle": one that waits for another cell is the cycle as found (key case 6996: {=A1:A4*2} tried again waited
  for A1's own cycle, was set aside as its reader, and =SUM(B:D) in A2 showed 57 where Excel shows 0; found by the
  daily check, a day after the fix). A fix to the cycle rules runs the whole key replay before its commit.
  Nor is a try that waits for a cell off the stack: that cell (not calculated yet, no part of the cycle) is calculated
  first and the try made again. C6 =SUM(9:29) under H13's #VALUE! with B26 =SUM(4:6) was reported circular after a full
  calculation only, which met C6 through B26 before H13 (calc_fuzz seed 7837): a cycle rule is checked after a full
  calculation too (`RecalcAll`), whose order differs from an entry's.
  With iteration the cycle's cells are calculated again at every recalculation after an edit or F9: MaxIterations
  rounds, each cell once in order (`ResolveCycles`), as Excel (measured to the last bit).
- A reference a shift moves is checked against the sheet's edge where it is moved (`PastEdge` in `AdjustAst`): pushed
  past XFD it is #REF! (a range's end stops there), as Excel's, or its text reads #REF! while the formula keeps an
  offset past the sheet, and two formulas of one text became one only after a save and an open (doc_fuzz seed
  33240081). Rows follow `ShiftSheet`, which grows the sheet past its rows only for what the sheet holds there: a
  reference pushed past an empty last row is #REF! as Excel's (=A1048576 in A1 after two rows inserted above read
  =A1048578; macro_diff seed 801, `ShiftSpec::row_edge`). What grows on demand asks whether it grows this time.
- What the engine does after every command is what a change needs: a command that only reads (ui.state, the
  status bar's sum) recalculated every volatile formula, and a million =TEXT(NOW(),"yyyy") made each request wait
  3 s (chaos seed 8248); volatiles wait for a change (`changes_`) or F9. Time requests after a large volatile fill.
- What a structural change calculates again is what it reaches: rows inserted on one sheet found every circular
  reference of the workbook again with all its readers (`AdjustFormulas`), and a cycle read by two million formulas
  made each row or column inserted anywhere take 9 s (macro case 4324, a replay shard past its hour). A cycle wholly
  on other sheets, none of whose cells the shift changes or calculates, keeps its cells and readers. Time a row
  inserted on another sheet beside a large cycle, a large spill and a million formulas, not only on the sheet itself.
  So does what a change registers again: a row inserted, a table added, resized or filtered and cells cut and pasted
  each rebuilt the whole workbook's dependency index (`RebuildAll`), the table's and the move's calculating every
  formula again too, and beside =RC[-1]&R[1]C down two whole columns on another sheet (a cycle of a million cells) each
  took 20 s (macro cases 7983 to 7990, a replay shard past its hour). A change on one sheet goes through
  `RebuildSheetDeps` / `RebuildForSheet`: that sheet's formulas and what reads it, found in the index before the change.
- Finding what to calculate grows with the formulas, not with their chain's length: `Propagate` marks a cell it finds
  in the round's own tiles at once (`ChangedCells::Mark`), so a chain of a million formulas down a column takes a
  round per tile; a round per cell, each scanning its tile's entries, made Ctrl+' over the chain's first cell take
  7.5 s (basics seq430649). Time an edit at the top of a long chain, not only a wide recalculation.
- An array's cells are blocked with its anchor: what reads any cell of an array whose anchor is in a cycle waits as a
  reader of the anchor does (`CycleSpillAt`, in the cell and range reads alike). Only the anchor's key was in
  `cycle_block_`, and `=SUM(D2:D5)` over part of a circular `{=C2:D3+1}` was calculated from its zeros where Excel 16
  keeps the value it shows (cyc_array_self). An index keyed by a cell (blocked, pending) says what it means for the
  cells an array covers.
  So does a formula marked to wait: `Propagate` marks the readers of every cell of a waiting array, not only of its
  anchor. A2 =B3*2 under {=A1:B3*2} in B1:C3 kept its old value while the array waited for A3 =IFERROR(1/A2,"x"),
  A3 read it, and the cycle was found or not by the order the cells were met in (=SUM(A1:C5) in A9 calculated A2 in
  the same pass and no cycle was reported; doc_fuzz --xlsx --more seed 24033372099). More cells waiting at once meet
  a cycle earlier: A1 =SUM(B3:D5) now waited with {=A1:A4*2} in D1:D4, the pair was found before A2 =A$1, which reads
  A1 and which D2 reads, and A2 was set aside as their reader; the settling value by value stopped at it, and A1 and D1
  were reported circular where Excel 16 shows 40 and 80 (key fixture 8286). A reader the settling waits for is settled
  with them: a change that makes more cells wait runs the whole key replay before its commit.
- Part of an array formula (Ctrl+Shift+Enter) can't be changed, by the UI, Python or a structural change: the engine
  refuses (`BlockReason::Array`), not only the UI's typing; a row inserted through the array resized it. Its anchor
  alone is part of it too (Excel 16 changes nothing there, measured): let through as "a range written cell by cell",
  a plain formula took the anchor while the array's record and its other values stayed, and a formula reading them
  was never calculated again (doc_fuzz seed 17241693). A write that replaces the array covers all of it.
  What an entry replaces goes once the entry is taken: an entry over an array of one cell emptied it before the formula
  was read, and -A1:, refused and given up with Escape, lost the array Excel keeps (key_diff seed 17301). A step that
  clears before it writes checks everything that can refuse the write first.
- So is an insertion or deletion of rows or columns through a PivotTable report (`RefusePivotShift`, Excel's "...it
  will affect a PivotTable"): lines that hold all of it move it or delete it with them (Excel 16's object model,
  measured 2026-11-16: Rows.Insert / Delete and Columns.Insert inside the report raise, Rows(1).Insert above it moves
  it a row down). A row inserted inside the report stretched it over an empty row. A new object that owns cells (a report, a spill of its own) asks the same
  question in all six structure entry points, not only where the UI calls them.
- A permission a protected sheet gives (AllowDeletingColumns, AllowFormattingCells) still asks the cells it changes, as
  Excel 16 does (measured): deleting columns asks that every cell is unlocked, as deleting rows did (columns of locked
  data were deleted), Clear Formats asks the cells' locks and not the formatting permission, and what protects a cell
  (Locked, Hidden) is no format at all: `ChangesProtection` refuses it in ModifyStyle whatever is allowed (a script
  unlocked a locked formula and wrote over it; feature walks f9-3, f9-4). The rows' rule and the columns' are one
  question asked twice: a fix to one is looked for in the other.
- Text is UTF-8: a wildcard `?` is one character and a scan for a match starts only at a character's first byte
  (`WildcardMatch`, `FindAt`); `?` taken as one byte made COUNTIF of a family name and `?` find nothing. Case is folded by
  `formula::FoldCase` (beyond ASCII, same UTF-8 length) wherever text is compared, in formulas and in the engine
  (`engine::Lower`, Find / Replace, filters, rules); a local ASCII-only lowercase drifts from it.
- A command made of several writes (AutoFill: a paste a cell, then the source's merged cells repeated) asks once
  for all it writes before any of it (`Refuse` over the fill's target): its pastes refused one by one over part of
  an array while the merges were made anyway, a change without an Undo step (doc_fuzz seed 11652641). Excel refuses
  a fill as a whole too: one locked cell in a protected target leaves the unlocked ones empty (measured).
  So does a command that inserts cells as one of its steps: `InsertCells` answers false when it refused, and the
  command asks `RefuseInsertCells` before its first change. Ctrl+T without headers over part of a filtered list had
  its header row's insertion refused and made the table anyway, a formula turned into header text (basics seq2708);
  a table's header and totals rows, ListRows.Add and a bound table's growth wrote over the cells in the way the same
  way. The cells a command inserts take what that command gives them, measured, not Insert's default (the row above):
  a table's header row takes the formats of the row under it, its conditional formats as rules of their own and no
  validation (macro_diff seed 717: bold A2:C2 above a table in A3:C6 made its header bold, a rule on A1 joined it).
  A table over part of the sheet's AutoFilter list is refused, one over all of its header row and columns takes
  it over, its criteria kept only when it is the list (Excel 16, measured). The list is what Excel reads back:
  an AutoFilter set on whole rows or columns goes as far as the data when it is set (`SetAutoFilter` applies
  `AutoFilterExtent`; `3:4` over data in A1:H7 is A3:H7), or the table rule refused a table Excel makes.
  A command over several areas asks every area first too (`RefuseRowsCols`, `RefuseInsertCells`,
  `RefuseDeleteCells`, as `InsertOrDelete` does): Delete Sheet Rows over two areas deleted the first and refused the
  next. And what picks a refusal's message (the `block_*_` kinds) is set by a refusal only: `CountBlock` clears every
  kind and the refusal sets its own; `Refuse` cleared some on each call, refusing or not, and the second area's allowed
  check made the UI say "protected sheet" on a sheet without protection (basics seq270330).
- AutoFill reads a lane of two or more cells of one kind (one list's items, one prefix before a number) as one
  series whose step the cells show (`LaneTextSeries`, numbers through `TrendLine`): stepping each cell by one a
  round turned `Jan`, `Feb` into `Feb`, `Mar`, `Mar`. Test a fill from two or more cells, not only from one.
- AutoFill splits a lane of mixed seeds into runs of one kind (`FillKind`: General joins any number format, but
  numbers, currency, percentages, dates and times in their own formats don't join; texts of one series; a formula
  ends a run and is only copied), each going on by its own step: 103 of 300 random fills differed from Excel while
  the lane was taken as one series or a formula stopped it. Test fills that mix kinds, not only one kind a lane.
  Blanks are part of the rule: those around the numbers repeat in their places and the series is the numbers' own
  span (its period), and a run with blanks inside, among other seeds, goes on as that run alone (`PlanFillLane` on
  the span). Taken by their places in the whole lane, or as numbers in order, 18 of 33 lanes with blanks differed
  (macro_diff seed 437): measure a rule over blanks before, inside and after the seeds, not only between them.
  A run's step of 0 is a step, not "repeat": `run_step != 0` stood for both, so 20, 10, 20, ab copied its seeds
  where Excel fills the flat fit (16.67) three times (data_diff seed 915). A value that can be 0 never doubles as
  the flag that says whether it was worked out (`run_fit` is NaN until it is). Nor is General (number format 0) "no
  format": a calculated column carried the typed cell's format only when it wasn't 0, and a row's 0% stayed on the
  filled cell where Excel 16 gives it General (key_diff seed 14501).
- A number AutoFill works out is kept at 15 significant digits, as Excel's (`series15` in `Document::AutoFill`,
  measured through Range.AutoFill of every type): 0.1, 0.2 fill exactly 0.3, 0.4, where the sums left
  0.29999999999999993, shown as 0.3 and compared equal, while =INT(A4*10) gave 2 and Excel 3. The measured replays
  compared values within a tolerance and never saw it: compare a number a series makes by its exact value.
- AutoFill of dates by a unit (Fill Months, Years, Weekdays) moves seeds that aren't a series in it one unit a round
  (the first by the unit, the others by as many days); blanks repeat and don't split a series. Test fills with two
  or more seeds, with blanks, and with each fill type, against Excel's measured results (`test_basics_fill.cpp`).
- Everything a command changes goes into its one Undo step: a second `engine->Post` beside the `PostUser`
  (the rows a bigger font grew) changes the workbook where no Undo reaches it. Post without User only what
  isn't the workbook's content. A part of the workbook changed directly (`merges.mut()`) is noted
  (`NoteTouched`, `NoteFormat`) even when nothing else in the step changed: the merged cells AutoFill repeats over
  empty cells changed the workbook without an Undo step (doc_fuzz seed 17480302).
- The undo list is bounded by what it holds, not only by its count: each step keeps the cells it replaced, and 40
  fills of a million formulas held 21 GB until memory ran out (finder f21-5). `Document::undo_cell_budget` drops the
  oldest steps past it, the newest always kept; a new kind of step counts its cells (`UndoEntry::cells`).
  What a step holds is the version it keeps, in the tiles that version has where the step wrote: counted by the
  rectangle, a format over a sheet with a value in its last cell weighed 17 billion cells, and counted in the current
  sheet, Ctrl+D down the whole sheet weighed 16 million and dropped the steps before it (basics seq103). A budget is
  measured on the case it guards and on the largest operation a person makes over empty cells.
- A rule's formula is written for its first cell: when an edit takes that cell, the formula is read as the rule reads
  it at the cell that becomes first (`read_at` in AdjustFormulas), and when part of the range moves differently from
  the cells its formula reads, the part becomes a rule of its own with its formula written for its own first cell
  (Excel 16, measured: finders f23-2, f23-3). Reading the text at another cell than the one it is written for turned
  every reference into another cell's.
- Undo keeps the grow-only tables (styles, formulas) and the store, so what in them is the workbook's look goes
  back by hand in `RestoreFrom` (the default font a theme's fonts set, the theme's effects): Undo of a theme left
  its font. A new such value is restored there, and its command notes the step (`NoteTouched`, through a
  Document method, never a direct store write in a `PostUser`, which leaves no Undo step).
- A row is hidden by its height being 0, whatever set it (Hide, `RowHeight = 0`, a drag): what reads hidden rows
  (SUBTOTAL 101-111, AGGREGATE, `FilterShownRuns`) is marked by every path that can make a height 0 or not 0
  (`SetRowHeight` and `HideRows` alike); the height path marked nothing, and 9 measured replays failed.
- A change to rows or columns only (a width, a height, hiding) is not a write to their cells: it goes through
  `MarkRowsColsChanged`, never `MarkChanged`, which takes written cells out of the spills over them. Undo of a
  column width cut B3's spill down to typed values and B3 showed #SPILL!. Setting the size a row or column already has
  changes nothing and leaves no Undo step (a double-click to AutoFit made two).
- A unit test takes the changes between steps (`t.d.TakeChanges()`), as the engine publishes them after every
  command: `MarkChanged` skips a second change of the same cells before a publish, and a test that never published
  passed where the app failed.
- What the Document keeps beside the workbook about its cells (`spill_blocked_`: the #SPILL! anchors waiting for
  room) is kept by every undo entry with the version it describes (`UndoEntry::blocked`): Undo / Redo put the cells
  back without a calculation, and an anchor brought back as #SPILL! never spilled when the cell in its way was deleted
  (doc_fuzz seed 247). So are the circular references found (`UndoEntry::circular`): a version taken settled came
  back without its cycle, and a VLOOKUP reading `=COUNT(A:A)` in A5 was calculated to 0 where it had kept #N/A
  (seed 10882828). A new such index is restored in Undo / Redo too, or rebuilt from the version.
- Two arrays never share a cell: an array entered with Ctrl+Shift+Enter over a dynamic array's spill takes the spill's
  cells (`SetArrayFormula` drops the spill and calculates its anchor again, `#SPILL!`), and `UpdateSpill` counts
  another array's range as in the way whether or not its cells hold values yet. The spill record stayed over the
  array, spilled back over it, and an insertion cleared the array's cells with it (doc_fuzz seed 10130034).
- The parts of an array entered with Ctrl+Shift+Enter that a copy, Fill Down / Right or the fill handle takes are
  arrays at their destination, each its formula moved from the array's first cell to the part's (Excel 16, measured:
  `cse_` cases); `ClipData::arrays` carries them. Pasted as their values they became constants beside a dynamic
  formula, which spilled differently after a reopen (doc_fuzz seed 10030116). Every cell of such an array reads the
  array's formula in Python (`Range.Formula`), a spilled cell `""`.
- An object that owns cells refuses what would give it cells it can't hold, both ways round: a multi-cell array
  over a table and a table over a multi-cell array (Excel's message, measured), a merge that empties part of an
  array (it empties the cells after its first as two blocks, the rest of the first row and the rows below: one that
  cuts an array is refused, measured), cells inserted or deleted with a shift that moves part of a table's width
  (`RefuseTablePartShift`, measured), and cells deleted inside a table across part of its width delete its whole rows
  or columns (measured). Each of these put a formula into a table's header or an array's cells (doc_fuzz seeds
  10090004, 10110000, 10250095, 10260083). A new object that owns cells asks the same of every operation.
- What the Document keeps about a sheet's cells beside the sheet itself (`spill_anchor_` and `spill_tiles_`, the #SPILL!
  anchors in `spill_blocked_`) is made for a copied sheet too: `CopySheet` shares the source's cells and formulas but
  indexed none of its arrays, and a #SPILL! on the copy never spilled when the cell in its way went (doc_fuzz seed
  10240003).
- The pending set and its indexes (`pending_tiles_`, `new_pending_`, `pending_spills_`) are emptied together, by
  `ClearPending` only (`check_lessons.py`'s `pending-clear`): Undo emptied the set and left an anchor in
  `pending_spills_`, and every range over that spill waited for a cell nobody calculated, so `SUM` over it stayed 0
  until a full calculation (doc_fuzz seed 10040032). An index of another set is checked against it where it is read
  (`PendingSpillAt` asks `IsPending`), so a stale entry can't stop a calculation.
- A table holds no merged cells whatever brings them (Excel 16, measured): `Merge` refuses a range that meets a table
  (`BlockReason::TableMerge`; the ribbon's merge buttons are grayed there), and a paste, a cut and the fill handle make
  no merged area that lands on one (the cells come unmerged). doc_fuzz checks after every step that no table holds a
  merged area or part of a multi-cell array and that no two tables, merges or arrays overlap: each path that let one
  in was found within minutes of the check (seeds 31000041, 32000257, 32027683).
- A table holds text in its header, and nothing a table can't hold: one question (`TableCantHold`: another table,
  merged cells, any of a multi-cell array) for every way a table gets cells (AddTable, ResizeTable, AutoExpandTable, the totals row a formula under it makes),
  cells it takes over from a spill given up first (`TakeSpillsUnder`: the headers are Column1, Column2, the array
  shows #SPILL!, Excel 16 measured), and its headers made text again at every step's `Commit` whatever path wrote
  them (a fill of blanks, a cut from another sheet), inside the step so Undo takes it back. Each path that kept a rule
  of its own let a header hold a number, a formula or an array's value (doc_fuzz seeds 10280369, 10290940, 10312766,
  10320462).
- A rule measured for a table's header row is measured for its totals row: a value typed there is the text it shows
  too (7 is "7", TRUE and #N/A texts; Excel 16, by keys and through `Range.Value`), and YCGrid had the header's rule
  only, so a 7 typed under a total stayed a number (key_diff seed 7946).
  A write that comes down from the data into the totals row (the fill handle, Ctrl+D, Ctrl+Enter) is a new data row:
  Excel inserts rows above the totals row and moves it down (finders f17-1, f17-8); YCGrid wrote over the totals. Every
  way of writing a table's last rows is asked what it does to a totals row under them, and one rule serves all of them.
- A write under a table is measured by its kind: a value grows the data, a formula (any, typed, Alt+= or
  `Range.Formula`) makes the row the totals row (Excel 16). Taken as data, Alt+='s `=SUM(C3:C6)` grew into the circular
  `=SUM(C3:C7)`, and a unit test written from a random case's value write had claimed the formula's growth as measured.
  The grown row takes a column's format only when every data row shares it (measured), not the row above's, and all
  of it does, the totals row too, not only the cells written (`SharedColumnStyle` over the row; key_diff seed 7928).
  A column it grows by to the right takes only one thing: its header takes what the header row's shared style sets
  (0.00, bold), over its own, and nothing when the header cells' styles differ (`12.5%` beside one bold 0.00 header of
  four is "12.50%" in 0.00%, not bold; beside a one-column table's 0.00 header 12.5 is "1250%" in 0.00; key_diff seed
  7957). The rule was "the header beside it", from one-column tables, where the two agree, and a fix from wider
  tables broke the measured one-column cases: a rule taken from one shape is measured on the shape that tells two
  readings apart (one column and several, styles alike and not) before it is written down.
  And "the row under a table" is asked of a table with no data rows too: its data rows all deleted, the table is its
  header row and the row under it the empty one Excel leaves, where a formula typed is the first data row, a calculated
  column a row added under it takes; YCGrid made it the totals row and the table never grew again (key_diff seed
  18101). A rule about a table's edge is measured on the table reduced to its header.
- An object remembers how it was made, and the cells don't show it: a calculated column made by typing a formula into
  a table keeps that cell's number format (Excel's dataDxfId, `TableColumn::data_format`) and gives it to a row the
  table grows by, over what the entry carried (12.5% under =D$3's column is General), where a table made over the same
  formulas already there keeps the 0.00% typed (Excel 16, measured by keys 2026-12-19, key_diff seed 16401). Measured
  only on tables made one way, the rule "the grown row takes what the column shares" passed 40 sequences; measure a
  rule about an object on the object made each way a person makes it. And a rule for a plain list (Extend data range
  formats reads 7 under 0% cells as 7%) asks whether a table takes the cell first: beside a table it is 7, shown 700%.
- What Excel does by itself after an entry is an Undo step of its own, measured by Ctrl+Z after the entry: a table's
  growth (Table AutoExpansion) and a calculated column's fill come back one Ctrl+Z each, before the typing (Excel 16;
  Ctrl+D takes its growth back with the fill). YCGrid made them in the typing's step, so the first Ctrl+Z took the
  typed value too (`Document::defer_table_growth`, `GrowDeferredTables`). Measure Undo after a new automatic action.
  Every way of entering a formula makes it: a one-cell array (Ctrl+Shift+Enter) fills the column too (key_diff seed
  10001), and each copy the fill makes is an entry, so one that reads a circular reference shows 0, though the typed
  cell was calculated before the fill (`fill_as_typed_`, seed 10401).
  What is put off is noted before the cells around it are asked about, and asked when it is done: AutoSum over C7:D7
  under a table wrote C7, then D7, and D7's check saw C7's formula as "something else in the row", so neither made the
  totals row. And it is measured for an entry of many cells too: a formula Ctrl+Entered over a column's every data row
  makes the column its first row's formula, a step of its own for one column and none for several (=A1*2 over D2:D6
  from D4 is =#REF!*2 throughout; key_diff seed 8701): the rule written for one cell typed had no case for it.
  Such a step comes after the entry is calculated (`SettleForRead` before it): the column was filled from a typed
  =SUM(2:2) not yet calculated, every row took the 7 it had replaced where Excel's circular reference shows 0, and Undo
  of the fill gave back the 7 (key_diff seed 8801). A step that copies what an entry wrote copies it calculated.
- A table grows by itself (typing or code writing beside it) only over a line that holds nothing besides what is
  written, and never for an entry that is refused (Excel 16, measured by keys posted to its sheet window): grown over
  `=SUM(B2:B6)` under it, the SUM's range followed to the new row, a circular reference (basics seq470822). Measure a
  rule that decides when Excel does something by itself with the cells around it empty and not.
  A rule measured on one side of a table is measured on the other: a formula typed with + grows nothing under a table
  and grows it by a calculated column beside it (Excel 16, measured by keys 2026-12-02 and 2026-12-06); taken for
  both sides from the first measurement, F2, +, a click, Enter beside a table left it as it was (key_diff seed 7923).
  And a rule about what is written asks all of it, not the part a path notes first: Ctrl+Enter notes its active cell
  apart from the rest, and E2 of E2:E1048576 beside a table in A1:D6 grew it, where Excel 16 grows nothing for an
  entry that goes on past the table's rows (key_diff seed 17801; `growth_written_`).
- A drag is the mouse moving, not the cell under it changing: a click that ended an entry shrank the entry's row under
  the still mouse, and the next frame took the cell now under it as a drag (B3:B4 selected; finder f5-7). The grid's
  selection drag waits for the mouse to move (`MouseDragMaxDistanceSqr`); what reacts to the cell under a held button
  asks the same.
- A click that ends an entry the entry refuses (part of an array, a validation's Retry) leaves the cell edited and
  selected (`GridActions::sel_before_click`): the grid moves the selection at the press, before the commit is asked,
  and YCGrid selected the clicked cell under the refusal's message (key_diff seed 7923). Every place a click ends an
  entry saves the selection the same way: the headers' clicks didn't, and a refused 7 left column D selected (seed 7955).
- Whether an array can spill is one rule (`Document::SpillBlocked`: a value or formula, a merged area, another array,
  a table), and a #SPILL! anchor is woken by what frees its range whatever freed it (`RecheckBlockedSpills` before
  every calculation, as a spill a merged area now crosses is calculated again): the paths that woke anchors by the
  cells they wrote missed a merged area a fill removed and a merge Undo put back (doc_fuzz seed 10301020).
- What cuts a reference down never depends on what the formula itself writes: whole columns in an array formula are
  cut to the last row their own columns hold (`LastRowIn`), not the sheet's used range, which the formula's spill
  widens (=B:B*2 spilled further at each calculation, doc_fuzz seed 26213328), as whole rows are kept whole (seed
  20920008). And every whole column in one formula is cut alike (`Evaluator::TallRows`), as Excel's are all one
  length: A:A cut to 3 rows beside B:B cut to 5 made SUMPRODUCT, FILTER and SORTBY #VALUE!, and XLOOKUP compared its
  return column with the lookup column's cut part (feature walk f6-1). A size check between two ranges compares
  their whole sizes, never the part the used range left of one.
- What a change marks for calculation is what reads what changed: rows hidden or filtered change no value, and only what
  asks which rows are hidden (SUBTOTAL, AGGREGATE, a name that may stand for one: `RefInfo::hidden_rows`) is calculated
  again. Marked as cells written, a filter clicked on a million rows calculated each SUMIFS, SORTBY and COUNTIFS over them,
  seconds a click (feature walk f37-28). And how much a calculation costs is the cells it reads (`CellsRead`), not how many
  formulas there are: 300 COUNTIFS over a million rows ran on one thread, since fewer than 512 formulas were called cheap
  (24 s; 2.8 s side by side, f37-27). Time a list with a few hundred summary formulas over it, not only a column of cheap ones.
- A cap in the UI is a wrong answer too, and nobody sees it: Go To Special kept 10,000 areas (Ctrl+Enter then filled a
  part of the blanks), Convert to Number 100,000 rows, AutoFit 200,000 values, and Merge & Center asked nothing past a
  million cells, a whole column (feature walks f37-33 to f37-36). Each was put in to keep a loop short, over the rectangle
  or a request an area; walk the cells that hold something and the cap isn't needed. `grep -nE "(size\(\)|Count\(\)) *[<>]"`
  lists them: a new one says what the person sees when it is reached.
- A cap on the cells a question walks answers it wrongly past the cap, without a word: Find gave up past 50,000,000 cells
  of used range as "nothing found", so one value in the sheet's last cell hid every AAPL (feature walk f37-1). Walk the
  tiles that hold something (`Document::ScanFind`) instead of capping the rectangle, and try each command that reads
  with a value in XFD1048576. Looking for other early returns on a count found three more the same day: a format of more
  than 20,000,000 cells (a million rows of 25 columns) and Decrease Indent over a whole column did nothing, a sparkline
  of more than 10,000 points stayed empty. A cap that stays refuses with its reason (`BlockReason::TooLarge`).
- What cuts a range down cuts every reader of it alike: a sort in a table as large as the sheet took the table's rows, and
  the copy of its key's column went down to the used range only, so the comparison read past its end (doc_fuzz --wide seed
  992000070, the day after such sorts were first allowed). A limit lifted is a new state: the fuzzers that reach it run
  before the change lands, `yc_doc_fuzz --wide` with fresh seeds among them.
- An operation that copies cells, clears them and writes the copy back loses them when the copy holds nothing: `Copy` gives
  an empty clip past 20,000,000 cells (`kMaxCopyCells`), and a cut (`Range.Cut`, a drag) and Remove Duplicates of a million
  rows of 25 columns emptied the list, a sort did nothing (feature walk f37-17 to f37-19). Such an operation goes over
  `CopyParts`' blocks, from the sheet as it was (`CopyFrom`), or refuses before its first change (`NoteTooLarge`). New
  operations on a list are tried on a million rows of 25 columns, checked by the cells after them.
- Two tests find these without Excel: the same operation on a sheet and on its twin with a value in XFD1048576 must
  leave the same A1:Z60 (it found the sort), and every command over two grouped sheets alike must leave them alike.
- A binary search over whole rows or columns (approximate MATCH, VLOOKUP, LOOKUP, XMATCH's search modes 2 / -2) runs
  over the range's whole length, the cells past the used range empty (`Grid::full_rows`), as Excel's (measured: the
  answer over unsorted data doesn't change when other columns grow). Cut to the used range, a paste elsewhere changed
  it, and the formula, which doesn't read those cells, kept its old answer (calc_fuzz seed 3022).
- An argument that takes only a reference refuses a constant or an operator's result as it is typed (`RefOnlyArg` in
  the parser: ROW("A1"), COUNTIF({1,2},1), SUMIF(A1:A2+0,1), measured), as do LET and LAMBDA without a name where
  one goes; errors (#REF! after a deletion) and functions pass.
- A test's expected value is a claim about Excel: taken from a help page or a guess it can be wrong while the test
  passes. ADDRESS's help page quotes '[Book1]Sheet1' where Excel 16 doesn't, and XMATCH's modes were read as given
  where Excel takes INT (-1.5 is -2). `scripts\measure_test_formulas.py` calculates every cell-free `t.Eval` claim of
  the unit tests in Excel (972 of them): run it after adding such claims.
- A formula is what its text reads back as, at every cell that uses it: a save writes one text per formula and an
  open makes two formulas of one text one. When a sheet is deleted, the formulas naming it become what their text
  (#REF!B2, #REF!) reads back as (`DeleteSheet`), and a reference whose sheet was deleted still has cells
  (`RefSpec::HasCells`, `TargetSheet`): it moves with its formula as one to another sheet does, and moved off the
  sheet it is #REF! alone. Every walk that moves, rebases, sorts or fills references asks `HasCells`, never `!bad`
  (`check_lessons.py`'s `ref-has-cells`; doc_fuzz seeds 10420333, 10460222, 88001420). Its key is one whatever
  its sheet field holds (`KeyRef`: -2 parsed, -1 or the old id after a move), or two cells of one text were two
  formulas until a save and an open (seed 11682258).
- What a formula reads through a name, OFFSET or INDIRECT is its dependencies once it is calculated
  (`SetDynamicDeps`, recorded by the calculation host, in the parallel waves too), as Excel keeps them: a spill
  appearing in cells it read calculates it again, and a cycle through them is met in every order. Read as volatile
  only, such a formula kept an answer from before a spill in the same calculation, and a cycle was found after Redo
  only (doc_fuzz seeds 10431002, 10503625). A spill that appears or moves also follows the formulas that read it
  (`MeetSpillCycle`): a path back to the anchor is a cycle, though no value changed (seed 10553941).
- Undo that puts cells back clears first every spill over them, its anchor inside them or not (`RestoreSelective`):
  a spill from outside cleared after the copy took the value put back with it, and Undo of a fill that had freed a
  #SPILL! anchor lost the cell that had blocked it (doc_fuzz seed 10573473).
- A write noted twice before a publish (`MarkChanged`'s repeat of the last change) still does all a write does:
  taking the cells out of a spill, waking #SPILL! anchors, a table's headers. Returning early after the first
  steps left a formula typed into a spill, after a fill through it, under the array's values (doc_fuzz seed 10592817).
- What a step marks for calculation survives the rebuild after it: `AdjustFormulas` clears every spill and then
  `RebuildAll(false)` / `ClearPending` empty the pending set, so what must be calculated at the new places is
  collected first (`again_old`): the anchors, and what read their spilled values, since an anchor deleted with its
  row never spills again (`=B3*2` kept 4 from a deleted `=SEQUENCE(3)`, doc_fuzz seed 10660583).
- A formula Undo or Redo puts back isn't a formula just entered: in a cycle it keeps the value it had
  (`RebuildDepsInRegion` takes it out of `fresh_formulas_`), except a dynamic array, which comes back without its
  spilled values and is set as its step set it (`restored_formulas_`; doc_fuzz seeds 580 and 23).
  "The value it had" is the version's: a selective Undo copies back only the step's cells, and a reader outside them
  that a cycle leaves uncalculated kept the value the step had left (`Document::RestoredValue`). And what only a
  calculation finds (a circular reference) is kept where nothing calculates: inserted columns cleared every cycle to
  be found again, a sheet whose calculation is off found none, and its readers were calculated as if there were none
  (doc_fuzz --gaps seed 24006993036).
- A cell the engine writes on its own (a table's header made text, `SyncTableHeaders`) marks what reads it, as any
  write does (`MarkDependentsOf`): noted only as a change to redraw, `=B1:C5*2` kept 0 from the header's formula
  until a reopen read its text (doc_fuzz seed 11051768).
- Values a dynamic array spilled are not typed values: a region copied back for Undo / Redo (`CopyRegionFrom`) or the
  source of Fill Down / Right leaves them out and the array spills again (Excel, measured). Copied as values they
  blocked the array: Redo after a Ctrl+D through a spill showed #SPILL!. Undo also takes back the rows a spill grew
  the sheet by. Nor are cells a step only counts as changed (`MarkChanged` of a fill's source line, for the Change
  event) written: marked so, a spill's values left it as typed values, and Ctrl+R over F1:G3 right of =SEQUENCE(3)
  showed #SPILL! in F1 (key_diff seed 16201). What a command reports as changed and what it writes are kept apart.
- What acts on the rows a filter shows acts on the cells themselves when the filter hides every one of them (Excel,
  measured): `FilterShownRuns` gives the areas back then, so a copy, Replace, Clear and a write over a hidden row change
  it. An empty copy read as "the selection is too large to copy", and Replace left a hidden row's text (rand2_085).
- Typed input follows Excel's grammar to the end of each part: an exponent needs its digits (`1e` is text, not 1),
  a 12-hour time takes `a` / `p` after a space or the hour alone (`9:00 p`, `3 PM`, `ParseTimePart`) and an hour up
  to 12 (`13:00 pm` is text), and a number takes one negative mark, with spaces between its marks (`$ -5`, `( 5 )`;
  `(-5)` is text). One function reads typed numbers (`ParseNumberInput`), and `LooksLikeFormula` asks it first, as
  Excel reads an amount before a formula: `-NT$5` is -5, though `NT$5` is also a cell.
  What follows for `=` follows for `+` and `-`: a typed entry that starts with a sign and doesn't read is a formula
  with a problem, and Formula AutoCorrect offers its fix as for `=` (`-3+` is -3, `+2x3` =2*3, `-SUM(B2` =-SUM(B2);
  key_diff seed 15701). YCGrid kept it as text, since every rule for formula entry had been measured from `=`. The fix's
  first form refused a lone `=` too, which is the text `=`: a rule widened to a family is replayed over the old cases.
  And what F2 shows of a text is what typing it gives back: the apostrophe goes before a text that typing would read
  otherwise, never before the lone `=`, or F2, +, F2, Left over it stays text where Excel points (`InputTextOf`,
  key_diff seed 17301). A rule about what an entry is asks the same of what the editor shows.
  A typo rule is measured over what can follow it: `)` takes a `*` before a value (=(2)A1) and not before a word
  (=PI()x is refused), and letters after a cell are fixed only where the word can't be a name (C3x reads as R1C1's C3,
  so =B3*C3x is =B3*C3 and C3xy is CXY3, where A1x is a name and shows #NAME?; key_diff seed 17101). A generic
  `type:<text>` op in key_diff measures such a matrix without a name for each entry.
  And what Excel's parser makes of a formula is part of the formula: a plus written against a number is part of the
  number, so =+1 is =1, =2*+3 =2*3 and ++1 typed =+1, while =+ 1, =+A1 and =+(1) keep it; signs alone of one kind (--,
  +++) are text (key_diff seed 17901, the parser's `Prefix`, `LooksLikeFormula`). A formula is compared with Excel by its
  text read back, not only by its value: =++1 and =+1 are the same number.
  And an = typed after the sign is a typo Formula AutoCorrect drops (+=1 is 1, -=2 -2, +=A1 =+A1, =+=1 =1), offered
  only when what is left names nothing unknown (+=a and += stay refused). It was written down as "no rule fits" the
  same night: a probe whose Excel answers every question by itself (DisplayAlerts off) shows the fix, never the
  question, so a set of entries Excel "takes" is read as typos its AutoCorrect fixes before a rule is looked for.
- A grammar checked only on what people type right misses what they mistype: generate a few hundred inputs (spaces
  where they don't belong, marks combined, values past the limits) and compare typing, `="..."+0` and VALUE with
  Excel's, all in one probe. 127 of 703 typed inputs differed (`TRUE `, `1:30PM`, `9:30:`, `-$1 1/2`, `1,2345`), and
  three tests had written a guess as Excel's rule (`10:30PM` a time, `1,2345` text, `1e308` a number).
- Text a formula reads isn't always read as typed: Excel takes a month and year in numbers (`1/2026`) only typed
  (`InputParse::typed_only`, `ParseDateText`). A new place that reads text as a number or date in a formula checks it.
- Excel corrects one thing in its arithmetic: a formula's last addition or subtraction that cancels to 15 digits
  is 0 (`Evaluator::EvalTop`). Only the formula's top node counts, and parentheses are a node: a test that needs
  floating-point residue writes `=1*(...)` or `=(...)`.
- A formula entered in a General cell takes a format once, as Excel's (`InferResultFormat` in document.cpp): `=A1+1`
  shows as A1 does. A test that wants a formula's result in General (an error check of a misleading format) sets
  the cell back to General after entering it, or reads cells whose references are General.
  A typed & shows the format its operands share (=A1&B1 over two 0% cells), Range.Formula's never (key_diff seed 16001):
  the typing and the object model infer formats apart (WritePolicy's `typed_format`, `engine/result_format.h`), and each
  operator is measured both ways. `*` and `/` had been measured through Range.Formula alone, General there, and the rule
  written for both: =A1*2 typed over $5 showed 10 where Excel 16 shows $10 (seed 18401; 900 typed formulas fitted). A
  rule measured through one of the two is not known for the other.
- A number format code Excel refuses is refused where it comes in (`formula::ValidFormatCode`: Format Cells,
  `Range.NumberFormat`, a style's format), not only shown as General: a new place that takes a code calls it.
- Measure an iterative function (RATE, IRR) with large amounts too: its last steps are in the rounding noise, and
  only Excel's own loop gives its result there (RATE keeps three points and returns slot 0). 1,075 small cases
  matched while every 1E9 mortgage was #NUM!.
- A result written as the difference of two near values loses its digits where they cancel: PPMT as PMT - IPMT was
  wrong from the fourth digit in a long loan's first periods, and `(1 + r)^k - 1` over few periods at a small rate
  from the fourteenth. Compare with an exact value (Python's `fractions`) as well as with Excel, near the
  cancellation too, and use a form without it there (`GrowthM1`, the principal grown by `1 + r` a period).
- One reading of numbers in Chinese (`ChineseNumerals`) serves `[DBNum1]` / `[DBNum2]` and NUMBERSTRING: two copies
  read 10 differently.
- A number format code made only of modifiers (`[DBNum1]`, `[$-404]`, a color) still shows the value, as General: a
  bracket the parser doesn't know left an empty section, and the cell showed nothing.
- Conditional formatting formulas are relative to the first cell of the rule's first range: a rule copied, painted or
  clipped to other cells gets its formulas re-based (`formula::Parse` at the old first cell, `ToA1` at the new one).
- A scan that skips to a closing delimiter (a quote, a bracket) steps past it only when it was found: text being typed
  often has none (`=SUM(A1)'0012`), and one step too many read `text[n]` (a release build hides it; debug stops).
- A font set on cells is set for every character of their text (Excel): `ModifyStyle` and the row / column versions
  drop the runs' own value of what changed (`RunsFollowFont`), and a read of the cell's font sees its characters
  (`range.style_get`: Null where they differ). Bold on, then off, left the one bold character bold, and
  `Range.Font.Bold` of a partly bold cell read False.
- Colors picked from a palette are theme references (`model::MakeThemeColor`): resolve them (`model::ResolveColor`)
  before blending or comparing RGB (color scales, data bars, Python's `Tab.Color`).
- What a formula reads from a report that refreshes (GETPIVOTDATA) is the report as it was last refreshed, not its
  source now: an edit of the source changes nothing until Refresh, for a formula entered after the edit too (Excel 16,
  measured). GETPIVOTDATA read the source at every calculation and disagreed with the report beside it; the Document
  keeps each refresh's cache (`pivot_caches_`).
- A PivotTable's fields are referenced by index but follow their names (`RemapPivotFields`): an edit that adds a
  calculated field or a group passes indexes relative to the old `fields`; never compare them with the new cache
  directly.
- A sheet has one AutoFilter besides every table's buttons, and the first table's buttons are the sheet's
  (`TableOwnsSheetFilter`): code that turns the sheet's AutoFilter on or off asks whether a table owns it.
  `SetAutoFilter` hands a table's criteria over to the table first; Ctrl+Shift+L beside a table turned the table's
  filter off instead of filtering the list under the cursor.
- What follows a table (the sheet's AutoFilter that is its buttons) follows it by asking whether it is the table's
  (`Document::FollowTableFilter`), never by comparing it with the table's old range: four resizing paths each had the
  compare, a filter left above a totals row kept its columns when a calculated column grew the table, it was no longer
  the table's, and `AutoFilterMode` read True (key_diff seed 7943; `check_lessons.py`'s `table-filter`).
- Excel compares text without case where a person picks or matches values (filter lists, a validation list of cells,
  duplicates, Find, criteria), and a criterion a person types takes `*` `?` `~` (Text that Contains, filters): keep
  such sets lowered (`engine::Lower`) and match with `WildFind`; an exact `std::find` left `aapl` hidden when `AAPL`
  was checked. A validation list typed into the rule (`AAPL,MSFT`) is the exception: it matches with case, its items
  as written, the entry without the spaces around it (Excel 16, measured). This lesson said "list validation" for both
  without a measurement, and typed lists let `aapl` in.
  The filter menu's search box is such a criterion too, with a rule of its own (measured): text is found inside the
  values, a pattern with `*` or `?` is the whole value (`SearchMatches`); a plain `find` there found nothing for `t?`.
  An AutoFilter also compares texts without the spaces before and after them, the cell's and the criterion's, by value
  list and by criterion alike (`TrimSpaces` in document_rules.cpp): `AAPL ` pasted from a web page was hidden by a
  filter for AAPL (feature walk f3-2). A fix for one kind of padding (a format's, seed 929) is asked of all of them.
- A setting Excel keeps in the workbook (the calculation mode and iterative calculation: `calc_mode`, `calc_iterate`,
  WKBK key 7) is saved with it and set by opening it (measured 2026-11-16: a file saved manual with iteration opens
  manual with iteration in a new Excel), not only kept in settings.json: a model built on a cycle opened on another machine showed the circular
  reference warning. Check where Excel keeps a setting (the file or the machine) before adding it to `Settings`; a
  save / reopen of everything a person sets (probe: build, SaveAs, `yc.launch(path)`, compare) finds what isn't kept.
- A sheet's `SHET` chunk is a map with a fixed entry count (`w.Map(N ...)` in ycg.cpp) that counts every key written:
  a new key is written every time and N grows by one; a key written only sometimes, or not counted, makes the reader
  stop before it and the value is silently lost (a round-trip test catches it).
- Never assume a fixed TCP port is free (the debugger's 5678): another YCGrid or a debug session may hold it; fall back
  to a port the system picks and tell the client the one used.
- A bridge request that reads `eng.Current()` off the UI thread calls `eng.Sync()` first (`OnUi` does it for
  you): `Validation.Value` read the snapshot from before the rule and value the same script had just written.
- A window started for a file (Workbooks.Open beside a workbook in use) names that file in its instance file only
  once it is read (`SetStartupOpen`; it says `"opening": true` until then, and `yc.launch(path)` waits for that),
  and a failure is noted there (`NoteOpenFailed`): Python matched the window by its file before the read failed and
  worked with its blank Book1, and a launch that returned before the read made the file look unopened.
- A request that reads what cells show (Go To Special's kinds, a sort's order, `DisplayFormat`, a DataFrame read, an
  analysis tool's input, a chart's linked texts) calls `d.SettleForRead()` first: a formula written by the same
  connection just before has no value until it is calculated, and was skipped (`read_range` read it as empty).
- Every text that names cells outside a cell formula is walked through `model/ref_texts.h` (`EditObjectRefTexts`,
  `EditRuleRefTexts`, `EditWorkbookRefTexts`, `ForEachCfRefText`, `ForEachDvRefText`), never kind by kind: five
  operations kept lists of their own and each missed a different kind (a copied sheet's Solver model, an icon set's
  formula thresholds on insert, a color scale's formulas on a rename, a scatter chart's X error bars everywhere, a
  panel control's linked cell). `check_lessons.py` fails on a per-kind walker called anywhere else, and a new field of
  the model fails `check_model_fields.py` until `schema/model_fields.yaml` says what keeps it right.
- So does everything kept as a rectangle or a cell (Excel 16, measured): the ranges a protected sheet lets people
  edit, the cells error checking leaves alone, the cells a linked picture shows, the print area's other areas, an
  advanced filter's list, YCGrid's alert rules and parameter cells follow inserted and deleted rows and columns
  (`ShiftSheet`), and the AutoFilter, sparklines' data, PivotTable sources, the print area, allowed ranges and linked
  pictures follow a cut of all their cells (`MoveCells`), where an array entered with Ctrl+Shift+Enter stays one
  array (cut cell by cell, its results became constants and the anchor showed #SPILL!). Each is a slot of
  `test_ref_registry.cpp`, run through whole rows and columns and through cells shifted by an insert or a delete:
  checked for whole lines only, notes, hyperlinks and fonts inside a text kept per cell (keyed maps beside the tiles)
  stayed where a cell was deleted up, and the print area and PivotTable sources ignored shifted cells (excel_diff's
  rules state, 2026-11-29). A new per-cell map or rectangle gets its slot there. A rule's range is a set of cells, not
  one rectangle: cells shifted through part of it move that part (the range is split), lines inserted beside it join
  it as they take their neighbor's formats (`CopyNeighborRules`), cells deleted that reach its far edge along the
  shift leave it whole unless they take its edge lines from its first column (row): a rule measured on one layout
  (B2:C3 of B2:B6) was wrong for the next (B4 of B2:B6, feature walks f9-48, f2-25; 22 layouts measured), and a
  clip built by hand (a sort's lines, a fill's
  cell) says what it means for the rules under it: a sort leaves them on their cells and moves the notes, a fill
  carries the source cell's rules (Excel 16, measured 2026-11-29). A copy and a fill differ: a fill grows the rule, a
  copy is a rule of its own (first) unless it lands on its rule or makes one line with it, and a cut keeps its cells in
  the rule while they read alike (measured 2026-12-02); YCGrid had grown every alike rule, so a copied Top 10 or
  duplicates rule judged the source and the copy together. Remove Duplicates moves the notes as a sort does.
- A recursion is guarded by the stack that is left (`core::StackLeft`), never by a count of levels: 256 levels in the
  evaluator made =1+1+... of 300 terms and a LAMBDA calling itself 100 times #NUM!, where Excel 16 calculates 4,096 terms
  and 4,000 calls (measured), and 1,500 terms still overflowed another walk of the same tree (feature walks f37-24,
  f37-25). A chain of operators is walked in a loop, every thread's stack is 64 MB (CMakeLists.txt), and `Parse` refuses a
  tree higher than every walk was tried with. A limit is tried from both sides: the largest thing Excel takes, and one no
  person makes (a file's text of a million characters).
- What a filter keeps by column (`FilterColumn::field`, its sort levels) is an index into its range, so `ShiftSheet`
  moves it with inserted and deleted columns and filters again when a criterion's column goes; when the filter itself goes
  (its header row, its cells), the rows it hid are shown first. Rows hidden by something that is gone look like lost data.
  So are the rows a table gives up while its filter hides them (Remove Duplicates in a filtered table: the last row,
  out of the table, is shown; macro_diff seed 708).
- References kept as text (defined names, chart series, conditional formats, validation) name sheets by name: every
  deletion of a sheet breaks them (`BreakReferenceTexts`: #REF!, or a sheet added later under that name takes them
  over), every copy of a sheet copies its sheet-level names onto the copy, and every
  change of a sheet's name or of the cells they point at rewrites them (`RenameInReferenceTexts`, `adjust_text` in
  InsertCells, and for rules `adjust_rule_text`, parsed at the rule's first cell before and after the move: a
  validation's `=$A$10` stayed put while its rows moved); cell formulas keep the sheet's id and follow by
  themselves, except that a copied sheet's formulas naming the source are pointed at the copy (`CopySheet`).
  So is everything else the copy holds that names cells or a table: its charts, controls and sparkline dates name the
  copy, its rules and validation no sheet, and its formulas the copy's tables (`=SUM(Table1[v])` on the copy summed
  the source's table). A new kind of text on a sheet is pointed at the copy in `CopySheet` too.
- What a command does to a table's columns is done where every path meets (`ShiftSheet`), not in the command:
  Delete Table Columns made `=SUM(Table1[v])` #REF!, while deleting the sheet column or the cells left the text and only
  its value said #REF! (a column named v later took it over). Test a table change by every way a person makes it.
  The exception is what only a person's action does: Clear over a whole table deletes it (`ClearTablesIn`, called by
  Delete, Home > Clear and `Range.Clear`), never `ClearContents` itself, which a cut and a move call on their source.
- A fill is a copy for data validation and not for notes (Excel 16, measured 2026-11-19: FillDown, FillRight and
  AutoFill bring a list rule and leave the note; a source without a rule takes the destination's away). Every fill path
  (a paste a line, `FillLinesInBulk`, AutoFill's cell at a time) leaves it to `FillValidations`, which grows the
  source's rule instead of adding one a line: YCGrid's fills had dropped validation since they were written, and a
  rule added a line is the O(n^2) Fill Right of a conditional format had (doc_fuzz seed 91473).
- The fill handle and a copy differ for table references: AutoFill across moves the column names
  (`ShiftTableColumns`), a paste and Fill Right keep them. Test the fill handle (`AutoFill`), not only a paste.
- Typed input respects the cell it goes into: a Text (`@`) cell keeps the text as typed (`IsTextFormatted` in
  `SetInput`). Every way text comes in as typing (the cell editor, Python's `Value` / `Formula`, one formula over
  many cells) goes through `SetInput`, or one of them turns codes like 00123 into numbers.
- A whole table inside cut cells goes with them (`MoveCells`, `CutHoldsTable`): left behind, its emptied header
  renamed the columns Column1, Column2 and every formula followed that rename. One cut onto a table that stays goes
  into it as cells, and what named it is #REF! (Excel 16, measured): kept as a table, the two overlapped and fought
  over their headers' names (doc_fuzz seed 20411091). An object that sits on cells (a table, a report) is asked
  about in every operation that moves cells.
- Moving cells (cut and paste, drag and drop: `MoveCells`) changes the cells references point at: cell formulas,
  names, chart series and every rule's formulas follow (texts read for many cells only by their fixed references),
  the rules move with the cells, and a reference to the cells written over is #REF!. A move that rewrote only the
  cell formulas left names and charts on emptied cells and dropped the validation.
- Every text the formula writer produces reads back through the parser: .ycg keeps formulas as text. A reference
  to a deleted sheet is written `#REF!A1` (`RefSpec::lost_sheet`), and the parser takes `#REF!A1` back. It reads
  back as the same formula too, not only the same text: what the writer adds for the parser's sake (the parentheses
  in `(A):Data!E13`) the parser drops again, or the text read back is another formula with another key, and two
  cells of one text are two formulas until a save and an open (doc_fuzz seed 35490977; `--verbose` lists each
  formula's id and key). So does what the .xlsx writer makes of the text (`AddPrefixes`): cutting the cells after
  every `#REF!` took the colon of `#REF!:#REF!` too, and `SUM(#REF!#REF!)` in the file read back as #REF! (doc_fuzz
  seed 24007573843). A rewrite of formula text cuts only what it means to (the cell part of `#REF!A1:B2`).
- A defined name's relative references are kept relative to A1 and wrap around the sheet (Excel's files do the
  same): text a person or Python types is relative to the active cell and goes through `formula::MoveRelativeText`
  before it is kept, and back before it is shown; evaluating a name parses it at A1 and calls `RelativeTo` for the
  cell that uses it. Parsing it at the using cell made every relative name an absolute one. Inserted or deleted rows
  and columns move a name's absolute parts only (`$B2:B$5` is `$C2:B$5` after a column at B, measured; a shift of
  cells leaves it), and a name keeps its ends in the order they are (`Parse` / `ToA1` with `keep_order`): a cell's
  formula is written from its upper-left corner, a name isn't.
- A defined name that is a union (`=Data!$A$1,Data!$A$3`, which Excel takes) is kept as `((...))`, since the
  formula language reads a union only inside parentheses: every place that shows a Refers To goes through
  `engine::ShownNameUnion` (the Name Manager and Paste List showed the kept pairs), and a formula that uses the name
  reads it as its areas (`SUM(U)`, `AREAS(U)`), never as one value (#VALUE!).
- A value files already store keeps its meaning: PageSetup's first page number 0 is Automatic in every saved .ycg, so
  the 0 a person sets (Excel prints Page 0) is a value no file holds (`model::kFirstPageZero`), read through one helper
  (`FirstPageOf`), never a new reading of the old 0 (finder f28-4).
- A reader of a file format never allocates what the file says (a ZIP entry's uncompressed size, a chunk's length)
  without a cap, does its offset arithmetic in 64 bits, and every importer (`ImportXlsx`, `ImportCsv`, `LoadYcg`) is
  called inside `try` in `OpenWorkbook`: a crafted file is an error message, not the end of YCGrid. Sizes multiplied
  from a header (a `.npy` file's shape times its item size) are checked for overflow and against the file's length
  before anything is allocated or read: a wrapped product allocated nothing and the reads ran past it.
- An importer keeps what the file says about who holds cells, as the .ycg loader does: an .xlsx's dynamic array
  keeps the range its `ref` names and the values of its other cells (`spills`), or the full calculation on open
  decides by reading order, and of two arrays that met the one that had shown #SPILL! took the cells (doc_fuzz
  --xlsx seed 110480). `doc_fuzz --xlsx` saves and opens an Excel copy at every save check: run it after a change
  to the .xlsx reader or writer.
  So does it keep the values the file gives its formulas, an array's every cell too, and a formula it reads is no
  formula typed (`Document::LoadedNotEntered`): what a circular reference leaves uncalculated on open showed 0, as one
  just typed, where the saved workbook showed the value a copy had given it (doc_fuzz --xlsx --more seed 24037013292).
- A file's cells come back as the file saved them: the .xlsx reader writes with `kSrcFile`, so a formula takes no format from its references and a value next to a table doesn't grow it: a General `=SUM(A1:A5)` reopened in A1's red / blue format. What a write does by its source is decided in one table (`engine::PolicyFor`: input, table rules, format inference, outside Undo); a new source picks its row there, and `check_lessons.py` fails on a `src & kSrc...` test anywhere else.
- A dynamic array that spills over cells it reads is a circular reference, the first time as after Undo or a reopen: its spill marks the anchor pending again and `StoreResult` keeps it pending; an anchor whose reads aren't in the dependency index (a name, OFFSET, INDIRECT: `kDynamicRef`) is calculated once more when its spill appears or moves. The first calculation spilled as if nothing read the cells, and Redo found the cycle (doc_fuzz seed 23).
- A multi-cell array formula over a table is refused, as in Excel ("Multi-cell array formulas aren't allowed in tables."): its header held a result as text and turned into a number on reopen (doc_fuzz seed 112).
- The same workbook is the same bytes: what the model keeps in edit order (merged areas) is written in reading order, and `io::ContentDump` hashes a style by its strings, not the string table's numbers, so a dump compares across a save and an open (doc_fuzz seeds 1, 102).
- A sort moves each line's formulas as a copy would, with two exceptions (Excel 16, measured): references to other sheets keep naming the same cells, and a range moved partly past the sheet's edge is cut to it (`=SUM(B0:B2)` is `=SUM(B1:B2)`; one cell past it is #REF!). Shifting every reference made 40 of 46 random sequences with a sort differ from Excel; single-operation sort cases never showed it, since their formulas read their own row.
- A state Excel keeps that the screen doesn't show (an outline group a person closed, Excel's collapsed flag) can't
  be worked out from what is hidden: a group hidden under a closed outer group looks the same whether it was open or
  closed. Expanding the grand total's group left every subtotal closed, since YCGrid read "hidden" as "closed";
  `DimIndex::IsCollapsed` keeps it on the summary line. Measure the sequence (close, close the outer, open the outer),
  not only one click. Nor is every hidden row a closed group: a row hidden by hand outside the outline (level 0) closes none,
  and a sort over a subtotaled list whose header row was hidden sorted nothing (macro_diff seed 606).
- A paste replaces what the cells under it hold beside their contents (fonts inside the text, hyperlinks): a clip
  built by hand from a `Copy` (a sort's lines, Remove Duplicates' kept rows, AutoFill's one cell) carries the copied
  cells' `rich` and `links` too, or the paste erases them. A sort lost every rich text that way, and a cell's link
  stayed when it was emptied, copied over or sorted away (Excel 16 takes it with the cell, measured 2026-11-28).
  A clip laid out again (`PasteRepeated`'s blocks of tiles) lays out every list kept in the cells' order with them:
  the table's `look` stayed one cell long under 600 cells, the paste read past its end and stored what it found as
  styles (a font of 1E-43 points, a number format id of a billion), and the frames that drew them took half a minute
  (basics seq698902). A reader of such a list checks its size against the cells' (`with_look`).
- How an operation rewrites the references it touches is measured over a grid of cases and a random set, not over
  the cases a round showed: the cut and paste rule for a range's edges (`MoveEdges`) was written from a few and was
  wrong in 236 of 5,029 cuts over B2:D5. `scripts\measure_excel_moves.py` measures 13,617 cuts and
  `test_measured_moves.cpp` keeps every one; a candidate rule is checked against the whole table before it is written
  down, and against a set measured after it (2,500 of 2,500 agreed).
- An array entered with Ctrl+Shift+Enter is one formula with many values: it is a circular reference only when a value
  reads itself or waits for one that does (Excel 16, measured), so its values are settled one by one, its own cells
  read as #BLOCKED! until each is set and the result calculated once more to check it
  (`SettleArrayReadingItself`), and one entered after a cycle shows 0 only in the values that read it. A rule about
  cycles written for single cells gets its array case measured. An array that is itself a member of a cycle through
  other cells is one formula too: {=A1:A4*2} under =SUM(D:D) in A1 calculates D2 when A2 changes and keeps D1, the
  value that reads A1 (key_diff seed 8401); the rule for an array reading a cycle had skipped the cycle's members. Two such arrays that read each other's cells
  (B3 {=A1:B3*2} beside A2:A4 {=A1:B3*2}) are settled together (`SettleArraysTogether`): one at a time, each waited for
  the other, the pair was taken for a cycle in one order of calculation and not in another, and C4 reading A4 kept a
  value from before (doc_fuzz --xlsx seed 24002581569; a full calculation gave the right one). The read of its own cell
  stops the formula there, so a cell it reads after it (B2 for B1 {=A1:B2*2}) isn't calculated first: when the
  settling meets it waiting, the pass calculates it and settles the array again. Taken for a cycle, the array met B2
  waiting at every pass, set aside what read it, and B4 =TRANSPOSE(A1:B2) showed 0 unspilled (doc_fuzz --xlsx seed
  2400534). Something that only might read a cell (a lookup stopped at its error) is no cycle in Excel either: measure
  before calling one.
- A walk over a range's values (`ForEachValueRowMajor`) never meets a formula just typed: it has no value yet. What
  asks which cell of a range waits first in reading order asks the pending set too (`FirstPendingInReadingOrder`):
  A2:B2 {=A1:B3*2} met itself first, read A1 =IFERROR(1/A2,"x") typed after it as empty and settled, so no circular
  reference was found where Excel 16 shows 0 (doc_fuzz --xlsx seed 24019343067). And a marker value is no proof that
  nothing read it: settling arrays value by value marked the cells not settled #BLOCKED!, and IFERROR (ISNUMBER, N)
  turned it into a value, so A1 settled to "x" and {=IFERROR(A1:A2,5)} to 5 where Excel 16 finds a cycle. A value
  settles when a second calculation with those cells as a number gives it again (`UnsetProbe`). And a cycle is all
  that waits in turn: an array whose settling waits for a cell below it on the stack forms the cycle from that cell
  (`EvaluatePendingSerial`'s `cycle_from`), or the other array is a reader and the two never settle together
  (Data!B1 and B2, each {=A1:B3*2}, showed as circular only once a saved copy was opened; doc_fuzz seed 24020010050).
  A dynamic array is settled with them (its shape found by a calculation with the cycle's cells unset, `ArrayShapeOf`,
  its spill cells empty): C3 =A1:A3*2 closing a cycle through A2 {=A1:B3*2} and B1 =VLOOKUP(A1,A1:C9,...) spills 0, 0,
  0 in Excel 16 (measured), where YCGrid stored one 0 a pass, and a restored one, set to 0 at every meeting, went
  between 0 and its spill for 64 passes and stopped on either after Redo (doc_fuzz --xlsx --more seed 24021513935). The
  check calculation after settling runs until nothing changes: a lookup settled to #N/A while the probe was missing.
  What settles together is not all of it a cycle: when the rest still wait for each other, a formula that gave every
  value is no part of it and keeps them (`SettleArraysTogether`'s `settled_part`): A1 =A1&B1, B1 =SUM(4:4) and
  {=A1:A4*2} in D1:D4 were one cycle by their formulas, and B1, which reads D4 alone, showed 0 where Excel 16 shows 29
  (key_diff seed 9001). And a cycle found before, outside them, stops nothing: its cells read as not settled, and a
  value that waits for them alone keeps what it shows. {=A1:A4*2} reading A1 =TEXT(A1,"0") and A2 =SUM(B3:D5) typed
  after were both taken for a cycle (A2 0) where Excel 16 shows 38 and D2 76 (key_diff seed 17401; `open_outside`).
  A value kept reads as not settled until the settling ends, so what reads it waits for that cycle too: given its
  value at once (left holding the probe's number), A2 =SUM(B3:D5) over D3 kept for A3 =$A$3 was calculated to 32 when B4
  changed, where Excel 16 keeps 38 (key fixture 10650, which the 17401 fix broke: a cycle fix runs the key replay).
  And a value kept stays a reader of the cycle after the settling: a formula typed later that reads it shows 0 as one
  reading the cycle does (=D1, =SUM(D:D) under {=A1:A4*2} with A1 =-A1&B1 typed after it), while one reading only the
  values calculated is calculated (=D2 6), as Excel 16 does (measured by keys, key_diff seed 18101). The array as a
  whole is no reader, so its kept values are blocked one by one (`cycle_kept_values_`), not by its anchor.
- A dynamic array is one formula to a cycle: a cell it reads that reads its spill closes a circular reference at the
  anchor, in any order of entry (Excel 16, measured 2026-12-15: =TRANSPOSE(A1:B2) in D1 with =D2+1 in A2 is circular
  at D1, though D2 is B1; entered first A2 shows 0, entered last the array spills as the cells show). Its values
  settle all at once in `SettleArraysTogether`, a formula entered over a spill follows it back (`MeetSpillReaders`),
  and an array a cycle sets aside spills as the cells show; an array entered with Ctrl+Shift+Enter stays value by
  value (key_diff seed 9001). Its own spill range reads as empty there: an array that reads it is the circular
  reference and spills what that gives (=SUM(H:H)+SEQUENCE(1,6) over 17 in H30 spills 18 to 23), then keeps it through
  edits and full calculations until entered again (Excel 16, measured 2026-12-16). "Shows 0 when it spills over its own
  inputs" was written from a measurement whose lookup met its match above the spill and never read it (calc_fuzz seed
  6580): a rule about what a formula reads is measured with the read before the answer and after it.
  Cycles met apart are settled apart (`cycle_member_ends_`, joined only through a shared cell): two arrays each
  reading its own spill on two sheets were taken for arrays reading each other, and any inserted line dropped both
  circular references. Joined pair by pair, a million one-cell cycles took hours: join such sets in one walk.
  And what reads its own cell there reads it through `soft_self`, never a thrown `NeedCell`: a throw for each of a
  million =G1+1 filled down took the calculation past its 10 s, and build_release failed on that test under load.
  A bound kept per item (SettleArrayReadingItself's work) is no bound on a calculation of thousands of items: a
  Fill Right of part of a column-wide array made 16,383 of them and the calculation never ended; a calculation settles
  at most `kMaxSettleTries`, the rest are cycles. So is a walk bounded per call: MeetSpillCycle followed at most 20,000
  formulas a spill, and =UNIQUE(B1:B20) Ctrl+Entered over a whole row, each array reading the next one's spill, walked
  the row back 16,384 times (17 s a row; a debug build's chaos round past 20 minutes, seed 9940). Its calls share a
  budget a calculation (`meet_budget_`); a check made at every write or spill gets one too.
  A bound by the number of tries is no bound once each try may be larger: with the cap on an array's size raised, 512 tries
  of arrays as tall as the sheet took ten minutes and 8 GB (`kMaxSettleWork` counts the cells; doc_fuzz --wide --more seed
  24027280108, in the corpus since the first time and not among the jobs run after the change: a change to the settling
  runs every doc_fuzz corpus).
  And a bound that gives up gives up to an answer a person can see: past a cap of a million cells an array was taken
  for a circular reference, and {=A1:A2*2} over A2:A1048575 (Ctrl+Shift+Down, Shift+Up) showed 0 in every cell where
  Excel 16 shows 0, 0 and #N/A (key_diff seed 18001). A cap on settling is the largest object a person can make
  (SetArrayFormula's 20,000,000 cells), its work bounded by rounds over it, and tried at that size.
- `formula::NeedCell` (a read of a cell still waiting) isn't a `std::exception`: code that evaluates a formula outside
  the calculation's own loop catches it by name, or the read of a cell a cycle blocks ends the process (doc_fuzz
  --gaps seed 26, the array settling added that day).
- A command that finds nothing to change is still a step when Excel makes one: a sort of lines already in order leaves an Undo step in Excel 16 (measured 2026-11-16, `Undo` enabled after sorting 1, 2, 3), and YCGrid's made none, so the next Ctrl+Z took back the edit before it (`NoteRegion` over the sorted range). Measure whether Excel's no-op leaves a step before skipping it. And measure it in more than one place, not only first on a fresh list: an empty entry on an empty cell is no step outside the used range and a step of its own inside it (F2, Enter on F1 after 7 typed in F3; Ctrl+Z took the typing back, key_diff seed 7940). Taken as "a step right after typing" from the first cases, the rule failed the next four.
- Text folded before it is read (a formula typed in full-width, `FoldFullWidthFormula`) asks what each word names
  first: a sheet, a defined name or a table spelled in full-width keeps its characters, as Excel 16 keeps them
  (measured), and a quoted sheet name is never folded. Folded blind, `='1 month'!A1` with a full-width 1 was #REF! and
  a full-width defined name #NAME? (finder f27-15, from the fix for f27-1). A rule that rewrites text a person typed
  is measured on names in that text too, and the same fold is applied where the name is checked (`ValidateName`).
- A copy-on-write table is read and changed in separate statements: `wb_.formulas->Share(InternFormula(x))` reads the `->` first, InternFormula copies the table a snapshot shares and appends there, and the lookup in the old table finds nothing (a sorted formula was pasted as its value, only in a running YCGrid, whose frames hold snapshots). A unit test of such code holds a copy of the workbook first (`const model::Workbook snapshot = t.d.wb();`); `check_lessons.py` (`cow-order`) fails on the pattern.
- Arithmetic reads its operands left to right, each as a number: `="Qty"*#REF!` is #VALUE! (Excel 16, measured), the left text failing before the right side's error; `&` and comparisons give the first error.
- An importer decides once what may become a formula (`ImportCsv`: `=` and whatever `LooksLikeFormula` takes stay
  text), never by a first character alone: `=` was kept as text while `+2+3` and a phone number `+886-...` went through
  typing and became formulas. It reads each field once (`ParseInput`) and writes a block at a time (`SetValues`, the
  formats as runs down a column): a field at a time through `SetInput`, after a `ParseInput` of its own, took four
  seconds for a million rows, all of them on the UI thread. A test compares its cells with typing's.
- A file writer walks the used range Excel would write (`engine::UsedArea`), never `Sheet::used`: after a Fill Right over
  whole columns the estimate reached the sheet's last row, and a copy as .xlsx or .csv walked a million rows of every
  column out to a format in XFD (95 s; finder f19-18). Time a save after a fill over whole columns.
- `Sheet::used` is a grow-only estimate, a bound for a walk and never an answer a person sees: Go To Special's blanks
  clipped to it, and after Fill Right down column D it reached the last row and the blanks of D:D were a million empty
  cells (macro_diff seed 516). What the used range is comes from `UsedArea`. It does stand for Excel's last cell, which
  also keeps a row written and cleared until it is read: a filter tests no row past it (`FilterLastRow`, `AutoFilterExtent`;
  `Range("A1:A11").AutoFilter` over A1:A8 is A1:A8). Seed 928 had measured the opposite on a sheet whose last cell the
  cases before had left low, a fix followed it into dev, and seed 930, measured after `reset` read `UsedRange`, undid it
  (data_diff seed 930): a rule about the used range is measured on a fresh sheet, never only case after case. And `UsedArea`
  takes merged whole columns in their first row and merged whole rows in their first column, as Excel's UsedRange
  does: taken whole, the blanks walked a million rows (macro_diff seed 536), and the fix that left them out was
  measured with A:B merged beside data that already reached B, where both rules agree; F:G beside it told them apart
  (seed 539). Measure a rule about a place with the place outside what the data already covers.
- A table can be as large as the sheet (Ctrl+T after Ctrl+A with a value in the last cell): what walks its rows and
  columns (counting a column's formulas for a row inserted inside it, keeping its look on Convert to Range) reads the
  tiles that hold something and sets alike lines as one rectangle, never cell by cell (17 billion cells, basics
  seq664604). Test a table operation on a table over the whole sheet with a time limit.
- A loop over rows or columns clamps its end to the sheet first: `for (r = r0; r <= r1; ++r)` with the end marker
  0xFFFFFFFF (a whole column's last row) never ends, and 2^31 takes seconds; `Rows.Hidden = False` from Python
  froze YCGrid. Document methods that take a range (`HideRows`, `SetRowHeight`...) clamp it themselves.
- An operation repeated per row or per column (a paste per row for Fill Down) is fine for a selection and never for
  whole columns or the whole sheet: Ctrl+D down a whole column took minutes, the whole sheet ran past the sheet's end
  and out of memory. Large ones work a lane at a time (`FillLinesInBulk`: one shared formula, blanks cleared at
  once, a style written only where a cell doesn't already show it through its row or column), and their test runs
  on the whole sheet with a time limit, with column styles and a formula in the last cell (`test_basics_dims.cpp`).
  So does a format that differs by a cell's place in the selection (borders): `SetBorders` looped over every cell
  for each preset, and Outside Borders over the whole sheet never ended (basics seq268600); each preset is now a few
  rectangles (four one-cell strips for the outside) set through `ModifyStyle`, which writes whole columns' and rows'
  own styles. So does what an operation reads or clears among a range's cells: Merge & Center over the whole sheet
  cleared its 17 billion cells one by one, and Merge Across made a part for each of two billion rows (the end
  marker) and walked each part's tiles (basics seq280931, 281218). Clamp the range to the sheet, walk the cells that
  hold something once (`ForEachCellInTiles` over the values and the formulas), and group them by part. A style that
  fills whole rows from column A (whole columns from row 1) is the line's own style (`row_styles`, `col_styles`),
  not one per cell: Ctrl+R over whole rows whose column A had borders of their own wrote 17 billion cells (basics
  seq283522), as `FillLinesInBulk` now does for those lines.
  A block out to the sheet's last row (last column) with few lines before it is such lines too, the lines before
  it keeping what they show cell by cell: Fill Down from row 4 to the last row, and Clear All out to XFD on a sheet
  grown past a million rows, each wrote or refused 17 billion cells (doc_fuzz seed 24025040173, basics seq709815).
  Each of the four edges is asked for every operation that writes formats; one done for rows is looked for in
  columns, and a line's own style pushed past the edge by inserted lines goes as the cells' formats do.
- What a line copies from its neighbor is copied line-wise when the lines are many: inserted rows take the formats
  of the row above, and under a row whose 16,384 cells each had a border (Outside Borders over the whole sheet)
  the million rows Ctrl+Shift+= inserted took them cell by cell, 17 billion styles and out of memory (basics
  seq316723). `CopyNeighborFormats` gives them as a line style what most of the neighbor shows and a cell style
  only where a cell shows another, the choice that leaves the fewest (Normal is a line style too: rows keeping Normal
  over columns with Wrap Text gave a million inserted rows Normal cell by cell, seq327428); a new copy from a neighbor
  line counts its cost as cells times lines.
- What an undo entry keeps beside its version is shared while it doesn't change (`SharedBlocked`, `SharedCircular`):
  the version itself is a copy-on-write workbook, but each entry copied the #SPILL! anchors whole, and a sheet of a
  million of them (=SEQUENCE(3) filled down) took 64 MB a step and 6 GB over the undo list (doc_fuzz seed 26000048).
  Anything new an entry keeps is shared the same way or bounded.
- What a write does to the whole of an object (a table's headers made text: `SyncTableHeaders`) isn't done per write
  inside a loop of writes: a fill or a repeated paste a line (a tile) at a time holds it (`syncing_tables_`) and does
  it once after the loop. Ctrl+R over a table as wide as the sheet made all 16,384 headers text at each of its 16,384
  pastes and froze YCGrid (basics seq308046, in the state of a value in the sheet's last cell).
- A paste checks the copy area as selected, not the cells it holds: a copy of whole rows or columns keeps only the used
  part (`ClipData::src`), and pasting B5:XFD6 at J2 pasted that part and selected J2:XFL3, past XFD, where Excel refuses
  ("We can't paste here...", measured). `ClipData::area` keeps the selection, and `PasteRunsOffSheet` asks it.
- The used range grows by the cells an operation wrote, never by the rectangle it was given: the bulk fill touched
  its whole target's corners, so Ctrl+A, Ctrl+D over four cells in row 1 made the whole sheet used and Ctrl+C
  refused 17 billion cells (basics seed 2390; Excel's used range is A1:D1048576).
  Both ways, measured: a fill keeps a record in each cell it writes, blank ones too (Ctrl+D over A5:C6 with A5:A6
  empty makes column A used, key_diff seed 9801), and across the fill only as far as the line it copies holds something
  (Ctrl+R over B:B beside A1:D6 leaves Ctrl+End on D6, seed 10201; Ctrl+D down a whole column marks it to the last row).
- A cell shows its own style, else its row's, else its column's: a cell set back to the default under a row's or
  column's formats gets its own Normal (`model::kStyleOwnNormal`, through `Sheet::ShowStyle`), never style 0, which
  means "none of its own" and shows the line's again (Clear Formats on C5 under a bold column C, Bold off on C6 and a
  plain cell pasted kept the bold; Bold off changed nothing; Excel 16 shows Normal, measured). Code that writes what
  a cell shows calls `ShowStyle`; `SetStyle(r, c, 0)` is for putting a state back. What whole lines hold stays on
  lines: Clear Formats over whole columns or rows removes their own styles (Cells.Clear left the whole sheet's
  borders), a format of all columns but a few rows goes through the columns' styles (`ModifyAllButRows`), and inside
  borders on whole columns are every cell's top and bottom (measured). A style for each of a million rows made the
  next format of whole columns give every crossing cell a style of its own: 17 billion, a freeze.
  A line's own Normal (`kStyleOwnNormal`) is a style, not its absence: Fill Right over the whole sheet erased the row
  styles of plain source cells, the border every column had taken from column A showed on every row, and 16,383 cells
  a row were set back one by one (basics seq812720, 6 GB). A plain line under styled columns keeps its own Normal, and
  what compares the style a cell shows takes the two as one look.
- A format written to a cell makes it used even when the cell looks the same after it (Excel keeps a record of it):
  `ModifyStyle` leaves such a cell its own Normal (`kStyleOwnNormal`), except where Excel writes none (the Normal
  style, the facing borders a line set clears: `marks_used`), and never takes away a record the cell had. Measured
  by UsedRange after 16 formats that change nothing (macro_diff seed 431). Cells that reach the last row (column)
  past more lines than lie before them are formatted by Excel as whole columns (rows), and only the cells before them
  get records, so the used range ends the line before them (`ModifyAllButRows` / `ModifyAllButCols` with `mark`; a run of line styles to the
  sheet's edge counts to the line before it, `Sheet::LastStyledLine`): formatted cell by cell, Alt+; and a format of
  the visible cells sent End Home to XFD1048576 (key_diff seed 7901). Measure a rule about cells over shapes that
  reach the sheet's edges, not only over a cell in the middle.
- A run of lines to the sheet's edge longer than the lines before it is Excel's "other lines", and it shows in more
  than the last cell: columns inserted at A take its look (G:XFD hidden or bold makes the new A hidden or bold, where
  XFC:XFD gives nothing), while rows inserted at row 1 under rows 9:1048576 take nothing (Excel 16, measured by keys,
  key_diff seed 17201; `InsertCols`). A rule about such a run is looked for in every operation that reads a
  neighbor's look, for rows and columns apart.
  Rows deleted above it don't move it either: a hidden run stays where it starts and the rows that come up out of it
  show, a height or a format of its own goes on to the last row, and a row a filter hid is no part of it (Excel 16,
  measured 2026-12-21 through values the probe reads: macro_diff seed 801; `ShiftSheet`). The first probe wrote its
  readings into Z1 and W1, outside the A1:P40 macro_diff reads, and "matched" on nothing: a probe's readings go where
  it looks, checked by one reading that differs before any is believed.
- A rule about rows is measured for columns, not mirrored: deleting every column takes the rows' own formats with it,
  while deleting every row keeps the columns' (Excel 16, measured 2026-12-07; macro_diff seed 495). Mirrored either way,
  one of the two would have been wrong.
- And what is written for whole columns is written for whole rows: the reference a name typed in the Name Box (or
  Define Name's default) takes wrote whole columns as `$C:$C` and whole rows as `$A$1:$XFD$3`, where Excel writes
  `$1:$3` (the whole sheet `$1:$1048576`). A twin mode gets its twin's rule the day one of them gets it: Paste Special's
  Formulas and number formats kept only the number format, and Values and number formats took the font, fill and
  borders too.
- A row or column operation over the whole sheet never touches a sorted per-index array one entry at a time:
  Ctrl+Shift+9 with whole columns selected unhid 1,048,576 rows one by one, each erase shifting `DimIndex`'s arrays,
  and YCGrid froze for minutes. Entries set back to the default stay as stale ones and are compacted in bulk; a
  new per-row structure gets a test on all 1,048,576 rows with a time limit (`test_basics_dims.cpp`).
- Rows put in at many places go in with one shift (`InsertRowsAt`), as those taken out (`DeleteRowRuns`): Subtotal put a
  row under each group and moved everything below it each time, 8 s for 10,000 groups (feature walk f37-41). Whether one
  shift equals the rows one by one is asked of the same random sheets.
- An operation over a selection of many areas is not the one-area operation run per area: deleting the 2,000 runs of
  rows a filter shows ran `DeleteRows` per run, and each moved every cell under it and rebuilt the filter's map of
  hidden rows (13 s, from a script 85 s; finder f21-2). `DeleteRowRuns` shifts the sheet once for all of them, every
  reference, rule and cell mapped past every run (`LineRun`, `MapIdx`): moved once only for cells without formulas, a
  list of 20,000 rows with a formula column still took 15 s and one of a million rows never ended (feature walk f37-20).
  Whether one shift equals the runs one by one is asked of random sheets (`test_basics_dims.cpp`), and where they differ
  (a rule whose first cell goes), Excel is measured: it deletes them together. Time a command over a filtered list's shown
  rows with formulas in the list and at two sizes: a time that grows with the square is a freeze at a million rows.
  From Python count the requests too: an area each (`_shown_areas`) or a comparison of every pair was minutes of its own.
- Whether a function reads TRUE / FALSE as 1 / 0 is measured per function: the date functions that came from the
  Analysis ToolPak (EDATE, WORKDAY, NETWORKDAYS, WEEKNUM, YEARFRAC) refuse them while WEEKDAY, DATEDIF and DAYS
  take them (`ArgDate`'s `no_bool`), and which argument is checked first too (YEARFRAC's basis, NETWORKDAYS.INTL's
  weekend): one shared reader for all of them gave 1,400 date formulas 67 differences from Excel.
- So is what a 3D reference makes (`Refuses3D`, `Refuses3DRef` in eval.cpp): the first six functions measured said
  #VALUE!, and every criteria, lookup and place function left off the list answered from the first sheet, SORT and
  UNIQUE #REF! in Excel (finder f32-2). A rule found for some functions of a family is measured over the whole family
  the day it is written, as is what an error where a range goes makes (COUNTIF over INDIRECT of a missing sheet is
  #REF!, it counted 0; finder f32-10).
- So is what an error inside a range argument makes (measured 2026-12-10, feature walks f6-2, f6-3): PERCENTILE,
  QUARTILE, CORREL, SLOPE, COVAR, F.TEST, T.TEST, PROB give that error, LINEST, TREND, LOGEST, GROWTH and IRR give
  #VALUE!, NPV and MIRR pass it on, and text, logicals and blanks there are skipped: a reader that keeps only
  `IsNumeric` turns a missing price into a wrong statistic without a sign (`FirstErrorIn`).
- What a function does with an array of references (`OFFSET(A1,{0,1},0)`) is measured per function and set by
  `FuncInfo::ref_mode` (functions.cpp); a function that hands back part of its argument (INDEX with a 0, IF, CHOOSE,
  LET) passes `EV::refs` along with the values, or the next function sees #VALUE! where Excel sees references
  (`SUMPRODUCT(INDEX(OFFSET(...),0))` was #VALUE!, Excel's 0).
- A format code measured through TEXT in a localized Excel reads General and the colors in the UI's language: check a
  code with General or `[Red]` as a cell's `NumberFormat` (en-US) before calling TEXT's #VALUE! Excel's rule.
- An upper bound computed from a size (`row_limit - 1 - box_h`, `limit - s.Rows()`) can be below the lower one:
  `std::clamp` with lo > hi is undefined (a debug build stops on it, chaos seed 5099 in a drag). Floor it
  (`std::max<int64_t>(0, ...)`) before clamping.
- Text made from a number is searched only after the number is known to be finite: `%E` of infinity has no `E`, and
  `strchr(buf, 'E') + 1` read address 1 (the status bar's sum of a column past 1.8E+308). Test a function that formats numbers
  with infinity and NaN in every format.
- A number an argument gives is clamped before it becomes an index or a count: a `double` cast to an integer past
  its range is undefined, and `CHOOSEROWS({1;2;3},1E+300)` read rows that weren't there. Test every index and
  count argument with 1E+300, -1E+300 and 2^63, not only with numbers a little too large.
- What hands back part of a reference keeps it a reference (TAKE, DROP, `@`, what the LAMBDA helpers pass on,
  REDUCE's start, IF's branch): the next function may tell a reference from a value (ROW, CELL, ISREF, COUNT of an
  empty cell, COUNTBLANK), and a value there was 1 where Excel says 0. An array's empty element stays empty in the
  array (COUNTA counts it, `&""` gives nothing); only the spill shows 0.
- Numbers are compared at 15 significant digits (`Compare15`: `=`, `<`, `>`, criteria), and the functions that came
  from the Analysis ToolPak refuse logicals through `FuncInfo::no_logical`, each measured: a new comparison or such
  a function uses these, not `==` or a reader of its own.
- What an action drops can be the last owner of millions of cells: typing after undoing a paste of six million cells
  waited 0.8 s, inside the Call the UI waited on, while the redo list's tiles were freed. Dropped undo entries go to
  `Document::release_later` (a thread of the engine's), as the snapshots a frame stops using go to `ReleaseLater`
  (main.cpp); a new place that drops large state hands it over the same way, and a paste shares the copied cells
  (`std::shared_ptr<const ClipData>`) instead of copying them for the Undo button's later use.
- A cache kept per snapshot is rebuilt at every frame when a snapshot comes every frame (live data, a recalculation
  in slices): a color scale over a million cells sorted a million numbers a frame. What costs as much as the cells (a
  rule's statistics, the status bar's sum) is kept across snapshots while its inputs are the same object (the rules'
  Cow) and refreshed on a clock (`CondFormatEval::KeepStatsFrom`, main.cpp's `StatsCache`). A value a frame asks for
  is kept up to date as its data changes, never found by a scan: the outline's depth (`DimIndex::MaxLevel`) walked
  every grouped row each frame, a million after Subtotal.
- What a sheet once held costs nothing once it is cleared: a fill down whole columns B:C left a tile in each of the
  4,096 row bands, and after Clear every walk read each band's 1,024 tile pointers and every empty cell of those tiles
  (Clear 16 million cells twice, UsedRange once more), so the sheet stayed four times slower for the session
  (tests.test_excel_data's shard 4 went past its hour after case 1316). A tile page walks only to the highest column
  tile ever written (`TileDir::Page::hi`), and a question about what cells hold skips the tiles that hold none of it
  (`ForEachCellInTiles` with a tile test, `t.count` in `UsedArea`). Time an operation on a sheet after a whole-column
  fill was cleared, not only on a fresh one; a replay shard that runs slower than the others is such a state.
- What every calculation asks is asked of the smaller side: whether a spill crosses a merged area walked each merged
  area's tiles, A:B merged is 8,192 of them, and with a few hundred such sheets every calculation hashed millions of keys
  (a macro replay shard, whose earlier cases had left them, ran past its hour; `RecheckBlockedSpills` asks the spills
  when they are fewer). A check that runs at every calculation is timed with many sheets holding the large case.
- What a frame draws over the cells is cut to the cells shown before it is drawn: the page breaks were dashed
  from the print area's first row to its last, millions of hidden dashes a frame on a small paper size, and the
  layout behind them (`LayoutPages`, 600 ms on a debug build) was made again at every snapshot. It is kept while
  its inputs are the same objects and refreshed on a clock that waits for a multiple of its own cost (chaos seed
  5117: every step took 10 s). What is made per page is bounded too: a value at XFD1048576 lays the used range out
  over tens of millions of pages (page rows times page columns), and the Page Layout view made them all at every
  edit (18 s, gigabytes; basics seq277302); `LayoutPages` makes the first `kMaxLayoutPages`. Test a layout, a page
  count or a page walk with a value in the sheet's last cell.
- A list of cells typed into a dialog (a scenario's changing cells, its result cells) stops one past its limit while
  it is built, never after: the Scenario Manager collected every cell of A:XFD (17 billion) to say "at most 32".
  Ask Excel what the limit is and enforce it in the Document, where Python's path meets the dialog's.
- A set of areas cut by many rectangles is cut in one sweep, never one rectangle at a time: Ctrl+Enter left out each
  merged cell's other cells by copying the list of areas for every merged cell, and after Ctrl+D had repeated B9:C10
  down the column (524,284 merged cells) the window stood still past two minutes (basics seq820340;
  `engine::WithoutMergedTails`). Time a command over a selection after Ctrl+D has filled merged cells down it.
- A list built from a selection's rows or columns never checks each new entry against the list so far
  (`std::find` before `push_back`): over whole columns with a value in the last row that is a million squared steps,
  and a chart took 25 s to insert (`BuildSeriesFromAreas`). Collect, then sort and `unique` once. What a selection
  can make has a bound too (a chart over the whole sheet: 255 series of a million points; 8 million points at most).
  So does an operation that makes many of a kind (Create from Selection over whole rows: 16,384 names): one batch
  (`Document::DefineNames`) looks them up through one index and calculates once, where a name at a time took 42 s,
  and an object's property asks for its own entry (`names.list` with a name), never the whole list: reading 32,000
  names' properties one by one, each listing every name, froze a probe for hours (macro_diff seed 706).
- An operation made of many writes (a sort's line pastes, a fill's paste a line) marks the formulas reading them once,
  over the whole range (`Document::deferred_marks_`): each line's paste asked the dependency index for every formula
  reading the column, and a sort of 40,000 rows with =SUM(INDEX(B:B,...)) beside it took 45 s (finder f21-6). Time a
  sort and a fill beside a column of formulas that read the whole column.
- What the object model reads many times a step (a PivotTable's definition, read around every field ticked) never
  reads the source again: it comes from the last refresh (`CachedPivotBands`). And a cache built over many records
  makes each distinct value's text once: formatting every record's value twice was most of a report over 500,000
  rows (finder f21-3).
- What a definition changes is asked of the formulas (their table, each once), never of every cell that holds one: a name
  defined looked at each formula cell of the workbook, 45 ms a name beside 2.4 million of them, and 5,000 names from a script
  took five minutes (feature walk f37-44). And a lookup by name asks for that name (`names.list` with `name`), not the list.
- A comparison a sort calls millions of times works on keys made once a line (`Document::Sort` lowers the texts
  first), never converting both sides at each call (two lowered copies a comparison: a million rows took 4 s); the
  keys keep `Evaluator::Compare`'s order, and a test compares the two on random lists.

- What Excel ships as a list (its 60 table styles, 84 PivotTable styles) is read whole from its object model
  (`TableStyles(name).TableStyleElements`) and generated (`scripts/table_styles_build.py`), never made up from a few
  looks: 24 styles had guessed lines, stripes and totals. What the definitions do to the cells is measured apart, by
  `DisplayFormat` over several layouts and options (`tests.test_pivot_looks`): the order of the elements and which of two
  cells' lines shows can't be read from them.
- A selection's size picks its path, and each path does all an entry does: Ctrl+Enter over more than 100,000 cells
  fills on the engine thread through a path of its own, which wrote the cells and grew no table (F2, Ctrl+Enter over
  column B of a table; key_diff seed 7960). A rule added to one path is looked for in its large twin, and a fix that
  copies a step across copies only what the step measured needs: the calculated-column note came with it and
  overwrote a table's =B*C with =ROW() (case 5798). So does each key that ends an entry: Alt+Enter's line break
  turned Wrap Text on and grew the row after Enter, Tab and the arrows, and Ctrl+Enter's path (`array` in CommitEdit)
  left every cell unwrapped on one line (Excel 16 wraps them all, measured by keys).
- A rule measured for typing is measured for every other way cells get written: a table grew over what was typed beside
  it and not over what was pasted, cut, dragged or filled there (Excel grows it over all of them; `GrowTablesOver`, 61 cases
  in `tests.test_excel_tables`). `excel_diff.py --state table` (merged, filter) compares the object model's writes.
  So is a rule found for one fill or one move: FillDown past a table's last row inserted its rows and a copy out of it
  took its look, while AutoFill, DataSeries and a cut did neither, and a series wrote no record of its blank cells as the
  fills did (Excel 16 does all of it, macro_diff seed 726). The fills (FillEdge, AutoFill, FillSeries) and the moves
  (Paste, MoveCells) each ask the same questions: share the helper (`MakeTableRoomBelow`), don't copy the rule.
  And a rule measured on objects in one place is measured with them elsewhere: every table of seed 726 started in
  column A, and AutoFill and DataSeries make room only under those; under a table that starts in C or D they write over
  the cells, where FillDown makes room under any (Excel 16, measured 2026-12-20; the shared helper broke two measured
  basics cases). Place the object off column A and row 1 before writing down what an operation does beside it.
- A copy cut down to the used range (whole rows, whole columns, the whole sheet) is still the block that was selected:
  `ClipData::area` / `PasteSize` say how many rows and columns it pastes over, and what is past the used part empties the
  destination. A column of 5 rows pasted on one of 20 left rows 6:20, a row pasted on three repeated across all 16,384
  columns. Test a copy onto a sheet that holds more than the source, and onto several times its size.
- A toggle is measured from every value the property has, not only from on and off: Ctrl+U on a double underline makes it
  single (Excel 16), and YCGrid took it away.

- Where a list found from whole rows ends is fitted to cases where the list ends at different rows against the selection,
  not to one list: "the region around the first row's cell" fitted eight cases and failed the ninth, a list one row
  shorter after a row was deleted. Excel takes the region around column A of the last row selected, and keeps the end it
  found while data goes on under it until an entry reaches the list (`AutoFilter::fixed_end`); read back, YCGrid's
  filter on 1:7 grew down a column of formulas a million rows long (key_diff seed 7941).
  And what Excel keeps is the end the rows were given (the rows selected, a range cut to the data), read down to where
  the data under it reaches each time it is asked (`AutoFilter::base_end`): kept as the end it had grown to, YCGrid's
  list never shrank, and after its rows were cleared 2:4 still read A2:G9 where Excel reads A2:G4 (key_diff seed 15901).
  A range Excel reads again at each use is measured after its cells are cleared, not only after they are typed.
  And after columns are inserted inside it: a column inserted at B or C of A1:D7, grown by a value typed in C7, is A1:E6
  in Excel 16, the row it grew by left out until a write in its rows (`fixed_end` set in `ShiftSheet`), where one at A,
  at E or a column deleted keeps it; a write under it doesn't take that row back (key_diff seed 17101). A table's
  buttons keep no such end: they follow the table, Undo makes them again from it, and the end kept for them was taken
  back by an Undo of a later step (doc_fuzz --gaps seed 118). What a plain list keeps asks whether a table owns the list.
  Nor do the cells Undo and Redo put back count as a person's writes: they were marked so, and the Undo of a cut out of
  the list took its kept end away (doc_fuzz --more seed 24039611362; `restoring_cells_`). A state a write decides is
  decided by the step, and what restores the step's cells leaves it as the version has it.
- A command that looks for the list around one cell takes `engine::ListRegion`, the region without the blank row and column
  the cell adds beside the list (`check_lessons.py`'s `list-region`). Ctrl+Shift+L had learned it from keys measured the day
  before, and every other command kept `CurrentRegion`: Remove Duplicates from the cell left of a list compared the blank
  column and emptied the list, a sort from the cell above it moved its headers. A fix found in one command is looked
  for in every command that asks the same question, the day it is found. "Blank" is what Excel shows, measured format
  by format: a fill or a border makes the cell part of the list, bold, a number format, an alignment or a record of
  its own Normal (Borders = xlNone) don't (macro_diff seed 483: `GetStyle != 0` took them all).
  Ctrl+A asks it of its active cell too: a blank cell with Outside Borders beside a list takes the list, where the
  grid's own blank test took the whole sheet (key_diff seed 17001).
  A filter's list leaves a table beside it out (`engine::FilterListAround`: the key, `Range.AutoFilter` and the
  growth down in `AutoFilterExtent` alike): the region ran through the table, and `Range("A1").AutoFilter` beside one
  took its columns into the list (macro_diff seed 713). A region is asked what objects lie in it, not only what cells.
  And a rule `CurrentRegion` keeps (a merged cell that holds something fills all its cells) is kept by what cuts the
  region down after it: ListRegion's trim from an emptied A1 counted cells one by one and dropped F of C2:F3 merged
  (Excel 16 filters A1:F6, macro_diff seed 715). So does a refusal: "no data here" is asked of the list the filter
  takes (`af.extent`, grown down through the data), not of the cells selected (blank A1:E6 over a list from row 7).
  And a filter from one cell guesses its header: when the list's first row holds what its second does and the second
  differs from the third, the second row is the header and the first is left out (a, 1 / b, 2 / c, x / d, 4 filters
  A2:B4; Excel 16, 30 layouts by the object model and by keys, macro_diff seed 803; `FilterListAround`). Two layouts
  listed as having no rule (an emptied A1, a merged cell) may be this one: a guess no case explains is measured over
  small patterns of kinds (number, text, blank) before it is called rule-less.
- A list kept in step with a range (a table's columns) is changed where the range is (`ShiftSheet`), at the place the change
  is, never sized from its end: `TableInsertColumn` had a workaround for it, and a sheet column inserted inside the table
  still gave every totals function to its neighbor. A workaround in one caller is the bug's address.
- A count that depends on how the range was made (Columns("B").Count is 1) is no test for one cell: `Columns("B").Sort`
  sorted the whole list around it, and `AddChart2` with a column selected plotted its region. Ask for one cell by its
  cells (`_one_cell`, `_cell_count`).
- A sheet's filter and a table's filter are told apart by where the range is, in every call (`af.owner`): Range.AutoFilter on
  a list beside a table turned the table's buttons off, the mistake the UI's key had been fixed for.

### Charts

- Rebuilding derived data (a chart's series from its range) keeps what the user formatted (`KeepSeriesFormat`).
- A chart's texts that refer to cells (ranges, and a series' name, a title or a data label linked as `=Sheet1!$A$1`)
  are walked by `model::ForEachChartRefText` wherever references move, rename, break or are copied: a series' name
  stayed on A1 when a row was inserted above while its values moved. A new such text is added there; a control's
  linked cell and list range go through `model::ForEachControlRefText` (a check box kept writing to $A$5 after a row
  was inserted above it, and its list read the old rows), a sparkline group's date axis through
  `model::ForEachSparklineRefText`, a Solver model through `model::ForEachSolverRefText` (its variable cells are areas
  joined by commas, which the formula parser reads only in parentheses: rewritten one area at a time). Look for every
  `std::string` that holds a range when adding one, and every `CellPos` or `Rect` kept for later (a scenario's cells,
  a data table and its input cells): rows inserted above a data table left it computing the old cells.
- `engine::ChartPalette` gives the palette of the chart being drawn: hold an `engine::PaletteScope(ch.color_scheme)`
  around every drawing of a chart (screen, print, thumbnails), and keep a chart's axis bounds in its
  `ChartAxisFormat` (`min_auto` / `max_auto` each), not in one Automatic flag for both ends.
- A chart draws what its pixels show, never every point: a line's first, lowest, highest and last point of each pixel
  column (`engine::LinePixels`), the last of the points in each cell of a scatter chart (`PointPixels`), a dialog's picture
  a sample of the rows. Three hundred thousand points a series took half a second a frame, whatever else was on the sheet
  (feature walk f37-40). A new chart type is timed over 300,000 rows (`scripts\scale_sweep.py --dense`, `test_live_limits`).
- Chart code runs every frame (a date axis' plan, the hit boxes): keep it linear in the points, no sort per frame;
  and new `ChartType` / `ChartElem` values are appended (stored numbers keep their meaning), with Python's
  `_XL_TO_TYPE` / `_ELEM_*` numbers following.

### C++

- Code that converts pixels between layouts (RGBA to the BGRA a Windows encoder wants) copies every channel, alpha
  too: an alpha written as 255 made every transparent picture opaque (Insert Icons showed dark squares).
- C++ evaluates function arguments in no set order: `f(ImGui::MenuItem(.., &v), [v] {..})` can capture `v` before the
  click toggles it. Call the widget first (`const bool k = ImGui::MenuItem(...)`), then build the lambda from `v`.
- A range-for over `cond ? *list : std::vector<T>{}` loops over a copy of the list: a pointer kept to an element
  dangles after the loop (a slicer "found" that way made Report Connections fail). Use a static empty list's reference.
- `near` and `far` are macros in `windows.h`: never name a variable so.
- A `std::thread` member that one function assigns and another joins is touched by one thread only: the Python
  host's reader thread was started by the UI thread for a formula and by a thread of its own for `host.restart` at
  once, and assigning a joinable `std::thread` calls `std::terminate` (chaos seed 9042). Every start and stop of the
  host runs on the UI thread (the UI queue, `OnUi`), and `StartHost` asserts it.
- A recursion guard counted in levels holds only for the frame size it was tried with: the parser's 128 levels fit a
  release build's stack and overflowed a debug build's 1 MB (each level several KB there), so the unit test of
  =((((...)))) ended the process. The parser also stops at a stack budget measured from its first frame, so a check
  added to its recursive functions goes into a helper of its own (`RefuseUnionOf`): written inline, a copied token and a
  thrown message grew the debug frame until 100 parentheses ran past the budget (`build.cmd debug` failed, release passed).
- An index into an object's cells is checked against that object's own size, never against a rectangle that holds
  it: a PivotTable's `output` takes in its filter area above the report, the mouse there made `ar - r0` wrap round,
  and `PivotReport::at` read past its cells (a debug build stopped on it, chaos seed 5806). `InfoAt` checks
  `rep.rows` / `rep.cols`; every `at(r, c)` does the same.
- JSON that comes from outside (a web answer, a file) is read with `find` / `contains` / `value`, never with a const
  `operator[]` on a key that may be missing: nlohmann asserts there in a debug build and reads past the map in a
  release one. STOCKHISTORY read `d["timestamp"]`, which Yahoo leaves out of a range without trading days
  (`Member` / `Element` in fn_online.cpp); a non-const `j["key"]` on an array or a string throws instead.
- A decision made per list is counted per list: the tile pool's idle trim summed the idle bytes of every block size
  into one number and spent it list by list, so a big block idle all window paid for the small block another list
  had just freed (the reuse test failed at random, when the 10 s window rolled over at that moment). A test of such
  a trim uses two sizes, with the idle block in the list that comes later.

### Python and the skill

- What a live table keeps per row (the time of its last update, its flashes) is kept by the row's key: kept by position,
  a person's sort left a quiet symbol's age on the row a live one moved to, and the stale rows read as fresh (finder
  f21-8). `BindRebuildMap` carries them from the old map to the new one; anything new kept per row is carried there too.
- A click action (`yc.interact.on_click`) runs on the host's thread beside a screen's live loop: what both change (a
  figure's items, a shared position) is changed under one lock. market_watch drew its chart from the click and from
  the loop at once, each saw the symbol change and added its lines, and a dozen fast clicks left seven copies of every
  line. A click action also runs on every click: an order button that a double-click must not send twice refuses the
  same order within a short window (the examples' `ex_orders.RiskLimits.duplicate_window`), and a quantity typed wrong sends nothing rather than a guess. It runs on a press and
  a release on the same cell, as a button: run on the press, a drag selecting a ladder's sizes sent an order. What a
  screen shows per price (the ladder's My Bid) adds up every order there (`Ladder.working`). A line that stands for an
  order stays in view (`drag_line(..., fit=True)`) and says when the order is gone (filled, refused). A timer chain
  (`Application.OnTime`) that a button pauses and resumes keeps one tick waiting at most, and a live table finds its
  rows by key, never by position: a person sorts it (demo tripled its updates and measured TSMC against MediaTek's
  open). A screen with several figures docks them (`Dock`, `Anchor=`): floating, each opened over the one before and
  the first, the screen's own chart, lay under the rest, and a single one floated over the cells the screen shows
  (backtest_report's trade list): ui_sweep's examples fail figures that cover each other or most of the sheet.
  The example screens are
  used as a trader uses them in `tests.test_live_screens` (tabs, rows, buttons, mistakes, while the data streams),
  checked by what they show (`plot.figures()` lists each plot's items): a new example screen gets its class there.
  The converged random tools never clicked an example's own controls on purpose and found none of these.
- What a button starts in the background (Install on the package bar) shows that it is working and ends in a state
  the person sees: the bar went away on Install, a failed install said only "Installation failed (code 1)" in the
  Error Log, and the example stayed blank. The bar says "Installing...", and a failure brings it back with the
  installer's reason (`env.install_failed`). Test each button of such a flow to its end, a failure too
  (`tests.test_live_packages`; every example in a runtime without numpy and pandas: `scripts\example_packages.py`,
  which found an example that needs numpy only at run time and got an error without the bar), and open the examples with the YCGrid they ship with: an older YCGrid registered for
  .ycg files offered their shared `examples/lib` modules as packages to install (`FolderExeFor` hands them over).
- An object refuses a member it doesn't have (`yc/_guard.py`, every plain class of `excel` and `ui`): `Borders.ColorIndex
  = 3` was kept as a Python attribute and did nothing. What every recorded macro sets and YCGrid has nothing for
  (`PatternTintAndShade`, `Font.Shadow`, `PrintCommunication`) is a property that takes it, or the macro stops there.
  `tests.test_recorded_macros` runs 500 lines as the recorder and people write them: a new member of that kind adds its.
- What stands for an object is one wherever the object is taken (`ActiveCell`, `Selection`, `Cells`, `rng.Rows`:
  `__class__` in `_ActiveProxy` / `_AsRange`): `Range(Selection, Selection.End(xlDown))`, in every recorded macro, raised,
  and nothing met it because every test wrote `excel.Range("A1")`. Write tests as macros are written (`from yc.excel import *`,
  the active objects passed as arguments), not only through full addresses.
- A property takes back what it reads: `None` (Excel's Null: not set, not a theme color, no outline), Mixed (-2) and
  text written back change nothing. `tests.test_object_sweep` writes every read-write property back on a hidden
  YCGrid; it found `FormulaArray` rewriting a whole table as one array formula, a rule's `Underline = None`
  underlining and a chart title's text turned into a formula. A new property keeps that test passing.
- A height worked out for a row (a bigger font, wrapped text) is set through `Document::FitRowHeight`, which leaves a
  hidden row hidden: a hidden row's size is 0, less than any font needs, and `Font.Size = 20` over a list brought the
  rows its user had hidden back. A merged cell grows no row (`RowHasUnmergedCell`, for the ribbon's font size and
  Python's alike): rows 3:4 under B3:C4 grew with B2:B5's font, kept the height after Cells.Clear, and counted in the
  sheet's last cell, so filters far down a later sheet tested blank rows (data_diff seed 930, found by replaying a
  shard and printing `wb.info`'s `used` after each case: a state one case leaves is found where it starts, not where it
  shows). A row sizes itself only while its height is what its cells measure (`RowsToFit`, empty cells with a font of
  their own included), so what grows a row sets that measured height (`OneLineRowHeight`): a formula of the font size
  gave another one, the row read as sized by hand, and Clear, ClearFormats or the font set back never shrank it.
  AutoFit Row Height asks the same question (`MeasureRow`) and answers it the same way: it measured the values only,
  so an empty cell in 24 pt went back to the standard height (Excel 16 keeps the font's line, measured).
- A border set takes the place of what the cell across it had on that line (`ClearFacingBorders`), and inserted lines
  keep only the borders both their neighbors have (`CopyNeighborFormats`): B1's thin bottom stayed under B2's thick top.
- The object model sets a border three ways, each measured apart: one edge (`Borders(xlEdgeTop)`) takes the facing
  line of the cell across away, while the Borders collection (`Range.Borders.LineStyle`) and `BorderAround` set the
  range's own lines and leave the cells around theirs (`range.border`'s `own`), the collection's inside lines on both
  sides of each, and `BorderAround(xlNone)` changes nothing (Excel 16, measured 2026-12-08, macro_diff seed 515). Taken
  as one rule, `Range("A2").Borders.LineStyle = xlNone` took A1's bottom line away.
- A border is the line between two cells, kept on either: a read of an edge takes the facing edge of the cell beside it
  when the cell has none (`shown_borders` in `range.style_get`, as Merge's `shown` does), and clearing it clears both
  sides. B3's top read None under B2's bottom line, where Excel reads the line.
- A property of a multi-cell range reads one value, as Excel's: the value the cells share, `None` when they differ.
  The bridge's per-cell answer (`range.get` of `numfmt`, `text`) is collapsed in Python; `NumberFormat` and `Text`
  returned the list itself, and `NumberFormat = None` wrote the format "None".
- A Python method acts on every area of a range (Delete, Insert, Copy, one formula for several areas: relative to the
  first area's corner), and an object that forwards members (`Range.Rows`, `.Columns`, `.Cells`) forwards to the range
  itself, assignments too (`__setattr__`): `Range("B2:C3").Rows.Delete()` deleted whole rows 2:3, `Union(...).Delete()`
  only its first area, and `rng.Rows.Hidden = True` was stored as a Python attribute and did nothing. The same goes
  for `Worksheet.Rows` / `Columns` without an index (`Rows.Hidden = False` did nothing), and a range keeps what made
  it whole rows or columns (`_by`, `_whole`): the whole sheet's `Cells.EntireRow` is the same rectangle as its
  `EntireColumn`, and `Hidden = False` on it showed the columns, not the rows.
- What the UI does after a format (rows that size themselves fit a bigger font or Wrap Text) is done after the same
  format from Python: the bridge calls the UI's helper (`FitRowsForStyle` through `OnUi`). `Range.Font.Size = 20` left
  the row at 15 points while the ribbon grew it, as Excel's object model does. Columns too: a number format that
  shows a number wider than a column nobody sized widens it (`ColumnsToWidenForFormat`, Excel 16 measured through
  ExecuteMso and `Range.NumberFormat`); YCGrid showed ######## after two Increase Decimals. A column a format widened
  is noted (`AppState::auto_widened`) and widens again, one sized by hand since keeps its width. So does a column a
  typed entry widened (`Document::typed_widths`): read as "not the standard width, so sized by hand", the first typed
  date's widening kept a longer datetime below it at ####, and the other grouped sheets never widened (Excel 16 widens
  both, measured by keys). A width an action set by itself is never taken for one a person set.
- A whole column's end marker (`ROW_END`, `kRowEnd`) never opts a request out of a rule: clamp it to the sheet and
  apply the rule. `req.r1 != kRowEnd` kept the filter out of `Range("B:B").Value`, `r.r1 < s->row_limit` out of
  EntireRow.Delete of every row, and `a[2] == ROW_END` read the whole sheet's rows as its columns (all measured in Excel).
  A comparison with it is such an opt-out too: `t.range.Contains(rect)` with A:B's marker was never true, and
  `Range("A:B").AutoFilter()` inside a table set the sheet's filter where Excel turns the table's off (`ClampToSheet`).
- A question about the cells an operation changes is asked of the range the script gave, not of one a helper grew to
  read from: FillDown of B4:E4 is sent as B3:E4 (row 3 is its source), and the merged-cell rule taken over B3:E4 met
  E3:G3 above and filled nothing, where Excel 16 copies row 3 in (data_diff seed 902; `range.fill`'s `orig`).
- A wait for an answer that comes in 0.03 ms never sleeps first: `time.sleep` takes a whole millisecond at least, and
  every property a script outside YCGrid read took one (`Connection._wait_frame`; feature walk f37-32). Measure a request's
  round trip (`tests.test_live_limits`) after a change to the connection.
- A range of many areas (a filtered list's visible cells: thousands) is one request and one argument: `_shown_areas`,
  `_set` and `_copy_areas` send every area at once, and a worksheet function gets the union in parentheses, which the
  functions that take one list read as one (`UnionListArg`: LARGE, RANK, PERCENTILE, SUBTOTAL). Asked an area at a time,
  copying 20,000 visible rows took 15 s, and LARGE of them was #VALUE! (feature walks f37-22, f37-23). Try a method over a
  filtered list of 100,000 rows with every other row hidden.
- A method whose Excel default is the selection (`Worksheet.Paste` without a Destination) takes the selection's area of
  the active cell, not the active cell alone: one copied cell pasted into B1:B3 filled B1 only.
- What moves a formula moves it as a copy does: `Range("C:C").FormulaR1C1` through a table's header writes the formula
  from C2, moved there by its text, and `C$1:C1048576` came out `C$1:C1048577`, where a copy (`FixOutOfBounds`) makes
  what falls off the sheet #REF! (Excel 16, macro_diff seed 803). Text written at a new place goes through the same check.
- A Python method that acts on a range sends the whole range, never only its first cell: `PasteSpecial` sent row
  and column, the bridge selected one cell, and a copy never filled the destination as Excel's does (`ui.paste`
  takes `rect`).
- What a call needs from the cell that made it is sent with it: a worksheet function in Python reads
  `Application.Caller` / `ThisCell`, and the engine's `RequestUdf` never sent the cell (Caller was always None). A
  request keyed by its arguments for sharing says what differs by caller (`per_cell_udfs`: the functions whose code
  reads it are called per cell).
- A Python setter whose None means "put it back" sends a flag of its own: None arrives as nil, and `MV::Has` is
  false for a nil key, so `Window.Caption = None` changed nothing until it sent `win_caption_reset`.
- A method of a sheet object (bound to its own YCGrid window) asks through that object, never the global
  `ActiveWorkbook` or `data.write_frame`'s channel: `Worksheet.SaveAs` of a sheet `Workbooks.OpenText` had opened in
  another window saved the first window's empty sheet.
- Every process that runs a project's code finds it the same way: the host and each `[[python.feeds]]` process call
  `yc.env.add_project_paths` (the project, its `lib\`, the `[python] paths`). The feed process's start line in
  python_feeds.cpp put the project folder alone on `sys.path`, so a feed couldn't import its `lib\` or the shared
  `examples\lib` modules, and the TXO example worked around it in its own code. A new process that runs project code
  calls the same function, and a test imports through it (`test_live.FeedPathsTest`).
- Python's warnings are messages, not errors: the host sends them as `log` of kind `warning` (`warnings.showwarning`),
  which the Error Log keeps with its messages. Left on stderr, numpy's RuntimeWarning from a PY cell fed zeros was
  logged as an error (chaos seed 5111).
- A request's parameter is read through `Need(p, "rect")` where the request can't do without it, never through
  `*p.Get("rect")`: missing, it was a null pointer, and a `yc` of another version beside YCGrid ended the person's window
  (found when a new client met an old build; `scripts/request_fuzz.py`, which sends every request without parameters and
  with wrong ones, found six more in its first minute). A list from a message reads nil past its end (`MVList`), text that
  comes in is made valid UTF-8 (`core::Utf8Valid`: bytes written as a value made every later answer that held them
  unreadable), and a message can't claim more items than its bytes. A new request is fuzzed by itself.
- What a script gives a building block is checked twice: refused in Python with a YcError where it comes in, and
  bounded in C++ where it is used, since a request can come past Python. A plot's fmt went to printf (`%s` read a
  pointer), a colormap number indexed ImPlot's table, a bin count and ImPlot's Scott rule over a NaN overflowed: each
  ended the trader's YCGrid (feature walks f12-8, f14-1, f14-2). A new number or text that reaches ImPlot, printf or
  an index gets both checks, and a live test that sends it past Python. `std::clamp` keeps a NaN (a dock ratio of
  0 / 0 asserted every frame), a span of 1e308 and -1e308 is infinite (a scatter's cell index went to INT_MIN), a
  size of 1e9 asks ImPlot for a billion pixels of ticks, and a layout that docks a container into one it holds
  loops ImGui's dock nodes (feature walks f14-7, f14-8, f14-17): check `isfinite` first, work spans on halves, bound
  sizes to a screen and walk a dock's parents before docking.
- The skill documents only what runs: check each member against `python/yc` and an event against a hidden YCGrid
  before writing it down, and mark planned ones (P2). An object that accepts any name (`__getattr__` returning a
  caller, `__setattr__` storing anything) hides a planned or misspelled member: refuse names it doesn't know, as
  `Application` now does (worksheet functions come from YCGrid's list), and keep `yc_python_status` to the events
  YCGrid fires (`host.FIRED_EVENTS`).
- A bridge request that evaluates a formula for Python passes `EvaluateFormula`'s `array` out and returns rows:
  the bare call keeps the top-left value only, and `Evaluate("{1,2,3}*2")` / `WorksheetFunction.Transpose` gave 2.
- An error value's number in Python is Excel's CVErr number (`XlError.Number`: #SPILL! is 2045, #CALC! 2050), from
  the one table in `yc/types.py`, with its `xlErr...` constant: a new error value gets its line there and in
  `tests.test_core`, or it reads as 2000 plus an internal number no script expects.
- A Python member takes Excel's arguments in Excel's order, all of them (the ones YCGrid has no use for taken and
  ignored): macros written for Excel pass them by position, and `Range.Sort(..., OrderCustom, MatchCase,
  Orientation)` raised a TypeError, `Workbook.Close(True, path)` too, and `Shapes.AddChart(xlLine, ...)` read the
  type as a chart style. `scripts/check_excel_parity.py` compares every method with
  `tests/data/excel_method_params.json` (`scripts/measure_excel_params.py`, from Excel's interop assembly).
- A collection Excel returns from a method (`PivotCaches`, `PivotTables`, `Scenarios`, `Trendlines`, `DataLabels`,
  `ChartObjects`) is a property returning a callable collection (`__call__()` is itself, `__call__(i)` its Item):
  recorded macros write `PivotCaches.Create(...)` without parentheses, and a bound method has no `Create`.
- A method that takes a reference as text takes R1C1 too, as recorded macros write it (`PivotCaches.Create(SourceData:=
  "Sheet1!R1C1:R5C2")`, `CreatePivotTable("Sheet2!R3C1")`), and a property Excel reads in R1C1 (`PivotTable.SourceData`)
  reads so: measure what Excel hands back before choosing the form.
- A change event's Target goes through `core::TidyAreas` (no area repeated or inside another, neighbours joined):
  the engine notes a change per write, and Ctrl+Enter reported its active cell and the selection as two areas.
- A call that starts a YCGrid window and then works with it names it by the process it started (`wb.new_window`'s
  `pid`), never as "an instance that wasn't there before": Workbooks.Add took a YCGrid another script started at that
  moment, and Workbooks.OpenText wrote its file into it (two gaps_fuzz runs side by side found it; `Open` matches its
  file).
- A public member YCGrid's own code also calls is changed for both readers: `Address(External=True)` made Excel's
  `[Book1]Sheet1!$A$1` (feature walk f1-11), and every chart, PivotTable source, Consolidate and worksheet function
  that passed a range as that text broke (34 jobs of a replay). Internal callers ask for what they need
  (`External="sheet"`): grep the member's callers before changing what it returns.
- A member that writes and reads a place uses one origin both ways: `Chart.Shapes.AddLine` took points from the
  chart's corner and `Shape.Left` read them from the sheet's, so the line "moved" when the chart did (Excel 16 reads
  the chart's, measured). Frozen panes and split panes are numbered differently by Excel (measured both): a rule
  measured on one layout is measured on the others before it is written down.
- Code that asks every other YCGrid window something (`Workbooks.Open`, `Workbooks(name)`) expects any of them to close
  between the listing and the request (`_workbook_names`): a window its user closed at that moment made Open raise
  `YcConnectionError` (parallel tests hit it whenever another test's YCGrid exited).
- A bridge request that answers a question the evaluator also answers (`Range("A1#")` and `=A1#`) applies the
  evaluator's rule (`SpillRange`: a formula whose result is one value is its own spill range), never a narrower one of
  its own: `Range("E1#")` of `=DROP({1;2;3},2)` raised while `=E1#` worked (Excel 16 gives $E$1, measured).
- Which format a save path means is decided once (`IsYcgSavePath`): every way a file is written (Save As, SaveCopyAs,
  the bridge's `wb.save`) asks it, or one of them writes `.ycg` bytes under an `.xlsx` name, as SaveCopyAs did.
- `excel.ActiveSheet` is a proxy that follows later activations (`ws = Application.ActiveSheet` keeps one sheet):
  a test that adds sheets after taking `ws = excel.ActiveSheet` writes and reads another sheet than it meant.
- A bridge request whose work grows with the workbook (writing a file of it) runs on the bridge's thread from a
  snapshot, with only what needs the UI (the sheet shown) asked through `OnUi`: SaveCopyAs to `.csv` wrote a million
  rows inside `OnUi` and the window stood still for 1.9 s.
- A request that posts work and answers before it runs (`ui.command`: the ribbon's commands post to the engine) can't
  report what that work refuses: counted in its `BlockScope`, the refusal raised only when the engine was faster than the
  reply, and data case 2093 failed at random. Such a request keeps its own scope (the UI says the refusal its way), or
  waits for the work (`Sync`) before it answers.
- A bridge request that fails raises (a `throw` or `E_APP` with the reason), never answers False: Python's `Save`,
  `SaveAs`, `SaveCopyAs` and `Close(SaveChanges=True)` ignored the answer, so a save that wrote nothing looked done.
  An error the UI's code would show as a message box during such a request goes into `AppState::quiet_error` (no box,
  as Excel's object model raises without one), and only a deliberate Cancel (`Workbook_BeforeSave`) answers False.
- Data a script hands YCGrid for it to read goes through memory, never a temporary file: `yc.data.view(DataFrame)`
  wrote `.npy` files that stayed after the window closed (50 million rows left 1.3 GB at every call), and the write and
  read took most of its 6 s. The columns go through a named shared memory section in their own types (`_SharedColumns`,
  `column_source.cpp`, which YCGrid maps and keeps open while the view shows them), and a file a person names is mapped,
  not read. Files the caller asked for (`save_columns`, `yccols_`) are the caller's and never deleted; YCGrid still
  removes at its start the `ycview_<pid>_` folders an earlier version's crash left (`RemoveLeftDataViewFiles`).
- Work over every row of a large dataset is done a column at a time in the column's own type (`engine/column_view`):
  a loop the compiler vectorizes, block ranges that skip what can't pass, the rows shown before when a filter only
  narrows, a sorted order kept by the column. Converted to doubles and tested row by row across every column, fifty
  million rows took seconds a step and twice the memory.
- Work over all of a large dataset that a person starts in a window (the Data View's sort and filter, at every key
  typed in its filter box) runs on a thread of its own over data shared read-only, the window drawing the rows it
  had, and a request that needs its answer waits for it off the UI thread: done in the frame, fifty million rows
  stood the window still a second a step. Time such a window's steps with another connection asking `ui.state`
  meanwhile, not only the step itself.
- A naive `datetime64` is a wall-clock time: shown as written (the Data View), as local time on a time axis
  (`plot_files`, as `yc.plot` takes naive times), and kept to its last digit (ticks, not seconds in a double):
  read as UTC, 08:45 showed as 16:45 in Taipei, and a tick's milliseconds were lost.

### Build and toolchain

- Build only through `scripts\build.cmd` (it sets `chcp 65001`): ninja run from a console in another code page reads
  no header dependencies from cl's localized `/showIncludes` lines, those objects never rebuild when a header changes,
  and the app crashes in unrelated code (garbage vectors). Delete objects that `ninja -t deps` lists without deps.
- `LNK1318` (PDB error; LIMIT) on ycgrid.exe: its release pdb grows with every build and stops past 6 GB; delete
  `build\msvc-release\apps\ycgrid\ycgrid.pdb` and build again.
- `LNK1104` on the unit test exe with nobody holding it: the incremental link of that large binary with its manifest
  resource fails (MSVC 14.51), so `yc_unit_tests` links with `/INCREMENTAL:NO`; link to another name to tell such a
  toolchain failure from a locked file.
- A staged folder keeps what an older build put there: `dist_*\licenses` still held the license of ImGui's embedded
  fonts, long since left out, and the wheel shipped it. Staging empties a folder it fills from a list
  (`YcStageDist.cmake`), and the wheel refuses a license `THIRD-PARTY-NOTICES.md` doesn't list.
- In a `.cmd`, `for /f ... in ('"C:\path\tool.exe" "arg"')` fails ("The filename, directory name, or volume label
  syntax is incorrect"): cmd strips the outer quotes. Leave a path without spaces unquoted
  (`%SystemRoot%\System32\certutil.exe`), and write a file without a trailing CRLF with `<nul set /p "=text"`.

### Editing files (agents)

- Source files on disk are CRLF even when Git Bash's `grep -c $'\r$'` says 0: patch scripts read with `newline=''`,
  normalize to `\n` and write CRLF back, or a search for `"...;\n}"` silently finds nothing.
- Writing files from a Bash heredoc turns `\\` into `\` and `\n` into a newline, quoted delimiter or not (`\b` of
  `scripts\basics.py` became a backspace, `\x00` a NUL): write patch scripts with the editor, never in a heredoc.
  `check_boundary.py` fails on a control character in any tracked text file.
- A tool call's text is JSON: a \u escape written in it arrives as the character itself, so a comment meant as
  `\u4e00` lands as a Chinese character in the source (write the backslash twice); a double-quoted
  `python -c "..."` in Bash expands `$*` (the Currency style lost its `$*`). After patching, grep the diff for
  non-ASCII (`grep -nP '[^\x00-\x7F]'`) and for the strings that hold `$`.
- Chain patch steps with `&&`: a failed step followed by `;` reran an old patch script and broke a file.
- A patch script writes the bytes it read (`open(p, 'rb')`, `.encode('utf-8')`), never `open(p, 'w')` without an
  encoding: on this machine that writes the system code page (cp950), and every non-ASCII character of document.cpp
  became bytes MSVC refuses (C4828). Decoding the file as cp950 and writing it as UTF-8 put it back.
- A probe's screenshot goes to an absolute path in a scratch folder: `ui.screenshot("x.png")` is written relative to
  the folder the probe ran in, and two run from the repository root were committed with the next `git add -A`
  (`.gitignore` now keeps root PNGs out), then a probe's JSON the same way: `check_boundary.py` fails on any file in
  the root that isn't one of its files (`ROOT_FILES`). Read `git status` before staging everything. A tool's own
  output goes to the temporary folder too: `yc_doc_fuzz --verbose` wrote its Excel copy where it ran, and it reached a
  pull request (doc_fuzz writes it to %TEMP% now).
- Git Bash turns an argument that starts with `//` into a path (`/`): a patch script given `// ---- marker` as an
  argument matched one character late and cut a slash off the file. Put markers inside the script, or start
  them with something else.
- After `Write` / `Edit` of a `.cmd`, keep CRLF, `chcp 65001 >nul` on line 2, and check labels are not duplicated.
