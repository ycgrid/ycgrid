# YCGrid development rules (for AI agents and contributors)

YCGrid is an Excel-like spreadsheet front end in C++ (Dear ImGui + ImPlot) controlled by Python. This file is read at
the start of every session, so it holds only what every change needs (12 KB at most, `check_lessons.py`). Read the rest
when the work asks for it:

| When | Read |
|---|---|
| finding your way, building, the tests and checks | [docs/developing.md](docs/developing.md) |
| before changing an area (UI, engine, files, charts, Python, probes of Excel) | its section in [docs/pitfalls.md](docs/pitfalls.md) |
| hunting bugs, and when to stop | [docs/random-testing.md](docs/random-testing.md) |
| a difference from Excel | [docs/excel-parity-backlog.md](docs/excel-parity-backlog.md) |
| a larger design change | [docs/YCGRID_PLAN.md](docs/YCGRID_PLAN.md) §0, [docs/adr/](docs/adr/) |
| branches, pull requests, releases | [docs/git-workflow.md](docs/git-workflow.md), [docs/releasing.md](docs/releasing.md) |

## What to work on

The people who use YCGrid are traders and researchers with real lists open all day. Time goes where they get hurt:

| | What it is | What to do |
|---|---|---|
| **P0** | a crash; lost or changed data; a file that doesn't open or comes back different; the window frozen for more than 3 s in everyday work on a list of up to 300,000 rows | fix now, before anything else |
| **P1** | a wrong number or result; a formula that can't be calculated; an everyday feature that does nothing or that people can't get out of | fix in the same round |
| **P2** | an everyday operation that behaves or looks different from Excel, with the right values | fix when a person reports it, or when it takes minutes |
| **ignored** | everything else: a rare combination whose values are right, where the selection lands after an unusual key sequence, which cells an odd layout's AutoSum proposes, Excel's own quirks | don't measure it, file it or fix it |

- *Everyday* means a trader or researcher would meet it in an ordinary week: typing and editing, copy / paste, fill,
  Undo, formats, sort, filter, find, inserting and deleting rows, tables, common functions, charts, PivotTables,
  freeze panes, printing, saving and opening (.ycg, .xlsx, .csv), live data, macros and Python on them.
- A random tool's finding is judged by the same table. Ask "who meets this, and what does it cost them?" before
  measuring Excel; if the answer is "nobody, nothing", close it as ignored and go on.
- A crash or lost data counts however rare the way to it is. A wrong value counts when the formula or command is one
  people use; a strange input that gives a strange error doesn't.
- No new features while a P0 or P1 is open.

## Language

- Talk to the person you work with in the language they use with you.
- **Everything in the repository is English**: code, comments, strings, docs, commit messages. Chinese appears only in
  `i18n/zh-TW.json`, `README.zh-TW.md` (kept in step with `README.md`), tests of CJK behavior, and as escaped data.
- UI text is `TR("English")` / `TRW(L"English")`. After adding strings: `python scripts/i18n_build.py extract`, fill in
  `i18n/zh-TW.json`, `python scripts/i18n_build.py build`; `check` must report 0 missing.

## Naming

The product is **YCGrid** (ADR 0014). Pick a form from this table, don't invent another:

| Form | Where | Examples |
|---|---|---|
| `YCGrid` | text people read, registry and window names, folders under Documents | `YCGrid.Workbook`, `Software\YCGrid` |
| `ycgrid` | file, folder, package and pipe names | `ycgrid.exe`, pip `ycgrid`, `\\.\pipe\ycgrid.<pid>` |
| `YCGRID_` | environment variables | `YCGRID_EXE`, `YCGRID_PYTHON` |
| `yc` / `Yc` / `YC` | the prefix of code identifiers | `import yc`, `namespace yc::`, `YC_NUM`, MCP tools `yc_*` |
| files, protocol | extensions, tags, protocol | `.ycg` (header `YCG1`), `.yctape`, protocol YCP |

- No product, file type, package or logo is named after Excel (`cel`, `xcel`, `Excel`); saying "works like Excel" is
  fine. Never "YC Grid", never `YC` alone as the brand, and never the word "VBA": Python takes its place (`yc.excel`).

## Git

- Work on a branch from `dev`; it goes in through a pull request to `dev`. `main` holds releases only. Don't push, open
  a pull request, merge or release unless the person asked for it.
- Commit messages are English: a first line saying what changes for the user, then details when they help. No
  `Co-Authored-By` trailer or other AI attribution, in commits or pull requests.
- Source files start with `SPDX-License-Identifier: Apache-2.0` in a comment (`check_boundary.py`).

## Design rules

- **Building blocks only** (ADR 0012, 0015). YCGrid is the UI and its speed. Feeds, bars, backtesters, order and risk
  management, positions, ready-made screens and scanners are the developer's code: provide the block they need (the
  C++ side, speed, stability) and show the composition in `examples/<name>`, never in `yc`.
- **What the UI can do, Python can do**: a command goes through the `CommandRegistry`, gets its line in
  `schema/commands.yaml` (`scripts/check_commands.py --write`), and new Python members, with Excel's names and argument
  order, are documented in `skill/ycgrid-python/references/object-model.md`.
- **Excel's habits, not every detail.** Don't propose again what the backlog lists under "Kept on purpose", "Regional
  settings, not differences" or "Not planned". No SharePoint, Azure or other Microsoft cloud features.
- **`.ycg` files stay backward compatible**: new state goes into new integer-keyed fields or chunks, with a save / load
  round-trip test and its line in `schema/model_fields.yaml`.
- Build, packaging and installation scripts are `.cmd` (UTF-8 without BOM, CRLF, `chcp 65001 >nul` on line 2, errors
  checked with `if not "!errorlevel!"=="0"`), never `.ps1`.

## Fixing a bug

1. Reproduce it, and judge it by the table above.
2. Write the test that fails: Catch2 in `tests/unit/` for the engine and formulas, `python/tests/` for Python and the UI.
3. Fix the cause where every path meets (the Document, the evaluator), not one key's handler. Look for the same
   mistake in the command's other paths and in its twins (rows and columns, the ribbon and Python, one cell and many).
4. Run the tests of what you touched, commit, go on. The full check runs once at the end of a round, not per fix.
5. A line in `docs/pitfalls.md` only for a P0 / P1 mistake someone will make again elsewhere: one rule, two lines at most,
   without the story. Better: a pattern in `scripts/check_lessons.py`. The story belongs in the commit message.

Don't write down history anywhere else (what a version changed, when something was measured, which seed found it): git
has it. A comment says why the code is as it is now.

## Building and testing

- Build: `scripts\build.cmd release /silent` (or `debug`). It also runs the Catch2 tests and stages `dist_release`.
- Python tests, from `python\`: `..\dist_release\runtime\python\python.exe -E -s -m unittest tests.test_core`.
- `scripts\check_all.cmd /quick` before a pull request; `scripts\check_all.cmd` once a day at most, and before a release.
- `scripts\common_use.py` does everyday work on realistic workbooks and checks every value: run it after a change to the
  engine, formulas, sorting, filtering, copying or files.
- `scripts\formula_growth.py` measures every function filled down a list (100 s): run it after adding a function or changing
  how one reads its ranges, with `--against <an older ycgrid.exe>` for the same answers.
- See a UI change in the running program: `yc.launch(hidden=True)`, `yc.ui.input(...)`, `yc.ui.screenshot(<absolute path>)`.
  Read the screenshot.
- A slow step is measured, not guessed: `scripts\ui_sampler.py <pid>`. A crash dump: `scripts\dump_stack.py <file.dmp>`.

## Safety

- Don't close programs the person is running, YCGrid and Excel included: stop only processes you started, by process id.
- Tests never open windows on the desktop, capture the screen, make sounds or touch the Windows clipboard.
- Don't write the registry (only `ycgrid.exe --install` does) and don't touch the system Python.
- Limit what a random tool or a probe may use: 6 GB of memory a process, and a time limit.
- Put scratch files, screenshots and probe output in the temporary folder, and read `git status` before staging.
