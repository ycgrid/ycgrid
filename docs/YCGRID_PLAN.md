# YCGrid: a high-performance Excel-like spreadsheet front end — design

> Project name: **YCGrid**; executable `ycgrid.exe`; C++ namespace and Python import package: `yc` (Python distribution name `ycgrid`); workbook files `.ycg`; control protocol YCP (YCGrid Control Protocol)
> Core technology: C++20, Dear ImGui **v1.93.0-docking** + ImPlot (master `851cdbd`), both pinned as git submodules (§3.2); Win32 + Direct3D 11; Python 3.12 in a separate process (YCP protocol)
> Terminology: this document uses Excel's terms — **row**, **column**, cell, worksheet, workbook, formula bar, name box, fill handle, ribbon.
> Scope: C++ front-end UI + Python back end, Windows only. Excel files: `.xlsx` / `.xlsm` open and a copy can be saved as `.xlsx` (values, formulas, formatting; ADR 0004); other languages are out of scope for this version (§1.2).
> This document is the main specification (§0–§15). Detailed interface definitions live in separate files in the repo; the files in the repo are authoritative.

## Contents

- 0. Guidance for implementing agents
- 1. Goals and scope
- 2. Performance targets (SLO)
- 3. Technology choices and dependency version management
- 4. System architecture
- 5. Data model
- 6. Formula engine
- 7. Dependency graph and recalculation
- 8. Rendering layer (Dear ImGui)
- 9. Charts (ImPlot)
- 10. UI object model, custom panels, floating windows and containers
- 11. Ribbon and window frame
- 12. Interaction and editing (matching Excel's behavior)
- 13. Python integration (separate process, Excel compatibility, project rules, automatic installation, one-click packaging)
- 15. Files: a backward-compatible, upgradable `.ycg`

---

## 0. Guidance for implementing agents

### 0.1 How to use this document

- It is the design: why the parts are built as they are. The code is authoritative for what they do today, and an ADR
  in [adr/](adr/) overrides a section it changes. Code comments refer to the section numbers, so they stay.
- Interfaces live in files of their own (hard rule 13); YCGrid's features are listed in [features.md](features.md).
- A larger decision that departs from a section gets an ADR.
- [YC] marks what Excel doesn't have. "to be calibrated" marks a value to compare with real Excel, not to guess.

### 0.2 Hard rules (a violation is a defect)

1. The **UI thread** never waits on IPC, never waits on a lock or the engine, and never does O(sheet size) work; per-frame cost may only be proportional to "the number of visible cells".
2. **Single writer**: the workbook model is modified only by the "engine coordinator thread" (workers dispatched during recalculation write only the cells they own). Every other thread sends a Command or writes into the Topic conflation table.
3. **Readers only read published snapshots** (UI, Python reads, saving, find), held by `shared_ptr` ([ADR 0001](adr/0001-snapshot-shared-ptr.md)); they never read the working version.
4. **Hot/cold split**: values (hot) are stored separately from formats / formulas / structure (cold); live market data only triggers copy-on-write of the hot layer.
5. The grid area must **not** use the ImGui Tables API or ImGui's built-in scrolling; it is always drawn with `ImDrawList` and has its own scrolling (§8.2).
6. **Every queue is bounded**; market data is always conflated ("last value wins") and must never build up a backlog.
7. **Incremental recalculation must equal a full recalculation**; checked at random by `scripts\calc_fuzz.py --mode recalc` (each step against `CalculateFull`) and `yc_doc_fuzz` (§7.7).
8. Core modules (`core/ model/ formula/ engine/`) **must not depend on ImGui**, and use Win32 only behind a few narrow calls (collation with `CompareStringEx`, file mappings for bound tables, thread names, environment variables). The product is Windows only; this rule keeps module boundaries clean and modules testable on their own (the Catch2 unit tests link them without the UI).
9. Per-cell work inside the render loop **must not allocate heap memory** (use a frame arena).
10. **No Microsoft Office icons, trademarks or other proprietary assets**; "faithful clone" means layout and behavior, and icons come from an open-source icon set (§3).
11. **ycgrid.exe does not embed Python**: all Python code runs in separate processes and talks over YCP (§13.3). Every wait ycgrid.exe does on Python is bounded; when the Python host crashes, restarts or is paused in a debugger, the UI keeps working and separate data feed processes (§13.13) keep pushing market data.
12. **The Python API uses Excel's names and values**: class, member and parameter names and constant values follow Excel (constants written by hand from the Excel type library, `python/yc/constants.py`); no invented synonyms; YCGrid-specific extensions are always marked [YC] (§13.5).
13. **Single source for external interfaces**: the MCP tools have `mcp/tools.json` (`mcp/gen_tools_doc.py` writes `mcp-tools.md`) and the UI commands `schema/commands.yaml` (`scripts/check_commands.py --write` writes `ui-coverage.md`); the object model's single source is `object-model.md` and the YCP methods' is the code. Interface changes must update them together.
14. **Render only the visible area**: invisible cells are still calculated (formulas, UDFs, events, saving), but are not formatted, laid out, evaluated for conditional formats, or drawn (§8.0).
15. **Portable folders**: project folders only use relative paths; copying the whole folder to another path or another computer is enough to run it (§13.15). ycgrid.exe **does not write the registry** in normal use; only when the user runs `install.cmd` (`ycgrid.exe --install`) does it write the `.ycg` file association under HKCU, and `uninstall.cmd` removes it completely (§13.16). The Python runtime is self-contained and doesn't affect any Python already on the system.
16. **All C++ code lives under `namespace yc`**, with sub-namespaces matching modules (`yc::core`, `yc::model`, ...); the Python import package is `yc`.
17. **Third-party UI libraries come in only as submodules**: imgui and implot live in `third_party/`, and **submodule contents must not be modified**; customization always goes through `src/ui/yc_imconfig.h` and wrapper layers (§3.2).
18. **Three version locks**: `third_party/deps.lock` + a CMake configure-time check + a compile-time `static_assert`; upgrades must go through an ADR and the §3.3 process, and ImGui must not be upgraded to a version ImPlot doesn't support.
19. **ImPlot is only called on the UI thread**; chart data is always prepared by the engine into a SeriesCache in the snapshot (§9.2), and the UI never scans cells per frame.
20. **Python never makes ImGui calls directly**: Python only changes properties of "declarative UI objects" and view state (through requests the UI thread runs at the start of a frame, `PythonBridge::OnUi`, §4.6), and the UI thread draws them; the UI thread never waits for Python.
21. **Backward-compatible files**: new versions must open every older `.ycg` (counted from `.ycg` 1.0); format changes must come with an upgrade function and compatibility corpus files (§15, `tests/compat/ycg/`). Saved content must not depend on ImGui's internal formats (such as `imgui.ini`).

---

## 1. Goals and scope

### 1.1 Goals

1. UI and feel very close to Excel (baseline: Microsoft 365 Excel), including the full **ribbon** (§11), scroll bar behavior (§8.2), merged cells, shortcuts and context menus.
2. A built-in Excel-compatible formula engine: syntax, operators, references, error values, type conversion, common functions; plus [YC] exact decimals and nanosecond timestamps (§5.2a).
3. Incremental recalculation over a dependency graph + multi-core parallel calculation + circular reference detection.
4. Complete cell operations: merging, borders, fonts, fills, alignment, number formats, conditional formats, data validation, freeze panes, filtering, sorting, etc.
5. **Excel-style charts**: drawn with ImPlot (§9); million-point series and live streams without stutter.
6. Python controls the front end from a separate process (§13): an Excel-compatible object model, workbook and worksheet events, [YC] per-cell OnChange, macros, UDFs, streaming (`=STREAM` / `=QUOTE`, like Excel's RTD). **Anything you can do in the Excel UI, Python can do** (§13.5a, coverage checked by CI). When Python crashes or is paused in a debugger, the UI keeps working.
7. **Python controls all UI objects** (§10): view state (selection, scrolling, zoom, windows), custom panels, charts, controls, floating worksheet windows, containers and layouts.
8. Performance: handle **1 million cells of live market data** at once without stutter; the data refresh interval is configurable (default 100 ms, 0–5000 ms; 0 shows every change).
9. Design mode (§12.9): drag **buttons and combo boxes** from the Developer tab onto the sheet, floating anywhere; clicks and changes call Python functions.
10. Floating sheets and containers (§10.5): worksheets can be pulled out into separate windows; empty containers can be created and windows docked into them; the layout is saved with the workbook and fully restored on reopen.
11. AI development tool chain (§13.12): Alt+F11 generates a project template and opens VS Code in one step; AI operates and verifies the UI through MCP tools; SKILL.md and CLAUDE.md are included.
12. Saving and loading (§15): one workbook is saved as one `.ycg` file; **every new version can open every older file**; the workbook has a built-in key/value store.
13. Portable folder distribution (§13.15): ycgrid.exe, the Python code and a dedicated portable Python 3.12 live in one folder; copy it to someone else and it just works, without touching the Python already on their computer; missing packages are detected and installed automatically.
14. One-click packaging and installation (§13.16): `.cmd` scripts; after installation, double-clicking a `.ycg` opens it in YCGrid.

### 1.2 Not doing / deferred

- **Not doing**: an Excel macro language, its editor, macro recording; the binary `.xls` format (`.xlsx` / `.xlsm` open and a copy saves as `.xlsx` since ADR 0004; the clipboard and CSV also work, §15.3); platforms other than Windows; languages other than Python (the protocol stays language-neutral so others can be added later).
- **Later, if somebody needs it**: C++ plug-ins, external programs writing shared memory directly, Python on another computer.

### 1.3 Defaults

| Item | Default |
|---|---|
| Platform | Windows 10 (1903 or later: the manifest's UTF-8 `activeCodePage`) / 11 x64 only; Direct3D 11 rendering |
| Process model | ycgrid.exe is the only entry point; one ycgrid.exe = one workbook main window (floating worksheet windows and containers belong to the same process). ycgrid.exe starts the Python host automatically, and the `.py` files in the folder bind to that instance (§13.1) |
| Python | portable CPython **3.12** (currently pinned to 3.12.15) in the project folder's `runtime\python\`; one-click upgrade (§13.15) |
| Project | one workbook + its Python code = one folder; the entry point is `main.py` (§13.1) |
| AI development environment | VS Code + Claude Code or GitHub Copilot, operating the UI through MCP tools (§13.12) |
| Sheet size | 1,048,576 rows × 16,384 columns by default (same as Excel); rows grow dynamically on demand (§5.1) |
| Files | a single `.ycg` file, backward compatible (§15); CSV (P1); xlsx open / save a copy (ADR 0004) |
| Calculation | automatic calculation by default; data publish interval 100 ms |
| UI libraries | Dear ImGui v1.93.0-docking + ImPlot master `851cdbd` (pinned submodules, §3.2) |

---

## 2. Performance targets (SLO)

### 2.1 Two kinds of "rate"

| Name | Meaning | Default | Range |
|---|---|---|---|
| Data publish interval `publish_interval_ms` | the shortest time between snapshots the engine publishes for changes from Python and data feeds (the first change after a quiet period is published at once; the user's own edits are never held back) | 100 ms | 0–5000 ms (0: every change) |
| Interactive frame rate | redraw rate while scrolling, dragging and typing | follows the monitor's vsync | — |
| Idle redraw | with no input, draw one frame only when a new snapshot is published | equals the publish interval | — |

The requirement "screen updates every 200–500 ms" refers to the **data publish interval**. If interactive redraws also dropped to 2–5 fps, scrolling and typing would lag noticeably and not feel like Excel, so redraws are **event-driven**: CPU/GPU are near zero when idle, data refreshes at the configured interval, and interaction redraws immediately.

Also, **user edits (pressing Enter) take a fast path**: the affected subgraph is recalculated and published immediately, without waiting for the next interval.

`publish_interval_ms` is kept in `settings.json` (`live_data.publish_interval_ms`, `docs/settings.md`), set in the Options dialog or from Python (`Application.PublishInterval`), and takes effect immediately while running.

### 2.2 Reference machine

The targets were set for an 8-core / 16-thread desktop CPU (recent Core i7 / Ryzen 7 class), 32 GB RAM, Windows 11, 1440p display, discrete or recent integrated GPU. The machine actually measured and its numbers are in `docs/benchmark.md` (currently an Intel Core Ultra 9 285HX with 64 GB); compare numbers only from the same machine.

### 2.3 Test scenarios

- **A quote wall**: 100,000 rows × 10 columns = 1 million live numeric cells, each updated twice per second on average (2 million updates/s in total); plus 200,000 formulas (mid price, spread, percent change, etc.) referencing those cells; publish interval 200 ms. Market data is fed by a Python data feed process (§13.13) or a bound table (`scripts\bench.py`, `scripts\stress_realtime.py`).
- **B heavy calculation**: 1 million formulas (10 columns × 100,000 rows, filled down as shared formulas), 30% dirtied each interval; plus 1,000 XLOOKUPs over 100,000 rows and 10 whole-column SUMs.
- **C Python UDF**: 50,000 cells calling a vectorized Python UDF (e.g. a Black-Scholes price), all recalculated every interval; Python runs in a separate host process.
- **E chart wall**, **F large sheet**: see §2.9.
- **D large file operations**: open and save 1 million cells (with formats), copy and paste 100,000 cells, sort 1 million rows, find across the whole sheet.

### 2.4 SLOs (the basis for Gates)

| Metric | Target | Scenario |
|---|---|---|
| UI frame time (continuous scrolling / drag-selecting while A runs) | p99 ≤ 8 ms, p99.9 ≤ 16 ms | A, B, C |
| Key press to screen response | ≤ 1 frame | A |
| Result shown after editing a cell (affecting ≤ 10,000 cells) | ≤ 30 ms | B |
| Market data write throughput: Python batches through shared memory (bound tables, ADR 0007) | ≥ 10 million/s | — |
| Market data write throughput: Python batches over YCP | ≥ 2 million/s | — |
| Engine work per interval (market data sampling + recalculation + publish) | A ≤ 20 ms; B ≤ 60 ms (8 cores) | A, B |
| Framework overhead of a 50,000-row vectorized UDF (excluding the function body, including cross-process transfer) | ≤ 15 ms | C |
| YCP round trip (named pipe ping) | p99 ≤ 200 µs | — |
| User edit → `Worksheet_Change` starts; button click → `_Click` starts | ≤ 5 ms (host idle) | — |
| `.py` saved → the new `Workbook_Open` starts (`yc init` template project, §13.11) | ≤ 2 s | — |
| UI frame time while the Python host is crashed, restarting or paused in a debugger | same as the first row | A |
| Publish jitter (not overloaded) | actual interval error ≤ ±5 ms | A |
| Market data to screen latency | ≤ publish interval + recalculation time + 1 frame | A |
| Engine memory (excluding Python) | ≤ 400 MB | A |
| Open a 1-million-cell `.ycg` | ≤ 1.5 s | D |
| Save a 1-million-cell `.ycg` (in the background, UI not frozen) | ≤ 1.5 s | D |
| Sort 1 million rows / find across the whole sheet | ≤ 1 s, UI not frozen meanwhile | D |

### 2.5 Degradation under overload

- Recalculation plus publishing takes longer than one interval: **skip the missed slots** (no catch-up publishes) and publish the latest state in the next slot; the status bar shows the actual interval and latency.
- Market data sources never block: a bound table's frame that repeats the waiting frame's keys and columns replaces it, so only the latest values are kept (ADR 0007). Python's requests and the UI's commands share the engine's one command queue (`Engine::Loop`), which publishes when the interval is due even while commands keep coming.
- Python UDFs over budget: that batch of cells keeps its previous values and is marked "calculating"; the results are merged in the next interval after they arrive (§13.8).
- Python host unresponsive (crashed or paused in a debugger): UDFs take the timeout path immediately, events are not sent, and the status bar shows a notice (§13.2).
- Every degradation event is counted and shown in the built-in "Performance" panel.

### 2.6 Key performance design at a glance

| Goal | Key design | Section |
|---|---|---|
| No stutter while scrolling and typing | event-driven redraw; no IPC or lock waits on the UI thread; render only the visible area; custom virtual scrolling (int64 positions) | §2.1, §8.0, §8.2 |
| 1 million cells of live market data | bound tables fed through shared memory, latest values win (ADR 0007); separate Python data feed processes don't compete for the host's GIL; `Range.BindTopics` avoids formula cost | §13.13, ADR 0007 |
| Publishing and reading never block each other | single writer + tile-level copy-on-write snapshots held by `shared_ptr` (ADR 0001); readers never wait on locks | §4.2, ADR 0001 |
| Fast recalculation | parallel recalculation in waves (ADR 0002) + early cutoff; shared formulas store one definition; lookup caches; volatile control | §6.3, §7.8, ADR 0002 |
| Python never slows the UI | Python runs in a separate process; every UI wait on Python is bounded; UDFs are called vectorized in whole batches | §13.2, §13.8 |
| Fast Python reads and writes | numpy arrays and bound tables read and written in one go | §13.6 |
| Saving and loading large files without freezing | background saves from a snapshot; parallel tile decoding; zstd compression | §15.1 |
| No compromise on correctness | incremental recalculation must equal full recalculation (`scripts\calc_fuzz.py`, `yc_doc_fuzz`); every queue is bounded | §0.2, §7.7 |

### 2.7 End-to-end latency budget

"Ultra-low latency" is defined by the table below; every row has a matching measurement, and missing a target is a defect.

| Path | Target (p99) | Key design |
|---|---|---|
| Key / mouse → screen | ≤ 1 frame | event-driven redraw, the UI thread waits on no lock or IPC, flip model + frame latency waitable (at most 1 frame of latency), `SetMaximumFrameLatency(1)` |
| User edit → formula results shown (affecting ≤ 10,000 cells) | ≤ 30 ms | urgent fast path (§4.3) |
| User edit → per-cell OnChange / `Worksheet_Change` starts | ≤ 5 ms (host idle) | §13.7a |
| Python changes view state (selection, scrolling, zoom, panel text) → screen | ≤ 1 frame + 0.2 ms | the request goes straight to the UI thread (`PythonBridge::OnUi`), bypassing the engine (§4.6) |
| Python `Range.Value = ...` → screen | ≤ 20 ms (144 Hz) | YCP 0.2 ms + the next publish (the first change after a quiet period at once, then at most every `publish_interval_ms`, §2.1) + 1 frame |
| Market data → screen | ≤ publish interval + recalculation time + 1 frame | bound tables (ADR 0007), the publish interval (§2.1) |
| Panel `LinkedCell` display → screen | same as cells (same snapshot) | no Python round trip (§10.3) |

Optional: on VRR (variable refresh rate) displays, present with `DXGI_PRESENT_ALLOW_TEARING` to reduce vsync waits.

### 2.9 SLOs for charts and large sheets

| Metric | Target | Scenario |
|---|---|---|
| UI frame time (20 charts, 50 series, 10 million points in total, 10 of them live streams) | p99 ≤ 8 ms | E |
| CPU per visible chart per frame | ≤ 0.3 ms | E |
| Zooming a chart to any range | downsampling cost proportional only to the chart's width in pixels | E |
| Ribbon CPU per frame | ≤ 0.3 ms (0.05 ms measured in the prototype) | all |
| Scrolling, jumping and Ctrl+End with RowLimit = 100 million rows (sparse data) | frame time within 5% of 1,048,576 rows | F |
| 3 floating worksheet windows + 2 containers open at once | no regression in scenario A's UI SLO | A |

Scenario **E chart wall**: 20 line / candlestick charts, with series sourced one third each from cell ranges, Python arrays and Topic streams. Scenario **F large sheet**: one worksheet whose RowLimit is grown to 100 million rows, with sparsely distributed data.

---

## 3. Technology choices and dependency version management

### 3.1 Technology choices

| Area | Choice | Reason | Alternatives / notes |
|---|---|---|---|
| Language | C++20 | concepts, span, jthread, atomic_ref | a C++23 subset (e.g. `std::expected`) where the compiler supports it |
| Compiler | Visual Studio 2026 (MSVC 14.5x, toolset v145) primarily, clang-cl secondarily | Windows-only releases | a `clang-cl-release` preset exists |
| Build | CMake ≥ 3.28 + CMakePresets + Ninja; vcpkg manifest; one-click build `scripts\build.cmd` (§13.16) | VS 2026 ships CMake, Ninja and vcpkg, nothing else to install | static CRT (`/MT`, vcpkg triplet `x64-windows-static`), so distributions don't need the VC++ runtime |
| GUI | **Dear ImGui v1.93.0-docking** (submodule) + imgui_freetype | dynamic fonts since 1.92 (any size, glyphs loaded on demand) → per-cell font sizes and CJK without pre-baking huge glyph sets; docking + multi-viewport support floating windows and containers | version pinning and upgrade process in §3.2, §3.3 |
| Charts | **ImPlot master `851cdbd`** (submodule) | same draw pipeline as ImGui, GPU batching, million-point scale; `ImPlotSpec` style API since 1.0 | the ImPlot v1.0 release is not compatible with ImGui 1.92.8+ (§3.2); 3-D charts are drawn from a projected scene instead of ImPlot3D |
| Platform back end | Win32 + Direct3D 11 (official imgui backends) | IME, clipboard, cursors and DPI straight from Win32 | Windows only |
| Icons | the Fluent UI System Icons font (MIT), embedded in ycgrid.exe | close to the Office style and legal to use; dynamic fonts render at any size per DPI | proprietary Office icons are banned (hard rule 10) |
| Parallelism | a small persistent worker pool in standard C++ (`core::ParallelFor`, `src/core/parallel.h`; one thread per logical core minus two) | no dependency; parallel recalculation in waves (ADR 0002) |  |
| Snapshots | copy-on-write with `std::shared_ptr` (`core::Cow`, `model::TileDir`; ADR 0001) | simple and safe to share across threads |  |
| Hash tables | the standard library's containers | |  |
| Allocators | the default allocator; a pooled allocator for tiles (`TileAllocator`, `src/model/tile_dir.h`) | |  |
| 128-bit integers | custom `yc::core::Int128` (`_mul128`, `_umul128`, `_udiv128` intrinsics) | exact decimals (§5.2a); MSVC has no `__int128` | |
| JSON | nlohmann-json (layouts, settings, reports) | | not used on hot paths |
| Python | **CPython 3.12** (python-build-standalone, portable), packages installed and managed by **uv** | 3.12 has the most complete package ecosystem; uv is fast, locks versions and downloads portable Pythons | upgradable (§13.15); free-threaded to be evaluated after moving to 3.14 |
| Python client | pure Python, with its own msgpack encoder (`yc/_msgpack.py`); live tables and plots send column frames through a shared-memory ring with `mmap` (ADR 0007) | no native extension, so any Python from 3.12 up works without a rebuild |  |
| IPC | Windows named pipes + msgpack framing (YCP, §13.3; C++ side `src/io/msgpack.cpp`) | low latency on the local machine | TCP (remote Python) is P3 |
| MCP server | YCGrid's own stdio JSON-RPC server (`python/yc/mcp/server.py`, standard library only) | VS Code (Copilot) and Claude Code both support MCP | — |
| Macro extraction | custom (pure-Python parsing of OLE compound files) | only reads macro code and control lists from .xlsm / .xls so AI can port them | a development tool, not a YCGrid feature |
| Interface sources | `schema/commands.yaml` (checked by `scripts/check_commands.py`), `mcp/tools.json` (`mcp/gen_tools_doc.py`), `docs/ycg-format.md` and `object-model.md` kept by hand | each interface has one source (hard rule 13) |  |
| Number to string | `std::to_chars` + a custom Excel number format engine (including [YC] `[epoch]` and nanoseconds) | | |
| Saving | a custom chunk format (§15) + msgpack (metadata) + zstd | backward compatible, upgradable | |
| Tests | Catch2 v3 (`tests/unit/`), Python `unittest` (`python/tests/`) | | |
| Excel reference data | probe scripts that drive a hidden Excel of their own over COM (`scripts/measure_excel_basics.py`, `scripts/measure_test_formulas.py`, `scripts/excel_diff.py`; no pywin32 needed) | expected answers are measured in real Excel and committed (`tests/unit/excel_measured_*.inc`, `tests/data/`) | only runs on development machines with Excel installed |
| Performance | Catch2 benchmarks (`yc_unit_tests "[bench]"`), `scripts\bench.py`, `scripts\bench_plot.py`, `perf.stats` over YCP | |  |
| Logging | the Error Log window and its log file (`errors` in `docs/settings.md`) | |  |
| Fuzzing | `yc_doc_fuzz` (`tests/fuzz/doc_fuzz.cpp`, the Document in-process), `scripts\calc_fuzz.py`, `scripts\formula_fuzz.py`, `scripts\chaos.py` | |  |

### 3.2 Dependency sources and version pinning

**Where each dependency comes from**

| Source | Packages | Reason |
|---|---|---|
| git submodules (`third_party/`) | imgui (docking), implot | source-level integration that needs exact control over versions and build settings (`yc_imconfig.h`); ImGui and ImPlot versions must move together |
| committed directly (`third_party/fluent-icons/`) | the Fluent icon font, codepoint map, LICENSE | just data files; the source commit is recorded |
| vcpkg manifest (`vcpkg.json`, pinned `builtin-baseline`) | freetype, nlohmann-json, zstd, zlib (the `.xlsx` ZIP container, ADR 0004), Catch2, pugixml (RibbonX customUI.xml, `.xlsx`) | ordinary C/C++ libraries, all versions pinned at once by the baseline |
| downloaded at packaging time (`scripts\package.cmd`) | uv, CPython 3.12.15 | only goes into the release folder, never into the repo |

**Version matrix** (single source: `third_party/deps.lock`)

| Package | Version | Pinned commit |
|---|---|---|
| Dear ImGui | v1.93.0-docking (`IMGUI_VERSION_NUM 19300`, 2026-10-14) | `b916186e66aa3c02b72c6ca17455516512ed8049` |
| ImPlot | master "1.1 WIP" (`IMPLOT_VERSION_NUM 10100`, 2026-10-10) | `851cdbdd60d1dfb64c23e987969694de0f547a6b` |
| Fluent UI System Icons | main | `463d58b8186f874ab2f51cf0a08b4ff5097c912f` |
| vcpkg registry | 2026.10.16 | `9eec002df1cd109f8f104cd966a763daf9751489` |
| uv | 0.12.24 | — |
| CPython | 3.12.15 | — |

**Why ImPlot is pinned to master instead of v1.0**: ImPlot v1.0 (2026-04-05) is only compatible up to about ImGui 1.92.7. ImGui 1.92.8 swapped the `thickness` and `flags` parameters of `ImDrawList::AddRect()` (the old signature is `= delete`), and 1.93 changed `AddLine()`'s half-pixel offset, switched closed shapes to inner strokes, merged `ImDrawListFlags` into `ImDrawFlags`, renamed `ImDrawFlags_RoundCorners*`, and removed a parameter from `ImGuiTextFilter::Draw()`. ImPlot's fixes for these changes (9751e23, 47c994a, 7eeb916, 09e2ba7) are only on master. Verified in M0: forcing a build with implot switched back to v1.0 produces errors such as undeclared `ImDrawListFlags_AntiAliasedLines` and `ImDrawFlags_RoundCornersAll` and a wrong argument count for `ImGuiTextFilter::Draw` (recorded in `third_party/README.md`).

**Three locks**

1. `third_party/deps.lock`: the URL, ref, commit and version of each submodule; the vcpkg baseline; the uv and Python versions.
2. CMake configure time (`cmake/YcDeps.cmake`): an uninitialized submodule, a commit mismatch, an `IMGUI_VERSION_NUM` / `IMPLOT_VERSION_NUM` mismatch, a non-docking branch, or a `vcpkg.json` baseline that disagrees with `deps.lock` — any of these is a `FATAL_ERROR`. `-DYC_ALLOW_DEP_DRIFT=ON` downgrades them to warnings, for upgrade testing only.
3. Compile time (`src/ui/yc_imgui_check.cpp`): `static_assert` on the version numbers, `IMGUI_HAS_DOCK`, `sizeof(ImDrawIdx) == 4`, `sizeof(ImWchar) == 4`.

**Build settings** (`src/ui/yc_imconfig.h`, injected into every TU through a PUBLIC `IMGUI_USER_CONFIG` to avoid ODR mismatches; the submodules must not be modified):

- `IMGUI_DEFINE_MATH_OPERATORS`, `ImDrawIdx unsigned int` (the grid area and large charts exceed 65,535 vertices), `IMGUI_USE_WCHAR32` (CJK extension blocks).
- `IMGUI_DISABLE_OBSOLETE_FUNCTIONS`, `IMPLOT_DISABLE_OBSOLETE_FUNCTIONS`: catch API drift early. ImPlot `851cdbd` builds with zero errors under these settings.
- `IMGUI_ENABLE_FREETYPE` (CMake option `YC_USE_FREETYPE`, ON by default).
- `IMGUI_DISABLE_DEFAULT_FONT`: ImGui's embedded fonts are left out; text uses the fonts in Windows' Fonts folder.
- `IMGUI_ENABLE_TEST_ENGINE`: only the test engine hooks, which the UI item recorder uses (`yc_ui_items.cpp`, `ui.items`) while a test turns them on.
- `IMPLOT_CUSTOM_NUMERIC_TYPES (float)(double)`: without the demos, only the needed types are instantiated, shortening build times (the ImPlot demo needs every integer type, so there is no restriction with `YC_IMGUI_DEMOS`).
- `IM_ASSERT` is routed to `yc_imgui_assert_failed()` (counted for tests as `ui.state()["imgui_asserts"]`; a debug build stops).
- Every TU, third-party ones included, builds with `/utf-8 /Zc:__cplusplus /permissive- /MP`; third-party sources add `/W0`, our own code `/W4 /bigobj` and `/WX` (CMake option `YC_WARNINGS_AS_ERRORS`, ON by default).

**Impact of ImGui 1.92.8 / 1.93 on this project's code**

- `AddRect()` always uses the new signature `(p_min, p_max, col, rounding, thickness, flags)`.
- Grid lines and borders are drawn with integer-pixel `AddRectFilled()` anyway (§8.3), so the 1.93 stroke semantics change doesn't affect them; only diagonal borders drawn with `AddLine()` need coordinates adjusted to the new semantics (no half-pixel offset).
- Font API: `AddRemapChar()` was renamed `AddRemapCodepoint()`; font data must stay alive until `RemoveFont()` (since 1.92).
- The second parameter of `PushFont(font, size)` is the unscaled base size; `GetFontSize()` is the scaled size and must not be passed back to `PushFont()`.

### 3.3 Upgrade process

1. Create a branch and write an ADR (`docs/adr/NNNN-upgrade-imgui-x.y.md`).
2. First make sure ImPlot supports the new ImGui: **when ImPlot lags behind, ImGui is not upgraded**; if necessary, temporarily fork ImPlot to our own GitHub account and note it in `deps.lock`.
3. Move the submodules (`git -C third_party\imgui checkout v1.xx.x-docking` etc.) and update `deps.lock`.
4. `scripts\build.cmd`: builds with zero warnings under `IMGUI_DISABLE_OBSOLETE_FUNCTIONS`.
5. Smoke test: `ycgrid.exe --warp --frames 300 --report r.json --screenshot s.png` (wide, medium and narrow widths), and open the ImGui / ImPlot demos for a visual check.
6. Screenshot comparison, performance benchmarks, layout save/load and the `.ycg` compatibility corpus all pass.
7. Commit `third_party/imgui`, `third_party/implot` and `third_party/deps.lock` together.

---

## 4. System architecture

### 4.1 Threads and data flow

```mermaid
flowchart LR
  subgraph EXE["ycgrid.exe (single process)"]
    UI["UI thread<br/>Win32 + ImGui + D3D11"]
    ENG["Engine coordinator thread<br/>sole writer of the model"]
    WK["Calc workers × N<br/>core::ParallelFor pool"]
    SRV["YCP threads<br/>named pipes (yc-python-host, yc-controller)"]
    SNAP[("Published snapshot<br/>shared_ptr, ADR 0001")]
    Q[["Engine command queue"]]
    UIQ[["UI request queue (OnUi)"]]
    SHM[["Column frame ring<br/>(shared memory, ADR 0007)"]]
  end
  PYH["Python host process<br/>(your .py files)"]
  CLI["Other clients<br/>MCP / Jupyter / CLI"]
  FEEDP["Python data feed processes<br/>(feeds)"]
  PYH <-- YCP --> SRV
  CLI <-- YCP --> SRV
  FEEDP <-- YCP --> SRV
  PYH -- bound tables, plots --> SHM
  FEEDP -- bound tables --> SHM
  SHM --> SRV
  UI -- edits / actions --> Q
  SRV -- write commands --> Q
  SRV -- view requests --> UIQ
  UIQ --> UI
  Q --> ENG
  ENG <--> WK
  ENG -- UDF batches / events --> SRV
  ENG -- publish --> SNAP
  SNAP --> UI
  SNAP --> SRV
```

| Thread (name in a debugger) | Responsibilities |
|---|---|
| UI (main thread) | Win32 message loop, ImGui + ImPlot, D3D11 (every swap chain of the main and floating windows), input state machine, IME, clipboard, running Python's view requests (`PythonBridge::OnUi`) at the start of a frame |
| Engine (`yc-engine`) | runs the command queue in order (`Engine::Loop`), schedules recalculation, publishes snapshots |
| Calc workers × N | parallel evaluation in waves (ADR 0002); N = logical cores − 2 (`core::ParallelFor`) |
| YCP (`yc-python-host`, `yc-python-send`, `yc-controller` and one thread per controller connection, `yc-request`) | reads the host's pipe; writes what the other threads queue for the host (events, function calls: none of them waits for a host that stopped reading); listens on the controller pipe; decodes requests, answers reads from the snapshot, turns writes into engine commands |
| Data feeds (`yc-feed`, one per feed) | starts a data feed process, logs its output and restarts it (§13.13) |
| Files and downloads (`yc-files`, `yc-download`, at most four each, `workers.h`) | ask the file system what the window wants to know by itself (the project's code changed, a linked workbook saved, `customUI.xml`), so that a network drive that stopped answering holds one of them and not the window; fetch `WEBSERVICE` and `IMAGE`. A save a person asks for is written on a thread of its own |
| Releasers (`yc-engine-release`, `yc-snapshot-release`) | free dropped undo entries and the snapshots the UI stopped using, off the engine and UI threads |
| Watchdog (`yc-watchdog`, `yc-dump-writer`) | notices a UI thread that stopped pumping messages and writes crash and hang dumps |
| (external) Python host and other clients | separate processes, see §13 |

No thread priorities or affinities are set (all threads run at normal priority).

### 4.2 Core principles

1. **Single writer + immutable snapshots** (MVCC): writes are centralized in the engine, and readers always see a consistent point in time (e.g. the bid and ask in the same row are never one new and one old).
2. **Hot/cold split + tile-level copy-on-write**: each interval only copies the tiles that were written.
3. **Conflation over queueing**: market data only keeps the last value, so there is no such thing as a backlog.
4. **Cost proportional only to the "visible range" and the "dirty range"**: rendering is O(visible cells), recalculation is O(dirty subgraph).

### 4.3 Engine main loop

The loop is `Engine::Loop` (`src/engine/engine.cpp`). It waits on one command queue (a mutex and a condition variable), runs the commands in order, recalculates (or calculates only what was entered, in manual mode) and publishes at once after a user's edit, or when `publish_interval_ms` has passed for changes from Python and data feeds. There is no `CalcPolicy`, `continuous_tick_ms`, `min_urgent_interval_ms` or epoch reclamation (ADR 0001); conditional formats are evaluated by the UI for the visible cells (§8.8).

### 4.4 Three input channels

The UI and every YCP connection post commands to the engine's one queue, and topic updates arrive over the pipe as `stream.push` (`Application.Topics.Push`). The shared-memory Topic conflation table with seqlocks and a dirty bitmap was never built; live data goes through bound tables and column frames in shared memory instead ([ADR 0007](adr/0007-data-binding-over-shared-memory.md)).

### 4.5 Snapshot publishing and memory reclamation (MVCC)

([ADR 0001](adr/0001-snapshot-shared-ptr.md)) every shared structure is copy-on-write through `std::shared_ptr` (`core::Cow`, `model::TileDir`), publishing copies the `Workbook`'s pointers into an `std::atomic<std::shared_ptr<const Snapshot>>`, and a snapshot is freed when its last reader drops it (the UI hands old snapshots to the `yc-snapshot-release` thread). There are no epochs, reader slots, `SheetSnapshot`, `BookSnapshot` or `CfTile`.

### 4.6 View state: requests the UI thread runs

Workbook state falls into two classes, each with a single owner:

| Class | Contents | Owner | Saved |
|---|---|---|---|
| Model state | cells, formulas, formats, merges, row heights and column widths, RowLimit, chart definitions, control definitions and values, panel definitions, KV | the engine coordinator thread (hard rule 2) | yes |
| View state | selection, active cell, scrolling, zoom, freeze panes, window positions and the dock tree, ribbon state, dialogs, status bar text | the UI thread | layout and view state go into the `LAYT` chunk (§15.5) |

View state such as selection and scrolling belongs to the UI thread and isn't in the engine snapshot. Python reaches it through requests the UI thread runs:

- **UI requests** (`PythonBridge::OnUi`): a YCP request that reads or changes view state (`Range.Select`, `ActiveWindow.ScrollRow`, `Zoom`, panel control properties, `Application.Layout`, `Selection`, `ActiveCell`, `VisibleRange`...) is queued for the UI thread, which runs the queue at the start of its next frame; the YCP thread waits for the answer. Before queuing, the engine publishes what this connection changed (`Engine::Sync`), so the UI sees it.
- `Application.Sync(Wait="ui")` [YC]: returns once the UI thread has handled what this connection sent before (e.g. scroll first, then take a screenshot); `Wait="engine"` once the engine has applied the writes.
- The UI never waits for Python; the YCP thread's wait for the UI is bounded by the request's timeout.

```mermaid
flowchart LR
  PY["Python (YCP client)"] -- view requests --> SRV["YCP thread"]
  SRV -- OnUi queue --> UI["UI thread"]
  UI -- answer --> SRV
  SRV -- model writes (commands) --> ENG["Engine"]
  ENG -- snapshot --> UI
  ENG -- snapshot --> SRV
```

---

## 5. Data model

### 5.1 Coordinates and limits: sheets grow dynamically

- 1,048,576 rows × 16,384 columns by default (same as Excel). **Rows grow dynamically on demand**, with a hard limit `max_rows` defaulting to 2,147,483,647 (kept within int32 so R1C1 offsets and Excel's Long stay safe).
- Internally 0-based: `row` is `uint32`, `col` is `uint32` (effective limit 16,384; dynamic column growth is P2, up to 65,536 columns), `sheet` < 65,536.
- `CellKey` (`uint64`): `sheet << 48 | row << 16 | col`, for hashing and sorting.
- `Rect { uint32 r0, r1, c0, c1; }` (closed intervals). Whole-column and whole-row references are "open rectangles": `r1` / `c1` is a sentinel meaning "up to the current limit" (§5.3).
- Each worksheet has a `RowLimit` (the current row count, stored in SHEET_META). It grows when:
  1. Python writes past the end: `Cells(2_000_000, 1).Value`, block writes, data feed processes appending data.
  2. Pasting, filling or CSV import goes past the end.
  3. Inserting rows would push data past the boundary (Excel refuses with "can't shift cells off the sheet"; YCGrid grows instead).
  4. It is set explicitly: [YC] `Worksheet.RowLimit = N`, or in the Options dialog.
- Growth amount: rounded up to a multiple of 1,048,576. Simply moving to the last row with the arrow keys does **not** grow the sheet (same feel as Excel); this can be turned on in Options.
- Growing is a structural change: it is written by the engine, appears in the snapshot and can be undone; the whole-column reference `A:A` automatically covers the new rows.
- The difficulty with column growth (P2): past XFD, strings such as `ABCD1` are valid names in Excel and would clash with cell references; growing columns needs separate naming rules and a notice to the user.
- Compatibility note: `Rows.Count` returns the current `RowLimit`, so the common Excel idiom `Cells(Rows.Count, 1).End(xlUp)` works as usual. When copying more than 1,048,576 rows to Excel, warn that Excel will truncate them.
- The usable row count is limited by memory: 16 bytes per non-empty cell (hot layer) + styles and formulas (cold layer); an estimation table (`docs/capacity.md`) is still to be written.
- Other Excel limits: 32,767 characters of cell text, 8,192 characters per formula, 64 levels of function nesting, 255 arguments, zoom 10–400%, 100 undo steps (configurable).

### 5.2 Value (16 bytes)

```cpp
enum class VType : uint8_t { Empty, Number, Bool, Error, StrInline, StrHeap, Decimal, Pending };  // Decimal: §5.2a
enum class Err   : uint8_t { None, Null, Div0, Value, Ref, Name, Num, NA,
                             GettingData, Spill, Calc, Python, Connect, Blocked };
// byte 0 = type; byte 1 = extra info (inline string length / error code / bool / stale flag)
// bytes 2..15 = inline string (UTF-8, up to 14 bytes: 4 CJK characters or 14 ASCII characters)
// bytes 8..15 = double / StrObj* / ArrayObj*
struct alignas(16) Value {
  uint8_t type, sub;
  uint8_t inl_head[6];
  union { double num; const StrObj* str; const ArrayObj* arr; uint64_t bits; };
};
static_assert(sizeof(Value) == 16);
```

- Numbers are always IEEE-754 doubles. **NaN / ±Inf must never enter a cell**; they always become `#NUM!` (Python UDFs can set `nan_as`).
- `Pending`: shows `#GETTING_DATA` while waiting for an async result the first time; later waits keep the old value and set the stale flag (a small mark in the cell corner) so quote screens don't flicker.
- Error value strings: `#NULL! #DIV/0! #VALUE! #REF! #NAME? #NUM! #N/A #GETTING_DATA #SPILL! #CALC! #PYTHON! #CONNECT! #BLOCKED!` (`#PYTHON!` and `#CONNECT!` are for Python exceptions and stream disconnects, `#BLOCKED!` for `=PY` while the Trust Center keeps the workbook's code disabled, §13.15 (e)).
- Arrays are not a cell value type: a formula result with several cells spills its values into the cells (ADR 0003).

### 5.2a Exact decimals and nanosecond timestamps [YC]

**The problem**: a double has only about 15.9 significant digits. `1729658400.123456789` (10 integer digits + 9 decimal places = 19 digits) stored as a double becomes `...400.1234567`, a precision of about 0.24 µs, and the nanoseconds are lost. Exchange timestamps in trading data are often epoch nanoseconds and must be stored, displayed and subtracted exactly.

**Value type `VType::Decimal`** (a Value is still 16 bytes):

```cpp
// byte 0 = VType::Decimal; byte 1 = scale (0–28)
// bytes 2..15 = 112-bit signed integer mantissa (little-endian, two's complement)
// value = mantissa ÷ 10^scale
```

- Can represent about ±2.6×10^33; with scale = 9 the integer part can reach about 2.6×10^24, far more than "10 integer digits + 9 decimal places" needs, exact throughout with no floating point involved.
- 128-bit arithmetic: MSVC has no `__int128`, so there is a custom `yc::core::Int128` (`_mul128`, `_umul128`, `_udiv128` intrinsics); property tests use Python's `decimal` module as the reference.

**Input**

- Numbers typed or pasted with more than 15 significant digits are stored as Decimal (scale from the number of decimal places), instead of padding the tail with zeros the way Excel does. This is a deliberate difference (documented here and in `docs/settings.md`); the option `excel_15_digit_input = true` restores Excel's behavior.
- During CSV import, number columns with more than 15 digits use Decimal automatically.
- Functions [YC]: `DECIMAL("1729658400.123456789")` (with one argument; two arguments are Excel's `DECIMAL(text, radix)`), `DECIMAL.SCALE(value, places)` (files saved before the formula dialect key, WKBK 6, read two-argument `DECIMAL` as this), `NOW_NS()` (volatile; Windows' `GetSystemTimePreciseAsFileTime` has an actual resolution of 100 ns, so nanosecond digits usually come from the data source), `EPOCH_TO_DATE(ts)` (converts to an Excel date serial for the date functions), `DATE_TO_EPOCH(d)`, `TS_PART(ts, "ns"|"us"|"ms"|"s")`.

**Arithmetic semantics**

| Operation | Result |
|---|---|
| Decimal ± Decimal | exact (scales aligned first); subtracting two timestamps (`=B2-A2`) gives the exact nanosecond difference |
| Decimal × Decimal | exact when the mantissa fits, otherwise rounded to scale 28 |
| Decimal ÷ Decimal | scale = max(both scales, 9), rounded |
| Decimal mixed with double | converted to double (may lose precision) |
| Comparison | exact when both sides are Decimal |
| SUM, MIN, MAX, AVERAGE, COUNT | exact for Decimal |
| Other functions | Decimal converted to double |
| Overflow | `#NUM!` |

**Display (number format extensions, §5.5)**

- Exact decimals use ordinary format codes: `0.000000000` prints all 19 digits using integer arithmetic.
- The `[epoch]` modifier treats the value as Unix epoch seconds. Time zones `[utc]`, `[local]`, `[tz=+08:00]` (P1), or `[tz=Asia/Taipei]` (P2, using the ICU built into Windows).
- Fractional seconds extended to `.000000000` (Excel's maximum is `.000`). Example: `[epoch][tz=+08:00]yyyy-mm-dd hh:mm:ss.000000000` → `2026-10-23 14:00:00.123456789`.
- The ribbon's Number Format drop-down and the Format Cells dialog gain a "Timestamp (nanoseconds)" category (the prototype already has the option).

**Python**

- `Range.Value` returns `decimal.Decimal` when it reads a Decimal; writing a `decimal.Decimal` stores it exactly. [YC] `Range.ValueNs` reads and writes int nanoseconds.
- `ToNumpy()` converts scale = 9 columns to `datetime64[ns]` or `int64`; writing a `datetime64[ns]` array stores Decimal(scale 9) automatically and applies a nanosecond time format to cells in the General format.
- Topics: `Topics.Register(name, Type=ycDecimal9)`.

**Other**

- Charts (§9.2): ImPlot coordinates are doubles. The SeriesCache records a `base` (Int128 nanoseconds) for time-axis series and stores x as "seconds relative to base", giving nanosecond local precision; the axis tick formatter adds base back for display.
- Saving: the `CELL` chunk's values include Decimal (`docs/ycg-format.md`).
- Clipboard: copying to Excel writes text with every digit, and warns that Excel only keeps 15.

### 5.3 Tiles and the tile directory

The directory and the tiles are copy-on-write through `std::shared_ptr` ([ADR 0001](adr/0001-snapshot-shared-ptr.md)); `src/model/tile_dir.h` and `src/model/sheet.h`:

```cpp
constexpr uint32_t kTileRows = 256, kTileCols = 16;
constexpr uint32_t kTileCells = kTileRows * kTileCols;            // 4096
// column-major within a tile: idx = (col % kTileCols) * kTileRows + (row % kTileRows)

struct ValueTile {                    // hot layer: 64 KB + header
  Value    v[kTileCells];
  uint64_t occ[kTileCells / 64];      // non-empty bitmap (for Ctrl+arrow jumps)
  uint32_t count;                     // non-empty cells
  uint32_t heap_strings;              // values holding a shared string (a copy only counts them again when > 0)
};
struct MetaTile {                     // cold layer
  uint32_t style[kTileCells];         // 0 = not set (inherits from row / column styles, §5.4)
  uint32_t formula[kTileCells];       // formula id; 0 = not a formula
  uint32_t formula_count, style_count;
};
template <class T> class TileDir {    // three levels, allocated on demand, COW
  // vector<shared_ptr<Chunk>>: a Chunk holds 256 shared_ptr<Page> (one row-tile band each, 65,536 rows a Chunk);
  // a Page holds 1,024 shared_ptr<T> (column tiles, 16,384 columns / 16)
};
```

- The top level of `TileDir` is a **growable vector** of Chunks; when RowLimit grows it is copied (pointers only) and old snapshots are unaffected. Writing a cell copies only the three nodes on its path. Spill ranges, notes, hyperlinks and other per-cell objects are per-sheet maps, not tile flags (ADR 0003).
- Why 256×16: range functions mostly run down columns (`SUM(B2:B100001)`) → column segments are contiguous; updates to one instrument spread over the columns of one row land in the same tile; a window (about 50 rows × 20 columns) touches only 2–4 tiles. The constants live in `src/model/tile_dir.h` (`kTileRows`, `kTileCols`).
- Engine-private (not in snapshots): the dependency index, the pending set and the per-round change bitmaps (`ChangedCells`, ADR 0002); there are no ranks.

### 5.4 Styles

Following Excel's `cellXfs` approach: `Font / Borders / Fill / NumFmt / Align / Protection` are each interned into ids, combined into a `Style`, which is interned again into a style id (`uint32`). Everything is append-only and immutable; unused entries are compacted away on save / load.

```cpp
struct Font    { uint32_t family; float size_pt; uint32_t color;
                 uint8_t bold:1, italic:1, strike:1, underline:3, script:2; };
                 // underline: none/single/double/single_accounting/double_accounting
                 // script: none/superscript/subscript
struct Border  { uint8_t style; uint32_t color; };   // 13 line styles + none
struct Borders { Border l, r, t, b, diag_up, diag_down; };
struct Fill    { uint8_t pattern; uint32_t fg, bg; }; // P0: solid; P3: patterns / gradients
struct Align   { uint8_t h, v, indent; int16_t rotation; bool wrap, shrink; };
struct Style   { uint32_t font, borders, fill, numfmt; Align align;
                 bool locked = true, hidden = false; };
```

- Line styles (same as Excel): thin, medium, thick, double, hair, dotted, dashed, dashDot, dashDotDot, mediumDashed, mediumDashDot, mediumDashDotDot, slantDashDot, plus none.
- Horizontal alignment: General, Left (Indent), Center, Right (Indent), Fill, Justify, Center Across Selection, Distributed (Indent). Vertical alignment: Top, Center, Bottom, Justify, Distributed.
- **Effective style resolution** (Excel's behavior): the cell's own style > the row style (when the row has a custom format) > the column style > the default. Formatting a whole column / row writes the column / row style and updates the styles of existing cells in that column / row; **it never materializes a million empty cells**.
- Colors: both RGB and theme colors (theme index + tint), for the Office-style color palette; theme color values are to be calibrated.

### 5.5 Number formats

Format codes are compiled into small programs and cached by id. Required support:

- Up to four sections `positive;negative;zero;text`, condition sections `[>=100]`, colors `[Red]` / `[Color10]` (localized Excel UIs may show localized color names; verify on a real machine), locale and currency `[$NT$-404]`, `[$-404]`.
- Digit placeholders `0 # ?`, thousands separators and scaling (trailing comma = ÷1000), `%`, scientific `E+ E- e+ e-`, fractions `# ?/?`.
- Text `@`, literals `"..."`, escapes `\x`, alignment spaces `_x`, repeat fill `*x`.
- Dates and times: `y yy yyyy m mm mmm mmmm mmmmm d dd ddd dddd h hh m mm s ss AM/PM A/P [h] [m] [s] .0 .00 .000` plus the localized AM/PM markers, including the rule that "`m` right after `h` or right before `s` means minutes".
- **ROC (Minguo) years**: `e` (year), `g/gg/ggg` (era name), e.g. `[$-404]ggge/m/d` (verify the output on a real machine).
- Localized Excel UIs show "General" in the custom format list under its localized name (e.g. `G/<General>` in the Traditional Chinese UI).
- Built-in format ids 0–49, plus the zh-TW locale-specific built-in formats (ids 27–36, 50–58, etc.), implemented from the built-in format table in the ECMA-376 spec (used only as a reference for Excel's behavior; includes `[$-404]e/m/d` and localized AM/PM time formats).
- **General format**: adjusts the displayed digits to the column width and switches to scientific notation when too large (about 11 significant digits, to be confirmed by measurement). Numbers in non-General formats that don't fit show `####`; **numbers never overflow into neighboring cells**.
- Display at most 15 significant digits; when parsing input, digits beyond 15 significant digits become 0 (Excel's behavior).

### 5.6 Merged cells

- One `MergeIndex` per worksheet: `std::vector<Rect>` + per-tile overlap lists + a top-left → merge id hash.
- Queries: the merge area a cell belongs to (O(1)), and every merge area intersecting the window (including those whose anchor is off screen).
- Invariants: merge areas never overlap; merging keeps only the top-left value (with Excel's warning); selections expand to fully include intersecting merge areas (§12.2).

### 5.7 Row heights and column widths: a sparse index

- An array sized by the row count would need 400 MB for 100 million rows (§5.1), so sizes are kept in **`DimIndex` = a default size + only the custom sizes** (`src/model/dim_index.h`: a sorted array with prefix deltas, rebuilt lazily once per batch of writes; entries set back to the default stay as stale ones and are compacted in bulk):
  - `Offset(i) = i × default + Σ(deltas of custom entries with index < i)`, O(log k).
  - `IndexAt(px)`: reverse lookup of which row a pixel falls in, O(log k).
  - k = the number of rows with custom heights; memory is proportional only to k, independent of RowLimit.
  - Hidden = custom size 0 (the original size is kept for unhiding); `NextVisible(i, dir)` skips hidden rows.
  - Units are pixels at 100% zoom, type int64: even 2.1 billion rows × 20 px won't overflow.
- Default row height and column width derive from the default font and are **to be calibrated**: in English Excel, Calibri 11 gives 15 pt (20 px) and 8.43 characters (64 px); other UI languages use other default fonts (historically PMingLiU 12 in Traditional Chinese; newer Microsoft 365 builds may differ) and different row heights, so follow the user's real machine. Externally (UI hints, clipboard, Python) Excel units are used: row height in pt, column width in "characters". The tooltip while dragging matches Excel: "Width: 8.43 (64 pixels)".
- **Automatic row height**: rows without a custom height must adjust when the font grows or wrap text is set. A lazy strategy is used: mark `needs_autofit`; the UI measures when the row enters the visible range (including one screen of prefetch above and below) and sends back `SetRowHeight`. Invisible rows aren't measured (§8.0) but adjusted when scrolled to, so the scroll bar position may shift slightly.

### 5.8 Strings

- Always UTF-8 internally; ≤ 14 bytes are inlined in the Value, otherwise an immutable, atomically reference-counted `StrObj { atomic<uint32> rc; uint32 len; char data[]; }` (`src/core/value.h`).
- Convert to UTF-16 only at Win32 boundaries (clipboard, IME, file paths).
- Lengths and positions in text functions are counted in **UTF-16 code units** (consistent with Excel); `LENB` and the other *B functions count with CP950 double-byte rules in the Traditional Chinese locale.

### 5.9 Other worksheet objects (sparse storage)

| Object | Storage | Notes |
|---|---|---|
| Defined names | tables at workbook / worksheet scope | can point to ranges, constants, formulas |
| Conditional format rules | per-sheet rule list: applies-to range (multiple rectangles), priority, "Stop If True" | §8.8 |
| Data validation | rules + applies-to ranges | |
| Notes, hyperlinks, rich text, spill ranges | per-sheet maps keyed by `row << 16 \| col` (`Sheet::notes`, `links`, `rich`, `spills`) | ADR 0003 |
| Filters | one AutoFilter range per sheet + per-column criteria | |
| Tables (ListObject) | per-sheet list (`model/table.h`), done | structured references |
| Overlay objects: charts, controls | one list per sheet + a spatial index keyed by row tile | §8.13, §9, §12.9 |
| Custom panels, containers, layouts | workbook level | §10 |
| Workbook KV, CustomDocumentProperties | maps at workbook / worksheet level | §15.7 |

---

## 6. Formula engine

### 6.1 Lexer

- Constants: numbers (`1`, `.5`, `1E+10`, `1e-3`), strings (`"..."`, with `""` as the escape), booleans, error values, array constants `{1,2;3,4}`.
- References: `A1`, `$A$1`, `A:A`, `$1:$3`, `A1:B2`, `Sheet1!A1`, `'My Sheet'!A1:B2`; 3D references `Sheet1:Sheet3!A1` (done: aggregate functions walk the sheets in tab order; such formulas are treated as dynamic references); R1C1 reference style (done: File -> Options or `Application.ReferenceStyle`; numbered column headings, formulas shown, typed and pointed in R1C1); spill references `A1#` (done); structured references `Table1[Column]` (done). When sheet names need quotes is checked against a real machine.
- Names and function names: may contain dots (`NORM.S.DIST`); Python UDF names (§13.8). When parsing formulas from Excel's clipboard, the `_xlfn.` / `_xlws.` prefixes are accepted and stripped (§12.6).
- Operators: `+ - * / ^ & = <> < > <= >= %`, range `:`, union `,` (only an operator inside parentheses), intersection (space), implicit intersection `@` (done, §6.7).
- Whitespace and newline tokens are kept, so the user's layout (including Alt+Enter) survives reconstruction.

### 6.2 Operator precedence and Excel quirks

| Precedence (high → low) | Operators |
|---|---|
| 1 | `:` (range), space (intersection), `,` (union) |
| 2 | unary `-` `+` |
| 3 | `%` |
| 4 | `^` |
| 5 | `*` `/` |
| 6 | `+` `-` |
| 7 | `&` |
| 8 | `=` `<>` `<` `>` `<=` `>=` |

Must be reproduced (all in the golden tests):

- `=-2^2` is **4** (unary minus binds tighter than exponentiation).
- `^` is left-associative: `=2^3^2` is **64**.
- String comparison is case-insensitive: `="a"="A"` is TRUE.
- Numeric text converts automatically in arithmetic: `="3"+1` is 4; `="2026/10/11"+0` becomes a date serial according to the locale.
- Blank cells are 0 in arithmetic and `""` in concatenation; for a blank cell both `=A1=0` and `=A1=""` are TRUE.

### 6.3 Compilation pipeline

`text → Lexer → Parser (hand-written Pratt / precedence climbing) → AST → semantic resolution (names, references, function ids) → constant folding → Bytecode`

- References are always converted to **R1C1 form** (relative parts store offsets, absolute parts store coordinates).
- **Shared formulas**: deduplicated into a `FormulaDef` by hashing the "R1C1 token sequence". `=C2-B2` in E2:E100001 is `=RC[-2]-RC[-3]` everywhere, so only one bytecode is stored; each formula cell takes only 4 bytes of `MetaTile.formula`. Relative references are resolved from the cell coordinates at evaluation time.
- `FormulaDef`: bytecode, reference list (with relative / absolute flags, for the dependency index), flags (volatile, dynamic references, contains Python UDFs, contains streams, array result), reference count.
- Editing part of a shared group needs no "splitting": each cell points to its own def and only reference counts are updated.

### 6.4 VM and evaluation semantics

- A stack VM. Stack elements `EvalValue` = scalar `Value` | reference `RefValue{sheet, rects}` (multi-area supported) | array `ArrayValue` (allocated in the calc arena).
- Example instructions: `PUSH_NUM/STR/BOOL/ERR/ARRAY`, `PUSH_REF/RANGE/NAME`, `NEG`, `PCT`, `BIN(op)`, `CALL(fn, argc)`, `JMP_IF_FALSE/JMP`. **IF, IFS, IFERROR, IFNA, CHOOSE and SWITCH evaluate only the chosen branch** (AND/OR don't short-circuit, same as Excel).
- Function ABI: `Value fn(EvalCtx&, ArgSpan)`; range arguments iterate tile by tile through `RangeView`, with a fast path for "all-numeric tiles".
- Error propagation: binary operations prefer the left operand's error; aggregate functions that hit errors in a range return according to each function's spec.
- Comparison and sort order: numbers < text < FALSE < TRUE; when sorting, errors and blanks go last. Chinese text is compared with `CompareStringEx("zh-TW")`; the default collation (stroke or Zhuyin order) is to be confirmed on a real machine.
- Dates: the 1900 date system (serial 1 = 1900/1/1, keeping the nonexistent 1900/2/29 = serial 60); the 1904 system is optional.
- Floating point: Excel has a special correction for "additions and subtractions whose result is close to 0" that depends on parentheses; whether to emulate it is decided by golden tests and recorded in `docs/excel-parity-backlog.md` when it isn't.
- Numeric limit ±9.99999999999999E+307; overflow is `#NUM!`.
- Legacy semantics: a range used in a scalar context (e.g. `=A1:A10` in row 5) uses implicit intersection; once dynamic arrays (§6.7) are enabled it spills instead.

### 6.5 Function library tiers

| Category | P0 | P1 | P2 |
|---|---|---|---|
| Math | SUM SUMIF SUMIFS SUMPRODUCT PRODUCT ABS SIGN INT TRUNC ROUND ROUNDUP ROUNDDOWN MOD SQRT POWER EXP LN LOG LOG10 PI RAND RANDBETWEEN CEILING.MATH FLOOR.MATH SUBTOTAL | QUOTIENT MROUND CEILING FLOOR EVEN ODD GCD LCM FACT COMBIN SUMSQ AGGREGATE trigonometric functions DEGREES RADIANS | SEQUENCE RANDARRAY |
| Statistical | AVERAGE AVERAGEIF AVERAGEIFS COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS MAX MIN MAXIFS MINIFS MEDIAN LARGE SMALL RANK.EQ STDEV.S STDEV.P VAR.S VAR.P NORM.DIST NORM.S.DIST NORM.INV NORM.S.INV | AVERAGEA MAXA MINA MODE.SNGL RANK.AVG PERCENTILE.INC/EXC QUARTILE.INC CORREL COVARIANCE.S SLOPE INTERCEPT FORECAST.LINEAR LOGNORM.DIST STANDARDIZE and the legacy compatibility names (STDEV, VAR, RANK...) | |
| Logical | IF IFS IFERROR IFNA AND OR NOT XOR SWITCH TRUE FALSE | | LET LAMBDA MAP REDUCE SCAN BYROW BYCOL MAKEARRAY |
| Lookup and reference | VLOOKUP HLOOKUP XLOOKUP INDEX MATCH XMATCH CHOOSE OFFSET INDIRECT ROW ROWS COLUMN COLUMNS ADDRESS | LOOKUP TRANSPOSE HYPERLINK | FILTER SORT SORTBY UNIQUE VSTACK HSTACK TAKE DROP CHOOSEROWS CHOOSECOLS TOCOL TOROW |
| Text | LEN LEFT RIGHT MID FIND SEARCH SUBSTITUTE REPLACE UPPER LOWER PROPER TRIM TEXT VALUE CONCAT CONCATENATE TEXTJOIN REPT EXACT | LENB LEFTB RIGHTB MIDB FINDB SEARCHB REPLACEB ASC DBCS CHAR CODE UNICHAR UNICODE CLEAN FIXED NUMBERVALUE T N | TEXTBEFORE TEXTAFTER TEXTSPLIT |
| Date and time | NOW TODAY DATE TIME YEAR MONTH DAY HOUR MINUTE SECOND WEEKDAY EDATE EOMONTH DATEVALUE TIMEVALUE | DATEDIF DAYS WEEKNUM ISOWEEKNUM NETWORKDAYS(.INTL) WORKDAY(.INTL) YEARFRAC | |
| Information | ISNUMBER ISTEXT ISBLANK ISERROR ISERR ISNA ISLOGICAL NA TYPE ERROR.TYPE | ISNONTEXT ISREF ISFORMULA ISEVEN ISODD CELL (subset) INFO (subset) FORMULATEXT SHEET SHEETS | |
| Financial | | PV FV PMT NPER RATE NPV XNPV IRR XIRR IPMT PPMT | |

- SUBTOTAL / AGGREGATE must correctly skip rows hidden by filtering (AutoFilter depends on this behavior).
- One file (or group) per function, with unit tests and golden tests; the function registry holds: name, argument signature (for autocomplete and argument hints), volatile, whether references are accepted, whether it can run in parallel.

### 6.6 Reference adjustment

| Operation | Rule |
|---|---|
| Insert rows / columns | references after the insertion point shift; inserting inside a range expands it; inserting just outside a range's edge doesn't (e.g. `SUM(A1:A10)` is unchanged by an insert at row 11 and becomes `A1:A11` with an insert at row 5) |
| Delete rows / columns | references shift; deleted single-cell references become `#REF!`; partially deleted ranges shrink, fully deleted ranges become `#REF!` |
| Cut and paste (move) | references to the moved cells move along; the moved formulas' own references don't change |
| Copy and paste | relative references adjust by the offset; going past the edge gives `#REF!` |
| Renaming a sheet | references are stored by sheet id, and the text is updated automatically by the reconstructor |
| Deleting a sheet | related references become `#REF!` |
| Sorting | rows move as in Excel; formulas move with their rows and adjust according to the rules |

After a structural operation: update the dependency index, update affected ranks, and mark every affected formula dirty. Structural operations longer than 100 ms show progress in the status bar (the UI doesn't freeze).

### 6.7 Arrays and dynamic arrays

- The `Array` value type, array constants, and array operations such as TRANSPOSE and SUMPRODUCT work.
- Dynamic arrays (ADR 0003) and spilling, LET / LAMBDA (variables and closures in the evaluator; named LAMBDAs through defined names), MAP REDUCE SCAN BYROW BYCOL MAKEARRAY ISOMITTED — spill ranges per sheet (`Sheet::spills`; members hold plain values), `#SPILL!` when blocked, `A1#` references, `@` implicit intersection, a blue border around the active cell's range, the anchor's formula grayed in the formula bar for members. Functions that expect one value are lifted over arrays (`FuncInfo::lift`). A change of spill range marks the dependents of its cells pending.
- CSE array formulas (Ctrl+Shift+Enter, done): one formula over a fixed range (`Document::SetArrayFormula`, a `cse` spill range), the result fitted to the range (one row / column repeats, the rest is `#N/A`), shown as `{=...}`, edited only as a whole; Python `Range.FormulaArray`, `HasArray`, `CurrentArray`.

### 6.8 Formula text reconstruction

- Text is rebuilt from tokens / the AST (function names and references in upper case, whitespace tokens kept); the displayed text after inserting / deleting rows and columns always comes from the reconstructor.
- `FORMULATEXT`, the formula bar and copying to the clipboard share the same reconstructor.

## 7. Dependency graph and recalculation

### 7.1 Index structures

The index is `engine::DepIndex` (`src/engine/dep_index.h`): for every referenced rectangle (a single cell is a one-cell rectangle), the formula cells that read it; removal is lazy (a generation number per formula cell, compacted when stale entries pile up). The spatial index has four classes:
  1. **Small rectangles** (covering ≤ 16 tiles): registered in the bucket of every covered tile;
  2. **Tall rectangles** (e.g. `A:A`, `B2:B100001`): registered in their "column tile band";
  3. **Wide rectangles** (e.g. `1:1`): registered in their "row tile band";
  4. **Both tall and wide** (close to the whole sheet): a global list.
- Queries are always **batched per changed tile** (`ChangedCells`, ADR 0002): every bucket is scanned once per propagation round (avoiding the combinatorial explosion of 10,000 `SUM(A:A)` × 1 million changes).
- Dynamic references (OFFSET / INDIRECT, names) are recalculated as volatile, and what they read is recorded as the formula's dependencies once it is calculated (`SetDynamicDeps`), so a spill or a cycle through them is found (§7.4). A formula that is dynamic by its names alone, each of them steady (no relative reference, no volatile function, OFFSET or INDIRECT, no function of the user's), then leaves the volatile set and waits for the cells it read, like a formula that names them itself, until a name or a sheet changes, or a table for the names that follow one (`Document::FollowNames`).
- Phase 2 (§7.8): shared formula groups are registered as a "relative mapping" instead of per-cell `PointIndex` entries.

### 7.2 Maintaining ranks (topological levels)

([ADR 0002](adr/0002-parallel-recalc-waves.md)) no ranks are kept. Pending formulas are evaluated in parallel waves (a formula that reads a still-pending cell is blocked and goes to the next wave), and a serial pass with circular-reference detection finishes long chains and cycles.

### 7.3 Recalculation algorithm: rank buckets + early cutoff + parallelism

([ADR 0002](adr/0002-parallel-recalc-waves.md)) recalculation runs in waves on the `core::ParallelFor` pool when at least `Document::kParallelMin` (512) formulas are pending, then a serial pass; there are no rank buckets and no mimalloc.

### 7.4 Volatile functions and dynamic references

- Volatile: NOW, TODAY, RAND, RANDBETWEEN, RANDARRAY, OFFSET, INDIRECT, CELL (partly), INFO, and Python UDFs marked `volatile=True`. Recalculated every calculation interval. (Remind users: `NOW()` makes all its dependents recalculate every interval, the same semantics as Excel.)
- A dynamic reference only knows its target at run time: if it reads "a dirty cell not yet calculated this interval" → abort this cell, raise its rank to "target rank + 1" and put it into that bucket (the rank is remembered). Exceeding the deferral limit counts as a cycle.
- Debug builds: a static reference that reads an uncalculated dirty cell asserts (it means the rank invariant is broken).

### 7.5 Circular references and iteration

- Default: once detected, the status bar shows "Circular References: Sheet1!B3", cells in the cycle keep their previous values (0 when new), and a warning pops up once, as in Excel.
- Iterative calculation (option): maximum iterations default 100, maximum change default 0.001; each SCC is evaluated repeatedly in a fixed order until it converges or reaches the limit.

### 7.6 Calculation modes

| Operation | Behavior |
|---|---|
| Automatic (default) | calculate on every change; market data is calculated per publish interval |
| Manual | market data and input update values as usual, but nothing is recalculated; the status bar shows "Calculate" |
| F9 | calculate all dirty formulas |
| Shift+F9 | calculate the active sheet only |
| Ctrl+Alt+F9 | force recalculation of all formulas |
| Ctrl+Alt+Shift+F9 | rebuild the dependency graph + recalculate everything |
| Options | automatic / manual, data tables, iterative calculation (maximum iterations and change); the calculation thread count is automatic (logical cores − 2) and not an option |

### 7.7 Correctness verification

- `scripts\calc_fuzz.py --mode recalc` (against a hidden YCGrid): random writes, formulas and structural changes; after each step the values calculated step by step must equal `CalculateFull`'s. `yc_doc_fuzz` (`tests/fuzz/doc_fuzz.cpp`) does the same on the Document in-process, with save / open checks and a full recalculation of what was saved.
- Randomized property tests: random DAG sheets + random edit sequences (including inserting / deleting rows and columns, pasting, renaming, merging), comparing incremental and full results.

### 7.8 Performance optimizations

| Item | Stage | Description |
|---|---|---|
| Lookup cache | built | exact matches in MATCH / XMATCH / XLOOKUP / VLOOKUP / HLOOKUP: build a hash index over the lookup vector, invalidated by the `col_version` of each column segment in the range. The symbol column of a quote sheet rarely changes, so the index stays valid for a long time; approximate matches use binary search directly |
| SUMIFS / COUNTIFS aggregation cache | P2 | for many calls with the same (criteria range, sum range), build a "criteria key → aggregate" hash once per interval |
| Per-column-segment summaries | P2 | sum / count / min / max per column segment per tile, invalidated on change, speeding up whole-column aggregates |
| Vectorized shared formula groups | P2 | consecutive cells with the same FormulaDef and rank are computed in one go by a columnar VM (SIMD) |
| Compressed group dependencies | P2 | relative mappings instead of per-cell PointIndex entries, reducing index memory for a million formulas |

### 7.9 Non-formula dependents: chart series and per-cell OnChange

- The source ranges of chart series (§9.2) are registered in the RangeIndex as "non-formula dependents": a change inside the range marks the series dirty, and the engine rebuilds the SeriesCache in parallel before publishing (only the changed chunks; incremental append when the range only grows downward).
- Per-cell OnChange (§13.7a) uses the same tile-bucketed spatial index (`ChangeWatchIndex`), but it doesn't take part in ranks or recalculation; it is only queried at the end of each interval for the tiles changed during that interval.

---

## 8. Rendering layer (Dear ImGui)

### 8.0 Principle: render only the visible area (verifiable)

Invisible cells are still calculated, but no presentation work is done for them.

| Work | Scope |
|---|---|
| Formula calculation, dependencies, UDFs, streams, events (including per-cell OnChange), Python reads and writes, saving, selection statistics; global statistics needed by conditional formats (top N, average, min/max); building chart SeriesCaches | **everything**, visible or not |
| Formatting numbers into text, fonts and text layout, overflow computation, automatic row-height measurement, per-cell conditional format evaluation, border composition, drawing buttons / controls / charts, chart downsampling | **visible area only**: the visible range of each pane of each window (main window, floating worksheet windows, windows in containers), plus one screen of scroll prefetch |

- Each frame the UI reads only the visible tiles from the snapshot. Render caches (formatted strings, measurements) for areas that left the visible area are kept within an LRU limit and dropped beyond it.
- Presentation-related computation for the visible ranges (such as the conditional formats of §8.8) is done by the UI from the snapshot; the engine isn't told the visible ranges.
- Windows that are fully covered or minimized are not drawn; render cost = the sum of the visible cells of every window.
- When scrolling to a new area, the first frame must already be drawable: formatting and conditional formats for the prefetch range are computed in the background first; if they aren't ready, values are drawn first and styles are filled in the next frame.
- **Counters**: cells processed per frame, formatting calls, text layouts, overlay objects and chart points, shown in the "Performance" panel and the status bar, and exposed to tests through YCP `perf.stats` (frame times, `grid_ms`, `visible_cells`, publishes, recalculation).
- **Acceptance**: on a 500-cell sheet, a 16.77-million-cell sheet (1,048,576 × 16) and a sheet with RowLimit = 100 million rows, the counters for the same visible range must be identical and frame times within 5%.

### 8.1 Windows, back end and frame pacing

- Win32 windows + D3D11; the swap chain uses the flip model (`DXGI_SWAP_EFFECT_FLIP_DISCARD`) + a frame latency waitable object (at most 1 frame of latency) to reduce input latency.
- The main loop uses `MsgWaitForMultipleObjectsEx` to wait on: Win32 messages, the engine's "new snapshot" event and animation timers at once. A frame is drawn only for: input events, a new snapshot, running animations (the copy marquee, caret blink, change flashes, smooth scrolling), or an explicit invalidate. After input, 2–3 extra frames are drawn so ImGui's state settles.
- `render_mode = continuous` is only for debugging and measurement.
- Main layout: the custom title bar, ribbon and formula bar at the top, the status bar at the bottom, and the main dock area (DockSpace) in between. The main window's grid area is docked in the main dock area's central node (no tab bar, can't be dragged away); worksheets can be pulled out into floating windows, and tool panes (the Immediate console, the Properties window, the Name Manager, the Watch window, the Performance panel), chart windows, custom panels and containers all use docking, and can be docked or pulled out into separate OS windows (multi-viewport, §10.5).
- While the main loop waits in `MsgWaitForMultipleObjectsEx`, messages for floating windows (other HWNDs) also count as input; modules can call `RequestRedrawIn(seconds)` to be woken for a redraw when a ScreenTip delay, auto-repeat or caret blink expires. Inside the modal loop of dragging a window border, a timer keeps redrawing.
- Custom mouse cursors (a thick white cross for selecting, a thin black cross for the fill handle, a four-way arrow for moving, split arrows for resizing headers): while the cursor hovers over the grid area, `ImGuiConfigFlags_NoMouseCursorChange` is set temporarily and the custom cursor is applied with `SetCursor` in `WM_SETCURSOR`; leaving the grid area restores it, so other ImGui widgets control the cursor as usual. Cursor images are drawn by us, not taken from Office.

### 8.2 Virtualization and custom scrolling: scroll bars exactly like Excel

**Coordinates**

- 1,048,576 rows × 20 px ≈ 20.97 million px, already beyond the integers a float can represent exactly (about 16.77 million); larger still once RowLimit grows → **ImGui's float scroll coordinates must not be used**.
- Each pane's scroll state: `top_row (uint32) + y_offset_px`, `left_col + x_offset_px`; absolute positions are computed in int64 from the prefix sums of the sparse `DimIndex` (§5.7); ImGui only sees small coordinates relative to the pane origin. The thumb position is computed as an int64 ratio, never through float.
- Freeze panes = up to 4 quadrants, each clipped and scrolled on its own axes; the scroll bars only control the scrollable quadrant.

**Scroll range (Excel's behavior)**

- **Scroll range = max(last row / column of the used range, last row / column of the current visible area, the active cell)**. At first the scroll bar is fixed to this range; dragging the thumb only moves within it.
- Only when the arrow keys, PageDown, the scroll bar arrows or the mouse wheel move past the range does it grow outward, and the thumb shrinks accordingly.
- When you scroll back into the used range and leave the extended area, the range shrinks back and the thumb grows. The exact moment of shrinking is "to be calibrated" against video recordings of Excel.
- While dragging the thumb, the range is frozen (it doesn't change as the visible area moves) and is recalculated only on release.

**Operation**

- While dragging the thumb, a tooltip shows "Row: 12345" / "Column: AB", and the visible area follows live before release.
- Clicking the scroll bar track = one page; holding an arrow or the track auto-repeats, with the initial delay and repeat interval "to be calibrated" (prototype: 400 ms / 50 ms); holding the track keeps paging until the thumb reaches the cursor.
- Wheel lines follow the system setting (`SPI_GETWHEELSCROLLLINES`); Shift + wheel scrolls horizontally; Ctrl + wheel zooms; touchpads scroll smoothly (fractional wheel deltas are accumulated).
- The horizontal scroll bar shares a row with the sheet tab bar, and the "⋮" splitter between them can be dragged to change the ratio (same as Excel).
- Scroll bars are drawn by us (Excel 365 style, colors to be calibrated), not ImGui scroll bars.

**Python**: scrolling is view state (§4.6), read and written through `ActiveWindow.ScrollRow`, `ScrollColumn`, `SmallScroll`, `LargeScroll`, `ScrollIntoView` and `Application.Goto`.

The grid (`src/render/grid/`) implements the range rules above, the drag tooltip, auto-repeat for arrows and track, and the tab bar splitter, and verifies an exact jump to the last row with 100 million rows.

### 8.3 Draw pipeline (per pane, per frame)

1. Compute the visible row / column range from the scroll state (O(log n)).
2. Use `ImDrawListSplitter` with 5 channels and a single cell loop: fills and conditional formats → grid lines → text → borders → overlays (selection, active cell frame, fill handle, copy marquee, colored formula reference frames, find highlights, validation drop-down buttons, note triangles, filter buttons).
3. Each pane does `PushClipRect` only once; per-cell text clipping uses `AddText(..., cpu_fine_clip_rect)` for fine clipping on the CPU, **without creating new draw commands**.
4. Horizontal / vertical lines (grid lines, borders) are always drawn with `AddRectFilled` at integer pixel coordinates (no anti-aliasing, crisp lines, unaffected by ImGui 1.93's stroke semantics change); dashed borders are sequences of short rectangles; only diagonal borders use `AddLine` (no half-pixel offset since 1.93, coordinates computed with the new semantics). `AddRect` always uses the new signature from 1.92.8 `(p_min, p_max, col, rounding, thickness, flags)`.
5. Grid line rule: no grid lines inside cells with a fill color or inside merge areas (Excel's behavior).
6. Zero heap allocations inside the loop; temporary strings use the frame arena.
- Budget: with about 5,000 visible cells full screen at 1440p, grid area CPU ≤ 2 ms per frame.

### 8.4 Text and fonts

- ImGui 1.92+ dynamic fonts (1.93 in this project): any font size directly with `PushFont(font, size)`, glyphs rasterized on demand → per-cell font sizes, zoom and CJK need no pre-baked glyph sets; DPI scaling goes through `style.FontScaleDpi`. Note that since 1.92 font data must stay alive until `RemoveFont()`.
- Font sources: system fonts are enumerated with DirectWrite (for the font drop-down) and resolved to file paths, loaded from `C:\Windows\Fonts`; **no font files are distributed with the program**.
- Fallback chain: Latin font → CJK fallback (Microsoft JhengHei by default) → symbol font, combined with ImGui's merge mechanism.
- Bold / italic: prefer loading the real weight files; otherwise use imgui_freetype's synthetic bold / italic flags.
- Underlines (single, double, accounting) and strikethrough are drawn as our own lines; superscript / subscript, mixed formatting within a cell (rich text runs) and text rotation are done (rotating the vertex range after AddText); vertical text P3.
- **Overflow rules** (Excel): only text overflows; left-aligned overflows to the right, right-aligned to the left, centered to both sides; stops at a non-blank cell or merge area; wrap text, shrink to fit, fill and justify don't overflow. Implementation: each visible row scans up to `overflow_scan_cols` (default 256) columns off screen on each side to find text that overflows into view.
- Wrap text: a custom line breaker (a UAX #14 subset + CJK line-start prohibition rules, e.g. CJK commas, periods and closing quotes never start a line), with Alt+Enter hard breaks.
- Shrink to fit: shrink using dynamic font sizes.
- Default vertical alignment and indent unit width: **to be calibrated**.
- Text quality: ImGui uses grayscale anti-aliasing, which differs from Excel (ClearType); tune FreeType hinting first, and if necessary (P3) write a custom font loader that rasterizes with DirectWrite (1.92 has a font loader interface).

### 8.5 Borders

- The border actually drawn is decided per "edge": for a shared edge, the setting with the higher weight among the two adjacent cells wins (the weight table is configurable and calibrated against real screenshots).
- Line widths at 100% zoom: hair / thin 1 px, medium 2 px, thick 3 px, double 3 px (1-1-1); the dash patterns of each dashed style are **to be calibrated**.
- Thick lines extend at corners to join correctly; merge area outlines are composed from the edges of their cells; diagonal borders are supported.

### 8.6 Merged cells

- Draw every merge area intersecting the pane (the anchor may be off screen); compute alignment from the **full merge rectangle** and then clip → text stays put while scrolling, no jumping.

### 8.7 Formatted string cache

- The UI keeps a `VisibleCellCache` per pane: key = cell; contents = value bits, style id, column width in pixels, zoom, formatted string (arena), measured width, format-code color override. Only entries whose value or column width changed are recomputed.

### 8.8 Conditional formats (evaluated only in the visible area)

The engine writes no `CfTile`. The grid evaluates the rules on the UI thread for the cells it draws, from the snapshot (`engine::CondFormatEval`, cached per sheet and snapshot in `src/render/grid/grid.cpp`); statistics over large applies-to ranges are kept across snapshots while their inputs are the same objects (`CondFormatEval::KeepStatsFrom`).

- Conditional format formulas must not call Python UDFs (a warning is shown when setting them).

### 8.9 DPI and zoom

- Per-Monitor DPI Aware v2; font scaling is updated when moving between monitors.
- Screen coordinates = round(prefix sum × zoom × DPI ratio): rounding the prefix sum as a whole avoids gaps and accumulated error.
- Ctrl + wheel and the status bar slider, range 10%–400%.

### 8.10 Custom ImGui widgets

The ribbon and custom title bar are in §11. Other custom widgets: an Office-style color picker (theme colors × shades, standard colors, recent colors, More Colors...), the border drop-down menu, a searchable font drop-down (DirectWrite enumeration, localized names first; font previews P2), the font size drop-down, the number format drop-down, the name box, **the formula bar and in-cell editor** (a custom multi-line text editor: colored references, autocomplete, IME), the sheet tab bar (including dragging out into floating windows, §10.5), the status bar, a modal dialog framework (Tab navigation, Enter / Esc), and controls (buttons, combo boxes, §12.9).

Every clickable widget only calls the command system (§11.5), so the same command is shared by the ribbon, context menus, shortcuts and Python.

### 8.11 Theme (to be calibrated)

The `Theme` struct (`src/ui/theme/theme.h`) defines tokens: grid line color, header background and text colors, header highlight for the selection, selection overlay color and opacity, active cell frame color and width, fill handle size, copy marquee style, ribbon / tab / status bar colors, dialog colors. Initial values are sampled from real screenshots supplied by the user; a "screenshot comparison" tool is provided.

### 8.12 Trading extensions (not native Excel, P2, can be turned off)

- **Change flashes**: briefly color cells in a given range when their values change (two colors for up / down, configurable fade time); the engine provides the epoch of each cell's last change.
- **Live status**: the status bar shows updates per second, recalculation ms and the actual publish interval.

### 8.13 Overlay objects

Charts (§9), buttons and combo boxes (§12.9) share an "overlay object" mechanism:

- A spatial list indexed by row tile; each frame only queries objects within the visible range, so cost is proportional to the number of visible objects.
- Hit testing comes before cells; in design mode clicking an object selects it, otherwise the click goes to the object itself (button Click, combo box drop-down, chart selection).
- Draw order: cell contents → selection frame → overlay objects (by Z order); with freeze panes they are clipped by the quadrant of their anchor.
- Placement: `xlMoveAndSize`, `xlMove`, `xlFreeFloating`, and [YC] `ycFloatWindow` (fixed to a window position, doesn't scroll, §12.9.3).

---

## 9. Charts (ImPlot)

### 9.1 Scope and mapping of Excel chart types

| Excel chart type | ImPlot implementation | Priority |
|---|---|---|
| Line (with markers, stacked, 100% stacked) | `PlotLine`; stacked values pre-accumulated by the engine | P1 |
| Column / bar (clustered, stacked, 100%) | `PlotBars` / `PlotBarGroups` (`Horizontal`, `Stacked`) | P1 |
| XY scatter (with smooth or straight lines) | `PlotScatter` / `PlotLine` | P1 |
| Area (including stacked) | `PlotShaded` | P1 |
| Pie, doughnut | `PlotPieChart` (custom renderers supported since v1.0) | P1 |
| Bubble | `PlotBubbles` (new in v1.0) | P2 |
| Combination + secondary axis | `ImAxis_Y2` (`Series.AxisGroup = xlSecondary`) | P1 |
| Stock / candlestick (OHLC) [YC, essential for trading] | drawn with the ImPlot item API (`BeginItem`, `GetPlotDrawList`, `PlotToPixels`) | P1 |
| Histogram | `PlotHistogram` | P2 |
| Heat map [YC] | `PlotHeatmap` | P2 |
| Sparklines | **without** `BeginPlot` (a plot per cell is too expensive); drawn directly in the cell with ImDrawList | P2 |
| Radar, waterfall, treemap, 3-D column / bar / line / area / pie, surface, contour | done: an engine scene (`engine/chart_layout`), 3-D charts projected and drawn back to front; the screen and the printed page draw the same scene | done |

### 9.2 Data path: the SeriesCache

- A chart object (ChartObject) is an overlay object on the worksheet (§8.13): anchor + size + Placement, stored in the cold layer, COW on change.
- Three series sources:
  1. **Cell ranges** (`=SERIES(name, X range, Y range, order)`, same as Excel): the source range is registered in the RangeIndex as a "non-formula dependent" (§7.9); when the range changes, the engine rebuilds the series before publishing.
  2. **Python arrays** [YC] `Series.SetData(x, y)`, `Chart.AppendData(x, y)`: large arrays go through shared memory (§13.4).
  3. **Topic streams** [YC] `Series.BindTopic(id, Capacity)` (§9.4).
- The engine builds a **SeriesCache**: SoA double arrays (x, y; stock charts also have open / high / low / close), split into chunks of 64K points with chunk-level COW; incremental append when the range only grows downward (new rows). The SeriesCache lives in the snapshot, and the UI reads chunks directly through ImPlot getters with zero allocations per frame.
- Time axes: x is "seconds relative to base", where base is Int128 nanoseconds (§5.2a), giving nanosecond local precision.

### 9.3 Downsampling

- For series over 100,000 points, the engine builds a **min/max pyramid** in the background (like a mipmap; each level merges two adjacent buckets).
- The UI picks a level from the current x range and the chart's width in pixels, binary-searches the visible interval of the sorted x, and emits a min and a max point per pixel column → whatever the zoom, cost is proportional only to the chart's width in pixels; results are cached by (series version, axis range, width).

### 9.4 Streaming time series [YC]

- `Series.BindTopic(topic_id, Capacity=100000)`: during ingest the engine samples the topic's value into ring chunks (timestamps from the topic slot's `timestamp_ns`); old chunks are reclaimed by epoch and are never used by a snapshot being read.
- Sampling rate: every ingest (every publish interval in interval mode, denser in continuous / vsync mode).
- Full tick history (never missing a tick): P2 `Topics.PushTick`, where the fast lane producer also writes a per-topic SPSC history ring.

### 9.5 Drawing

- Each pane draws only the visible charts (§8.0): `SetCursorScreenPos(chart top-left)` + `ImPlot::BeginPlot("##chart<id>", size)`, wrapped in the pane's clip rectangle with `PushClipRect(..., true)`.
- Charts are drawn above cells and the selection frame, interleaved with buttons and combo boxes by Z order.
- A chart can also be pulled out into a separate "chart window" and docked into a container or the main window (§10.5); its data is the same SeriesCache as on the worksheet.
- ImPlot is only called on the UI thread (hard rule 19); ImPlot's internal buffers are reused in the steady state, and heap allocations per frame are verified with counters.

### 9.6 Interaction

- Excel's behavior by default: click to select a chart, drag to move, 8 handles to resize, hover for value tooltips; ImPlot gets `ImPlotFlags_NoInputs`, with no panning or zooming.
- [YC] `Chart.Interactive = True`: enables ImPlot's panning, wheel zoom, box selection and double-click auto-fit (common for watching markets).
- Selecting individual chart elements (series, axes, legend): P2.

### 9.7 Style

- Fonts: 1.92+ dynamic fonts `PushFont(font, size)`, with separate sizes for the title, axes and legend.
- Colors, line widths, grid lines and legend appearance follow Excel's default chart style, "to be calibrated" (colors sampled from real screenshots).
- Styles are set through `ImPlotSpec` (which replaces `SetNext*Style` since ImPlot 1.0).

### 9.8 UI

- The ribbon's Insert → Charts group (the prototype already has column, line, pie and scatter); selecting a chart shows the contextual tabs Chart Design and Format (subset, §11.2).
- The Select Data dialog (P1), the Chart Elements "+" button (P2), chart sheets (P2).

### 9.9 Object model (Excel-compatible + [YC])

- `ChartObjects`, `ChartObject`, `Chart`, `SeriesCollection`, `Series`, `Axes` / `Axis`, `ChartTitle`, `Legend`, `Shapes.AddChart2(Style, XlChartType, Left, Top, Width, Height)`, `ChartObjects.Add(Left, Top, Width, Height)`, `Chart.SetSourceData(Source, PlotBy)`, `Chart.ChartType`, `SeriesCollection.NewSeries()`, `Series.Values` / `XValues` / `Name` / `Formula`, `Series.AxisGroup`, `Axis.MinimumScale` / `MaximumScale` / `MinimumScaleIsAuto`, `Chart.HasTitle`, `ChartTitle.Text`, `Chart.HasLegend`, `Legend.Position`; the `XlChartType` constants are generated from the type library.
- [YC]: `Series.SetData(x, y)`, `Series.BindTopic(id, Capacity)`, `Chart.AppendData(x, y)`, `Chart.Interactive`, `Chart.MaxPoints`, `Chart.Float()` (pull out into a chart window).
- Saving: the CHARTS chunk (§15.5).

---

## 10. UI object model, custom panels, floating windows and containers

### 10.1 Two paths

- Model state (single engine writer, saved) and view state (owned by the UI thread) are separate; Python reads and writes view state through requests the UI thread runs at the start of a frame (`PythonBridge::OnUi`, §4.6); the UI never waits for Python. `Application.Sync(Wait="ui")` returns once the UI has handled what the connection sent before.
- Python never makes ImGui calls directly (hard rule 20): Python only changes properties of "declarative UI objects", and the UI thread draws them. Across processes a round trip to Python every frame is impossible, so this is a precondition for low latency.

### 10.2 Window and view object model (Excel-compatible)

- `ActiveWindow`, `Windows`, `Window`: `ScrollRow`, `ScrollColumn`, `SmallScroll`, `LargeScroll`, `ScrollIntoView`, `Zoom`, `FreezePanes`, `SplitRow` / `SplitColumn`, `DisplayGridlines`, `DisplayHeadings`, `VisibleRange`, `Left` / `Top` / `Width` / `Height`, `WindowState`, `Visible`, `Activate`.
- `Range.Select`, `Range.Activate`, `Application.Goto(Reference, Scroll)`, `Selection`, `ActiveCell`, `ActiveSheet`, `Worksheet.Activate`.
- `Application.DisplayFormulaBar`, `DisplayStatusBar`, `StatusBar`, `ScreenUpdating`; [YC] `Application.RibbonDisplay` (Show Tabs and Commands / Show Tabs / Auto-hide).
- Each Window corresponds to one worksheet window (the grid area in the main window, a floating worksheet window, or a worksheet window docked in a container), each with its own scrolling, selection, zoom and freeze panes.

### 10.3 Custom panels [YC]

- Python declares them in `Workbook_Open` (`main.py`):
  ```python
  p = Application.Panels.Add("Risk", Caption="Risk Control", Dock=ycDockRight, Width=320)
  p.Controls.Add(ycLabel, "lblPnl", Caption="P&L", LinkedCell="Quotes!B2")
  p.Controls.Add(ycButton, "btnFlat", Caption="Flatten All", OnAction="Module1.FlatAll")
  cb = p.Controls.Add(ycComboBox, "cbAcct", ListFillRange="Settings!A2:A20", LinkedCell="Settings!C1")
  p.Controls.Add(ycChart, "chPnl", Chart=Sheet1.ChartObjects("PnL").Chart)
  ```
- Control types: Label, Button, TextBox, ComboBox, CheckBox, Slider, Chart, Separator, Group (row / column layout).
- **Two-way `LinkedCell` binding**: displayed values are read straight from the snapshot, with no Python round trip and zero latency; a user change is the same as editing the cell (fires `Worksheet_Change` and per-cell OnChange).
- Events: `OnAction = "Module1.Foo"` (the same OnAction string as Excel) or a Python callable directly; run on the host's macro thread.
- **Panels, controls, charts and containers are always saved in the workbook**, including those created by Python (marked `CreatedBy="python"`): definitions, positions, sizes and current values (ComboBox selection, TextBox text, Slider value...). On reopen they are drawn immediately, before Python starts (fastest startup); controls stay disabled until the host is ready.
- `Panel.Rebuild(KeepValues=True)`: when a panel is rebuilt, controls with the same names keep their old values. For UI versioning with the workbook KV, see §15.8.
- Panels can dock in the main window, dock into a container, or be pulled out into separate always-on-top windows with multi-viewport.

### 10.4 Python control of context menus and the ribbon

- Ribbon: `Application.CommandBars.ExecuteMso` / `GetEnabledMso` / `GetPressedMso` / `GetLabelMso` (done); RibbonX customization (done), see §11.9.
- Context menu customization (done): `CommandBars("Cell" | "Row" | "Column" | "Ply").Controls.Add` adds commands that call Python.

### 10.5 Floating worksheet windows and containers

**Worksheet windows**

- Each worksheet's grid area is a dockable window (ImGui docking + multi-viewport: when floating outside the main window it is a separate OS window with its own swap chain).
- Dragging a sheet tab off the tab bar (more than 16 px upward) turns it into a floating window; dragging it back to the tab bar, double-clicking the floating window's title bar, or clicking the window's ✕ puts it back in the main window. A floating sheet is marked "↗" on the main window's tab bar, and clicking it gives focus to its window.
- **The ribbon, formula bar, name box and status bar stay in the main window only**, and act on "the worksheet window that last had focus". Selecting a cell in a floating window shows that cell's contents in the main window's formula bar for editing; while entering a formula in point mode, clicking cells in other floating windows inserts cross-sheet references.
- Each worksheet window has its own scrolling, selection, zoom and freeze panes (≙ Excel's `Window`); every window reads the same snapshot.
- The main window always keeps at least one docked sheet (the last one can't be dragged out).
- Two windows on the same sheet (Excel's New Window, split panes): done.

**Containers [YC]**

- An empty dock area (a DockSpace host window) that can float anywhere, dock inside the main window, or be nested.
- What can dock into a container: worksheet windows, custom panels, chart windows, the Immediate console, the Properties window, the Performance panel.
- Creating: View → Window → New Container, or `Application.Containers.Add(Name, Caption, Left, Top, Width, Height, Floating=True)`.
- Docking: drag with the mouse (ImGui docking's dock hints, appearance to be calibrated), or `Container.Dock(item, Position=ycDockLeft|ycDockRight|ycDockTop|ycDockBottom|ycDockTab, Ratio=0.3)`, `item.Undock()`, `item.Float(Left, Top, Width, Height)`.
- Closing a container: undocks every window in it (they become floating windows); nothing is lost.
- Programmatic docking is implemented with DockBuilder (an ImGui internal API), all wrapped in `yc::ui::dock` (`src/ui/dock/`), so upgrading ImGui only needs changes here.
- **ImGui rule**: a DockSpace must be submitted before the windows that dock into it (in the same frame), otherwise the windows become small undocked windows.  Order: main dock area → main window grid area → containers → floating sheets → charts → everything else.

**Saving and restoring layouts**

- On save, the whole layout is written into the `.ycg` `LAYT` chunk (§15.5) and fully restored on reopen:
  - Main window: position, size, maximized / minimized, monitor.
  - Each floating window and container: screen coordinates, size, monitor and DPI.
  - Dock tree: for each root node (main dock area, containers, floating dock groups), split direction and ratio, tab order, active tab.
  - View state of each worksheet window: scrolling, selection, active cell, zoom, freeze panes.
  - Ribbon: the selected tab, collapsed state.
  - Positions and sizes of panels, controls and charts.
- **`imgui.ini` is not used** (`io.IniFilename = nullptr`): ImGui's ini is an internal format that changes between versions, which breaks backward compatibility (hard rule 21). Layouts are saved with our own versioned schema (`ycgrid.layout` v1) and rebuilt with DockBuilder on load; fields are only ever added, never changed, and readers ignore unknown fields.
- Safeguards when restoring: when the original monitor no longer exists (e.g. a second monitor was unplugged), move to the nearest monitor and clamp to its work area; scale sizes when the DPI differs.
- The restore frame must not call `SetNextWindowPos/Size` again for the same window (it would overwrite the restored values).
- Named layouts [YC]: `Application.Layout.Save("Trading")`, `Application.Layout.Restore("Trading")`, also stored in the workbook.
- Checked with `--save-layout` / `--load-layout`: dock a floating sheet into a container → save → close → reopen → container position, docked tabs, scroll position and ribbon tab are all restored.

**Python**: the `Windows` collection and `Window.Left` / `Top` / `Width` / `Height` / `WindowState` / `Visible` (Excel-compatible), [YC] `Window.Floating`, `Worksheet.Float(Left, Top, Width, Height)`, `Worksheet.Dock()`, `Application.Containers`, `Application.Layout`.

---

## 11. Ribbon and window frame

Everything is drawn with ImDrawList, without ImGui's default TabBar and Button appearance. Code: `src/ui/ribbon/`, `src/ui/titlebar/`, `src/ui/commands/`.

### 11.1 Window frame: a custom title bar

- `WM_NCCALCSIZE` turns the whole window into the client area (inset by one frame thickness when maximized), and `DwmExtendFrameIntoClientArea` keeps the DWM shadow.
- `WM_NCHITTEST`: frame edges return `HTLEFT` / `HTTOP`... so the user can resize; empty title bar space returns `HTCAPTION` (dragging, double-click to maximize, Aero Snap); **the maximize button returns `HTMAXBUTTON`**, which is what makes the Windows 11 snap layouts flyout appear. We handle the maximize button's hover and click via `WM_NCMOUSEMOVE` / `WM_NCLBUTTONDOWN` / `WM_NCLBUTTONUP`; the other buttons (QAT, minimize, close, search box) return `HTCLIENT` and are handled by ImGui.
- Title bar contents: the program icon (our own drawing, not an Office icon), the Quick Access Toolbar (QAT: Save, Undo, Redo), the file name, the search box (Alt+Q), minimize / maximize / close.
- Floating worksheet windows and containers use ImGui's title bar (so they can be dragged to dock).

### 11.2 Tab bar

- Regular tabs: File, Home, Insert, Formulas, Data, View, Developer. Page Layout, Review and similar tabs are added when their P3 features arrive.
- Contextual tabs: Chart Design / Format appear when a chart is selected, with a colored group header above the tabs.
- Operation: click to switch, mouse wheel to switch, double-click a tab or Ctrl+F1 to collapse the ribbon; when collapsed, clicking a tab expands it temporarily (it collapses again after clicking elsewhere or running a command); Ribbon Display Options (Auto-hide / Show Tabs / Show Tabs and Commands). Only the classic ribbon, no simplified ribbon.
- File opens Backstage: a full-window page with left-side navigation (Back, Info, New, Open, Save, Save As, Options, Close); Esc goes back. The Info page shows the ImGui / ImPlot versions (implemented in the prototype).

### 11.3 Controls

- Large buttons (32 px icon + up to two lines of text), medium buttons (16 px icon + text on the right), small buttons (icon only).
- Split buttons: the body and the arrow hover and click separately (large split buttons split into top and bottom halves).
- Toggle buttons (B, I, U, alignment; alignment has mutually exclusive groups), drop-down menus (ImGui popups styled like Excel; items can have icons and shortcuts).
- Combo boxes: font name (system fonts enumerated with DirectWrite, localized names first, type to search), font size (type directly, Enter applies), number format (including [YC] Timestamp (nanoseconds)).
- Galleries: cell styles, conditional formats, scrollable and expandable (P1).
- Color split buttons: the color bar under the icon shows the last used color; the arrow opens an Office-style palette (10×6 theme colors, standard colors, More Colors).
- Check boxes (View → Gridlines, Headings, Formula Bar).
- Group labels, the dialog box launcher ↘ in a group's bottom-right corner, group separators, ScreenTips (title + shortcut + description, shown after a delay; the event-driven loop is woken to redraw when the delay expires).

### 11.4 Adaptive scaling (Excel's scaling behavior)

- Layout data: Tab → Group → Block (Large / Stack / Rows) → Item.
- Each group has 4 stages: **Large → Medium → Small → Collapsed**.
  - Medium: large buttons (except those marked `keep_large`, such as Paste) become stacked medium buttons (3 per column).
  - Small: stacked buttons drop their text; combo boxes in two-row layouts get narrower and their labels hide.
  - Collapsed: the whole group becomes one large button (group icon + name + ▾), and clicking it pops up the full group.
- Solving: first compute each group's width at each stage; as the window gets narrower, shrink step by step in reduction order (default: at each stage, from the rightmost group leftward) until everything fits. The reduction order can be specified per tab in the layout data; details "to be calibrated".
- Caching: group widths are cached by (DPI, font size), solutions by (tab, available width, DPI); recomputed only when these change.
- Measured in the prototype: stages `2,2,2,3,3,3,3` at a window width of 1150 px (150% DPI) and `2,2,3,3,3,3,3` at 820 px; ribbon CPU about 0.05 ms per frame.

### 11.5 Command system (single source)

- `CommandRegistry` registers each command under an idMso-style id (`Bold`, `PasteSpecial`, `MergeCenter`...): `execute`, `enabled`, `pressed`, label, ScreenTip, shortcut, icon.
- The ribbon, context menus, shortcuts, the QAT, Backstage and Python (`ExecuteMso`) all go through it, so each command is written once.
- The ribbon layout is a C++ table in `src/ui/ribbon/ribbon.cpp` (`BuildDefaultTabs`). A workbook adds its own tabs with `customUI.xml` (§11.9).
- Command coverage check (§13.5a): every command must have a Python entry point.

### 11.6 State binding (zero latency, no scanning)

Toggle and enabled state is kept in the `Command` itself (`pressed`, `enabled`, `src/ui/commands/command_registry.h`); there is no `UiContext`.

### 11.7 Other

- KeyTips (press Alt to show letter badges, navigate level by level): done.
- QAT: in the title bar; right-click "Add to Quick Access Toolbar", or Customize Quick Access Toolbar; stored in `settings.json` (`ribbon.quick_access`, per user, not per workbook; `docs/settings.md`).
- Search (Alt+Q, the title bar's search box) over the CommandRegistry: done.

### 11.8 Icons and appearance

- The Fluent UI System Icons font (MIT, pinned commit) is embedded in ycgrid.exe's resources and rendered at any size per DPI with 1.92+ dynamic fonts.
- `tools/gen_icons.py` generates `src/ui/icons/yc_icons.h` from Fluent's codepoint map (it only outputs the icons used and fails on unknown names).
- The map from imageMso names to our icons is a table in `apps/ycgrid/custom_ribbon.cpp` (for RibbonX). Only the names are borrowed; no Office image files are used (hard rule 10).
- Color tokens live in `src/ui/theme/` (later loaded from `themes/excel_light.toml`), all "to be calibrated".

### 11.9 Controlling the ribbon from Python

- Done (Excel-compatible): `Application.CommandBars.ExecuteMso("Bold")`, `GetEnabledMso`, `GetPressedMso`, `GetLabelMso` (`GetImageMso` is not provided).
- Done [YC]: **a RibbonX subset** — put `customUI.xml` (Excel's customUI format) in the project folder; parsed with pugixml (vcpkg) and reloaded when the file changes.
  - Elements: tab, group, button, toggleButton, splitButton, menu, dropDown, comboBox, editBox, checkBox, gallery, separator, labelControl, dialogBoxLauncher.
  - Attributes: `label`, `size`, `imageMso`, `onAction`, `onChange`, `getEnabled`, `getVisible`, `getLabel`, `getPressed`, `getText`, `getSelectedItemIndex`, `getItemCount`, `getItemLabel`; callbacks are Python functions named in the XML (`onAction="Ribbon.OnStart"` = `OnStart` in `modules/Ribbon.py`) and return their values.
  - `tab idMso="TabHome"` (and the other built-in tabs) adds groups to a built-in tab; `idMso` on a control uses YCGrid's command of that name.
  - `onLoad` receives an `IRibbonUI`, which provides `Invalidate` and `InvalidateControl`.
  - Low-latency rule: results of get* callbacks are cached until `Invalidate`; queries are asynchronous, and the UI shows the last value or the default meanwhile, never waiting for Python (Excel's semantics).

### 11.10 Performance

- Ribbon CPU ≤ 0.3 ms per frame (0.05 ms in the prototype); layout caching; hover state only triggers redraws when the mouse moves.

---

## 12. Interaction and editing (matching Excel's behavior)

### 12.1 Mode state machine (shown in the status bar: Ready / Enter / Edit / Point)

| Mode | Entered by | Arrow keys | Leaving |
|---|---|---|---|
| Ready | default | move the active cell | — |
| Enter | typing directly (replaces the content) | confirm and move | Enter / Tab / arrow keys confirm; Esc cancels |
| Edit | F2, double-clicking the cell, clicking the formula bar | move the caret | Enter / Tab confirm; Esc cancels; F2 switches back to Enter |
| Point | while entering a formula, when the character before the caret is an operator, `(` or `,` | select a reference and insert it into the formula | keep typing to return to Enter mode |

- The direction after Enter is configurable (down by default); Shift+Enter goes up, Tab right, Shift+Tab left; pressing Enter within a selection cycles inside the selection.
- Ctrl+Enter applies to the whole selection; Alt+Enter inserts a line break in the cell.
- **Formula autocomplete**: typing `=SU` lists functions and names, and Tab inserts one; the argument hint shows the signature with the current argument in bold.
- **AutoComplete of text** (Excel's, on by default): text typed at the end of a cell that is the start of exactly one text entry in the column (the cells above and below up to the first empty one) is finished, the added part selected: typing on replaces it, Enter keeps it, Backspace drops it. Not for formulas or numbers.
- Menus that would be taller than a laptop screen are grouped into submenus (Conditional Formatting, Change Chart Type), as Excel groups them.
- **Colored references**: each reference in a formula gets a color in order (about 8 colors cycling), and a frame of the same color is drawn on the sheet (dragging the frame corners to adjust the reference: P2).
- **F4** cycles the reference at the caret through `$A$1 → A$1 → $A1 → A1`; in Ready mode F4 / Ctrl+Y repeats the last action.
- User edits happen locally on the UI side, unaffected by snapshot refreshes; the command is only sent on confirmation.

### 12.2 Selection model

- Multiple ranges + active cell + anchor; Shift extends, Ctrl adds a new range, Ctrl+A (current region first, then the whole sheet), Shift+Space / Ctrl+Space (whole row / column).
- Selection normalization: keep expanding the rectangle until it fully contains every intersecting merge area.
- **Ctrl+arrow**: if the current cell and the next cell are non-empty → jump to the last cell of the contiguous block; otherwise jump to the next non-empty cell or the sheet boundary. Each tile's non-empty bitmap (`ValueTile::occ`) and missing tiles skip empty space, so it's O(tiles) over 1 million rows.
- Selection statistics in the status bar (Average, Count, Sum; Minimum, Maximum and Numerical Count can be added from the context menu): the UI computes them from the snapshot over the cells shown (`engine::ComputeStats`, kept in `StatsCache` in `apps/ycgrid/main.cpp`) when the selection or the snapshot changes; a selection of 200,000 filled cells or more is gathered again at most once a second (or four times its own cost), so live data never makes the frame scan it.

### 12.3 Shortcuts (required for P0 / P1)

| Key | Action |
|---|---|
| Arrows / Ctrl+arrows / Shift+(Ctrl+)arrows | move / jump to the data edge / extend the selection |
| Home / Ctrl+Home / Ctrl+End | start of row / A1 / last cell of the used range |
| PageUp / PageDown; Alt+PageUp / PageDown | one screen up / down; one screen left / right |
| Ctrl+PageUp / PageDown; Shift+F11 | switch sheets; insert a sheet |
| F2, Esc, Enter, Tab, Ctrl+Enter, Alt+Enter | editing (§12.1) |
| Ctrl+C / X / V; Ctrl+Alt+V | copy / cut / paste; Paste Special |
| Ctrl+Z / Ctrl+Y | undo / redo (repeat) |
| Ctrl+B / I / U / 5 | bold / italic / underline / strikethrough |
| Ctrl+1 | Format Cells |
| Ctrl+Shift+~ ! @ # $ % ^ | General / Number / Time / Date / Currency / Percentage / Scientific formats |
| Ctrl+Shift+& / Ctrl+Shift+_ | add an outline border / remove borders |
| Ctrl+D / Ctrl+R | fill down / fill right |
| Ctrl+; / Ctrl+Shift+; | enter today's date / the current time |
| Ctrl+' / Ctrl+Shift+" | copy the formula / value of the cell above |
| Ctrl+\` (the grave accent key below Esc) | show formulas |
| Ctrl+F / Ctrl+H; Ctrl+G or F5 | Find / Replace; Go To |
| Ctrl+K | insert a hyperlink |
| Ctrl+Shift+L | toggle filters |
| Alt+↓ | pick from a drop-down list / open a validation list or filter menu |
| Alt+= | AutoSum |
| Ctrl+- / Ctrl+Shift+= | delete / insert cells |
| Ctrl+9 / Ctrl+Shift+9 / Ctrl+0 | hide rows / unhide rows / hide columns |
| Shift+F3; Ctrl+F3; F3 | Insert Function; Name Manager; Paste Name |
| The F9 family | §7.6 |
| Ctrl+S / O / N / W | save / open / new / close |
| Ctrl+wheel | zoom |
| Ctrl+Shift+U | expand / collapse the formula bar |
| Alt (KeyTips) | P3 |

### 12.4 Mouse behavior

- Click, drag to select (auto-scrolls when dragging out of the pane, faster with distance), double-click to edit (caret at the click position), Ctrl+click to add a range, Shift+click to extend.
- Drag the **fill handle** to auto fill (§12.7); double-click the fill handle → fill down to the length of the adjacent column's data.
- Drag the selection border to move cells (Ctrl = copy, Shift = insert-move) P2.
- Click a column / row header to select the whole column / row; drag header borders to resize (with a tooltip); double-click a border to autofit.
- Context menus (one each for cells, column headers, row headers and sheet tabs, with Excel's items).
- Notes: shown on hover; hyperlinks: hand cursor, opened with a single click.

### 12.5 IME (CJK input)

- In Ready mode, as soon as a CJK input method starts composing (`WM_IME_STARTCOMPOSITION`), switch to Enter mode; the composition string (`GCS_COMPSTR`) is first shown in the system composition window positioned at the cell, and the result string (`GCS_RESULTSTR`) is written into the editor.
- `ImmSetCompositionWindow` / `ImmSetCandidateWindow` position the composition and candidate windows; the editor doesn't use ImGui's built-in InputText, so we handle IME ourselves.
- P2: draw the composition string directly in the cell (Excel's behavior); P3: evaluate switching to TSF.
- Test list: Microsoft Bopomofo, New ChangJie, Quick, third-party IMEs (e.g. Boshiamy), Chinese / English switching (Shift).

### 12.6 Clipboard

- **Copy** puts `CF_UNICODETEXT` (TSV of what the cells show; cells containing line breaks, tabs or quotes are quoted as in Excel) and the private format `YCGrid.Cells` (`io/clip_bytes.h`: values with every digit, the formulas that read only their own sheet, formats, merges, notes, rules). The cells are written when another YCGrid window pastes (`SetClipboardData(fmt, NULL)` + `WM_RENDERFORMAT`), and so is the text of a copy of more than 250,000 cells, so copying a million cells is instant.
- **Paste** takes this window's own copy, else another YCGrid window's `YCGrid.Cells` (every workbook is a process, so a copy between two workbooks crosses the clipboard), else plain text, each field typed into its cell. Excel's `XML Spreadsheet` and HTML formats are not read or written: a paste from Excel brings what its cells show.
- After copying, the moving marquee is shown until Esc or editing starts.
- Paste Special: All, Formulas, Values, Formats, Comments and Notes, Validation, All except borders, Column widths, Formulas and number formats, Values and number formats; operations (Add, Subtract, Multiply, Divide); Skip blanks; Transpose; Paste Link.
- Cut then paste = move (reference adjustment in §6.6).

### 12.7 Auto fill

- Series detection: a single number (copied; Ctrl switches to incrementing), two or more numbers (linear trend), dates (days / weekdays / months / years), text ending in a number (`Item1 → Item2`), built-in lists (weekdays, months, quarters, Heavenly Stems and Earthly Branches, etc., following a real machine), custom lists (done: `editing.custom_lists` in `docs/settings.md`).
- Formulas adjust by their relative references; formats are filled too.
- The Auto Fill Options button (Copy Cells, Fill Series, Fill Formatting Only, Fill Without Formatting): done.

### 12.8 Undo / redo

([ADR 0001](adr/0001-snapshot-shared-ptr.md) and [ADR 0013](adr/0013-undo-covers-the-users-changes-only.md)) an undo entry keeps a copy-on-write copy of the workbook from before the step, and undo copies back only the cells, rows and columns the user's change touched (the whole version only for changes without cells to name). Python's writes, live tables and topics are not recorded and don't clear the list; Python's structural changes (rows, columns, sorting, sheets, bound tables) do. `Application.UndoGroup` was not built.

- 100 steps by default, 512 MB memory limit (configurable); the Undo button's drop-down shows the history list.

### 12.9 Design mode and controls (the Developer tab)

Goal: like Excel's design mode, drag **buttons and combo boxes** onto the sheet, **floating anywhere**, then move, resize and change properties; clicks and changes call Python functions. Other controls extend the same framework.

#### 12.9.1 Control framework

- One "overlay object" mechanism (§8.13) covers: selection, moving and resizing with 8 handles, Alt to snap to cell grid lines, nudging with arrow keys (step to be calibrated), Shift multi-select, Ctrl+drag to copy, Ctrl+C / Ctrl+V, Delete, Z order (Bring to Front / Send to Back), the Properties window, View Code, undo, saving.
- A new control type only needs three interfaces: **drawing** (appearance per theme, to be calibrated), **properties** (name, type, default, Excel mapping, documented in `object-model.md`), and **events** (names and parameters).

#### 12.9.2 Control types (ActiveX-compatible names and events)

| Control | ClassType | Main properties | Events | Priority |
|---|---|---|---|---|
| CommandButton | `Forms.CommandButton.1` | `Caption`, `Font`, `BackColor`, `ForeColor`, `WordWrap`, `Enabled`, `Visible` | `<name>_Click()` | P1 |
| ComboBox | `Forms.ComboBox.1` | `List`, `AddItem` / `RemoveItem` / `Clear`, `ListFillRange` (the list is read straight from the snapshot, without Python), `LinkedCell` (two-way), `ListIndex`, `Value`, `Text`, `Style` (`fmStyleDropDownCombo` editable / `fmStyleDropDownList` pick only), `ListRows`, `MatchEntry` | `<name>_Change()`, `_Click()`, `_DropButtonClick()` | P1 |
| CheckBox, OptionButton, ToggleButton, TextBox, Label, ListBox, SpinButton, ScrollBar, Image | `Forms.CheckBox.1` etc. | as in Excel | as in Excel | P2 |
| Form controls (assigned macros) | — | `OnAction` | — | P2 |

- The drop-down list is an ImGui popup drawn in Excel's style; the editable style supports IME and autocomplete (`MatchEntry`).
- Common properties: `Name` (a valid Python identifier; non-ASCII letters allowed; defaults `CommandButton1`, `ComboBox1`...), `Left` / `Top` / `Width` / `Height` (points), `Placement`, `Enabled`, `Visible`, `Locked`, `ZOrder`.

#### 12.9.3 Floating anywhere

- Placed freely on the sheet in points (pt), not aligned to cells; hold Alt to snap.
- Four `Placement` values:
  - `xlMoveAndSize` (default): moves and resizes with row height / column width changes and row / column inserts and deletes.
  - `xlMove`: only moves along.
  - `xlFreeFloating`: as in Excel — scrolls with the sheet, but doesn't move or resize with cells.
  - [YC] `ycFloatWindow`: fixed at a position relative to the window (or the frozen pane quadrant), **doesn't move when scrolling**, good for control panels.
- Controls can also go into custom panels (§10.3); panels can be docked, or pulled out into separate always-on-top windows with multi-viewport, anywhere on screen.

#### 12.9.4 Binding events (the only mechanism)

- Event functions are written in the module of the control's sheet (`sheets\<CodeName>.py`), named `<control name>_<event>`, e.g. `def ComboBox1_Change():`, the same as Excel's ActiveX controls.
- The functions can call any module, e.g. `def btnStart_Click(): Feed.start()`.
- When renaming, the Properties window reminds you to rename the event functions too.

#### 12.9.5 Design mode and editing

- The Developer tab:
  - Controls group: Insert (the drop-down lists both ActiveX controls and form controls), Design Mode (toggle), Properties, View Code.
  - Code group: Python (Alt+F11, §13.12), Macros (Alt+F8), Reload Python (§13.11), Python Environment (version, packages, upgrade, §13.15).
- **Insert**: after choosing a type the cursor becomes a cross; drag a rectangle on the sheet; hold Alt to snap to cell grid lines; a single click places the default size. Once placed, design mode turns on automatically with the new control selected.
- **In design mode**: clicking shows 8 handles; drag to move, drag handles to resize, Ctrl+drag to copy, arrow keys to nudge, Shift+click to multi-select, Delete to delete; context menu: Cut, Copy, Paste, Properties, View Code, Order, Placement.
- **Outside design mode**: controls work normally (buttons click, combo boxes select).
- **Properties window** (a dockable panel): edits the properties above, applied immediately; with a multi-selection only common properties are edited.
- **View Code** (or double-clicking a control in design mode):
  1. If `sheets\Sheet1.py` doesn't yet have the matching event function (`_Click` for buttons, `_Change` for combo boxes), append a function template at the end of the file (append only, existing code is never changed); create the sheet module first if it doesn't exist.
  2. Open it at that line with the configured editor command, `code -g <file>:<line>` by default.
- **The Macros dialog** (Alt+F8): lists the macros reported by the Python host (`module.name`); run, edit (opens VS Code at the definition), or assign a Ctrl+letter shortcut (equivalent to `Application.OnKey`).

#### 12.9.6 Anchoring and drawing

- Positions are saved as "a top-left anchor (cell + offset in pt) + size" (`ycFloatWindow` stores the position relative to the window instead).
- External coordinates (`Left`, `Top`, `Width`, `Height`) are in points as in Excel, converted to pixels by zoom and DPI.
- Only controls within the visible area are drawn (§8.0, §8.13); hit testing comes before cells.

#### 12.9.7 Event contract (UI → Python host)

- Button click: the UI sends the notification `control` (`{sheet, name, event:"Click", on_action?}`, `PythonBridge::ControlEvent`); combo box change: `event:"Change"`, while `LinkedCell` is written to the cell (firing `Worksheet_Change` and per-cell OnChange, order in §13.7a).
- Host not connected or handler not found: the status bar shows "Python not connected: CommandButton1_Click was not run" or "Sheet1.ComboBox1_Change not found"; nothing is queued or resent.
- Host busy: events go into a bounded queue (1,000 by default); on overflow the oldest is dropped and a warning logged. Repeated clicks are not merged; consecutive combo box changes are merged into the last one.
- Visual feedback while running [YC]: when handling takes more than 300 ms, the control shows a busy state until done; can be turned off.

#### 12.9.8 Persistence and compatibility

- Controls are stored in the CONTROLS chunk (§15.7): type, name, anchor, size, Placement, properties, **current value** (ComboBox `ListIndex` / `Text`), Z order, `CreatedBy`. Code is not stored in the file (§13.1).
- Copying a sheet copies its controls; cutting and pasting cells doesn't affect controls (as in Excel). Adding, deleting, moving and changing properties can all be undone.
- Object model: `Shapes`, `OLEObjects` (`OLEObjects.Add(ClassType="Forms.ComboBox.1", Left=..., Top=..., Width=..., Height=...)`, creating controls dynamically as in Excel), `OLEObject.Object` (gets the CommandButton / ComboBox object), and direct access on CodeName globals (`Sheet1.ComboBox1.Value`).
- Porting macros: ActiveX buttons and combo boxes are created with their original names and identical event function names; form buttons (OnAction macros) become buttons whose `_Click` calls the original macro; other controls follow the P2 schedule, temporarily replaced with cells plus data validation lists.

---

## 13. Python integration (separate process, Excel compatibility, project rules, automatic installation, one-click packaging)

> ycgrid.exe does not embed Python: all Python code runs in separate processes and talks to the UI both ways over the YCP protocol; the Python API is an Excel-compatible object model. The full object model is in `skill/ycgrid-python/references/object-model.md`, events and controls in `events-and-controls.md`, AI tool definitions in `mcp/tools.json`.

### 13.1 Process model

```mermaid
flowchart LR
  subgraph UIP["ycgrid.exe (C++)"]
    CORE["UI / engine / formulas / recalculation"]
    SRV["YCP server<br/>named pipes"]
    SHM[("Shared memory<br/>column frame ring (ADR 0007)")]
  end
  subgraph HOST["Python host process"]
    MOD["Your .py modules<br/>ThisWorkbook / Sheet1 / Module1"]
    LIB["yc client<br/>Excel-compatible object model"]
  end
  subgraph FEEDS["Data feed processes (optional, several allowed)"]
    FEED["Your feeds/*.py<br/>controller role"]
  end
  subgraph CLIENTS["Other clients"]
    MCP["yc.mcp<br/>(tools for VS Code AI)"]
    NB["Jupyter / scripts / the yc command line"]
  end
  MOD --> LIB
  LIB <-- named pipe --> SRV
  MCP <-- named pipe --> SRV
  NB <-- named pipe --> SRV
  LIB -- bound tables, plots --> SHM
  FEED <-- named pipe --> SRV
  FEED -- bound tables --> SHM
  SRV <--> CORE
  SHM --> SRV
```

| Process | YCP role | Count | Description |
|---|---|---|---|
| `ycgrid.exe` | server | 1 per workbook window | runs no Python. Fully usable without Python: formulas, formatting, saving and loading |
| Python host | `host` | at most 1 per instance | loads the program folder's `.py` files; handles macros, events, UDFs, streams, button Clicks |
| Data feed processes | `controller` | as configured, several allowed | long-running scripts registered under `[[python.feeds]]` in `ycgrid.toml` (live market data, scrapers, etc.), started and restarted automatically by ycgrid.exe (§13.13) |
| Controller clients | `controller` | unlimited | MCP server, Jupyter, scripts, CLI. Can read and write the workbook and call `Application.Run`, but can't register events or UDFs |
| Observer clients | `observer` | unlimited | read-only, e.g. monitoring dashboards, loggers |

**Startup and shutdown**: ycgrid.exe is the only entry point

The user just double-clicks ycgrid.exe (or runs `ycgrid.exe <file.ycg>`). Python is started by ycgrid.exe and connects to it; nothing else needs to be run.

1. Open the workbook given on the command line and show the UI immediately. The UI doesn't wait for Python.
2. Trust check (§13.15 (e)): a project that isn't trusted (Trusted Location, Trusted Document, macro setting) doesn't start: the Message Bar offers Enable Content and the flow continues from step 3 after it is clicked. Workbooks opened by scripts follow `Application.AutomationSecurity`.
3. Create the controller named pipe and write the instance descriptor (see "Instance discovery" below).
4. Start the Python host (managed mode, see below), then the data feed processes registered under `[[python.feeds]]` (§13.13). The interpreter is resolved as in §13.15.
   - All Python processes go into one Job Object (`JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`): they end when ycgrid.exe exits or crashes, leaving no orphan processes.
   - No console windows (`CREATE_NO_WINDOW`); stdout / stderr are piped into the Immediate console (§13.11).
5. Once connected (`hello` with the role `host`), the host loads modules in the project load order (`main.py` → `sheets\*.py` → `modules\*.py`, see "Project rules" below), registers UDFs (`udf.register`) and the events it handles (`events.sources`), and sends `host.ready` (macros, UDFs, events, modules, load errors).
6. The host calls `Workbook_Open`, where the user's code starts; UDF cells start calculating, and buttons and shortcuts become usable.
7. While running: `.py` files reload automatically when saved (§13.11). A data feed process that exits is restarted after 3 seconds (at most 5 times a minute) unless its `restart = "never"`; a host that crashes is not restarted by itself: the status bar and the Error Log say so, and saving a project file or Developer > Reload starts it again.
8. Closing: `Workbook_BeforeClose` (cancelable) → unsaved changes prompt → `Workbook_HostShutdown` (2-second limit) → data feed processes are told to exit (2-second limit, terminated after a timeout) → the host exits → ycgrid.exe exits.

The Python indicator on the right of the status bar shows the current state: disabled, starting, ready, reloading, load error, paused in debugger, not responding; clicking it opens the Immediate console.

**Two ways to start the host**

- **managed (the only mode built)**: after startup ycgrid.exe runs `<python> -E -s -X utf8 -c "<puts the yc package on sys.path; yc.host.main()>" --pipe-in <pipe> --pipe-out <pipe> --app-dir <folder>` in the project folder, with `PYTHON*`, `VIRTUAL_ENV` and `CONDA*` removed from its environment (`PythonBridge::StartHost`). `<python>` defaults to the folder's portable Python `runtime\python\python.exe`; the full resolution order is in §13.15. A host that crashes is not restarted automatically (step 7).
- **Debugging** attaches to the running host: Developer > Debug in VS Code (`yc.debug.start()`, `python/yc/debug.py`) makes the host listen for VS Code and writes `.vscode/launch.json` ("Attach to YCGrid"); while paused at a breakpoint the UI keeps working.

**Project rule: one workbook + its Python code = one folder**

A workbook and its Python code always live in the same folder; copy the whole folder to another computer, any path, and double-click `ycgrid.exe` or the `.ycg` to use it.

```
QuoteWall\                       ← open this folder in VS Code
├─ ycgrid.exe                     (optional: when another ycgrid.exe opens the .ycg here, app_dir is always the .ycg's folder)
├─ QuoteWall.ycg                 the main workbook (one per folder; a second one opens without Python, with a notice)
├─ main.py                       ★ entry point, required: ≙ Excel's ThisWorkbook (Workbook_* events, startup settings, registering OnChange, building panels)
├─ sheets\Sheet1.py              sheet modules (file name = CodeName): Worksheet_* events, control events <name>_Click / _Change
├─ sheets\Sheet2.py
├─ modules\Module1.py            standard modules: macros (public functions without parameters), @udf, @stream, classes
├─ feeds\quotes.py               data feed processes ([[python.feeds]] in ycgrid.toml, §13.13)
├─ lib\                          shared code: only imported, never loaded automatically
├─ examples\                     examples: not loaded
├─ tests\                        (optional) pytest; run when upgrading Python (§13.15)
├─ requirements.txt              declared dependencies (the only file people and AI edit)
├─ requirements.lock             exact installed versions (generated, used to rebuild on another computer)
├─ ycgrid.toml                    settings (all relative paths)
├─ customUI.xml                  (optional) RibbonX ribbon customization (§11.9)
├─ runtime\python\               dedicated portable CPython 3.12 (with installed packages, §13.15)
├─ runtime\uv.exe                package and Python version manager
├─ runtime\wheels\               (optional) wheels for offline installation
├─ __builtins__.pyi, pyrightconfig.json  CodeName globals and the yc package path, for Pylance
├─ .vscode\                      settings (interpreter points at runtime), extensions, mcp.json; launch.json once Developer > Debug in VS Code is used
├─ .mcp.json                     yc.mcp (Claude Code); .claude\settings.json enables it
├─ .claude\skills\ycgrid-python\  skill for Claude Code
├─ .agents\skills\ycgrid-python\  skill for Codex
├─ .github\skills\ycgrid-python\  skill for GitHub Copilot
├─ CLAUDE.md, AGENTS.md          the entry point for AI: this section's development rules, "start from main.py"
├─ install.cmd, uninstall.cmd    (when distributed) one-click install / removal of the file association (§13.16)
└─ pack.cmd                      one-click packaging of this project (§13.16)
```

**Load order (the core of the development rules)**

1. Load `main.py`.
2. Load `sheets\*.py` (in sheet order).
3. Load `modules\*.py` (sorted by file name).
4. Call `Workbook_Open` (defined in `main.py`).

Other rules:

- The first entry of `sys.path` is the project root; `lib\` and any subfolder can be imported; files starting with an underscore are not loaded automatically.
- Sheet modules are matched by **CodeName**, as in Excel: renaming a sheet doesn't change its CodeName. Default CodeNames are `Sheet1`, `Sheet2`, ..., changeable in the Properties window. After a sheet is added, its module is created the first time View Code is used, and `__builtins__.pyi` in the project root (Pylance reads it only there) is updated at the same time.
- Mapping when porting macros: ThisWorkbook → `main.py`, sheet modules → `sheets\`, standard and class modules → `modules\`.
- `yc init` (or Alt+F11 in a non-project folder) generates the template above (§13.12).

**Save rules**

- When a new workbook is saved for the first time, or saved as into a folder without `main.py`, ask "Create a Python project?" and create the template.
- When a project with Python is saved as into another folder, ask "Copy the Python code too?": copy the `.py` files, `requirements*`, `.vscode`, etc.; `runtime\` can optionally be copied, or the runtime next to `ycgrid.exe` reused.
- The `.ycg` itself contains no code (§15); when opened in a folder without the matching Python modules, the data shows as usual, UDF cells keep cached values marked stale, and control events report that no handler was found.

**Instance discovery**: on startup ycgrid.exe writes a descriptor file and deletes it on exit (leftovers are cleaned up by checking whether the pid is alive):

- `%LOCALAPPDATA%\ycgrid\instances\<pid>.json`

The contents are `{pid, pipe, app_dir, file, source}`, plus `open_failed` and `open_error` when the file it started for couldn't be read and `"opening": true` while it is being read (`PythonBridge::WriteInstanceFile`). There is no token: the pipe only accepts local clients (`PIPE_REJECT_REMOTE_CLIENTS`). The client's `yc.connect()` tries in order: explicit arguments (a pid or a program folder) → the `YCGRID_PID` environment variable (set for data feed processes) → the instance whose program folder is the current working directory → the only running instance; if none applies it raises an error listing the candidates.

Standalone scripts (data feed processes, Jupyter, tests) connect in the controller role: call `yc.connect()` first, after which the globals from `from yc.excel import *` (`Application`, `Worksheets`, ...) act on that connection. The host doesn't need to call it; CodeName globals (such as `Sheet1`) are injected only by the host. Standalone scripts have no macro thread; every thread's calls go out as they are made (§13.6).

### 13.2 Two-way calls at a glance

| Direction | Trigger | Mechanism | Synchrony | Timeouts and failures |
|---|---|---|---|---|
| Python → UI | object model operations such as `Range("A1").Value = 1` | YCP requests (§13.6) | the caller waits for the answer | `YcConnectionError` when the connection drops; a crashed host is started again by saving a project file or Developer > Reload |
| Python → UI | market data pushes `Application.Topics.Push` | a YCP notification `stream.push`; bound tables send column frames through shared memory (`bind.frame`, ADR 0007) | asynchronous | never blocks; a frame that repeats the waiting frame's keys replaces it |
| Python → UI | dialogs `MsgBox`, `InputBox` | YCP request; the UI shows a non-blocking dialog | the caller waits for the user's answer | no timeout; returns "Cancel" when the UI closes |
| UI → Python | events: `Worksheet_Change`, button `Click`... | YCP notification → the host's macro thread | asynchronous | not run when the host isn't connected; the status bar shows a notice |
| UI → Python | cancelable events: `BeforeDoubleClick`, `BeforeClose`... | YCP notification `event`; the host answers `event.answer` with `Cancel` | the UI never waits: it acts on the answer a few frames later (`AskThenAct`) | the action runs at once when no handler is registered; an answer later than 2 s counts as not canceled |
| UI → Python | UDF evaluation | `udf.call` notifications during recalculation, answered by `udf.result` | the engine waits up to its budget | on timeout keep the old value marked stale; late results are merged in the next interval (§13.8) |
| UI → Python | stream subscriptions | `stream.subscribe` notifications; values come back as `stream.push` | asynchronous | when the host isn't connected, keep any old value marked stale, or show `#CONNECT!` if there never was one |
| UI → Python | macros: Alt+F8, OnKey, OnTime | YCP notification `macro.run` | asynchronous | the status bar shows a notice when the host isn't connected |
| Controller → Python | `Application.Run` (e.g. from an MCP tool) | `macro.run`, forwarded to the host by ycgrid.exe | asynchronous (runs in the host's event loop) | `E_APP` ("The Python host isn't running") when there is no host |

**Independence guarantees**

1. Every UI wait on Python is bounded. The UI thread itself does no IPC; the YCP server runs on its own thread.
2. The Python host crashing, restarting or being paused in a debugger doesn't affect UI operation or the market data pushed by data feed processes (§13.13); UDF cells keep their last values marked stale.
3. Python can connect and disconnect at any time, any number of times. On reconnect the host registers again and `Workbook_Open` is called (§13.7).
4. A nonexistent object model member raises in Python (`AttributeError`, like Excel's "Object doesn't support this property or method"); it is never silently ignored. There is no protocol version negotiation: `hello` answers with `app_version`, and the host is the `yc` package next to the ycgrid.exe that started it.

### 13.3 The YCP protocol (YCGrid Control Protocol)

**Transport**

- Windows named pipes, local clients only (`PIPE_REJECT_REMOTE_CLIENTS`): the host gets a pair of one-way pipes of its own, `\\.\pipe\ycgrid.<pid>.<n>.c2p` (YCGrid to Python) and `.p2c`, passed on its command line; controllers connect to the duplex `\\.\pipe\ycgrid.<pid>.ctl`, named in the instance descriptor (§13.1). There is no token.
- No TCP: Python and ycgrid.exe are always on the same Windows computer. Remote Python is P3, which will only add a transport layer without changing the protocol (§13.13).
- The frame format is `u32 length (LE) + msgpack message`, with a 512 MB limit per message (`PythonBridge::ReadFrame`). YCGrid's msgpack extension types: 1 Decimal, 2 error value, 3 pending (`src/io/msgpack.h`, `python/yc/_msgpack.py`).
- Bound tables and plots send column frames through a shared-memory ring per connection, with YCP only carrying their position (`data.channel`, `bind.frame`; ADR 0007).

**Messages** (msgpack arrays)

| Kind | Contents |
|---|---|
| Request | `[0, id, "method", {params}]` |
| Response | `[1, id, error, result]`; `error` is nil or `[code, message]` |
| Notification | `[0, 0, "method", {params}]` from a client (a request with id 0, no response), `[2, "method", {params}]` from YCGrid |

- Requests can be pipelined, and responses are matched by id; writes within one connection are applied in the order sent. There are no batches.

**Handshake and roles**

```
→ hello   { role: "host"|"controller"|"query", pid, python?, executable? }
← { app_version, exe_dir, app_dir, pid, hidden }
```

- `hello` with the role `query` is only asked for its answer (`Application.Version`, `Application.Path`); `hidden` tells the client that nobody can answer a dialog there.
- Once connected, the host registers its UDFs (`udf.register`) and the events it handles (`events.sources`), then sends `host.ready` with its macros, UDFs, events, modules and load errors.
- Heartbeat: the safety layer sends the host `ping`, answered with `host.pong` from the host's event loop (`safety_ui.cpp`), and reports a host that stops answering.

**Method groups** (the full list and parameters are in the code, `apps/ycgrid/python_bridge*.cpp`):

| Group | Methods | Description |
|---|---|---|
| Session | `hello`, `sync`, `log` | `sync{wait:"ui"\|"engine"}` returns once the UI or the engine has handled what this connection sent |
| Object model | one method per object and action, grouped by prefix: `range.*` (`range.get`, `range.set`, `range.read`, `range.style`...), `sheet.*`, `wb.*`, `names.*`, `table.*`, `chart.*`, `shape.*`, `ctl.*`, `pivot.*`, `cf.*`, `dv.*`, `view.*`, `calc.*`... |  |
| Live data | `topic.bind`, `topic.unbind`, `topic.bound`, `topic.stats`, `topic.subscribe`, `topic.unsubscribe`, `stream.push`, `bind.*`, `data.channel`, `range.write_frame`, `replay.*` | bound tables and frames: ADR 0007; recordings: ADR 0008 |
| Host | `host.ready`, `host.opened`, `host.restart`, `host.pong`, `udf.register`, `udf.result`, `events.sources`, `event.answer`, `job.done`, `python.error` | host role only |
| UI → host | `udf.call`, `event`, `sheet.change`, `control`, `click`, `onkey`, `alert`, `plot.event`, `macro.run`, `stream.subscribe`, `eval`, `job`, `code_changed`, `env.install`, `ping` | sent by ycgrid.exe |
| UI | `ui.msgbox`, `ui.inputbox`, `ui.input`, `ui.command`, `ui.items`, `ui.state`, `ui.screenshot`, `ui.status` | `ui.input` simulates user actions; `ui.state` and `ui.items` let tests read what a person sees |
| Diagnostics | `perf.stats`, `debug.engine`, `debug.dump`, `console.read`, `python.status` | |

**Monikers (object references)**: objects are described by value, and the server holds no handles, so nothing leaks.

- Examples: `{k:"Range", s:<sheet_id>, a:"A1:B2"}`, `{k:"Font", of:{...Range...}}`, `{k:"Worksheet", s:<sheet_id>}`, `{k:"Shape", s:<sheet_id>, n:"CommandButton1"}`, `{k:"Application"}`.
- Sheets are identified by an internal `sheet_id`, unaffected by renames.
- Range monikers are addresses. P2 adds a structure version `sv`, and the server translates old addresses to new ones from the structural change log, emulating how a Range variable in Excel "moves along" after rows are inserted; v1 lists this as a known difference.

**Error codes** (as sent by `apps/ycgrid/python_bridge*.cpp`): `E_APP` (most failures, with the reason), `E_ARG`, `E_RANGE`, `E_BAD_REF` (address or object doesn't exist), `E_NOT_FOUND`, `E_FORMULA`, `E_PROTECTED`, `E_PASSWORD`, `E_HOST`, `E_UNSUPPORTED`, `E_TIMEOUT`, `E_PROTO`, `E_FAIL`; the client adds `E_CONNECTION` and `E_TIMEOUT` for a lost or silent connection. On the Python side they become subclasses of `YcError` (`python/yc/errors.py`) carrying an Excel-compatible `Number`, e.g. 9 for subscript out of range, 13 for type mismatch, 1004 for application-defined errors.

**Performance targets**

- Named pipe ping: p99 ≤ 200 µs.
- Pipelined small writes (`range.set`): ≥ 300,000/s.
- Block writes (numbers, `range.set` of an array, `range.write_frame`): ≥ 5 million cells/s.
- Block reads (numbers, `range.read`, same host): ≥ 10 million cells/s.

### 13.4 The same-host fast lane

There is no shared-memory Topic table and no `yc._fastlane` extension; `Topics.Push` goes over the pipe (`stream.push`). Live data in volume goes through bound tables and plots, whose column frames travel through a shared-memory ring written with `mmap`, no native extension needed ([ADR 0007](adr/0007-data-binding-over-shared-memory.md)).

### 13.5 The Excel-compatible object model

**Design rules**

1. Class, property, method and parameter names, collection syntax and constant values are the same as Excel: `Application`, `Workbooks`, `Worksheets("Market")`, `Range("A1").Value`, `Cells(2, 3)`, `Range("A1").End(xlUp)`, `Borders(xlEdgeBottom).LineStyle = xlContinuous`, `Font.Color = RGB(255, 0, 0)`.
2. **Collections and coordinates are 1-based**, with Excel's call syntax: `Worksheets(1)`, `Cells(1, 1)`, `rng.Areas(2)`.
3. Names and constant values follow the Excel type library, written by hand in `python/yc/constants.py`, so values such as `xlUp`, `xlCenter` and `xlCalculationManual` are exactly Excel's and old code with hard-coded numeric constants keeps working. Where a value is uncertain it is measured in Excel.
4. YCGrid-specific extension members also use PascalCase and are marked **[YC]** in the docs, e.g. `Range.ToNumpy()`, `Range.BindTopics()`, `Application.PublishInterval`, `Application.Topics`.
5. Python-specific constructs (the `@udf` and `@stream` decorators, types) follow Python conventions: lower-case names, snake_case parameters.
6. No snake_case aliases are provided, so people and AI don't mix two APIs.
7. Where Excel syntax can't be copied there are fixed mappings (full table in `references/excel-migration.md`):

| Excel | YCGrid Python | Reason |
|---|---|---|
| `Range("A1") = 5` (default property) | `Range("A1").Value = 5` | Python can't assign to the result of a function call |
| `Set r = Range("A1")` | `r = Range("A1")` | no Set |
| `With r.Font` ... `.Bold = True` ... `End With` | `with r.Font as f: f.Bold = True` | settings inside a `with` block are merged into one RPC |
| `Cancel = True` (ByRef parameter) | `Cancel.Value = True` | Python has no ByRef |
| `If r Is Nothing Then` | `if r is None:` | |
| `rng.Address(False, False)` | the same; `rng.Address` without parentheses also works | properties with parameters return a "callable string" |
| `arr = Range("A1:C3").Value`, then `arr(1, 2)` | the same (`VArray` supports the 1-based call syntax), or `arr[0][1]` | |
| `On Error Resume Next` | `try` … `except YcError` | |

**Values and types**

| Cell contents | `.Value` | `.Value2` |
|---|---|---|
| Number | `float` (integer values also return float, matching Excel's Double) | same |
| Number with a date format | `datetime.datetime` | serial `float` |
| Text | `str` | same |
| Boolean | `bool` | same |
| Blank | `None` (≙ Excel's Empty) | same |
| Error | `XlError`, e.g. `CVErr(xlErrNA)`; test with `IsError(v)` | same |
| Multi-cell range | `VArray`: 2D, `arr(i, j)` 1-based, `arr[i][j]` 0-based, `.ToNumpy()` available | same |

- Write rules:
  - A scalar fills the whole range.
  - 2D lists / tuples / `VArray` / numpy 2D arrays are written by shape; 1D sequences are written as one row (same as Excel).
  - `datetime` is written as a serial; if the cell was in the General format, a date format is applied automatically (same as Excel).
- Colors are Excel's BGR integers: `RGB(r, g, b) = r + g*256 + b*65536`. [YC] also accepts `"#RRGGBB"` strings; reads always return integers.
- MsoTriState properties such as `Shape.Visible` return `msoTrue` (-1) / `msoFalse` (0), consistent with Excel's comparison results.

**v1 scope** (full member table in `references/object-model.md`)

- **Globals**:
  - Objects: `Application`, `ThisWorkbook`, `ActiveWorkbook`, `ActiveSheet`, `ActiveCell`, `Selection`, `ActiveWindow`, `Workbooks`, `Worksheets`, `Sheets`, `Names`, `WorksheetFunction`.
  - Ranges: `Range`, `Cells`, `Rows`, `Columns`, `Intersect`, `Union`, `Evaluate`.
  - Functions: `MsgBox`, `InputBox`, `RGB`, `Debug.Print`, `DoEvents`, `CVErr`, `IsError`, `IsEmpty`, `IsNumeric`.
  - Macro porting helpers (`Left`, `Mid`, `InStr`, `Format`, `DateSerial`, `CLng`, `Mod`, ...) and every xl / vb / mso constant.
- **Classes**:
  - Workbooks and worksheets: Application, Workbooks / Workbook, Sheets / Worksheets / Worksheet, Window, Names / Name.
  - Ranges: Range, including Areas, Rows, Columns, Cells, End, Offset, Resize, CurrentRegion, SpecialCells, Find, Sort, AutoFilter, Copy, PasteSpecial, Insert, Delete, Merge, etc.
  - Formatting: Font, Interior, Borders / Border, Validation, FormatConditions / FormatCondition.
  - Other: Comment, Hyperlinks, Sort / SortFields, AutoFilter, WorksheetFunction.
  - Buttons: Shapes / Shape (listing and positioning), OLEObjects / OLEObject (`OLEObjects.Add` creates buttons), CommandButton.
- Worksheet functions can be called two ways, with Excel's error behavior:
  - `WorksheetFunction.<function>` is evaluated by the formula engine and raises an exception on error.
  - `Application.<function>` (e.g. `Application.VLookup`) returns the error value without raising.
- Dots in function names are written as underscores, as in Excel, e.g. `WorksheetFunction.Norm_S_Dist`.

### 13.5a "Anything the Excel UI can do, Python can do": the command coverage check

- Every operation in the UI must be a command in the CommandRegistry (§11.5): the ribbon, context menus, shortcuts, dialogs, and drag operations (resizing rows and columns, moving sheets, dragging controls, dragging out floating windows, docking).
- Every command must map to at least one Python entry point: an Excel object model member, `Application.CommandBars.ExecuteMso(id)`, or a [YC] member.
- `schema/commands.yaml` lists "command → Python entry point"; CI fails when "a command has no Python entry point" and generates `skill/ycgrid-python/references/ui-coverage.md` for AI to consult. `scripts/check_commands.py` reads the registrations from the C++ sources, resolves every entry against the `yc` package, runs in `tests.test_core`, and `--write` regenerates `ui-coverage.md`; `yc.ui.command(id)` / `yc.ui.commands()` run and list every command, `yc.ui.pane()` the built-in panes.
- Representative mappings:

| UI operation | Python (Excel-compatible, [YC] for extensions) |
|---|---|
| Add, delete, rename, move, copy and hide sheets; tab color | `Worksheets.Add`, `Worksheet.Delete`, `.Name`, `.Move`, `.Copy`, `.Visible`, `.Tab.Color` |
| Switch sheets | `Worksheet.Activate`, `Worksheet.Select` |
| Scrolling | `ActiveWindow.ScrollRow`, `ScrollColumn`, `SmallScroll`, `LargeScroll`, `ScrollIntoView`, `Application.Goto` |
| Selection | `Range.Select`, `Range.Activate`, `Selection`, `ActiveCell` |
| Borders | `Range.Borders(xlEdgeBottom).LineStyle` / `.Weight` / `.Color`, `Range.BorderAround` |
| Fill color | `Range.Interior.Color`, `.ThemeColor`, `.TintAndShade`, `.Pattern` |
| Font, font size | `Range.Font.Name`, `.Size`, `.Bold`, `.Italic`, `.Underline`, `.Strikethrough`, `.Color` |
| Alignment | `HorizontalAlignment`, `VerticalAlignment`, `WrapText`, `ShrinkToFit`, `IndentLevel`, `Orientation` |
| Merging | `Range.Merge(Across)`, `UnMerge`, `MergeCells`, `MergeArea` |
| Row heights and column widths, hiding, inserting and deleting | `RowHeight`, `ColumnWidth`, `AutoFit`, `Hidden`, `Insert`, `Delete`; [YC] `Worksheet.RowLimit` |
| Number formats | `Range.NumberFormat` (including [YC] `[epoch]` and nanoseconds) |
| Conditional formats, data validation, sorting, filtering, find | `FormatConditions`, `Validation`, `Sort`, `AutoFilter`, `Find` |
| Copy and paste, undo | `Range.Copy`, `PasteSpecial`, `Application.Undo` |
| Calculation | `Application.Calculate`, `Calculation` |
| View (gridlines, headings, formula bar, freeze panes, zoom) | `ActiveWindow.DisplayGridlines`, `DisplayHeadings`, `Application.DisplayFormulaBar`, `ActiveWindow.FreezePanes`, `Zoom` |
| Ribbon display | [YC] `Application.RibbonDisplay`; `CommandBars.ExecuteMso` |
| Charts | `ChartObjects`, `Shapes.AddChart2`, `Chart.*` (§9.9) |
| Controls | `OLEObjects.Add`, `Shapes`, `Sheet1.ComboBox1.*` (§12.9) |
| Floating windows, containers, layouts | [YC] `Worksheet.Float`, `Application.Containers`, `Application.Layout` (§10.5) |
| Dialogs | `Application.Dialogs(xlDialogFormatCells).Show` (P2), `MsgBox`, `InputBox` |

### 13.6 Execution semantics: keeping Excel-style code correct and fast across processes

**Sessions and snapshots**

The client has no tile cache (`data.tiles`) and no write buffer. Every object model call is a request that waits for its answer, writes are applied in the order sent, and a read after a write sees it (the engine publishes what the connection changed before answering a read that needs it). Loops stay fast by reading and writing whole arrays (`Range.Value`, `ToNumpy`) and bound tables.

**Error attribution**

- Every write waits for its answer, so a write YCGrid refuses (e.g. a formula syntax error, a protected sheet) raises on the line that made it.

**Other Application flags**

- `ScreenUpdating = False`: until the session ends or it's set back to True, this session's changes aren't shown on screen step by step; the UI keeps refreshing everything else.
- `EnableEvents = False`: changes made by this client don't fire events, as in Excel, to avoid `Worksheet_Change` recursion. It is **not** restored automatically when the session ends (same as Excel); the host checks before dispatching each event and reminds in the console if it has been off for too long. The flag is recorded with each write (using its value at the time of the call), so setting it back to True in `finally` doesn't make earlier writes fire events after the fact.
- `Calculation`, `StatusBar`, `DisplayAlerts` and `Cursor` follow Excel's semantics.
- Undo (ADR 0013): Python's writes are not undoable and don't clear the user's undo list; Python's structural changes (rows, columns, sorting, sheets, bound tables) do.

**Threads**

- The host has one **macro thread**: all events, macros, OnTime, OnKey and button Clicks run on it in order. This matches Excel's single-threaded model, so users don't have to deal with races.
- UDFs run on a separate UDF thread. Free-threaded builds can have several, but only for UDFs with `thread_safe=True`.
- Threads created by the user can also call the object model: the client is thread-safe (frames are written under a lock and answers matched to requests by id, `yc/_conn.py`).
- Event handlers must not block for long (I/O, sleep), or later events are delayed; use a background thread or `Application.OnTime` instead.
- asyncio: `Application.RunAsync(coro)` [YC] is planned (P2), not built; start your own asyncio loop on a thread and stop it in `Workbook_HostShutdown`.

### 13.7 Modules, macros and events

**Module kinds**

| File | Excel equivalent | Contents |
|---|---|---|
| `main.py` | the ThisWorkbook module | `Workbook_*` events, startup settings, registering per-cell OnChange, building panels |
| `sheets\<CodeName>.py`, e.g. `sheets\Sheet1.py` | sheet modules | `Worksheet_*` events, control events `<name>_Click` / `<name>_Change` |
| `modules\*.py` | standard modules, class modules | macros, `@udf`, `@stream`, classes, shared functions |

**Module header template**: generated by `yc init` and View Code

```python
# sheets\Sheet1.py -- sheet module (CodeName = Sheet1)
from yc.excel import *            # Application, Range, Cells, MsgBox, xl constants...
Me = SheetModule(__name__)          # ≙ Excel's Me (this sheet)
Range, Cells, Rows, Columns = Me.Range, Me.Cells, Me.Rows, Me.Columns  # as in Excel: an unqualified Range in a sheet module means this sheet

def Worksheet_Change(Target):
    if Intersect(Target, Range("B2:B100")) is not None:
        Application.EnableEvents = False
        try:
            Target.Offset(0, 1).Value = Now()
        finally:
            Application.EnableEvents = True

def CommandButton1_Click():
    MsgBox("Subscribing to market data")
```

- An unqualified `Range` or `Cells` in a standard module means the active sheet, as in Excel.
- **Macros** = top-level functions in standard modules whose names don't start with an underscore and that have no required parameters, the equivalent of Excel's Public Sub. Macros appear in the Macros dialog and the Assign Macro list as `module.function`; the module name can be omitted when no other module has a function with the same name.
- Public functions with parameters can be called via `Application.Run("Module1.Foo", 1, 2)`.
- **CodeName globals**: as in Excel, each sheet's CodeName (such as `Sheet1`) is a global object usable directly in every module.
  - Usage: `Sheet1.Range("A1")`, `Sheet1.CommandButton1.Caption`, and `Sheet1.SomePublicFunction()` (calls a function in that sheet module).
  - The host injects these names before running module code. `yc init` and the host maintain `__builtins__.pyi` in the workspace root so Pylance knows their types.
  - Don't `import Sheet1`: it would shadow the injected object.

**Event catalog**: signatures are the same as Excel's; the full table is in `references/events-and-controls.md`

- **Workbook** (`main.py`):
  - Opening, closing and saving: `Workbook_Open`, `Workbook_BeforeClose(Cancel)`, `Workbook_BeforeSave(SaveAsUI, Cancel)`, `Workbook_AfterSave(Success)`.
  - Sheet level: `Workbook_NewSheet(Sh)`, `Workbook_SheetActivate(Sh)`, `Workbook_SheetDeactivate(Sh)`, `Workbook_SheetChange(Sh, Target)`, `Workbook_SheetSelectionChange(Sh, Target)`, `Workbook_SheetCalculate(Sh)`, `Workbook_SheetBeforeDoubleClick(Sh, Target, Cancel)`, `Workbook_SheetBeforeRightClick(Sh, Target, Cancel)`, `Workbook_SheetFollowHyperlink(Sh, Target)`.
  - [YC]: `Workbook_SheetLiveChange(Sh, Target)`, `Workbook_HostShutdown()` (called before the host exits or reloads, to close market data connections etc.).
- **Worksheet** (sheet modules): `Worksheet_Activate`, `Worksheet_Deactivate`, `Worksheet_Change(Target)`, `Worksheet_SelectionChange(Target)`, `Worksheet_Calculate`, `Worksheet_BeforeDoubleClick(Target, Cancel)`, `Worksheet_BeforeRightClick(Target, Cancel)`, `Worksheet_FollowHyperlink(Target)`; [YC] `Worksheet_LiveChange(Target)`.
- **Buttons**: `<button name>_Click()`, written in the module of the button's sheet (§12.9).
- **Application**: `Application.OnTime(EarliestTime, Procedure, LatestTime, Schedule)`, `Application.OnKey(Key, Procedure)`. Key syntax as in Excel, e.g. `"^q"`, `"+{F2}"`, `"%a"`.

**Semantics**: what matches Excel, plus [YC] additions

- `Workbook_Open`: called once every time the host connects and finishes loading, including reloads and host restarts; it means "this Python code is now in service".
- `Worksheet_Change` fires from the same sources as in Excel, so set `EnableEvents = False` before writing to prevent recursion:
  - Fires on: user edits, pastes, fills, clears, undo, and **object model writes from any client**.
  - Doesn't fire on: formula recalculation results (that's `Worksheet_Calculate`), live market data (that's `Worksheet_LiveChange`).
- `Worksheet_LiveChange(Target)` [YC]:
  - Fires at most once per publish interval; `Target` is the cells changed by market data or recalculation during that interval (a multi-area Range).
  - `Target.Count` can be huge: use `Target.ToNumpy()`, or set `Me.LiveWatchRange = "B2:K1000"` to limit the range.
  - While the handler is still running, changes from later intervals are merged into one delivery and never pile up.
- The event queue is bounded (10,000 by default); on overflow, events of the same kind are merged (union of Targets) with a warning in the console.
- Events never nest: events fired by writes inside a handler run after the current handler finishes (Excel recurses immediately). `EnableEvents = False` should still be used to prevent endless event loops.
- When one action fires both sheet and workbook events, the order is Excel's: `Worksheet_Change` first, then `Workbook_SheetChange`.
- `Before*` events: the UI only waits when a handler exists (150 ms; 2 s for BeforeClose and BeforeSave); a timeout counts as not canceled and is logged.
- When a handler raises: the console shows the traceback (`file:line` is clickable and opens VS Code) and the status bar shows a brief notice; later events are unaffected.
- The `Target` and `Sh` parameters are ordinary Range / Worksheet objects, read at the epoch when the event happened.

### 13.7a Per-cell OnChange [YC]

Excel only has the sheet-wide `Worksheet_Change`; YCGrid also provides change events at the level of "a single cell or range".

**Registration**

```python
# main.py or any module
def OnPrice(Target):                     # Target: the cells that actually changed (a multi-area Range for several cells)
    Debug.Print(Target.Address, Target.Value)

Range("Quotes!B2").OnChange = "main.OnPrice"        # a string, like Excel's OnAction
Range("Quotes!B2:B100").OnChange = OnPrice         # or a callable directly
Range("Quotes!B2").OnChange = None                  # remove

# sheets\Sheet1.py: decorator form
@Me.OnChange("C2:C100", Sources=ycUser | ycPython | ycLive)
def OnPriceChange(Target): ...
```

- One cell can have several handlers; they run in registration order.
- `Sources` (trigger sources): `ycUser` (user edits, pastes, fills, clears, undo), `ycPython` (object model writes from any client), `ycCalc` (formula recalculation results), `ycLive` (live market data). **The default is `ycUser | ycPython`**, the same as `Worksheet_Change`; with `ycCalc` / `ycLive` added, deliveries are merged once per publish interval (like `Worksheet_LiveChange`), and `Target` is the union of the interval's changes.
- `Application.EnableEvents = False` blocks these too.
- Order: per-cell OnChange (in registration order) → `Worksheet_Change` → `Workbook_SheetChange`.

**Implementation**

- Registrations live on the host side (`yc.host.set_onchange`, created by code in `Workbook_Open`, not saved) and are rebuilt after the host reloads.
- YCGrid sends the host the changed areas of each sheet (the notification `sheet.change`, from the engine's change list, `PythonBridge::OnChanges`); the host matches them against the registrations and runs the handlers in order on the macro thread.
- User edits take the urgent path: from pressing Enter to the handler starting ≤ 5 ms (host idle, §2.7).

### 13.8 UDFs (calling Python functions from cells)

```python
from yc.excel import *

@udf                                    # =MYADD(A1, B1)
def MYADD(a: float, b: float) -> float:
    return a + b

@udf(vectorize=True, thread_safe=True)  # =BS_CALL(S, K, T, r, vol), called once per batch
def BS_CALL(S, K, T, r, vol):           # each parameter is a numpy array of length N
    ...

@udf
def RANGESUM(r: Range) -> float:         # Range parameter: a read-only snapshot with Excel-style access
    return sum(c.Value or 0 for c in r)

@udf(volatile=True)
def NOWMS() -> float: ...
```

- Mapping to Excel: a standard module's `Public Function` ≙ `@udf`. The function name is the formula name (case-insensitive) and must not clash with a built-in function (an error at registration); `=PY.function_name(...)` can also call it explicitly.
- Parameters typed `Range` receive a **read-only snapshot Range** supporting `Value`, `Value2`, `Cells`, `Count`, `Rows.Count`, `Columns.Count`, `Address`, `Row`, `Column`, iteration and `ToNumpy()`. The data arrives with the request, identical ranges in one batch are sent only once, and the function **makes no RPCs at all**.
- Inside a UDF, `Application.Caller` returns the calling cell (as in Excel). `Application.Volatile()` can be called at run time (as in Excel), with the same effect as `@udf(volatile=True)`.
- UDFs must not modify the workbook (Excel's restriction): calling any write method on the UDF thread raises `YcError`.
- Evaluation flow:
  1. The engine evaluates the UDF arguments and sends one `udf.call` per call (`{key, name, args}`, each argument as rows of values; UDFs never run in a parallel wave, ADR 0002); the host answers each with `udf.result`.
  2. Functions with `vectorize=True` are called only once per batch, which is key to performance; non-vectorized functions are called in a loop inside the host, still with a single round trip.
  3. The engine doesn't wait (there is no `udf_sync_budget_ms`): the cell is pending (`#GETTING_DATA`, §5.2) until its `udf.result` arrives, which writes it and recalculates what depends on it.
  4. Nested calls (e.g. `=1+MYADD(A1,B1)*2`): the VM records (function, arguments) and suspends the cell; when the batch results come back, it re-evaluates with a "(cell, call-site index) → result" cache. Several dependent calls take several rounds.
- Error handling: exceptions → `#PYTHON!` (hover shows a summary); NaN / Inf → `#NUM!` (configurable with `nan_as`).
- Heavy calculation (e.g. pricing a whole option chain) uses `@udf(vectorize=True)` with numpy, or formulas the engine computes in parallel.

### 13.9 Streaming (=STREAM, =QUOTE)

```python
@stream("QUOTE")                         # cell: =QUOTE("TXO202610W2C23000","bid")
class Quote:
    def subscribe(self, topic):          # topic.Id, topic.Args
        feed.subscribe(topic.Args[0], topic.Args[1], topic.Id)

    def unsubscribe(self, topic):
        feed.unsubscribe(topic.Id)

# When market data arrives (any thread):
Application.Topics.Push(topic_id, 123.5)
Application.Topics.Push(ids_np, values_np)          # batched (recommended)
Application.Topics.SetError(topic_id, "#CONNECT!")  # disconnected
```

- The subscription lifetime is managed by ycgrid.exe with reference counts; `subscribe` / `unsubscribe` are sent as notifications to the host's stream thread.
- Fixed layouts (e.g. a whole option chain quote board) bind cells directly with `Range.BindTopics(ids)`, avoiding the cost of 1 million formulas.
- `=STREAM("NAME", "TXO202610W2C23000", "bid")` reaches the `@stream` named `NAME` with the topics as `topic.Args` (a sheet from Excel writes `=STREAM("prog", topic...)` for `=RTD("prog", "", topic...)`; YCGrid doesn't talk to COM RTD servers).
- When the host disconnects: bound cells keep their last values marked stale; `#CONNECT!` is only for cells that never received a value.

### 13.10 Dialogs and the status bar

- `MsgBox(Prompt, Buttons, Title)` and `InputBox(Prompt, Title, Default)` are drawn by the UI, with Excel's return values (`vbYes`, `vbNo`, ...). `Application.InputBox(..., Type=8)` lets the user select a range with the mouse and returns a Range.
- A dialog only blocks the Python thread that called it; the rest of the UI keeps working. This differs from Excel, whose MsgBox freezes all of Excel.
- Automation scenarios (MCP tools, tests) can set `dialogs = "auto"`: answer automatically with the default button or default value, and log the prompt.
- `Application.StatusBar = "message"` shows a message, and `False` restores it; `Debug.Print` writes to the Immediate console.
- UserForms (custom forms): P3, to be defined declaratively in Python and drawn by the UI.

### 13.11 Reloading, debugging and error reporting

**Reloading**: after changing `.py` files in VS Code or any editor, the new code applies without closing YCGrid.

- Triggers:
  1. **Automatic**: ycgrid.exe checks the project's `.py` files (`main.py`, `sheets\`, `modules\`) once a second; a change swaps the changed functions and classes in the running host (hot reload; new or deleted files restart it), or restarts the host when `editor.restart_on_save` is set (`docs/settings.md`).
  2. **Manual**: Developer → Reload Python (a shortcut can be assigned in Options).
  3. **AI or scripts**: the MCP tool `yc_reload_python`. If an automatic reload is already scheduled or running, it waits for that one and returns its result instead of loading twice.
- Only affected processes reload: after loading, each Python process (host, data feed processes) reports which `.py` files in the program folder it uses. When a file changes, only the processes using it reload; adding, deleting or renaming modules in `main.py`, `sheets\` or `modules\` reloads the host. Missing package detection and installation (§13.15) runs before reloading.
- Host reload steps:
  1. Compile-check every module. On a syntax error **nothing reloads**: the old code keeps running and the console shows the error location (`file:line` is clickable and opens VS Code).
  2. If a macro or event is running, wait for it to finish (the status bar shows "Reloading after the macro finishes"); manual reloads can choose to force-abort.
  3. Call `Workbook_HostShutdown` (2-second limit) so the code can close connections and stop the background threads it created.
  4. Restart the host process (clean, no leftover state) when files were added or deleted or `editor.restart_on_save` is set; otherwise swap the changed functions and classes in the running host (hot reload, step 1 of the triggers). There is no attached debug mode.
  5. Load the modules, register again, call `Workbook_Open`. When a module raises while loading (e.g. ImportError), the console shows the traceback and that module's macros, events and buttons are marked unavailable; other modules work as usual.
- During a reload: the UI works as usual; UDF cells keep their last values marked stale and recalculate afterwards; buttons and shortcuts are paused, and clicking shows "Python reloading" in the status bar; market data from data feed processes keeps updating.
- Data feed processes: restarted only when files they use change (told to exit first, 2-second limit, terminated after a timeout). `yc_reload_python` with `restart_feeds=true` forces all data feed processes to restart.
- Changes to data files (`.csv`, `.json`, etc.) don't trigger reloads; changes to `ycgrid.toml` take effect the next time YCGrid starts (except settings that the Options dialog can change live).

**Debugging and error reporting**

- **The Immediate console panel**:
  - stdout / stderr and `Debug.Print` output from the host and data feed processes, each line labeled with its source.
  - Exception tracebacks, where `file:line` is clickable and opens VS Code.
  - Execution logs of events and macros.
  - REPL: runs in the host's namespace (ADR 0011).
- **VS Code debugging**: Developer > Debug in VS Code (`yc.debug.start()`) makes the running host listen for VS Code and writes `.vscode/launch.json` ("Attach to YCGrid"). Breakpoints, stepping and variable inspection all work; while stopped at a breakpoint the UI stays usable and UDFs take the timeout path.
- Alt+F11 or Developer → Python: see "One-key development with Alt+F11" in §13.12.

### 13.12 AI development tool chain (VS Code)

**One-key development with Alt+F11** (or Developer → Python)

1. When the current workbook's folder isn't a project yet (no `main.py`), ask once and generate the template (same as `yc init`):
   - `main.py`, `sheets\<CodeName>.py` for every sheet, `modules\Module1.py`, with the header templates of §13.7 (`python/yc/scaffold.py`, `init_project`).
   - `requirements.txt`, `ycgrid.toml` (`[python]` with `version` and `auto_install`), `.gitignore`.
   - `__builtins__.pyi` in the project root (CodeName globals) and `pyrightconfig.json` (the `yc` package path), for Pylance.
   - `.vscode\settings.json` (interpreter: YCGrid's portable Python), `extensions.json`, `mcp.json`; `.mcp.json` and `.claude\settings.json` (enables the project's MCP server). `launch.json` is written when Developer > Debug in VS Code is first used (§13.11).
   - The skill (`.claude\skills\ycgrid-python\`, `.agents\skills\ycgrid-python\`, `.github\skills\ycgrid-python\`), `CLAUDE.md` and `AGENTS.md` (spelling out §13.1's development rules: "start from `main.py`", folder layout, load order, new packages go into `requirements.txt`, verify changes with `yc_reload_python`).
   - `pack.cmd` (§13.16).
   - Examples are not copied into the project: they are projects of their own in YCGrid's `examples` folder (`examples/<name>`).
   - When the project folder has no `runtime\python\`, the runtime next to `ycgrid.exe` is used; you can also choose "Create a project-specific runtime" (copied from the runtime next to ycgrid.exe, works offline).
2. Find VS Code: settings.json's `editor.vscode` → `code.cmd` on PATH → `%LOCALAPPDATA%\Programs\Microsoft VS Code\Code.exe` → Program Files (64- and 32-bit) → Scoop → what the registry lists (App Paths, the installers' Uninstall entries, the `vscode:` link, "Open with"; read only) → the same for VS Code Insiders (`core::VsCodeCandidates`); run `code <app_dir> -g main.py`. If it isn't found, ask "VS Code not found": Browse... picks the program and keeps it in `editor.vscode`, Download VS Code opens the download page.
3. When it's already a project, open VS Code at `main.py` directly.

**Other details of the project template**

- MCP settings are always written for both Copilot and Claude Code (`scaffold.mcp_json`); `yc init` takes only `--sheet` and `--skill`:
  - GitHub Copilot uses `.vscode/mcp.json` (top-level key `servers`), Claude Code `.mcp.json` in the project root (top-level key `mcpServers`), with the same server: YCGrid's Python started with `-E -s -c "<puts the yc package on sys.path; yc.mcp.server.main()>"`. Paths inside the project folder are written relative to it, others absolutely:

    ```json
    {
      "mcpServers": {
        "ycgrid": {
          "command": "runtime\\python\\python.exe",
          "args": ["-E", "-s", "-c", "import sys;sys.path.insert(0,r'<yc folder>');from yc.mcp.server import main;sys.exit(main())"]
        }
      }
    }
    ```

  - Both files are written only when the project is made (an existing file is never overwritten), so an absolute path in them stays as it was after a move (§13.15 (d)). VS Code reads `.mcp.json` too; if two YCGrid servers show up as a result, disable one of them in VS Code.
- Skill: Claude Code uses `.claude/skills/ycgrid-python/`, Codex `.agents/skills/ycgrid-python/` (the only project folder it reads), GitHub Copilot `.github/skills/ycgrid-python/`, with the same contents. Copilot also reads `.claude/skills/` and `.agents/skills/`; if the copies show up as duplicates there, keep `.claude/skills/` and `.agents/skills/` only. Projects made before the Codex copy get it from the VS Code button (`devenv`). Codex and Copilot read `AGENTS.md`, Claude Code `CLAUDE.md`.
- Data feed processes are added by hand: a script such as `feeds\quotes.py` and its `[[python.feeds]]` entry in `ycgrid.toml` (§13.13).
- When AI writes a new `import` and saves: missing packages are detected → installed → reloaded automatically (§13.15), so the agent doesn't have to manage the environment.

**The MCP server `yc.mcp`**

- Purpose: lets the AI in VS Code operate and verify a running YCGrid. After writing Python, the AI uses these tools to reload the code, run macros, press buttons, read and write cells, check console errors and take screenshots, confirming results itself instead of the user testing by hand. Development only; distributed folders don't need it, and production trading machines don't register it.
- A Python package using the stdio transport, connecting to YCP in the `controller` role. `yc_api_lookup` and `yc_extract_macros` don't need YCGrid to be running.
- Tool definitions (name, description, input schema, annotations) are defined by `mcp/tools.json`; `mcp/gen_tools_doc.py` generates `skill/ycgrid-python/references/mcp-tools.md` from it.
- The tools by group (`mcp/tools.json` has the list):

| Group | Tools |
|---|---|
| Connection and overview | `yc_connect`, `yc_get_workbook_info` |
| Reading and inspection | `yc_read_range`, `yc_inspect_cells`, `yc_find` |
| Modification | `yc_write_range`, `yc_format_range`, `yc_edit_structure`, `yc_manage_sheets` |
| Controls and design mode | `yc_list_controls`, `yc_add_control`, `yc_modify_control`, `yc_trigger_control` (Click and Change) |
| Charts | `yc_list_charts`, `yc_add_chart`, `yc_modify_chart` |
| UI objects | `yc_manage_panels`, `yc_manage_layout` (floating windows, containers, named layouts), `yc_scroll_view`, `yc_execute_command` (ExecuteMso) |
| Python and execution | `yc_python_status`, `yc_reload_python`, `yc_run_macro`, `yc_exec_python`, `yc_evaluate_formula`, `yc_read_console` |
| Python environment | `yc_python_env` (version, package list, missing packages; upgrade and rollback not available yet), `yc_install_packages` |
| UI and testing | `yc_ui_input`, `yc_screenshot`, `yc_calculate`, `yc_topics` |
| Files and settings | `yc_workbook_file`, `yc_app_options`, `yc_workbook_store` (workbook KV) |
| Docs and porting (work offline) | `yc_api_lookup`, `yc_extract_macros` |

- Output principles:
  - A one-line conclusion first, then concise content; large results are truncated with instructions for fetching the next page.
  - Errors return actionable hints, e.g. "Not connected yet; call yc_connect first".
  - `structuredContent` (JSON) is provided too.
- Safety:
  - Writes by the tools are Python's writes: not undoable, and they don't clear the user's undo list (ADR 0013); `yc_ui_input` acts as a person does and its steps are undoable.
  - Tools that may run user code are marked `openWorldHint`: the directly executing `yc_run_macro`, `yc_trigger_control`, `yc_execute_command`, `yc_exec_python`, `yc_ui_input` and `yc_reload_python`, plus write, recalculation and file tools that may fire events or UDFs (as defined by the annotations in `mcp/tools.json`); the skill explicitly forbids AI from triggering them when connected to a live order environment.
  - `yc_exec_python` runs in its own controller session by default (`target="controller"`); `target="host"` runs inside the host. On a production machine, don't register the MCP server, and use the safety layer's read-only mode (`skill/ycgrid-python/references/safety.md`).

**CLI**: `python -m yc` has `open`, `run`, `examples`, `init`, `devenv`, `pack` and `python` (`info`, `upgrade`) (`python/yc/cli.py`). Scripts call the same functions in `yc.mcp.tools` or the object model directly.

**Skill**: `skill/ycgrid-python/` (SKILL.md and references; `references/mcp-tools.md` and `ui-coverage.md` are generated). The project template also includes `CLAUDE.md` / `AGENTS.md`, which open with §13.1's project rules.

- Covers: project layout and naming, golden rules, the development loop (edit → reload → test → check the console → screenshot), API quick reference, events and controls, per-cell OnChange, charts and panels, layouts and KV, performance rules, the macro porting process, and a pre-completion checklist.
- The schema-generated parts of the references (object-model, mcp-tools) are regenerated on every interface change.

**Macro porting process** (carried out by AI):

1. `yc_extract_macros` extracts modules and controls (including form buttons, ActiveX buttons and combo boxes). The sheets' layout, formulas and formats aren't included; the user copies them in Excel and pastes them into YCGrid (§15.3).
2. Map modules to `.py` files by kind: ThisWorkbook → `main.py`, sheet modules → `sheets\`, standard and class modules → `modules\`.
3. Translate section by section following `references/excel-migration.md`.
4. Rebuild buttons and combo boxes with `yc_add_control`; form buttons that used OnAction call the original macro from `_Click` instead.
5. `yc_reload_python`.
6. Test with `yc_trigger_control`, `yc_run_macro` and `yc_ui_input`.
7. Compare with the original Excel results.

### 13.13 Data feed processes (market data, scrapers)

- Python programs that continuously feed data into YCGrid (live market data, scrapers, database polling, etc.) are best written as separate **data feed processes**:
  - Register the script (e.g. `feeds\quotes.py`) under `[[python.feeds]]` in `ycgrid.toml`. ycgrid.exe starts it after the host with the same interpreter, sets the environment variables `YCGRID_PID` (so `yc.connect()` finds this YCGrid) and `YCGRID_FEED=<name>`, and restarts it 3 seconds after it exits (at most 5 times a minute) unless its entry says `restart = "never"` (`apps/ycgrid/python_feeds.cpp`); it isn't started while the Trust Center keeps the project's code disabled (§13.15 (e)).
  - The script connects in the controller role (`yc.connect()`). Live market data uses `Application.Topics.Register` for ids, `Range.BindTopics` to bind cells and `Application.Topics.Push` (`stream.push` over the pipe), or a bound table (`ws.bind`, ADR 0007); tabular data such as scraper results is written as a whole block with `Range.Value = 2D array` (§13.6).
  - Benefits: no competing for the GIL with the host's events and UDFs; data keeps updating while the host reloads, is paused in a debugger, or crashes.
  - Topic names are unique within a workbook (§4.4): the host can get the ids registered by a data feed process with `Application.Topics.Lookup`.
  - Small amounts of data (e.g. market data within a few thousand topics) can also be pushed by background threads started in the host's `Workbook_Open`; those threads must be stopped in `Workbook_HostShutdown`. Subscription-style streams such as `=QUOTE()` are handled by the host's `@stream` (§13.9); to use a data feed process's data, user code passes subscriptions between the two processes.
- P3 (not in this version, room left in the architecture): remote or cross-host Python (YCP over TCP + TLS), external C++ programs writing the shared-memory Topic table directly (`sdk/yc_feed.h`), SDKs for other languages. The protocol (length prefix + msgpack) stays language-neutral, so future extensions don't change it.

### 13.14 `ycgrid.toml`

The project's file holds only what travels with the project; settings of the machine (the publish interval, calculation, the editor, the Trust Center...) are in `settings.json` (`docs/settings.md`). The keys YCGrid reads:

```toml
[python]
version = "3.12"                 # written by the template; informational (python -m yc python upgrade tells you to change it)
interpreter = ""                 # empty = YCGRID_PYTHON, then <project>\runtime\python, then <ycgrid.exe folder>\runtime\python (§13.15)
auto_install = "ask"             # ask | always | never: when packages are missing (§13.15)
index_url = ""                   # empty = PyPI; can point to a company mirror
find_links = "runtime/wheels"    # wheel folder for offline installation

[[python.feeds]]                 # data feed processes (§13.13), several allowed
name = "quotes"
script = "feeds/quotes.py"       # relative to the project folder
restart = "always"               # always | never
enabled = true
```


### 13.15 Python runtime: self-contained, portable, upgradable, automatic package installation

The unit of distribution is **the whole project folder** (§13.1): ycgrid.exe, the Python runtime, the `.py` files, `ycgrid.toml` and the workbook live together. Copy or zip it for someone else; unzipped anywhere, a double-click is enough, with no Python installation and no administrator rights.

#### (a) Self-contained: doesn't affect the existing Python

- Uses the portable CPython **3.12** from python-build-standalone (the install_only build: self-contained, relocatable, VC++ runtime included), placed in `runtime\python\` and installed by uv (`scripts\package.cmd --with-python` for a release, `scripts\setup_runtime.cmd` for development; there is no `yc python install`).
- **No registry writes**: uv registers installed Pythons in the Windows registry by default (PEP 514), so `--no-registry` is always passed; PATH isn't changed, and the system Python and py launcher are never touched.
- Child processes are always started with `python.exe -E -s` (ignoring `PYTHON*` environment variables and the user site-packages), and inherited `PYTHONHOME`, `PYTHONPATH`, `VIRTUAL_ENV` and `CONDA_*` are cleared.
- Packages are only installed into `runtime\python`'s own site-packages; the `EXTERNALLY-MANAGED` marker shipped with python-build-standalone is removed at packaging time (this is YCGrid's dedicated runtime, not a system Python).
- **No venv**: Windows venvs record the absolute path of the base interpreter and break after moving.
- Interpreter resolution order (`PythonBridge::FindPython`): `ycgrid.toml [python].interpreter` → `YCGRID_PYTHON` (the Python that started a pip-installed YCGrid, [ADR 0009](adr/0009-wheel-and-the-installing-python.md)) → `<project folder>\runtime\python\python.exe` → `runtime\python\python.exe` next to ycgrid.exe or in a folder above it (`build\runtime` during development) → for an exe in `site-packages\yc\_bin`, the Python of that installation. **It never falls back to some other Python on the system**; if nothing is found the host doesn't start and YCGrid says that `runtime\python` wasn't found.
- VS Code also selects `runtime\python\python.exe` as its interpreter, so development and distribution use the same environment.

#### (b) Fixed at 3.12, upgradable later

- `ycgrid.toml [python].version = "3.12"`; `runtime\python\.yc-python.json` records the exact version (currently 3.12.15), source and ABI.
- The `yc` package is pure Python (no native extension), so upgrading Python needs no rebuild.
- Upgrading: `python -m yc python upgrade 3.13` downloads the new version with uv (`--no-registry`) into `runtime\_work` and says how to switch: set `[python].version`, rename the download to `runtime\python` and keep the old one to roll back (`python/yc/cli.py`).
- Free-threaded (3.14t) to be evaluated after moving to 3.14.

#### (c) Detecting and installing missing packages automatically

- **Detection** (in the background when the host starts and before every reload; data feed processes share the same mechanism):
  1. Compare `requirements.txt` with the installed packages (`importlib.metadata` + `packaging`).
  2. Scan the imports of every `.py` in the project with `ast`, excluding the standard library (`sys.stdlib_module_names`), project modules and installed modules.
  3. Map module names to PyPI package names: a built-in table (`cv2`→opencv-python, `PIL`→Pillow, `sklearn`→scikit-learn, `yaml`→PyYAML, `bs4`→beautifulsoup4, `win32api`→pywin32, `dateutil`→python-dateutil...), extensible in `ycgrid.toml`; everything else is assumed to have the same name.
  4. A `ModuleNotFoundError` that still occurs while loading is caught and treated as a missing package.
  5. So is one raised by code run in the Immediate window or for a dialog (`host.eval` with `shown=false`): the same prompt bar
     appears, and once the package is installed and the host has restarted, that code runs again. The bar offers every
     missing package the code needs at once (the imports of the files in the traceback and of the modules they import
     beside them, guarded `try: import` left out), so one Install is enough. Code run for a dialog reports its errors in
     the Error Log and the status bar, since the Immediate window may be closed.
  6. When the host starts (after an install, say), logged `No module named X` errors whose module is now importable
     become messages marked resolved (`errors.resolve`), so the status bar's red count no longer shows stale errors.
- **Installation**:
  - `[python].auto_install = "ask"` (default) / `"always"` / `"never"`.
  - A non-blocking prompt bar: "Missing packages: numpy, pandas — Install / Always install automatically / Skip".
  - The bar says "Installing Python packages: ..." while uv works; on success the host restarts with them (the bar
    goes); on failure it comes back red with the installer's reason and Try Again / Skip, and the Error Log keeps
    the reason (`env.install_failed`). Skip leaves the code that needs them unloaded, its import error in the Error Log.
  - Installed in the background by `runtime\uv.exe pip install --python runtime\python\python.exe`, with progress shown in the Immediate console; on success the packages are written into `requirements.txt`, `requirements.lock` is updated, and the host reloads automatically.
  - During installation the old code keeps running and the UI is unaffected; on failure the reason is shown and that module is marked unavailable while other modules work as usual.
- **Safety**: installing packages means running external code. `auto_install = "ask"` (the default) asks first; `index_url` can point to a company mirror; production trading machines can set `never`.
- **Offline**: `find_links = "runtime/wheels"`; `yc pack --with-wheels` packs the wheels along.
- **AI**: MCP `yc_install_packages`; after an agent writes a new import and saves, detection → installation → reload happen automatically.

#### (d) Automatic fixes after moving

- `.ycgrid\` (instance information, logs) is local run state, rebuilt at startup and not distributed with the folder.
- `.vscode/settings.json` points at the interpreter through `${workspaceFolder}` when it lies inside the project, and Developer → VS Code (Alt+F11) and `python -m yc devenv` rewrite it (`scaffold.ensure_dev_env`). `.mcp.json` and `.vscode/mcp.json` use paths relative to the project where they can, and are not rewritten after a move.
- Relocatability is not assumed: the packaged folder is tested on another clean Windows computer under a different path (including non-ASCII characters and spaces).

#### (e) Trust Center (security): Excel's macro security for a workbook's Python code

A folder from someone else runs the Python code in it, the same risk as opening an Excel file with macros, so YCGrid
treats a project's code (main.py, `sheets\`, `modules\`) exactly as Excel treats macros (`apps/ycgrid/trust.cpp`):

- **Opening a workbook a person opens** (double-click, File > Open, Recent, the `ycgrid` command): its code runs only
  when it is trusted: its folder is in a **Trusted Location**, it is a **Trusted Document**, it was enabled for this
  session, or the macro setting is "Enable Python code". Otherwise nothing runs (no Workbook_Open, no events, no
  OnAction buttons: Excel's "Cannot run the macro..." message; Python functions give `#NAME?` like Excel's disabled
  macros, `=PY` gives `#BLOCKED!`; no packages are installed; no data feeds start) and the yellow **Message Bar** shows
  under the ribbon: "SECURITY WARNING  Python code has been disabled.  [Enable Content]" with a close X.
- **Enable Content** makes it a Trusted Document (remembered by the project folder's path and identity: volume serial,
  file index and creation time, in `%LOCALAPPDATA%\ycgrid\trust.json`; moving the folder or replacing it with another
  one asks again) and runs the project's start (Workbook_Open) at once. **File > Info** shows the Security Warning with
  Enable Content > Enable All Content (the same) or Advanced Options (Security Options: enable for this session only).
- **File > Options > Trust Center > Trust Center Settings**: Trusted Locations (Add new location / Remove / Modify,
  "Subfolders of this location are also trusted", Allow Trusted Locations on my network, Disable all Trusted
  Locations; YCGrid's own `examples` next to ycgrid.exe and the projects folder are trusted by default, as
  Excel trusts its own folders), Trusted Documents (Allow documents on a network to be trusted, Disable Trusted
  Documents, Clear), Macro Settings (Disable Python code without notification / with notification (default) / Enable
  Python code), Message Bar (show it / never show information about blocked content). Saved in settings.json
  (`trust_center`, docs/settings.md).
- **Protected View**, as Excel's: a workbook a person opens that carries the Mark of the Web (its `Zone.Identifier`
  stream says `ZoneId=3` Internet or `4` Restricted), lies in a browser cache (`INetCache`, Temporary Internet Files:
  "potentially unsafe locations") or in Outlook's attachment folders opens read-only (no typing, no Python writes), its
  Python off, `[Protected View]` in the title, and the bar "PROTECTED VIEW  Be careful—files from the Internet can
  contain viruses. Unless you need to edit, it's safer to stay in Protected View.  [Enable Editing]". Enable Editing (the
  bar, File > Info's Protected View section, `ProtectedViewWindow.Edit`) makes it editable and remembers the file (path,
  size, time; Trusted Documents > Clear forgets it); then the Python trust decision applies as for any workbook.
  Trusted Locations skip it. Trust Center > Protected View has Excel's three check boxes. `Workbooks.Open` from a script
  never opens in Protected View (Excel); `Application.ProtectedViewWindows` lists the window.
- A project YCGrid creates (Alt+F11, the VS Code and Debug buttons, also run by a script) is trusted at once; `python -m yc init`
  run from a terminal makes it in the projects folder by default, which is a Trusted Location.
- **Automation**: workbooks opened by scripts (`Workbooks.Open`, `yc.launch(file)`, the MCP tools) follow
  `Application.AutomationSecurity`, as in Excel: `msoAutomationSecurityLow` (the default: the code runs, no bar),
  `msoAutomationSecurityByUI` (the Trust Center decides, as for a person) or `msoAutomationSecurityForceDisable`.
  `yc.launch(..., automation_security=...)` sets it for the new instance (`--automation-security N`). A hidden
  instance always follows it (nobody could click a bar) and starts from the default Trust Center settings with its
  Trusted Documents in memory, so tests never depend on or change the person's. Tests that need a person's behaviour
  launch with `automation_security=2`.
- `python.status` / `yc_python_status` report `code_disabled`; `ui.state()["trust"]` gives the code's state, the
  reason (`trusted_location`, `trusted_document`, `session` (enabled while it stays open), `created` (made by YCGrid in this session), `enable_all`, `automation`, `automation_force_disable`, `disabled`, `disabled_without_notification`) and whether the
  bar shows. Python: `Application.AutomationSecurity`, [YC] `Application.TrustCenter`.
- The `trust_prompt` key planned for `ycgrid.toml` isn't used: a company deploys trusted locations or the macro
  setting through settings.json, as Excel through policy.

### 13.16 One-click packaging, one-click installation, double-click to open `.ycg`

Everything uses `.cmd` only, no PowerShell; work that needs the Win32 API (registry, shortcuts) is done by ycgrid.exe, and the cmd scripts only copy files and call it. (`scripts\build.cmd`, `scripts\package.cmd`, `packaging\install.cmd`, `packaging\uninstall.cmd`, `src/app/shell_integration.*`).

**Hard rule 15, revised**: ycgrid.exe **does not write the registry** in normal use. Only when the user runs `install.cmd` (`ycgrid.exe --install`) or clicks "Set file association" in Options does it write to **HKCU** (the current user, no administrator needed); `uninstall.cmd` removes everything.

**One-click installation `install.cmd`**

- Default: copy the whole folder to `%LOCALAPPDATA%\Programs\YCGrid\` with robocopy, then run `ycgrid.exe --install`.
- `install.cmd /portable`: no copying; point the association straight at the ycgrid.exe in the current folder; `/silent`: no prompts at all (company-wide deployment).
- `ycgrid.exe --install` writes:
  - `HKCU\Software\Classes\.ycg` → ProgID `YCGrid.Workbook` (also registered under `OpenWithProgids`).
  - `HKCU\Software\Classes\YCGrid.Workbook`: `DefaultIcon` = `"...\ycgrid.exe",0`, `shell\open\command` = `"...\ycgrid.exe" "%1"`.
  - `HKCU\Software\Classes\Applications\ycgrid.exe\SupportedTypes`.
  - `HKCU\Software\YCGrid\AssociatedExe` (for detecting a moved exe).
  - Start menu and desktop shortcuts (IShellLink COM; `install.cmd /nodesktop` leaves the desktop one out); New → YCGrid Workbook (ShellNew, P2).
  - Finally `SHChangeNotify(SHCNE_ASSOCCHANGED)`, so Explorer refreshes the icons immediately.
- Limitation: if the user previously chose another program for `.ycg` in Windows (UserChoice is hash-protected and can't be changed programmatically), the installer tells them to choose it manually under Settings → Apps → Default apps.

**One-click removal `uninstall.cmd`**: `ycgrid.exe --uninstall` removes the keys above (the `.ycg` default value is deleted only when it points to `YCGrid.Workbook`) and the shortcut; after asking, deletes the installation folder (`/silent` deletes directly; when run from inside the installation folder, the batch file exits first and then deletes). The user's `.ycg` files and Python code are never deleted.

**Startup flow when double-clicking a `.ycg`**

1. **Startup handoff**: the associated ycgrid.exe first checks whether the `.ycg`'s folder has its own `ycgrid.exe`; if so and it isn't itself (compared by file ID), it hands the file over (with `--no-handoff`) and exits immediately. So **every project always opens with the YCGrid version it ships with**, and installing a new version never affects old projects' compatibility.
2. **Single instance**: when an instance is already running for the same folder (named mutex `Local\YCGrid.Instance.<folder hash>`), the file is handed to it with `WM_COPYDATA` and it's brought to the foreground (`AllowSetForegroundWindow`).
3. **Broken association**: when the exe the association points to has been moved or deleted, the next ycgrid.exe run detects it and asks whether to point it at the current exe instead.

**One-click packaging of YCGrid itself (developers)**

- `scripts\build.cmd [release|debug|clang] [/silent]`: find VS with vswhere → `vcvars64` → submodule check → `cmake --preset` (including the deps.lock version check) → build.
- `scripts\package.cmd [--with-python] [/silent]`: build → stage into `dist\YCGrid\` (ycgrid.exe, install.cmd, uninstall.cmd, README.txt, licenses\, `python\yc`, `skill\`, `mcp\`, `examples\` (the demo, `txo_market_maker`, the research and trading screens and their `lib`) with `open_demo.cmd`) → with `--with-python`, download the uv version given in deps.lock with the built-in `curl.exe`, install the portable CPython into `runtime\python` with `uv python install <version> --no-registry`, remove `EXTERNALLY-MANAGED`, verify it runs → zip into `dist\YCGrid-<VERSION>.zip` with the built-in `tar.exe -a`. Caches and temporary files all live in `dist\_work`, never touching the user's `%LOCALAPPDATA%\uv`.
- Single source for the version number: `VERSION` in the repo root (read by both CMake and package.cmd).

**One-click project packaging `pack.cmd`** (placed in every project folder by the template)

- Runs `yc.cli`'s `pack` with the project's `runtime\python\python.exe -E -s` (or the Python that made the project), packing into `dist\<project name>-<date>.zip`.
- Contents: every file of the project folder; `.ycgrid\`, `__pycache__`, `.git`, `dist\`, `.venv` and `.pyc` files are always left out, `runtime\wheels\` unless `--with-wheels` (offline installation), and `.claude\`, `.agents\`, `.github\` and `examples\` unless `--with-dev`.
- After packing, it's unzipped automatically into a temporary folder and smoke-tested with `ycgrid.exe --frames 30 --warp --no-handoff` (ycgrid.exe must start and exit cleanly; `--no-test` skips it).
- The recipient: unzip → (if file association is wanted) double-click `install.cmd` → double-click the `.ycg` or `ycgrid.exe`.

**cmd writing rules**

- First line `@echo off`, second line `chcp 65001 >nul`, and only then any `rem` containing non-ASCII text (otherwise such comments are parsed in the system code page and may be split into bogus commands).
- Files must be **UTF-8 (no BOM) + CRLF**; LF line endings confuse cmd's parser (`.gitattributes` already sets `*.cmd text eol=crlf`; files created outside the repo must be converted to CRLF too).
- `setlocal EnableExtensions EnableDelayedExpansion`; paths are always derived from `%~dp0` and quoted (supporting non-ASCII and space-containing paths).
- Always test error codes with `if not "!errorlevel!"=="0"`: a failing linker may return -1, and `if errorlevel 1` is false for negative numbers, which would be mistaken for success.
- Any robocopy exit code < 8 counts as success.
- Every failed step shows the reason and `pause`s; with `/silent` there is no pause, only the error code.
- Only tools built into Windows 10 1803 and later (`curl.exe`, `tar.exe`, `reg.exe`, `robocopy`, `choice`).
- GUI programs (ycgrid.exe) are called with `start "" /wait` to get their exit codes.

---

## 15. Files: a backward-compatible, upgradable `.ycg`

### 15.1 The native `.ycg` format: one file, freely movable, backward compatible, upgradable

As with traditional Excel, one workbook is one file that can be copied, mailed and put in any folder; double-click to open (§13.16).

**File contents**

- Sheets, values (including Decimal, §5.2a), formulas, styles, merges, row heights and column widths (sparse), RowLimit, freeze panes.
- Defined names, conditional formats, data validation, notes, hyperlinks.
- Charts, controls (definitions, positions, current values), custom panels, containers.
- Layout: main window, floating windows, containers, the dock tree, each worksheet window's view state (§10.5), ribbon state.
- Workbook KV and CustomDocumentProperties (§15.7).
- Cached values of every formula cell, including the last values of UDF and live-data-bound cells (`save_live_values`, on by default): opened on a computer without Python or market data, the numbers from the last save are still shown.
- **No Python code is stored**: code lives in the project folder (§13.1).
- No external files or absolute paths; fonts are recorded by name, and computers without the font use the fallback.

**Compatibility promise (hard rule 21)**

- **Every new YCGrid version must open every file saved by older versions**, losing no values, formulas, formats, objects, layouts or KV.
- Old versions opening new files: best effort — read what they understand, keep what they don't as is, or open read-only with an upgrade notice.
- A project folder can ship its own ycgrid.exe (§13.16 startup handoff), so old projects always open with the version they were verified with.

**Format**

- Header: magic `YCG1`, `format_major`, `format_minor`, `min_reader_version` (the minimum format version needed to read everything), a `required_features` bit set (readers must understand these), an `optional_features` bit set; the writer's app version is in the `META` chunk. The byte layout is in `docs/ycg-format.md`.
- Chunk directory: each chunk has a FourCC type, **its own schema version**, flags, size, crc32c and compression (zstd, configurable level).
  - `critical`: if not understood, the file can only be opened read-only, with a "newer YCGrid required" notice.
  - `preserve_if_unknown`: if not understood, it is kept as is and written back on save.
- Encoding inside chunks:
  - Metadata chunks (`WKBK`, `STYL`, `SHET`, `NAME`, `PANL`, `CONT`, `SAFE`...) use **msgpack maps with integer keys**: fields can only be added; **field numbers are never reused and never change meaning**; deleted fields keep their numbers marked deprecated; readers ignore unknown fields, and missing fields take the defaults defined in the schema.
  - The cells (`CELL`, one chunk per sheet) use a compact binary layout of varints; a change to it bumps the chunk's version.
- The schema of every chunk and key is `docs/ycg-format.md` (single source, hard rule 13), kept by hand with `src/io/ycg.cpp`.

**Upgrades (migration)**

- Every old version of every chunk has an "upgrade to the next version" function, forming a chain: v1→v2→v3...; on load, data is upgraded to the current in-memory model first, and saves always write the latest version.
- Upgrade functions are never deleted; a new chunk version must come with an upgrade function and compatibility corpus files.
- Before an old-format file is first saved in the new format, the user is asked and `name.v<old version>.bak` is kept automatically (can be turned off in Options).

**Saving and loading**

- **Saves come from a published snapshot** (background thread): the UI doesn't freeze, and the contents are one consistent point in time; layout and view state come from the UI thread (the `LAYT` chunk).
- **Atomic writes**: write to a temporary file in the same folder first, flush, then replace the original with `MoveFileExW(MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH)` (`src/io/ycg.cpp`); a crash or power loss midway leaves the original untouched. Optionally keep a `.bak`.
- **No lock on an open file**: other programs can read and rewrite it (a pipeline that regenerates a `.csv`, a script, a second window). A save over a file that was written since this window read or wrote it asks first (`NoteFileStamp`, `SaveWorkbookTo`); where nobody can answer it goes on and the Error Log has the notice. A person's second open of a workbook brings its window to the front (`ActivateWindowWithFile`).
- **Loading**: tile chunks are decoded in parallel; the dependency graph is rebuilt with a parallel Kahn pass. When a chunk's crc is wrong, repair mode kicks in: skip the damaged chunk, open the rest and notify the user.
- Ways to open and save: the UI (File → Open / Save / Save As, Ctrl+O / Ctrl+S, dropping onto the window), double-clicking a `.ycg`, the command line `ycgrid.exe <file>`, Python `Workbook.Save()` / `SaveAs()`, MCP `yc_workbook_file`.

### 15.2 CSV (P1)

- RFC 4180 + Excel conventions (UTF-8 BOM, fields containing line breaks and quotes).
- Import encodings: UTF-8 / UTF-16 / **CP950 (Big5)** (common in older Taiwanese systems); auto-detected + manual choice.
- Multi-threaded parsing of large files.

### 15.3 Exchanging data with Excel

- YCGrid opens `.xlsx` / `.xlsm` and saves a copy as `.xlsx` (values, formulas, formatting; ADR 0004); it doesn't read the binary `.xls`.
- Bringing data in from Excel: open the workbook, or select a range in Excel, copy, and paste into YCGrid: the text of the cells, typed into YCGrid's (§12.6).
- Moving data from YCGrid to Excel: copy and paste (the text of the cells), save a copy as `.xlsx`, or save as CSV (§15.2).
- Existing macro projects: extract the code with `yc_extract_macros` and let AI port it to Python (§13.12). This tool only reads macro code and control lists, not workbook data.

### 15.4 AutoRecover (done)

- Every N minutes (10 by default) an unsaved workbook is copied to `%LOCALAPPDATA%\ycgrid\AutoRecover\` (`save.autorecover_folder`); after an abnormal exit, the Document Recovery pane offers it on the next startup (`docs/settings.md`).

### 15.5 Chunk overview

The chunks the current version writes (every key: `docs/ycg-format.md`):

| Chunk | Contents | Flags |
|---|---|---|
| `META` | program name and version, save time | preserve_if_unknown |
| `WKBK` | sheet order, active sheet, id counters, workbook protection, formula dialect | critical |
| `STYL` | the styles in use (font, fill, borders, alignment, number format, protection) | critical |
| `SHET` | one per sheet: name, CodeName, limits, row heights and column widths (sparse, outline levels), merges, row / column styles, notes and threaded comments, sheet KV, controls, charts, view, conditional formats, data validation, AutoFilter, hyperlinks, spill ranges, protection, tables, shapes, sparklines, page setup, PivotTables, slicers, What-If data, rich text, chart sheet, outline settings, ignored errors | critical |
| `FMLA` | formulas as A1 text relative to their first cell, one record per shared definition | critical |
| `CELL` | one per sheet: values (Decimal included, §5.2a), formula and style indexes | critical |
| `NAME`, `KVST`, `PROP` | defined names, the workbook KV store, CustomDocumentProperties (§15.7) | critical |
| `PANL`, `CONT` | custom panels and containers (§10.3, §10.5) | preserve_if_unknown |
| `THEM`, `CSTY` | the document theme, custom cell styles | preserve_if_unknown |
| `EXTL` | links to other workbooks and their cached values | preserve_if_unknown |
| `BIND`, `SAFE` | [YC] bound tables (ADR 0007), safety: parameters, change log, operator settings, alert rules | preserve_if_unknown |
| `NBOK` | [YC] the former Notebook's cells (ADR 0011) | preserve_if_unknown |
| `LAYT` | layout: windows, dock tree, containers, each sheet's scroll and selection (§10.5) | preserve_if_unknown |
| unknown | chunks from a newer version, or removed ones (`QRYS`, `DMOD`, `COAU`, ADR 0012), kept as is | as written |

Cached values of formula cells are the `CELL` values themselves.

### 15.6 Summary of version compatibility rules

- New versions always open old files (upgrade chain + corpus CI).
- Files with a newer major version: opened read-only with an upgrade notice.
- Files with a newer minor version: can be opened; unknown non-critical chunks are kept as is, unknown critical chunks force read-only.

### 15.7 The built-in workbook key/value store

- **Excel-compatible**: `ThisWorkbook.CustomDocumentProperties.Add(Name="uiversion", LinkToContent=False, Type=msoPropertyTypeNumber, Value=3)`; readable, writable and deletable; types are string, number, date and boolean. At sheet level use `Worksheet.CustomProperties`.
- [YC] **`ThisWorkbook.Store`** (and `Worksheet.Store`):
  - Used like a dict: `Store["ui.version"] = 3`, `Store.get(k, default)`, `keys()`, `del Store[k]`, `with Store.Batch():` (several writes merged into one YCP round trip).
  - Values can be None, bool, int, float, str, bytes, datetime, `decimal.Decimal`, list, dict (nested), numpy arrays; serialized with msgpack (numpy arrays store dtype + shape + raw data).
  - Limits: 16 MB per value, 256 MB in total.
  - Writes mark the workbook as unsaved but don't go on the undo stack; YCGrid can read them as soon as the file loads, without waiting for Python.
  - MCP: `yc_workbook_store`.

### 15.8 UI versioning (example, included in the `main.py` template, SKILL and examples)

```python
# main.py
from yc.excel import *

UI_VERSION = 3          # bump this whenever the code building panels, controls, charts or containers changes

def Workbook_Open():
    if ThisWorkbook.Store.get("ui.version") != UI_VERSION:
        build_ui(keep_values=True)          # rebuild containers, panels, controls, charts
        ThisWorkbook.Store["ui.version"] = UI_VERSION
    # Same version: reuse the UI already restored from the file (drawn when the file opens, without waiting for Python), fastest startup

def build_ui(keep_values: bool):
    p = Application.Panels("Risk") if Application.Panels.Exists("Risk") else Application.Panels.Add("Risk")
    p.Rebuild(KeepValues=keep_values)       # controls with the same names keep their old values
    ...
```

- On save, cell values, control values, panel values and KV are all kept; when the UI is rebuilt, `KeepValues` carries old values over by name, so settings entered by users don't disappear when the UI version changes.
