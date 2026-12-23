# Changelog

What changes in the next release of YCGrid, and what changed in the last one. Every release's notes, with install
steps, are on the [Releases](https://github.com/ycgrid/ycgrid/releases) page. Versions follow [Semantic Versioning](https://semver.org/);
while the version starts with 0, a minor version (0.x) may change the Python API, and the release notes say how.
`.ycg` workbooks stay readable by every later version (see [Compatibility](README.md#compatibility)).

## Unreleased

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

## 0.17.0 (2026-12-21)

The Data View made for tens of millions of rows of ticks: the columns reach it through memory in their own types,
it shows times to the millisecond as they were recorded, and sorting and filtering never stop the window. Keys,
AutoSum and fills follow Excel 16 in more of the places random sequences of keys found them apart.

### Changed
- `yc.data.view` hands a pandas or polars DataFrame or a pyarrow Table to YCGrid through shared memory in the
  columns' own types, with nothing written to disk: fifty million rows open in about 1.6 s instead of 6 s, in half the
  memory. `.npy` files given as paths are mapped into memory where they lie (0.2 s). Arrow buffers and their nulls go
  across as they are; Feather and Arrow files are memory mapped when pyarrow is installed.
- Sorting and filtering a Data View run beside the window, which keeps scrolling with "Working..." beside the count; a
  column sorted once sorts again at once, a filter typed on narrows what is shown, a time range looks only at the
  blocks it covers, and a newer filter cancels the one under way.
- A Data View's filter on a date column takes times (`>2026-01-02 09:30`, `2026-01-02 09:00..2026-01-02 09:05:30.5`).

### Fixed
- The Data View showed times to the second only and shifted a naive `datetime64` by the time zone (08:45 showed as
  16:45 in Taipei); `Axes.plot_files` shifted its time axis the same way. Times show as recorded, to the fraction of a
  second the column needs (down to nanoseconds), sort exactly, and To Sheet keeps the milliseconds.
- The Data View showed pandas' nullable NA as 0, missing text as "None", a time zone's times as text and a 13-digit
  integer as 1.23456789e+12; missing values are blank, pass no filter and sort last, and integers show whole.
- `yc.data.view` left its column files in the temporary folder after the window closed (1.3 GB for 50 million
  rows); nothing is written now, and YCGrid removes what an earlier version left at its next start.
- Columns inserted at A take the look of a run of hidden or formatted columns to the sheet's edge, as in Excel; a
  column inserted inside an AutoFilter's list leaves the list at its end until its rows are written.
- Formula AutoCorrect fixes letters typed after a cell (`=B3*C3x`, `C3xy`) and a typed `+` or `-` entry that doesn't
  read; AutoSum over a block to the sheet's last row fills only under a number, and Ctrl+[ selects Excel's areas.
- Keys around merged cells, filters and tables: the place a merged cell was entered by is kept, Ctrl+A from a bordered
  cell selects its list, Unhide Rows over only hidden rows shows them, formats over filtered whole rows leave the
  merged cells their runs cut, Tab adds a table row as Excel, and filters shrink back when their rows are cleared.
- A sheet stays fast after a whole-column fill is cleared, Fill Right over the whole sheet keeps rows plain in a
  moment, and structure changes on one sheet stay fast beside large cycles on another.

Older versions: the [Releases](https://github.com/ycgrid/ycgrid/releases) page.
