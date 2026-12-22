# Excel parity backlog

Where YCGrid still works differently from Excel, and what was decided to stay different.

YCGrid is an Excel-like front end for traders and researchers, driven by Python. It follows Excel's habits and
interface where people work every day (keys, KeyTips, menus, ribbon, dialogs), not every Excel feature. **Before
listing differences from Excel, read "Kept on purpose" and "Not planned" below**: those were decided, so don't propose
them again. A new "won't do" decision goes into "Not planned" with its reason, so the list gets shorter over time.

## Open

Add a difference you find here, under its area (Home, Insert, Formulas, Data, Review, View, Page Layout, File,
charts, PivotTables), with the steps that show it. Whoever fixes it adds the test that proves it (most live in
`python/tests/test_excel_parity.py` and `python/tests/test_parity_*.py`) and deletes the line. Nothing is open
at the moment (measured against Excel 16 on 2026-11-08), except:

- Row Differences and Column Differences (Ctrl+\ and Ctrl+Shift+|, measured by keys 2026-11-29) join the differing
  blank cells into areas of their own in Excel 16 (`C1,D1:Z2,B2` for rows 1:2). The areas of Go To Special, Ctrl+[
  and the differences otherwise follow Excel's grouping and order since 2026-12-05 (`engine::CellsToRects`, 166
  patterns in tests/unit/excel_measured_areas.inc); the blank cells' case wasn't measured again.
- A bigger font on whole columns (or the whole sheet) grows every row of the sheet in Excel 16 (`Columns("B:C").Font.Size
  = 16` makes rows 10 and 5000 21.5 points too, measured 2026-12-08); YCGrid grows the rows of the used range, 2,000
  at most, and the rows past them keep the standard height. Their heights are right again after Clear or Clear
  Formats in both.
- `Worksheet.Hyperlinks(i)`: the same links as Excel, counted alike, but Excel 16 numbers them in the order they were
  added (a link added at A5 before one at D2 is `Hyperlinks(1)`, measured 2026-12-02) where YCGrid numbers them by
  their cells, row by row; a macro that reads them by number meets them in another order.
- Cut of part of a conditional format's range: Excel 16 decides cell by cell whether a cell stays in the rule (its
  formula read from it is still the rule's), so a rule `=A2>5` over A1:A10 with A1:A3 cut to E1 keeps E1:E2 and gives
  E3 a rule of its own (and A3 one when A4:A5 is cut, measured 2026-12-02); YCGrid decides for the cut part as a whole.
- Ctrl+' / Ctrl+Shift+" into a cell under an empty one, then Enter or an arrow: Excel 16 makes it an Undo step though
  nothing changes, and Ctrl+Z then selects that cell; YCGrid makes no step for an entry of nothing (measured by keys
  2026-12-03, marked known in tests/data/excel_keys_measured.json).
- Copy of a range holding part of a merged cell (B3 of B3:C3 merged, `Columns(2).Copy Columns(7)`): Excel 16 leaves G3
  empty where YCGrid copies B3's value (measured 2026-12-02, not understood yet). A whole column cut in a filtered list
  (`Columns(2).Cut`) is refused by Excel ("This can't be done on a multiple range selection") and moved by YCGrid.
- A cut onto its merged cell's old place (A1:E6 holding A2:D4 merged, cut to B4): Excel 16's `Range.Cut Destination`
  unmerges the cell there and YCGrid's does too (measured 2026-12-03); Ctrl+X, Ctrl+V and a drag of the cells keep it
  merged in YCGrid, unmeasured, since a probe never touches Windows' clipboard and posted drags follow the real mouse.
- A format over cells that reach both the last row and the last column from inside the sheet (E8:XFD1048576): Excel
  16's used range ends the line before them both ways (A1:D7 under A1:B2, measured 2026-12-04), where YCGrid's runs to
  XFD (or stays A1:D2 for a format that changes nothing): YCGrid formats the columns and gives the rows above a record
  of their own, and has no record that ends both ways. Cells that reach one edge, and whole rows to the last one,
  follow Excel.
- Borders over whole rows to the last row: Excel 16's used range and Ctrl+End stop at lines YCGrid's don't (a top edge
  over rows 8:1048576 under A1:B2 makes UsedRange A1:B7 where YCGrid's is A1:B8, BorderAround over 3:1048576 A1:A3
  on an empty sheet, and Ctrl+Shift+7 over 3:1048576 beside A1:D6 sends Ctrl+End to D1048576 where YCGrid goes to
  XFD1048576; measured 2026-12-20, key_diff seed 17001), not understood yet: fonts over the same rows follow Excel.
  Ctrl+Shift+7 over the whole sheet (Ctrl+A) leaves Excel 16's last cell where the data ends (End, Home goes to G7 on
  the merged sheet), where YCGrid's goes to XFD1048576 (key_diff seed 17801, marked known).
- F2, +, F2, Left in the cells a deleted table column leaves selected (Ctrl+Space, Ctrl+- in a table, then from D1 of
  D1:D6 beside it): Excel 16 ends the entry as the text + and moves left, where after Down, Up or the same cells
  selected otherwise it points as YCGrid does (measured by keys 2026-12-21, key_diff seed 17801, marked known).
- Ctrl+. on a merged cell (B3:C4 selected alone): Excel 16 moves the active cell to the merged cell's next corner (C3),
  and what reads the active cell after it (Ctrl+Shift+" copies from C2) follows; YCGrid keeps the active cell at the
  merged cell's first cell (measured by keys 2026-12-04, key_diff seed 7903, marked known in
  tests/data/excel_keys_measured.json). Ctrl+9 over a whole column hides every row and Excel then selects its last
  cell (A1048576), where YCGrid keeps the column selected.
- Left Border (the ribbon's) over a whole table, A1:D6: Excel 16 draws none, where over the same cells without a table
  it draws the left edge; YCGrid draws it in both (measured through ExecuteMso 2026-12-05 in an Excel of its own,
  data_diff seed 910, not understood yet: the other border commands follow over a table).
- End, then an arrow, toward hidden columns: Excel 16 can land in a hidden column (A5:B6 hidden with C, End Left from D5
  goes to A5; from E2 beside hidden C:D to C2), where Ctrl+Left skips them as YCGrid's both do (measured by keys
  2026-12-05, key_diff seed 7914; End Up over hidden rows matched). Not understood yet: marked known.
- Enter inside A1:C4 from the merged B3:C4 to C1, then Right: Excel 16 goes to D3, along the row the keys came into
  the merged cell by, though the active cell has left it; YCGrid goes to D1 (measured by keys 2026-12-05, key_diff
  seed 7910, marked known).
- Extend data range formats (File > Options > Advanced) under a column whose percent cells alternate with plain
  numbers and text (C3 and C5 in 0.00%, C4 a number, C6 text): Excel 16 gives 7 typed in C7 the percent format (0.07),
  though no three of the five rows above share it, and gives none to 7 typed in C6 under the same C3:C5 (measured by
  keys 2026-12-04, key_diff seed 7904, marked known); YCGrid follows the measured run of three rows.
- Borders.LineStyle over cells down to the last row from further than they reach (D5:E1048576): Excel 16 puts the
  top edge on D4 and E4 as their bottom, where its BorderAround there puts none; YCGrid puts none for both
  (measured 2026-12-05, macro_diff probe bu1).
- `=+1:1` (a plus before a row range): Excel 16 reads `+1` as a number and refuses the formula; YCGrid takes it as
  `+(1:1)` (measured 2026-12-03).
- Python on a protected sheet: `Range("2:3").Value = 5` (and `Formula`) with columns B:D unlocked writes 5 into
  B2:D3 and then raises in Excel 16, the locked cells left; YCGrid refuses the whole write and changes nothing, as its
  UI refuses typing over locked cells. `CurrentRegion` and `Range.Dependents` raise on such a sheet in Excel, and work
  in YCGrid. Measured 2026-11-28 through scripts/excel_diff.py: to decide whether to copy them. Also there (excel_diff
  `--ops more`, 2026-11-29): `DataSeries` and `SpecialCells` raise on any range in Excel 16 and `ClearNotes` over
  locked cells, where YCGrid does them; `Replace` changes nothing, the unlocked cells' text and formulas too, where
  YCGrid replaces in unlocked cells; `AdvancedFilter` in place and `ClearFormats` of unlocked cells work in Excel and
  are refused in YCGrid.
- Python over a merged cell a range cuts (B3:C4 merged, excel_diff `--ops more`, 2026-11-29): setting `WrapText`,
  `Orientation`, `Font.Italic`, `Font.Underline` or `Interior.ColorIndex` on `B:B` or `2:3` reads back Null in Excel 16
  and the value set in YCGrid; `DataSeries` over B2:C3 and `Sort` of 2:3 with a header raise in Excel and run in YCGrid,
  where `AutoFill` of B2:C3 to the right raises in YCGrid and works in Excel. To measure what each does to the merged
  cell before matching it.
- Data > tables: cells deleted inside a table across part of its width delete its whole rows (columns), as in Excel,
  and the cells end the same; but Excel's table then also takes in the row (column) of cells that moved up next to
  it (C9 deleted up in C7:D10 with `below` in C11 leaves the table C7:D10 holding `below`; YCGrid's is C7:D9).
  Measured 2026-11-15.
- Formulas: a name read through a sheet (`Data!Rate`, or `Data!A` a Replace made of `Data!A1`) whose sheet is deleted
  is the workbook's name in Excel 16 (`=SUM(Book1!A:A3)`, #NAME? while no such name exists; measured 2026-11-21);
  YCGrid makes it #REF! (`=SUM(#REF!:A3)`).
- Home > Fill and `Range.AutoFill` without a type, filled sideways from one column (each line a single cell): Excel 16
  copies a number from one cell (`B2` to `B2:D2`, `B2:B6` to `B2:D6`, `B1:B6` with a text in B1) but makes a series
  when the column is `h` over one number (`B1:B2` to `B1:D2` gives 21, 22) or a whole column (`B:B` to `B:D`, with or
  without text in B1); YCGrid copies in every case. Measured 2026-11-29 (excel_diff `--ops more`); the rule behind
  Excel's choice isn't found yet: to measure more before matching it.
- Typing an amount into a percent cell (`$7` into a `0%` cell): Excel 16 divides it too and gives it the currency
  format (0.07, shown `$0`; `-$5` is -0.05), measured by keys 2026-11-29; YCGrid stores 7 in the currency format, as
  typed into any other cell. Rare, and Excel's result looks like an accident of its automatic percent entry: to decide.
- A formula typed that closes a cycle shows its range's first error in Excel 16 when the error comes before its own
  cell in reading order (`=SUM(B:D)` in B3 with `#REF!` in C2 is #REF!: SUM stops there and never reads B3); YCGrid
  finds the cycle when it reads the range and shows 0 (key_diff seed 7600). Deep in how ranges are read; rare.
- `Selection.Insert(Shift:=xlToRight)` over several areas of which one is a merged cell beside the others
  (`$A$1:$C$3,$D$1:$E$5,$A$4:$B$4,...`) shifts the rows beside the merged cell by the other areas only in Excel 16; YCGrid
  adds the merged cell's width too (macro_diff seed 402, left out of the kept cases). Rare.
- Charts: a block whose first row and first column are both wholly blank (blank, blank, blank / blank, H, 1 / blank,
  a, 2) takes one row and one column of labels in Excel 16 (two series by rows, B2:C2 and B3:C3), where YCGrid's
  blank corner takes every blank under and beside it (data_diff seed 903, measured on a new sheet 2026-12-03).
- Charts: a bubble chart over a block other than X | Y | sizes columns with rows (one row, two columns, three rows,
  four columns of one row) groups its lines another way in Excel 16: it plots three rows by rows (X, Y, sizes),
  pairs four columns of one row as Y and sizes without X, and takes a text or date first cell as a Y value
  (data_diff seed 902 and a probe of 19 layouts, 2026-12-03, `--queries`); YCGrid takes the first column as X and
  every other column as a series with the next as its sizes. The usual X | Y | sizes table matches. The rule is
  measured from a few layouts only: to measure more before matching it.
- Charts: the automatic value axis over values near 1,000,000 that span less than about 10 (1000000.2 and 1000000.4;
  1000001.4 to 1000006.6) takes a wider step in Excel 16 (0.1 where YCGrid's is 0.05, 2 where it is 1), so the bounds
  differ by a step (data_diff seed 929, 5 cases in 3,000). Excel's rule there depends on the values' size against
  their span, measured at a handful of points only; ordinary prices and amounts match.
- `Range.AutoFill` from cells that cut a merged cell: Excel 16 raises in some layouts and fills the cells past the
  merged one in others (a fill right of D3:D4 inside B3:D4 to E3:E4 empties E3:E4; a fill left of D2:E2 through
  E2:F2 changes nothing without an error); YCGrid always refuses ("We can't do that to a merged cell."). Six layouts
  measured (data_diff seeds 901 and 902) show no single rule yet. So does `Range.FillRight` beside a merged cell its rows
  cut at the far side (data_diff seed 2101): B1:B3 filled from A1:A3 with A2:A4 merged takes the same values in both,
  and Excel 16 also merges B2:B3, the part of the merged cell inside the fill; YCGrid leaves B2:B3 apart.
- Ctrl+Shift+[ over A1:F3 of the table sheet with =SUM(F:F) in F1 and F2 (a circular whole column) and =A1&B1&C1 in
  B3: Excel 16 selects B2:C3,F:F,A1:C1 with B2 active, YCGrid A1,B1:C3,F:F with A1 active (key_diff seed 17901, marked
  known); the joins measured on 2026-12-20 give YCGrid's areas, and Excel's order of the levels with a whole column
  among them isn't understood yet.
- The format of a cell whose formula joins texts, on cells that are all 0%: Excel 16 makes `=A1%&B1` General as it is typed,
  and a cell with `=-A1&B1` General once `=SUM(A1)&B1` typed in A1 closes a circular reference; YCGrid keeps the cell's
  0%, as Excel does for sixteen other such formulas (measured 2026-12-22, key_diff seed 18301).
- AutoFilter on blank cells that held data before (A1:D6 written and cleared with ClearContents, or emptied by deleting
  its columns): Excel 16 filters them (`Range("A1:C3").AutoFilter 1, "a"` hides rows 2:3), deciding by the used range it
  remembers until `UsedRange` is read; YCGrid refuses as for cells that never held anything, as Excel does on a new
  sheet or beside data elsewhere (measured 2026-12-21, macro_diff seed 802, eleven layouts). The used range Excel
  remembers would have to be kept whole (YCGrid keeps its last cell only) and the key's path asked the same.
- Data > Subtotal by a column whose cells are all blank: Excel 16 adds the grand total only and puts its row at outline
  level 2, with the rows above it (data_diff seed 902); YCGrid puts it at level 1. One measured case.
- Home > Paste > Paste Special with an operation (Add, Subtract, Multiply, Divide) or Skip Blanks over any cell of an array formula
  entered with Ctrl+Shift+Enter: YCGrid refuses it with "You can't change part of an array." (it can't combine
  the array cell by cell). What Excel 16 does there is not measured yet: the probe needs Windows' clipboard
  (doc_fuzz --more seeds 80142 and 22650345, 2026-11-19).

## Kept on purpose (YCGrid extras)

These are not differences to fix; they stay:

- The format a typed formula takes (engine/result_format.h) follows Excel 16 in 890 of 904 formulas measured by keys
  2026-12-22. Left as they are: the decimals of a power added to a number in #,##0.00 (`=B1^2+A1` shows #,##0.0 there),
  of a percent added to TODAY() or PMT() (0.000% for 0.00%), and of $5 less NOW().
- AutoSum over cells picked apart after Ctrl+Shift+L turned a filter off (E1:E2,B3 with a total of its own in B3) leaves
  E1:E3,B3 selected in Excel 16 and B4 in YCGrid; the totals written are the same (key_diff seed 18401).
- A text longer than 32,767 characters is kept whole in a cell; Excel 16 cuts one a script writes there without a word
  (measured 2026-12-22). `&` cuts at 32,767 in both, and so does YCGrid's copy as .xlsx, which Excel would repair
  otherwise. Texts longer than 255 characters typed inside a formula and more than 64 functions in each other are
  taken too.
- An array in a calculation holds 20,000,000 cells at most (320 MB), past it the formula is #NUM!; Excel 16 calculates
  =SUM(SEQUENCE(1000000,30)) (measured 2026-12-22).
- AutoSum looks for the numbers to add in the row or column the selection is in, wherever they are. Excel 16 looks only
  in the cells its window shows: AutoSum over an empty Z4:Z10 or XFD4:XFD1048576 beside numbers in A1:C6 edits the
  active cell with an empty =SUM() while the window shows A:Y, and M4:M10 does the same once the window is scrolled
  past column C (measured 2026-12-20). What a formula adds up doesn't change with where the window was scrolled.
- Ctrl+Shift+L on a blank row above a list refuses ("This can't be applied to the selected range"), as Excel 16 does
  on a fresh sheet. Right after a row is inserted by keys, and until something reads UsedRange, Excel 16 filters such
  a row instead: the inserted row 2 over a list in B2:E6 filters B2:E4, row 1 above it B1:E1 (measured 2026-12-20, key
  cases 3979, 3987). A state an earlier command leaves until a read clears it is no rule a person relies on.
- A clear refused for part of an array entered with Ctrl+Shift+Enter changes nothing. Excel 16 refuses it too, and
  leaves a dynamic array whose anchor was in the range showing #SPILL! with its spilled values gone (Delete over row 1
  through D1 of {=A1:A4*2}, or `Rows(1).ClearContents`, beside =SEQUENCE(3) in F1; measured 2026-12-19, key_diff seed
  16701). A refused command that breaks a formula it never touched is not a rule a sheet relies on.
- `Range.Sort` over any part of a table with `Header:=xlNo` (its default) sorts the table's data body. Excel 16 sorts
  the table's whole range, its header row taken as one more record: C3:C5 of a table over A1:D6 sorted ascending put
  Item, Qty, Price, Total in row 6 and a record in the header (measured 2026-12-19 in a fresh Excel, macro_diff seed
  726). The column names a table's formulas, slicers and readers use would be scrambled by a call that names neither;
  `Header:=xlYes` sorts the body in both.
- AutoSum over a block that is part a table's data and part the cells beside it (B2:F3 of a table in A1:D6, E:F
  holding numbers) writes row totals in F, where Excel 16 writes =SUBTOTAL(109,...) over the data in E and F and
  grows the table over them (measured 2026-12-15, key_diff seed 11801). Excel's result overwrites numbers nobody
  asked to change, without a question; a trader's figures beside a table are not totals to be replaced.
- Shape.Duplicate names the copy as a new shape (Oval 2) where Excel 16 gives it the original's name, two shapes then
  sharing it (measured 2026-12-12, finder f31-5): Shapes("Oval 1") and every other lookup by name would find one of two.
- Delete Sheet is an Undo step, and Undo of Insert Sheet can be redone: Excel 16 can't undo a deleted sheet and
  empties its undo list (measured 2026-12-12, finder f30-10). YCGrid's Undo brings the sheet back with the formulas and
  names that pointed at it, and a sheet deleted by mistake is worse than an undo list that remembers more.
- A sheet protected with `UserInterfaceOnly:=True` lets a macro do everything it lets a macro write: ClearContents of
  locked cells, Merge, notes, hyperlinks, shapes, charts and a PivotTable refresh, where Excel 16 raises for each of
  these (and takes `Value = ""` and Clear; measured 2026-12-12, finder f26-4). The leniency never breaks a macro written
  for Excel, and a screen's code that protects its sheet against a person keeps working.
- A range argument (COUNTIF's, SUMIF's, the *IFS' ranges) given a function whose result is an array or a value
  (`COUNTIF(SORT(A1:A5),">2")`, SEQUENCE, FILTER, UNIQUE, VSTACK, IFERROR, SUM, ROUND...) is calculated over that
  result, where Excel 16 refuses the formula as it is typed and takes only the functions that may hand back a
  reference (INDEX, TAKE, DROP, IF, IFS, CHOOSE, SWITCH, XLOOKUP, OFFSET, INDIRECT, LET, a LAMBDA; 28 measured
  2026-12-10, feature walk f6-10). Refused in the parser, every workbook that already holds such a formula would
  open with it as #N/A (a parse failure on open), and the result YCGrid gives is the one the formula reads as.
- Fill Series by weekdays from a start under 1 (a time of day, or 0, before 1900-01-01): Excel 16 stops one step
  early, 0 then 10 by 7 weekdays to 20 where 1 gives 1, 10, 19 (measured 2026-12-09, data_diff seed 932). YCGrid steps
  every start alike; a weekday series from a time of day is no one's series. A date series that steps back past
  1900-01-01 in a block's later row (4 in A2 under 1/31/2026 in A1, by years, step -1) gets `#NUM!` in Excel's cells
  where YCGrid leaves them empty (measured 2026-12-09, data_diff seed 934). So do a weekday series with a Stop under 0,
  which writes nothing in Excel 16, and a month series from 1900-01-30, which lands on the 29th of February 1900 that only
  Excel's calendar has (serial 60; measured 2026-12-17 over 336 cases, data_diff seed 2001).

- AutoSum over cells that reach a table's last data row: Excel 16 writes a SUBTOTAL into each selected cell over the
  rows above it, over what the cells held (B5:B6 holding 40, 50 of A1:D6 become `=SUBTOTAL(109,B2:B4)` and
  `=SUBTOTAL(109,B3:B5)`, A6 alone `=SUBTOTAL(109,A2:A5)`; numbers higher up too, B2:C4 of 7s each a SUBTOTAL over the
  cells above, B2's over the header; texts above the last row (A3:A4) change nothing, A2:A6 opens the editor;
  measured through ExecuteMso and by keys 2026-12-09, key_diff seeds 7963 and 7965). YCGrid keeps the data and totals under it, as on a plain list:
  replacing the very cells a person selected to add up is not something to copy.
- AutoSum over a cell and a whole column under an empty first cell (F2,D:D with D2 active and D1 empty) writes the
  same totals in Excel 16 and YCGrid; Excel then leaves only D:D selected (measured by keys 2026-12-09, key_diff
  seed 7958, one layout). YCGrid keeps both areas selected.

- A border command over areas in different rows (B2,D4) takes away the facing line of the cell beside an area even when
  it is the same line (B1's thin bottom under a thin top on B2): Excel 16 does, over B2 alone or B2,D2 it keeps it, as
  YCGrid always does (measured through ExecuteMso 2026-12-09, data_diff seed 935). So does All Borders over A1:A2,C1:C2
  for B2's right line under C2's left (data_diff seed 937). The sheet looks the same either way; only after lines are
  inserted or deleted between them does the line stay on both sides in YCGrid. After Thick Outside Borders over B3:C4
  and Increase Indent there, Merge Across over A3:D3 takes C3's top line and C2's thick bottom away in Excel 16, and
  keeps them without the indent, as YCGrid always does (data_diff seed 938).

- Deleting rows or columns shrinks the used range at once: Excel 16 keeps its last cell where it was until the used
  range is read (`UsedRange`) or the file saved, so after `Columns(1).Delete()` under A1:E6 Ctrl+End, `xlCellTypeLastCell`
  and Go To Special's blanks still reach column E (`$E$1:$E$6` among the blanks), and after `Rows(1).Delete()` row 6
  (measured 2026-12-08, macro_diff seed 543; with `ActiveSheet.UsedRange` read first, YCGrid's answers). People know
  it as the Ctrl+End that goes past the data until a save; YCGrid follows the cells.

- Fill Down, or a copy onto itself, over whole columns that start after column A and reach XFD (`Range("F:XFD")`,
  `C:XFD`) raises in Excel 16 without a message, its resources run out (measured 2026-12-08, macro_diff seed 540);
  `A:XFD`, `F:Z`, `F1:XFD1000` and Fill Right fill. YCGrid fills them, a column at a time.

- Fill Left / Fill Up over two or more lines whose source formulas are alike (one R1C1 text): Excel 16 gives every
  filled cell the far edge cell's formula, so a reference pushed off the sheet there is `#REF!` in all of them
  (`=B2*2` in E2:E3 filled left over A2:E3 gives `=#REF!*2` in D2, where one line gives `=A2*2`; lines of different
  formulas fill cell by cell). YCGrid fills cell by cell always (measured 2026-12-02): each cell gets its own formula
  moved, as one line gives, rather than `#REF!` in cells whose references are on the sheet, which is Excel's shared
  formula showing through. One source cell fills cell by cell in Excel too, and a formula with another reference that
  is `#REF!` in every filled cell (`=B2*2+A2`) does as well (`D2` is `=A2*2+#REF!`); `=$B2*2` and references that stay
  on the sheet agree (macro_diff seed 411, 2026-12-03). A copy of one cell of such alike formulas does the same over
  whole rows: E2 of `=B2*2` in E2:E6 copied to 3:4 gives `=#REF!*2` in D3:F4 too, where E2 alone (no alike formulas
  below it) gives `=A3*2` (macro_diff seed 427, 2026-12-04).
- A plain formula reading a value of an array entered with Ctrl+Shift+Enter that reads the formula back: Excel 16
  settles them value by value when the value read doesn't read the formula (`=SUM(2:2)` in A4 through `{=A1:A4*2}` in
  D1:D4 is 13, no circular reference), and finds a cycle by the reads that happen (`=VLOOKUP(A1,A1:C9,2,FALSE)` in B2,
  its own cell in the range, is none either), where YCGrid reports a circular reference. Kept: it needs Excel's cycles found read by read (a lookup over its own
  cell is none) and each cycle settled apart; a first try broke other cycles (doc_fuzz 24012051213, 24012292253) and
  was taken back, and it only arises with legacy Ctrl+Shift+Enter arrays reading a formula that reads them back
  (measured 2026-12-02).
- Flash Fill of a ticker from Bloomberg-style names: `AAPL` from `AAPL US Equity` gives `2330` for `2330 TT Equity`
  (Excel 16 gives `2330 TT`, everything up to the first word in capitals), and a date's `05` finds no pattern where
  Excel gives the date's last digit (measured 2026-12-02). Excel's answers there are of no use to a trader.

- Values or formulas written (or pasted from a corner outside it) over a whole table keep the table, which takes the new
  headers and rows: Excel deletes the table there (measured 2026-12-02). Scripts refresh a table by writing its block
  again, and formulas that name it, its slicers and its charts stay.
- `Range.RemoveDuplicates` of one cell acts on the list around that cell: Excel's acts on the list around the active cell,
  whatever cell the range is (measured 2026-12-02).
- `Range.Text` gives a number's formatted text whatever its column's width: Excel's gives what the cell shows
  there (`1E+09`, `####` in a narrow column, measured 2026-11-27). What fits depends on the window's fonts, zoom and
  screen scale, and a script reads `Text` for the formatted value; the sheet itself shows Excel's text.

- Dates grouped in a PivotTable keep the names of Excel 2016 to 2021: the field itself shows the finest period and the
  others are `Quarters` and `Years`. The current Excel 16 makes a field a period (`Months (Date)`, `Years (Date)`) and
  leaves the field ungrouped beside them (measured 2026-12-02); the items and totals are the same.
- `Range.FillLeft` of formulas moves each by its own distance: `=B2*C2` in D2 filled over B2:D2 is `=A2*B2` in C2, where
  Excel 16 writes `=#REF!*B2` there (measured 2026-11-29, whatever is beside it).
- `Range.Sort` of a table without `Header` sorts its data rows; Excel 16 sorts the header row in with them.
- Object-model calls on a filtered list or around a merged cell that Excel 16 answers its own way (measured in a fresh
  Excel 2026-12-10, excel_diff's more calls; nothing a trader's screen relies on), where YCGrid keeps its rule:
  - `Find` skips the rows a filter hides; Excel finds them in the range's first row when that row is hidden and the
    search goes by rows without After (`Range("A2:E3").Find("B")` finds D2's =B2*C2 under row 2 filtered out; with
    After, by columns or from a shown first row it skips them).
  - `EntireRow.Insert` over several areas of a filtered list (`A1:B2,D4:E5`) raises in Excel and inserts in YCGrid;
    `EntireColumn.Delete` of every column (`Range("2:3").EntireColumn`) deletes the rows the filter shows in Excel and
    empties the sheet in YCGrid.
  - `DataSeries` over whole columns or rows through a merged cell, and `Sort` with a header of a range whose one data
    row cuts a merged cell, change nothing in Excel; YCGrid raises "all the merged cells need to be the same size".
  - Convert to Range of a table across every column with more than 100,000 row stripes (a table over the whole sheet)
    gives its inside data rows one stripe's look, not alternating ones: a row's style a stripe took 2 ms each, half an
    hour for the sheet (not measured in Excel, which takes as long or refuses; basics seq664604's table).
  - Ctrl+X, Ctrl+V onto part of a merged cell (A5:E5 cut onto J2 of a merged J2:K3) is refused with "We can't do that
    to a merged cell", as a copy's paste is in both; Excel 16's `Range.Cut Destination` moves the cells there (measured
    2026-12-10, as YCGrid's Python does). Excel's keys can't be measured without the user's clipboard (basics seq664420).
  - Ctrl+. on a sheet whose every column is hidden selects the table's range in Excel (A1:D6, from A1); YCGrid leaves
    A1 there or selects the table, by what the operations before it left (key_diff seed 7971; the case is out of the
    fixture, which would fail one way or the other).
  - A row inserted by keys (Shift+Space, Ctrl+Shift+=) on a sheet whose every row is hidden is hidden too in Excel and
    shown in YCGrid; with some rows hidden, and through `Rows(7).Insert` with every row hidden, both show it (key_diff
    seed 7970). Ctrl+D over a selection of about 17 billion cells (D5:XFD1048576 among others) answers with a message
    of Excel's resources there.
  - `Borders(xlEdgeBottom).LineStyle` read over rows 2:3 that cut a merged cell is 1 in Excel and Null in YCGrid, and
    read over a filtered list after the line was set it is Excel's own answer (B:B 1, A1:B2,D4:E5 xlNone) where
    YCGrid reads the cells (the lines set are the same, round the rows shown).
- Ties in a PivotTable's sort by values keep their label order; Excel 16's sort isn't stable.
- AutoSum over some of a table's data cells (B3:D3 or B3:B5 of A1:D6) puts the totals beside or under them. Excel 16
  writes `=SUBTOTAL(109,B2)` over the data selected, a calculated column too (measured by keys 2026-12-01): the numbers
  are gone.
- AutoSum over one empty column from a row past the first down to the last row (Ctrl+Shift+Down from F3, then
  Alt+=) writes the row totals as far as the data; Excel 16 writes one in each of the million rows (`=SUM(B1048576:E1048576)`,
  measured through ExecuteMso 2026-12-06, key_diff seed 7921), and by keys it calculates long enough that a person
  presses Escape. A million formulas over empty rows is a freeze nobody asked for. So is the whole empty column (F:F
  beside 7 in A1: Excel 16 writes `=SUM(A1:E1)` down to row 1048576, measured 2026-12-08, key_diff seed 7945).
- The fill handle from a line that a merged cell crosses on its far side (E10:F10 filled up with E10:E11 merged)
  reads the line cell by cell in both. Excel 16 also repeats the merged cell into the destination at every step,
  leaving merged areas that overlap (E6:E7 and E7:E8 after a fill of four rows; measured 2026-12-08, data_diff seed
  925): a state no other command can make or read back. YCGrid makes no merged cell there.
- End, then Left after Tabs keeps the column the Tabs started from for the next Enter in Excel 16 on a list (Tab, Tab,
  End, Left, 7, Enter from B2 of A1:D6 lands in B3) and not on an empty sheet (A3), where Ctrl+Left, Home and the
  arrows forget it in both (measured by keys 2026-12-08, key_diff seed 7954). YCGrid forgets it after any move but Tab.
- A CSV's fields are never formulas: `=1+1`, `+1+1`, `-1+1`, `--5` and `@SUM(A1)` open as text, where Excel 16
  calculates them (measured 2026-11-19 over 719 fields, Workbooks.Open): a CSV from outside must not run a
  formula (CSV injection). A number of more than 15 significant digits opens as an exact Decimal (PLAN 5.2a),
  where Excel keeps 15. The rest of that measurement matched, except what the region decides (dates read
  year/month/day in Taiwan, `2024-1` a month) and the two lines under Not planned.
- A circular reference closed by a script (without iterative calculation): what reads the cycle keeps the value it
  showed when the cycle closed, in both applications, but Excel calculates after every write of a script and YCGrid
  calculates a script's writes together (a read in between calculates first). So a reader that was waiting to be
  calculated when the cycle closed can show its older value in YCGrid (`rand_058`: with a read between
  the steps YCGrid shows Excel's values, measured 2026-11-15), and a formula written just before the write that
  closes the cycle, with no read between them, is calculated with it and shows 0 as one entered after the cycle
  does, where Excel keeps the value it had (`rand3_029`, `rand3_112`, measured 2026-11-23). Calculating between
  every write would slow every script and live feed for values Excel itself flags as a circular reference.

- A sheet laid out over more than 200,000 printed pages (a value at XFD1048576 and one near A1: tens of millions of
  pages) shows and prints its first 200,000 (`kMaxLayoutPages`), in one column in Page Layout view; Excel lays the
  rest out too. Making every page took gigabytes and 18 s at each edit in Page Layout view.

- A data table (What-If Analysis > Data Table, `Range.Table`) of more than 20,000,000 cells is refused ("The data
  table is too large"), as a fill and an array formula are: its results are calculated and kept a cell at a time.

- Format Painter started from more than 4,000,000 cells of the used range is refused ("The selection is too large
  to copy the formats of"), where Excel takes any selection. The painter holds a copy of the cells it took the
  formats of (about 160 bytes a cell), and the whole sheet with a value in its last cell took gigabytes before
  painting them took the rest of the memory.

- A copy (Ctrl+C, Ctrl+X) of more than 20,000,000 cells of the used range is refused ("The selection is too large to
  copy"), where Excel copies any selection. Copied cells are held one by one; whole rows and columns are cut to the
  used range first, so only a selection over data spread to both ends of the sheet (a value at XFD1048576 and one
  near A1) meets the limit, and holding billions of empty cells would take the memory of a trader's day.

- A chart inserted over a selection of more than 8,000,000 points (series times points: the whole sheet with a value
  in its last cell is 255 series of a million points) is an empty chart that Select Data fills, where Excel 16 makes
  the chart and didn't answer for minutes (measured). Three whole columns of a million rows still chart in full.

- A fill (Ctrl+D, Ctrl+R, Fill Down / Right) that would write more than 20,000,000 cells holding something (Fill Right
  then Fill Down over the whole sheet: 17 billion values) is refused with the reason, as a copy that large is; a fill of
  formats alone goes to the lines' own styles and has no limit.
- Cells inserted that don't span whole rows (columns), next to a line whose cells have formats of their own, when
  the formats they would take come to more than 20,000,000 cells (B2 to the last cell inserted down under Outside
  Borders on the whole sheet: 17 billion) are refused with the reason; whole rows and columns take them as a line
  style and have no limit.

- Advanced Filter over a list of more than 20,000,000 cells (the whole sheet with a value in its last cell) is refused
  ("The list range is too large"), as a copy that large is; the list is read whole.

- Python's read of more than 4,000,000 cells at once (`Range.Value`, `Formula`, `Text`, `NumberFormat`, `HasFormula` of
  the whole sheet) raises "The range is too large (more than 4 million cells); read it in parts", where Excel's object
  model builds the whole array (17 billion cells, more memory than the machine has). The used range, or a column at a
  time, reads in one call.

- A range typed down 1,048,576 rows (`=SUM(B1:C1048576)`) stays as typed; Excel writes it back as whole columns
  (`=SUM(B:C)`, measured). A YCGrid sheet may grow past Excel's 1,048,576 rows, where the two mean different cells.
  (A range across the whole width does become whole rows, as in Excel: `A1:XFD2` is `1:2`.)
- Table Design > Total Row off and on again: Excel 16 brings back a formula typed into the totals row (`=MAX(D3:D6)`,
  its `totalsRowFunction` "custom"), measured 2026-11-28; YCGrid brings back the functions chosen in the row's lists
  and the labels, and puts the column's default (`SUBTOTAL(109,...)`) where a typed formula was. Kept: a typed
  formula in a totals row is rare, switching the row off and on rarer, and Undo brings it back.
- Review > New Note (Shift+F2): Excel 16 starts the note's text with the author's name in bold and a line break
  (`UserName:` then the typing), and `Comment.Text` reads it back with that line (measured by keys 2026-11-28; a note made
  by `AddComment("abc")` has none, its `Author` still the user). YCGrid keeps the author apart (`CellNote::author`) and
  draws it in bold on top, so the box looks the same, but `Comment.Text` of a note typed in the UI has no author
  line and the line can't be edited away. Kept: the box looks the same, and a script
  that reads a note gets what was typed.
- Home > Share (screenshots of cells, sheets and windows) and Ctrl+Shift+S.
- Page Layout > Print group (Print, Export to PDF).
- View > Freeze Center Columns, the Python group, containers and layouts; the Trading and Developer > Code groups.
- Shape Format > Text (text alignment of a shape).
- The sheet tab menu's Insert adds a sheet at once (no Insert dialog: YCGrid has no sheet templates).
- Opening and saving go straight to the file dialog (Excel's "Don't show the Backstage when opening or saving").
- `Range.Formula` is `Formula2` (dynamic arrays): `B3.Formula = "=A1:A5"` spills, where Excel's legacy `Formula`
  writes `=@A1:A5`. Scripts written for YCGrid get one meaning; `Formula2` is there for Excel's own scripts.
- A dynamic array spilling past row 1,048,576 grows the sheet (rows grow on demand); Excel shows #SPILL!.
- `Range(a, b)` and `Union` give any range: Excel 16 raises when the result is one area of 2^31 cells or more that
  isn't whole rows (`Range(Selection, Selection.End(xlDown))` over F:XFD, `Range(Cells, Range("B2"))`, A1 resized to
  1,048,576 rows by 2,048 columns; 2,047 columns and `Rows("1:262145")` pass; measured 2026-12-05, macro_diff seed 455),
  where `Range("F:XFD").Select()` alone works. A count past a 32-bit integer is Excel's limit, not a rule a script
  relies on.
- Fill Left (and Up) of a formula whose references fall off the sheet in the farthest cell: Excel fills that cell
  first and the ones beside the source from it, so `=B2*C2` in D2 filled left over B2:D2 gives C2 `=#REF!*B2`
  (measured 2026-11-28); YCGrid moves each cell's formula from the source, `=A2*B2`, as a copy does.
- A defined name that reads as a cell past row 1,048,576 (`Z9999999`, `XFD1048577`) is refused: Excel takes it, as
  no cell has that row, where a YCGrid sheet's rows go on and `=Z9999999` is a cell (measured 2026-11-28).
- A whole row or column in a dynamic array formula is cut to the used area: `=2:2` in E1 spills row 2's filled cells,
  where Excel's 16,384 columns don't fit from column E and show #SPILL! (measured 2026-11-11). A whole column is a
  million cells; formulas that take one (`=SUM(B:B)`, `=B:B*2` beside the data) stay fast.
- Inserting rows that push data past row 1,048,576 (the last row holds data or a merged area reaches it, as
  `Range("B:C").Merge()` does, or the rows inserted outnumber the empty ones under the data: Ctrl+Shift+Down then Ctrl+Shift+= from row 2, `Columns(1).EntireRow.Insert`) grows the sheet past
  1,048,576 rows (rows grow on demand, PLAN 5.1); Excel refuses ("To prevent possible loss of data...", measured
  2026-12-06, key_diff seed 7919, macro_diff seeds 468, 470). Inserting columns that would push data past XFD is
  refused, as in Excel. So a reference to row 1,048,576 moved down by rows inserted while the sheet grows names row
  1,048,577, where Excel refuses the insertion; when nothing is pushed past the last row the sheet keeps its rows and
  the reference is `=#REF!` as Excel's (`=R[-1]C` in A1 reads A1048576 and is `=#REF!` after a row inserted at 1;
  measured 2026-12-05, macro_diff seeds 450 and 801).
- A sort leaves Excel 16's last cell (Ctrl+End, `SpecialCells(xlCellTypeLastCell)`, the cells Go To Special's blanks
  search) on the row under the sorted range, with or without formats there, while `UsedRange` keeps the data's last
  row (measured through `Range.Sort` 2026-12-09, macro_diff seed 560): nothing on that row, and YCGrid's last cell stays
  on the data.
- The last cell (Ctrl+End, `SpecialCells(xlCellTypeLastCell)`, the used range Go To Special searches) follows what the
  sheet holds at once: after rows or columns are deleted or the last row cleared, Excel 16 keeps the old corner until
  the used range is read (`UsedRange`) or the file saved, so Ctrl+End lands past the data and `xlCellTypeBlanks`
  finds the emptied cells (measured 2026-12-05 by keys and through the object model, macro_diff seed 451). Its record
  also grows by cells inserted with a shift right (D1 inserted under A1:E6 gives F6) and by a sort, one row under the
  sorted list (E7), though nothing is there (measured 2026-12-08, macro_diff seeds 515, 516), and by an UnMerge of
  cells that aren't merged (`Range("G8").UnMerge()` under A1:B2 gives G8 and blanks over A1:G8 while `UsedRange` stays
  A1:B2; over whole columns only their column, over lines to the sheet's edge the line before, as formats; deleting
  the rows or columns keeps it, inserting moves it; measured 2026-12-10, macro_diff seed 575). Ctrl+End on an empty
  cell is one of Excel's best-known surprises, and nobody's work depends on it.
- End, then an arrow across hidden rows or columns moves as Ctrl+the arrow does, over the lines shown. Excel 16 takes
  the hidden cells in there and lands where no rule we fitted says: past hidden D5 (B5:D5 filled) on F5 whatever
  follows, and from A5 across hidden B:C on C5, a hidden cell (measured by keys 2026-12-08, key_diff seed 7942, 40
  sequences); Ctrl+the arrow agreed in every one of them. End mode is the older form of Ctrl+arrow, and a cell
  nobody can see is no place to leave the active cell.
- A sort of whole columns over merged cells asks down to the last row holding something: Excel 16 counts cells
  cleared since (E1:E6 written, then E:E merged, keeps E2:E6 and refuses), YCGrid only what the cells hold now (E:E
  merged over E1 alone sorts nothing, as in Excel when E1 was written after the merge; measured 2026-12-07, macro
  case 2918). The same records of cleared cells as the last cell above. So does AutoFilter over a list cleared or
  deleted since: Excel 16 filters the selection's part of those records, blank as it is (A1:D6 cleared, then D:E's
  AutoFilter is D1:E6, B2:C3's is B2:C3), and refuses only where they don't reach (Z10 cleared: D:E refused), where
  YCGrid finds no list and refuses (measured 2026-12-19, macro_diff seed 721).
- Before* events (`Workbook_BeforeSave`, `Worksheet_BeforeDoubleClick`...) act a few milliseconds after the click: the
  window never waits for Python, so a handler that hangs can't freeze a trading screen. The outcome is Excel's: the
  action waits for the handler's answer, and Cancel stops it.
- Results where Excel gives up and YCGrid gives the number (measured 2026-11-10): `MOD` once the quotient passes
  about 1.1259E+12 (`MOD(1E+13,7)` is 3, `MOD(2^41-1,1)` and `MOD(1E+12,0.5)` are 0), SIN / COS / TAN / COT / SEC /
  CSC of 134,217,728 (2^27) and beyond, SINH / COSH from 709.79, ASINH / ACOSH from 1.4E+154 and MULTINOMIAL past
  170! (`MULTINOMIAL(100,71)`, `MULTINOMIAL(171)`), all #NUM! in Excel; and AGGREGATE's functions 1 to 13 over an
  array or a calculation instead of a reference (`AGGREGATE(9,6,A1:A7/(A1:A7>3))`, `AGGREGATE(9,6,{1,2,3})`,
  `AGGREGATE(9,6,5)`, `AGGREGATE(9,6,A1:A3,{1,2})`), #VALUE! in Excel. Near the double limit (measured 2026-12-10, feature walk f6-16):
  `NPV(0.1,1E+308,1E+308)` and a TRIMMEAN over 1E+308 and -1E+308, #NUM! in Excel, and `FIXED(1E+250)`,
  `DOLLAR(1E+300,0)`, `TEXT(1E+300,"#,##0")`, #VALUE! in Excel, where YCGrid writes the number's digits.
- A function passed by its name where a LAMBDA goes (`BYROW(A1:B3,SUM)`, `MAP(A1:A3,ISBLANK)`,
  `REDUCE(0,A1:A3,SUM)`), as Excel 365 takes it; the Excel measured here (16.0 build 20326) answers #NAME?.
- The newer error values written in a formula (`=#SPILL!`, `=#CALC!`, `=#CONNECT!`, `=#BLOCKED!`, `=#PYTHON!`),
  which Excel refuses to enter (of these it takes `=#GETTING_DATA` only).
- A change a protected sheet or a protected workbook structure refuses opens no message box (decided 2026-11-25):
  Excel's whole message goes to the Error Log as an error, and a red line beside the status bar's Error Log entry
  names the cells for six seconds (a click opens the log). A box over the sheet at every touch of a locked cell
  stopped the work of people at a screen built to be used, not edited. A cell in a range that asks for a password
  still opens Unlock Range, since that is a question to answer, and Python still gets its error.
- A new workbook takes the Office theme of Excel 2013 to 2021 (accent 1 #4472C4, Calibri), so a table's or a style's
  theme colors are those; Excel 16 builds since 2023 start from the Office 2023 theme (#156082, Aptos), and a table
  converted to a range there keeps #156082 where YCGrid keeps #4472C4 (measured 2026-12-15, macro_diff seeds 604,
  606). The Office 2023 theme is in Page Layout > Themes for a workbook that wants it.
- A fill left or up (`FillLeft`, `FillUp`, AutoFill) moves each cell's references by that cell's own offset. Excel 16
  does so from a formula written alone, but from one it keeps as a shared formula (a block written at once, or filled)
  a reference that leaves the sheet in one cell of the line is #REF! in every cell: `=B2*2` in E2 of E2:E6 filled left
  over C2:E2 gives D2 `=#REF!*2`, where alone it gives `=A2*2` (measured 2026-12-15, macro_diff seed 607). Excel's
  result depends on how the source was written, which nothing on the screen shows.
- `Range.RemoveDuplicates` on one cell takes the list around that cell. Excel 16 takes the list around the active cell
  instead, whatever cell the call names: `Range("A3").RemoveDuplicates` with G11 active removed G10:G14's duplicates
  and left A1:D6 alone, and on an empty cell it does the same, raising only when the active cell has no list either
  (measured 2026-12-15, macro_diff seed 611). Following it would let a script delete rows of a list it never named.
- `Range.Copy Destination:=` several areas of which a later one can't take the cells (a merged cell in the way): Excel
  16 writes the areas before it, then raises, and leaves them written (`Range("C9").Copy Range("A4,C6:D7")` over C:D
  merged empties A4, measured 2026-12-22, macro_diff seed 806); YCGrid raises and writes none of them.
- `Range.Copy` of several areas to a cell between them (`Range("A1,A9").Copy Range("A6")`): Excel 16 refuses, as the block
  from A1 to A9 overlaps the destination; YCGrid copies the cells, none of which it writes over (measured 2026-12-22,
  macro_diff seed 807).
- Ctrl+Backspace in the cell editor deletes the word before the caret, as in every other editor; Excel's does nothing
  there (measured 2026-11-11). Outside the editor it shows the active cell, as in Excel.

- The fill handle up or left from a line that cuts a merged cell reaching away from the fill (B3:C3 filled up to
  B1:C3 beside C3:C4 merged): Excel 16 makes merged cells that overlap (C1:C2 and C2:C3 read as each one's
  MergeArea, measured 2026-12-06 over 60 layouts, data_diff seed 913), a state no other command makes and none can
  undo cleanly. YCGrid repeats the merged cell's part in the source, as it does down and right.

## Regional settings, not differences (measured 2026-11-07)

YCGrid follows US Excel (en-US format codes, US date order). An Excel on a Windows set to another region shows some
things its own way; comparing with it, these are the region, not YCGrid bugs. Don't list them again (measured on
Excel 16 with Taiwan's regional settings and the Traditional Chinese UI):

- A filter's criterion is read as the region types it: `>=1/5/2026` is a text comparison in Taiwan's Excel (dates
  there are year first), so `AAPL` passes and 50000 is hidden; YCGrid reads it as US Excel does, a date (measured
  2026-12-09, data_diff seed 933; `>=3`, `<3` and `>=a` agree).
- What Replace leaves in a cell is read as the region types it: `1/6/2026` stays text in Taiwan's Excel (its dates
  are year first), where `Range.Formula = "1/6/2026"` is a date (formulas are read in en-US); `8:30`, `12.5%` and `$5`
  are numbers in both (measured 2026-12-09, data_diff seeds 930, 931). YCGrid reads the new text as US Excel does.
  The text a date cell is searched in is the one the region shows (`2026/1/5  08:30:00 AM` there, `2026/1/5 8:30:00`
  in YCGrid's yyyy/m/d entry format).

- Which date and time formats a typed entry replaces: a cell in one of Excel's built-in date / time formats takes the
  entry's own format (12.5% typed shows 0.00%), any other date / time format stays (Excel 16, measured 2026-12-03 over
  28 formats). The built-ins are the region's: Taiwan's are yyyy/m/d, hh:mm, hh:mm:ss, m/d/yy, d-mmm, mmm-yy, mm:ss,
  so m/d/yyyy, h:mm, h:mm:ss and h:mm AM/PM keep their format there, where US Excel's built-ins (YCGrid's) replace them.
  The key sequences typed into the `dates` sheet (key cases 6173, 6174 and 6176) were measured so and are marked known.
- A date in an AutoFilter criterion is read in the region's order: `>=1/5/2026` (`Range.AutoFilter`, with or without a
  second criterion) is text in Taiwan's Excel, which keeps only the texts after it and hides every number and date
  (`<1/5/2026` hides all), where US Excel and YCGrid compare it as the date (data_diff seed 903, measured 2026-12-03).
- The text of a date and time a cell holds as Find and Replace read it (`LookIn:=xlFormulas`) follows Windows' short
  date and long time formats: Taiwan's Excel reads 1/5/2026 8:30 as `2026/1/5  08:30:00 AM`, so `a` finds it and
  Replace of `1` writes text; YCGrid reads `2026/1/5 8:30:00` (data_diff seed 909, measured 2026-12-05).
- A fill of `Qtr 4` or `Quarter 4` goes on with 5 there (its UI language knows only `Q4`, followed by `Q1`); US Excel's
  quarters of those names start over, as YCGrid's do (measured 2026-12-02).
- A time typed with the region's AM / PM word after it (`9:30 上午`) is a time in Taiwan's Excel, which takes Windows'
  own designators there; YCGrid takes US Excel's `AM` / `PM` / `a` / `p` (measured 2026-11-27). The word before the
  time (`上午 9:30`, as Taiwan's Excel shows times) is text in both.
- `Application.International` reads what YCGrid reads and writes, US Excel's separators and order (country 1, `.`
  and `,`, month first, currency `$`), where Excel reads the machine's (Taiwan's: 886, year first, General in the UI's language;
  measured 2026-11-22).
- Built-in format ids 14, 20-22, 37-44 and the CJK ids show the region's form while `NumberFormat` reports US
  Excel's code: `m/d/yyyy` (14) shows `2024/1/7`, `h:mm` (20) shows `09:00`, `$#,##0_);($#,##0)` shows `-$1`.
  YCGrid shows what the code says: `1/7/2024`, `9:00`, `($1)`.
- Typed dates follow the region's order: `1/7/24` is 2001/7/24 (year/month/day) in Taiwan, January 7 2024 in
  YCGrid. `2024/1/7` is the same date in both.
- The code a typed date gets is the region's short date: `NumberFormat` reports `m/d/yyyy` in Excel (built-in id 14,
  shown 2024/1/7 in Taiwan); YCGrid writes `yyyy/m/d` for a typed 2024/1/7 (it shows the same), and so for Ctrl+;
  (today's date). Ctrl+Shift+3 applies the region's short date in Taiwan's Excel (id 14) and US Excel's `d-mmm-yy` in
  YCGrid; Ctrl+Shift+1 applies `#,##0` there and US Excel's `#,##0.00` in YCGrid (measured 2026-11-11). The time a cell is
  edited as (`18:00:00` against the region's long time) comes from the region too.
- Format codes are written in the UI's language in a localized Excel (General and the colors have Chinese names): its
  `TEXT(x, "General")` and `TEXT(1, "0;[Red]@")` are #VALUE!, though the same codes are fine as a cell's
  `NumberFormat`. YCGrid takes the English codes everywhere (`TEXT(x, "General")` works).
- `Range.NumberFormatLocal`, `FormulaLocal` and the list separator follow the region and the UI language; YCGrid's
  are the en-US forms.
- Negative currency in the region's default (`-$5`, `-NT$5`) comes from the region; a code says how YCGrid shows it.
- `DOLLAR(-1234.567, 1)` is `-$1,234.6` in Taiwan (the region's negative currency), `($1,234.6)` in YCGrid.
- Text the UI language names: error values in `Range.Text` (`#SPILL!` in Chinese), the default names of tables,
  their columns and totals rows, sheets and workbooks (`Table1`, `Column1`, `Total`, `Sheet1`, `[Book1]` in English),
  Subtotal's labels, PivotTable labels (`(blank)`, `(All)`, "X Total", `<0 or (blank)`), grouped months and years
  (`Jan`, `2025` against the Chinese month and year words) and error messages.
- In a Chinese Excel: TRIM also removes the ideographic space U+3000; Qtr1 / Quarter 1 aren't recognized as quarters
  by AutoFill (they count on to Qtr5); CHAR(160) is half of a double-byte character (code page 950).
- Dates read from text follow the region: `DATEVALUE("99/1/2")` is 1999/1/2 and `"2024/3"` is March 1, 2024 in
  Taiwan; the US long date `"Thursday, March 5, 2026"` is #VALUE! there and a date in YCGrid. Day groups of a
  PivotTable, Text to Columns' dates and a validation's date or time read back use the region's short forms.
  Typed month names follow it too (measured 2026-11-09): Taiwan's Excel takes `Jan5`, `5Mar` and `Mar2024` as dates
  and keeps `Mon Jan 5`, `Jan. 5` and `Mar 5 2024` as text; YCGrid reads them the US way.
- A new workbook's Normal style is the region's (measured 2026-11-28): Taiwan's Excel uses 新細明體 12 pt with cells
  centered vertically, so its rows are 17 points and its columns 8.09 characters, and `NumberFormat` of a General cell
  reads `G/通用格式`; YCGrid's Normal is US Excel's, Calibri 11 pt at the bottom (15 points, 8.43 characters, `General`).
- AutoCorrect's list is the UI language's: Taiwan's Excel keeps a lone i typed into a cell, YCGrid makes it I as US
  Excel's list does (measured 2026-11-11).
- Currency marks other than the region's: Taiwan's Excel reads `€5`, `5 €` and `US$5` as numbers; YCGrid takes `$`
  and `NT$` (`US$5` is the cell US5, as in a US Excel).
- The letter `r` of a format code shows the year in Taiwan's Excel, as `e` does (measured 2026-11-10):
  `TEXT(A8,"0;-0;zero")` of an empty A8 is `z19001900o` there and `TEXT(1234.567,TRUE)` is `T1903U1903`; YCGrid
  reads `e` only and shows `z1900ro` and `TRU1903`. A date given as text is read the region's way too:
  `COUNT("1/1/2024")` is 0 and `="1/1/2020"+0` is #VALUE! there, 1 and 43831 in YCGrid; and `CELL("address")` of
  another sheet's cell names the workbook in the UI's language.

- A typed validation list is read the region's way: Taiwan's Excel reads `1/5/2026` and `1/2` in `1,12%,$5,1/5/2026`
  as texts, so the list holds texts and a number is in it only as it shows (`08:30`, Taiwan's time, isn't `8:30`),
  where YCGrid reads them as a date and a fraction and the list as numbers (measured 2026-12-06, data_diff seed 913).
- A command that writes the Normal style into cells (Fill Left over whole rows from the empty column XFD) gives them
  Taiwan's Normal there (12 points, centered vertically), US Excel's and YCGrid's 11 points at the bottom (data_diff
  seed 913, each case measured in an Excel of its own).

Not regional, decided: Python's `Range.Text` returns the formatted text without fitting it to the column (Excel's
`Text` shows `####` or fewer General digits in a narrow column). Scripts read `Text` for the formatted value; the
grid itself fits and shows `####` as Excel does. Find in values matches the same unfitted text (Excel's Find doesn't
find 12345678901 in a column too narrow to show more than `1.23E+10`).

## Not planned (decided 2026-11-03)

Each with its reason. Don't list these as missing again. Members of Excel's object model (and so the File > Options
settings) are classified one by one in `schema/excel_parity.toml`; [excel-object-model.md](excel-object-model.md)
lists what is YCGrid's, what is not planned and the open gaps by priority.

- An entry right under a sheet's filter list whose columns hold sparse data (decided 2026-12-20, key_diff seed 17101):
  Excel 16 sometimes doesn't take the row in (A1:D4 over A1:B4 beside an array in D1:D4: 5 in C5 makes A1:D5, 5 in D5
  leaves A1:D4; D1:F4 with a spill in F1:F3: 5 in E5 makes D1:F5, in F5 not; =C6 and 7 in C5:C6 under the same data:
  5 in C7 leaves A1:D6), where YCGrid takes every row that holds something under the list or beside it. Full rows,
  lists with blanks (holes, gaps), merged cells, an array or a spill under them alone all agree (144 sequences
  measured); no rule fits the few that differ, and a list whose last rows are a few cells hanging under one column
  isn't one a person filters. The cases are marked known in tests/data/excel_keys_measured.json.
- AutoSum over a row's cells up to a formula among other areas (decided 2026-12-20, key_diff seed 17101: A7:C7,C7,F2
  with =A1*B1 in C7 under a list in A1:D6): Excel 16 writes =SUM(C2:C6) over C7's formula and =SUM(A7:C7) in D7, YCGrid
  edits A7. One layout, with a formula picked twice; marked known.
- Ctrl+' or Ctrl+Shift+" in row 1 on a cell of an array entered with Ctrl+Shift+Enter, then Enter (decided 2026-12-19,
  key_diff seed 16201): Excel 16 answers the Enter with its "part of an array" refusal, as if the key had opened the
  editor; YCGrid moves down. Every other cell of row 1 agrees (27 cases measured), and nothing is copied from above
  row 1 either way.
- The column a merged cell was entered by, remembered after it moved (decided 2026-12-19, key_diff seed 16101): on the
  merged sheet, 7 and Shift+Enter into B3:C4 from C5, columns B:C inserted, Shift+Left to B:B, Ctrl+9 hiding every
  row and Down go to C3 in Excel 16, which still leaves the merged cell (now D3:E4) by column C; YCGrid stays on B3,
  as Excel does from every other way into that state measured (70 sequences). It is a leftover of the merged cell's
  entry, met only with every row of the sheet hidden.
- Whether a table made over whole rows merged into one cell has a header row (decided 2026-12-19, macro_diff seed 719:
  `Range("2:3").Merge()` inside A1:E6, then `ListObjects.Add()` from A1): Excel 16 guesses a header and makes $1:$6,
  YCGrid guesses none and inserts Column1, Column2. Merging whole rows inside a list throws its data away first; no
  rule for it could be read from one case, and nobody builds a table on that.
- Where AutoFilter puts its header row over a list with a merged cell that reaches past the list's last column
  (decided 2026-12-19, macro_diff seed 724): with D3:F3, D3:F4 or D3:F7 merged in A1:E6, Excel 16 filters from row 2
  (`$A$2:$F$7` from A1), and from row 1 with D2:F3, D5:F6, D3:E4 or D3:D4 merged (19 layouts measured); YCGrid filters
  from row 1 in all of them. No rule fits the 19, and a merge across a list's columns throws its values away first.
- A data series whose start is a merged cell (decided 2026-12-19, macro_diff seed 725): with C2:D3 merged and 1 in it,
  DataSeries over C2:D9 gives 2, 3, 4 in C4, C6, C8 in Excel 16, the merged cell's height taken as the step between
  values; YCGrid refuses the merged cell the range cuts, as Excel 16 does for a series that starts beside one. A series
  of merged blocks is a layout nobody computes on.
- Subtotal's and AutoFilter's header guesses in two layouts no other case shares (decided 2026-12-19, macro_diff seed
  725): Subtotal over C5:F7 filled with "x" under a column of formulas in E2:E4 takes row 5 as data in Excel 16 (as a
  header without the formulas above); AutoFilter from an emptied A1 after A1 was copied over B2 and cut away filters
  from row 2. Each changed with any one step taken out of its sequence.
- A formula written over a whole column through a table (decided 2026-12-18, key_diff seed 15101: Ctrl+Enter over D:D,
  `Range("D:D").Formula`): Excel 16 turns every reference to the cells under the table in its columns into #REF!
  (=C7 and =SUM(A7:D7) under A1:D6, measured through keys and the object model), as if the rows the table grew by had
  pushed them off the sheet; a formula in a few cells under it leaves them. YCGrid keeps the references. Nobody fills a
  million rows through a table to read the cells under it.
- Which values of an array entered with Ctrl+Shift+Enter read a circular reference (decided 2026-12-17, key_diff seeds
  11001, 11501): Excel 16 blocks only those values ({=A1:A4*2} in a cycle through D1 leaves D4 readable), YCGrid blocks
  every value of an array whose anchor is in the cycle. It needs each value's inputs tracked one by one, for arrays in
  circular references, which no model built for trading or research keeps (tests/unit/test_array_self.cpp holds the
  measured case, hidden).
- AutoSum's proposals over layouts that only random sequences make (decided 2026-12-17, key_diff seeds 12601, 13301):
  whole columns whose first holds only =SUM(2:2) beside =SUM(B3:D5) on a sheet with hidden lines, and A3:C4 of a text, a
  blank and a merged cell, where Excel 16 writes nothing and selects B5.
  And a total that reads its own cell (key_diff seed 11901): =SUM(A1,A1) over a text is a number of the column to Excel
  16 and =SUM(C1,B1) right above the cell is a total (key cases 12102, 4801); no rule fits both.
  And AutoSum over a selection whose total column holds only formulas (decided 2026-12-17, key_diff seed 14401,
  `scripts\autosum_diff.py`): a column of numbers split by subtotals of one range matches Excel 16 (80 of 80 measured
  through ExecuteMso), and so do two thirds of random columns of five SUMs, references, texts and blanks; in the rest Excel
  takes a SUM of several areas or of a row for a total, skips a reference at the bottom, or totals the column beside
  instead (the `known` cases of tests/data/excel_autosum_measured.json). Nobody keeps such a column to add up.
  And AutoSum with a whole row selected that crosses a table's data (decided 2026-12-17, key_diff seed 14501): Excel 16
  writes =SUBTOTAL(109, ...) of the rows above into every cell of the row, over the table's data and out to XFD; YCGrid
  leaves the row as it is (the block rule of seed 13101 stays off whole lines, where it froze on 16,384 cells).
  And a cell Ctrl+clicked with whole rows (decided 2026-12-18, key_diff seed 14901): 117 of 120 measured cases match
  (a filled row gives the row up to the active cell its total, an empty active cell the sum left of it, an empty row
  without the active cell is edited); on a sheet of arrays and one of scattered values Excel 16 edits the empty active
  cell where the row holds data, or writes the columns' totals across a row after Shift+Tab left it, which no rule
  measured so far tells apart. A total of a row is selected with the row, as people do.
- Where Enter and the arrows go after a reference pointed out of a merged cell in a few remaining layouts (decided
  2026-12-17, key_diff seeds 10201, 11901): Shift+Tab into B3:C4, then =sum( Left Ctrl+Space ) Enter, and Ctrl+Shift+Right
  after =sum( with a Ctrl+click from inside a merged cell of whole rows. The 330 measured cases of the class match.
- A fraction typed under a table after its column was filled with =$B$2 and one cell edited (decided 2026-12-17,
  key_diff seed 11401): Excel 16 leaves it General, YCGrid gives it # ?/?; the same entry from 24 other states matches.
- Thick Outside Borders over whole rows of a filtered list holding merged cells that overlap the rows (decided
  2026-12-17, data_diff seed 1401): Excel 16 draws no line on the merged cell, YCGrid outlines it.
- A list's commands over a merge across whole rows or columns (decided 2026-12-17, macro_diff seeds 604, 606, 608, 614,
  622): a table, an AutoFilter, Subtotal or RemoveDuplicates over a list that `Range("1:2").Merge()`, `Range("4:5").Merge()`,
  `Range("D:E").Merge()` or a merge across its rows cut through. Excel 16's results there follow no rule the cases fit
  (the table A1:XFD3 under a merge of rows 1:2, a filter of $A$1:$D$6 beside D:E merged whole, a reference moved
  to the table's last row by RemoveDuplicates), and nobody keeps a list under a merged cell as wide as the sheet.
  YCGrid gives each command its usual list.
- Guessing a bubble chart's series from a selection the way Excel 16 does (decided 2026-12-15, data_diff seeds 1401 to
  1801): its guess changes with the block's shape and labels without a rule that fits them (4x4 blocks went by columns
  with their labels as values in one case and by rows in another; one row of four values became two series of a
  value and a size). YCGrid takes X from the first column, then each series' values and sizes from the next two, the
  layout Excel documents for bubble data; Select Data sets any other.
- DataSeries by weekdays with a Stop value stopping where Excel 16 does (decided 2026-12-15, data_diff seed 1501): Excel's
  count isn't monotonic in the Stop value (from 8:30 by 7, Stop 20 writes two values and Stop 21 one). YCGrid writes
  every value up to the Stop.
- Range.Sort over a subtotaled list from a key cell on a total row (decided 2026-12-15, macro_diff seed 606): Excel 16
  takes the totals away, the key's row with them, and sorts nothing. YCGrid sorts the list by the key's column.
- CreateNames with some of Top, Left, Bottom, Right left out (decided 2026-12-15, macro_diff seed 622): Excel 16 guesses
  each one left out from its edge's text. YCGrid guesses when all four are left out and takes the others as False;
  recorded macros pass all four.
- A table over all of an AutoFilter list's header row but fewer of its rows, or starting a row above it (decided 2026-12-13,
  feature walk f1-26): Excel refused both in the walk, while a measurement over a filter set on whole rows took such a
  table over (`test_fuzz_found.cpp`). YCGrid keeps the measured rule (a table over part of the list's columns is
  refused, one over all of them takes the filter over) until one fresh Excel settles the rows. A table without headers
  over a filtered list, all of it or with the empty column beside it (decided 2026-12-18, macro_diff seeds 708 and 711:
  `ListObjects.Add` over A1:E6 with the list in B1:E6 or A1:E6) shows every row in YCGrid, where Excel 16 leaves the row under its new header row hidden
  and bold: what the filter's hidden rows and the header's formats become when the inserted header row shifts them
  isn't one rule a measurement shows.
- VSTACK, HSTACK and TOCOL over a 3-D reference, and TRIMMEAN, PERCENTRANK and FREQUENCY given one (decided 2026-12-13,
  finder f32-1): the stacking functions read the first sheet and the others refuse with #REF!. A day sheet's block is
  stacked by naming each sheet (VSTACK(Jan!A2:C9,Feb!A2:C9)); SUM, COUNT and the other aggregates over 3-D references
  match Excel.
- A PivotTable calculated field that uses another calculated field (decided 2026-12-13, finder f18-33) is refused; its
  formula written with the source fields (=Notional/Vol as =Qty*Px/Vol) gives the same values.
- Changing the Normal style through `Styles("Normal")` (decided 2026-12-13, feature walk f7-16): cells without formats of
  their own keep the workbook's defaults; File > Options' standard font and size are YCGrid's Normal font. A number
  format or italic for every plain cell would be a second default style in every read of a cell.
- A sheet AutoFilter set beside a filtered table (decided 2026-12-13, feature walk f8-18) keeps the rows the table's filter
  hides hidden; Excel shows the rows the new filter passes. Two filters over the same rows is a layout people avoid.
- A PivotTable over a defined name (decided 2026-12-13, feature walk f11-21): a plain name is read as its address and a
  dynamic one (OFFSET) refused. A table as the source grows with its rows on every refresh, as in Excel, and is the way
  a growing source is made.
- Cells inserted (shifted down) inside an AutoFilter list without criteria (decided 2026-12-13, feature walk f10-19): a
  measurement of 2026-11-21 (`RefuseFilterShift`) had Excel 16 refuse them and the walk had it insert; until a fresh
  Excel settles it YCGrid keeps the first measurement. Whole rows go in, as in both.
- A right-click a few pixels inside a selected chart's edge (decided 2026-12-13, feature walk f10-2) reaches the cell
  behind the chart's resize border; the chart's menu opens a little further inside.
- Validation rules over cells that move (decided 2026-12-13, finders f34-7, f34-8): a cut of the cells a rule reads with
  relative references, and a deletion that moves the rule's own cell into the cell it reads. The rule's fixed
  references follow both, as every rule's; the relative ones are read from the rule's cells, as they are written.
- PivotTable calculated items in a row field and a column field at once (decided 2026-12-13, finder f35-4): the cell
  where they meet and the totals through it differ from Excel. A calculated item on one axis, as people make them,
  matches.
- GETPIVOTDATA's #REF! for a page field left at (All) and for a field named by its source name after its caption was
  changed (decided 2026-12-13, finder f35-3): YCGrid answers with the value Excel would show for the field's caption.
- The PivotTable Fields pane floats over the sheet (decided 2026-12-13, finder f35-11): a person docks it where it
  suits the layout, as every pane of YCGrid; Excel docks it at the right.
- A chart's date category axis read through the object model (MinimumScale, MaximumScale, MajorUnit, BaseUnit; decided
  2026-12-13, feature walk f3-22) reads the defaults; the axis is drawn by Excel's rules and set through them.
- The built-in theme names (Facet, Ion, Retrospect, Slice, Wisp, Integral, Gray; decided 2026-12-13, feature walk f12-6)
  stay in English in the Chinese UI; their colors, effects and the shape galleries are translated.
- `WorksheetFunction.Index(rng, n)` gives the value (decided 2026-12-13, finder f18-4); `Evaluate` of a reference, a name
  or OFFSET / INDEX / INDIRECT gives the Range, as in Excel.
- Sort A to Z's header guess beyond the measured rules (decided 2026-12-13, feature walks f1-29, f4-7, f4-19, f33-4): a
  title line right above the headers, a first row told apart only by its alignment, borders, size or rotation, a first row
  with a blank, and a second row in capitals. Excel's guess there has no rule that fits its answers; the Sort dialog's
  "My data has headers", or the list selected with its headers, sorts as asked in both.
- Sort's "numbers stored as text sorted as numbers" (`DataOption:=xlSortTextAsNumbers`, decided 2026-12-13, finder f33-2):
  YCGrid's imports and typing store numbers as numbers; text that looks like a number sorts as text.
- Rows that fit their contents after a sort (decided 2026-12-13, finder f33-7): a sort moves cells, not row heights;
  AutoFit Row Height after it fits them, as Excel does by itself.
- Reapply in a table with a filter of its own beside a filtered list (decided 2026-12-13, finder f33-6) reapplies both
  filters; Clear acts on the table's alone, as in Excel.
- Rows inserted into a table after a cell of a calculated column was cleared (decided 2026-12-13, feature walk f17-24) get
  no formula where Excel still fills them; Ctrl+D or the column's AutoCorrect fills them.
- A chart's SeriesCollection with a hidden column's series (decided 2026-12-13, finder f29-13): the series leaves the
  legend and plots nothing, as in Excel, and stays in SeriesCollection (Excel lists it in FullSeriesCollection only).
- Validation lists Excel refuses as a source (decided 2026-12-13, finder f34-6): a two-dimensional range, an array
  constant, a text or number formula and `UNIQUE(...)` are taken as sources; the limits Excel refuses (fractions of a
  whole number, negative lengths and dates, a day or more of time, empty boxes) are refused as in Excel.
- Lists that hold merged cells, as guessed by the commands that find a list (decided 2026-12-13, feature walks f1-4,
  f8-39, f8-40, f8-43, f9-28, f9-34): SpecialCells' areas over a list with a merged cell, AutoFilter from the cell above a
  list ending in a merged cell or beside a merged whole column, ListObjects.Add()'s header guess with a merged first
  data row or one sticking out, and Subtotal past rows a merged cell adds. A list people filter, sort and total holds no
  merged cells; the commands work on such a list when it is selected.
- A selection that code merges stays grown to the merged cell (decided 2026-12-13, feature walks f2-23, f9-40): YCGrid
  keeps a selection over a merged cell as the whole merged cell, the shape every key and command reads (the lessons
  under "The sheet"); a macro that merges and then deletes `Selection.EntireRow` selects what it deletes first.
- Subtotal lists edited by later commands (decided 2026-12-13, feature walks f1-1, f1-2): a second Subtotal kept beside
  the first over a range that stops above its Grand Total, and Range.Sort over part of a Subtotal list. Remove All and
  Subtotal again over the list, as people do, give Excel's result.
- Fill and sort edge cases (decided 2026-12-13, feature walks f1-10, f4-10, f4-14, f4-22, f4-24): Fill Right over the
  whole sheet with merged whole columns (refused past 20,000,000 cells, as every such fill), the selection Fill >
  Justify leaves, Insert Sheet Rows over two cells of a table, a sort of a filtered list with grouped rows and a sort
  from one cell of a list merged across.
- A border drawn by a neighbor shown on both sides of a row or column inserted between them (decided 2026-12-13,
  feature walk f4-21): YCGrid keeps a line on one cell; the lines the inserted lines copy are their neighbors' own.
- Keys in rare places (decided 2026-12-13, feature walks f5-4, f5-9, f5-10, f17-28, f17-35): Enter after End, Down into
  a merged cell or after pointing Up into a merged title row, Ctrl+Enter from a totals row or over a whole column
  through a table with one, and Ctrl+Shift+Home from a selection that reaches the frozen column.
- A circular formula typed into a table's calculated column (decided 2026-12-13, feature walk f5-16) shows the cell's
  old value in the column, where Excel shows 0: the circular reference warning names the cell either way.
- Partly formatted numbers (`Characters(...).Font` on a number, decided 2026-12-13, feature walk f7-22): a number has one
  font in Excel; YCGrid keeps runs a script set. Typing and Format Cells give the whole cell the font in both.
- Filters re-applied to rows edited since (decided 2026-12-13, feature walk f8-6): setting a criterion on another column
  filters every column again in YCGrid; Excel leaves rows edited out of an earlier criterion shown until Reapply. Showing
  what the criteria say is the safer reading for a trader.
- Consolidate into a destination of several cells (decided 2026-12-13, feature walk f8-16) writes the whole result from
  its first cell; Excel cuts it to the destination's rows. Consolidate is given one cell in practice.
- Sort Options' phonetic order for Chinese (`xlPinYin`, decided 2026-12-13, feature walk f8-38): it needs Windows'
  Zhuyin collation keys in the sort; YCGrid sorts Chinese by the stroke order every other comparison uses.
- An allowed edit range over several areas (decided 2026-12-13, feature walk f9-24) keeps its first area; a range is one
  block, and a second block is a second range with its own title.
- Chart and series changes Excel allows and YCGrid refuses or reads otherwise (decided 2026-12-13, feature walks f11-5,
  f29-9, f29-11): a Bar or Pie series inside a column chart, DataLabel.Text with the label's format and series name, and
  a title or legend turned off and on again starting afresh. The chart draws its labels and titles as Excel's.
- PivotTable members few use (decided 2026-12-13, feature walks f11-8, f18-7, f18-8, f18-22, f18-23, f19-11, f35-5,
  f35-6, f35-9): Range.Group of a report's date labels (PivotField.Group groups them), NumberFormat of a row field,
  ShowPages' placement, moving the Values field, a single custom subtotal's place, refusing Average with a calculated
  item, a value filter beside a label filter on one field, and DataRange with two data fields and a column field.
- Grouped small reads (decided 2026-12-13, feature walks f18-21, f18-26, f19-10): reads a macro rarely makes that differ
  in a detail and change nothing on screen.
- A whole table copied pastes plain cells (decided 2026-12-13, feature walk f18-11); Format as Table on the pasted
  cells makes the table, where Excel makes `Px_4` by itself.
- ODDFPRICE / ODDFYIELD with a long first coupon period and ODDLPRICE / ODDLYIELD with basis 1-3 (decided 2026-12-13,
  feature walk f18-13): odd-period bond pricing follows Excel's undocumented day counts there; the regular coupon
  functions (PRICE, YIELD, ACCRINT) match.
- AutoFilter on an empty selection over data in its columns (decided 2026-12-13, feature walk f18-32) is refused; a
  cell of the list, as people select, filters it. So is one Excel 16 takes for the cell records it keeps where nothing
  shows (decided 2026-12-18, macro_diff seed 708): A1:B1 left of a list `Columns("A:B").Insert` moved right, or A9:B9
  where a removed Subtotal's rows were, filter as they are in Excel, while the same empty cells beside a list typed there
  are refused, and UsedRange is the same in both (measured): the records aren't something YCGrid keeps.
- What follows a cut, a sort or a deletion among the what-if tools and sparklines (decided 2026-12-13, feature walks
  f23-8, f23-10, f23-11): a sparkline whose data is deleted, a data table's input cell and a scenario's changing cells
  after a cut. A model is set up again after it is moved.
- Worksheet.Shapes without the notes (decided 2026-12-13, feature walk f31-3): notes are `Comments`, and a macro deletes
  them with `Cells.ClearComments`; listing them among shapes would make every shape loop meet them.
- Manual calculation with Shift+F9 on one sheet before F9 (decided 2026-12-13, feature walk f32-4): the summary's chain
  catches up at the next F9 or edit; F9 alone, as people use it, calculates everything.
- A name qualified by a sheet without its own name (`=Dx!RateW` reading the workbook's, decided 2026-12-13, feature walk
  f32-7) follows a sheet-level name added later; Excel rewrites the text as `=Book1!RateW`.
- Pointing at a table cell, then Ctrl+clicking another (decided 2026-12-13, feature walk f17-26) keeps the first as a
  structured reference; both read the same cells.
- Formats and row commands beside a filtered table (decided 2026-12-13, feature walk f17-34) skip the rows its filter
  hides, as for the sheet's AutoFilter: a person's command acts on the rows they see.
- Rare edge cases of AutoSum (decided 2026-12-13, feature walks f4-18, f4-20, f5-1, f5-2, f5-5, f5-6): AutoSum pressed
  again over a block that already has Average / Max / Count totals under it, a second press that rewrites row totals as
  Excel's shorter ranges, a row total beside one that sums its own empty neighbor, a SUM in a header row's totals column
  over whole rows, a merged cell's second column in the selection and a self-referencing SUM above a whole column. Each
  is a second press or a sheet laid out against AutoSum's guess; the totals people make with one press over a list or
  a block match Excel's (measured), and these would each need another branch of the proposal rules.
- Reads of formats that never change what a cell shows (decided 2026-12-13, feature walks f2-3, f2-24, f7-8, f7-10):
  `xlCenterAcrossSelection` read on a merged cell, `Font.ColorIndex` of an automatic color (1), the theme members of a
  plain color (None), the Borders collection's and the diagonals' reads over several cells. A macro sets these and reads
  back what it set in both; the cells look the same.
- Formats of whole lines through operations on the whole sheet (decided 2026-12-13, feature walks f1-6, f1-8): Merge of
  whole columns or the whole sheet gives the first value cell's formats only to the merged cell's first cell, and
  `Cells.Delete` keeps the rows' own formats. Nobody merges whole columns or deletes the whole sheet's cells in a working
  sheet; each would need the line styles rewritten in a path of its own.
- A table made without headers copies no conditional format into its new header row, and an emptied header is
  Column1 rather than the number after its neighbour's (decided 2026-12-13, feature walks f1-17, f8-13): the header is
  text a person renames at once; the rules and formulas keep reading the data.
- Remove Duplicates moving a list's bottom border up with its last row (decided 2026-12-13, feature walk f1-32): Excel
  drops the border; a border drawn under a list is redrawn by a person after the list shrinks either way.
- A PivotTable's cells read through `Interior.Color` / `Font.Bold` give the report's style (decided 2026-12-13, feature walk
  f1-33): Excel gives the cells' own formats (white, not bold) under the style it draws; YCGrid reads what is drawn,
  which is what a person sees.
- PivotTable details of order and labels (decided 2026-12-13, feature walks f3-10, f11-9, f11-12, f11-13, f35-7): dates
  mixed with TRUE or errors in one row field, the last Days group's label running past the field's end, new items a
  refresh brings sorted in among the old ones (Excel appends them until a sort), two page fields' stacking order and
  "(Multiple Items)" for one item left, and the per-field LayoutForm / LayoutCompactRow mix. The values are right in
  every case; the report's form set for the whole report (Compact, Outline, Tabular) is Excel's.
- Buddhist-era year codes (`bb`, `bbbb`) and the calendar prefixes `B1` / `B2` (decided 2026-12-13, feature walk f7-20):
  a Thai calendar format; YCGrid's dates are Gregorian and the Republic of China year (`e`, `[$-zh-TW]`) is supported.
- `ActiveWindow.ScrollRow` after rows are inserted in frozen rows or hidden around it (decided 2026-12-13, feature walk
  f9-43): Excel moves the scroll position by the lines; YCGrid keeps the row shown at the top. What a person sees stays
  put, which is what they were looking at.
- Chart details after a change of the data and small chart reads (decided 2026-12-13, feature walks f11-6, f11-17, f11-22):
  the title and legend after PlotBy or SetSourceData, a pie of two series titled "Chart Title", the category name in
  data labels, the automatic title after a series is renamed, a date axis' automatic scale and format,
  Trendline.DataLabel, and the series Excel guesses for a square block in a stock or bar-of-pie chart. A person sets the
  title, legend and series in the chart's panes in both, and the series of the charts people insert over a price table
  match Excel's (measured).
- Ctrl+Z of a fill-handle double-click selects the filled cells (decided 2026-12-13, feature walk f30-8): Excel selects the
  source again; the cells and the undo itself are the same.
- Hide Detail / Show Detail over a selection of several rows (decided 2026-12-13, finder f36-1) acts on the active cell's
  group, as from one cell; a person collapses the outline with its level buttons, which match Excel.
- Auto Outline beyond plain totals (decided 2026-12-13, finders f36-4, f36-5): a total that leaves out a row next to it,
  total rows whose formulas differ, and Automatic styles (RowLevel_1 bold, RowLevel_2 italic). Group and Subtotal, which
  people use to outline a list, match Excel; Auto Outline's guesses over hand-made totals would be a second rule set.

- Protecting a sheet's drawing objects or scenarios without its cells (`Worksheet.Protect(Contents:=False)`, decided
  2026-12-12, feature walk f9-2): YCGrid leaves the sheet unprotected there, so the cells take writes as in Excel 16, and its
  shapes and scenarios stay editable. A sheet protected for its objects alone is a form layout nobody among traders and
  researchers asked for, and it would need a second protection state in the file and every check.
- `Range.PrefixCharacter` of a text that reads as text without its apostrophe (`'abc`; decided 2026-12-12, feature walk
  f7-15): Excel 16 keeps a record that the cell was typed with an apostrophe; YCGrid keeps none and gives ' where the
  apostrophe changes what the cell holds ('123, '=1, which it also shows with it in the formula bar). A record for a mark
  that changes nothing would be a new field in every cell's style and the file, for a member macros rarely read.
- `PivotTable.TableRange1` after `ClearTable` (decided 2026-12-12, feature walk f11-14): Excel 16 gives the range of the
  empty report's placeholder (its drop zones, H3:J20); YCGrid draws no placeholder and gives Nothing. Show Details from
  a value activates the new sheet as in Excel.
- An allowed edit range whose cells were all deleted (decided 2026-12-12, feature walk f9-26): Excel 16 keeps its entry,
  whose Range raises; YCGrid drops it. A second range with a title already given raises in both.
- `Range.NumberFormat` read back in Excel's own spelling of a code (decided 2026-12-12, feature walk f7-5): Excel 16
  rewrites what it is given (`"$"#,##0` reads `$#,##0`, `[Red]` `[Red]General`, `MMM D, YYYY` `mmm d, yyyy`, `0;0;0`
  `0;0`, `;@` `;;;@`); YCGrid keeps the code as written. Every cell shows the same text either way, and the section
  rules measured don't fit one model (`;0` grows a section, `0;0;0` loses one); a macro compares codes it wrote itself.
- One hyperlink over several cells (`Hyperlinks.Add` with an Anchor of A1:B2; decided 2026-12-12, feature walk f9-21):
  Excel 16 keeps one link whose range is the block, and a second link added on one of its cells is another; YCGrid keeps a
  link per cell and gives the anchor's first cell the link. A link is clicked on the cell that shows its text, and the
  Insert Hyperlink dialog already links every cell of a selection; a range-wide link object would be a second model.
- `Worksheet.Sort.Apply` on a protected sheet that doesn't allow sorting (decided 2026-12-12, feature walk f2-15): Excel 16's
  Sort object sorts there (locked cells too) while `Range.Sort` and the ribbon raise; YCGrid refuses all three. A sheet
  protected against sorting stays so for every path; a macro that sorts it unprotects it first, as it does for Range.Sort.
- Fill > Series (`Range.DataSeries`) over whole columns past the data (decided 2026-12-12, feature walk f1-37): Excel 16
  continues the series down to row 1,048,576, a million numbers; YCGrid fills the selection's rows up to the data. Nobody asks for a million-row counter by selecting a
  column; a series of a chosen length is a selection of that length or a Stop value.
- Fractions of a second exactly on a half of the shown unit (decided 2026-12-12, feature walk f7-4): Excel 16 shows
  12:00:00.5 in h:mm:ss as 12:00:00 and 8:30:15.25 in h:mm:ss.0 as 15.2, but 0:00:37.5 as 00:00:38 and 0:00:00.15 as 00.2;
  no rule fits the 255 cases measured (the exact binary value decides for some, plain rounding for others), YCGrid rounds
  every half up, and only time stamps landing exactly on a half show the difference, by one unit of the last digit.
- FORECAST.ETS and its family to Excel's digits (decided 2026-12-12, feature walks f6-12, f12-4): Excel 16 fits the AAA
  model's alpha, beta and gamma with an optimizer of its own, undocumented, and detects the season from it; YCGrid's fit
  agrees on a clean line and on the seasons of clean cycles and differs on noisy data, by up to 10% in a forecast and a
  confidence interval up to five times as wide. Matching it means rebuilding that optimizer from its outputs, and a
  researcher who needs a stated model fits it in Python (statsmodels' ExponentialSmoothing). FORECAST.LINEAR agrees.
- Access keys (Alt + a letter, or the letter alone off a text box) for the remaining options of dialogs (decided
  2026-12-01): Paste Special, Insert and Delete, Go To and Go To Special, Find and Replace, Sort, Remove Duplicates, Text to
  Columns, Subtotal, Zoom, Move or Copy, Create Table, the filter menu and the row and column menus have Excel's. The rest is
  about 800 letters in dialogs people fill with the mouse or Tab, and most of Excel's own can't be measured (its older
  dialogs have no UI Automation tree). One that traders turn out to use by its letters gets them (`DlgKey`).
- A formula copied from a block written at once (Excel keeps it as one shared formula) onto cells where the first one's
  reference goes past the sheet's edge (decided 2026-12-06, macro_diff seed 485): Excel 16 gives every cell of each
  destination area that #REF! (E4 of E2:E6 =B2*2 copied to C5:D6 makes D5 =#REF!*2, not =A5*2), where a formula typed
  alone is moved cell by cell as YCGrid moves every one (measured both ways). An artifact of how Excel stores the block.
- A color scale's colors one step off Excel's in a channel (decided 2026-12-06, data_diff seed 916): between green and
  blue at a fifth of the way Excel 16 gives (0, 205, 50) where the straight line is (0, 204, 51), and at a third (0, 170,
  84) where it is (0, 170, 85); no rule fits the few points measured and nobody sees 1/255 of a channel.
- Subtotal's outline when every label of the group-by column is blank (decided 2026-12-06, data_diff seed 916): Excel 16
  writes no group total, as YCGrid does, and outlines the grand total row a level deeper (2, with the data) where YCGrid
  leaves it at 1. A list without labels to group by isn't one people subtotal. The same holds when only the last rows'
  labels are blank (feature walk f3-9, measured 2026-12-10): Excel outlines its grand total at level 2 there too.
- `RowHeight` read back as set to a twentieth of a point (decided 2026-12-11, feature walk f2-4): Excel 16 keeps a row's
  height in twips and reads 20.3 back; YCGrid keeps rows in pixels and reads the 20.25 it draws, as `Height` does in
  Excel. A height that differs behind the drawn pixel changes nothing on the sheet. (Widths read as Excel's.)
- `Range(Cell1, Cell2)` refusing a range of more than 2^32 cells given by address (decided 2026-12-06): Excel 16 raises
  for `Range(Cells, Range("A3"))`, `Range(Range("B1:XFD1048576"), ...)` and `Range("A1:XFD1048575")` as an argument,
  but not for `Columns("A:XFD")` or `Rows("1:1048576")`, which hold as many (an overflow of its count, macro_diff seed
  482). No macro relies on the error; YCGrid takes them all.
- Trading code in YCGrid (decided 2026-11-29, [ADR 0015](adr/0015-trading-code-is-the-developers.md)): a market data
  feed handler, a bar builder, a market simulator or backtester, an order manager, a risk manager, positions and P&L.
  YCGrid is the screen and its speed; no one version fits every market (0.001 BTC or whole lots, tick tables,
  open / close positions, hedging accounts, order types, fees), and none of it needs the C++ side. `yc.trading`,
  `yc.sim`, `yc.bars` and `yc.feeds` were removed; the examples carry their own in `examples/lib`.
- Amounts with the euro sign (U+20AC before 5) and digits of other scripts (Arabic-Indic U+0661 U+0662) typed or in a CSV: Excel 16
  reads them as numbers (measured 2026-11-19), YCGrid as text. The data traders and researchers here type and
  load is in dollars and ASCII digits.
- A full-color icon set: YCGrid keeps one-color Fluent glyphs. Redrawing every icon changes nothing in how YCGrid is
  used; commands that shared one glyph got their own instead.
- Record Macro and Use Relative References: macros are Python written in VS Code, where recorded code is of little use.
- SmartArt, 3D Models, Equation, Signature Line, Object (OLE embedding), Office Add-ins, 3D Maps, Excel's Screenshot of
  other windows: rarely used by traders and researchers, and large to build.
- Cell checkboxes (Excel 2024's Insert > Checkbox): the form and ActiveX check boxes cover it.
- Thesaurus, Workbook Statistics, Check Accessibility, Check Performance, Translate, Smart Lookup, Copilot, Sheet View,
  Share, Data Types (Stocks, Geography), AutoSave to the cloud: cloud services, or rarely used.
- The chart Data Table element: rarely used.
- WordArt Styles on Shape / Chart Format, Edit Points, Merge Shapes, the Alt Text button (Alt Text stays in the Format
  pane).
- Picture editing: Remove Background, Corrections, Color, Artistic Effects, Transparency, Compress Pictures, Picture
  Styles / Effects / Layout.
- Slicer and Timeline style galleries.
- Table Design > External Table Data; PivotTable Solve Order, List Formulas, OLAP Drill Down / Drill Up.
- Developer > Add-ins, XML, Run Dialog; Customize the Ribbon from the UI (ribbons are customized from Python, RibbonX).
- Templates on File > New, the Save As places page, the Open page's Folders tab, Inspect Document.
- Chart Design > Add Chart Element > Lines > Drop Lines and the chart Format tab's Shape Styles group: rarely used; the
  Format pane (Ctrl+1) formats every chart element.
- Slicer and Timeline tabs' Arrange group and the slicer buttons' Height / Width: slicers aren't part of the object
  selection the Arrange commands act on; their Size and Columns boxes cover the common case.
- Find & Select > Comments (threaded comments): Find & Select > Notes and Review > Comments cover it.
- File > Options as a separate dialog showing one category at a time: the Options page has Excel's categories on the
  left and a click goes to that category; the options and OK / Cancel work as Excel's.
- Options > General: "Show Mini Toolbar on selection" (Excel's applies to text selected inside a cell; the right-click
  mini toolbar shows either way, as in Excel) and "Enable Live Preview".
- Options > Advanced: "Automatically insert a decimal point" and "Use system separators" (rarely used; YCGrid uses
  `.` and `,`, as Taiwan's settings do), and turning "Enable automatic percent entry" off: it is always on, as in a new
  Excel (7 typed into a percent cell is 7%).
- Spaces and line breaks typed inside a formula (`= 1 + 2`, `=SUM( B2:B4 )`, Alt+Enter after an operator) and a
  unary plus before a number (`=+1+2`): Excel keeps the spacing and drops that plus, YCGrid writes the formula from its
  parsed form (`=1+2`, `=+1+2`). The value is the same; keeping the typed spacing needs the text kept beside the
  parse. (A typed `+1+2` without the `=` is `=1+2` in both.)
- F1 Help; Ctrl+F9 / Ctrl+F10 (minimize / maximize the window: Windows' own keys and buttons do it).
- Goal Seek's Step / Pause: the search ends before its status dialog is drawn, so they are greyed, as Excel shows them
  after a search has finished.
- Excel's "Disable all macros except digitally signed macros" and Trusted Publishers: YCGrid's code is plain `.py` files, which
  carry no signature to check. Companies deploy Trusted Locations and the macro setting in settings.json, as Excel's
  are deployed through policy.
- The last units in the last place of RATE and PMT (measured 2026-11-08): RATE follows Excel's secant search bit
  for bit in 1,925 of 1,953 measured cases; in the rest the search ends inside the cash flows' rounding, a few
  units in the last place away (`RATE(64,0,-100,250)` is 0.014420022409793502 in Excel, 0.014420022409793608 in
  YCGrid). There Excel's own answer jumps between a rate and #NUM! from one amount to the next:
  `RATE(120,-6.1E9,50*6.1E9,0,1)` and 67 more such loans are #NUM! in Excel and in YCGrid, while
  `RATE(12,-5396000000,62700000000,0,1)` and `RATE(300,-2698000000,375000000000,0,1)` are rates in Excel (on
  points YCGrid's search never reaches) and #NUM! in YCGrid; a looser end test would turn those 68 into rates. PMT is
  within 4 units in the last place of Excel's in all 80 measured cases. Closer needs Excel's exact order of
  operations, which measuring from outside doesn't give.
- A fill of dates at a time of day stepped by months (1/5/2026 8:30, 2/5/2026 8:30, x filled down): Excel 16's time
  comes out 5 ms early (0.3541666088 for 8:30), YCGrid keeps the time typed (measured 2026-12-04, data_diff fill
  queries); the cells show the same.
- The last digits and the limits of other functions (measured 2026-11-10: 11,565 formulas against Excel, of which
  the 8,554 that agree are kept as cases in `tests/unit/excel_measured_formulas.inc`). These are written down, not
  chased: the difference shows far behind the decimal point, and only Excel's own order of operations gives it.
  - A linear Fill Series from several values (the fitted step) differs in the 15th digit: 5, 1, 2 stepped on gives
    -0.333333333333334 in Excel 16 and -0.333333333333333 in YCGrid (data_diff seed 937).
  - XIRR agrees to about 8 digits: `XIRR({-1,2},{45000,45100})` is 11.553345584869385 in Excel and
    11.553345566348014 in YCGrid.
  - SIN / COS / TAN next to a multiple of pi / 2, and of arguments above about 1E+8, differ from the 11th to the
    13th digit: `SIN(PI())` is 1.22514845490862E-16 in Excel and 1.2246467991473532E-16 in YCGrid, `TAN(PI()/2)`
    16324552277619072 and 1.633123935319537E+16, `COS(123456789)` 0.14025968153586152 and 0.14025968153390964.
  - `ASINH(1E-10)` is 1.000000082690371E-10 in Excel and 1E-10 in YCGrid; `ACOSH(1.0000001)` is
    0.00044721359189477274 and 0.00044721359190373475; `BESSELJ("1",1)` 0.44005058567713012 and
    0.44005058574493344.
  - A result under 2.2250738585072E-308 is 0 in Excel (`=1E-307/10`, `=10^-308`, `=2^-1023`, `SECH(710)`;
    `=1E-308*0.1=0` is TRUE, `SIGN(1E-200*1E-110)` 0 and `NORM.S.INV(2E-308)` #NUM!); YCGrid keeps the number.
- Excel's quirks on malformed or undocumented input (measured 2026-11-09 by random probes): formulas and calls
  written as documented give Excel's result; these give another, and nobody relies on them:
  - WEEKNUM's return types 22 and above (undocumented): Excel takes them (`WEEKNUM(59,22)` to `WEEKNUM(59,30)` are
    10, as type 2); YCGrid gives #NUM!, as for every type Excel's help doesn't list.
  - TEXTAFTER / TEXTBEFORE of a one-character text with an empty delimiter: Excel's `TEXTAFTER("b","")` and
    `TEXTAFTER(3,"")` are empty and `TEXTBEFORE("b","")` is `b`, while for longer texts (`TEXTAFTER("apple","")`
    is `apple`) the empty delimiter matches at the start, as YCGrid does for every length.
  - SORTBY's argument checks: Excel refuses to enter a call whose last `by_array` has no `sort_order`
    (`SORTBY(A1:A8,B1:B8,1,E1:E8)`) and takes a range of numbers as one `sort_order`
    (`SORTBY(A1:A8,B1:B8,E1:E8)` spills); YCGrid takes the unpaired array and gives #VALUE! for the range.
  - `Range.Find("~")` (a lone tilde, an escape with nothing after it): Excel's returns the `After` cell whatever it
    holds; YCGrid's finds nothing (`None`), as Replace finds nothing for it in both.
  - `Union` area order in two corners (307 of 309 random unions are Excel's address): an area inside a whole-row
    area keeps that area where it is (`Union(3:5,F1:H5,C5:E5,B5:I7)` is `3:5,F1:H5,B5:I7` in Excel,
    `F1:H5,3:5,B5:I7` in YCGrid), and an area absorbed earlier still joins a later one
    (`Union(I4:I8,H3:I9,A6:H9,I2:I5)` ends in `I2:I8` in Excel, `I2:I5` in YCGrid). The cells are the same.
  - An argument left empty in a function that came from the Analysis ToolPak is #N/A in Excel (measured 2026-11-10,
    as the rest of this list: `GCD(,4)`, `EDATE(45000,)`, `WORKDAY(,1)`, `NETWORKDAYS(45000,)`, `YEARFRAC(,45000)`,
    `WEEKNUM(,)`, `QUOTIENT(5,)`, `MROUND(5,)`, `RANDBETWEEN(,)`, `ERF(,)`, `DELTA(,)`, `GESTEP(,)`,
    `SERIESSUM(,0,1,1)`, `BESSELJ(,1)`, `EFFECT(0.1,)`, `DOLLARDE(1.1,)`, `FVSCHEDULE(1,)`,
    `CUMIPMT(0.1,10,1000,1,2,)`, `CONVERT(,"m","ft")`, `COMPLEX(,1)`, `DEC2BIN(,)`, `IMSUB("1",)`,
    `PRICE(,46000,0.05,0.06,100,2)`, `TBILLPRICE(45000,,0.05)`, also `DELTA(IF(TRUE,,))`); YCGrid reads it as 0, as
    the built-in functions do, and answers what the function gives for 0.
  - Lists of those functions that hold logicals, text or empty cells follow no one rule in Excel (YCGrid's answer
    in parentheses): `GCD(TRUE,2)` is #VALUE! (1), `LCM` over 4, an empty cell and 6 is 0 (12), `GCD` / `LCM` /
    `MULTINOMIAL` of one empty cell #VALUE! (0, 1, 1), `MULTINOMIAL({1,"2"})` 3.0000000000000004 (1),
    `FVSCHEDULE(100,TRUE)` #VALUE! (200), `SERIESSUM(2,0,1,"3")` 3 and over an empty cell 0 (#VALUE!),
    `XNPV(0.1,"1",45000)` 1 and XNPV / XIRR over logicals or empty cells #NUM! (#VALUE!), `IMSUM(TRUE,"1")` #VALUE!
    (#NUM!), `IMPRODUCT("2",A8)` of an empty A8 "0" ("2"), `CONVERT(1,TRUE,"ft")` #VALUE! (#N/A) and
    `Z.TEST(TRUE,4)` #DIV/0! (#N/A).
  - An empty argument or one empty cell where Excel wants an array: `SUMPRODUCT(,)`, `SUMPRODUCT(2,)`,
    `SUMPRODUCT(A8)` of an empty A8, `SUMX2MY2(,)`, `CORREL(,)`, `SLOPE(,)`, `RSQ(,)`, `FREQUENCY(,)`,
    `ARRAYTOTEXT(,)`, `AGGREGATE(9,6,A1:A3,)`, `FORECAST(7,A1:A3,)` and `RANK(0,IF(TRUE,,1))` are #VALUE! in Excel;
    YCGrid reads a 0 there.
  - Unary plus on an empty cell or on an array of references: `PRODUCT(+A8,5)` of an empty A8 is 0 in Excel and 5
    in YCGrid (`COUNT(+A8)` is 1 and `MIN(+A8,5)` 0 in both), and `SUM(+OFFSET(A1,{0,1},0))`,
    `SUM(+INDIRECT({"A1","A2"}))` and `INDEX(+OFFSET(A1,{0,1},0),2)` read each reference as its first cell in
    Excel and are #VALUE! in YCGrid.
  - DECIMAL's text with a prefix or suffix of its base: `DECIMAL("0xff",16)`, `DECIMAL("ffh",16)` and
    `DECIMAL("xff",16)` are 255, `DECIMAL("101b",2)` 5 and `DECIMAL("x",16)` 0 in Excel, #NUM! in YCGrid;
    `DECIMAL(REPT("1",256),2)` is #VALUE! in Excel and #NUM! in YCGrid; and `DECIMAL("1",)` is #NUM! in Excel,
    where YCGrid's one-argument DECIMAL (an exact decimal) answers.
  - LAMBDA corners: `=LAMBDA(x,x)(A1:A3)` entered in a cell fills one cell in Excel and spills three in YCGrid;
    MAP over a whole column gives 1,048,576 rows in Excel (and its SUM #N/A) where YCGrid maps the used rows;
    `LAMBDA(a,[b],ISOMITTED(b))(1,IF(TRUE,,))` is TRUE in Excel, FALSE in YCGrid (a blank handed on isn't an
    omitted argument); Excel refuses a parameter name with spaces or a period (`[ y ]`, `[x.1]`) and a constant
    that overflows (`=1E+308*10`), which YCGrid takes; Excel takes a cell's address as a LET variable
    (`=LET(A1,5,A1)` is 5, measured 2026-12-10, feature walk f6-15), which YCGrid refuses as it is typed.
  - Windows' linguistic equality of text: in Excel the German sharp s equals `ss`, the ligatures of `ae`, `oe`,
    `ij`, `dz` and `fi` and the thorn (`th`) equal their letters, the two Greek small sigmas are equal, a
    full-width `A` equals `A`, a letter followed by a combining accent equals the accented letter
    (`"e"&UNICHAR(769)=UNICHAR(233)`) and a zero-width character is ignored (`"a"&UNICHAR(8204)&"b"="ab"`); `=`,
    MATCH, XMATCH, XLOOKUP, SEARCH, UNIQUE and IF follow it. YCGrid folds case only: following Excel needs
    Windows' sort keys in every comparison, lookup index and filter, for texts a trading sheet doesn't hold.
- .xlsx fidelity beyond the basic import and export (decided 2026-10-25: YCGrid's own .ycg keeps everything, and
  measured on 2026-11-08 it loses nothing; since 2026-11-09 what a file holds of these is listed with counts when it
  is opened and before a copy is saved, ADR 0004, so nothing is dropped silently): tables (ListObjects), page setup and print titles, sheet protection, the
  workbook's Normal style and column / row styles, tab colors, very hidden sheets, outline levels, AutoFilter state,
  zoom and gridlines, the 1904 date system, Excel's column width rounding, normalizing escaped format codes
  (`yyyy\-mm\-dd`), `_xHHHH_` escapes, legacy formulas without dynamic-array metadata read with implicit
  intersection, and .xlsm. Files YCGrid writes do open in Excel and compute the same (LET / LAMBDA, spill references,
  the newer error values, references to deleted sheets, array arithmetic).
- Excluded by ADR 0012: Get & Transform (Power Query), the Data Model and the CUBE functions, co-authoring, reading
  `.xls`. So From Text/CSV's Transform Data, Import Data's PivotTable Report / PivotChart / Only Create Connection and
  Create PivotTable's "Add this data to the Data Model" are greyed (Load and Load To... > Table work as in Excel).
