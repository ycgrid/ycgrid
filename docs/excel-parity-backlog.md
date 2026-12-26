# Differences from Excel

YCGrid is an Excel-like front end for traders and researchers, driven by Python. It follows Excel's habits and interface
where people work every day (keys, KeyTips, menus, ribbon, dialogs, common functions), not every detail of Excel.

This page holds decisions, so that nobody proposes or "fixes" the same thing twice. **It isn't a list of every
difference.** A difference that gives the right values and that an ordinary week of work doesn't meet is ignored (the
table in [AGENTS.md](../AGENTS.md#what-to-work-on)): don't measure it, don't add it here. The replay tests of measured
Excel results (`python/tests/test_excel_*.py`) mark the known ones.

## Open

Only differences people meet in everyday work (P0 to P2), with the steps that show them. Whoever fixes one adds a test and
deletes its line.

- Nothing at the moment.

## Kept on purpose (YCGrid extras)

Where YCGrid differs because its way is better for the people who use it.

**Data is never lost or changed without being asked**

- AutoSum over a table's data cells puts totals beside or under them; Excel writes SUBTOTAL over the numbers.
- `Range.Sort` over a table without `Header` sorts its data rows; Excel sorts the header row in with them.
- `Range.RemoveDuplicates` on one cell takes the list around that cell; Excel takes the list around the active cell.
- Values written or pasted over a whole table keep the table; Excel deletes it.
- Delete Sheet can be undone, and Undo of Insert Sheet redone.
- A CSV's fields are never formulas (`=1+1` opens as text): a file from outside must not run one. A text between quotes
  alone (`="0050"`, an exchange's way to keep a code's zeros) is that text. A number of more than 15 significant digits
  is kept exact (Decimal).
- A copy pasted into another workbook brings its formats and the formulas that read only their own sheet; one that reads
  another sheet or a name comes as its value, where Excel links it to the first workbook.
- Python's write to a range partly locked, or a copy to several areas of which one can't take it, changes nothing and
  raises; Excel writes part of it first.
- Rows inserted or an array spilled past row 1,048,576 grow the sheet; Excel refuses or shows #SPILL!. So
  `=SUM(B1:C1048576)` stays as typed, and a name that reads as a cell past that row is refused.

**The window never freezes**

- Limits, refused with the reason: a copy, fill, data table or Advanced Filter of more than 20,000,000 cells, Format
  Painter from more than 4,000,000, a chart over more than 8,000,000 points (an empty chart), Python's read of more than
  4,000,000 cells at once, an array of more than 20,000,000 values in a calculation (#NUM!), 200,000 printed pages.
- AutoSum and Fill > Series over whole columns stop where the data ends.
- `Before...` events act a few milliseconds after the click: the action waits for the handler's answer, the window doesn't.
- A change that a protected sheet refuses shows a red line in the status bar and goes to the Error Log, without a message
  box.
- A script's writes are calculated together, not one by one.

**Simpler rules**

- The used range and Ctrl+End follow what the sheet holds at once; Excel remembers deleted cells until a save.
- Fill Left / Up moves each cell's references from the source, as a copy does; Excel can give `#REF!` to all of them.
- `Range.Formula` is `Formula2` (`"=A1:A5"` spills). A whole row or column in an array formula is cut to the used area.
- `Range.Text` is the formatted value whatever the column's width; the sheet shows `####` as Excel does.
- A sheet protected with `UserInterfaceOnly:=True` lets a macro do everything.
- Results where Excel gives up and YCGrid gives the number: MOD with a large quotient, trigonometric functions of large
  numbers, AGGREGATE 1 to 13 over an array, range arguments of COUNTIF / SUMIF given a calculated array.
- `Find` and commands on a filtered list act on the rows a person sees.
- Dates grouped in a PivotTable keep the names of Excel 2016 to 2021 (`Quarters`, `Years`).
- A new workbook takes the Office theme of Excel 2013 to 2021 (Calibri, accent 1 #4472C4).
- A note keeps its author apart from its text.
- Ctrl+Backspace in the cell editor deletes the word before the caret.
- Opening and saving go straight to the file dialog; the sheet tab menu's Insert adds a sheet at once.

**Extras**: Home > Share (screenshots) and Ctrl+Shift+S; Page Layout > Print; View > Freeze Center Columns, the Python
group, containers and layouts; the Trading tab; Developer > Code; Shape Format > Text.

## Regional settings, not differences

YCGrid follows US Excel (en-US format codes, US date order) and takes Taiwan's year-first dates too. Excel on a Windows
set to another region shows and reads some things its own way; these are the region's, not bugs:

- the order dates are typed, filtered, replaced and read from text in, and the short and long date and time a cell or a
  code shows (`m/d/yyyy` shows `2024/1/7` in Taiwan), so also `NumberFormat` of a typed date and Ctrl+Shift+3;
- `NumberFormatLocal`, `FormulaLocal`, `Application.International`, the list separator, format codes in the UI's
  language, negative currency (`-$5` or `($5)`), currency marks other than `$` and `NT$`;
- text named by the UI's language: errors, `Table1`, `Column1`, `Total`, `Sheet1`, PivotTable labels, month names,
  quarters in a fill, AutoCorrect's list, the words before or after a time;
- a Chinese Excel's Normal style (新細明體 12), TRIM of U+3000, CHAR above 127, the format code `r`.

## Not planned

Members of Excel's object model are classified one by one in `schema/excel_parity.toml`
([excel-object-model.md](excel-object-model.md)).

**Not what YCGrid is**

- Trading code: feed handlers, bar builders, simulators, backtesters, order and risk managers, positions
  ([ADR 0015](adr/0015-trading-code-is-the-developers.md)); ready-made screens
  ([ADR 0012](adr/0012-pieces-not-ready-made-screens.md)).
- Get & Transform, the Data Model and CUBE functions, OLAP, co-authoring, `.xls` (ADR 0012).
- Cloud services: Share, AutoSave, Data Types, Copilot, Translate, Smart Lookup, Office Add-ins, Sheet View.
- `.xlsx` fidelity beyond the basic import and export: `.ycg` keeps everything, and what a copy loses is listed with
  counts before it is saved ([ADR 0004](adr/0004-xlsx-import-export.md)).
- Record Macro: macros are Python. Digitally signed macros: `.py` files carry no signature.

**Rarely used by traders and researchers**

- SmartArt, 3D Models, Equation, Signature Line, OLE embedding, 3D Maps, cell checkboxes, WordArt styles on shapes and
  charts, Edit Points, Merge Shapes, picture editing beyond cropping, a full-color icon set.
- Thesaurus, Workbook Statistics, Check Accessibility, Check Performance, Inspect Document, F1 Help.
- The chart Data Table, Drop Lines, the chart Format tab's Shape Styles; slicer and timeline style galleries, their Arrange
  group and button sizes; Table Design > External Table Data; PivotTable Solve Order and List Formulas.
- Developer > Add-ins, XML, Run Dialog; Customize the Ribbon from the UI (RibbonX does it); templates on File > New.
- Options: Mini Toolbar on selection, Live Preview, automatic decimal point, system separators, turning automatic percent
  entry off. Access keys of the remaining dialogs' options.
- Buddhist-era years (`bb`), Chinese phonetic sort order, digits of other scripts, the euro sign in typed amounts.

**Too costly for what it gives**

- FORECAST.ETS to Excel's digits (its optimizer is undocumented; fit models in Python), odd-period bond functions with
  undocumented day counts, the last digits of RATE, XIRR, PMT and trigonometric functions near multiples of pi / 2.
- Excel's answers to undocumented input (empty arguments of the ToolPak functions, logicals in lists), Windows'
  linguistic equality of text (`ß` = `ss`), the typed spacing of a formula.
- Excel's guesses where no rule fits what it does: AutoSum over unusual selections, header rows and list edges beside merged
  cells, the series of a bubble chart, borders and commands over merges as wide as the sheet.
- A second state behind what people see: a sheet protected for its objects only, one hyperlink over several cells,
  the apostrophe typed before plain text, `NumberFormat` respelled Excel's way, row heights in twips, `Styles("Normal")`
  changing every plain cell.
- PivotTables: calculated fields that use calculated fields, calculated items on both axes, a dynamic name as the source,
  a report's colors read as the cells' own.
