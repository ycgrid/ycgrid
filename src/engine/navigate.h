// SPDX-License-Identifier: Apache-2.0
// navigate.h - read-only queries on a snapshot: Ctrl+arrow, Ctrl+End, selection statistics (UI thread)
#pragma once

#include "core/geometry.h"
#include "formula/parser.h"
#include "model/sheet.h"
#include "model/style.h"

#include <functional>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

namespace yc::engine {

// Excel's Ctrl+arrow (End mode):
//   current and next cell both have values -> jump to the last cell of the block; otherwise -> the next cell with a value; none -> the sheet edge
// vertical: along rows; dir: +1 / -1
// see_hidden: End, then Left or Right, walks hidden columns as shown ones and stops on the sheet's edge column hidden or
// not; a block that ends in a hidden column goes two columns on, a value found in a hidden column goes on to the next
// shown one (Excel 16, measured by keys 2026-12-14, key_diff seed 9001, 95 steps fitted: A:C hidden, End Left from an
// empty D4 is A4, where Ctrl+Left stays; with D hidden, End Right from B6 of 13, x in B6:C6 stops on C6 before an empty
// D6 where Ctrl+Right goes on to E6, and from C5 of 10, 11 in C5:D5 is F5, empty or not; End Up and End Down pass
// hidden rows over as Ctrl does)
uint32_t CtrlJump(const model::Sheet& s, uint32_t r, uint32_t c, bool vertical, int dir, bool see_hidden = false);

// current region (Ctrl+Shift+*): grow from (r,c) until surrounded by blank rows and columns
core::Rect CurrentRegion(const model::Sheet& s, uint32_t r, uint32_t c);
// the list a command takes around one cell (sort, Remove Duplicates, filter, Subtotal, Create Table, a chart): its current
// region without the blank row and column the cell itself adds beside the list, the cell alone when nothing is there
// (Excel 16, measured 2026-12-02: A3, B2, E9... around B3:D8 all take B3:D8). Taken with them, Remove Duplicates compared the
// blank column and emptied every row, and a sort took the blank row for the header
core::Rect ListRegion(const model::StyleTable& styles, const model::Sheet& s, uint32_t r, uint32_t c);
// whether any cell of r shows a style pred takes (its own, else its row's, else its column's): from the tiles that hold
// styles and the lines' own, whatever the size of r
bool AnyCellShows(const model::Sheet& s, core::Rect r, const std::function<bool(uint32_t)>& pred);
// the list an AutoFilter takes around one cell: ListRegion without the columns of a table in it the cell isn't in, on
// the cell's side of it (Excel 16, measured 2026-12-18, macro_diff seed 713: A3 beside a table in C1:D6 filters
// A1:B6, F5 right of one in A1:C4 filters D1:F6); the AutoFilter would otherwise lie over the table
core::Rect FilterListAround(const model::StyleTable& styles, const model::Sheet& s, uint32_t r, uint32_t c);
// the same list before its header row is guessed
core::Rect FilterListAroundCell(const model::StyleTable& styles, const model::Sheet& s, uint32_t r, uint32_t c);
// whether the range's first row is its header: Create Table's and ListObjects.Add(xlGuess)'s guess by its first three
// rows, a sort's and Remove Duplicates' by the first two (depth; Excel 16, measured: 3,422 blocks and 681 sorts)
bool GuessHeaderRow(const model::StyleTable& styles, const model::Sheet& s, const core::Rect& r, uint32_t depth = 3);
// Create Table's proposal (and ListObjects.Add without a Source) leaves out a last row of totals: a cell there whose
// formula is one function of cells above it in its own column
bool LastRowIsTotals(const model::Workbook& wb, uint32_t sheet, const model::Sheet& s, const core::Rect& r);
// AutoFormat As You Type's link for typed text, "" when it isn't an address (Excel 16, measured by keys): http://,
// https://, ftp:// followed by a host (a "/" added when there is no path), www. (http:// in front), mailto:, and
// text with one @ (mailto: in front); nothing with a space or a line break in it
std::string AutoLinkAddress(std::string_view text);
// a structured reference ([@Qty], Table1[Qty]) in a formula's text ("=" or not): Excel 16 refuses one in conditional
// formatting and data validation (measured through FormatConditions.Add and Validation.Add); INDIRECT's text and a
// name defined on it are taken
bool HasStructuredRef(std::string_view formula_text);
// a 3-D reference (Jan:Feb!$B$2): Excel refuses it in a conditional format's or a validation rule's formula (Excel 16,
// measured 2026-12-12, finder f32-6)
bool Has3DRef(std::string_view formula_text, const formula::SheetResolver* sheets);

// Excel's UsedRange: what holds a value, a formula or formats of its own now, a note, a merged cell, a formatted column, a
// formatted or sized row; it shrinks as cells are cleared (Sheet::used only grows; Excel 16, 26 cases measured 2026-12-01).
// false: nothing. records: with the blank cells a fill wrote (`Sheet::fill_record`), which every command's used range
// counts and the object model's UsedRange doesn't
bool UsedArea(const model::Sheet& s, core::Rect* out, bool records = true);
// Ctrl+End: bottom-right corner of the used range (the keys' doesn't shrink until the workbook is saved, as Excel's)
core::CellPos LastCell(const model::Sheet& s);
// Whether a cell is in one of many areas: the runs of rows a filter shows are 120,000 for a list of 300,000 rows, and
// asking each of them for every cell is the square of that. The areas are taken by their first rows, with how far down
// those up to each one reach: a cell asks the few that can hold its row. The areas outlive the lookup.
class AreaLookup {
 public:
  AreaLookup() = default;
  explicit AreaLookup(const std::vector<core::Rect>& areas);
  bool Contains(uint32_t r, uint32_t c) const;
  bool Holds(const core::Rect& cells) const;  // one of the areas holds all of them
  bool Meets(const core::Rect& cells) const;  // one of the areas holds some of them

 private:
  const std::vector<core::Rect>* areas_ = nullptr;
  std::vector<uint32_t> by_row_;  // the areas by their first rows; empty when they are few, or come in that order
  std::vector<uint32_t> reach_;   // the last row the areas up to each one hold; empty when they are few
};

// A range cut to the used range for work on its cells (whole rows and columns copied, charted, filled). Sheet::used
// only grows and keeps what Excel's last cell keeps, so a cell typed in XFD3 by mistake and cleared leaves every whole
// row 16,384 cells wide: where the cut leaves more than 100,000 cells and the tiles in it could hold a quarter of them
// at most, it is cut again to the last row and column that hold a value, a formula, a format of their own, a merged
// cell or a formatted row (200 such rows copied held 500 MB, 5,000 were refused as too large)
core::Rect CutToUsed(const model::Sheet& s, core::Rect r);
// what Ctrl+End goes to: the last cell, or the last row and column shown before it when it is hidden (Excel 16, measured by
// keys 2026-12-02: column D hidden by Ctrl+0, Ctrl+End went to C6)
core::CellPos LastShownCell(const model::Sheet& s);
// the corner of what Go To Special and SpecialCells search from one cell, and the edge a larger selection is cut to:
// the used estimate (Sheet::used) and the lines a group made records of, as the last cell (Rows("5:6").Group under
// A1:B2 makes the blanks from A1 A3:B7, Excel 16 measured 2026-12-10, macro_diff seed 575). false: neither
bool SearchCorner(const model::Sheet& s, core::CellPos* out);

// selection statistics (average, count, sum in the status bar); only visits tiles with values
struct RangeStats {
  uint64_t count = 0;    // non-blank cells (count)
  uint64_t numbers = 0;  // numeric cells (numerical count)
  double sum = 0, min = 0, max = 0;
};
// visible_only: leave out hidden and filtered-out rows and hidden columns, as Excel's status bar does
RangeStats ComputeStats(const model::Sheet& s, const core::Rect& r, bool visible_only = false);

// a list of cells -> rectangles (contiguous cells in a row are merged, then identical runs on consecutive rows)
std::vector<core::Rect> CellsToRects(std::vector<core::CellPos> cells);

// Go To Special (Range.SpecialCells, the Go To Special dialog). values as XlSpecialCellsValue: 1 numbers, 2 text, 4 logicals, 16 errors
enum class Special { Comments, Constants, Formulas, Blanks, LastCell, Visible, AllFormatConditions, AllValidation };
std::vector<core::Rect> SpecialCells(const model::Sheet& s, core::Rect within, Special kind, int values = 1 | 2 | 4 | 16);
// Go To Special > Row differences (rows) / Column differences: in each row of `within`, the cells whose contents differ
// from that row's cell in column cmp_c (each column against its cell in row cmp_r); formulas compare as formulas
// (relative, so =A1 in B1 and =A2 in B2 are the same), other cells by their values (Range.RowDifferences)
std::vector<core::Rect> DifferenceCells(const model::Sheet& s, core::Rect within, uint32_t cmp_r, uint32_t cmp_c, bool rows);

// for AutoFit column width / row height: the UI provides the width of a string in a style; this only walks the cells

}  // namespace yc::engine
