// SPDX-License-Identifier: Apache-2.0
#include "engine/navigate.h"

#include "engine/snapshot.h"
#include "engine/tile_iter.h"
#include "formula/functions.h"
#include "formula/parser.h"

#include <algorithm>
#include <tuple>
#include <cctype>
#include <cstdlib>
#include <functional>
#include <limits>
#include <map>
#include <set>
#include <unordered_map>
#include <unordered_set>

namespace yc::engine {

namespace {

bool Has(const model::Sheet& s, uint32_t r, uint32_t c) { return !s.IsEmptyCell(r, c); }

// next non-blank cell (excluding the start); false when there is none
bool NextNonEmpty(const model::Sheet& s, uint32_t r, uint32_t c, bool vertical, int dir, uint32_t* out) {
  const uint32_t limit = vertical ? s.row_limit : s.col_limit;
  int64_t i = vertical ? r : c;
  while (true) {
    i += dir;
    if (i < 0 || i >= int64_t{limit}) return false;
    const uint32_t rr = vertical ? static_cast<uint32_t>(i) : r, cc = vertical ? c : static_cast<uint32_t>(i);
    // the whole tile doesn't exist: jump straight to the tile boundary
    if (!s.values.GetCell(rr, cc) && !s.meta.GetCell(rr, cc)) {
      const uint32_t span = vertical ? model::kTileRows : model::kTileCols;
      const int64_t base = (i / span) * span;
      i = dir > 0 ? base + span - 1 : base;
      if (!s.has_used) return false;
      // past the used range there is nothing more to find
      if (vertical ? (dir > 0 ? i > s.used.r1 : i < s.used.r0) : (dir > 0 ? i > s.used.c1 : i < s.used.c0)) return false;
      continue;
    }
    if (Has(s, rr, cc)) {
      *out = static_cast<uint32_t>(i);
      return true;
    }
  }
}

}  // namespace

namespace {

uint32_t Jump(const model::Sheet& s, uint32_t r, uint32_t c, bool vertical, int dir, bool see_hidden) {
  const int64_t limit = vertical ? s.row_limit : s.col_limit;
  // hidden rows (columns) are passed over as if they weren't there, as in Excel: Ctrl+Down in a filtered list stops
  // at its last shown row, never on a hidden cell
  const model::DimIndex& lines = vertical ? *s.rows : *s.cols;
  struct Hidden {
    const model::DimIndex& lines;
    bool see;
    bool IsHidden(int64_t i) const { return !see && lines.IsHidden(static_cast<uint32_t>(i)); }
  } dims{lines, see_hidden};
  auto shown_from = [&](int64_t i) {  // i, or the next shown line past it in dir (out of range when none)
    while (i >= 0 && i < limit && dims.IsHidden(i)) i += dir;
    return i;
  };
  // a table's edge ends a block as an empty cell would: from inside, the walk stops at its last row or column, and from
  // outside it stops on the table's first cell it meets; its totals row is a part of its own, whose empty cells stop a
  // walk up or down (Excel 16, measured 2026-12-10: in a table A1:B3 with C1:C4 and A4:C4 filled, A1's End(xlToRight) is
  // B1 and End(xlDown) A3, C1's End(xlToLeft) B1, A4's End(xlUp) A3; Ctrl+Up from under an empty totals cell stops on
  // it; feature walks f9-33, f5-8 walked the filled cells as one block). A filled totals cell is part of the table's
  // block (Ctrl+Down from A2 goes on into A7's total under the data; key case 8312), and an empty one the walk starts
  // on is empty (from B7, Ctrl+Up goes to B6)
  auto part = [&](int64_t i) -> int64_t {
    const uint32_t rr = vertical ? static_cast<uint32_t>(i) : r, cc = vertical ? c : static_cast<uint32_t>(i);
    int64_t k = 0;
    for (const model::Table& t : *s.tables) {
      ++k;
      if (t.range.Contains(rr, cc)) return k;
    }
    return 0;
  };
  const bool tables = !s.tables->empty();
  const uint32_t cur = vertical ? r : c;
  // (an empty totals cell joins the block only walking up into it: down from the data the walk ends on the last data
  // row, Excel 16, measured by keys 2026-12-12; finder f17-25 stopped on the empty totals cell)
  auto totals_cell = [&](int64_t i) {
    if (!tables || !vertical || i == int64_t{cur} || dir > 0) return false;
    for (const model::Table& t : *s.tables) {
      if (t.totals && int64_t{t.range.r1} == i && t.range.c0 <= c && c <= t.range.c1) return true;
    }
    return false;
  };
  auto at = [&](int64_t i) {
    return (vertical ? Has(s, static_cast<uint32_t>(i), c) : Has(s, r, static_cast<uint32_t>(i))) || totals_cell(i);
  };
  // the last shown line in dir (the edge Ctrl+arrow stops at when nothing is found)
  int64_t edge = dir > 0 ? limit - 1 : 0;
  while (edge != cur && dims.IsHidden(edge)) edge -= dir;
  if (int64_t{cur} == edge) return cur;
  const int64_t next = shown_from(int64_t{cur} + dir);
  if (next < 0 || next >= limit) return cur;
  if (at(cur) && at(next)) {
    if (tables && part(next) != part(cur)) return static_cast<uint32_t>(next);  // across a table's edge: its first cell
    // walk to the last cell of the contiguous block
    int64_t i = next;
    while (true) {
      const int64_t n = shown_from(i + dir);
      if (n < 0 || n >= limit || !at(n) || (tables && part(n) != part(i))) break;
      i = n;
    }
    if (see_hidden && lines.IsHidden(static_cast<uint32_t>(i))) {
      // a block that ends in a hidden line: two lines on, then past hidden ones (Excel 16, measured by keys)
      i = std::clamp<int64_t>(i + 2 * dir, 0, limit - 1);
      while (i > 0 && i < limit - 1 && lines.IsHidden(static_cast<uint32_t>(i))) i += dir;
    }
    return static_cast<uint32_t>(i);
  }
  // down from a table's blank cells: not past the table's last row (Excel 16, measured by keys 2026-12-01: E4 of A1:E6
  // with E3:E6 blank goes to E6, not to the sheet's last row)
  if (vertical && dir > 0) {
    for (const model::Table& t : *s.tables) {
      if (!t.range.Contains(r, c) || r >= t.range.r1) continue;
      int64_t last = t.range.r1;
      while (last > r && dims.IsHidden(last)) --last;
      uint32_t found = 0;
      if (last > r && (!NextNonEmpty(s, r, c, true, 1, &found) || found > t.range.r1)) return static_cast<uint32_t>(last);
    }
  }
  // an empty totals cell between here and what the walk finds stops it there
  int64_t totals_stop = -1;
  if (tables && vertical) {
    for (const model::Table& t : *s.tables) {
      if (!t.totals || c < t.range.c0 || c > t.range.c1 || dims.IsHidden(t.range.r1)) continue;
      const int64_t tr = t.range.r1;
      if ((dir > 0 ? tr > int64_t{cur} : tr < int64_t{cur}) && (totals_stop < 0 || (dir > 0 ? tr < totals_stop : tr > totals_stop))) totals_stop = tr;
    }
  }
  uint32_t rr = r, cc = c, out;
  while (NextNonEmpty(s, rr, cc, vertical, dir, &out)) {
    if (totals_stop >= 0 && (dir > 0 ? int64_t{out} > totals_stop : int64_t{out} < totals_stop)) return static_cast<uint32_t>(totals_stop);
    if (see_hidden && lines.IsHidden(out)) {  // a value found in a hidden line: the line after it, hidden or not
      // (Excel 16, measured by keys 2026-12-15, key_diff seed 12101: every column hidden, End Left from F2 past 4 in E2
      // is D2; with D shown it was D as "the next shown line" too: 105 measured steps fit)
      return static_cast<uint32_t>(std::clamp<int64_t>(int64_t{out} + dir, 0, limit - 1));
    }
    if (!dims.IsHidden(out)) return out;
    // a table's last row is found though a filter hides it: Ctrl+Down from the last shown row of a table whose last two rows
    // are filtered out, and Ctrl+Up from under it, stop on it (Excel 16, measured by keys 2026-12-17, macro_diff seed 705;
    // a walk along shown cells still ends on the last shown one: A1's End(xlDown) over rows 2:4 and 6 hidden is A5)
    if (vertical && tables) {
      for (const model::Table& t : *s.tables) {
        if (t.range.r1 == out && t.range.c0 <= c && c <= t.range.c1) return out;
      }
    }
    (vertical ? rr : cc) = out;  // a value in a hidden row: look on past it
  }
  if (totals_stop >= 0) return static_cast<uint32_t>(totals_stop);
  return static_cast<uint32_t>(edge);
}

}  // namespace

uint32_t CtrlJump(const model::Sheet& s, uint32_t r, uint32_t c, bool vertical, int dir, bool see_hidden) {
  return Jump(s, r, c, vertical, dir, see_hidden);
}

namespace {

// A row or column next to the growing region, with the span already known to be empty: the region grows by one
// line per pass, so the same neighbour line is asked again and again with a span one cell longer each time.
// Scanning only the new cells keeps CurrentRegion linear in the region's area (it was quadratic in its height:
// minutes for 100k rows).
struct Strip {
  int64_t line = -2, lo = 0, hi = -1;
  template <class Probe>  // probe(from, to): whether a cell of the line from `from` to `to` holds something
  bool Has(int64_t ln, int64_t a, int64_t b, Probe probe) {
    if (ln != line) {
      line = ln;
      lo = a;
      hi = a - 1;
    }
    if (a < lo && probe(a, lo - 1)) return true;
    if (const int64_t from = std::max(hi + 1, a); from <= b && probe(from, b)) return true;
    lo = std::min(lo, a);
    hi = std::max(hi, b);
    return false;
  }
};

// The tiles of one band of rows that hold a value or a formula, between two columns: a row of the band asks them, not
// each of its cells. A region whose first row and last column are full (a table over a sheet used to its last cell,
// with a calculated column) is their product, 17 billion cells: asked one by one for each row the region grew by, the
// frame that looked for a typed cell's list never ended. Kept for the rows of the band that follow.
struct BandTiles {
  uint32_t band = UINT32_MAX, first = 0, last = 0;
  std::vector<std::pair<uint32_t, const model::ValueTile*>> values;
  std::vector<std::pair<uint32_t, const model::MetaTile*>> formulas;

  bool RowHolds(const model::Sheet& s, uint32_t row, uint32_t c0, uint32_t c1) {
    const uint32_t rt = row / model::kTileRows, ct0 = c0 / model::kTileCols, ct1 = c1 / model::kTileCols;
    if (rt != band || ct0 != first || ct1 != last) {
      band = rt, first = ct0, last = ct1;
      values.clear();
      formulas.clear();
      s.values.ForEachInBand(rt, ct0, ct1, [&](uint32_t ct, const model::ValueTile& t) {
        if (t.count) values.emplace_back(ct, &t);
      });
      s.meta.ForEachInBand(rt, ct0, ct1, [&](uint32_t ct, const model::MetaTile& t) {
        if (t.formula_count) formulas.emplace_back(ct, &t);
      });
    }
    for (const auto& [ct, t] : values) {
      const uint32_t a = std::max(c0, ct * model::kTileCols), b = std::min(c1, ct * model::kTileCols + model::kTileCols - 1);
      for (uint32_t c = a; c <= b; ++c) {
        if (t->Occupied(model::TileIndex(row, c))) return true;
      }
    }
    for (const auto& [ct, t] : formulas) {
      const uint32_t a = std::max(c0, ct * model::kTileCols), b = std::min(c1, ct * model::kTileCols + model::kTileCols - 1);
      for (uint32_t c = a; c <= b; ++c) {
        if (t->formula[model::TileIndex(row, c)]) return true;
      }
    }
    return false;
  }
};

// and down a column: the tiles under each other that are there
bool ColumnHolds(const model::Sheet& s, uint32_t col, uint32_t r0, uint32_t r1) {
  const uint32_t ct = col / model::kTileCols;
  for (uint32_t rt = r0 / model::kTileRows; rt <= r1 / model::kTileRows; ++rt) {
    const uint32_t a = std::max(r0, rt * model::kTileRows), b = std::min(r1, rt * model::kTileRows + model::kTileRows - 1);
    if (const model::ValueTile* t = s.values.Get(rt, ct); t && t->count) {
      for (uint32_t r = a; r <= b; ++r) {
        if (t->Occupied(model::TileIndex(r, col))) return true;
      }
    }
    if (const model::MetaTile* t = s.meta.Get(rt, ct); t && t->formula_count) {
      for (uint32_t r = a; r <= b; ++r) {
        if (t->formula[model::TileIndex(r, col)]) return true;
      }
    }
  }
  return false;
}

}  // namespace

core::Rect CurrentRegion(const model::Sheet& sh, uint32_t r, uint32_t c) {
  core::Rect a = core::Rect::Cell(r, c);
  if (!sh.has_used) return a;
  const core::Rect& used = sh.used;  // nothing outside it has data
  // a merged cell that holds something holds it over all its cells (Excel 16, measured 2026-12-03: A10:B10 merged with b
  // over a in A11 is the region A10:B11, B2:D2 merged beside E3 is B2:E3; an empty merged cell is no data). Taken cell by
  // cell, Sort from a merged cell cut every merge of its list in two (macro_diff seed 404)
  std::vector<core::Rect> held;
  for (const core::Rect& m : *sh.merges) {
    if (!m.IsCell() && !sh.IsEmptyCell(m.r0, m.c0)) held.push_back(m);
  }
  // by their first row, with the furthest last row so far: a cell asks only the merges that can reach its row (Merge
  // Across over the whole sheet makes one a row)
  std::sort(held.begin(), held.end(), [](const core::Rect& x, const core::Rect& y) { return x.r0 < y.r0; });
  std::vector<uint32_t> reach(held.size());
  for (size_t i = 0; i < held.size(); ++i) reach[i] = std::max(held[i].r1, i ? reach[i - 1] : 0u);
  // a merged cell that holds something meets the cells
  auto merged = [&](uint32_t r0, uint32_t r1, uint32_t c0, uint32_t c1) {
    size_t i = static_cast<size_t>(std::upper_bound(held.begin(), held.end(), r1, [](uint32_t v, const core::Rect& m) { return v < m.r0; }) - held.begin());
    while (i-- > 0 && reach[i] >= r0) {
      if (held[i].r1 >= r0 && held[i].c0 <= c1 && held[i].c1 >= c0) return true;
    }
    return false;
  };
  Strip top, bottom, left, right;
  BandTiles top_tiles, bottom_tiles;
  auto row_has = [&](Strip& st, BandTiles& tiles, int64_t rr, uint32_t c0, uint32_t c1) {
    if (rr < 0 || rr >= sh.row_limit || rr < used.r0 || rr > used.r1) return false;
    const uint32_t row = static_cast<uint32_t>(rr);
    return st.Has(rr, std::max<int64_t>(c0, used.c0), std::min<int64_t>(c1, used.c1), [&](int64_t from, int64_t to) {
      const uint32_t a = static_cast<uint32_t>(from), b = static_cast<uint32_t>(to);
      return tiles.RowHolds(sh, row, a, b) || merged(row, row, a, b);
    });
  };
  auto col_has = [&](Strip& st, int64_t cc, uint32_t r0, uint32_t r1) {
    if (cc < 0 || cc >= sh.col_limit || cc < used.c0 || cc > used.c1) return false;
    const uint32_t col = static_cast<uint32_t>(cc);
    return st.Has(cc, std::max<int64_t>(r0, used.r0), std::min<int64_t>(r1, used.r1), [&](int64_t from, int64_t to) {
      const uint32_t a = static_cast<uint32_t>(from), b = static_cast<uint32_t>(to);
      return ColumnHolds(sh, col, a, b) || merged(a, b, col, col);
    });
  };
  // a cell inside such a merged cell starts from all of it
  for (const core::Rect& m : held) {
    if (m.Contains(r, c)) a = m;
  }
  while (true) {
    bool grew = false;
    const uint32_t c0 = a.c0 ? a.c0 - 1 : 0, c1 = std::min(a.c1 + 1, sh.col_limit - 1);
    const uint32_t r0 = a.r0 ? a.r0 - 1 : 0, r1 = std::min(a.r1 + 1, sh.row_limit - 1);
    if (a.r0 > 0 && row_has(top, top_tiles, int64_t{a.r0} - 1, c0, c1)) {
      --a.r0;
      grew = true;
    }
    if (row_has(bottom, bottom_tiles, int64_t{a.r1} + 1, c0, c1)) {
      ++a.r1;
      grew = true;
    }
    if (a.c0 > 0 && col_has(left, int64_t{a.c0} - 1, r0, r1)) {
      --a.c0;
      grew = true;
    }
    if (col_has(right, int64_t{a.c1} + 1, r0, r1)) {
      ++a.c1;
      grew = true;
    }
    if (!grew) break;
  }
  return a;
}

namespace {

// The header row a filter from one cell guesses: its first row, unless the second row holds what the first does and
// has a number over something else in the third, when the second row is the header and the first is left out (Excel 16,
// measured 2026-12-21, macro_diff seed 803, 30 layouts by the object model and keys: a, 1 / b, 2 / c, x / d, 4 filters
// from row 2; a, 1 / b, x / ... and a, 1 / b, 2 / c, 3 / d, x from row 1). The first two rows hold the same when every
// column has the same kind (number, text, logical, error) and is a formula in both or in neither (4 over =C7 leaves the
// header in row 1, key case 14704); a blank matches anything, and text over a number in the third row moves nothing (ab
// over 1000, key case 7906). Cells given as a range are filtered from their first row
core::Rect GuessFilterHeader(const model::Sheet& sh, core::Rect a) {
  if (a.r1 < a.r0 + 2) return a;
  auto kind = [&](uint32_t rr, uint32_t cc) {
    const core::Value& v = sh.GetValue(rr, cc);
    if (v.IsEmpty() || v.type() == core::VType::Pending) return 0;
    if (v.IsString()) return 2;
    if (v.type() == core::VType::Bool) return 3;
    if (v.type() == core::VType::Error) return 4;
    return 1;
  };
  for (uint32_t cc = a.c0; cc <= a.c1; ++cc) {
    const int x = kind(a.r0, cc), y = kind(a.r0 + 1, cc);
    const bool fx = sh.GetFormula(a.r0, cc) != 0, fy = sh.GetFormula(a.r0 + 1, cc) != 0;  // (a formula not calculated yet: no blank)
    if ((x || fx) && (y || fy) && (x != y || fx != fy)) return a;
  }
  for (uint32_t cc = a.c0; cc <= a.c1; ++cc) {
    const int y = kind(a.r0 + 1, cc), z = kind(a.r0 + 2, cc);
    if (y == 1 && z && z != 1) {
      ++a.r0;
      return a;
    }
  }
  return a;
}

}  // namespace

bool AnyCellShows(const model::Sheet& s, core::Rect r, const std::function<bool(uint32_t)>& pred) {
  r.r1 = std::min(r.r1, s.row_limit - 1);
  r.c1 = std::min(r.c1, s.col_limit - 1);
  if (r.r0 > r.r1 || r.c0 > r.c1) return false;
  std::unordered_map<uint32_t, bool> memo;
  auto ask = [&](uint32_t style) {
    const auto [it, fresh] = memo.try_emplace(style, false);
    if (fresh) it->second = pred(style);
    return it->second;
  };
  // the cells with a style of their own, counted along each row and, in the rows without one, down each column
  std::vector<char> styled_row(r.Rows(), 0);
  uint32_t styled_rows = 0;
  for (const auto& [row, st] : *s.row_styles) {
    if (row < r.r0 || row > r.r1) continue;
    styled_row[row - r.r0] = 1;
    ++styled_rows;
  }
  std::vector<uint32_t> in_row(r.Rows(), 0), in_col(r.Cols(), 0);
  bool any = false;
  ForEachCellInTiles(s.meta, r, [&](const model::MetaTile& t) { return !any && t.style_count > 0; },
                     [&](uint32_t row, uint32_t c, const model::MetaTile& t, uint32_t i) {
                       if (!t.style[i] || any) return;
                       any = ask(t.style[i]);
                       if (styled_row[row - r.r0]) ++in_row[row - r.r0];
                       else ++in_col[c - r.c0];
                     });
  if (any) return true;
  for (const auto& [row, st] : *s.row_styles) {
    if (row >= r.r0 && row <= r.r1 && in_row[row - r.r0] < r.Cols() && ask(st)) return true;
  }
  const uint32_t plain = static_cast<uint32_t>(r.Rows()) - styled_rows;
  for (uint32_t c = r.c0; c <= r.c1; ++c) {
    if (in_col[c - r.c0] >= plain) continue;
    const auto it = s.col_styles->find(c);
    if (ask(it == s.col_styles->end() ? 0 : it->second)) return true;
  }
  return false;
}

core::Rect FilterListAround(const model::StyleTable& styles, const model::Sheet& sh, uint32_t r, uint32_t c) {
  return GuessFilterHeader(sh, FilterListAroundCell(styles, sh, r, c));
}

core::Rect FilterListAroundCell(const model::StyleTable& styles, const model::Sheet& sh, uint32_t r, uint32_t c) {
  core::Rect a = ListRegion(styles, sh, r, c);
  bool cut = false;
  for (const model::Table& t : *sh.tables) {
    if (t.range.Contains(r, c) || !t.range.Intersects(a)) continue;
    if (t.range.c1 < c) a.c0 = std::max(a.c0, t.range.c1 + 1), cut = true;
    else if (t.range.c0 > c) a.c1 = std::min(a.c1, t.range.c0 - 1), cut = true;
  }
  if (!cut || a.c0 > a.c1) return a;
  // ... and its rows those its columns hold something in (D1:F6 beside a table A:C shifted a row down to row 7)
  uint32_t r0 = UINT32_MAX, r1 = 0;
  ForEachCellInTiles(sh.values, a, [&](uint32_t rr, uint32_t, const model::ValueTile& tile, uint32_t idx) {
    if (tile.Occupied(idx)) r0 = std::min(r0, rr), r1 = std::max(r1, rr);
  });
  ForEachCellInTiles(sh.meta, a, [&](uint32_t rr, uint32_t, const model::MetaTile& tile, uint32_t idx) {
    if (tile.formula[idx]) r0 = std::min(r0, rr), r1 = std::max(r1, rr);
  });
  for (const core::Rect& m : *sh.merges) {  // a merged cell that holds something, over all its rows (as in ListRegion)
    if (m.IsCell() || !a.Intersects(m) || sh.IsEmptyCell(m.r0, m.c0)) continue;
    r0 = std::min(r0, std::max(m.r0, a.r0)), r1 = std::max(r1, std::min(m.r1, a.r1));
  }
  if (r0 <= r1) a.r0 = std::min(r0, r), a.r1 = std::max(r1, r);
  return a;
}

core::Rect ListRegion(const model::StyleTable& styles, const model::Sheet& sh, uint32_t r, uint32_t c) {
  const core::Rect a = CurrentRegion(sh, r, c);
  // a blank cell with a fill or a border is part of the list, its row and column kept (Excel 16, measured 2026-12-05,
  // macro_diff seed 461: Sort with Header:=xlYes from a red A1 over a list in A2:C7 takes row 1 as the header); bold, a
  // number format, an alignment, a font size, Locked or Borders = xlNone don't make it so (measured 2026-12-06,
  // macro_diff seed 483: Sort with Key1:=A1 from such an A1 beside B1:D6 raises, the key being outside the list)
  if (!sh.IsEmptyCell(r, c)) return a;
  if (const uint32_t id = sh.GetStyle(r, c); id != 0) {
    const model::Style& st = styles.Get(id);
    if (st.HasFill()) return a;
    for (int e = model::kLeft; e <= model::kBottom; ++e) {
      if (st.border[e].style != model::LineStyle::None) return a;
    }
  }
  core::Rect box{UINT32_MAX, UINT32_MAX, 0, 0};
  auto add = [&](uint32_t rr, uint32_t cc) { box = core::Rect{std::min(box.r0, rr), std::min(box.c0, cc), std::max(box.r1, rr), std::max(box.c1, cc)}; };
  ForEachCellInTiles(sh.values, a, [&](uint32_t rr, uint32_t cc, const model::ValueTile& t, uint32_t i) {
    if (t.Occupied(i)) add(rr, cc);
  });
  ForEachCellInTiles(sh.meta, a, [&](uint32_t rr, uint32_t cc, const model::MetaTile& t, uint32_t i) {
    if (t.formula[i]) add(rr, cc);
  });
  // a merged cell that holds something holds it over all its cells, as in CurrentRegion: C2:F3 merged over a list in
  // A1:E6 makes Range("A1").AutoFilter's list A1:F6 from an emptied A1 (Excel 16, measured; macro_diff seed 715)
  for (const core::Rect& m : *sh.merges) {
    if (m.IsCell() || !a.Intersects(m) || sh.IsEmptyCell(m.r0, m.c0)) continue;
    add(std::max(m.r0, a.r0), std::max(m.c0, a.c0));
    add(std::min(m.r1, a.r1), std::min(m.c1, a.c1));
  }
  return box.r0 == UINT32_MAX ? core::Rect::Cell(r, c) : box;
}

bool HasStructuredRef(std::string_view v) {
  if (v.find('[') == std::string_view::npos) return false;
  if (!v.empty() && v.front() == '=') v.remove_prefix(1);
  const formula::ParseResult pr = formula::Parse(v, core::CellPos{0, 0}, nullptr);
  if (!pr.ok) return false;
  bool found = false;
  std::function<void(const formula::Node&)> walk = [&](const formula::Node& n) {
    if (n.kind == formula::NK::StructRef) found = true;
    for (const auto& k : n.kids) walk(k);
  };
  walk(pr.root);
  return found;
}

bool Has3DRef(std::string_view v, const formula::SheetResolver* sheets) {
  if (v.find(':') == std::string_view::npos || v.find('!') == std::string_view::npos) return false;
  if (!v.empty() && v.front() == '=') v.remove_prefix(1);
  const formula::ParseResult pr = formula::Parse(v, core::CellPos{0, 0}, sheets);
  if (!pr.ok) return false;
  bool found = false;
  std::function<void(const formula::Node&)> walk = [&](const formula::Node& n) {
    if (n.kind == formula::NK::Ref && n.ref.sheet2 != -1) found = true;
    for (const auto& k : n.kids) walk(k);
  };
  walk(pr.root);
  return found;
}

std::string AutoLinkAddress(std::string_view t) {
  if (t.empty() || t.size() > 2000 || t.find_first_of(" \t\r\n") != std::string_view::npos) return {};
  // a formula is no address: =[@Qty], pointed at in a table, became a mail link (key_diff seed 7910)
  if (formula::LooksLikeFormula(t)) return {};
  std::string low(t);
  for (char& ch : low) ch = static_cast<char>(std::tolower(static_cast<unsigned char>(ch)));
  auto starts = [&](std::string_view p) { return low.size() > p.size() && low.compare(0, p.size(), p) == 0; };
  for (std::string_view scheme : {"http://", "https://", "ftp://"}) {
    if (!starts(scheme)) continue;
    const std::string_view rest = t.substr(scheme.size());
    return std::string(t) + (rest.find('/') == std::string_view::npos ? "/" : "");
  }
  if (starts("www.")) return "http://" + std::string(t) + (t.find('/') == std::string_view::npos ? "/" : "");
  if (starts("mailto:")) return std::string(t);
  const size_t at = t.find('@');
  if (at != std::string_view::npos && at > 0 && at + 1 < t.size() && t.find('@', at + 1) == std::string_view::npos) return "mailto:" + std::string(t);
  return {};
}

namespace {
// the line a cell shows on an edge: its own, else the facing edge of the cell beside it (a line between two cells is kept
// on either)
model::LineStyle ShownEdge(const model::StyleTable& styles, const model::Sheet& s, uint32_t rr, uint32_t cc, int e) {
  const model::LineStyle own = styles.Get(s.GetStyle(rr, cc)).border[e].style;
  if (own != model::LineStyle::None) return own;
  if (e == model::kTop && rr > 0) return styles.Get(s.GetStyle(rr - 1, cc)).border[model::kBottom].style;
  if (e == model::kBottom && rr + 1 < s.row_limit) return styles.Get(s.GetStyle(rr + 1, cc)).border[model::kTop].style;
  if (e == model::kLeft && cc > 0) return styles.Get(s.GetStyle(rr, cc - 1)).border[model::kRight].style;
  if (e == model::kRight && cc + 1 < core::kMaxCols) return styles.Get(s.GetStyle(rr, cc + 1)).border[model::kLeft].style;
  return model::LineStyle::None;
}
}  // namespace

bool GuessHeaderRow(const model::StyleTable& styles, const model::Sheet& s, const core::Rect& r, uint32_t depth) {
  if (r.r1 <= r.r0) return false;
  const uint32_t c1 = std::min<uint32_t>(r.c1, r.c0 + 16383), last = std::min<uint32_t>(r.r1, r.r0 + depth - 1);
  auto filled = [&](uint32_t rr, uint32_t cc) { return s.GetFormula(rr, cc) != 0 || !s.GetValue(rr, cc).IsEmpty(); };
  // what a cell holds: text, a number of one number format (a date, a percent and 10 are three kinds), a logical or an
  // error; a formula counts by its value
  auto same = [&](uint32_t ra, uint32_t rb, uint32_t cc) {
    const core::Value &a = s.GetValue(ra, cc), &b = s.GetValue(rb, cc);
    if (a.IsNumber() && b.IsNumber()) return styles.NumberFormat(styles.Get(s.GetStyle(ra, cc))) == styles.NumberFormat(styles.Get(s.GetStyle(rb, cc)));
    return a.IsString() == b.IsString() && a.IsNumber() == b.IsNumber() && a.IsBool() == b.IsBool() && a.IsError() == b.IsError();
  };
  auto capitals = [&](uint32_t rr, uint32_t cc) {
    const core::Value& v = s.GetValue(rr, cc);
    if (!v.IsString()) return false;
    bool any = false;
    for (const char ch : v.str()) {
      if ((ch >= 'a' && ch <= 'z') || static_cast<unsigned char>(ch) >= 0x80) return false;
      any = any || (ch >= 'A' && ch <= 'Z');
    }
    return any;
  };
  auto has_letter = [&](uint32_t rr, uint32_t cc) {
    const core::Value& v = s.GetValue(rr, cc);
    if (!v.IsString()) return false;
    for (const char ch : v.str()) {
      if ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z') || static_cast<unsigned char>(ch) >= 0x80) return true;
    }
    return false;
  };
  // a blank inside a row: between its first and last column
  auto inner_blank = [&](uint32_t rr) {
    for (uint32_t c = r.c0 + 1; c < c1; ++c) {
      if (!filled(rr, c)) return true;
    }
    return false;
  };
  // Excel 16's rule, measured 2026-12-01 (3,422 blocks, every one): only the first three rows (a sort's two) count, up to one with a
  // blank inside; a first row with a blank inside is passed over; a column's blank second cell leaves the column out;
  // a column whose cells there aren't of one kind makes the first row a header
  uint32_t start = r.r0, end = r.r0;
  if (inner_blank(start)) {
    ++start;
    if (inner_blank(start)) return false;
  }
  for (end = start; end < last; ++end) {
    if (end > start && inner_blank(end)) break;
  }
  for (uint32_t c = r.c0; c <= c1; ++c) {
    if (start == r.r0 && !filled(r.r0 + 1, c)) continue;
    uint32_t first = UINT32_MAX, prev = UINT32_MAX;
    for (uint32_t rr = start; rr <= end; ++rr) {
      if (!filled(rr, c)) continue;
      if (first == UINT32_MAX) first = rr;
      else if (!same(first, rr, c)) return true;
      // a text in capitals over one that isn't (TOTAL over Mon; measured on 361 pairs); a text without letters (the
      // text 10) is neither (AAPL over '10 makes no header: Excel 16, measured by data_diff seed 902)
      else if (capitals(prev, c) && !capitals(rr, c) && has_letter(rr, c)) return true;
      prev = rr;
    }
    if (start != r.r0 || !filled(r.r0, c)) continue;
    const model::Style& a = styles.Get(s.GetStyle(r.r0, c));
    const model::Style& b = styles.Get(s.GetStyle(r.r0 + 1, c));
    if (a.bold != b.bold || a.italic != b.italic || a.underline != b.underline || a.fill_color != b.fill_color || a.font_color != b.font_color) return true;
    // the rest of a first row's look sets it apart too: its font name and size, alignment, wrap, strikethrough, the Text
    // format and its lines (a bottom border, thick or double, a top border on the second row, a box around it, inside
    // horizontal lines over every row), not lines or a fill the rows all share (Excel 16, measured 2026-12-10 by Sort,
    // Create Table and Remove Duplicates with xlGuess; feature walk f3-14 took such a header for data)
    if (styles.FontName(a) != styles.FontName(b) || styles.FontSize(a) != styles.FontSize(b) || a.halign != b.halign || a.wrap != b.wrap ||
        a.strike != b.strike || (styles.NumberFormat(a) == "@") != (styles.NumberFormat(b) == "@")) {
      return true;
    }
    for (const int e : {model::kLeft, model::kTop, model::kRight, model::kBottom}) {
      if (ShownEdge(styles, s, r.r0, c, e) != ShownEdge(styles, s, r.r0 + 1, c, e)) return true;
    }
  }
  return false;
}

// Create Table's proposal leaves out a last row of totals: a cell there whose formula is one function of cells above
// it in its own column (Excel 16, measured by Ctrl+T 2026-11-29 under data in B2:B6: =SUM(B2:B6), =AVERAGE(B2:B6),
// =SUBTOTAL(9,B2:B6), =COUNT(B2:B6), =SUM(B2), =SUM(B1:B6) and =SUM(B2:B3,B5) in B7 leave row 7 out, wherever the
// active cell is; =B2*2, =B2+B3, =MAX(B2:B6)+1, =SUM(C2:C6), =SUM(H1:H3), a number or a text keep it, and so does a
// row after it). YCGrid proposed the whole region and the totals row became a data row of the table. ListObjects.Add
// without a Source leaves it out too (Excel 16, measured 2026-12-10; feature walks f8-31, f9-31)
bool LastRowIsTotals(const model::Workbook& wb, uint32_t sheet, const model::Sheet& sh, const core::Rect& r) {
  if (r.Rows() < 3) return false;
  const uint32_t last = r.r1;
  for (uint32_t c = r.c0; c <= r.c1 && c - r.c0 < 16384; ++c) {
    if (!sh.GetFormula(last, c)) continue;
    const std::string text = engine::FormulaTextOf(wb, sheet, last, c);
    formula::ParseResult pr = formula::Parse(std::string_view(text).substr(!text.empty() && text[0] == '=' ? 1 : 0), core::CellPos{last, c}, nullptr);
    if (!pr.ok || pr.root.kind != formula::NK::Func) continue;
    bool any = false, above = true;
    formula::ForEachRef(pr.root, [&](formula::RefSpec& ref) {
      any = true;
      if (ref.sheet != -1 || ref.sheet2 != -1 || ref.bad || ref.whole_cols || ref.whole_rows || ref.spill) {
        above = false;
        return;
      }
      const int64_t c0 = ref.c0.Resolve(c), c1 = ref.is_range ? ref.c1.Resolve(c) : c0;
      const int64_t r0 = ref.r0.Resolve(last), r1 = ref.is_range ? ref.r1.Resolve(last) : r0;
      if (c0 != c || c1 != c || std::max(r0, r1) >= int64_t{last}) above = false;
    });
    if (any && above) return true;
  }
  return false;
}

bool UsedArea(const model::Sheet& s, core::Rect* out, bool records) {
  bool any = false;
  core::Rect r;
  auto add = [&](const core::Rect& x) {
    r = any ? r.Union(x) : x;
    any = true;
  };
  // a tile inside what is known already says nothing new
  auto tile = [&](uint32_t tr, uint32_t tc, auto holds) {
    const uint32_t r0 = tr * model::kTileRows, c0 = tc * model::kTileCols;
    const core::Rect all{r0, c0, r0 + model::kTileRows - 1, c0 + model::kTileCols - 1};
    if (any && r.Contains(all)) return;
    for (uint32_t c = 0; c < model::kTileCols; ++c) {
      for (uint32_t k = 0; k < model::kTileRows; ++k) {
        if (holds(model::TileIndex(k, c))) add(core::Rect::Cell(r0 + k, c0 + c));
      }
    }
  };
  // (an emptied tile is skipped as the meta's are: a column filled down whole and cleared left one in each row band,
  // 16 million empty cells read at every UsedRange)
  s.values.ForEach([&](uint32_t tr, uint32_t tc, const model::ValueTile& t) {
    if (t.count) tile(tr, tc, [&](uint32_t i) { return t.Occupied(i); });
  });
  s.meta.ForEach([&](uint32_t tr, uint32_t tc, const model::MetaTile& t) {
    if (t.formula_count || t.style_count) tile(tr, tc, [&](uint32_t i) { return t.formula[i] != 0 || t.style[i] != 0; });
  });
  for (const auto& [k, n] : *s.notes) add(core::Rect::Cell(static_cast<uint32_t>(k >> 16), static_cast<uint32_t>(k & 0xFFFF)));
  // merged whole columns are used in their first row only, merged whole rows in their first column: F:G merged beside
  // A1:E6 makes UsedRange A1:G6, 8:9 merged A1:E9 (Excel 16, measured 2026-12-08, macro_diff seeds 536 and 539; taken
  // whole, the blanks of the used range walked a million rows, and left out, F:G's columns weren't used)
  for (const core::Rect& m : *s.merges) {
    core::Rect u = m;
    if (m.r0 == 0 && int64_t{m.r1} + 1 >= s.row_limit) u.r1 = u.r0;
    if (m.c0 == 0 && int64_t{m.c1} + 1 >= s.col_limit) u.c1 = u.c0;
    add(u);
  }
  if (records && s.has_fill_record) add(s.fill_record);
  // rows of a height of their own (hidden ones too) are used, on a sheet without cells column A of them (Excel 16,
  // measured 2026-12-06: Rows("3:4").Hidden = True or .RowHeight = 30 on an empty sheet makes UsedRange A3:A4)
  // a sheet without cells: its lines with a style of their own are used, rows in column A, columns in row 1 (Excel 16,
  // measured 2026-12-20: Rows(8) bold makes UsedRange A8, Columns("F") F1; key_diff seed 17001 read none and Ctrl+End
  // stayed on A1)
  if (!any) {
    if (const int64_t lr = model::Sheet::LastStyledLine(*s.row_styles, s.row_limit, false); lr >= 0) {
      add(core::Rect{std::min(s.row_styles->begin()->first, static_cast<uint32_t>(lr)), 0, static_cast<uint32_t>(lr), 0});
    }
    if (const int64_t lc = model::Sheet::LastStyledLine(*s.col_styles, s.col_limit, false); lc >= 0) {
      add(core::Rect{0, std::min(s.col_styles->begin()->first, static_cast<uint32_t>(lc)), 0, static_cast<uint32_t>(lc)});
    }
  }
  int64_t sized0 = -1, sized1 = -1;
  const bool sized = model::Sheet::SizedLines(*s.rows, s.row_limit, false, &sized0, &sized1);
  if (sized && !any) add(core::Rect{static_cast<uint32_t>(sized0), 0, static_cast<uint32_t>(sized1), 0});
  if (any) {
    int64_t last = r.r1;
    last = std::max(last, model::Sheet::LastStyledLine(*s.row_styles, s.row_limit, false));
    if (sized) last = std::max(last, sized1);
    r.r1 = static_cast<uint32_t>(std::min<int64_t>(last, s.row_limit - 1));
    // above the cells too: row 1 hidden or 30 points high over A2:D3 makes it A1:D3 (Excel 16, measured 2026-12-10,
    // macro_diff seed 573); only rows under them counted
    if (sized && sized0 < static_cast<int64_t>(r.r0)) r.r0 = static_cast<uint32_t>(sized0);
    // (a column styled Normal counts too: Columns("E:F").Font.Bold = False under A1:B2 makes it A1:F2, measured)
    if (const int64_t lc = model::Sheet::LastStyledLine(*s.col_styles, s.col_limit, false); lc >= 0) {
      r.c1 = std::max(r.c1, static_cast<uint32_t>(lc));
    }
  }
  *out = r;
  return any;
}

bool SearchCorner(const model::Sheet& s, core::CellPos* out) {
  bool any = s.has_used;
  core::CellPos p = any ? core::CellPos{s.used.r1, s.used.c1} : core::CellPos{0, 0};
  if (s.outline_last_row >= 0) p.row = std::max(p.row, static_cast<uint32_t>(s.outline_last_row)), any = true;
  if (s.outline_last_col >= 0) p.col = std::max(p.col, static_cast<uint32_t>(s.outline_last_col)), any = true;
  *out = p;
  return any;
}

AreaLookup::AreaLookup(const std::vector<core::Rect>& areas) : areas_(&areas) {
  if (areas.size() <= 16) return;
  if (!std::is_sorted(areas.begin(), areas.end(), [](const core::Rect& a, const core::Rect& b) { return a.r0 < b.r0; })) {
    by_row_.resize(areas.size());
    for (uint32_t i = 0; i < by_row_.size(); ++i) by_row_[i] = i;
    std::sort(by_row_.begin(), by_row_.end(), [&](uint32_t a, uint32_t b) { return areas[a].r0 < areas[b].r0; });
  }
  reach_.resize(areas.size());
  uint32_t deepest = 0;
  for (size_t k = 0; k < reach_.size(); ++k) reach_[k] = deepest = std::max(deepest, areas[by_row_.empty() ? k : by_row_[k]].r1);
}

bool AreaLookup::Contains(uint32_t r, uint32_t c) const {
  if (!areas_) return false;
  const std::vector<core::Rect>& areas = *areas_;
  if (reach_.empty()) {
    for (const core::Rect& a : areas) {
      if (a.Contains(r, c)) return true;
    }
    return false;
  }
  const auto at = [&](size_t k) -> const core::Rect& { return areas[by_row_.empty() ? k : by_row_[k]]; };
  size_t lo = 0, hi = areas.size();  // the areas that begin at or above the row: [0, lo)
  while (lo < hi) {
    const size_t mid = (lo + hi) / 2;
    if (at(mid).r0 <= r) lo = mid + 1;
    else hi = mid;
  }
  while (lo-- > 0 && reach_[lo] >= r) {
    if (at(lo).Contains(r, c)) return true;
  }
  return false;
}

bool AreaLookup::Holds(const core::Rect& cells) const {
  if (!areas_) return false;
  const std::vector<core::Rect>& areas = *areas_;
  if (reach_.empty()) return std::any_of(areas.begin(), areas.end(), [&](const core::Rect& a) { return a.Contains(cells); });
  const auto at = [&](size_t k) -> const core::Rect& { return areas[by_row_.empty() ? k : by_row_[k]]; };
  size_t lo = 0, hi = areas.size();  // the areas that begin at or above its first row: [0, lo)
  while (lo < hi) {
    const size_t mid = (lo + hi) / 2;
    if (at(mid).r0 <= cells.r0) lo = mid + 1;
    else hi = mid;
  }
  while (lo-- > 0 && reach_[lo] >= cells.r1) {
    if (at(lo).Contains(cells)) return true;
  }
  return false;
}

bool AreaLookup::Meets(const core::Rect& cells) const {
  if (!areas_) return false;
  const std::vector<core::Rect>& areas = *areas_;
  if (reach_.empty()) return std::any_of(areas.begin(), areas.end(), [&](const core::Rect& a) { return a.Intersects(cells); });
  const auto at = [&](size_t k) -> const core::Rect& { return areas[by_row_.empty() ? k : by_row_[k]]; };
  size_t lo = 0, hi = areas.size();  // the areas that begin at or above its last row: [0, lo)
  while (lo < hi) {
    const size_t mid = (lo + hi) / 2;
    if (at(mid).r0 <= cells.r1) lo = mid + 1;
    else hi = mid;
  }
  while (lo-- > 0 && reach_[lo] >= cells.r0) {
    if (at(lo).Intersects(cells)) return true;
  }
  return false;
}

core::Rect CutToUsed(const model::Sheet& s, core::Rect r) {
  if (!s.has_used) return core::Rect{r.r0, r.c0, r.r0, r.c0};
  r.r1 = std::max(r.r0, std::min(r.r1, s.used.r1));
  r.c1 = std::max(r.c0, std::min(r.c1, s.used.c1));
  if (r.Count() <= 100'000) return r;
  uint64_t room = 0;  // the cells its tiles that hold something have
  ForEachTileInRect(s.values, r, [&](uint32_t, uint32_t, const model::ValueTile& t) { room += t.count ? model::kTileCells : 0; });
  ForEachTileInRect(s.meta, r, [&](uint32_t, uint32_t, const model::MetaTile& t) { room += t.formula_count || t.style_count ? model::kTileCells : 0; });
  if (room * 4 >= r.Count()) return r;
  uint32_t r1 = r.r0, c1 = r.c0;
  ForEachCellInTiles(s.values, r, [](const model::ValueTile& t) { return t.count != 0; }, [&](uint32_t row, uint32_t col, const model::ValueTile& t, uint32_t idx) {
    if (t.Occupied(idx)) r1 = std::max(r1, row), c1 = std::max(c1, col);
  });
  ForEachCellInTiles(s.meta, r, [](const model::MetaTile& t) { return t.formula_count != 0 || t.style_count != 0; },
                     [&](uint32_t row, uint32_t col, const model::MetaTile& t, uint32_t idx) {
                       if (t.formula[idx] || t.style[idx]) r1 = std::max(r1, row), c1 = std::max(c1, col);
                     });
  for (const core::Rect& m : *s.merges) {
    if (m.Intersects(r)) r1 = std::max(r1, std::min(m.r1, r.r1)), c1 = std::max(c1, std::min(m.c1, r.c1));
  }
  // formatted rows are used as far as the data goes across, as the used range has them (Sheet::ComputeUsedRange)
  if (const int64_t last = model::Sheet::LastStyledLine(*s.row_styles, s.row_limit, true); last >= static_cast<int64_t>(r.r0)) {
    r1 = std::max(r1, static_cast<uint32_t>(std::min<int64_t>(last, r.r1)));
  }
  r.r1 = r1;
  r.c1 = c1;
  return r;
}

core::CellPos LastCell(const model::Sheet& s) {
  core::CellPos p{0, 0};
  if (s.has_used) p = core::CellPos{s.used.r1, s.used.c1};
  // and the lines with a style of their own, as the used range (`UsedArea`): 7 in A1 and column B underlined, then
  // Ctrl+End goes to B1 (Excel 16, measured by keys 2026-12-08, key_diff seed 7956); on an empty sheet too: row 8
  // struck through takes it to A8, column F to F1 (measured 2026-12-20, key_diff seed 17001)
  if (const int64_t lr = model::Sheet::LastStyledLine(*s.row_styles, s.row_limit, false); lr > static_cast<int64_t>(p.row)) {
    p.row = static_cast<uint32_t>(lr);
  }
  if (const int64_t lc = model::Sheet::LastStyledLine(*s.col_styles, s.col_limit, false); lc > static_cast<int64_t>(p.col)) {
    p.col = static_cast<uint32_t>(lc);
  }
  // Ctrl+End and Ctrl+Shift+End go as far as the last hidden column, though the used range doesn't (Excel 16, measured
  // 2026-12-06 by keys, key_diff seed 7924: B2:E6 with G:H hidden, Ctrl+Shift+End from I10 selects H6:I10 and Ctrl+End
  // goes to F6; an empty sheet with C:D and rows 3:4 hidden goes to D4, shown as B2)
  // (hidden columns to the sheet's edge, more than lie before them, don't: key_diff case 3048, `SizedLines`)
  if (int64_t c0 = -1, c1 = -1; model::Sheet::SizedLines(*s.cols, s.col_limit, true, &c0, &c1) && c1 > static_cast<int64_t>(p.col)) {
    p.col = static_cast<uint32_t>(c1);
  }
  // and as far as the records a fill left and the last cell before a deletion (Sheet::fill_record, dropped when the
  // used range is read)
  if (s.has_fill_record) {
    p.row = std::max(p.row, s.fill_record.r1);
    p.col = std::max(p.col, s.fill_record.c1);
  }
  // and as far as the lines a group made records of (rows 5:6 grouped under A1:E6 take it to E7, measured)
  if (s.outline_last_row > static_cast<int64_t>(p.row)) p.row = static_cast<uint32_t>(s.outline_last_row);
  if (s.outline_last_col > static_cast<int64_t>(p.col)) p.col = static_cast<uint32_t>(s.outline_last_col);
  return p;
}

core::CellPos LastShownCell(const model::Sheet& s) {
  // up and left to a shown line, else down and right to one, else the sheet's last line (Excel 16, measured by keys
  // 2026-12-06: A:E hidden under B2:E6 go to F6, rows 1:6 hidden to E7, every column hidden to XFD6)
  core::CellPos p = LastCell(s);
  auto shown = [](const model::DimIndex& d, uint32_t at, uint32_t limit) {
    int64_t x = d.NextVisible(at, -1, limit);
    if (x < 0) x = d.NextVisible(at, 1, limit);
    return static_cast<uint32_t>(x >= 0 ? x : static_cast<int64_t>(limit) - 1);
  };
  return core::CellPos{shown(*s.rows, p.row, s.row_limit), shown(*s.cols, p.col, s.col_limit)};
}

RangeStats ComputeStats(const model::Sheet& s, const core::Rect& r_in, bool visible_only) {
  RangeStats st;
  if (!s.has_used) return st;
  core::Rect r = r_in;
  r.r1 = std::min(r.r1, s.used.r1);
  r.c1 = std::min(r.c1, s.used.c1);
  if (r.r0 > r.r1 || r.c0 > r.c1) return st;
  st.min = std::numeric_limits<double>::infinity();
  st.max = -std::numeric_limits<double>::infinity();
  // a row or column is hidden only where it has a size of its own: without any, every value is shown (a lookup a value
  // took most of the status bar's time over millions of filled cells)
  const bool check = visible_only && (s.rows->custom_count() > 0 || s.cols->custom_count() > 0);
  ForEachValueRowMajor(s, r, [&](uint32_t rr, uint32_t cc, const core::Value& v) {
    if (check && (s.rows->IsHidden(rr) || s.cols->IsHidden(cc))) return true;
    ++st.count;
    if (v.IsNumeric()) {
      const double d = v.AsDouble();
      ++st.numbers;
      st.sum += d;
      st.min = std::min(st.min, d);
      st.max = std::max(st.max, d);
    }
    return true;
  });
  if (st.numbers == 0) st.min = st.max = 0;
  return st;
}

std::vector<core::Rect> CellsToRects(std::vector<core::CellPos> cells) {
  // Excel 16's areas (Go To Special, Ctrl+[, measured over 166 patterns 2026-12-05, every one matched): the cells are
  // taken from the last row up, right to left; a cell still free takes the free cells left of it in its row, then the
  // rows above: one column while the cell above is free, a wider block while the cells above are free and the one
  // right of them isn't. The areas are listed by their first row (one column: its last row), then left to right. Built
  // row by row with the same columns before, A1:B1,A2 came out A1:B1,A2 where Excel gives B1,A1:A2
  std::sort(cells.begin(), cells.end(), [](const core::CellPos& a, const core::CellPos& b) { return a.row != b.row ? a.row < b.row : a.col < b.col; });
  cells.erase(std::unique(cells.begin(), cells.end(), [](const core::CellPos& a, const core::CellPos& b) { return a.row == b.row && a.col == b.col; }), cells.end());
  const size_t n = cells.size();
  struct Line {
    uint32_t row;
    size_t begin, end;
  };
  std::vector<Line> lines;
  for (size_t i = 0; i < n;) {
    size_t j = i;
    while (j < n && cells[j].row == cells[i].row) ++j;
    lines.push_back({cells[i].row, i, j});
    i = j;
  }
  std::vector<uint8_t> taken(n, 0);
  // the index of a cell, or n when it isn't one of them
  auto find = [&](uint32_t r, uint32_t c) -> size_t {
    auto li = std::lower_bound(lines.begin(), lines.end(), r, [](const Line& l, uint32_t row) { return l.row < row; });
    if (li == lines.end() || li->row != r) return n;
    auto it = std::lower_bound(cells.begin() + static_cast<std::ptrdiff_t>(li->begin), cells.begin() + static_cast<std::ptrdiff_t>(li->end), c,
                               [](const core::CellPos& p, uint32_t col) { return p.col < col; });
    return it != cells.begin() + static_cast<std::ptrdiff_t>(li->end) && it->col == c ? static_cast<size_t>(it - cells.begin()) : n;
  };
  auto free_at = [&](uint32_t r, uint32_t c) {
    const size_t k = find(r, c);
    return k < n && !taken[k];
  };
  std::vector<core::Rect> out;
  for (size_t li = lines.size(); li-- > 0;) {
    for (size_t k = lines[li].end; k-- > lines[li].begin;) {
      if (taken[k]) continue;
      const uint32_t r = cells[k].row, c1 = cells[k].col;
      size_t k0 = k;
      while (k0 > lines[li].begin && !taken[k0 - 1] && cells[k0 - 1].col + 1 == cells[k0].col) --k0;
      const uint32_t c0 = cells[k0].col;
      uint32_t r0 = r;
      while (r0 > 0) {
        const uint32_t up = r0 - 1;
        const size_t a = find(up, c0);
        if (a == n || taken[a]) break;
        bool all = true;
        for (uint32_t x = c0 + 1; x <= c1 && all; ++x) {
          const size_t b = a + (x - c0);
          all = b < n && cells[b].row == up && cells[b].col == x && !taken[b];
        }
        if (!all || (c1 > c0 && c1 + 1 < core::kMaxCols && free_at(up, c1 + 1))) break;
        r0 = up;
      }
      for (uint32_t rr = r0; rr <= r; ++rr) {
        const size_t a = rr == r ? k0 : find(rr, c0);
        for (uint32_t x = 0; x <= c1 - c0; ++x) taken[a + x] = 1;
      }
      out.push_back(core::Rect{r0, c0, r, c1});
    }
  }
  std::stable_sort(out.begin(), out.end(), [](const core::Rect& a, const core::Rect& b) {
    const uint32_t ka = a.c0 == a.c1 ? a.r1 : a.r0, kb = b.c0 == b.c1 ? b.r1 : b.r0;
    return ka != kb ? ka < kb : a.c0 < b.c0;
  });
  return out;
}

std::vector<core::Rect> SpecialCells(const model::Sheet& s, core::Rect within, Special kind, int values) {
  std::vector<core::Rect> out;
  std::vector<core::CellPos> cells;
  constexpr size_t kMax = 1000000;
  auto type_ok = [&](const core::Value& v) {
    return (v.IsNumeric() && (values & 1)) || (v.IsString() && (values & 2)) || (v.IsBool() && (values & 4)) || (v.IsError() && (values & 16));
  };
  auto clip = [&](const core::Rect& r, core::Rect* o) {
    if (r.r1 < within.r0 || r.r0 > within.r1 || r.c1 < within.c0 || r.c0 > within.c1) return false;
    *o = core::Rect{std::max(r.r0, within.r0), std::max(r.c0, within.c0), std::min(r.r1, within.r1), std::min(r.c1, within.c1)};
    return true;
  };
  switch (kind) {
    case Special::Comments:
      for (const auto& [k, n] : *s.notes) {
        const uint32_t r = static_cast<uint32_t>(k >> 16), c = static_cast<uint32_t>(k & 0xFFFF);
        if (within.Contains(r, c)) cells.push_back(core::CellPos{r, c});
      }
      break;
    case Special::LastCell: {
      // the used range's corner, moved up and left off hidden lines (Excel 16, measured 2026-12-06: A1:B2 with rows 6:7
      // hidden gives B5, an empty sheet with rows 3:4 hidden A2; hidden columns past the cells don't count, as they do
      // for Ctrl+End)
      // the used range as it is now (cleared cells don't count, as UsedRange read before it), not the corner Ctrl+End keeps
      core::CellPos p{0, 0};
      bool any = false;
      if (core::Rect u; UsedArea(s, &u)) {
        p = core::CellPos{u.r1, u.c1};
        any = true;
      }
      // the lines a group made records of count too (Rows("5:6").Group under A1:E6 gives E7, measured)
      if (s.outline_last_row > static_cast<int64_t>(p.row)) p.row = static_cast<uint32_t>(s.outline_last_row), any = true;
      if (s.outline_last_col > static_cast<int64_t>(p.col)) p.col = static_cast<uint32_t>(s.outline_last_col), any = true;
      if (any) {
        const int64_t r = s.rows->NextVisible(p.row, -1, s.row_limit), c = s.cols->NextVisible(p.col, -1, s.col_limit);
        if (r >= 0) p.row = static_cast<uint32_t>(r);
        if (c >= 0) p.col = static_cast<uint32_t>(c);
      }
      out.push_back(core::Rect::Cell(p.row, p.col));
      return out;
    }
    case Special::AllFormatConditions:
    case Special::AllValidation: {
      std::vector<core::Rect> src;
      if (kind == Special::AllFormatConditions) {
        for (const auto& rule : *s.cond_formats) src.insert(src.end(), rule.ranges.begin(), rule.ranges.end());
      } else {
        for (const auto& rule : *s.validations) src.insert(src.end(), rule.ranges.begin(), rule.ranges.end());
      }
      // a merged cell whose first cell has a validation is found whole, though the rule is on its first cell only (Excel
      // 16, measured 2026-12-10: validation on A1 merged over A1:B2 is $A$1:$B$2, and $A$1 again after UnMerge; feature
      // walk f9-51 read $A$1)
      bool merged = false;
      if (kind == Special::AllValidation && !s.merges->empty()) {
        const size_t n0 = src.size();
        for (const core::Rect& m : *s.merges) {
          for (size_t i = 0; i < n0; ++i) {
            if (src[i].Contains(m.r0, m.c0)) {
              src.push_back(m);
              merged = true;
              break;
            }
          }
        }
      }
      for (const core::Rect& r : src) {
        core::Rect o;
        if (clip(r, &o)) out.push_back(o);
      }
      if (merged) {
        std::vector<core::Rect> kept;
        for (size_t i = 0; i < out.size(); ++i) {
          bool inside = false;
          for (size_t j = 0; j < out.size() && !inside; ++j) inside = j != i && out[j].Contains(out[i]) && !(out[j] == out[i] && j > i);
          if (!inside) kept.push_back(out[i]);
        }
        std::sort(kept.begin(), kept.end(), [](const core::Rect& a, const core::Rect& b) { return a.r0 != b.r0 ? a.r0 < b.r0 : a.c0 < b.c0; });
        out = std::move(kept);
      }
      // the cells are one range, neighbours of different rules joined (Excel 16, measured 2026-12-12, finder f18-10:
      // rules on G2:G5 and H2:H5 are $G$2:$H$5, one area)
      core::TidyAreas(&out);
      // in reading order, as Excel lists them (macro case: $A$1:$B$2,$C$1, where the joining put C1 first)
      std::sort(out.begin(), out.end(), [](const core::Rect& a, const core::Rect& b) { return a.r0 != b.r0 ? a.r0 < b.r0 : a.c0 < b.c0; });
      return out;
    }
    case Special::Visible: {
      // visible cells aren't limited to the used range (Excel: B1:B4 with rows 2:3 hidden is B1,B4 even when B is
      // empty): the runs of visible rows times the runs of visible columns
      std::vector<std::pair<uint32_t, uint32_t>> rr, cr;
      for (uint32_t r = within.r0; r <= within.r1; ++r) {
        if (!s.rows->IsHidden(r)) {
          if (!rr.empty() && rr.back().second + 1 == r) rr.back().second = r;
          else rr.emplace_back(r, r);
        }
        if (r == UINT32_MAX) break;
      }
      for (uint32_t c = within.c0; c <= within.c1; ++c) {
        if (s.cols->IsHidden(c)) continue;
        if (!cr.empty() && cr.back().second + 1 == c) cr.back().second = c;
        else cr.emplace_back(c, c);
      }
      for (const auto& [r0, r1] : rr) {
        for (const auto& [c0, c1] : cr) out.push_back(core::Rect{r0, c0, r1, c1});
      }
      return out;
    }
    case Special::Blanks: {
      // blanks are not limited to tiles with values: limit them to the used range (like Excel), the exact one, not the
      // grow-only estimate (after Fill Right over column D that reached the last row, and the blanks of D:D were a
      // million cells; macro_diff seed 516)
      // and as far as the lines a group made records of, as the last cell (rows 5:6 grouped under A1:B2: A3:B7, Excel
      // 16 measured 2026-12-10, macro_diff seed 575)
      core::Rect u{0, 0, 0, 0}, w;
      bool any = UsedArea(s, &u);
      if (s.outline_last_row >= 0) u.r1 = std::max(u.r1, static_cast<uint32_t>(s.outline_last_row)), any = true;
      if (s.outline_last_col >= 0) u.c1 = std::max(u.c1, static_cast<uint32_t>(s.outline_last_col)), any = true;
      if (!any || !clip(core::Rect{0, 0, u.r1, u.c1}, &w)) return out;
      for (uint32_t r = w.r0; r <= w.r1 && cells.size() < kMax; ++r) {
        for (uint32_t c = w.c0; c <= w.c1; ++c) {
          if (s.GetValue(r, c).IsEmpty() && s.GetFormula(r, c) == 0) cells.push_back(core::CellPos{r, c});
        }
      }
      break;
    }
    case Special::Constants:
    case Special::Formulas: {
      if (!s.has_used) return out;
      core::Rect w;
      if (!clip(core::Rect{0, 0, s.used.r1, s.used.c1}, &w)) return out;
      const bool want_f = kind == Special::Formulas;
      // the values an array shows are no constants, a dynamic array's or one entered with Ctrl+Shift+Enter, and every
      // cell of one entered with Ctrl+Shift+Enter is a formula, of a dynamic array only its anchor (Excel 16, measured
      // 2026-11-28: beside {=B2:B4*2} in G2:G4 and =SEQUENCE(3) in I2, A1:J6's constants are A1:B4, its formulas
      // I2,G2:G4); the spilled values were listed as constants
      std::vector<core::Rect> arrays, cse;
      for (const auto& [k, sp] : *s.spills) {
        if (!sp.rect.Intersects(w)) continue;
        arrays.push_back(sp.rect);
        if (sp.cse) cse.push_back(sp.rect);
      }
      std::unordered_set<uint64_t> covered;  // many arrays: their cells in a set, not a walk of every array a cell
      if (arrays.size() > 64) {
        for (const core::Rect& a : arrays) {
          for (uint32_t r = std::max(a.r0, w.r0); r <= std::min(a.r1, w.r1) && covered.size() < kMax; ++r) {
            for (uint32_t c = std::max(a.c0, w.c0); c <= std::min(a.c1, w.c1); ++c) covered.insert((uint64_t{r} << 16) | c);
          }
        }
      }
      auto in_array = [&](uint32_t r, uint32_t c) {
        if (arrays.empty()) return false;
        if (arrays.size() > 64) return covered.count((uint64_t{r} << 16) | c) > 0;
        for (const core::Rect& a : arrays) {
          if (a.Contains(r, c)) return true;
        }
        return false;
      };
      auto scan = [&](uint32_t rt, uint32_t ct) {
        const uint32_t br = rt * model::kTileRows, bc = ct * model::kTileCols;
        for (uint32_t r = std::max(br, w.r0); r <= std::min(br + model::kTileRows - 1, w.r1); ++r) {
          for (uint32_t c = std::max(bc, w.c0); c <= std::min(bc + model::kTileCols - 1, w.c1); ++c) {
            const core::Value& v = s.GetValue(r, c);
            const bool f = s.GetFormula(r, c) != 0;
            if (f != want_f || (!f && v.IsEmpty())) continue;
            if (!f && in_array(r, c)) continue;
            if (type_ok(v) && cells.size() < kMax) cells.push_back(core::CellPos{r, c});
          }
        }
      };
      if (want_f) {
        for (const core::Rect& a : cse) {
          for (uint32_t r = std::max(a.r0, w.r0); r <= std::min(a.r1, w.r1) && cells.size() < kMax; ++r) {
            for (uint32_t c = std::max(a.c0, w.c0); c <= std::min(a.c1, w.c1); ++c) {
              if ((r != a.r0 || c != a.c0) && type_ok(s.GetValue(r, c))) cells.push_back(core::CellPos{r, c});
            }
          }
        }
      }
      // formulas go through MetaTile (a formula cell's value may be empty); constants through ValueTile
      if (want_f) {
        ForEachTileInRect(s.meta, w, [&](uint32_t rt, uint32_t ct, const model::MetaTile& t) {
          if (t.formula_count) scan(rt, ct);
        });
      } else {
        ForEachTileInRect(s.values, w, [&](uint32_t rt, uint32_t ct, const model::ValueTile&) { scan(rt, ct); });
      }
      break;
    }
  }
  // a cell found inside a merged cell brings all of it, past the range asked too (Excel 16, measured 2026-11-29 with
  // B3:C4 merged: the blanks of B2:C3 are $B$3:$C$4, its constants $B$2:$C$4); the cells came alone. The merged cell is
  // an area of its own, the others in reading order around it (measured 2026-12-03, macro_diff seed 402: beside D1:E5
  // the constants of A1:E6 are $A$1:$C$3,$D$1:$E$5,$A$4:$B$4,...); joined into the rows they made areas that overlap
  // once selected, and Insert refused them
  std::vector<core::Rect> whole;
  std::unordered_set<uint64_t> have;
  auto have_first = [&](const core::Rect& a) { return have.count((uint64_t{a.r0} << 16) | a.c0) > 0; };
  if (!s.merges->empty() && !cells.empty()) {
    for (const core::CellPos& p : cells) have.insert((uint64_t{p.row} << 16) | p.col);
    for (const core::Rect& m : *s.merges) {
      if (m.IsCell()) continue;
      bool hit = false;
      if (m.Count() <= cells.size()) {
        for (uint32_t r = m.r0; r <= m.r1 && !hit; ++r) {
          for (uint32_t c = m.c0; c <= m.c1 && !hit; ++c) hit = have.count((uint64_t{r} << 16) | c) > 0;
        }
      } else {  // (whole columns merged: ask the cells found, not the merged cell's two million)
        hit = std::any_of(cells.begin(), cells.end(), [&](const core::CellPos& q) { return m.Contains(q.row, q.col); });
      }
      if (hit) whole.push_back(m);
    }
    if (!whole.empty()) {
      std::erase_if(cells, [&](const core::CellPos& p) {
        return std::any_of(whole.begin(), whole.end(), [&](const core::Rect& m) { return m.Contains(p.row, p.col); });
      });
    }
  }
  if (whole.empty()) return CellsToRects(std::move(cells));
  // the areas the cells make with every cell of the merged cells, kept when none cuts one: a merged cell inside a block
  // is part of it (measured 2026-12-03, macro_diff seed 425: around C4:D5 the constants of rows 4:6 are $A$4:$D$6)
  const bool huge = std::any_of(whole.begin(), whole.end(), [&](const core::Rect& m) { return m.Count() > kMax; });
  if (!huge) {
    std::vector<core::CellPos> all = cells;
    for (const core::Rect& m : whole) {
      for (uint32_t r = m.r0; r <= m.r1; ++r) {
        for (uint32_t c = m.c0; c <= m.c1; ++c) all.push_back({r, c});
      }
    }
    std::vector<core::Rect> blocks = CellsToRects(std::move(all));
    const bool cut = std::any_of(blocks.begin(), blocks.end(), [&](const core::Rect& b) {
      return std::any_of(whole.begin(), whole.end(), [&](const core::Rect& m) { return b.Intersects(m) && !b.Contains(m); });
    });
    if (!cut) return blocks;
  }
  std::vector<core::Rect> rects = CellsToRects(std::move(cells));
  rects.insert(rects.end(), whole.begin(), whole.end());
  // a merged cell under or over a run of its columns is one area with it (B2:C2 over B3:C4 is $B$2:$C$4, measured)
  std::sort(rects.begin(), rects.end(), [](const core::Rect& a, const core::Rect& b) {
    return std::tie(a.c0, a.c1, a.r0) < std::tie(b.c0, b.c1, b.r0);
  });
  std::vector<core::Rect> joined;
  for (const core::Rect& r : rects) {
    if (!joined.empty() && joined.back().c0 == r.c0 && joined.back().c1 == r.c1 && joined.back().r1 + 1 == r.r0) joined.back().r1 = r.r1;
    else joined.push_back(r);
  }
  rects.swap(joined);
  // in CellsToRects' order: by first row, one column by its last row, then left to right (the constants of A1:D6 with
  // B:C merged are $B:$C,$D$1:$D$2,$K$1:$K$2,$A$1:$A$6,$D$4:$D$6 in Excel 16, measured 2026-12-10, macro_diff seed 569;
  // by first row A1:A6 came first and Range(Selection, Selection.End(xlDown)) took it)
  std::stable_sort(rects.begin(), rects.end(), [](const core::Rect& a, const core::Rect& b) {
    const uint32_t ka = a.c0 == a.c1 ? a.r1 : a.r0, kb = b.c0 == b.c1 ? b.r1 : b.r0;
    return ka != kb ? ka < kb : a.c0 < b.c0;
  });
  // a merged cell found by a cell other than its first one comes last (Excel 16, measured 2026-12-08, macro_diff seed
  // 536: the blanks of A1:E6 with A1:B20 merged over h1 in A1 are E1,D3,C4,C7:E20,A1:B20, with A:B merged E1,D3,C4,A:B)
  std::stable_partition(rects.begin(), rects.end(), [&](const core::Rect& a) {
    const bool merged = std::find(whole.begin(), whole.end(), a) != whole.end();
    return !merged || have_first(a);
  });
  return rects;
}

std::vector<core::Rect> DifferenceCells(const model::Sheet& s, core::Rect within, uint32_t cmp_r, uint32_t cmp_c, bool rows) {
  std::vector<core::CellPos> cells;
  if (!s.has_used) return {};
  within.r1 = std::min(within.r1, s.used.r1);
  within.c1 = std::min(within.c1, s.used.c1);
  if (within.r0 > within.r1 || within.c0 > within.c1) return {};
  // a formula as the cell's offset to it would read in the comparison cell (the formula id is shared by copies)
  auto same = [&](uint32_t r, uint32_t c, uint32_t r2, uint32_t c2) {
    const uint32_t f1 = s.GetFormula(r, c), f2 = s.GetFormula(r2, c2);
    if (f1 || f2) return f1 == f2;
    const core::Value& a = s.GetValue(r, c);
    const core::Value& b = s.GetValue(r2, c2);
    if (a.IsEmpty() || b.IsEmpty()) return a.IsEmpty() == b.IsEmpty();
    if (a.IsNumeric() && b.IsNumeric()) return a.AsDouble() == b.AsDouble();
    // the cells' text is compared without case, and a text that reads as the number beside it is that number: A = a,
    // '1 = 1 (Excel 16, measured 2026-12-10 through RowDifferences / ColumnDifferences; feature walk f15-1 took them for
    // different cells). A formula still differs from a constant (above)
    if (a.IsString() && b.IsString()) return formula::FoldCase(a.str()) == formula::FoldCase(b.str());
    if (a.IsString() != b.IsString() && (a.IsNumeric() || b.IsNumeric())) {
      const std::string text(a.IsString() ? a.str() : b.str());
      const double n = a.IsNumeric() ? a.AsDouble() : b.AsDouble();
      char* end = nullptr;
      const double t = std::strtod(text.c_str(), &end);
      return !text.empty() && end == text.c_str() + text.size() && !std::isspace(static_cast<unsigned char>(text[0])) && t == n;
    }
    if (a.IsBool() && b.IsBool()) return a.boolean() == b.boolean();
    return false;
  };
  // two empty cells are the same: a line (row for row differences, column for column differences) needs a look only
  // where it holds something, or where its comparison cell does. Comparing every cell of the whole sheet with a value
  // in XFD1048576 was 17 billion comparisons (scale_sweep: Column Differences froze YCGrid)
  auto filled = [&](uint32_t r, uint32_t c) { return s.GetFormula(r, c) != 0 || !s.GetValue(r, c).IsEmpty(); };
  std::map<uint32_t, std::vector<uint32_t>> by_line;  // line -> the places along it that hold something
  auto note = [&](uint32_t r, uint32_t c) { by_line[rows ? r : c].push_back(rows ? c : r); };
  ForEachCellInTiles(s.values, within, [&](uint32_t r, uint32_t c, const model::ValueTile& t, uint32_t idx) {
    if (t.Occupied(idx)) note(r, c);
  });
  ForEachCellInTiles(s.meta, within, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
    if (t.formula[idx] && s.GetValue(r, c).IsEmpty()) note(r, c);  // a formula without a value yet
  });
  // the lines whose comparison cell holds something: every place along them is compared
  const uint32_t lo = rows ? within.r0 : within.c0, hi = rows ? within.r1 : within.c1;
  const core::Rect cmp_line = rows ? core::Rect{within.r0, cmp_c, within.r1, cmp_c} : core::Rect{cmp_r, within.c0, cmp_r, within.c1};
  std::set<uint32_t> full;
  ForEachCellInTiles(s.values, cmp_line, [&](uint32_t r, uint32_t c, const model::ValueTile& t, uint32_t idx) {
    if (t.Occupied(idx)) full.insert(rows ? r : c);
  });
  ForEachCellInTiles(s.meta, cmp_line, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
    if (t.formula[idx]) full.insert(rows ? r : c);
  });
  for (uint32_t line : full) by_line.try_emplace(line);
  const uint32_t a0 = rows ? within.c0 : within.r0, a1 = rows ? within.c1 : within.r1;  // the places along a line
  for (auto& [line, places] : by_line) {
    if (cells.size() >= 1000000) break;
    if (line < lo || line > hi || (rows ? s.rows->IsHidden(line) : s.cols->IsHidden(line))) continue;
    const uint32_t r2 = rows ? line : cmp_r, c2 = rows ? cmp_c : line;
    auto check = [&](uint32_t at) {
      const uint32_t r = rows ? line : at, c = rows ? at : line;
      if ((rows ? s.cols->IsHidden(c) : s.rows->IsHidden(r)) || (r == r2 && c == c2)) return;
      if (!same(r, c, r2, c2)) cells.push_back(core::CellPos{r, c});
    };
    if (filled(r2, c2)) {
      for (uint32_t at = a0; at <= a1 && cells.size() < 1000000; ++at) check(at);
    } else {
      std::sort(places.begin(), places.end());
      places.erase(std::unique(places.begin(), places.end()), places.end());
      for (uint32_t at : places) check(at);
    }
  }
  return CellsToRects(std::move(cells));
}

}  // namespace yc::engine
