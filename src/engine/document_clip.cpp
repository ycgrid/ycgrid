// SPDX-License-Identifier: Apache-2.0
// document_clip.cpp - copy and paste, fill, AutoFill, sort, find and replace
#include "model/table_style.h"
#include "engine/navigate.h"
#include "engine/document.h"
#include "core/i18n.h"

#include "engine/custom_lists.h"
#include "engine/rule_eval.h"
#include "engine/tile_iter.h"
#include "core/decimal.h"
#include "formula/collate.h"
#include "formula/datetime.h"
#include "formula/eval.h"
#include "formula/fn_util.h"
#include "formula/numfmt.h"
#include "model/theme.h"

#include <algorithm>
#include <limits>
#include <cctype>
#include <cmath>
#include <cstdint>
#include <map>
#include <numeric>
#include <unordered_map>

namespace yc::engine {

using model::Sheet;
using model::Style;

// after moving a formula to its new origin, references that fall outside the sheet become #REF!
bool FixOutOfBounds(formula::Node& root, core::CellPos origin, uint32_t row_limit) {
  bool changed = false;
  formula::ForEachRef(root, [&](formula::RefSpec& ref) {
    // a reference whose sheet was deleted (#REF!A1:A3) still has its cells: moved off the sheet it is #REF! alone, as
    // its text reads back. It was left as it was, shared its formula with the cell it was copied from, and a save
    // wrote that formula's text at the copy: the original read #REF! after an open (doc_fuzz seed 10460222)
    if (ref.bad && !ref.lost_sheet) return;
    auto bad_row = [&](const formula::RefCoord& c) {
      const int64_t v = c.Resolve(origin.row);
      return v < 0 || v >= int64_t{row_limit};
    };
    auto bad_col = [&](const formula::RefCoord& c) {
      const int64_t v = c.Resolve(origin.col);
      return v < 0 || v >= int64_t{core::kMaxCols};
    };
    bool bad = false;
    if (!ref.whole_cols) bad = bad || bad_row(ref.r0) || (ref.is_range && bad_row(ref.r1));
    if (!ref.whole_rows) bad = bad || bad_col(ref.c0) || (ref.is_range && bad_col(ref.c1));
    if (bad) {
      ref.bad = true;
      ref.lost_sheet = false;
      changed = true;
    }
  });
  return changed;
}

namespace {
// a flag set for a while is put back however the while ends
template <class T>
struct Restored {
  T& now;
  const T was;
  explicit Restored(T& v) : now(v), was(v) {}
  ~Restored() { now = was; }
  Restored(const Restored&) = delete;
  Restored& operator=(const Restored&) = delete;
};
}  // namespace

namespace {

Rect ClampToUsed(const Sheet& s, Rect r) {
  if (!s.has_used) return Rect{r.r0, r.c0, r.r0, r.c0};
  r.r1 = std::max(r.r0, std::min(r.r1, s.used.r1));
  r.c1 = std::max(r.c0, std::min(r.c1, s.used.c1));
  return r;
}

// Paste Special > Transpose: the formula of copied cell (i, j) going to (r + j, c + i). Excel (measured): references
// to the copied cells turn with them, absolute ones too, and a $ on the row moves to the column ($A1 -> E$1 when A1 is
// copied to E1); relative references elsewhere turn about the cell (one column left becomes one row up); absolute and
// mixed ones elsewhere keep the cells they name
void TransposeRefs(formula::Node& root, const ClipData& clip, uint32_t i, uint32_t j, uint32_t r, uint32_t c) {
  const int64_t sr = int64_t{clip.src.r0} + i, sc = int64_t{clip.src.c0} + j;  // where the formula was
  const int64_t dr = int64_t{r} + j, dc = int64_t{c} + i;                        // where it goes
  formula::ForEachRef(root, [&](formula::RefSpec& ref) {
    if (ref.whole_cols || ref.whole_rows || !ref.HasCells() || ref.sheet2 >= 0) return;
    const int64_t R0 = ref.r0.Resolve(sr), C0 = ref.c0.Resolve(sc);
    const int64_t R1 = ref.is_range ? ref.r1.Resolve(sr) : R0, C1 = ref.is_range ? ref.c1.Resolve(sc) : C0;
    const bool own_sheet = ref.TargetSheet(static_cast<int32_t>(clip.src_sheet)) == static_cast<int32_t>(clip.src_sheet);
    const bool inside = own_sheet && std::max(R0, R1) >= clip.src.r0 && std::min(R0, R1) <= clip.src.r1 && std::max(C0, C1) >= clip.src.c0 &&
                        std::min(C0, C1) <= clip.src.c1;
    const bool rel = !ref.r0.abs && !ref.c0.abs && (!ref.is_range || (!ref.r1.abs && !ref.c1.abs));
    if (rel || inside) {
      auto turn = [&](formula::RefCoord& row, formula::RefCoord& col, int64_t R, int64_t C) {
        const int64_t nr = int64_t{r} + (C - clip.src.c0), nc = int64_t{c} + (R - clip.src.r0);
        const bool row_abs = col.abs, col_abs = row.abs;
        row = formula::RefCoord{row_abs ? nr : nr - dr, row_abs};
        col = formula::RefCoord{col_abs ? nc : nc - dc, col_abs};
      };
      turn(ref.r0, ref.c0, R0, C0);
      if (ref.is_range) turn(ref.r1, ref.c1, R1, C1);
      return;
    }
    auto keep = [](formula::RefCoord& x, int64_t at, int64_t origin) {
      if (!x.abs) x.v = at - origin;
    };
    keep(ref.r0, R0, dr);
    keep(ref.c0, C0, dc);
    if (ref.is_range) {
      keep(ref.r1, R1, dr);
      keep(ref.c1, C1, dc);
    }
  });
}

}  // namespace

Rect CopyAreaOf(const model::Sheet& s, const Rect& rect) {
  Rect a = rect;
  if (a.r1 >= s.row_limit - 1) a.r1 = core::kMaxRows - 1;
  if (a.c1 >= core::kMaxCols - 1) a.c1 = core::kMaxCols - 1;
  return a;
}

PasteTiles TilePaste(uint32_t rows, uint32_t cols, const Rect& dest, const Rect* src) {
  PasteTiles t;
  if (!rows || !cols) return t;
  const bool by_r = dest.Rows() % rows == 0, by_c = dest.Cols() % cols == 0;
  if ((by_r || dest.Rows() == 1) && (by_c || dest.Cols() == 1)) {
    if (by_r) t.r = static_cast<uint32_t>(dest.Rows() / rows);
    if (by_c) t.c = static_cast<uint32_t>(dest.Cols() / cols);
  }
  if (src && t.r * t.c > 1) {
    const Rect out{dest.r0, dest.c0, dest.r0 + rows * t.r - 1, dest.c0 + cols * t.c - 1};
    const bool one = out.Contains(*src) && (src->r0 - out.r0) % rows == 0 && (src->c0 - out.c0) % cols == 0;
    t.overlaps = out.Intersects(*src) && !one;
  }
  return t;
}

bool TileAreas(uint32_t rows, uint32_t cols, const std::vector<Rect>& dests, const Rect* src, std::vector<PasteTiles>* out) {
  out->clear();
  if (!rows || !cols) return false;  // nothing copied (rows a filter hides, a sheet that is gone)
  for (const Rect& d : dests) {
    if ((d.Rows() % rows != 0 && d.Rows() != 1) || (d.Cols() % cols != 0 && d.Cols() != 1)) return false;
    const PasteTiles t = TilePaste(rows, cols, d, src);
    const Rect all{d.r0, d.c0, d.r0 + rows * t.r - 1, d.c0 + cols * t.c - 1};
    const bool one = src && all.Contains(*src) && (src->r0 - all.r0) % rows == 0 && (src->c0 - all.c0) % cols == 0;
    if (t.overlaps || (src && all.Intersects(*src) && !one)) return false;
    out->push_back(t);
  }
  return true;
}

void PasteSize(const ClipData& clip, const model::Sheet& dest, bool transpose, uint32_t* rows, uint32_t* cols) {
  uint32_t h = clip.rows, w = clip.cols;
  if (clip.cut_down && h && w && !transpose) {
    h = clip.area.r1 >= core::kMaxRows - 1 ? dest.row_limit - std::min(clip.area.r0, dest.row_limit - 1) : static_cast<uint32_t>(clip.area.Rows());
    w = static_cast<uint32_t>(clip.area.Cols());
  }
  *rows = transpose ? w : h;
  *cols = transpose ? h : w;
}

bool PasteTooLarge(const ClipData& clip, const PasteTiles& t) {
  return uint64_t{t.r} * t.c > 1 && uint64_t{clip.rows} * clip.cols * t.r * t.c > 20'000'000;
}

bool AreaRunsOffSheet(const Rect& area, uint32_t r, uint32_t c, bool transpose) {
  const uint64_t rows = transpose ? area.Cols() : area.Rows(), cols = transpose ? area.Rows() : area.Cols();
  return uint64_t{r} + rows > core::kMaxRows || uint64_t{c} + cols > core::kMaxCols;
}

bool PasteRunsOffSheet(const ClipData& clip, uint32_t r, uint32_t c, bool transpose) {
  const Rect area = clip.area.r1 >= clip.area.r0 && clip.area.c1 >= clip.area.c0 && (clip.area.r1 | clip.area.c1) != 0
                        ? clip.area
                        : Rect{0, 0, std::max<uint32_t>(clip.rows, 1) - 1, std::max<uint32_t>(clip.cols, 1) - 1};
  return AreaRunsOffSheet(area, r, c, transpose);
}

uint64_t Document::CopyCellCount(uint32_t sheet, const Rect& rect_in) const {
  const Sheet* s = S(sheet);
  if (!s) return 0;
  const bool to_end = rect_in.r1 >= s->row_limit - 1 || rect_in.c1 >= core::kMaxCols - 1 || rect_in.Count() > 4'000'000;
  return (to_end ? CutToUsed(*s, rect_in) : rect_in).Count();  // (a person's copy is asked: as CopyShown cuts it)
}

std::vector<Rect> CopyParts(const model::Sheet& s, const Rect& r, uint64_t rows) {
  std::vector<char> holds(r.Cols(), 0);
  ForEachCellInTiles(s.values, r, [](const model::ValueTile& t) { return t.count > 0; },
                     [&](uint32_t, uint32_t c, const model::ValueTile& t, uint32_t i) { holds[c - r.c0] |= t.Occupied(i) ? 1 : 0; });
  ForEachCellInTiles(s.meta, r, [](const model::MetaTile& t) { return t.formula_count > 0 || t.style_count > 0; },
                     [&](uint32_t, uint32_t c, const model::MetaTile& t, uint32_t i) { holds[c - r.c0] |= t.formula[i] || t.style[i] ? 1 : 0; });
  const uint32_t step = std::max<uint32_t>(1, static_cast<uint32_t>(4'000'000 / (rows ? rows : r.Rows())));
  std::vector<Rect> out;
  for (uint32_t c = 0; c < holds.size();) {
    if (!holds[c]) {
      ++c;
      continue;
    }
    uint32_t to = c;
    while (to + 1 < holds.size() && holds[to + 1] && to + 1 - c < step) ++to;
    out.push_back(Rect{r.r0, r.c0 + c, r.r1, r.c0 + to});
    c = to + 1;
  }
  return out;
}

ClipData Document::Copy(uint32_t sheet, const Rect& rect) const {
  const Sheet* s = S(sheet);
  return s ? CopyFrom(*s, sheet, rect) : ClipData{};
}

ClipData Document::CopyFrom(const Sheet& from, uint32_t sheet, const Rect& rect_in) const {
  ClipData clip;
  const Sheet* s = &from;
  // whole rows / columns (or a huge block) are cut down to the used range; any other block is copied as selected, so
  // its empty cells clear the destination's (Excel: A1:D10 copied pastes 10 x 4 cells wherever the data ends)
  const bool to_end = rect_in.r1 >= s->row_limit - 1 || rect_in.c1 >= core::kMaxCols - 1 || rect_in.Count() > 4'000'000;
  Rect rect = to_end ? ClampToUsed(*s, rect_in) : rect_in;
  if (to_end && copy_bound_) {  // a person's copy: no further than the cells the selection holds now (CopyShown)
    rect.r1 = std::max(rect.r0, std::min(rect.r1, copy_bound_->r1));
    rect.c1 = std::max(rect.c0, std::min(rect.c1, copy_bound_->c1));
  }
  clip.src_sheet = sheet;
  clip.src = rect;
  clip.area = CopyAreaOf(*s, rect_in);
  clip.cut_down = to_end;
  clip.rows = static_cast<uint32_t>(rect.Rows());
  clip.cols = static_cast<uint32_t>(rect.Cols());
  if (uint64_t{clip.rows} * clip.cols > kMaxCopyCells) {
    clip.rows = clip.cols = 0;
    return clip;
  }
  clip.cells.resize(static_cast<size_t>(clip.rows) * clip.cols);
  for (uint32_t r = 0; r < clip.rows; ++r) {
    for (uint32_t c = 0; c < clip.cols; ++c) {
      ClipCell& cc = clip.cells[static_cast<size_t>(r) * clip.cols + c];
      const uint32_t sr = rect.r0 + r, scol = rect.c0 + c;
      cc.value = s->GetValue(sr, scol);
      if (const uint32_t fid = s->GetFormula(sr, scol)) cc.formula = wb_.formulas->Share(fid);
      const uint32_t sid = s->GetStyle(sr, scol);
      if (sid) {
        cc.style = wb_.styles->Get(sid);
        cc.has_style = true;
        // string ids become portable contents: font names and format codes would be cleaner outside the style; within one workbook ids work as is
      }
    }
  }
  for (const Rect& m : *s->merges) {
    if (rect.Contains(m)) clip.merges.push_back(Rect{m.r0 - rect.r0, m.c0 - rect.c0, m.r1 - rect.r0, m.c1 - rect.c0});
  }
  // cells of a table: their formats with the table's look, for a paste outside every table (Excel 16, measured
  // 2026-12-12, finder f17-2: A1:B3 of a table copied to F1 is bold white on the header's blue, the bands filled)
  if (clip.cells.size() <= 1'000'000) {
    for (const model::Table& t : *s->tables) {
      if (!t.range.Intersects(rect)) continue;
      const model::TableStyleDef* def = model::FindTableStyle(*wb_.store, t.style);
      if (!def) continue;
      if (clip.look.empty()) {
        clip.look.resize(clip.cells.size());
        for (size_t i = 0; i < clip.cells.size(); ++i) clip.look[i] = clip.cells[i].has_style ? clip.cells[i].style : model::Style{};
      }
      const Rect in{std::max(t.range.r0, rect.r0), std::max(t.range.c0, rect.c0), std::min(t.range.r1, rect.r1), std::min(t.range.c1, rect.c1)};
      for (uint32_t r = in.r0; r <= in.r1; ++r) {
        for (uint32_t c = in.c0; c <= in.c1; ++c) model::ApplyTableStyle(t, *def, r, c, &clip.look[static_cast<size_t>(r - rect.r0) * clip.cols + (c - rect.c0)]);
      }
    }
  }
  // a dynamic array copied with its anchor is its formula, which spills again where it lands: the values it spilled
  // aren't copied as typed ones (Excel 16, measured 2026-12-10: I2:I4 of =SEQUENCE(3) copied to K2 spills there; the
  // values made K2 #SPILL!; feature walk f2-22). Copied without the anchor, they are values
  for (const auto& [k, sp] : *s->spills) {
    const uint32_t ar = static_cast<uint32_t>(k >> 16), ac = static_cast<uint32_t>(k & 0xFFFF);
    if (sp.cse || sp.rect.IsCell() || !rect.Contains(ar, ac) || !sp.rect.Intersects(rect)) continue;
    for (uint32_t r = std::max(sp.rect.r0, rect.r0); r <= std::min(sp.rect.r1, rect.r1); ++r) {
      for (uint32_t c = std::max(sp.rect.c0, rect.c0); c <= std::min(sp.rect.c1, rect.c1); ++c) {
        if (r == ar && c == ac) continue;
        ClipCell& cc = clip.cells[static_cast<size_t>(r - rect.r0) * clip.cols + (c - rect.c0)];
        if (!cc.formula) cc.value = Value();
      }
    }
  }
  for (const auto& [k, sp] : *s->spills) {
    if (!sp.cse || !sp.rect.Intersects(rect)) continue;
    const uint32_t fid = s->GetFormula(static_cast<uint32_t>(k >> 16), static_cast<uint32_t>(k & 0xFFFF));
    if (!fid) continue;
    const Rect in{std::max(sp.rect.r0, rect.r0), std::max(sp.rect.c0, rect.c0), std::min(sp.rect.r1, rect.r1), std::min(sp.rect.c1, rect.c1)};
    clip.arrays.push_back(ClipData::ArrayPart{Rect{in.r0 - rect.r0, in.c0 - rect.c0, in.r1 - rect.r0, in.c1 - rect.c0}, wb_.formulas->Share(fid)});
  }
  for (uint32_t c = rect.c0; c <= rect.c1; ++c) clip.col_widths.push_back(s->cols->Size(c));
  if (clip.area.c0 == 0 && clip.area.c1 >= core::kMaxCols - 1) {
    clip.line_rows = LinesOf(sheet, true, clip.area.r0, std::min(clip.area.r1, s->row_limit - 1));
  }
  if (clip.area.r0 == 0 && clip.area.r1 >= core::kMaxRows - 1) clip.line_cols = LinesOf(sheet, false, clip.area.c0, clip.area.c1);
  if (clip.line_cols.count && !clip.line_rows.count) {
    for (const auto& [r, id] : *s->row_styles) clip.cross_rows.emplace_back(r, id);
  }
  if (clip.line_rows.count && !clip.line_cols.count) {
    for (const auto& [c, id] : *s->col_styles) clip.cross_cols.emplace_back(c, id);
  }
  for (const auto& [k, rt] : *s->rich) {
    const uint32_t rr = static_cast<uint32_t>(k >> 16), cc = static_cast<uint32_t>(k & 0xFFFF);
    if (!rect.Contains(rr, cc)) continue;
    if (const model::RichText* live = RichTextAt(sheet, rr, cc)) clip.rich.emplace_back(static_cast<size_t>(rr - rect.r0) * clip.cols + (cc - rect.c0), *live);
  }
  for (auto it = s->links->lower_bound(uint64_t{rect.r0} << 16); it != s->links->end() && (it->first >> 16) <= rect.r1; ++it) {
    const uint32_t rr = static_cast<uint32_t>(it->first >> 16), cc = static_cast<uint32_t>(it->first & 0xFFFF);
    if (rect.Contains(rr, cc)) clip.links.emplace_back(static_cast<size_t>(rr - rect.r0) * clip.cols + (cc - rect.c0), it->second);
  }
  for (const model::CfRule& rule : *s->cond_formats) {
    if (rule.ranges.empty() || copy_without_rules_) continue;
    ClipData::Rule cr{rule, core::CellPos{rule.ranges.front().r0, rule.ranges.front().c0}};
    cr.rule.ranges.clear();
    for (const Rect& x : rule.ranges) {
      if (!x.Intersects(rect)) continue;
      const Rect in{std::max(x.r0, rect.r0), std::max(x.c0, rect.c0), std::min(x.r1, rect.r1), std::min(x.c1, rect.c1)};
      cr.rule.ranges.push_back(Rect{in.r0 - rect.r0, in.c0 - rect.c0, in.r1 - rect.r0, in.c1 - rect.c0});
    }
    if (!cr.rule.ranges.empty()) clip.rules.push_back(std::move(cr));
  }
  for (const auto& [k, n] : *s->notes) {
    const uint32_t nr = static_cast<uint32_t>(k >> 16), nc = static_cast<uint32_t>(k & 0xFFFF);
    if (rect.Contains(nr, nc)) clip.notes.emplace_back((uint64_t{nr - rect.r0} << 16) | (nc - rect.c0), n);
  }
  for (const model::DvRule& rule : *s->validations) {
    if (rule.ranges.empty() || copy_without_rules_) continue;
    ClipData::Validation cv{rule, core::CellPos{rule.ranges.front().r0, rule.ranges.front().c0}};
    cv.rule.ranges.clear();
    for (const Rect& x : rule.ranges) {
      if (!x.Intersects(rect)) continue;
      const Rect in{std::max(x.r0, rect.r0), std::max(x.c0, rect.c0), std::min(x.r1, rect.r1), std::min(x.c1, rect.c1)};
      cv.rule.ranges.push_back(Rect{in.r0 - rect.r0, in.c0 - rect.c0, in.r1 - rect.r0, in.c1 - rect.c0});
    }
    if (!cv.rule.ranges.empty()) clip.validations.push_back(std::move(cv));
  }
  return clip;
}

std::string Document::MovedRuleFormula(const std::string& f, core::CellPos from, core::CellPos to) const {
  if (f.empty()) return f;
  std::string_view t = f;
  const bool eq = t[0] == '=';
  if (eq) t.remove_prefix(1);
  formula::ParseResult pr = formula::Parse(t, from, this);
  if (!pr.ok) return f;
  return (eq ? "=" : "") + formula::ToA1(pr.root, to, this);
}

void Document::TidyRuleAreas(model::CfRule& rule) const {
  if (rule.ranges.size() < 2 || rule.ranges.size() > 64) return;
  const core::CellPos ob{rule.ranges.front().r0, rule.ranges.front().c0};
  core::TidyAreas(&rule.ranges);
  const core::CellPos tb{rule.ranges.front().r0, rule.ranges.front().c0};
  if (ob.row == tb.row && ob.col == tb.col) return;
  rule.formula1 = MovedRuleFormula(rule.formula1, ob, tb);
  rule.formula2 = MovedRuleFormula(rule.formula2, ob, tb);
  for (auto& th : rule.icon_thresholds) th.formula = MovedRuleFormula(th.formula, ob, tb);
}

bool Document::RulesHoldAlready(uint32_t sheet, const ClipData& clip, uint32_t r, uint32_t c, uint32_t tile_r, uint32_t tile_c) const {
  const Sheet* s = S(sheet);
  // one copied cell tiled both ways, or one copied row tiled down
  if (!s || clip.rows != 1 || (clip.cols != 1 && tile_c != 1) || clip.rules.empty() || clip.src_sheet != sheet) return false;
  if (uint64_t{r} + tile_r > s->row_limit || uint64_t{c} + uint64_t{tile_c} * clip.cols > core::kMaxCols) return false;
  const Rect all{r, c, r + tile_r - 1, c + tile_c * clip.cols - 1};
  size_t there = 0, ranges = 0;
  for (const model::CfRule& ex : *s->cond_formats) {
    ranges += ex.ranges.size();
    if (ranges > 4096) return false;  // (rules cut into thousands of ranges: asked a tile, this would be their square)
    there += std::any_of(ex.ranges.begin(), ex.ranges.end(), [&](const Rect& x) { return x.Intersects(all); });
  }
  if (there != clip.rules.size()) return false;
  const auto rebased = [&](model::CfRule x, core::CellPos from, core::CellPos to) {
    x.formula1 = MovedRuleFormula(x.formula1, from, to);
    x.formula2 = MovedRuleFormula(x.formula2, from, to);
    for (auto& th : x.icon_thresholds) th.formula = MovedRuleFormula(th.formula, from, to);
    return x;
  };
  for (const ClipData::Rule& cr : clip.rules) {
    const auto ex = std::find_if(s->cond_formats->begin(), s->cond_formats->end(), [&](const model::CfRule& x) { return x.id == cr.rule.id; });
    if (ex == s->cond_formats->end() || cr.rule.ranges.empty()) return false;
    // the rule holds the cells under the tiles that the copy gives it, and no other of them
    uint64_t given = 0, held = 0;
    for (const Rect& x : cr.rule.ranges) {
      const Rect block = clip.cols == 1 ? all : Rect{all.r0, c + x.c0, all.r1, c + x.c1};
      if (x.r0 != 0 || x.r1 != 0 || std::none_of(ex->ranges.begin(), ex->ranges.end(), [&](const Rect& y) { return y.Contains(block); })) return false;
      given += block.Count();
    }
    for (const Rect& y : ex->ranges) {
      if (y.Intersects(all)) held += (uint64_t{std::min(y.r1, all.r1)} - std::max(y.r0, all.r0) + 1) * (uint64_t{std::min(y.c1, all.c1)} - std::max(y.c0, all.c0) + 1);
    }
    if (given != held) return false;
    const core::CellPos eb{ex->ranges.front().r0, ex->ranges.front().c0};
    const model::CfRule there_is = rebased(*ex, eb, eb);
    // (the first tile and the last: between them the rule's formula moves as the cells do)
    const uint32_t first_col = c + cr.rule.ranges.front().c0;
    for (const core::CellPos at : {core::CellPos{all.r0, first_col}, core::CellPos{all.r1, clip.cols == 1 ? all.c1 : first_col}}) {
      model::CfRule lean = cr.rule;  // (compared without the ranges: they were asked above)
      lean.ranges.clear();
      model::CfRule other = there_is;
      other.ranges.clear();
      if (!model::SameRuleLook(rebased(rebased(lean, cr.base, at), at, eb), other)) return false;
    }
  }
  return true;
}

Document::RunsRules::RunsRules(Document& d, uint32_t sheet, const std::vector<Rect>& dest, bool lanes, bool formats_stay) : d_(d), sheet_(sheet) {
  if (formats_stay) {  // (every paste in the scope leaves the conditional formats alone)
    kept_before_ = d.keep_rules_;
    d.keep_rules_ = true;
    stay_ = true;
  }
  const Sheet* s = d.S(sheet);
  if (dest.size() <= 16 || !s || d.ProtectionApplies(sheet) || !s->pivots->empty() ||
      std::any_of(s->spills->begin(), s->spills->end(), [](const auto& x) { return x.second.cse; })) {
    return;
  }
  const bool rules = !formats_stay && !s->cond_formats->empty() && !d.cf_made_way_ && !d.keep_rules_ && !d.tile_rules_;
  if ((!s->validations->empty() || (lanes && rules)) && !d.validation_fills_) {
    d.validation_fills_ = &fills_;
    waits_ = true;
  }
  if (rules) {
    d.ClearCondFormats(sheet, dest);
    d.cf_made_way_ = true;
    d.tile_rules_ = &made_;
    on_ = true;
  }
  // (a fill along the rows copies each run's source: its rules are written at Done, or stay, so the copies take none.
  // A copy took every range of a rule the runs had cut, for each run)
  if (lanes && waits_ && !d.copy_without_rules_) {
    d.copy_without_rules_ = true;
    lanes_ = true;
  }
}

void Document::RunsRules::Done() {
  if (lanes_) {
    d_.copy_without_rules_ = false;
    lanes_ = false;
    if (on_ && !fills_.empty()) d_.FillCondFormatsMany(sheet_, fills_);
  }
  if (!waits_) return;
  waits_ = false;
  d_.validation_fills_ = nullptr;
  if (!fills_.empty()) d_.FillValidationsMany(sheet_, fills_);
}

Document::RunsRules::~RunsRules() {
  if (waits_) d_.validation_fills_ = nullptr;  // (left without Done: the fills' rules aren't written)
  if (lanes_) d_.copy_without_rules_ = false;
  if (stay_) d_.keep_rules_ = kept_before_;
  if (!on_) return;
  d_.cf_made_way_ = false;
  d_.tile_rules_ = nullptr;
}

bool Document::SameFormatsAcross(uint32_t sheet, const std::vector<std::pair<Rect, Rect>>& src_dest) const {
  const Sheet* s = S(sheet);
  if (!s || s->cond_formats->empty() || src_dest.empty()) return false;
  size_t ranges = 0;
  for (const model::CfRule& r : *s->cond_formats) ranges += r.ranges.size();
  if (ranges > 4096) return false;  // (rules cut into thousands of ranges already: each run asked would be their square)
  for (const model::CfRule& r : *s->cond_formats) {
    const AreaLookup where(r.ranges);
    for (const auto& [src, dest] : src_dest) {
      const bool from = where.Holds(src), to = where.Holds(dest);
      if (from != to || (!from && where.Meets(src)) || (!to && where.Meets(dest))) return false;
    }
  }
  return true;
}

namespace {

// ranges under each other in the same columns are one: a rule cut around the rows a filter shows, and given them back
void JoinDown(std::vector<Rect>* ranges) {
  auto& v = *ranges;
  std::sort(v.begin(), v.end(), [](const Rect& a, const Rect& b) { return std::tie(a.c0, a.c1, a.r0) < std::tie(b.c0, b.c1, b.r0); });
  size_t n = 0;
  for (const Rect& x : v) {
    if (n && v[n - 1].c0 == x.c0 && v[n - 1].c1 == x.c1 && x.r0 <= uint64_t{v[n - 1].r1} + 1) v[n - 1].r1 = std::max(v[n - 1].r1, x.r1);
    else v[n++] = x;
  }
  v.resize(n);
}

// a tile's range beside or under the one before it makes that one longer
void AddRange(std::vector<Rect>* ranges, Rect* before, const Rect& x) {
  if (before && before->c0 == x.c0 && before->c1 == x.c1 && uint64_t{before->r1} + 1 == x.r0) before->r1 = x.r1;
  else if (before && before->r0 == x.r0 && before->r1 == x.r1 && uint64_t{before->c1} + 1 == x.c0) before->c1 = x.c1;
  else ranges->push_back(x);
}

}  // namespace

void Document::PasteRepeated(uint32_t sheet, uint32_t r, uint32_t c, uint32_t tile_r, uint32_t tile_c, const ClipData& clip, PasteMode mode,
                             bool transpose, bool skip_blanks, PasteOp op) {
  // many tiles: the validation rules they bring are written once, after them (PastedValidations)
  if (pasted_validations_ || uint64_t{tile_r} * tile_c <= 64) {
    PasteEachTile(sheet, r, c, tile_r, tile_c, clip, mode, transpose, skip_blanks, op);
    return;
  }
  PastedValidations pasted;
  pasted.sheet = sheet;
  struct Waiting {
    PastedValidations*& slot;
    ~Waiting() { slot = nullptr; }
  } waiting{pasted_validations_};
  pasted_validations_ = &pasted;
  PasteEachTile(sheet, r, c, tile_r, tile_c, clip, mode, transpose, skip_blanks, op);
  pasted_validations_ = nullptr;
  if (!pasted.wholes.empty()) WritePastedValidations(sheet, pasted);
}

void Document::WritePastedValidations(uint32_t sheet, PastedValidations& pasted) {
  ClearValidation(sheet, pasted.wholes);
  for (size_t k = 0; k < pasted.first.size(); ++k) {
    if (pasted.ranges[k].empty()) continue;
    Sheet* s = M(sheet);
    if (!s) return;
    NoteTouched();
    model::DvRule nr = std::move(pasted.first[k]);
    const core::CellPos nb{pasted.ranges[k].front().r0, pasted.ranges[k].front().c0};
    // the same rule as one already there grows that one (as a paste of one tile does)
    auto& vs = s->validations.mut();
    model::DvRule* same = nullptr;
    for (auto it = vs.rbegin(); it != vs.rend() && !same; ++it) {
      if (it->ranges.empty()) continue;
      const core::CellPos eb{it->ranges.front().r0, it->ranges.front().c0};
      std::vector<Rect> held = std::move(it->ranges);  // (compared without their ranges)
      model::DvRule a = nr, b = *it;
      it->ranges = std::move(held);
      a.formula1 = MovedRuleFormula(a.formula1, nb, eb);
      a.formula2 = MovedRuleFormula(a.formula2, nb, eb);
      if (a == b) same = &*it;
    }
    if (!same) {
      nr.ranges = std::move(pasted.ranges[k]);
      vs.push_back(std::move(nr));
      continue;
    }
    for (const Rect& x : pasted.ranges[k]) AddRange(&same->ranges, &same->ranges.back(), x);
    // the rule the tiles were cut out of and given back to is the ranges it was (a range for every run a filter shows
    // and one for each gap between them otherwise); its formulas follow its first cell
    if (same->ranges.size() > 16) {
      const core::CellPos was{same->ranges.front().r0, same->ranges.front().c0};
      JoinDown(&same->ranges);
      const core::CellPos now{same->ranges.front().r0, same->ranges.front().c0};
      if (was.row != now.row || was.col != now.col) RebaseValidation(*same, was, now);
    }
  }
  wb_.dirty = true;
}

void Document::PasteEachTile(uint32_t sheet, uint32_t r, uint32_t c, uint32_t tile_r, uint32_t tile_c, const ClipData& clip, PasteMode mode, bool transpose,
                             bool skip_blanks, PasteOp op) {
  const Sheet* s = S(sheet);
  if (!clip.rows || !clip.cols || !tile_r || !tile_c || !s) return;
  // One copied cell under conditional formats, repeated: where a paste changes nothing in the rules (it carries none,
  // or every cell under the tiles holds the copy's rules already: a cell pasted down its own list's column), its
  // cells go as a plain cell's, in blocks, and the rules stay. A paste a tile, each asking the rules, took 3 s for a
  // column of 300,000 rows
  if (clip.rows == 1 && clip.cols == 1 && uint64_t{tile_r} * tile_c > 256 && !clip.rules.empty() && !keep_rules_ && !transpose) {
    const bool carries = mode == PasteMode::All || mode == PasteMode::NoBorders || mode == PasteMode::AllSourceTheme || mode == PasteMode::AllMergingCf ||
                         mode == PasteMode::Formats;
    if (!carries || (mode != PasteMode::AllMergingCf && RulesHoldAlready(sheet, clip, r, c, tile_r, tile_c))) {
      ClipData bare = clip;
      bare.rules.clear();
      keep_rules_ = true;
      PasteRepeated(sheet, r, c, tile_r, tile_c, bare, mode, transpose, skip_blanks, op);
      keep_rules_ = false;
      return;
    }
  }
  uint32_t rows, cols;  // a tile's, as selected: rows 2:3 repeat every two rows whatever the used range holds of them
  PasteSize(clip, *s, transpose, &rows, &cols);
  if (PasteTooLarge(clip, PasteTiles{tile_r, tile_c, false})) {
    CountBlock(BlockReason::TooLarge);
    block_too_large_ = true;
    block_sheet_ = sheet;
    block_cells_ = Rect{r, c, r, c};
    block_range_ = -1;
    block_python_ = python_call;
    return;
  }
  // a protected sheet that doesn't allow formatting takes the copied contents only: its cells keep their formats (Excel
  // 16, measured 2026-12-12, finder f26-6: the source's bold, 0.00 and red fill came along)
  struct KeepFormats {
    Document& d;
    uint32_t sheet;
    std::vector<std::tuple<uint32_t, uint32_t, uint32_t>> cells;  // row, column, own style
    ~KeepFormats() {
      Sheet* ks = cells.empty() ? nullptr : d.M(sheet);
      if (!ks) return;
      for (const auto& [kr, kc, own] : cells) {
        if (ks->GetOwnStyle(kr, kc) != own) ks->SetStyle(kr, kc, own);
      }
    }
  } keep_formats{*this, sheet, {}};
  if (ProtectionApplies(sheet) && !s->protection->format_cells && mode != PasteMode::Values && mode != PasteMode::Formulas) {
    const Rect whole{r, c, static_cast<uint32_t>(std::min<uint64_t>(uint64_t{r} + uint64_t{rows} * tile_r, s->row_limit) - 1),
                     static_cast<uint32_t>(std::min<uint64_t>(uint64_t{c} + uint64_t{cols} * tile_c, core::kMaxCols) - 1)};
    if (whole.Count() <= 100000) {
      for (uint32_t kr = whole.r0; kr <= whole.r1; ++kr) {
        for (uint32_t kc = whole.c0; kc <= whole.c1; ++kc) keep_formats.cells.emplace_back(kr, kc, s->GetOwnStyle(kr, kc));
      }
    }
  }
  // one cell onto exactly one merged cell: the merged cell stays and holds it (Excel 16, measured 2026-12-12: A2 copied
  // onto B3:C4 merged; finder f17-16 unmerged it and wrote the value into its four cells)
  if (rows == 1 && cols == 1 && uint64_t{tile_r} * tile_c > 1 && clip.merges.empty()) {
    if (const Rect* mg = s->MergeAt(r, c); mg && mg->r0 == r && mg->c0 == c && mg->Rows() == tile_r && mg->Cols() == tile_c) {
      const Rect merged = *mg;
      Paste(sheet, r, c, clip, mode, transpose, skip_blanks, op);
      if (const Sheet* after = S(sheet); after && !after->MergeAt(r, c)) AddMergedArea(sheet, merged);  // (the paste unmerged it)
      return;
    }
  }
  // one copied row (a cell, or a row of cells) repeated down rows a filter hides goes into the rows it shows; a block of
  // several rows fills every row (Excel 16, measured: one cell all three ways, a row of cells by Copy Destination 2026-12-02)
  if (rows == 1 && tile_r > 1 && !clip.cut_down) {
    const Rect dst{r, c, r + tile_r - 1, static_cast<uint32_t>(std::min<uint64_t>(uint64_t{c} + uint64_t{cols} * tile_c, core::kMaxCols) - 1)};
    const std::vector<Rect> shown = FilterShownRuns(*s, {dst});
    if (shown.size() != 1 || !(shown[0] == dst)) {
      // the conditional formats under the runs, where each row's paste would make them go: left as they are where
      // every run holds the copy's rules already (a row pasted down its own list), else made to go for all the runs
      // together, as for a fill over them (RunsRules). A paste a row cut the ranges the rows before had left
      const bool all_like = mode == PasteMode::All || mode == PasteMode::NoBorders || mode == PasteMode::AllSourceTheme;
      const bool make_way = (all_like || mode == PasteMode::Formats) && !sorting_lines_ && !keep_rules_ && !transpose &&
                            (!clip.rules.empty() || !s->cond_formats->empty());
      std::optional<RunsRules> rules;
      if (make_way) {
        // (the block the runs lie in is asked first: a rule that holds all of it as the copy gives it holds each run so,
        // and asking each run moved the rule's formula there and back 120,000 times, half the time of the paste)
        const bool as_they_are = shown.size() > 16 && !clip.rules.empty() &&
                                 (RulesHoldAlready(sheet, clip, shown.front().r0, c, shown.back().r1 - shown.front().r0 + 1, tile_c) ||
                                  std::all_of(shown.begin(), shown.end(), [&](const Rect& x) { return RulesHoldAlready(sheet, clip, x.r0, c, x.r1 - x.r0 + 1, tile_c); }));
        rules.emplace(*this, sheet, shown, /*lanes=*/false, /*formats_stay=*/as_they_are);
      }
      std::unordered_map<uint32_t, uint32_t> made;
      auto* const was_rules = tile_rules_;
      if (!clip.rules.empty() && !tile_rules_) tile_rules_ = &made;
      const bool unmerges = mode == PasteMode::All || mode == PasteMode::Formats || mode == PasteMode::ValuesAndFormats ||
                            mode == PasteMode::AllSourceTheme || mode == PasteMode::AllMergingCf;
      const std::vector<char> unmerged = unmerges ? ClearMergesUnderRuns(sheet, shown, !clip.merges.empty()) : std::vector<char>();
      {
        const Restored<bool> cleared(merges_cleared_);
        for (size_t i = 0; i < shown.size(); ++i) {
          const Rect& run = shown[i];
          merges_cleared_ = cleared.was || (i < unmerged.size() && unmerged[i]);
          for (uint32_t rr = run.r0; rr <= run.r1; ++rr) {
            for (uint32_t j = 0; j < tile_c; ++j) Paste(sheet, rr, c + j * cols, clip, mode, transpose, skip_blanks, op);
          }
        }
      }
      tile_rules_ = was_rules;
      if (rules) rules->Done();
      return;
    }
  }
  // many tiles of plain cells (a cell pasted on a whole column: a million) go as larger blocks of them, not a paste a tile.
  // One copied row's conditional formats and validation rules go down a block with its rows: under a tile a rule is
  // the one above it moved a row, which a paste a tile joined to that one (a row of a list pasted over its 300,000
  // rows took 4 s, each row's paste asking the rules)
  const auto on_the_row = [](const std::vector<Rect>& ranges) {
    return std::all_of(ranges.begin(), ranges.end(), [](const Rect& x) { return x.r0 == 0 && x.r1 == 0; });
  };
  const bool row_rules = clip.rows == 1 && rows == 1 &&
                         std::all_of(clip.rules.begin(), clip.rules.end(), [&](const ClipData::Rule& x) { return on_the_row(x.rule.ranges); }) &&
                         std::all_of(clip.validations.begin(), clip.validations.end(), [&](const ClipData::Validation& x) { return on_the_row(x.rule.ranges); });
  const bool plain = !clip.cut_down && !transpose && clip.merges.empty() && clip.rich.empty() && clip.links.empty() && clip.arrays.empty() &&
                     clip.notes.empty() && ((clip.rules.empty() && clip.validations.empty()) || row_rules);
  if (plain && uint64_t{tile_r} * tile_c > 256) {
    constexpr uint64_t kBlock = 65536;
    ClipData big = clip;
    auto widen = [&](const ClipData& one, uint32_t k) {  // k tiles side by side
      ClipData out = one;
      out.cols = one.cols * k;
      out.cells.clear();
      out.cells.reserve(static_cast<size_t>(out.rows) * out.cols);
      // the table's look (ClipData::look) is laid out as the cells are: left as it was, a paste read past its end and
      // wrote what it found there as a style (a font of 1E-43 points, a number format id of a billion: a frame of half
      // a minute and failed ImGui checks, basics seq698902)
      if (!one.look.empty()) {
        out.look.clear();
        out.look.reserve(out.cells.capacity());
      }
      for (uint32_t i = 0; i < one.rows; ++i) {
        for (uint32_t x = 0; x < k; ++x) {
          out.cells.insert(out.cells.end(), one.cells.begin() + static_cast<std::ptrdiff_t>(i) * one.cols, one.cells.begin() + static_cast<std::ptrdiff_t>(i + 1) * one.cols);
          if (!one.look.empty()) out.look.insert(out.look.end(), one.look.begin() + static_cast<std::ptrdiff_t>(i) * one.cols, one.look.begin() + static_cast<std::ptrdiff_t>(i + 1) * one.cols);
        }
      }
      // (a copied row's rules under each of the tiles: the first tile's ranges stay first, the formulas are theirs)
      const auto across = [&](std::vector<Rect>& ranges) {
        const size_t n = ranges.size();
        for (uint32_t x = 1; x < k; ++x) {
          for (size_t i = 0; i < n; ++i) ranges.push_back(Rect{ranges[i].r0, ranges[i].c0 + x * one.cols, ranges[i].r1, ranges[i].c1 + x * one.cols});
        }
      };
      for (ClipData::Rule& cr : out.rules) across(cr.rule.ranges);
      for (ClipData::Validation& cv : out.validations) across(cv.rule.ranges);
      return out;
    };
    big = widen(clip, tile_c);
    const uint64_t per = uint64_t{big.rows} * big.cols;
    const uint32_t down = static_cast<uint32_t>(std::clamp<uint64_t>(kBlock / std::max<uint64_t>(per, 1), 1, tile_r));
    ClipData block = big;
    for (uint32_t k = 1; k < down; ++k) {
      block.cells.insert(block.cells.end(), big.cells.begin(), big.cells.end());
      if (!big.look.empty()) block.look.insert(block.look.end(), big.look.begin(), big.look.end());
    }
    block.rows = big.rows * down;
    const auto rules_down = [](ClipData& b) {  // (the copied row's rules, over the block's rows)
      for (ClipData::Rule& x : b.rules) {
        for (Rect& a : x.rule.ranges) a.r1 = b.rows - 1;
      }
      for (ClipData::Validation& x : b.validations) {
        for (Rect& a : x.rule.ranges) a.r1 = b.rows - 1;
      }
    };
    rules_down(block);
    const bool was = syncing_tables_;
    syncing_tables_ = true;
    std::unordered_map<uint32_t, uint32_t> made;  // (the blocks' rules are one rule, as the tiles' were)
    auto* const was_rules = tile_rules_;
    if (!block.rules.empty() && !tile_rules_) tile_rules_ = &made;
    uint32_t done = 0;
    for (; done + down <= tile_r; done += down) Paste(sheet, r + done * rows, c, block, mode, transpose, skip_blanks, op);
    if (done < tile_r) {
      block.rows = big.rows * (tile_r - done);
      block.cells.resize(static_cast<size_t>(block.rows) * block.cols);
      if (!block.look.empty()) block.look.resize(block.cells.size());
      rules_down(block);
      Paste(sheet, r + done * rows, c, block, mode, transpose, skip_blanks, op);
    }
    tile_rules_ = was_rules;
    syncing_tables_ = was;
    if (!was) SyncTableHeaders(sheet);
    return;
  }
  // a table's headers made text once after the tiles, not after each (a paste per tile over a wide table synced every
  // header at each one, as Fill Right did: basics seq308046)
  const bool was = syncing_tables_;
  syncing_tables_ = true;
  // the merged areas under all the tiles go once, before them: each paste took those under its own tile out of the
  // whole list, and the list grew by the tiles' own, so a merged block repeated down a column (Ctrl+D under B9:C10
  // merged over B9:C1048576, half a million tiles) was quadratic and froze (basics seq547522)
  const bool was_cleared = merges_cleared_;
  if (uint64_t{tile_r} * tile_c > 1 && !clip.merges.empty() && (mode == PasteMode::All || mode == PasteMode::Formats || mode == PasteMode::ValuesAndFormats ||
                                                       mode == PasteMode::AllSourceTheme || mode == PasteMode::AllMergingCf)) {
    if (S(sheet)) {
      const Rect all{r, c, static_cast<uint32_t>(std::min<uint64_t>(uint64_t{r} + uint64_t{tile_r} * rows - 1, UINT32_MAX)),
                     static_cast<uint32_t>(std::min<uint64_t>(uint64_t{c} + uint64_t{tile_c} * cols - 1, core::kMaxCols - 1))};
      // only when every tile will be pasted: a refused tile (protection, an array) keeps what is under it
      if (!Refuse(sheet, &all)) {
        auto& m = M(sheet)->merges.mut();
        m.erase(std::remove_if(m.begin(), m.end(), [&](const Rect& x) { return x.Intersects(all); }), m.end());
        merges_cleared_ = true;
      }
    }
  }
  std::unordered_map<uint32_t, uint32_t> made;
  auto* const was_rules = tile_rules_;
  if (uint64_t{tile_r} * tile_c > 1 && !clip.rules.empty() && !tile_rules_) tile_rules_ = &made;
  for (uint32_t i = 0; i < tile_r; ++i) {
    for (uint32_t j = 0; j < tile_c; ++j) Paste(sheet, r + i * rows, c + j * cols, clip, mode, transpose, skip_blanks, op);
  }
  tile_rules_ = was_rules;
  merges_cleared_ = was_cleared;
  syncing_tables_ = was;
  if (!was) SyncTableHeaders(sheet);
}

Rect Document::Paste(uint32_t sheet, uint32_t r, uint32_t c, const ClipData& clip, PasteMode mode, bool transpose, bool skip_blanks, PasteOp op) {
  // whole rows / columns of the clipboard's copy (or a block cut down to the used range) paste as selected: the cells past
  // the used range are blanks that empty the destination's. Only the used part was pasted, so a column of 5 rows pasted on
  // one of 20 left its rows 6:20, and a whole sheet copied onto another left the rest of that one (Excel 16, measured
  // 2026-12-02)
  Rect whole{r, c, r + std::max<uint32_t>(1, transpose ? clip.cols : clip.rows) - 1, c + std::max<uint32_t>(1, transpose ? clip.rows : clip.cols) - 1};
  const bool to_end = clip.cut_down && clip.carry_notes && !clip.cut && !transpose && clip.rows && clip.cols && S(sheet);
  if (to_end) {
    uint32_t h, w;
    PasteSize(clip, *S(sheet), false, &h, &w);
    whole.r1 = static_cast<uint32_t>(std::min<uint64_t>(uint64_t{r} + h, S(sheet)->row_limit) - 1);
    whole.c1 = static_cast<uint32_t>(std::min<uint64_t>(uint64_t{c} + w, core::kMaxCols) - 1);
    whole.r1 = std::max(whole.r1, r + clip.rows - 1);
    whole.c1 = std::max(whole.c1, c + clip.cols - 1);
  }
  {
    const Rect& want = whole;
    if (Refuse(sheet, &want) || (clip.cut && Refuse(clip.src_sheet, &clip.src))) return Rect::Cell(r, c);
    // an operation or Skip Blanks writes the array's cells one by one, or only some of them (doc_fuzz --more seed
    // 22650345: Skip Blanks over all of an array wrote one cell of it, and the array stayed over the rest)
    if ((op != PasteOp::None || skip_blanks) && mode != PasteMode::Formats && RefuseArrayOperation(sheet, want)) return Rect::Cell(r, c);
  }
  if (clip.rows == 0 || clip.cols == 0) return Rect::Cell(r, c);
  // a protected sheet keeps what protects each cell: what a paste writes is the cells' contents and look, never their
  // Locked or Hidden (Excel 16, measured 2026-12-12: A1 copied onto the unlocked B2 leaves B2 unlocked; finder f26-6
  // locked it, and the input cell refused every entry after). Put back after the paste, whatever path it ends by
  struct KeepProtection {
    Document& d;
    uint32_t sheet;
    std::vector<std::tuple<uint32_t, uint32_t, bool, bool>> cells;
    ~KeepProtection() {
      Sheet* ks = cells.empty() ? nullptr : d.M(sheet);
      if (!ks) return;
      for (const auto& [kr, kc, locked, hidden] : cells) {
        model::Style st = d.wb_.styles->Get(ks->GetStyle(kr, kc));
        if (st.locked == locked && st.hidden == hidden) continue;
        st.locked = locked;
        st.hidden = hidden;
        const uint32_t id = d.wb_.styles.mut().Intern(st);
        ks = d.M(sheet);
        ks->ShowStyle(kr, kc, id);
      }
    }
  } keep_protection{*this, sheet, {}};
  if (const Sheet* ps = S(sheet); ps && ps->protection->on && whole.Count() <= 100000 && mode != PasteMode::Values && mode != PasteMode::Formulas) {
    const auto& tbl = *wb_.styles;
    for (uint32_t kr = whole.r0; kr <= std::min(whole.r1, ps->row_limit - 1); ++kr) {
      for (uint32_t kc = whole.c0; kc <= whole.c1; ++kc) {
        const model::Style& st = tbl.Get(ps->GetStyle(kr, kc));
        keep_protection.cells.emplace_back(kr, kc, st.locked, st.hidden);
      }
    }
  }
  const uint32_t rows = transpose ? clip.cols : clip.rows, cols = transpose ? clip.rows : clip.cols;
  if (uint64_t{c} + cols > core::kMaxCols) return Rect::Cell(r, c);
  EnsureRowLimit(sheet, r + rows - 1);
  Sheet* s = M(sheet);
  if (!s) return Rect::Cell(r, c);
  const Rect dest{r, c, r + rows - 1, c + cols - 1};
  // a rule formula written for one first cell, written for another (relative references move with it)
  auto moved = [&](const std::string& f, core::CellPos from, core::CellPos to) { return MovedRuleFormula(f, from, to); };
  // Paste Special > Comments and Notes / Validation, and the notes and validation that come with All
  const bool all_like = mode == PasteMode::All || mode == PasteMode::NoBorders || mode == PasteMode::AllSourceTheme || mode == PasteMode::AllMergingCf;
  auto paste_notes = [&] {
    if (clip.notes.empty()) return;
    NoteTouched();
    auto& notes = M(sheet)->notes.mut();
    for (const auto& [k, n] : clip.notes) {
      const uint32_t i = static_cast<uint32_t>(k >> 16), j = static_cast<uint32_t>(k & 0xFFFF);
      const uint32_t dr = r + (transpose ? j : i), dc = c + (transpose ? i : j);
      notes[(uint64_t{dr} << 16) | dc] = n;
    }
    wb_.dirty = true;
  };
  auto paste_validation = [&] {
    if (pasted_validations_ && pasted_validations_->sheet == sheet) {  // one of many tiles: written after the last (PasteRepeated)
      PastedValidations& p = *pasted_validations_;
      AddRange(&p.wholes, p.wholes.empty() ? nullptr : &p.wholes.back(), whole);
      if (p.first.size() < clip.validations.size()) {
        p.first.resize(clip.validations.size());
        p.ranges.resize(clip.validations.size());
      }
      for (size_t k = 0; k < clip.validations.size(); ++k) {
        const ClipData::Validation& cv = clip.validations[k];
        std::vector<Rect>& to = p.ranges[k];
        const size_t before = to.size(), n = cv.rule.ranges.size();
        for (size_t i = 0; i < n; ++i) {
          const Rect& x = cv.rule.ranges[i];
          const Rect placed = transpose ? Rect{r + x.c0, c + x.r0, r + x.c1, c + x.r1} : Rect{x.r0 + r, x.c0 + c, x.r1 + r, x.c1 + c};
          AddRange(&to, before >= n ? &to[before - n + i] : nullptr, placed);  // (the same range of the tile before)
        }
        if (before || to.empty()) continue;
        model::DvRule nr = cv.rule;
        nr.ranges.clear();
        if (!transpose) {
          const core::CellPos nb{to.front().r0, to.front().c0};
          nr.formula1 = moved(nr.formula1, cv.base, nb);
          nr.formula2 = moved(nr.formula2, cv.base, nb);
        }
        p.first[k] = std::move(nr);
      }
      return;
    }
    ClearValidation(sheet, whole);
    if (clip.validations.empty()) return;
    NoteTouched();
    for (const ClipData::Validation& cv : clip.validations) {
      model::DvRule nr = cv.rule;
      for (Rect& x : nr.ranges) {
        x = transpose ? Rect{r + x.c0, c + x.r0, r + x.c1, c + x.r1} : Rect{x.r0 + r, x.c0 + c, x.r1 + r, x.c1 + c};
      }
      const core::CellPos nb{nr.ranges.front().r0, nr.ranges.front().c0};
      if (!transpose) {
        nr.formula1 = moved(nr.formula1, cv.base, nb);
        nr.formula2 = moved(nr.formula2, cv.base, nb);
      }
      // the same rule as one already there (its formulas read from that rule's first cell) grows that one, its range
      // beside the last one making it longer: a paste a tile (one cell over 50,000) added a rule at each, and every
      // tile's ClearValidation walked them all
      auto& vs = M(sheet)->validations.mut();
      model::DvRule* same = nullptr;
      for (auto it = vs.rbegin(); it != vs.rend() && !same; ++it) {
        if (it->ranges.empty()) continue;
        const core::CellPos eb{it->ranges.front().r0, it->ranges.front().c0};
        model::DvRule a = nr, b = *it;
        a.ranges.clear();
        b.ranges.clear();
        a.formula1 = moved(a.formula1, nb, eb);
        a.formula2 = moved(a.formula2, nb, eb);
        if (a == b) same = &*it;
      }
      if (!same) {
        vs.push_back(std::move(nr));
        continue;
      }
      for (const Rect& x : nr.ranges) {
        Rect* last = &same->ranges.back();
        if (last->r0 == x.r0 && last->r1 == x.r1 && uint64_t{last->c1} + 1 == x.c0) last->c1 = x.c1;
        else if (last->c0 == x.c0 && last->c1 == x.c1 && uint64_t{last->r1} + 1 == x.r0) last->r1 = x.r1;
        else same->ranges.push_back(x);
      }
    }
    wb_.dirty = true;
  };
  if (mode == PasteMode::Comments || mode == PasteMode::Validation) {
    if (mode == PasteMode::Comments) paste_notes();
    else paste_validation();
    MarkChanged(sheet, dest, kSrcUser);
    return dest;
  }
  if (mode == PasteMode::ColumnWidths) {
    // only the widths of the copied columns
    for (uint32_t j = 0; j < cols && j < clip.col_widths.size(); ++j) {
      if (!transpose) SetColWidth(sheet, c + j, c + j, clip.col_widths[j]);
    }
    return dest;
  }
  const bool want_values = mode != PasteMode::Formats;
  const bool want_formulas = all_like || mode == PasteMode::Formulas || mode == PasteMode::FormulasAndFormats;
  // only the number format of the copied style: Formulas / Values and number formats (Microsoft's Paste Special
  // documentation: "only values and number format options"; the values' kind took the font, fill and borders too)
  const bool numfmt_only = mode == PasteMode::FormulasAndFormats || mode == PasteMode::ValuesAndFormats;
  const bool want_styles = all_like || mode == PasteMode::Formats || mode == PasteMode::ValuesAndFormats || numfmt_only;

  if (want_styles && mode != PasteMode::NoBorders && !merges_cleared_) {
    // existing merged areas at the destination are removed (PasteRepeated did it for all its tiles at once)
    auto& m = s->merges.mut();
    m.erase(std::remove_if(m.begin(), m.end(), [&](const Rect& x) { return x.Intersects(dest); }), m.end());
  }
  const bool line_styles = to_end && want_styles && !numfmt_only && mode != PasteMode::NoBorders;
  if (to_end && whole.Count() > dest.Count()) {
    if (line_styles) {
      auto& m = M(sheet)->merges.mut();
      m.erase(std::remove_if(m.begin(), m.end(), [&](const Rect& x) { return x.Intersects(whole); }), m.end());
    }
    if (want_values && op == PasteOp::None && !skip_blanks) {
      std::vector<Rect> arrays;  // an array it covers goes whole, not in parts
      for (const auto& [k, sp] : *S(sheet)->spills) {
        if (sp.cse && whole.Contains(sp.rect) && sp.rect.Intersects(dest)) arrays.push_back(sp.rect);
      }
      for (const Rect& a : arrays) ClearContents(sheet, a);
      if (whole.r1 > dest.r1) ClearContents(sheet, Rect{dest.r1 + 1, whole.c0, whole.r1, whole.c1});
      if (whole.c1 > dest.c1) ClearContents(sheet, Rect{dest.r0, dest.c1 + 1, dest.r1, whole.c1});
    }
    if (line_styles) ClearFormats(sheet, whole, mode != PasteMode::AllMergingCf);
    s = M(sheet);
  }
  if (line_styles) {
    if (clip.line_rows.count && c == 0) {
      PutLines(sheet, true, r, clip.line_rows, false, true);
      // over the columns that have a format of their own too
      for (const ClipLines::Line& l : clip.line_rows.lines) {
        if (!l.style || clip.line_cols.count || uint64_t{r} + l.off >= S(sheet)->row_limit) continue;
        for (const auto& [cc, id] : *S(sheet)->col_styles) M(sheet)->ShowStyle(r + l.off, cc, l.style);
      }
    }
    if (clip.line_cols.count && r == 0) {
      PutLines(sheet, false, c, clip.line_cols, false, true);
      // where a row has a format of its own the cells show the column's, or none
      for (const ClipLines::Line& l : clip.line_cols.lines) {
        if (!l.style || clip.line_rows.count || c + l.off >= core::kMaxCols) continue;
        for (const auto& [rr, id] : *S(sheet)->row_styles) M(sheet)->ShowStyle(rr, c + l.off, l.style);
      }
    }
    // the cells past the copied ones show the formats of the rows (columns) that crossed the copied lines there
    if (uint64_t{clip.cross_rows.size()} * whole.Cols() <= 1'000'000 && r == 0) {
      for (const auto& [rr, id] : clip.cross_rows) {
        for (uint32_t cc = rr <= dest.r1 ? dest.c1 + 1 : whole.c0; cc <= whole.c1; ++cc) M(sheet)->ShowStyle(rr, cc, id);
      }
    }
    if (uint64_t{clip.cross_cols.size()} * whole.Rows() <= 1'000'000 && c == 0) {
      const auto& own = *S(sheet)->row_styles;
      for (uint32_t rr = whole.r0; rr <= whole.r1 && !clip.cross_cols.empty(); ++rr) {
        if (const auto it = own.find(rr); it != own.end() && it->second != model::kStyleOwnNormal) continue;
        for (const auto& [cc, id] : clip.cross_cols) {
          if (cc > dest.c1 || rr > dest.r1) M(sheet)->ShowStyle(rr, cc, id);
        }
      }
    }
    s = M(sheet);
  }
  auto& table = wb_.styles.mut();
  // the copied table's look goes with the cells to a place outside every table (ClipData::look)
  const Rect pasted_at{r, c, r + (transpose ? clip.cols : clip.rows) - 1, c + (transpose ? clip.rows : clip.cols) - 1};
  // (cells right beside a table or right under it are taken into it as it grows over them: no look of their own,
  // key_diff case 4952: Ctrl+R from a table's header into E1 beside it leaves E1 unformatted in Excel 16)
  const bool with_look = !clip.look.empty() && clip.look.size() == clip.cells.size() && !filling && !ui_fill && std::none_of(s->tables->begin(), s->tables->end(), [&](const model::Table& t) {
    const bool beside = t.range.c1 + 1 == pasted_at.c0 && pasted_at.r0 <= t.range.r1 && t.range.r0 <= pasted_at.r1;
    const bool under = t.range.r1 + 1 == pasted_at.r0 && pasted_at.c0 <= t.range.c1 && t.range.c0 <= pasted_at.c1;
    return t.range.Intersects(pasted_at) || beside || under;
  });
  for (uint32_t i = 0; i < clip.rows; ++i) {
    for (uint32_t j = 0; j < clip.cols; ++j) {
      const ClipCell& cc = clip.cells[static_cast<size_t>(i) * clip.cols + j];
      const uint32_t dr = r + (transpose ? j : i), dc = c + (transpose ? i : j);
      if (skip_blanks && cc.value.IsEmpty() && !cc.formula) continue;
      s = M(sheet);
      // the copied formula as it goes into this cell; onto a table's header, the value the copied cell shows, made the
      // header's text (Excel 16, measured 2026-12-12, finder f17-21: Fill Up of =B2*C2 into the header gave "0", not 15)
      const bool onto_header = cc.formula && std::any_of(s->tables->begin(), s->tables->end(), [&](const model::Table& t) {
        return t.header && t.range.r0 == dr && t.range.c0 <= dc && dc <= t.range.c1;
      });
      const bool src_formula = cc.formula && want_formulas && !onto_header;
      const auto* f = src_formula ? static_cast<const formula::CompiledFormula*>(cc.formula.get()) : nullptr;
      formula::Node copy;
      bool own = false;  // copy differs from the copied formula (transposed, #REF!): interned on its own
      if (f) {
        copy = f->root;
        if (transpose) {
          TransposeRefs(copy, clip, i, j, r, c);
          own = true;
        }
        own = FixOutOfBounds(copy, core::CellPos{dr, dc}, s->row_limit) || own;
        // a structured reference without its table's name ([Total]) means the table the copied cell was in: outside
        // that table it takes the name (Excel 16, measured by keys 2026-12-12, finder f17-10: a totals row filled under
        // the table is =SUBTOTAL(109,Table1[Total]); without the name it was an error)
        if (const Sheet* ss = S(clip.src_sheet); ss && !ss->tables->empty()) {
          const uint32_t sr = clip.src.r0 + i, scc = clip.src.c0 + j;
          for (const model::Table& tb : *ss->tables) {
            if (!tb.range.Contains(sr, scc) || (clip.src_sheet == sheet && tb.range.Contains(dr, dc))) continue;
            std::function<void(formula::Node&)> name = [&](formula::Node& nd) {
              if (nd.kind == formula::NK::StructRef && nd.str.empty()) {
                nd.str = tb.name;
                own = true;
              }
              for (auto& k : nd.kids) name(k);
            };
            name(copy);
            break;
          }
        }
      }
      bool combined = false;
      if (want_values && op != PasteOp::None) {
        // Excel (measured): the cell's number (text that reads as a number, a blank as 0) or its formula, as (formula),
        // is combined with the copied number, or with the copied formula as (formula): 5 and =1+1 give =5+(1+1). Other
        // text, TRUE / FALSE and errors stay where they are, in the cell and in the copy (the cell keeps its value)
        combined = true;
        const char sign = op == PasteOp::Add ? '+' : op == PasteOp::Subtract ? '-' : op == PasteOp::Multiply ? '*' : '/';
        auto number_text = [](double x) {
          char num[40];
          std::snprintf(num, sizeof(num), "%.15g", x);
          return std::string(num);
        };
        auto as_number = [](const Value& v, double* out) {
          if (v.IsEmpty()) {
            *out = 0;
            return true;
          }
          if (v.IsNumeric()) {
            *out = v.AsDouble();
            return true;
          }
          if (v.IsString()) {
            const Value n = formula::ParseInput(v.str()).value;
            if (n.IsNumeric()) {
              *out = n.AsDouble();
              return true;
            }
          }
          return false;
        };
        const bool dest_formula = s->GetFormula(dr, dc) != 0;
        double x = 0;
        std::string dest_text;
        if (dest_formula) dest_text = "(" + GetFormulaA1(sheet, dr, dc).substr(1) + ")";  // text without the =
        else if (as_number(s->GetValue(dr, dc), &x)) dest_text = number_text(x);
        double b = 0;
        if (dest_text.empty()) {
          // text, a logical value or an error in the cell: it stays
        } else if (f) {
          SetFormula(sheet, dr, dc, dest_text + sign + "(" + formula::ToA1(copy, core::CellPos{dr, dc}, this) + ")");
          s = M(sheet);
        } else if (as_number(cc.value, &b)) {
          if (dest_formula) {
            SetFormula(sheet, dr, dc, dest_text + sign + number_text(b));
            s = M(sheet);
          } else {
            Value out;
            switch (op) {
              case PasteOp::Add: out = Value::Number(x + b); break;
              case PasteOp::Subtract: out = Value::Number(x - b); break;
              case PasteOp::Multiply: out = Value::Number(x * b); break;
              default: out = b == 0 ? Value::Error(core::Err::Div0) : Value::Number(x / b); break;
            }
            s->SetValue(dr, dc, out);
          }
        }
      }
      if (want_values && !combined) {
        if (s->GetFormula(dr, dc)) {
          UnregisterFormulaCell(sheet, dr, dc);
          s->SetFormula(dr, dc, 0);
        }
        if (f) {
          uint32_t id;
          if (own) {
            id = InternFormula(std::move(copy));
          } else {
            auto it = formula_ids_.find(f->key);
            id = it != formula_ids_.end() ? it->second : InternFormula(std::move(copy));
          }
          s = M(sheet);
          s->SetValue(dr, dc, cc.value);
          s->SetFormula(dr, dc, id);
          RegisterFormulaCell(sheet, dr, dc, id);
          // a copied formula a circular reference keeps uncalculated shows the value it was copied with, not a typed
          // formula's 0 (Excel 16, measured: =$A$1*2 copied beside a cycle shows 10)
          fresh_formulas_.erase(Key(sheet, dr, dc));
          // manual calculation: a pasted or filled formula shows the value it was copied with until F9, unlike one typed
          // (Excel 16, measured 2026-12-10, finder f13-2: Fill Down of =A1*2 shows 10 in every cell)
        } else {
          s->SetValue(dr, dc, cc.value);
        }
      }
      if (want_styles) {
        Style st = with_look ? clip.look[static_cast<size_t>(i) * clip.cols + j] : cc.has_style ? cc.style : Style{};
        if (numfmt_only) {
          const uint32_t fmt = st.numfmt;
          st = table.Get(s->GetStyle(dr, dc));
          st.numfmt = fmt;
        }
        if (mode == PasteMode::NoBorders) {
          const Style& cur = table.Get(s->GetStyle(dr, dc));
          for (int e = 0; e < model::kEdgeCount; ++e) st.border[e] = cur.border[e];
        }
        if (mode == PasteMode::AllSourceTheme) {
          // the copied theme colors stay the colors they showed where they were copied
          for (uint32_t* col : {&st.font_color, &st.fill_color, &st.pattern_color, &st.gradient_color2}) {
            if (*col >> 24) *col = model::ResolveColor(*col);
          }
          for (auto& b : st.border) {
            if (b.color >> 24) b.color = model::ResolveColor(b.color);
          }
        }
        const uint32_t id = table.Intern(st);
        s->ShowStyle(dr, dc, id);
      }
    }
  }
  if (want_values && want_formulas && op == PasteOp::None && !transpose && !skip_blanks) {
    // the parts of Ctrl+Shift+Enter arrays: an array each, as Excel pastes them (its cells were written as values)
    for (const ClipData::ArrayPart& part : clip.arrays) {
      const Rect to{r + part.rect.r0, c + part.rect.c0, r + part.rect.r1, c + part.rect.c1};
      const auto* f = static_cast<const formula::CompiledFormula*>(part.formula.get());
      if (!f) continue;
      formula::Node copy = f->root;
      FixOutOfBounds(copy, core::CellPos{to.r0, to.c0}, M(sheet)->row_limit);
      SetArrayFormula(sheet, to, formula::ToA1(copy, core::CellPos{to.r0, to.c0}, this), nullptr, kSrcUser);
    }
    s = M(sheet);
  }
  if (want_styles && mode != PasteMode::NoBorders) {
    // a merged area that lands on a table's cells isn't made: the table holds no merged cells, and Excel 16 pastes
    // or moves the cells there unmerged (measured: Copy and Cut Destination of G7:H9 merged onto a table's cells)
    const auto& tabs = *s->tables;
    auto& m = s->merges.mut();
    for (const Rect& mr : clip.merges) {
      const Rect x = transpose ? Rect{r + mr.c0, c + mr.r0, r + mr.c1, c + mr.r1} : Rect{r + mr.r0, c + mr.c0, r + mr.r1, c + mr.c1};
      if (std::none_of(tabs.begin(), tabs.end(), [&](const model::Table& t) { return t.range.Intersects(x); })) m.push_back(x);
    }
  }
  // conditional formatting comes with the formats (not transposed): the destination's rules make way, each copied
  // rule is placed on the pasted cells, and a rule that is the same as one already there grows that one
  // (a sort leaves them on their cells: each line it moved cut a hole into every rule, 50,000 lines took 13 s)
  if (want_styles && !sorting_lines_ && !keep_rules_ && mode != PasteMode::ValuesAndFormats && !numfmt_only && !transpose &&
      (!clip.rules.empty() || !s->cond_formats->empty())) {
    // a copy (the clipboard's, Copy Destination) joins the rule it came from only when the pasted cells make one line
    // with it (B2:B7 pasted on B8, B2:D2 on E2) or land on it; anywhere else it is a rule of its own, first, though an
    // alike rule is there (Excel 16, measured 2026-12-02: 40 copies). A fill grows the alike rule that is there
    const bool copy = clip.carry_notes && mode != PasteMode::AllMergingCf;
    std::unordered_map<uint32_t, std::vector<Rect>> came_from;  // a copied rule's ranges before the destination made way
    // (a later tile, the rule of each copied rule found already: its ranges aren't asked for again)
    const bool found = tile_rules_ && std::all_of(clip.rules.begin(), clip.rules.end(), [&](const ClipData::Rule& cr) { return tile_rules_->count(cr.rule.id) != 0; });
    if (copy && clip.src_sheet == sheet && !found) {
      for (const ClipData::Rule& cr : clip.rules) {
        for (const model::CfRule& ex : *s->cond_formats) {
          if (ex.id == cr.rule.id) came_from[ex.id] = ex.ranges;
        }
      }
    }
    auto rebased = [&](model::CfRule x, core::CellPos from, core::CellPos to) {
      x.formula1 = moved(x.formula1, from, to);
      x.formula2 = moved(x.formula2, from, to);
      for (auto& t : x.icon_thresholds) t.formula = moved(t.formula, from, to);
      return x;
    };
    // The pasted cells are under the copied rules already, each as the copy would have it, and under no other rule (a
    // cell copied and pasted down its own list's column): the rules stay as they are. Each pasted cell made way and
    // was taken in again, which cut the rule's range around it: a cell pasted over a column of 30,000 rows took 36 s,
    // of 300,000 an hour
    // (a fill's cells too: filled down its own list, a rule stays the one range it is)
    bool as_it_is = clip.src_sheet == sheet && !clip.rules.empty() && mode != PasteMode::AllMergingCf && !cf_made_way_;
    if (as_it_is) {
      size_t there = 0, ranges = 0;
      for (const model::CfRule& ex : *s->cond_formats) {
        ranges += ex.ranges.size();
        if (ranges > 4096) break;  // (rules cut into thousands of ranges: asked a tile, this would be their square)
        there += std::any_of(ex.ranges.begin(), ex.ranges.end(), [&](const Rect& x) { return x.Intersects(whole); });
      }
      as_it_is = ranges <= 4096 && there == clip.rules.size();
    }
    for (size_t k = 0; as_it_is && k < clip.rules.size(); ++k) {
      const ClipData::Rule& cr = clip.rules[k];
      const auto ex = std::find_if(s->cond_formats->begin(), s->cond_formats->end(), [&](const model::CfRule& x) { return x.id == cr.rule.id; });
      as_it_is = ex != s->cond_formats->end() && !ex->ranges.empty() && !cr.rule.ranges.empty();
      if (!as_it_is) break;
      model::CfRule nr = cr.rule;
      for (Rect& x : nr.ranges) x = Rect{x.r0 + r, x.c0 + c, x.r1 + r, x.c1 + c};
      const core::CellPos nb{nr.ranges.front().r0, nr.ranges.front().c0}, eb{ex->ranges.front().r0, ex->ranges.front().c0};
      nr = rebased(nr, cr.base, nb);
      as_it_is = model::SameRuleLook(rebased(nr, nb, eb), rebased(*ex, eb, eb));
      uint64_t given = 0, held = 0;  // the cells the copy gives the rule, and those it holds of the pasted ones
      for (const Rect& x : nr.ranges) {
        given += x.Count();
        as_it_is = as_it_is && std::any_of(ex->ranges.begin(), ex->ranges.end(), [&](const Rect& y) { return y.Contains(x); });
      }
      for (const Rect& y : ex->ranges) {
        if (y.Intersects(whole)) {
          held += (uint64_t{std::min(y.r1, whole.r1)} - std::max(y.r0, whole.r0) + 1) * (uint64_t{std::min(y.c1, whole.c1)} - std::max(y.c0, whole.c0) + 1);
        }
      }
      as_it_is = as_it_is && given == held;
    }
    // All merging conditional formats: the destination's rules stay and the copied ones are added
    if (mode != PasteMode::AllMergingCf && !as_it_is && !cf_made_way_) ClearCondFormats(sheet, whole);
    auto tidy = [&](model::CfRule& y) { TidyRuleAreas(y); };
    // the areas make one row or one column without a gap (none of them overlap: the pasted cells made way)
    auto one_line = [](const std::vector<Rect>& a, const std::vector<Rect>& b) {
      Rect box = a.empty() ? b.front() : a.front();
      uint64_t cells = 0;
      for (const auto* v : {&a, &b}) {
        for (const Rect& x : *v) box = box.Union(x), cells += uint64_t{x.Rows()} * x.Cols();
      }
      return (box.r0 == box.r1 || box.c0 == box.c1) && cells == uint64_t{box.Rows()} * box.Cols();
    };
    // each new rule goes on top: taken from the last up, the copies keep the order the source had them (Excel 16,
    // measured 2026-12-12; finder f18-9 swapped two rules' priority at the destination)
    for (auto cit = clip.rules.rbegin(); cit != clip.rules.rend() && !as_it_is; ++cit) {
      const ClipData::Rule& cr = *cit;
      bool grown = false;
      Sheet* ws = M(sheet);
      if (tile_rules_) {  // a later tile of the same copy or fill: the rule the first tile made or grew
        const auto t = tile_rules_->find(cr.rule.id);
        if (t != tile_rules_->end()) {
          for (auto& y : ws->cond_formats.mut()) {
            if (y.id != t->second) continue;
            // (a tile under or beside the last one makes that range longer: a range a tile, past the 64 that are
            // tidied, was 300,000 of them down a column, which every later tile's making way walked)
            for (const Rect& at : cr.rule.ranges) {
              const Rect x{at.r0 + r, at.c0 + c, at.r1 + r, at.c1 + c};
              Rect* last = y.ranges.empty() ? nullptr : &y.ranges.back();
              if (last && last->r0 == x.r0 && last->r1 == x.r1 && uint64_t{last->c1} + 1 == x.c0) last->c1 = x.c1;
              else if (last && last->c0 == x.c0 && last->c1 == x.c1 && uint64_t{last->r1} + 1 == x.r0) last->r1 = x.r1;
              else y.ranges.push_back(x);
            }
            tidy(y);
            grown = true;
          }
          if (grown) {
            NoteTouched();
            continue;
          }
        }
      }
      // (the rule written for the pasted cells: not asked for where a tile before made or grew it)
      model::CfRule nr = cr.rule;
      for (Rect& x : nr.ranges) x = Rect{x.r0 + r, x.c0 + c, x.r1 + r, x.c1 + c};
      const core::CellPos nb{nr.ranges.front().r0, nr.ranges.front().c0};
      nr = rebased(nr, cr.base, nb);
      if (copy) {
        const auto was = came_from.find(cr.rule.id);
        for (const model::CfRule& ex : *ws->cond_formats) {
          if (was == came_from.end() || ex.id != cr.rule.id || ex.ranges.empty()) continue;
          const core::CellPos eb{ex.ranges.front().r0, ex.ranges.front().c0};
          if (!model::SameRuleLook(rebased(nr, nb, eb), rebased(ex, eb, eb))) break;
          const bool landed = std::any_of(nr.ranges.begin(), nr.ranges.end(), [&](const Rect& x) {
            return std::any_of(was->second.begin(), was->second.end(), [&](const Rect& w) { return w.Intersects(x); });
          });
          if (!landed && !one_line(ex.ranges, nr.ranges)) break;
          NoteTouched();
          for (auto& y : ws->cond_formats.mut()) {
            if (y.id != cr.rule.id) continue;
            y.ranges.insert(y.ranges.end(), nr.ranges.begin(), nr.ranges.end());
            tidy(y);
          }
          grown = true;
          break;
        }
        if (grown && tile_rules_) tile_rules_->emplace(cr.rule.id, cr.rule.id);
        if (!grown) {
          nr.id = 0;
          const uint32_t made = AddCondFormat(sheet, std::move(nr));
          if (tile_rules_ && made) tile_rules_->emplace(cr.rule.id, made);
        }
        continue;
      }
      for (const model::CfRule& ex : *ws->cond_formats) {
        if (ex.ranges.empty()) continue;
        const core::CellPos eb{ex.ranges.front().r0, ex.ranges.front().c0};
        if (!model::SameRuleLook(rebased(nr, nb, eb), rebased(ex, eb, eb))) continue;
        const uint32_t eid = ex.id;  // ex goes away when the rules are copied for writing
        NoteTouched();
        for (auto& y : ws->cond_formats.mut()) {
          if (y.id != eid) continue;
          // a range beside the rule's last one, as high (wide), makes it longer: a fill pastes a line at a time,
          // and a rect a column across Fill Right of the whole width made 16,383 ranges that every paste's
          // ClearCondFormats walked (seconds, doc_fuzz --wide --more seed 91473)
          for (const Rect& x : nr.ranges) {
            Rect* last = y.ranges.empty() ? nullptr : &y.ranges.back();
            if (last && last->r0 == x.r0 && last->r1 == x.r1 && uint64_t{last->c1} + 1 == x.c0) last->c1 = x.c1;
            else if (last && last->c0 == x.c0 && last->c1 == x.c1 && uint64_t{last->r1} + 1 == x.r0) last->r1 = x.r1;
            else y.ranges.push_back(x);
          }
          tidy(y);
        }
        grown = true;
        if (tile_rules_) tile_rules_->emplace(cr.rule.id, eid);
        break;
      }
      if (!grown) {
        nr.id = 0;
        const uint32_t made = AddCondFormat(sheet, std::move(nr));
        if (tile_rules_ && made) tile_rules_->emplace(cr.rule.id, made);
      }
    }
    s = M(sheet);
  }
  // fonts inside the texts come with values + formats
  if (want_values && want_styles) {
    EraseRich(sheet, whole);
    if (!clip.rich.empty()) {
      NoteRegion(sheet, dest);
      auto& rich = M(sheet)->rich.mut();
      for (const auto& [idx, rt] : clip.rich) {
        const uint32_t i = static_cast<uint32_t>(idx / clip.cols), j = static_cast<uint32_t>(idx % clip.cols);
        const uint32_t dr = r + (transpose ? j : i), dc = c + (transpose ? i : j);
        rich[(uint64_t{dr} << 16) | dc] = rt;
      }
    }
    s = M(sheet);
  }
  if (all_like) {  // the copied cells' hyperlinks, in place of those under the paste (Excel); Skip Blanks keeps them
    if (!skip_blanks) EraseLinksIn(sheet, whole);
    std::vector<std::pair<uint64_t, model::Hyperlink>> put;
    for (const auto& [idx, l] : clip.links) {
      const uint32_t i = static_cast<uint32_t>(idx / clip.cols), j = static_cast<uint32_t>(idx % clip.cols);
      const uint32_t dr = r + (transpose ? j : i), dc = c + (transpose ? i : j);
      if (dest.Contains(dr, dc)) put.emplace_back((uint64_t{dr} << 16) | dc, l);
    }
    PutLinks(sheet, put);
    s = M(sheet);
  }
  // whole rows (columns) from the clipboard bring their heights (widths), hidden ones hidden (Excel 16, measured
  // 2026-11-28: Rows(1).Copy Rows(5), Columns(1).Copy Columns(4), one row over two)
  if (all_like && clip.carry_notes && !transpose) {
    if (c == 0 && clip.line_rows.count) PutLines(sheet, true, r, clip.line_rows, true, false);
    if (r == 0 && clip.line_cols.count) PutLines(sheet, false, c, clip.line_cols, true, false);
    s = M(sheet);
  }
  if (all_like && !clip.cut && clip.carry_notes) {
    // the copied cells' notes, in place of those under the paste, none where they have none (Excel 16, measured
    // 2026-12-10: E1 without a note copied onto D1 takes D1's note away; feature walk f9-36); Skip Blanks keeps them
    if (!skip_blanks) ClearNotes(sheet, whole);
    paste_notes();
    paste_validation();
    s = M(sheet);
  }
  // blank cells without formats pasted are nothing used (F2, Ctrl+Enter in an empty XFD5 made it the last cell)
  if (std::any_of(clip.cells.begin(), clip.cells.end(), [](const ClipCell& x) { return x.formula || !x.value.IsEmpty() || !(x.style == model::Style{}); })) {
    s->Touch(dest.r0, dest.c0);
    s->Touch(dest.r1, dest.c1);
  }
  if (clip.cut && clip.src_sheet == sheet && !clip.src.Intersects(dest)) {
    ClearAll(clip.src_sheet, clip.src, kSrcUser, false, /*to_lines=*/true);
  } else if (clip.cut) {
    // source and destination overlap: only clear the part that doesn't overlap
    for (uint32_t rr = clip.src.r0; rr <= clip.src.r1; ++rr) {
      for (uint32_t cc2 = clip.src.c0; cc2 <= clip.src.c1; ++cc2) {
        if (clip.src_sheet == sheet && dest.Contains(rr, cc2)) continue;
        ClearAll(clip.src_sheet, Rect::Cell(rr, cc2), kSrcUser, false, /*to_lines=*/true);
      }
    }
  }
  // a line the pasted cells bring on an outer edge takes the place of the one the cell across it had there, as a border
  // set directly does (Excel 16, measured 2026-12-10, feature walk f4-3: C2's double border copied to B2, filled left
  // or by the fill handle, makes B1's bottom double; B1 kept its thin one)
  if (want_styles && !numfmt_only && mode != PasteMode::NoBorders && !sorting_lines_ && dest.Count() <= 100000) {
    for (uint32_t rr = dest.r0; rr <= dest.r1; ++rr) {
      for (uint32_t cc2 = dest.c0; cc2 <= dest.c1; ++cc2) {
        if (rr != dest.r0 && rr != dest.r1 && cc2 != dest.c0 && cc2 != dest.c1) continue;
        const model::Style& st = wb_.styles->Get(S(sheet)->GetStyle(rr, cc2));
        std::vector<std::pair<int, model::BorderSide>> sides;
        const std::pair<bool, int> edges[4] = {{rr == dest.r0, model::kTop}, {rr == dest.r1, model::kBottom}, {cc2 == dest.c0, model::kLeft},
                                               {cc2 == dest.c1, model::kRight}};
        for (const auto& [on, e] : edges) {
          if (on && st.border[e].style != model::LineStyle::None) sides.emplace_back(e, st.border[e]);
        }
        if (!sides.empty()) ClearFacingBorders(sheet, Rect::Cell(rr, cc2), sides);
      }
    }
  }
  MarkChanged(sheet, to_end ? whole : dest, kSrcUser);
  return dest;
}

bool CutsMerge(const model::Sheet& s, const Rect& area) {
  for (const Rect& mg : *s.merges) {
    if (mg.Intersects(area) && !area.Contains(mg)) return true;
  }
  return false;
}

bool FillCutsMerge(const model::Sheet& s, const Rect& src, const Rect& dest, bool* sizes) {
  if (sizes) *sizes = false;
  if (s.merges->empty() || !dest.Contains(src) || dest == src) return false;
  const bool vertical = dest.r0 != src.r0 || dest.r1 != src.r1;
  Rect target = dest;
  if (dest.r1 > src.r1) target.r0 = src.r1 + 1;
  else if (dest.c1 > src.c1) target.c0 = src.c1 + 1;
  else if (dest.r0 < src.r0) target.r1 = src.r0 - 1;
  else target.c1 = src.c0 - 1;
  const uint64_t n = vertical ? src.Rows() : src.Cols(), left = (vertical ? target.Rows() : target.Cols()) % n;
  for (const Rect& m : *s.merges) {
    if (m.Intersects(target) && !target.Contains(m)) return true;
    if (!m.Intersects(src)) continue;
    const uint32_t m0 = vertical ? m.r0 : m.c0, m1 = vertical ? m.r1 : m.c1, s0 = vertical ? src.r0 : src.c0, s1 = vertical ? src.r1 : src.c1;
    // the source cut along the fill on the side it goes to (the side away from it, or across it, goes ahead: the part
    // in the source repeats merged; Excel 16, measured 2026-12-04 by data_diff seed 908, 24 fills: A3:B4 under B3:D5
    // filled up to A1:B4 merges B1:B2)
    const bool forward = vertical ? dest.r1 > src.r1 : dest.c1 > src.c1;
    if (forward ? m1 > s1 : m0 < s0) return true;
  }
  // the last repeat isn't whole: refused (wherever a merged cell is in the source, measured), unless merged cells of one
  // size cover the whole source and the repeat ends on their edge (Excel 16, measured 2026-12-07, macro_diff seed 504:
  // B3:E7 merged row by row filled to B3:E10, B2:B3 and B4:B5 merged filled to B2:B11; B2:D2 merged over B2:D4 filled
  // to B2:D8 raises "all the merged cells need to be the same size")
  if (left) {
    uint64_t covered_src = 0;
    const Rect* one = nullptr;
    bool tiled = true;
    for (const Rect& m : *s.merges) {
      if (!m.Intersects(src)) continue;
      if (!src.Contains(m) || (one && (m.Rows() != one->Rows() || m.Cols() != one->Cols()))) tiled = false;
      if (!one) one = &m;
      covered_src += m.Count();
    }
    if (one && (!tiled || covered_src != src.Count() || left % (vertical ? one->Rows() : one->Cols()) != 0)) {
      if (sizes) *sizes = true;
      return true;
    }
  }
  // merged cells among those filled: refused unless they cover them all and are of one size (Excel 16, 144 fills measured
  // 2026-12-02; they were unmerged)
  uint64_t covered = 0;
  const Rect* first = nullptr;
  for (const Rect& m : *s.merges) {
    if (!m.Intersects(target)) continue;
    if (first && (m.Rows() != first->Rows() || m.Cols() != first->Cols())) {
      if (sizes) *sizes = true;
      return true;
    }
    if (!first) first = &m;
    covered += m.Count();
  }
  if (first && covered != target.Count()) {
    if (sizes) *sizes = true;
    return true;
  }
  return false;
}

std::vector<Rect> FilterShownRuns(const model::Sheet& s, const std::vector<Rect>& areas, bool every_hidden) {
  // the rows the sheet's AutoFilter hid, and those a table's own filter hid (a table other than the first, whose
  // buttons are the sheet's): Delete, Ctrl+D and Python's writes wiped a second table's hidden rows
  const std::map<uint32_t, int32_t>* only = &s.autofilter->hidden;
  std::map<uint32_t, int32_t> merged;
  for (const auto& t : *s.tables) {
    if (t.filter.hidden.empty()) continue;
    if (merged.empty()) merged = s.autofilter->hidden;
    merged.insert(t.filter.hidden.begin(), t.filter.hidden.end());
    only = &merged;
  }
  if (every_hidden && !only->empty()) {
    // the filter is on: every row hidden in the areas, by the filter or by hand
    std::map<uint32_t, int32_t> all = *only;
    for (const auto& e : s.rows->Entries()) {
      if (e.size == 0 && e.index >= 0 && e.index < static_cast<int64_t>(s.row_limit)) all.emplace(static_cast<uint32_t>(e.index), 0);
    }
    merged.swap(all);
    only = &merged;
  }
  const auto& hidden = *only;
  if (hidden.empty()) return areas;
  std::vector<Rect> out;
  for (const Rect& a : areas) {
    uint32_t from = a.r0;
    for (auto it = hidden.lower_bound(a.r0); it != hidden.end() && it->first <= a.r1; ++it) {
      if (!s.rows->IsHidden(it->first)) continue;  // shown again by hand
      if (it->first > from) out.push_back(Rect{from, a.c0, it->first - 1, a.c1});
      from = it->first + 1;
    }
    if (from <= a.r1 && from >= a.r0) out.push_back(Rect{from, a.c0, a.r1, a.c1});
  }
  // every row of the cells hidden by the filter: the cells themselves, as Excel 16 does (measured 2026-11-21: Replace,
  // Clear and FillLeft over a row the filter hides change it), as a copy of them does
  if (out.empty()) return areas;
  return out;
}

std::vector<Rect> FilterVisibleCells(const model::Sheet& s, const std::vector<Rect>& areas, bool every_hidden) {
  std::vector<Rect> rows = FilterShownRuns(s, areas, every_hidden);
  // no filter that hides rows here: hidden columns are a person's own (Excel acts on them); a person's action (every_hidden)
  // asks whether the filter is on at all, since Delete over A4:D5 with column B hidden keeps B4:B5 though the rows the
  // filter hides lie elsewhere (Excel 16, measured by keys, key_diff seed 16601)
  bool filtering = rows != areas;
  if (!filtering && every_hidden) {
    filtering = !s.autofilter->hidden.empty();
    for (const auto& t : *s.tables) filtering = filtering || !t.filter.hidden.empty();
  }
  if (!filtering) return areas;
  std::vector<uint32_t> hidden;  // the hidden columns, once (a selection of many runs asks each)
  for (const auto& e : s.cols->Entries()) {
    if (e.size == 0 && e.index >= 0 && e.index < static_cast<int64_t>(core::kMaxCols)) hidden.push_back(static_cast<uint32_t>(e.index));
  }
  std::sort(hidden.begin(), hidden.end());
  hidden.erase(std::unique(hidden.begin(), hidden.end()), hidden.end());
  if (hidden.empty()) return rows;
  std::vector<Rect> out;
  for (const Rect& a : rows) {
    uint32_t from = a.c0;
    for (auto it = std::lower_bound(hidden.begin(), hidden.end(), a.c0); it != hidden.end() && *it <= a.c1; ++it) {
      if (*it > from) out.push_back(Rect{a.r0, from, a.r1, *it - 1});
      from = *it + 1;
    }
    if (from <= a.c1) out.push_back(Rect{a.r0, from, a.r1, a.c1});
  }
  return out.empty() ? areas : out;
}

std::vector<char> Document::ClearMergesUnderRuns(uint32_t sheet, const std::vector<Rect>& runs, bool brings, uint64_t max_cells) {
  const Sheet* s = S(sheet);
  if (!s || runs.size() <= 16 || merges_cleared_) return {};
  if (!brings && uint64_t{runs.size()} * s->merges->size() <= 1'000'000) return {};
  std::vector<char> gone(runs.size(), 0);
  std::vector<Rect> going;
  going.reserve(runs.size());
  for (size_t i = 0; i < runs.size(); ++i) {
    if (runs[i].Count() > max_cells || Refuse(sheet, &runs[i])) continue;
    gone[i] = 1;
    going.push_back(runs[i]);
  }
  s = S(sheet);
  if (!s || going.empty()) return gone;
  const AreaLookup under(going);
  const auto meets = [&](const Rect& x) { return under.Meets(x); };
  if (std::any_of(s->merges->begin(), s->merges->end(), meets)) {
    auto& m = M(sheet)->merges.mut();
    m.erase(std::remove_if(m.begin(), m.end(), meets), m.end());
  }
  return gone;
}

bool Document::FillDownShown(uint32_t sheet, const Rect& a_in, bool up) {
  const Sheet* fs = S(sheet);
  if (!fs) return false;
  Rect a = a_in;
  a.r1 = std::min(a.r1, fs->row_limit - 1);
  if (a.r0 >= a.r1) return false;
  const std::vector<Rect> runs = FilterShownRuns(*fs, {a}, ui_fill);
  if (runs.empty() || (runs.size() == 1 && runs[0] == a)) return false;
  // the fill acts on the cells the filter shows, as on a range of their own (Excel 16, measured 2026-11-28 over 25
  // ranges): several runs of them take the first (Fill Up: last) row shown, at once in each run (a row at a time, a
  // whole filtered column was a million pastes and ran out of memory); one run of one row takes the row beside it,
  // hidden or not, as Fill Down over one row takes the row above (B2:C3 with row 2 filtered out gives B3 B2's value,
  // B2:C4 gives B4 B3's). The range's first row, always taken, filled C2:C9 from a row the filter hid
  uint32_t src;
  if (runs.size() == 1 && runs[0].r0 == runs[0].r1) {
    const uint32_t row = runs[0].r0;
    if (up ? row + 1 >= fs->row_limit : row == 0) return true;  // nothing beside it
    src = up ? row + 1 : row - 1;
  } else {
    src = up ? runs.back().r1 : runs.front().r0;
  }
  const ClipData top = Copy(sheet, Rect{src, a.c0, src, a.c1});
  // whole rows take the source row's height too, as any fill of whole rows (`FillEdge`): a row the filter hid hides
  // the rows it fills (Excel 16, measured 2026-12-08 through ExecuteMso and Rows("2:3").FillDown, data_diff seed 930)
  const bool whole = a.c0 == 0 && a.c1 >= fs->col_limit - 1;
  std::vector<Rect> dest;
  for (Rect run : runs) {
    if (run.r0 == src) ++run.r0;
    else if (run.r1 == src) --run.r1;
    if (run.r0 <= run.r1) dest.push_back(Rect{run.r0, a.c0, run.r1, a.c1});
  }
  // the conditional formats under the runs: left as they are where every run holds the filled row's rules already (a
  // fill down its own list), else made to go for all the runs together. A paste a run, each making way on its own, cut
  // the ranges the others had left, and Ctrl+D over a filtered list of 300,000 rows never ended
  // (the block the runs lie in first, as PasteRepeated asks)
  const bool as_they_are = dest.size() > 16 && !top.rules.empty() && !keep_rules_ &&
                           (RulesHoldAlready(sheet, top, dest.front().r0, a.c0, dest.back().r1 - dest.front().r0 + 1, 1) ||
                            std::all_of(dest.begin(), dest.end(), [&](const Rect& x) { return RulesHoldAlready(sheet, top, x.r0, x.c0, x.r1 - x.r0 + 1, 1); }));
  {
    RunsRules rules(*this, sheet, dest, /*lanes=*/false, /*formats_stay=*/as_they_are);
    const std::vector<char> unmerged = ClearMergesUnderRuns(sheet, dest, !top.merges.empty());
    const Restored<bool> cleared(merges_cleared_);
    for (size_t i = 0; i < dest.size(); ++i) {
      const Rect& x = dest[i];
      merges_cleared_ = cleared.was || (i < unmerged.size() && unmerged[i]);
      PasteRepeated(sheet, x.r0, a.c0, x.r1 - x.r0 + 1, 1, top);
      merges_cleared_ = cleared.was;
      // the row's validation rules come with it, as a fill of rows that aren't filtered brings them (Excel 16, measured
      // 2026-12-27: B2:B9.FillDown with rows 3, 6 and 9 filtered out gives B4:B5 and B7:B8 the list B2 has)
      FillValidations(sheet, Rect{src, a.c0, src, a.c1}, x, true, up);
      if (whole) FillLineSizes(sheet, true, src, src, x.r0, x.r1);
    }
    rules.Done();
  }
  return true;
}

bool Document::CutsMerge(uint32_t sheet, const Rect& rect) const {
  const Sheet* s = S(sheet);
  if (!s) return false;
  for (const Rect& m : *s->merges) {
    if (m.Intersects(rect) && !rect.Contains(m)) return true;
  }
  return false;
}

Rect FilledPart(const Rect& src, const Rect& dest) {
  if (!dest.Contains(src)) return dest;
  if (dest.r1 > src.r1) return Rect{src.r1 + 1, dest.c0, dest.r1, dest.c1};
  if (dest.c1 > src.c1) return Rect{dest.r0, src.c1 + 1, dest.r1, dest.c1};
  if (dest.r0 < src.r0) return Rect{dest.r0, dest.c0, src.r0 - 1, dest.c1};
  if (dest.c0 < src.c0) return Rect{dest.r0, dest.c0, dest.r1, src.c0 - 1};
  return dest;
}

bool Document::FillKeysOverMerges(uint32_t sheet, const Rect& rect, int dir, bool quiet) {
  FillScope fill_scope(filling);  // (no table look: Document::filling)
  const Sheet* s = S(sheet);
  if (!s || s->merges->empty() || dir < 0 || dir > 3) return false;
  const bool down = dir == 0 || dir == 2, back = dir >= 2;  // back: up and left, the block at the far end
  std::vector<Rect> in;
  for (const Rect& m : *s->merges) {
    if (m.Intersects(rect)) in.push_back(m);
  }
  if (in.empty()) return false;
  // the block copied: the first row (column), grown over the merged cells that cross out of it
  const uint32_t near_end = down ? rect.r0 : rect.c0, far_end = down ? rect.r1 : rect.c1;
  const uint32_t first = back ? far_end : near_end, last = back ? near_end : far_end;
  uint32_t k = first;
  for (bool grew = true; grew;) {
    grew = false;
    for (const Rect& m : in) {
      const uint32_t lo = down ? m.r0 : m.c0, hi = down ? m.r1 : m.c1;
      if (lo <= k && hi >= k && (back ? lo < k : hi > k)) {
        k = back ? lo : hi;
        grew = true;
      }
    }
  }
  if (back ? k <= last : k >= last) return true;  // the block is the whole selection: nothing to fill (a merged cell alone too)
  const Rect block = back ? (down ? Rect{k, rect.c0, rect.r1, rect.c1} : Rect{rect.r0, k, rect.r1, rect.c1})
                          : (down ? Rect{rect.r0, rect.c0, k, rect.c1} : Rect{rect.r0, rect.c0, rect.r1, k});
  const Rect dest = back ? (down ? Rect{rect.r0, rect.c0, k - 1, rect.c1} : Rect{rect.r0, rect.c0, rect.r1, k - 1})
                         : (down ? Rect{k + 1, rect.c0, rect.r1, rect.c1} : Rect{rect.r0, k + 1, rect.r1, rect.c1});
  const uint32_t h = back ? first - k + 1 : k - first + 1, n = back ? k - last : last - k;
  bool block_merged = false;
  std::vector<Rect> dm;
  uint64_t covered = 0;
  for (const Rect& m : in) {
    if (block.Contains(m)) block_merged = true;
    else if (dest.Intersects(m)) {
      dm.push_back(m);
      covered += m.Rows() * m.Cols();
    }
  }
  // the destination holds no merged cells, or only merged cells of one size that cover all of it, and takes the
  // block a whole number of times
  bool ok = n % h == 0;
  for (const Rect& m : dm) ok = ok && dest.Contains(m) && m.Rows() == dm[0].Rows() && m.Cols() == dm[0].Cols();
  ok = ok && (dm.empty() || covered == dest.Rows() * dest.Cols());
  if (!ok) {
    if (!quiet) NoteMergeSizeBlock(sheet, rect);
    return true;
  }
  if (!block_merged) return false;  // one line without merged cells: the plain fill (it unmerges what it covers)
  if (Refuse(sheet, &dest)) return true;
  const ClipData clip = Copy(sheet, block);
  PasteRepeated(sheet, dest.r0, dest.c0, down ? n / h : 1, down ? 1 : n / h, clip);
  return true;
}

bool Document::FillRightShown(uint32_t sheet, const Rect& a_in) {
  const Sheet* fs = S(sheet);
  if (!fs) return false;
  Rect a = a_in;
  a.r1 = std::min(a.r1, fs->row_limit - 1);
  if (a.r0 > a.r1) return false;
  const std::vector<Rect> runs = FilterShownRuns(*fs, {a}, ui_fill);
  if (runs.empty() || (runs.size() == 1 && runs[0] == a)) return false;
  // the cells filled: their conditional formats stay where each run is under its source's already (filled across its
  // own list), else they make way together (RunsRules)
  std::vector<Rect> dest;
  std::vector<std::pair<Rect, Rect>> pairs;
  if (!(a.c0 == a.c1 && a.c0 == 0)) {
    const uint32_t from = a.c0 == a.c1 ? a.c0 - 1 : a.c0;
    for (const Rect& run : runs) {
      dest.push_back(Rect{run.r0, from + 1, run.r1, a.c1});
      pairs.emplace_back(Rect{run.r0, from, run.r1, from}, dest.back());
    }
  }
  RunsRules rules(*this, sheet, dest, /*lanes=*/true, /*formats_stay=*/dest.size() > 16 && !keep_rules_ && SameFormatsAcross(sheet, pairs));
  // (beside a table a fill across can be refused for more than its cells: there each fill looks for its own merged cells;
  // one too large to be done at all is left alone too)
  std::vector<char> unmerged;
  if (const Sheet* now = S(sheet); now && now->tables->empty()) {
    const bool brings = std::any_of(now->merges->begin(), now->merges->end(), [&](const Rect& m) { return m.Intersects(a); });
    unmerged = ClearMergesUnderRuns(sheet, dest, brings, 20'000'000);
  }
  {
    const Restored<bool> cleared(merges_cleared_);
    for (size_t i = 0; i < runs.size(); ++i) {
      const Rect& run = runs[i];
      merges_cleared_ = cleared.was || (i < unmerged.size() && unmerged[i]);
      if (a.c0 == a.c1) {
        if (a.c0 > 0) FillRight(sheet, Rect{run.r0, a.c0 - 1, run.r1, a.c1}, false);
      } else {
        FillRight(sheet, Rect{run.r0, a.c0, run.r1, a.c1});
      }
      merges_cleared_ = cleared.was;
    }
  }
  rules.Done();
  return true;
}

bool FilterHidesRows(const Sheet& s) {
  if (s.autofilter->on && !s.autofilter->hidden.empty()) return true;
  return std::any_of(s.tables->begin(), s.tables->end(), [](const model::Table& t) { return !t.filter.hidden.empty(); });
}

void Document::DeleteCellsShown(uint32_t sheet, const Rect& rect, bool shift_up) {
  const Sheet* fs = S(sheet);
  // shifting up on a sheet whose filter hides rows takes whole rows, those it shows, beside the list and below it too, as
  // Excel 16 does (measured: C3:C4 deletes row 4, C8:C9 rows 8 and 9, G1 row 1): its records stay whole
  const bool rows = shift_up && fs && FilterHidesRows(*fs);
  // cells shifted left inside a table take the table's columns, once: split into the runs the filter shows, each run
  // took the columns again, and B2:C6 deleted four of a filtered table's columns where Excel 16 deletes B:C (measured
  // 2026-12-10; feature walk f2-28)
  if (!shift_up && fs && std::any_of(fs->tables->begin(), fs->tables->end(), [&](const model::Table& t) { return t.Data().Intersects(rect); })) {
    DeleteCells(sheet, rect, false);
    return;
  }
  const std::vector<Rect> runs = fs && rect.r1 < fs->row_limit ? FilterShownRuns(*fs, {rect}) : std::vector<Rect>{rect};
  // (the rows in one shift: a run at a time, each moved every row under it, and 200 rows of a filtered list of 300,000
  // took 20 s)
  if (rows && runs.size() > 1) {
    DeleteRowRuns(sheet, runs);
    return;
  }
  for (size_t i = runs.size(); i-- > 0;) {
    if (rows) DeleteRows(sheet, runs[i].r0, static_cast<uint32_t>(runs[i].Rows()));
    else DeleteCells(sheet, runs[i], shift_up);
  }
}

void AppendRows(ClipData* to, ClipData part) {
  ClipData& out = *to;
  if (part.rows == 0 || part.cols == 0) return;
  if (out.rows == 0) {
    out = std::move(part);
    return;
  }
  if (part.cols != out.cols) return;  // whole columns clamped differently: keep the first width
  const size_t base = static_cast<size_t>(out.rows) * out.cols;
  const auto down = [&](const Rect& r) { return Rect{r.r0 + out.rows, r.c0, r.r1 + out.rows, r.c1}; };
  // a table's look is kept for every cell of the clip or for none
  if (!out.look.empty() || !part.look.empty()) {
    const auto plain = [](ClipData& c) {
      if (!c.look.empty()) return;
      c.look.reserve(c.cells.size());
      for (const ClipCell& cc : c.cells) c.look.push_back(cc.has_style ? cc.style : model::Style{});
    };
    plain(out);
    plain(part);
    out.look.insert(out.look.end(), part.look.begin(), part.look.end());
  }
  for (const Rect& m : part.merges) out.merges.push_back(down(m));
  for (auto& [idx, rt] : part.rich) out.rich.emplace_back(base + idx, std::move(rt));
  for (auto& [idx, l] : part.links) out.links.emplace_back(base + idx, std::move(l));
  for (auto& [k, n] : part.notes) out.notes.emplace_back(k + (uint64_t{out.rows} << 16), std::move(n));
  for (ClipData::ArrayPart a : part.arrays) {
    a.rect = down(a.rect);
    out.arrays.push_back(std::move(a));
  }
  // the rules of every part, one of the same rule's parts a rule of all their cells: only the first part's came along, and
  // a filtered list pasted elsewhere had its validation and its conditional formats on its first rows alone (feature
  // walk f37-21; Excel 16 has them on every row)
  const auto add_rules = [&](auto& have, auto& more) {
    for (auto& r : more) {
      for (Rect& x : r.rule.ranges) x = down(x);
      auto same = std::find_if(have.begin(), have.end(), [&](const auto& h) {
        if (h.base.row != r.base.row || h.base.col != r.base.col) return false;
        auto a = h.rule, b = r.rule;
        a.ranges.clear(), b.ranges.clear();
        return a == b;
      });
      if (same == have.end()) {
        have.push_back(std::move(r));
        continue;
      }
      for (const Rect& x : r.rule.ranges) {
        Rect& last = same->rule.ranges.back();
        if (last.c0 == x.c0 && last.c1 == x.c1 && last.r1 + 1 == x.r0) last.r1 = x.r1;
        else same->rule.ranges.push_back(x);
      }
    }
  };
  add_rules(out.rules, part.rules);
  add_rules(out.validations, part.validations);
  out.cells.insert(out.cells.end(), std::make_move_iterator(part.cells.begin()), std::make_move_iterator(part.cells.end()));
  // whole rows of the list: each row's size goes with it, the rows as many as shown
  for (ClipLines::Line l : part.line_rows.lines) {
    l.off += out.rows;
    out.line_rows.lines.push_back(l);
  }
  out.rows += part.rows;
  if (out.line_rows.count) out.line_rows.count = out.area.r1 - out.area.r0 + 1 + part.rows, out.area.r1 += part.rows;
}

bool Document::CopyRulesOfRuns(const model::Sheet& s, const std::vector<Rect>& runs, ClipData* out) const {
  // Asked of each run's copy, every run walked every range of every rule: the rows a filter shows of a list whose rules
  // had been left a range a run (their cells cleared, or given a rule of their own, on the rows shown) never came
  for (size_t i = 1; i < runs.size(); ++i) {
    if (runs[i].r0 <= runs[i - 1].r1) return false;
  }
  std::vector<uint32_t> at(runs.size());  // each run's first row in the copy
  uint32_t rows = 0;
  for (size_t i = 0; i < runs.size(); ++i) at[i] = rows, rows += static_cast<uint32_t>(runs[i].Rows());
  const auto placed = [&](const std::vector<Rect>& ranges) {
    std::vector<Rect> got;
    for (const Rect& x : ranges) {
      size_t i = static_cast<size_t>(std::lower_bound(runs.begin(), runs.end(), x.r0, [](const Rect& run, uint32_t row) { return run.r1 < row; }) - runs.begin());
      for (; i < runs.size() && runs[i].r0 <= x.r1; ++i) {
        const Rect& run = runs[i];
        if (x.c1 < run.c0 || x.c0 > run.c1) continue;
        const Rect in{std::max(x.r0, run.r0), std::max(x.c0, run.c0), std::min(x.r1, run.r1), std::min(x.c1, run.c1)};
        const Rect to{in.r0 - run.r0 + at[i], in.c0 - run.c0, in.r1 - run.r0 + at[i], in.c1 - run.c0};
        if (!got.empty() && got.back().c0 == to.c0 && got.back().c1 == to.c1 && got.back().r1 + 1 == to.r0) got.back().r1 = to.r1;
        else got.push_back(to);
      }
    }
    return got;
  };
  for (const model::CfRule& rule : *s.cond_formats) {
    if (rule.ranges.empty()) continue;
    std::vector<Rect> ranges = placed(rule.ranges);
    if (ranges.empty()) continue;
    ClipData::Rule cr;
    cr.base = core::CellPos{rule.ranges.front().r0, rule.ranges.front().c0};
    cr.rule = rule;
    cr.rule.ranges = std::move(ranges);
    out->rules.push_back(std::move(cr));
  }
  for (const model::DvRule& rule : *s.validations) {
    if (rule.ranges.empty()) continue;
    std::vector<Rect> ranges = placed(rule.ranges);
    if (ranges.empty()) continue;
    ClipData::Validation cv;
    cv.base = core::CellPos{rule.ranges.front().r0, rule.ranges.front().c0};
    cv.rule = rule;
    cv.rule.ranges = std::move(ranges);
    out->validations.push_back(std::move(cv));
  }
  return true;
}

ClipData Document::CopyRuns(uint32_t sheet, const std::vector<Rect>& runs) const {
  ClipData out;
  {
    // (many runs: their rules once for all of them)
    const Sheet* s = S(sheet);
    const bool together = runs.size() > 16 && s && !copy_without_rules_ && CopyRulesOfRuns(*s, runs, &out);
    struct NoRules {
      bool& flag;
      const bool was;
      ~NoRules() { flag = was; }
    } no_rules{copy_without_rules_, copy_without_rules_};
    if (together) copy_without_rules_ = true;
    std::vector<ClipData::Rule> rules = std::move(out.rules);
    std::vector<ClipData::Validation> validations = std::move(out.validations);
    out.rules.clear(), out.validations.clear();
    for (const Rect& run : runs) AppendRows(&out, Copy(sheet, run));
    if (together) out.rules = std::move(rules), out.validations = std::move(validations);
  }
  if (runs.size() > 1) {
    for (ClipCell& c : out.cells) c.formula = nullptr;
    out.arrays.clear();
  }
  if (!runs.empty()) out.src = Rect{runs.front().r0, runs.front().c0, runs.back().r1, runs.back().c1};
  out.area = out.src;
  out.src_sheet = sheet;
  return out;
}

ClipData Document::CopyCut(uint32_t sheet, const Rect& rect) const {
  const Sheet* s = S(sheet);
  if (!s) return {};
  const Rect bound = CutToUsed(*s, rect);
  struct Bound {
    const Rect*& slot;
    ~Bound() { slot = nullptr; }
  } scope{copy_bound_};
  copy_bound_ = &bound;
  return Copy(sheet, rect);
}

ClipData Document::CopyShown(uint32_t sheet, const Rect& rect) const {
  const Sheet* s = S(sheet);
  if (!s) return {};
  // whole rows and columns go as far as the cells they hold now, the same for every run of shown rows: the used
  // range's estimate keeps a cell typed far to the right and cleared, and left every row 16,384 cells wide
  const Rect bound = CutToUsed(*s, rect);
  struct Bound {
    const Rect*& slot;
    ~Bound() { slot = nullptr; }
  } scope{copy_bound_};
  copy_bound_ = &bound;
  // a person's copy of a protected sheet's hidden formula takes its value (Excel 16, measured 2026-12-12, finder f26-16:
  // a copy to another sheet gave the pricing formula away); the engine's own copies (a sort, a fill) keep formulas
  auto copy = [&](const Rect& r) {
    ClipData c = Copy(sheet, r);
    if (!s->protection->on) return c;
    for (uint32_t i = 0; i < c.rows; ++i) {
      for (uint32_t j = 0; j < c.cols; ++j) {
        ClipCell& cc = c.cells[static_cast<size_t>(i) * c.cols + j];
        if (cc.formula && wb_.styles->Get(s->GetStyle(c.src.r0 + i, c.src.c0 + j)).hidden) cc.formula = nullptr;
      }
    }
    std::erase_if(c.arrays, [&](const ClipData::ArrayPart& a) {
      return wb_.styles->Get(s->GetStyle(c.src.r0 + a.rect.r0, c.src.c0 + a.rect.c0)).hidden;
    });
    return c;
  };
  const std::vector<Rect> runs = FilterShownRuns(*s, {rect});
  // every row hidden by the filter (a filtered-out cell picked by the Name Box): Excel copies the cells themselves
  // (measured); an empty copy read as "the selection is too large to copy"
  if (runs.empty() || (runs.size() == 1 && runs[0] == rect)) return copy(rect);
  ClipData out;
  {
    // (many runs: their rules once for all of them, CopyRulesOfRuns)
    ClipData with_rules;
    const bool together = runs.size() > 16 && !copy_without_rules_ && CopyRulesOfRuns(*s, runs, &with_rules);
    struct NoRules {
      bool& flag;
      const bool was;
      ~NoRules() { flag = was; }
    } no_rules{copy_without_rules_, copy_without_rules_};
    if (together) copy_without_rules_ = true;
    for (const Rect& run : runs) AppendRows(&out, copy(run));
    if (together) out.rules = std::move(with_rules.rules), out.validations = std::move(with_rules.validations);
  }
  out.src_sheet = sheet;
  out.src = rect;
  return out;
}

namespace {

// Fill Down / Right from cells a dynamic array spilled into: they fill as blanks (Excel 16, measured: F5 of
// =SEQUENCE(3) in F3, filled down over F6:F7, empties them; B4:D5 filled down through the spill of B3 leaves the spill
// as it is). Copied as values they blocked the array: #SPILL!
void BlankSpilledCells(const model::Sheet& s, const Rect& src, ClipData* clip) {
  if (s.spills->empty() || clip->rows == 0 || clip->cols == 0) return;
  for (uint32_t i = 0; i < clip->rows; ++i) {
    for (uint32_t j = 0; j < clip->cols; ++j) {
      uint32_t ar = 0, ac = 0;
      const uint32_t r = src.r0 + i, c = src.c0 + j;
      const model::SpillRange* sp = s.SpillAt(r, c, &ar, &ac);
      if (!sp || sp->cse || (ar == r && ac == c)) continue;
      ClipCell& cc = clip->cells[static_cast<size_t>(i) * clip->cols + j];
      cc.value = Value();
      cc.formula.reset();
    }
  }
}

}  // namespace

void Document::FillDown(uint32_t sheet, const Rect& rect, bool whole_target) { FillEdge(sheet, rect, 0, whole_target); }

model::CfRule Document::RebasedRule(model::CfRule x, core::CellPos from, core::CellPos to) const {
  auto moved = [&](const std::string& f) -> std::string {
    if (f.empty()) return f;
    std::string_view t = f;
    const bool eq = t[0] == '=';
    if (eq) t.remove_prefix(1);
    formula::ParseResult pr = formula::Parse(t, from, this);
    if (!pr.ok) return f;
    return (eq ? "=" : "") + formula::ToA1(pr.root, to, this);
  };
  x.formula1 = moved(x.formula1);
  x.formula2 = moved(x.formula2);
  for (auto& t : x.icon_thresholds) t.formula = moved(t.formula);
  return x;
}

// Go To Special > Data validation > Same: the cells whose rule has every setting of the one at (r, c), messages too,
// its formulas the same relative to each rule's first cell (Excel 16, measured 2026-11-28: a list "a,b" added to G1:G3
// and to G8 is one rule, "a, b" or another input message isn't; =A6>0 in J6 is J1's =A1>0)
std::vector<Rect> SameValidationAreas(const model::Sheet& sh, uint32_t r, uint32_t c, const formula::SheetResolver* sheets) {
  const model::Sheet* s = &sh;
  const model::DvRule* own = nullptr;
  for (const auto& v : *s->validations) {
    for (const Rect& q : v.ranges) {
      if (q.Contains(r, c)) own = &v;
    }
  }
  if (!own || own->ranges.empty()) return {};
  auto moved = [&](const std::string& f, core::CellPos from, core::CellPos to) -> std::string {
    if (f.empty() || from == to) return f;
    std::string_view t = f;
    const bool eq = t[0] == '=';
    if (!eq) return f;  // a list typed into the rule, a number
    formula::ParseResult pr = formula::Parse(t.substr(1), from, sheets);
    return pr.ok ? "=" + formula::ToA1(pr.root, to, sheets) : f;
  };
  model::DvRule mine = *own;
  mine.ranges.clear();
  const core::CellPos at{own->ranges.front().r0, own->ranges.front().c0};
  std::vector<Rect> out;
  for (const auto& v : *s->validations) {
    if (v.ranges.empty()) continue;
    if (&v != own) {
      model::DvRule x = v;
      x.ranges.clear();
      const core::CellPos base{v.ranges.front().r0, v.ranges.front().c0};
      x.formula1 = moved(x.formula1, base, at);
      x.formula2 = moved(x.formula2, base, at);
      if (!(x == mine)) continue;
    }
    out.insert(out.end(), v.ranges.begin(), v.ranges.end());
  }
  return out;
}

void Document::FillEdge(uint32_t sheet, const Rect& rect_in, int dir, bool whole_target) {
  FillScope fill_scope(filling);  // (no table look: Document::filling)
  if (RefuseReadOnly(sheet)) return;  // once, not once per row (and no Change event for the first row)
  const Sheet* s0 = S(sheet);
  if (!s0) return;
  // a whole column from Python ends at the end marker: stop at the sheet's last row (a fill past it grew the sheet
  // to 689 million rows and ran out of memory)
  Rect rect = rect_in;
  rect.r1 = std::min(rect.r1, s0->row_limit - 1);
  rect.c1 = std::min(rect.c1, core::kMaxCols - 1);
  if (rect.r0 > rect.r1 || rect.c0 > rect.c1) return;
  const bool vertical = dir == 0 || dir == 2;
  if (vertical ? rect.r0 == rect.r1 : rect.c0 == rect.c1) return;
  const Rect edge = dir == 0   ? Rect{rect.r0, rect.c0, rect.r0, rect.c1}
                    : dir == 2 ? Rect{rect.r1, rect.c0, rect.r1, rect.c1}
                    : dir == 1 ? Rect{rect.r0, rect.c0, rect.r1, rect.c0}
                               : Rect{rect.r0, rect.c1, rect.r1, rect.c1};
  // the column a fill across copies, part inside a table and part outside it: Excel 16 refuses ("...fill data in a
  // way that tables don't support", measured 2026-11-28 through FillRight and 2026-11-29 by Ctrl+R over C2:C9 and
  // A5:B7 beside a table in A1:E6); Ctrl+R filled it
  if (!vertical) {
    for (const auto& t : *s0->tables) {
      if (t.range.Intersects(edge) && !t.range.Contains(edge) && !edge.Contains(t.range)) {
        NoteTableFillBlock(sheet, rect);
        return;
      }
    }
  }
  ClipData line = Copy(sheet, edge);
  if (line.rows == 0 || line.cols == 0) return;
  BlankSpilledCells(*s0, edge, &line);
  // the cells the line goes into
  const Rect dest = dir == 0   ? Rect{rect.r0 + 1, rect.c0, rect.r1, rect.c1}
                    : dir == 2 ? Rect{rect.r0, rect.c0, rect.r1 - 1, rect.c1}
                    : dir == 1 ? Rect{rect.r0, rect.c0 + 1, rect.r1, rect.c1}
                               : Rect{rect.r0, rect.c0, rect.r1, rect.c1 - 1};
  // the target asked once for all of it: a locked cell in it leaves every cell as it was (Excel 16, measured
  // 2026-11-20: FillRight over A1:E1 with B:D unlocked raises and writes nothing); the cells were refused one by one
  // and the unlocked ones filled
  if (Refuse(sheet, &dest)) return;
  // an array entered with Ctrl+Shift+Enter that the target holds whole goes, the line written over it (Excel 16,
  // measured 2026-11-28: FillUp over rows 2:6 through {=B2:B4*2} in G2:G4 writes row 6 there). A line at a time, each
  // line met part of the array and was refused, and the lines past it were filled before the call raised
  {
    std::vector<Rect> whole;
    for (const auto& [k, sp] : *s0->spills) {
      if (sp.cse && dest.Contains(sp.rect)) whole.push_back(sp.rect);
    }
    for (const Rect& a : whole) ClearContents(sheet, a);
    s0 = S(sheet);
    if (!s0) return;
  }
  // a fill down (right) past a table's last row (column) grows the table, as a write there does (Excel 16, measured
  // 2026-11-20: FillDown over B6:B10 grows A1:D6 to A1:D10, its calculated column with it); it stayed
  if ((dir == 0 || dir == 1) && !s0->tables->empty()) {
    // a fill down inside a table's columns that reaches past its last row makes room for it where the rows below hold
    // something: from the first such row to the fill's end, table rows are inserted (the cells below its whole width
    // move down), and the empty rows before it are taken in (Excel 16, measured: tblfill_down_ cases; a fill wider than
    // the table, AutoFill, Fill Right and a write there write over the cells instead)
    if (dir == 0) {
      bool made = false;
      if (!MakeTableRoomBelow(sheet, dest, false, &made)) return;
      s0 = S(sheet);
      if (!s0) return;
      if (made) {  // the line as the insertion left it (its references to the moved cells moved)
        line = Copy(sheet, edge);
        BlankSpilledCells(*s0, edge, &line);
      }
    }
    std::vector<Rect> grow;
    // a fill right of a blank column grows nothing beside the table, where a fill down of a blank row grows it (Excel 16,
    // measured by keys 2026-12-14, key_diff seed 8401: Ctrl+R in F2 beside A1:E6 with E2 empty leaves the table, Ctrl+D
    // in E7 under it with E6 empty grows it a row)
    const bool blank_line = std::all_of(line.cells.begin(), line.cells.end(), [](const ClipCell& c) { return !c.formula && c.value.IsEmpty(); });
    for (const auto& tb : *s0->tables) {
      if (dir == 1 && blank_line) break;
      if (dir == 0 && tb.range.r1 + 1 >= dest.r0 && tb.range.r1 + 1 <= dest.r1 && tb.range.c0 <= dest.c1 && dest.c0 <= tb.range.c1)
        grow.push_back(Rect{tb.range.r1 + 1, std::max(dest.c0, tb.range.c0), dest.r1, std::min(dest.c1, tb.range.c1)});  // (its columns)
      if (dir == 1 && tb.range.c1 + 1 >= dest.c0 && tb.range.c1 + 1 <= dest.c1 && tb.range.r0 <= dest.r1 && dest.r0 <= tb.range.r1)
        grow.push_back(Rect{std::max(dest.r0, tb.range.r0), tb.range.c1 + 1, std::min(dest.r1, tb.range.r1), dest.c1});  // (its rows)
    }
    for (const Rect& g : grow) AutoExpandTable(sheet, g);
    s0 = S(sheet);  // the growth changed the sheet
    if (!s0) return;
  }
  // what the fill writes: the line's cells that hold something, once a line. Fill Right then Fill Down over the whole
  // sheet with a value in its last cell wrote 17 billion values (basics seq297242: a freeze); past 20,000,000, as a
  // copy that large, it is refused (formats alone go to the lines' own styles and cost nothing)
  {
    uint64_t filled = 0;
    for (const ClipCell& cc : line.cells) filled += cc.formula || !cc.value.IsEmpty() ? 1 : 0;
    if (filled * (vertical ? dest.Rows() : dest.Cols()) > 20'000'000) {
      CountBlock(BlockReason::TooLarge);
      block_too_large_ = true;
      block_sheet_ = sheet;
      block_cells_ = rect;
      block_range_ = -1;
      block_python_ = python_call;
      return;
    }
  }
  // a fill takes no notes (only the clipboard's copy carries them; its validation comes after, FillValidations);
  // merged cells in the line are pasted a line at a time, as is a protected sheet's fill (refused cell by cell)
  // merged cells in the line go the bulk way too (their copies are added after it in one go): a paste a line, each
  // walking every merged area for those under it while adding one, was a million squared steps down a whole column
  // (doc_fuzz --wide seed 24120027: a step that never ended)
  const bool simple = (!line.carry_notes || (line.notes.empty() && line.validations.empty())) && !s0->protection->on;
  if (!simple || dest.Count() <= 100'000) {
    // a paste per line, as Excel's fill copies the line with everything it holds. A table's headers are made text
    // once after the lines, not after each: a paste per column of a table as wide as the sheet synced all 16,384
    // headers at every one (basics seq308046: Ctrl+R froze YCGrid)
    FillFormatsPastLine(sheet, edge, dest, vertical);  // first: a pasted cell is written where it shows another style
    const bool was = syncing_tables_;
    syncing_tables_ = true;
    {
      // the readers of the filled lines are marked once, over the fill (finder f21-6: Ctrl+D of 10,000 prices beside
      // 40,000 formulas reading the column asked the index for all of them at every line, 13.6 s)
      const bool marks_were = deferred_marks_.on;
      deferred_marks_.on = true;
      if (vertical) {
        for (uint32_t r = dest.r0; r <= dest.r1; ++r) Paste(sheet, r, rect.c0, line);
      } else {
        for (uint32_t c = dest.c0; c <= dest.c1; ++c) Paste(sheet, rect.r0, c, line);
      }
      deferred_marks_.on = marks_were;
      if (!marks_were) {
        for (const auto& [ds, dr] : std::exchange(deferred_marks_.rects, {})) MarkDependentsOf(ds, dr);
      }
    }
    // a blank cell of the line without a format of its own leaves a record of the cells it filled, which the commands'
    // used range and Ctrl+Shift+L's list count (Excel 16, measured by keys 2026-12-15, key_diff seed 9801: Ctrl+D over
    // A5:C6 with A5:A6 empty, then Ctrl+Shift+L, filters A5:C6; Delete after it keeps the record), and the object
    // model's UsedRange doesn't (macro_diff seed 607: Range("F2").FillDown() leaves UsedRange A1:E6 and the last cell
    // F6): `Sheet::fill_record`, not a format of the cells
    if (Sheet* ms = M(sheet)) {
      bool any = false;
      Rect rec{};
      auto note = [&](uint32_t r, uint32_t c) {
        rec = any ? rec.Union(Rect::Cell(r, c)) : Rect::Cell(r, c);
        any = true;
      };
      for (size_t i = 0; i < line.cells.size(); ++i) {
        const ClipCell& lc = line.cells[i];
        if (lc.has_style || lc.formula || !lc.value.IsEmpty()) continue;
        const uint32_t k = static_cast<uint32_t>(i);
        if (vertical) {
          const uint32_t c = rect.c0 + k;
          for (uint32_t r = dest.r0; r <= dest.r1; ++r) {
            if (ms->GetStyle(r, c) == 0 && ms->IsEmptyCell(r, c)) note(r, c);
          }
        } else {
          const uint32_t r = rect.r0 + k;
          for (uint32_t c = dest.c0; c <= dest.c1; ++c) {
            if (ms->GetStyle(r, c) == 0 && ms->IsEmptyCell(r, c)) note(r, c);
          }
        }
      }
      if (any) {
        NoteTouched();  // a part of the sheet beside its cells: Undo takes it back with the workbook's version
        ms->fill_record = ms->has_fill_record ? ms->fill_record.Union(rec) : rec;
        ms->has_fill_record = true;
        ms->Touch(rec.r0, rec.c0);
        ms->Touch(rec.r1, rec.c1);
      }
    }
    // whole rows filled down or up take the source row's own style across the row, or lose theirs when it has none (Excel
    // 16, measured 2026-12-10: Rows(1) yellow, Rows(2).FillDown makes G2 and Z2 yellow; a centered Rows(1) filled up from
    // a plain row 2 is General; feature walk f1-3 changed only the used columns), as the bulk way does
    if (vertical && dest.c0 == 0 && dest.c1 >= core::kMaxCols - 1) {
      Sheet* ms = M(sheet);
      const auto found = ms->row_styles->find(edge.r0);
      const uint32_t from = found == ms->row_styles->end() ? 0 : found->second;
      bool differs = false;
      for (uint32_t r = dest.r0; r <= dest.r1 && !differs; ++r) {
        const auto it = ms->row_styles->find(r);
        differs = (it == ms->row_styles->end() ? 0 : it->second) != from;
      }
      if (differs) {
        NoteDims(sheet, true, dest.r0, dest.r1);
        auto& rs = M(sheet)->row_styles.mut();
        for (uint32_t r = dest.r0; r <= dest.r1; ++r) {
          if (from) rs[r] = from;
          else rs.erase(r);
        }
      }
    }
    syncing_tables_ = was;
    if (!was) SyncTableHeaders(sheet);
  } else {
    FillLinesInBulk(sheet, edge, dest, vertical, line);
    if (!line.merges.empty()) {
      // the line's merged cells repeat on every line filled, as a paste a line made them (none over a table's cells)
      Sheet* ms = M(sheet);
      const auto& tabs = *ms->tables;
      std::vector<Rect> made;
      const uint64_t lines = vertical ? dest.Rows() : dest.Cols();
      made.reserve(static_cast<size_t>(lines * line.merges.size()));
      for (uint64_t k = 0; k < lines; ++k) {
        for (const Rect& m : line.merges) {
          const Rect x = vertical ? Rect{static_cast<uint32_t>(dest.r0 + k) + m.r0, edge.c0 + m.c0, static_cast<uint32_t>(dest.r0 + k) + m.r1, edge.c0 + m.c1}
                                  : Rect{edge.r0 + m.r0, static_cast<uint32_t>(dest.c0 + k) + m.c0, edge.r0 + m.r1, static_cast<uint32_t>(dest.c0 + k) + m.c1};
          if (std::none_of(tabs.begin(), tabs.end(), [&](const model::Table& tb) { return tb.range.Intersects(x); })) made.push_back(x);
        }
      }
      if (!made.empty()) {
        NoteTouched();
        NoteFormat(sheet, dest);
        auto& mg = M(sheet)->merges.mut();
        mg.insert(mg.end(), made.begin(), made.end());
      }
    }
  }
  FillValidations(sheet, edge, dest, vertical, dir == 2 || dir == 3);
  s0 = S(sheet);
  if (vertical && rect.c0 == 0 && rect.c1 >= s0->col_limit - 1) FillLineSizes(sheet, true, edge.r0, edge.r0, dest.r0, dest.r1);
  if (!vertical && rect.r0 == 0 && rect.r1 >= s0->row_limit - 1) FillLineSizes(sheet, false, edge.c0, edge.c0, dest.c0, dest.c1);
  // the cells a fill wrote are used, whatever they hold (Excel 16, measured by keys 2026-12-03: Ctrl+D on F3 of an empty
  // sheet, then Ctrl+End stays on F3; Ctrl+Space, Ctrl+D goes to F1048576); the whole sheet's fill excepted, whose used
  // range is the columns that hold something (Ctrl+A, Ctrl+D over A1:D1 is A1:D1048576, measured)
  const bool whole_sheet = rect.r0 == 0 && rect.c0 == 0 && rect.r1 >= s0->row_limit - 1 && rect.c1 >= s0->col_limit - 1;
  if (!whole_sheet) {  // (a refused fill returned above)
    Sheet* ms = M(sheet);
    // across the fill only as far as the line it copies holds something: Ctrl+R over B:B beside A1:D6 leaves Ctrl+End on
    // D6 (Excel 16, measured by keys 2026-12-15, key_diff seed 10201), the line cut to the used range as it was copied
    Rect used_part = dest;
    if (!vertical && dest.r1 >= ms->row_limit - 1) used_part.r1 = std::max(dest.r0, std::min(dest.r1, edge.r0 + line.rows - 1));
    if (vertical && dest.c1 >= ms->col_limit - 1) used_part.c1 = std::max(dest.c0, std::min(dest.c1, edge.c0 + line.cols - 1));
    ms->Touch(used_part.r0, used_part.c0);
    ms->Touch(std::min(used_part.r1, ms->row_limit - 1), std::min(used_part.c1, ms->col_limit - 1));
  }
  if (whole_target) {
    // the line copied counts as changed (Excel's Change event names the whole range filled), but nothing was written
    // there: a dynamic array's spilled values in it stay its values. Marked as written, they left the spill as typed
    // values and its anchor showed #SPILL! (Ctrl+R over F1:G3 right of =SEQUENCE(3) in F1; key_diff seed 16201)
    std::vector<Rect> parts{edge};
    if (const Sheet* es = S(sheet)) {
      for (const auto& [k, sp] : *es->spills) {
        if (sp.cse || !sp.rect.Intersects(edge)) continue;
        std::vector<Rect> next;
        for (const Rect& p : parts) {
          for (const Rect& q : SubtractRect(p, sp.rect)) next.push_back(q);
          if (p.Contains(sp.rect.r0, sp.rect.c0)) next.push_back(Rect::Cell(sp.rect.r0, sp.rect.c0));  // (the anchor's formula is the line's)
        }
        parts = std::move(next);
        if (parts.size() > 64) {
          parts.clear();
          break;
        }
      }
    }
    for (const Rect& p : parts) MarkChanged(sheet, p, kSrcUser);
  }
}

// what pasting `line` (one row going down / up, one column going sideways) over every line of dest does, a source
// cell at a time: its content with FillFrom (one shared formula, millions of cells), blanks cleared in one go, its style
// set on the cells that don't have it. The whole sheet's Ctrl+D took no time where a paste per row took minutes
// the line a fill copies was cut to the used range: the cells past it in the fill's lines show their own line's format
// there, so a fill to the sheet's last row (column) gives the filled lines the line's own format
void Document::FillFormatsPastLine(uint32_t sheet, const Rect& edge, const Rect& dest, bool vertical) {
  Sheet* s = M(sheet);
  if (!s || s->protection->on) return;  // (a protected sheet's lines' formats ask permissions of their own)
  // the rows past the used range show column A's own format there (the line was cut to the used range): every column
  // takes it, and the few rows above the fill are given back what they showed. B500 stayed plain under rows 3:1048576
  // filled right from a column A formatted whole. So for any fill right to the last row: D7 kept column D's percent
  // under Ctrl+R over C5:D1048576 once a format of D5:D1048576 went to column D (key_diff case 1694)
  if (!vertical && dest.r1 >= s->row_limit - 1 &&
      uint64_t{dest.r0} * (std::min(dest.c1, s->col_limit - 1) - dest.c0 + 1) <= 20'000'000) {
    const auto& cs0 = *s->col_styles;
    const auto ai = cs0.find(edge.c0);
    const uint32_t sa = ai != cs0.end() ? ai->second : 0;
    bool differs = false;
    for (uint32_t c = dest.c0; c <= dest.c1 && c < s->col_limit && !differs; ++c) {
      const auto ci = cs0.find(c);
      differs = (ci != cs0.end() ? ci->second : 0) != sa;
    }
    if (differs) {
      const uint32_t c1 = std::min(dest.c1, s->col_limit - 1);
      std::vector<std::vector<uint32_t>> shown(dest.r0);  // rows above: what each of their cells showed
      for (uint32_t r = 0; r < dest.r0; ++r) {
        shown[r].resize(c1 - dest.c0 + 1);
        for (uint32_t c = dest.c0; c <= c1; ++c) shown[r][c - dest.c0] = s->GetStyle(r, c);
      }
      auto& cm = s->col_styles.mut();
      for (uint32_t c = dest.c0; c <= c1; ++c) {
        if (sa) cm[c] = sa;
        else cm.erase(c);
      }
      NoteDims(sheet, false, dest.c0, c1);
      // (the cells given back their look are part of the step: unnoted, Undo left them a style of their own and lost
      // F2's, doc_fuzz --wide --more seed 24016880010)
      if (dest.r0 > 0) NoteFormat(sheet, Rect{0, dest.c0, dest.r0 - 1, c1});
      for (uint32_t r = 0; r < dest.r0; ++r) {
        for (uint32_t c = dest.c0; c <= c1; ++c) s->ShowStyle(r, c, shown[r][c - dest.c0]);
      }
    }
  }
  // and a fill down to the last column: the columns past the used range show each filled row's own format there, so
  // the rows take the line's row format and the columns left of the fill are given back what they showed (a format of
  // E8:XFD9 goes to rows 8:9, as Excel's)
  if (vertical && dest.c1 >= s->col_limit - 1 && dest.c0 > 0 && dest.Rows() <= kFewRowsStyled &&
      uint64_t{dest.c0} * dest.Rows() <= 20'000'000) {
    const auto& rs0 = *s->row_styles;
    const auto ai = rs0.find(edge.r0);
    const uint32_t sa = ai != rs0.end() ? ai->second : 0;
    uint64_t same = 0;  // the filled rows whose own format is the line's already
    bool other = false;
    for (auto it = rs0.lower_bound(dest.r0); it != rs0.end() && it->first <= dest.r1; ++it) {
      if (it->second == sa) ++same;
      else other = true;
    }
    if (sa ? same != dest.Rows() : other) {
      const uint32_t r1 = std::min(dest.r1, s->row_limit - 1);
      std::vector<uint32_t> shown(static_cast<size_t>(r1 - dest.r0 + 1) * dest.c0);  // the cells left of the fill
      for (uint32_t r = dest.r0; r <= r1; ++r) {
        for (uint32_t c = 0; c < dest.c0; ++c) shown[size_t{r - dest.r0} * dest.c0 + c] = s->GetStyle(r, c);
      }
      auto& rm = s->row_styles.mut();
      for (uint32_t r = dest.r0; r <= r1; ++r) {
        if (sa) rm[r] = sa;
        else rm.erase(r);
      }
      NoteDims(sheet, true, dest.r0, r1);
      NoteFormat(sheet, Rect{dest.r0, 0, r1, dest.c0 - 1});
      for (uint32_t r = dest.r0; r <= r1; ++r) {
        for (uint32_t c = 0; c < dest.c0; ++c) s->ShowStyle(r, c, shown[size_t{r - dest.r0} * dest.c0 + c]);
      }
    }
  }
}

void Document::FillLinesInBulk(uint32_t sheet, const Rect& edge, const Rect& dest, bool vertical, const ClipData& line) {
  FillScope fill_scope(filling);  // (no table look: Document::filling)
  if (Refuse(sheet, &dest)) return;
  if (dest.Count() > 1'000'000 && txn_depth_ > 0) pending_undo_.structural = true;  // undone with the whole version
  EnsureRowLimit(sheet, dest.r1);
  Sheet* s = M(sheet);
  if (!s) return;
  {
    auto& m = s->merges.mut();  // merged areas under the fill go, as under a paste
    m.erase(std::remove_if(m.begin(), m.end(), [&](const Rect& x) { return x.Intersects(dest); }), m.end());
  }
  EraseRich(sheet, dest);
  if (!M(sheet)->cond_formats->empty()) ClearCondFormats(sheet, dest);
  const uint32_t n = vertical ? line.cols : line.rows;
  // the part of dest a source cell goes into
  auto lane = [&](uint32_t k) {
    return vertical ? Rect{dest.r0, edge.c0 + k, dest.r1, edge.c0 + k} : Rect{edge.r0 + k, dest.c0, edge.r0 + k, dest.c1};
  };
  // contents: a run of blank source cells clears its lanes at once
  for (uint32_t k = 0; k < n;) {
    const ClipCell& cc = line.cells[k];
    if (cc.formula || !cc.value.IsEmpty()) {
      FillFrom(sheet, vertical ? edge.r0 : edge.r0 + k, vertical ? edge.c0 + k : edge.c0, {lane(k)});
      ++k;
      continue;
    }
    uint32_t e = k;
    while (e + 1 < n && !line.cells[e + 1].formula && line.cells[e + 1].value.IsEmpty()) ++e;
    const Rect a = lane(k), b = lane(e);
    ClearContents(sheet, Rect{std::min(a.r0, b.r0), std::min(a.c0, b.c0), std::max(a.r1, b.r1), std::max(a.c1, b.c1)});
    k = e + 1;
  }
  // fonts inside the texts go with the cells, as a paste of values and formats takes them
  if (!line.rich.empty()) {
    NoteRegion(sheet, dest);
    auto& rich = M(sheet)->rich.mut();
    for (const auto& [idx, rt] : line.rich) {
      const Rect a = lane(static_cast<uint32_t>(idx));
      for (uint32_t r = a.r0; r <= a.r1; ++r) {
        for (uint32_t c = a.c0; c <= a.c1; ++c) rich[(uint64_t{r} << 16) | c] = rt;
      }
    }
  }
  // hyperlinks go with the cells too, as a paste takes them (Excel 16, measured: FillDown)
  EraseLinksIn(sheet, dest);
  if (!line.links.empty()) {
    std::vector<std::pair<uint64_t, model::Hyperlink>> put;
    for (const auto& [idx, l] : line.links) {
      const Rect a = lane(static_cast<uint32_t>(idx));
      for (uint32_t r = a.r0; r <= a.r1 && put.size() < kMaxSheetLinks; ++r) {
        for (uint32_t c = a.c0; c <= a.c1 && put.size() < kMaxSheetLinks; ++c) put.emplace_back((uint64_t{r} << 16) | c, l);
      }
    }
    std::sort(put.begin(), put.end(), [](const auto& x, const auto& y) { return x.first < y.first; });
    PutLinks(sheet, put);
  }
  // the copied cells' conditional formats cover their lanes: a rule that looks the same as one already on the sheet
  // grows that one, as a paste per line grows it a line at a time (a million times over a whole column)
  for (const ClipData::Rule& cr : line.rules) {
    model::CfRule nr = cr.rule;
    for (Rect& x : nr.ranges) {
      x = vertical ? Rect{dest.r0, edge.c0 + x.c0, dest.r1, edge.c0 + x.c1} : Rect{edge.r0 + x.r0, dest.c0, edge.r0 + x.r1, dest.c1};
    }
    if (nr.ranges.empty()) continue;
    const core::CellPos nb{nr.ranges.front().r0, nr.ranges.front().c0};
    nr = RebasedRule(nr, cr.base, nb);
    bool grown = false;
    Sheet* ws = M(sheet);
    for (const model::CfRule& ex : *ws->cond_formats) {
      if (ex.ranges.empty()) continue;
      const core::CellPos eb{ex.ranges.front().r0, ex.ranges.front().c0};
      if (!model::SameRuleLook(RebasedRule(nr, nb, eb), RebasedRule(ex, eb, eb))) continue;
      const uint32_t eid = ex.id;
      NoteTouched();
      for (auto& y : ws->cond_formats.mut()) {
        if (y.id != eid) continue;
        y.ranges.insert(y.ranges.end(), nr.ranges.begin(), nr.ranges.end());
        // listed as Excel lists them (B2:B10, not B2,B3:B10), the formulas following the first cell (measured 2026-12-02)
        if (y.ranges.size() <= 64) {
          const core::CellPos ob{y.ranges.front().r0, y.ranges.front().c0};
          core::TidyAreas(&y.ranges);
          const core::CellPos tb{y.ranges.front().r0, y.ranges.front().c0};
          if (!(ob == tb)) y = RebasedRule(std::move(y), ob, tb);
        }
      }
      grown = true;
      break;
    }
    if (!grown) {
      nr.id = 0;
      AddCondFormat(sheet, std::move(nr));
    }
  }
  // styles: each source cell's on its lane. A line that is a whole row (column) with a row (column) style gives that
  // style to the filled rows (columns), so only the cells styled otherwise need one of their own
  s = M(sheet);
  auto& table = wb_.styles.mut();
  uint32_t line_style = 0;
  bool by_lines = false;
  if (vertical && dest.c0 == 0 && dest.c1 == core::kMaxCols - 1) {
    if (auto it = s->row_styles->find(edge.r0); it != s->row_styles->end()) {
      line_style = it->second;
      auto& rs = s->row_styles.mut();
      for (uint32_t r = dest.r0; r <= dest.r1; ++r) rs[r] = line_style;
      NoteDims(sheet, true, dest.r0, dest.r1);
      by_lines = true;
    }
  } else if (!vertical && dest.r0 == 0 && dest.r1 == s->row_limit - 1) {
    if (auto it = s->col_styles->find(edge.c0); it != s->col_styles->end()) {
      line_style = it->second;
      auto& cs = s->col_styles.mut();
      for (uint32_t c = dest.c0; c <= dest.c1; ++c) cs[c] = line_style;
      NoteDims(sheet, false, dest.c0, dest.c1);
      by_lines = true;
    }
  }
  // a fill that covers whole rows from column A (whole columns from row 1): every cell of those lines is the source's
  // or the fill's, so each line takes the source cell's style as its own line style and only the cells styled
  // otherwise are written (Ctrl+R over whole rows whose column A had borders wrote 17 billion cells, basics seq283522)
  s = M(sheet);
  const bool whole_rows = !vertical && !by_lines && edge.c0 == 0 && dest.c1 >= s->col_limit - 1;
  const bool whole_cols = vertical && !by_lines && edge.r0 == 0 && dest.r1 >= s->row_limit - 1;
  if ((whole_rows || whole_cols) && n > 0) {
    NoteDims(sheet, whole_rows, whole_rows ? edge.r0 : edge.c0, (whole_rows ? edge.r0 : edge.c0) + n - 1);
    auto& lines = whole_rows ? s->row_styles.mut() : s->col_styles.mut();
    // a row whose source cell is plain under columns with formats keeps a Normal style of its own, which wins over the
    // columns' as Excel's row records do: erased, the columns' formats (column A's border, which every column took from
    // FillFormatsPastLine) showed on every row and each of its 16,383 cells was set back one by one (basics seq812720:
    // Ctrl+R over the whole sheet after Outside Borders and Clear All froze YCGrid at 6 GB)
    const bool plain_own = whole_rows && !s->col_styles->empty();
    for (uint32_t k = 0; k < n; ++k) {
      const ClipCell& cc = line.cells[k];
      const uint32_t id = table.Intern(cc.has_style ? cc.style : Style{});
      const uint32_t at = (whole_rows ? edge.r0 : edge.c0) + k;
      if (id) lines[at] = id;
      else if (plain_own) lines[at] = model::kStyleOwnNormal;
      else lines.erase(at);
    }
  }
  // a fill down to the last row from a row below the first: the columns take the source cells' styles as theirs and
  // the cells above keep what they show, as a format of all but a few rows does (ModifyAllButRows). Cell by cell, Fill
  // Down of C4:XFD1048576 under inside borders over C5:XFD1048576 wrote 17 billion styles and ran out of memory
  // (doc_fuzz seed 24025040173)
  const bool to_last_row = vertical && !by_lines && !whole_cols && n > 0 && dest.r1 >= s->row_limit - 1 &&
                           uint64_t{dest.r1} - dest.r0 + 1 > dest.r0 && uint64_t{dest.r0} * n <= 20'000'000;
  if (to_last_row) {
    NoteDims(sheet, false, edge.c0, edge.c0 + n - 1);
    if (dest.r0 > 0) NoteFormat(sheet, Rect{0, edge.c0, dest.r0 - 1, edge.c0 + n - 1});
    auto& cols = s->col_styles.mut();
    std::vector<std::tuple<uint32_t, uint32_t, uint32_t>> keep;  // row, column, the style it shows now
    for (uint32_t k = 0; k < n; ++k) {
      const ClipCell& cc = line.cells[k];
      const uint32_t id = table.Intern(cc.has_style ? cc.style : Style{});
      const uint32_t c = edge.c0 + k;
      const auto ci = cols.find(c);
      const uint32_t old = ci != cols.end() ? ci->second : 0;
      if (old == id) continue;
      for (uint32_t r = 0; r < dest.r0; ++r) {
        if (!s->GetOwnStyle(r, c) && !s->row_styles->count(r)) keep.emplace_back(r, c, old);
      }
      if (id) cols[c] = id;
      else cols.erase(c);
    }
    for (const auto& [r, c, st] : keep) s->ShowStyle(r, c, st);
  }
  if (!by_lines) FillFormatsPastLine(sheet, edge, dest, vertical);
  // each cell is written only where it doesn't show the style already: a cell shows its own style, else its row's,
  // else its column's (a whole sheet in italics with a formula in XFD1048576 wrote 17 billion cells)
  s = M(sheet);
  const auto& rs = *s->row_styles;
  const auto& cs = *s->col_styles;
  auto inherited = [&](uint32_t r, uint32_t c) -> uint32_t {
    if (auto it = rs.find(r); it != rs.end()) return it->second;
    if (auto it = cs.find(c); it != cs.end()) return it->second;
    return 0;
  };
  // a line's own Normal shows what no style shows
  auto looks_same = [](uint32_t a, uint32_t b) {
    return a == b || ((a == 0 || a == model::kStyleOwnNormal) && (b == 0 || b == model::kStyleOwnNormal));
  };
  std::unordered_map<uint32_t, std::vector<uint32_t>> other_cols;  // style -> the lane's columns whose style isn't it
  for (uint32_t k = 0; k < n; ++k) {
    const ClipCell& cc = line.cells[k];
    const uint32_t id = table.Intern(cc.has_style ? cc.style : Style{});
    const Rect a = lane(k);
    // the cells with a style of their own take the copied one (a paste writes it where it differs)
    std::vector<std::pair<uint32_t, uint32_t>> own;
    ForEachCellInTiles(s->meta, a, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
      if (t.style[idx] && t.style[idx] != id) own.emplace_back(r, c);
    });
    for (auto [r, c] : own) s->ShowStyle(r, c, id);
    // the others: where what they show isn't the copied style (the default under a row's or column's formats is the
    // cell's own Normal, as in Excel)
    auto fix = [&](uint32_t r, uint32_t c) {
      if (!s->GetOwnStyle(r, c) && !looks_same(inherited(r, c), id)) s->ShowStyle(r, c, id);
    };
    if (vertical) {
      const uint32_t c = a.c0;
      const auto ci = cs.find(c);
      const uint32_t base = by_lines ? line_style : ci != cs.end() ? ci->second : 0;
      if (base != id) {
        for (uint32_t r = a.r0; r <= a.r1; ++r) fix(r, c);
      } else if (!by_lines) {
        for (auto it = rs.lower_bound(a.r0); it != rs.end() && it->first <= a.r1; ++it) fix(it->first, c);
      }
    } else {
      const uint32_t r = a.r0;
      if (auto ri = rs.find(r); ri != rs.end()) {
        if (!looks_same(ri->second, id)) {
          for (uint32_t c = a.c0; c <= a.c1; ++c) fix(r, c);
        }
      } else {
        auto [it, fresh] = other_cols.try_emplace(id);
        if (fresh) {
          for (uint32_t c = a.c0; c <= a.c1; ++c) {
            const auto ci = cs.find(c);
            if ((ci != cs.end() ? ci->second : 0) != id) it->second.push_back(c);
          }
        }
        for (const uint32_t c : it->second) fix(r, c);
      }
    }
  }
  NoteFormat(sheet, dest);
  // the used range grows by the lanes filled, not by dest: a whole sheet filled down from a row of four cells made
  // the whole sheet used, and Ctrl+C of it then refused 17 billion cells (basics seed 2390). The line was copied cut
  // to the used range, so its n lanes are all the fill wrote
  if (n > 0) {
    const Rect filled = vertical ? Rect{dest.r0, edge.c0, dest.r1, edge.c0 + n - 1} : Rect{edge.r0, dest.c0, edge.r0 + n - 1, dest.c1};
    s->Touch(filled.r0, filled.c0);
    s->Touch(filled.r1, filled.c1);
  }
  MarkChanged(sheet, dest, kSrcUser);
}

void Document::FillFrom(uint32_t sheet, uint32_t r, uint32_t c, const std::vector<Rect>& areas) {
  FillScope fill_scope(filling);  // (no table look: Document::filling)
  const ClipData one = Copy(sheet, Rect::Cell(r, c));
  if (one.rows != 1 || one.cols != 1) return;
  const ClipCell& cell = one.cells[0];
  const auto* f = cell.formula ? static_cast<const formula::CompiledFormula*>(cell.formula.get()) : nullptr;
  // Ctrl+Enter beside a table whose growth waits (defer_table_growth): the cells filled are the entry's too
  if (defer_table_growth && (cell.formula || !cell.value.IsEmpty())) NoteDeferredWrite(sheet, areas);
  uint64_t total = 0;
  for (const Rect& a : areas) total += a.Count();
  // undone with the whole version: undoing millions of cells one region at a time took the screen for a second
  if (total > 1'000'000 && txn_depth_ > 0) pending_undo_.structural = true;
  for (const Rect& want : areas) {
    if (Refuse(sheet, &want)) continue;
    EnsureRowLimit(sheet, want.r1);
    Sheet* s = M(sheet);
    if (!s) return;
    const Rect a{want.r0, want.c0, std::min<uint32_t>(want.r1, s->row_limit - 1), std::min<uint32_t>(want.c1, core::kMaxCols - 1)};
    // where every relative reference stays on the sheet the formula is the same (its R1C1 key): one id for all
    int64_t rlo = 0, rhi = int64_t{s->row_limit} - 1, clo = 0, chi = int64_t{core::kMaxCols} - 1;
    uint32_t shared = 0;
    if (f) {
      formula::Node probe = f->root;
      formula::ForEachRef(probe, [&](formula::RefSpec& ref) {
        if (!ref.HasCells()) return;  // #REF!A1 moves off the sheet as any reference (FixOutOfBounds)
        auto rows = [&](const formula::RefCoord& k) {
          if (!k.abs) rlo = std::max(rlo, -k.v), rhi = std::min(rhi, int64_t{s->row_limit} - 1 - k.v);
        };
        auto cols = [&](const formula::RefCoord& k) {
          if (!k.abs) clo = std::max(clo, -k.v), chi = std::min(chi, int64_t{core::kMaxCols} - 1 - k.v);
        };
        if (!ref.whole_cols) rows(ref.r0), ref.is_range ? rows(ref.r1) : void();
        if (!ref.whole_rows) cols(ref.c0), ref.is_range ? cols(ref.c1) : void();
      });
      auto it = formula_ids_.find(f->key);
      shared = it != formula_ids_.end() ? it->second : InternFormula(f->root);
    }
    for (uint32_t dc = a.c0; dc <= a.c1; ++dc) {
      for (uint32_t dr = a.r0; dr <= a.r1; ++dr) {
        if (dr == r && dc == c) continue;
        s = M(sheet);
        if (s->GetFormula(dr, dc)) {
          UnregisterFormulaCell(sheet, dr, dc);
          s->SetFormula(dr, dc, 0);
        }
        if (!f) {
          s->SetValue(dr, dc, cell.value);
          continue;
        }
        uint32_t id = shared;
        if (dr < rlo || dr > rhi || dc < clo || dc > chi) {  // near an edge: references off the sheet become #REF!
          formula::Node copy = f->root;
          if (FixOutOfBounds(copy, core::CellPos{dr, dc}, s->row_limit)) id = InternFormula(std::move(copy));
          s = M(sheet);
        }
        s->SetValue(dr, dc, cell.formula ? Value() : cell.value);  // (entered, not copied: 0 in a cycle, Excel 16, measured)
        s->SetFormula(dr, dc, id);
        RegisterFormulaCell(sheet, dr, dc, id);
        if (!auto_calc) entered_.push_back(Key(sheet, dr, dc));
      }
    }
    s = M(sheet);
    if (cell.formula || !cell.value.IsEmpty()) {
      s->Touch(a.r0, a.c0);
      s->Touch(a.r1, a.c1);
    }
    MarkChanged(sheet, a, kSrcUser);
  }
}

void Document::FillRight(uint32_t sheet, const Rect& rect, bool whole_target) { FillEdge(sheet, rect, 1, whole_target); }

namespace {

// the last run of digits in a text counts on, as in Excel: "Item7" -> prefix "Item", number 7, 1 digit; "x1y" ->
// "x", 1, suffix "y" ("Day1 PM" -> Day2 PM). A number past a long's range (Item99999999999) is no series: it repeats
// - but a text that starts with a number and a space counts that one on, without its leading zeros (Excel 16, measured
// 2026-12-02 over 90 texts: 2024 Q1 -> 2025 Q1, 12 of 20 -> 13 of 20, 007 agent -> 8 agent; 2024Q1 -> 2024Q2)
bool SplitTrailingNumber(const std::string& s, std::string* prefix, int64_t* n, size_t* width, std::string* suffix) {
  size_t lead = 0;
  while (lead < s.size() && std::isdigit(static_cast<unsigned char>(s[lead]))) ++lead;
  if (lead > 0 && lead < s.size() && s[lead] == ' ' && lead <= 10 && std::stoll(s.substr(0, lead)) <= 2147483647) {
    *prefix = {};
    *n = std::stoll(s.substr(0, lead));
    *width = 0;
    *suffix = s.substr(lead);
    return true;
  }
  size_t e = s.size();
  while (e > 0 && !std::isdigit(static_cast<unsigned char>(s[e - 1]))) --e;
  size_t i = e;
  while (i > 0 && std::isdigit(static_cast<unsigned char>(s[i - 1]))) --i;
  if (i == e || e - i > 10) return false;
  const int64_t v = std::stoll(s.substr(i, e - i));
  if (v > 2147483647) return false;
  *prefix = s.substr(0, i);
  *n = v;
  *width = s[i] == '0' ? e - i : 0;  // only a number written with leading zeros keeps its digits (Item10 up is Item9)
  *suffix = s.substr(e);
  return true;
}

// "Q3", "Qtr3", "Qtr 3", "Quarter 3" (any case), and text without a number after it ("Q4 x" -> Q1 x): the prefix (with
// its space), the quarter 1-4 and the rest
bool SplitQuarter(const std::string& s, std::string* prefix, int* q, std::string* rest) {
  size_t i = 0;
  while (i < s.size() && std::isalpha(static_cast<unsigned char>(s[i]))) ++i;
  const std::string head = Lower(std::string_view(s).substr(0, i));
  if (head != "q" && head != "qtr" && head != "quarter") return false;
  while (i < s.size() && s[i] == ' ') ++i;
  if (i >= s.size() || s[i] < '1' || s[i] > '4') return false;
  for (size_t k = i + 1; k < s.size(); ++k) {
    if (std::isdigit(static_cast<unsigned char>(s[k]))) return false;
  }
  *prefix = s.substr(0, i);
  *q = s[i] - '0';
  *rest = s.substr(i + 1);
  return true;
}

// "4Q24", "1Q 2024": quarters of a year, 4Q24 followed by 1Q25 (Excel 16, measured 2026-12-02)
bool SplitQuarterYear(const std::string& s, int64_t* n, std::string* middle, size_t* width) {
  if (s.size() < 4 || s[0] < '1' || s[0] > '4' || (s[1] != 'Q' && s[1] != 'q')) return false;
  size_t i = 2;
  while (i < s.size() && s[i] == ' ') ++i;
  const size_t digits = s.size() - i;
  if (digits != 2 && digits != 4) return false;
  for (size_t k = i; k < s.size(); ++k) {
    if (!std::isdigit(static_cast<unsigned char>(s[k]))) return false;
  }
  *middle = s.substr(1, i - 1);
  *width = digits;
  *n = std::stoll(s.substr(i)) * 4 + (s[0] - '1');
  return true;
}

// "1st Period", "2nd", "3rd place" (a leading number with its English ordinal suffix): the number and what follows
bool SplitOrdinal(const std::string& s, int64_t* n, std::string* rest) {
  size_t i = 0;
  while (i < s.size() && std::isdigit(static_cast<unsigned char>(s[i]))) ++i;
  if (i == 0 || i > 15 || i + 2 > s.size()) return false;
  const std::string suf = Lower(std::string_view(s).substr(i, 2));
  if (suf != "st" && suf != "nd" && suf != "rd" && suf != "th") return false;
  if (i + 2 < s.size() && std::isalpha(static_cast<unsigned char>(s[i + 2]))) return false;  // "1stop"
  *n = std::stoll(s.substr(0, i));
  *rest = s.substr(i + 2);
  return true;
}

std::string Ordinal(int64_t n) {
  const int64_t t = n % 100, u = n % 10;
  const char* suf = (t >= 11 && t <= 13) ? "th" : u == 1 ? "st" : u == 2 ? "nd" : u == 3 ? "rd" : "th";
  return std::to_string(n) + suf;
}

// the least-squares line through ys at 0, 1, 2...: Excel's trend fill. Evenly spaced values keep the first as the
// base (1, 3 -> 5, 7 exactly); others take the fitted line's (1, 3, 4 -> 5.67, 7.17, 8.67)
void TrendLine(const std::vector<double>& ys, double* base, double* step) {
  const double n = static_cast<double>(ys.size());
  double sx = 0, sy = 0, sxx = 0, sxy = 0;
  for (size_t k = 0; k < ys.size(); ++k) {
    const double x = static_cast<double>(k);
    sx += x;
    sy += ys[k];
    sxx += x * x;
    sxy += x * ys[k];
  }
  *step = (n * sxy - sx * sy) / (n * sxx - sx * sx);
  *base = ys[0];
  double scale = 1, off = 0;
  for (size_t k = 0; k < ys.size(); ++k) {
    scale = std::max(scale, std::fabs(ys[k]));
    off = std::max(off, std::fabs(ys[k] - (ys[0] + *step * static_cast<double>(k))));
  }
  if (off > 1e-9 * scale) *base = (sy - *step * sx) / n;
}

// a lane of two or more cells that are all one kind of text series (one list's items, quarters after one prefix,
// ordinals before one text, one text before a number) continues by the step between them, as in Excel: Jan, Feb ->
// Mar, Apr; Jan, Apr -> Jul, Oct; Item 1, Item 3 -> Item 5. A lane of mixed kinds repeats, each cell counting on
// by one (text1, textA -> text2, textA)
struct TextSeries {
  int kind = 0;                     // 0 none, 1 list item, 2 quarter, 3 ordinal, 4 number, 5 quarter of a year
  std::vector<std::string> items;   // the list
  std::string affix;                // the quarter's or trailing number's prefix, the ordinal's rest
  std::string suffix;               // what follows the number (x1y)
  size_t width = 0;                 // a trailing number keeps its leading zeros to this many digits
  double base = 0, step = 0;        // the position (list index, quarter, number) at the first cell, per cell
  bool quarters = false;            // an ordinal before Q alone (1st Q): 1st to 4th, then 1st again
  bool full_digits = false;         // the number is written in full-width digits, and goes on so
};

// the text with its full-width digits (U+FF10..U+FF19) as ASCII ones, when it has some and no ASCII digit
bool FoldFullDigits(const std::string& s, std::string* out) {
  bool any = false;
  out->clear();
  for (size_t i = 0; i < s.size(); ++i) {
    if (s[i] >= '0' && s[i] <= '9') return false;
    if (static_cast<unsigned char>(s[i]) == 0xEF && i + 2 < s.size() && static_cast<unsigned char>(s[i + 1]) == 0xBC &&
        static_cast<unsigned char>(s[i + 2]) >= 0x90 && static_cast<unsigned char>(s[i + 2]) <= 0x99) {
      *out += static_cast<char>('0' + (static_cast<unsigned char>(s[i + 2]) - 0x90));
      i += 2;
      any = true;
      continue;
    }
    *out += s[i];
  }
  return any;
}

// what kind of series one text is in and its place there (the list's index, the quarter, the number); spaces after it
// are not part of it (Excel 16, measured 2026-12-02: "Item 9 " is followed by "Item 10")
bool SplitTextSeries(const std::string& text, TextSeries* ts, int64_t* num, int* list = nullptr) {
  std::string s = text;
  while (!s.empty() && s.back() == ' ') s.pop_back();
  *ts = TextSeries{};
  int at = -1, idx = 0, q = 0;
  // a list's item with a period after it (Jan., mon.) goes on through the list without one (Excel 16, measured
  // 2026-12-10: Jan. is followed by Feb, Mar; Monday. by Tuesday; feature walk f3-16 copied it)
  if (FindInFillLists(text, &at, &idx) || (s.size() > 1 && s.back() == '.' && FindInFillLists(s.substr(0, s.size() - 1), &at, &idx))) {
    ts->kind = 1;
    ts->items = AllFillLists()[static_cast<size_t>(at)];
    *num = idx;
  } else if (SplitQuarter(s, &ts->affix, &q, &ts->suffix)) {
    ts->kind = 2;
    *num = q - 1;
  } else if (SplitQuarterYear(s, num, &ts->affix, &ts->width)) {
    ts->kind = 5;
  } else if (SplitOrdinal(s, num, &ts->affix)) {
    ts->kind = 3;
    // 1st Q, 2nd Q... wrap after 4th Q (1st Qtr and 1st Quarter count on: Excel 16, measured 2026-12-10; feature walk
    // f3-16 went on to 5th Q)
    std::string rest = ts->affix;
    while (!rest.empty() && rest.front() == ' ') rest.erase(rest.begin());
    while (!rest.empty() && rest.back() == ' ') rest.pop_back();
    ts->quarters = (rest == "Q" || rest == "q") && *num >= 1 && *num <= 4;
  } else if (SplitTrailingNumber(s, &ts->affix, num, &ts->width, &ts->suffix)) {
    ts->kind = 4;
  } else if (std::string half; FoldFullDigits(s, &half) && SplitTrailingNumber(half, &ts->affix, num, &ts->width, &ts->suffix)) {
    // a number in full-width digits counts on in full-width digits (Excel 16, measured 2026-12-12, finder f27-11:
    // the first place, month 1, q9 in full-width repeated)
    ts->kind = 4;
    ts->full_digits = true;
  } else {
    return false;
  }
  if (list) *list = at;
  ts->base = static_cast<double>(*num);
  ts->step = 1;
  return true;
}

bool SameWords(std::string_view a, std::string_view b) {
  auto trim = [](std::string_view x) {
    while (!x.empty() && (x.front() == ' ' || x.front() == '-')) x.remove_prefix(1);
    while (!x.empty() && (x.back() == ' ' || x.back() == '-')) x.remove_suffix(1);
    return x;
  };
  a = trim(a), b = trim(b);
  return a == b || Lower(std::string(a)) == Lower(std::string(b));
}

bool LaneTextSeries(const std::vector<const ClipCell*>& seq, TextSeries* out, std::vector<double>* positions = nullptr) {
  const size_t n = seq.size();
  if (n < 2) return false;
  TextSeries ts;
  std::vector<double> pos(n);
  int list0 = -1;
  int64_t cycle = 0, prev = 0;
  // the list that holds every seed, when one does: an item in two lists (the second month of two Chinese lists) goes on
  // in the one the others are in (Excel 16, measured 2026-12-12, finder f27-10: the eleventh month, the twelfth lunar
  // month go on with the first lunar month)
  const auto lists = AllFillLists();
  int common = -1;
  std::vector<int> common_idx(n, 0);
  for (size_t li = 0; li < lists.size() && common < 0; ++li) {
    bool every = true;
    for (size_t k = 0; k < n && every; ++k) {
      if (!seq[k]->value.IsString()) return false;
      std::string s(seq[k]->value.str());
      while (!s.empty() && s.back() == ' ') s.pop_back();
      for (char& ch : s) ch = static_cast<char>(std::tolower(static_cast<unsigned char>(ch)));
      const FillList& l = lists[li];
      const auto it = std::find_if(l.begin(), l.end(), [&](const std::string& item) {
        if (item.size() != s.size()) return false;
        for (size_t q = 0; q < s.size(); ++q) {
          if (std::tolower(static_cast<unsigned char>(item[q])) != static_cast<unsigned char>(s[q])) return false;
        }
        return true;
      });
      every = it != l.end();
      common_idx[k] = every ? static_cast<int>(it - l.begin()) : 0;
    }
    if (every) common = static_cast<int>(li);
  }
  for (size_t k = 0; k < n; ++k) {
    if (seq[k]->formula || !seq[k]->value.IsString()) return false;
    TextSeries one;
    int list = -1;
    int64_t num = 0;
    if (!SplitTextSeries(std::string(seq[k]->value.str()), &one, &num, &list)) return false;
    if (common >= 0 && one.kind == 1) {
      list = common;
      one.items = lists[static_cast<size_t>(common)];
      num = common_idx[k];
    }
    if (k == 0) {
      ts = one;
      list0 = list;
      cycle = ts.kind == 1 ? static_cast<int64_t>(ts.items.size()) : ts.kind == 2 || (ts.kind == 3 && ts.quarters) ? 4 : 0;
      pos[0] = static_cast<double>(num);
    } else {
      // the words around the number are compared without case and the spaces beside it (Excel 16, measured: Item1,
      // item2 -> Item3; Item1, Item 3 -> Item5), the first cell's are written
      if (one.kind != ts.kind || list != list0 || one.full_digits != ts.full_digits || !SameWords(one.affix, ts.affix) || !SameWords(one.suffix, ts.suffix)) return false;
      ts.width = std::max(ts.width, one.width);  // the digits of the one with leading zeros (Item10, Item07 -> Item04)
      if (cycle > 0) {  // the shorter way round the list: Nov, Dec, Jan count on by one
        int64_t d = ((num - prev) % cycle + cycle) % cycle;
        if (d * 2 > cycle) d -= cycle;
        pos[k] = pos[k - 1] + static_cast<double>(d);
      } else {
        pos[k] = static_cast<double>(num);
      }
    }
    prev = num;
  }
  TrendLine(pos, &ts.base, &ts.step);
  *out = std::move(ts);
  if (positions) *positions = std::move(pos);
  return true;
}

// the series' text at position x (0 = the first source cell)
std::string TextSeriesAt(const TextSeries& ts, double x) {
  const int64_t p = std::llround(ts.base + ts.step * x);
  switch (ts.kind) {
    case 1: {
      const int64_t cycle = static_cast<int64_t>(ts.items.size());
      return ts.items[static_cast<size_t>((p % cycle + cycle) % cycle)];
    }
    case 2: return ts.affix + std::to_string((p % 4 + 4) % 4 + 1) + ts.suffix;
    case 3: return Ordinal(ts.quarters ? ((p - 1) % 4 + 4) % 4 + 1 : p < 0 ? -p : p) + ts.affix;
    case 5: {
      const int64_t wrap = ts.width == 2 ? 400 : 40000, at = (p % wrap + wrap) % wrap;
      std::string year = std::to_string(at / 4);
      year.insert(0, ts.width - std::min(ts.width, year.size()), '0');
      return std::to_string(at % 4 + 1) + ts.affix + year;
    }
    default: {
      std::string digits = std::to_string(p < 0 ? -p : p);
      if (digits.size() < ts.width) digits.insert(0, ts.width - digits.size(), '0');
      if (ts.full_digits) {
        std::string full;
        for (char ch : digits) {
          full += static_cast<char>(0xEF);
          full += static_cast<char>(0xBC);
          full += static_cast<char>(0x90 + (ch - '0'));
        }
        digits = std::move(full);
      }
      return ts.affix + digits + ts.suffix;
    }
  }
}

}  // namespace

// the first section shows the day of the month (d or dd; ddd and dddd are the weekday)
bool FormatShowsDay(std::string_view code) {
  bool in_q = false;
  int bracket = 0;
  for (size_t i = 0; i < code.size(); ++i) {
    const char ch = static_cast<char>(std::tolower(static_cast<unsigned char>(code[i])));
    if (code[i] == '\\') {
      ++i;
      continue;
    }
    if (ch == '"') in_q = !in_q;
    if (in_q) continue;
    if (ch == '[') ++bracket;
    else if (ch == ']') bracket = std::max(0, bracket - 1);
    else if (ch == ';') break;
    else if (!bracket && ch == 'd') {
      size_t run = 1;
      while (i + run < code.size() && std::tolower(static_cast<unsigned char>(code[i + run])) == 'd') ++run;
      if (run <= 2) return true;
      i += run - 1;
    }
  }
  return false;
}

bool IsTimeOnlyFormat(std::string_view code) {
  if (!formula::IsDateFormat(code)) return false;
  bool date = false, time = false, in_q = false;
  int bracket = 0;
  for (size_t i = 0; i < code.size(); ++i) {
    const char ch = static_cast<char>(std::tolower(static_cast<unsigned char>(code[i])));
    if (code[i] == '\\') {
      ++i;
      continue;
    }
    if (ch == '"') in_q = !in_q;
    if (in_q) continue;
    if (ch == '[') ++bracket;
    else if (ch == ']') bracket = std::max(0, bracket - 1);
    else if (ch == 'h' || ch == 's') time = true;  // also [h] elapsed hours
    else if (!bracket && (ch == 'y' || ch == 'd' || ch == 'e' || ch == 'g' || ch == 'b')) date = true;
    if (ch == ';') break;  // the first section decides
  }
  return time && !date;
}

bool FillTextSeries(std::string_view text) {
  TextSeries ts;
  int64_t num = 0;
  return SplitTextSeries(std::string(text), &ts, &num);
}

std::string NextFillText(std::string_view text) {
  TextSeries ts;
  int64_t num = 0;
  return SplitTextSeries(std::string(text), &ts, &num) ? TextSeriesAt(ts, 1) : std::string();
}

namespace {

// ---- AutoFill of dates, times, blanks and text series: Excel 16's rules, measured --------------------------------

int64_t FloorDiv(int64_t a, int64_t b) { return a >= 0 ? a / b : -((-a + b - 1) / b); }

// the date months on as Fill Months moves it: the same day, or the month's last day when the month is shorter (Jan 30
// -> Feb 29, Mar 30); with keep_end the last day of a month stays the last day (Feb 29 -> Mar 31, Apr 30), as Fill
// Months does and Fill Years doesn't (Feb 28, 2023 -> Feb 28, 2024)
double ShiftMonths(double day, int64_t months, bool keep_end) {
  int y = 0, m = 0, d = 0;
  if (!formula::SerialToYmd(day, &y, &m, &d)) return day;
  const int64_t mm = (m - 1) + months;
  const int64_t ny = y + FloorDiv(mm, 12), nm = mm - FloorDiv(mm, 12) * 12 + 1;
  if (ny < 0 || ny > 99999) return day;
  const int last = formula::DaysInMonth(static_cast<int>(ny), static_cast<int>(nm));
  const int nd = keep_end && d == formula::DaysInMonth(y, m) ? last : std::min(d, last);
  return formula::DateSerial(ny, nm, nd);
}

// a seed months on with the first one, counted as a day of the first's month (Mar 1 after Feb 29 is Feb 30, Feb 1
// after Jan 15 is Jan 32) and moved as that day: a day up to 30 the new month lacks is its last day (Feb 30, 2025 is
// Feb 28), a later one runs on into the next month as DATE does (Feb 31, 2025 is Mar 3, Apr 31 is May 1); with
// keep_end the first's month's last day stays the last day (Excel 16, measured)
double ShiftWithFirst(double first, double day, int64_t months, bool keep_end) {
  int y = 0, m = 0, d = 0;
  if (!formula::SerialToYmd(first, &y, &m, &d)) return day;
  const int64_t v = d + static_cast<int64_t>(day - first);
  const int64_t mm = (m - 1) + months;
  const int64_t ny = y + FloorDiv(mm, 12), nm = mm - FloorDiv(mm, 12) * 12 + 1;
  if (ny < 0 || ny > 99999) return day;
  const int last = formula::DaysInMonth(static_cast<int>(ny), static_cast<int>(nm));
  if (keep_end && v == formula::DaysInMonth(y, m)) return formula::DateSerial(ny, nm, last);
  if (v >= 1 && v <= 30) return formula::DateSerial(ny, nm, std::min<int64_t>(v, last));
  return formula::DateSerial(ny, nm, 1) + static_cast<double>(v - 1);
}

// a Saturday or Sunday Fill Weekdays steps onto (by weeks, months or years) moves back to the Friday before it
double WeekdayBack(double day) {
  const int wd = formula::Weekday(day);
  return wd == 7 ? day - 1 : wd == 1 ? day - 2 : day;
}

// count weekdays on (back when negative), weekends skipped: Friday + 1 is Monday, and so is Saturday + 1
double AddWeekdays(double day, int64_t count) {
  if (count == 0) return day;
  const int dirn = count > 0 ? 1 : -1;
  const int wd = formula::Weekday(day);
  if (wd == 7 || wd == 1) day += dirn > 0 ? (wd == 7 ? -1 : -2) : (wd == 7 ? 2 : 1);  // from the Friday / Monday
  int64_t left = count < 0 ? -count : count;
  day += static_cast<double>(dirn * 7 * (left / 5));
  left %= 5;
  while (left > 0) {
    day += dirn;
    const int w = formula::Weekday(day);
    if (w != 1 && w != 7) --left;
  }
  return day;
}

bool Close(double a, double b, double scale) { return std::fabs(a - b) <= 1e-9 * std::max(1.0, scale); }

double ScaleOf(const std::vector<double>& v) {
  double s = 1;
  for (double x : v) s = std::max(s, std::fabs(x));
  return s;
}

// values evenly spaced (two always are): the step between them
// what AutoFill counts a number on as, by its format (Excel 16, measured): a number in General joins numbers in any
// other number format, but numbers (1,000), currency and percentages each in their own format are a series of their
// own ([50%, 1,000] count on 0.5 and 1000 apart, [10%, 20.5%] together), and so are dates and times ([1, 9:30] by 1
// and by an hour, [9:30, 2024/1/1] by an hour and by a day)
enum class FillKind { General, Number, Currency, Percent, Scientific, Date, Time };

FillKind KindOfFormat(std::string_view code) {
  if (code.empty() || code == "General") return FillKind::General;
  if (IsTimeOnlyFormat(code)) return FillKind::Time;
  if (formula::IsDateFormat(code)) return FillKind::Date;
  bool in_q = false, pct = false, sci = false, cur = false, general = false;
  for (size_t i = 0; i < code.size(); ++i) {
    const char ch = code[i];
    if (ch == '\\') {
      ++i;
      continue;
    }
    if (ch == '"') {
      in_q = !in_q;
      continue;
    }
    if (ch == ';') break;
    if (in_q) {
      cur = cur || ch == '$';
      continue;
    }
    if (ch == '[') {
      const size_t e = code.find(']', i);
      if (e == std::string_view::npos) break;
      cur = cur || (i + 1 < code.size() && code[i + 1] == '$');
      i = e;
      continue;
    }
    pct = pct || ch == '%';
    sci = sci || ((ch == 'E' || ch == 'e') && i + 1 < code.size() && (code[i + 1] == '+' || code[i + 1] == '-'));
    cur = cur || ch == '$';
    general = general || (ch == 'G' && code.substr(i, 7) == "General");
  }
  if (pct) return FillKind::Percent;
  if (sci) return FillKind::Scientific;
  if (cur) return FillKind::Currency;
  return general ? FillKind::General : FillKind::Number;
}

bool SameFillKind(FillKind a, FillKind b) {
  auto plain = [](FillKind k) { return k <= FillKind::Scientific; };
  return a == b || (a == FillKind::General && plain(b)) || (b == FillKind::General && plain(a));
}

// Fill Days, Weekdays, Months, Years and the trends repeat every text but the names Fill Days and Weekdays step (the
// built-in lists of days) and Fill Months steps (of months): Excel 16, measured (Fill Days of Jan repeats it)
bool ListStepsUnder(int list, int type) {
  const bool days = list == 0 || list == 1 || list == 4 || list == 5, months = list == 2 || list == 3 || list == 6;
  return (days && (type == 5 || type == 6)) || (months && type == 7);
}

// the day name `weekdays` weekdays after the one at idx of a list of days (Sunday first): Fri -> Mon
int WeekdayNameAfter(int idx, int64_t weekdays) {
  if (idx < 1 || idx > 5) return static_cast<int>(((idx + weekdays) % 7 + 7) % 7);  // a weekend day: as days
  return 1 + static_cast<int>(((idx - 1 + weekdays) % 5 + 5) % 5);
}

// a time AutoFill counts back past midnight goes round to the day before (1:00, 0:00 -> 23:00), as Excel shows no
// negative time
double WrapTime(double v) { return v < 0 ? v - std::floor(v) : v; }

bool Evenly(const std::vector<double>& v, double* step) {
  if (v.size() < 2) return false;
  *step = v[1] - v[0];
  const double scale = ScaleOf(v);
  for (size_t i = 2; i < v.size(); ++i) {
    if (!Close(v[i] - v[i - 1], *step, scale)) return false;
  }
  return true;
}

// values on one straight line over their positions: the line's value at position 0 and its step a position
bool OnLine(const std::vector<double>& xs, const std::vector<double>& ys, double* a, double* b) {
  if (xs.size() < 2) return false;
  *b = (ys.back() - ys.front()) / (xs.back() - xs.front());
  *a = ys.front() - *b * xs.front();
  const double scale = ScaleOf(ys);
  for (size_t i = 0; i < xs.size(); ++i) {
    if (!Close(ys[i], *a + *b * xs[i], scale)) return false;
  }
  return true;
}

// the least-squares line through the points: its value at position 0 and its step a position
void FitLine(const std::vector<double>& xs, const std::vector<double>& ys, double* a, double* b) {
  const double n = static_cast<double>(xs.size());
  double sx = 0, sy = 0, sxx = 0, sxy = 0;
  for (size_t i = 0; i < xs.size(); ++i) {
    sx += xs[i];
    sy += ys[i];
    sxx += xs[i] * xs[i];
    sxy += xs[i] * ys[i];
  }
  *b = (n * sxy - sx * sy) / (n * sxx - sx * sx);
  *a = (sy - *b * sx) / n;
}

// dates a whole number of months apart, on one day of the month or all on their month's last day, at one time of day:
// the step in months (0 when they aren't, or are all in one month)
int64_t MonthStep(const std::vector<double>& v, bool* ends) {
  int y0 = 0, m0 = 0, d0 = 0;
  if (v.size() < 2 || !formula::SerialToYmd(std::floor(v[0]), &y0, &m0, &d0)) return 0;
  const double frac = v[0] - std::floor(v[0]);
  bool same_day = true, all_ends = d0 == formula::DaysInMonth(y0, m0);
  int64_t prev = int64_t{y0} * 12 + m0, step = 0;
  for (size_t i = 1; i < v.size(); ++i) {
    int y = 0, m = 0, d = 0;
    if (!formula::SerialToYmd(std::floor(v[i]), &y, &m, &d) || v[i] - std::floor(v[i]) != frac) return 0;
    same_day = same_day && d == d0;
    all_ends = all_ends && d == formula::DaysInMonth(y, m);
    if (!same_day && !all_ends) return 0;
    const int64_t cur = int64_t{y} * 12 + m;
    if (i == 1) step = cur - prev;
    else if (cur - prev != step) return 0;
    prev = cur;
  }
  *ends = all_ends && !same_day;
  return step;
}

// three or more dates, each in a later or earlier month than the one before on the same day or a month end, that
// MonthStep doesn't take as one series (Jan 31, Feb 29, Mar 29; Jun 30, Jul 30, Sep 30): every fill repeats them
bool MonthlyPairs(const std::vector<double>& v) {
  if (v.size() < 3) return false;
  const double frac = v[0] - std::floor(v[0]);
  for (size_t i = 1; i < v.size(); ++i) {
    int y1 = 0, m1 = 0, d1 = 0, y2 = 0, m2 = 0, d2 = 0;
    if (!formula::SerialToYmd(std::floor(v[i - 1]), &y1, &m1, &d1) || !formula::SerialToYmd(std::floor(v[i]), &y2, &m2, &d2) ||
        v[i] - std::floor(v[i]) != frac || (y1 == y2 && m1 == m2)) {
      return false;
    }
    if (d1 != d2 && (d1 != formula::DaysInMonth(y1, m1) || d2 != formula::DaysInMonth(y2, m2))) return false;
  }
  return true;
}

// What AutoFill writes into one lane past its source, worked out once for the lane: out[t - n] for the lane's cell t
// (t >= n counted from the source's first cell, or back from its last going up or left). Excel 16, measured:
//  - Blank cells repeat, and the cells around them form one series: 1, blank, 5 go on 9, blank, 13, 17 (the numbers
//    by their order) when the numbers are evenly spaced in value and in place; on the line through their places when
//    only that is straight (1, 2, blank, 4 -> 5, 6, blank, 8); otherwise numbers follow the best-fit line over the
//    places, blank places too, and dates, times and text repeat as they are.
//  - Dates: two or more on one day of the month go on by months (or years), others by their step in days; three or
//    more unevenly spaced repeat, and so do three or more each whole months after the one before but without one
//    step (Jan 31, Feb 29, Mar 29), whatever the fill. Fill Days, Weekdays, Months and Years drop the time of day.
//    Seeds that aren't a series in that unit move on a unit a round (Jan 1, Jan 2 -> Feb 1, Feb 2): the first one by
//    the unit, the others as days of the first's month moved with it (Feb 1 after Jan 15 is Jan 32 and becomes Feb
//    32, Mar 3; Mar 1 after Feb 29 is Feb 30 and becomes Feb 28, 2025; Jan 31 after Jan 1 becomes Feb 29). Fill
//    Years of month ends keeps them month ends (Jan 31, Feb 28, 2023 -> Feb 29, 2024). Fill Weekdays steps dates a day
//    apart by weekdays, dates two to seven days apart by weeks a round, others by months, and moves a weekend it
//    lands on back to Friday. Linear and growth trends of dates and times repeat them.
//  - A time steps by an hour; Fill Days and the like repeat times.
//  - Text series (Item1, Jan, Q1) must be evenly spaced, or they repeat (Jan, Feb, Apr -> Jan, Feb, Apr).
// Lanes with formulas, of mixed kinds (numbers and text) and of plain numbers without blanks are left to the cell by
// cell rules (false).
bool PlanFillLane(const std::vector<const ClipCell*>& seq, std::string_view fmt, int type, uint32_t total, bool back,
                  std::vector<Value>* out) {
  const int64_t n = static_cast<int64_t>(seq.size());
  if (n == 0 || type == 1 || type == 3) return false;
  std::vector<int64_t> item_of(seq.size(), -1);
  std::vector<double> pos;  // the places of the cells that aren't blank
  bool nums = true, texts = true;
  for (int64_t k = 0; k < n; ++k) {
    const ClipCell& cc = *seq[k];
    if (cc.formula) return false;
    if (cc.value.IsEmpty()) continue;
    item_of[k] = static_cast<int64_t>(pos.size());
    pos.push_back(static_cast<double>(k));
    nums = nums && cc.value.IsNumber();
    texts = texts && cc.value.IsString();
  }
  const int64_t m = static_cast<int64_t>(pos.size());
  if (m == 0 || (!nums && !texts)) return false;
  // numbers with blanks before or after them: those blanks repeat in their places, and the series is the numbers' own
  // span, its length the period: a trend of the numbers in order without blanks inside it, the span's plan with them
  // (_, 1, 2, _, 4 -> _, 5, 6, _, 8, _, 9; 1, 2, _, 3, _ -> 3.71, 4.36, 5, 5.64, _, 6.29: Excel 16, measured 2026-12-04
  // over 11 lanes down and up, macro_diff seed 437; by their places in the whole lane they went on by its length)
  if (nums && m >= 2 && (pos.front() > 0 || pos.back() < static_cast<double>(n - 1)) && (type == 0 || type == 2 || type == 4) &&
      !formula::IsDateFormat(fmt)) {
    const int64_t first = static_cast<int64_t>(pos.front()), s = static_cast<int64_t>(pos.back()) - first + 1;
    const std::vector<const ClipCell*> span(seq.begin() + first, seq.begin() + first + s);
    const int64_t rounds = static_cast<int64_t>(total) / n + 2;
    std::vector<Value> in;
    double base = 0, step = 0;
    const bool trend = s == m;  // no blanks inside: the numbers' trend line
    if (trend) {
      std::vector<double> ys;
      for (const ClipCell* cc : span) ys.push_back(cc->value.number());
      TrendLine(ys, &base, &step);
    } else if (!PlanFillLane(span, fmt, type, static_cast<uint32_t>(s * (rounds + 1)), back, &in)) {
      return false;
    }
    out->assign(total > n ? static_cast<size_t>(total - n) : 0, Value{});
    for (int64_t t = n; t < static_cast<int64_t>(total); ++t) {
      const int64_t x = back ? -(t - n + 1) : t;
      const int64_t r = FloorDiv(x, n), k = x - r * n;
      if (k < first || k >= first + s) continue;  // a blank around the numbers
      const int64_t xs = r * s + (k - first);
      if (trend) {
        (*out)[static_cast<size_t>(t - n)] = Value::Number(base + step * static_cast<double>(xs));
        continue;
      }
      const int64_t idx = back ? -1 - xs : xs - s;
      if (idx >= 0 && idx < static_cast<int64_t>(in.size())) (*out)[static_cast<size_t>(t - n)] = in[static_cast<size_t>(idx)];
    }
    return true;
  }
  const bool blanks = m != n;
  const bool inner = static_cast<int64_t>(pos.back() - pos.front()) + 1 != m;  // blanks between the items
  double pos_step = 0;
  const bool pos_even = m < 2 || Evenly(pos, &pos_step);
  std::vector<double> ys;
  for (double p : pos) ys.push_back(seq[static_cast<size_t>(p)]->value.IsNumber() ? seq[static_cast<size_t>(p)]->value.number() : 0);

  // fill every cell past the source with f(x, k, r, i): x the place counted from the first source cell, k the
  // source cell it repeats, r the round (1 the first one past the source, -1 going back), i k's item (-1 blank)
  auto emit = [&](auto&& f) {
    out->assign(total > n ? static_cast<size_t>(total - n) : 0, Value{});
    for (int64_t t = n; t < static_cast<int64_t>(total); ++t) {
      const int64_t x = back ? -(t - n + 1) : t;
      const int64_t r = FloorDiv(x, n), k = x - r * n;
      (*out)[static_cast<size_t>(t - n)] = f(x, k, r, item_of[static_cast<size_t>(k)]);
    }
    return true;
  };
  auto repeat = [&]() {
    return emit([&](int64_t, int64_t k, int64_t, int64_t) { return seq[static_cast<size_t>(k)]->value; });
  };
  // the items as one series by their order (g counts the items, the source's first 0), blanks repeating
  auto by_order = [&](auto&& at) {
    return emit([&](int64_t, int64_t k, int64_t r, int64_t i) {
      return i < 0 ? seq[static_cast<size_t>(k)]->value : at(r * m + i);
    });
  };
  // the items on the line through their places, blanks repeating
  auto by_place = [&](auto&& at) {
    return emit([&](int64_t x, int64_t k, int64_t, int64_t i) { return i < 0 ? seq[static_cast<size_t>(k)]->value : at(x); });
  };
  // evenly spaced by order, with blanks only around them or in an even pattern: the series by order
  double step = 0;
  const bool even = m >= 2 && Evenly(ys, &step);
  const bool order_ok = !inner || pos_even;

  if (texts && type >= 5) {
    std::vector<int> idxs;
    int list0 = -1;
    for (double p : pos) {
      int list = -1, idx = 0;
      // texts of several kinds: cell by cell (Fill Days of Mon, Feb steps Mon and repeats Feb)
      if (!FindInFillLists(std::string(seq[static_cast<size_t>(p)]->value.str()), &list, &idx) || (list0 >= 0 && list != list0)) return false;
      list0 = list;
      idxs.push_back(idx);
    }
    if (!ListStepsUnder(list0, type)) return repeat();
    const bool weekdays = type == 6 && std::all_of(idxs.begin(), idxs.end(), [](int i) { return i >= 1 && i <= 5; });
    if (weekdays) {  // Mon, Wed -> Fri, Tue, Thu: counted in weekdays
      std::vector<double> wk;
      for (int i : idxs) wk.push_back(i - 1);
      double wstep = 1;
      if (m >= 2 && !Evenly(wk, &wstep)) return repeat();
      const FillList L = AllFillLists()[static_cast<size_t>(list0)];
      return by_order([&](int64_t g) {
        const int64_t w = static_cast<int64_t>(std::llround(wk[0] + wstep * static_cast<double>(g)));
        return Value::String(L[static_cast<size_t>(1 + ((w % 5) + 5) % 5)]);
      });
    }
  }
  if (texts) {
    if (m < 2) return false;  // one text counts on by one a round, cell by cell
    std::vector<const ClipCell*> items;
    for (double p : pos) items.push_back(seq[static_cast<size_t>(p)]);
    TextSeries ts;
    std::vector<double> tpos;
    if (!LaneTextSeries(items, &ts, &tpos)) return false;  // not one kind of series: cell by cell
    double tstep = 0, a = 0, b = 0;
    if (Evenly(tpos, &tstep) && order_ok) {
      ts.base = tpos[0];
      ts.step = tstep;
      return by_order([&](int64_t g) { return Value::String(TextSeriesAt(ts, static_cast<double>(g))); });
    }
    if (inner && OnLine(pos, tpos, &a, &b)) {
      ts.base = a;
      ts.step = b;
      return by_place([&](int64_t x) { return Value::String(TextSeriesAt(ts, static_cast<double>(x))); });
    }
    return repeat();
  }

  const bool is_time = IsTimeOnlyFormat(fmt);
  const bool is_date = !is_time && formula::IsDateFormat(fmt);
  const double y0 = ys[0];
  double a = 0, b = 0;
  if (!is_date && !is_time) {  // plain numbers with blanks among them
    if (!blanks) return false;
    if (type >= 5 && type <= 8) return repeat();  // days, months... of numbers repeat them
    if ((type == 9 || type == 10) && m >= 2) {    // a trend over the places, blank ones too
      if (type == 10) {
        std::vector<double> logs;
        for (double y : ys) {
          if (y <= 0) return repeat();
          logs.push_back(std::log(y));
        }
        FitLine(pos, logs, &a, &b);
        return emit([&](int64_t x, int64_t, int64_t, int64_t) { return Value::Number(std::exp(a + b * static_cast<double>(x))); });
      }
      FitLine(pos, ys, &a, &b);
      return emit([&](int64_t x, int64_t, int64_t, int64_t) { return Value::Number(a + b * static_cast<double>(x)); });
    }
    if (m == 1) return by_order([&](int64_t g) { return Value::Number(y0 + static_cast<double>(g)); });
    if (!inner) {  // 1, 2, 4, blank: the best-fit line by order
      double base = 0, slope = 0;
      TrendLine(ys, &base, &slope);
      return by_order([&](int64_t g) { return Value::Number(base + slope * static_cast<double>(g)); });
    }
    if (even && pos_even) return by_order([&](int64_t g) { return Value::Number(y0 + step * static_cast<double>(g)); });
    if (OnLine(pos, ys, &a, &b)) return by_place([&](int64_t x) { return Value::Number(a + b * static_cast<double>(x)); });
    FitLine(pos, ys, &a, &b);
    return emit([&](int64_t x, int64_t, int64_t, int64_t) { return Value::Number(a + b * static_cast<double>(x)); });
  }

  // dates and times: the linear and growth trends repeat them, as Fill Days and the like repeat times
  if (type == 9 || type == 10 || (is_time && type >= 5 && type <= 8)) return repeat();
  if (is_time) {
    if (m == 1) return by_order([&](int64_t g) { return Value::Number(WrapTime(y0 + static_cast<double>(g) / 24.0)); });
    if (even && order_ok) return by_order([&](int64_t g) { return Value::Number(WrapTime(y0 + step * static_cast<double>(g))); });
    if (inner && OnLine(pos, ys, &a, &b)) {
      return by_place([&](int64_t x) { return Value::Number(WrapTime(a + b * static_cast<double>(x))); });
    }
    return repeat();
  }
  bool ends = false;
  if (type < 5 || type > 8) {  // the fill handle, Fill Series, Fill Without Formatting
    const double frac = y0 - std::floor(y0);
    if (m == 1) {
      if (!FormatShowsDay(fmt)) {  // a date shown without its day (mmm-yy) goes on by months
        return by_order([&](int64_t g) { return Value::Number(ShiftMonths(std::floor(y0), g, true) + frac); });
      }
      return by_order([&](int64_t g) { return Value::Number(y0 + static_cast<double>(g)); });
    }
    const int64_t months = MonthStep(ys, &ends);
    if (months != 0 && order_ok) {
      return by_order([&](int64_t g) { return Value::Number(ShiftMonths(std::floor(y0), months * g, ends) + frac); });
    }
    if (months == 0 && MonthlyPairs(ys)) return repeat();
    if (even && order_ok) return by_order([&](int64_t g) { return Value::Number(y0 + step * static_cast<double>(g)); });
    if (inner && OnLine(pos, ys, &a, &b)) return by_place([&](int64_t x) { return Value::Number(a + b * static_cast<double>(x)); });
    return repeat();
  }

  // Fill Days (5), Weekdays (6), Months (7), Years (8): whole days
  std::vector<double> days;
  for (double y : ys) days.push_back(std::floor(y));
  const double d0 = days[0];
  auto num = [](double v) { return Value::Number(v); };
  if (m == 1) {
    return by_order([&](int64_t g) {
      const double v = type == 5 ? d0 + static_cast<double>(g) : type == 6 ? AddWeekdays(d0, g)
                                                                           : ShiftMonths(d0, type == 7 ? g : 12 * g, type == 7);
      return num(v);
    });
  }
  if (!order_ok) return repeat();
  const int64_t months = MonthStep(days, &ends);
  if (months == 0 && MonthlyPairs(days)) return repeat();
  double dstep = 0;
  const bool deven = Evenly(days, &dstep);
  // the seeds r rounds on by a month (or a year) a round: the first by the unit, the others as days of the first's
  // month (ShiftWithFirst); each date of seeds a whole number of months apart moves by itself (Fill Years), a month
  // end staying one when they all are (Jan 31, Feb 28, 2023 -> Feb 29, 2024)
  auto round_on = [&](int64_t i, int64_t r, bool years, bool per_seed) {
    const double di = days[static_cast<size_t>(i)];
    const int64_t units = years ? 12 * r : r;
    if (i == 0 || per_seed) return ShiftMonths(di, units, !years || ends);
    return ShiftWithFirst(d0, di, units, !years);
  };
  switch (type) {
    case 5:
      if (deven) return by_order([&](int64_t g) { return num(d0 + dstep * static_cast<double>(g)); });
      if (months != 0) return by_order([&](int64_t g) { return num(ShiftMonths(d0, months * g, ends)); });
      return repeat();
    case 6:
      if (months != 0) return by_order([&](int64_t g) { return num(WeekdayBack(ShiftMonths(d0, months * g, ends))); });
      if (!deven || dstep == 0) return repeat();
      if (std::fabs(dstep) == 1) return by_order([&](int64_t g) { return num(AddWeekdays(d0, static_cast<int64_t>(dstep) * g)); });
      if (std::fabs(dstep) <= 7) {
        return emit([&](int64_t, int64_t k, int64_t r, int64_t i) {
          return i < 0 ? seq[static_cast<size_t>(k)]->value : num(WeekdayBack(days[static_cast<size_t>(i)] + 7.0 * static_cast<double>(r)));
        });
      }
      return emit([&](int64_t, int64_t k, int64_t r, int64_t i) {
        return i < 0 ? seq[static_cast<size_t>(k)]->value : num(WeekdayBack(round_on(i, r, false, false)));
      });
    case 7:
      if (months != 0) return by_order([&](int64_t g) { return num(ShiftMonths(d0, months * g, ends)); });
      if (!deven) return repeat();
      return emit([&](int64_t, int64_t k, int64_t r, int64_t i) {
        return i < 0 ? seq[static_cast<size_t>(k)]->value : num(round_on(i, r, false, false));
      });
    default:
      if (months != 0 && months % 12 == 0) return by_order([&](int64_t g) { return num(ShiftMonths(d0, months * g, ends)); });
      if (months == 0 && !deven) return repeat();
      return emit([&](int64_t, int64_t k, int64_t r, int64_t i) {
        return i < 0 ? seq[static_cast<size_t>(k)]->value : num(round_on(i, r, true, months != 0));
      });
  }
}

}  // namespace

void Document::SetLinkedPicture(uint32_t sheet, uint32_t shape, uint32_t src_sheet, const Rect& src) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  auto& v = s->linked_pictures.mut();
  v.erase(std::remove_if(v.begin(), v.end(), [&](const Sheet::LinkedPicture& x) { return x.shape == shape; }), v.end());
  if (src.r0 <= src.r1 && src.c0 <= src.c1) v.push_back(Sheet::LinkedPicture{shape, src_sheet, src});
  wb_.dirty = true;
}

void Document::SetTabsSelected(const std::vector<uint32_t>& ids) {
  for (const auto& sc : wb_.sheets) {
    const bool on = std::find(ids.begin(), ids.end(), sc->id) != ids.end();
    if (sc->tab_selected == on) continue;
    if (Sheet* s = M(sc->id)) s->tab_selected = on;
  }
}

std::string Document::AutoFillTip(const model::Workbook& wb, const model::Sheet& s, const Rect& src, const Rect& dest, int type) {
  if (!dest.Contains(src) || dest == src) return {};
  const bool vertical = dest.r0 != src.r0 || dest.r1 != src.r1;
  const Rect from = vertical ? Rect{src.r0, src.c0, src.r1, src.c0} : Rect{src.r0, src.c0, src.r0, src.c1};
  const Rect to = vertical ? Rect{dest.r0, src.c0, dest.r1, src.c0} : Rect{src.r0, dest.c0, src.r0, dest.c1};
  if (to.Count() > 200000) return {};
  Document d;
  const uint32_t sh = d.wb().sheets[0]->id;
  for (uint32_t r = from.r0; r <= from.r1; ++r) {
    for (uint32_t c = from.c0; c <= from.c1; ++c) {
      if (s.GetFormula(r, c)) return {};
      d.SetValue(sh, r, c, s.GetValue(r, c));
      const std::string& code = wb.styles->NumberFormat(wb.styles->Get(s.GetStyle(r, c)));
      if (!code.empty() && code != "General") {
        const uint32_t id = d.wb_.styles.mut().InternString(code);
        d.ModifyStyle(sh, Rect::Cell(r, c), [id](Style& x) { x.numfmt = id; });
      }
    }
  }
  d.AutoFill(sh, from, to, type);
  const uint32_t lr = vertical ? (dest.r1 > src.r1 ? dest.r1 : dest.r0) : src.r0;
  const uint32_t lc = vertical ? src.c0 : (dest.c1 > src.c1 ? dest.c1 : dest.c0);
  const Value& v = d.GetValue(sh, lr, lc);
  if (v.IsEmpty()) return {};
  return DisplayTextOf(v, d.wb().styles->NumberFormat(d.wb().styles->Get(d.S(sh)->GetStyle(lr, lc))));
}

bool Document::MakeTableRoomBelow(uint32_t sheet, const Rect& dest, bool from_above_last_row, bool* made, bool column_a_only) {
  // a fill down inside a table's columns that reaches past its last row makes room for it where the rows below hold
  // something: from the first such row to the fill's end, table rows are inserted (the cells below its whole width move
  // down), and the empty rows before it are taken in (Excel 16, measured: tblfill_down_ cases for FillDown, macro_diff
  // seed 726 for AutoFill from any of the table's rows and DataSeries from a row above its last; a DataSeries from the
  // last row writes over the cells). AutoFill and DataSeries make room only below a table that starts in column A, and
  // write over the cells under one that starts further right (C1:D5 or a one-column D1:D5 over a list, where FillDown
  // makes room under any: Excel 16, measured 2026-12-20, basics case tblfill_autofill)
  if (made) *made = false;
  const Sheet* s0 = S(sheet);
  if (!s0 || s0->tables->empty()) return true;
  std::vector<Rect> room;
  for (const auto& tb : *s0->tables) {
    if (tb.totals || tb.range.r1 >= dest.r1 || tb.range.r1 + 1 < dest.r0 || dest.c0 < tb.range.c0 || dest.c1 > tb.range.c1) continue;
    if (from_above_last_row && dest.r0 >= tb.range.r1) continue;
    if (column_a_only && tb.range.c0 != 0) continue;
    const Rect band{tb.range.r1 + 1, tb.range.c0, dest.r1, tb.range.c1};
    uint32_t first = UINT32_MAX;
    ForEachCellInTiles(s0->values, band, [&](uint32_t r, uint32_t, const model::ValueTile& t, uint32_t idx) {
      if (t.Occupied(idx)) first = std::min(first, r);
    });
    ForEachCellInTiles(s0->meta, band, [&](uint32_t r, uint32_t, const model::MetaTile& t, uint32_t idx) {
      if (t.formula[idx]) first = std::min(first, r);
    });
    if (first != UINT32_MAX) room.push_back(Rect{first, tb.range.c0, dest.r1, tb.range.c1});
  }
  for (const Rect& r : room) {
    if (!InsertCells(sheet, r, /*shift_down=*/true)) return false;
  }
  if (made) *made = !room.empty();
  return true;
}

void Document::AutoFill(uint32_t sheet, const Rect& src, const Rect& dest, int type) {
  FillScope fill_scope(filling);  // (no table look: Document::filling)
  if (RefuseReadOnly(sheet)) return;
  const Sheet* s0 = S(sheet);
  if (!s0) return;
  UndoSelects(dest.Union(src));
  // direction
  int dir;  // 0 down, 1 right, 2 up, 3 left
  if (dest.r1 > src.r1) dir = 0;
  else if (dest.c1 > src.c1) dir = 1;
  else if (dest.r0 < src.r0) dir = 2;
  else if (dest.c0 < src.c0) dir = 3;
  else return;
  const bool vertical = dir == 0 || dir == 2;
  // what the fill writes is refused as a whole before anything changes (part of an array, protection...): the
  // pastes below refused their cells one by one, and the source's merged cells were repeated over the array anyway,
  // a change without an Undo step (doc_fuzz seed 11652641)
  {
    Rect target = dest;
    if (dir == 0) target.r0 = src.r1 + 1;
    else if (dir == 1) target.c0 = src.c1 + 1;
    else if (dir == 2) target.r1 = src.r0 - 1;
    else target.c1 = src.c0 - 1;
    if (target.r0 <= target.r1 && target.c0 <= target.c1 && Refuse(sheet, &target)) return;
  }
  if (FillCutsMerge(*s0, src, dest)) return;
  // a fill down from a table's data past its last row onto rows that hold something inserts table rows for it, as
  // FillDown does; a fill of formats only writes over them (Excel 16, measured, macro_diff seed 726)
  if (dir == 0 && type != 3) {
    if (!MakeTableRoomBelow(sheet, dest, false, nullptr, true)) return;
    s0 = S(sheet);
    if (!s0) return;
  }
  // a fill down from a table's data into or past its totals row adds data rows first: the totals row moves down and the
  // fill lands in the new rows, its calculated columns filled (Excel 16, measured 2026-12-12, finder f17-1: B5:B6 filled
  // to B9 over a totals row in row 7 makes B7:B9 data and the totals row 10; YCGrid wrote 60 into the total)
  if (dir == 0) {
    uint32_t grow_id = 0, k = 0;
    for (const model::Table& t : *s0->tables) {
      if (!t.totals || !t.HasData() || src.c0 < t.range.c0 || src.c1 > t.range.c1) continue;
      if (src.r1 < t.Data().r0 || src.r1 > t.Data().r1 || dest.r1 < t.range.r1) continue;
      grow_id = t.id;
      k = dest.r1 - t.range.r1 + 1;
      break;
    }
    if (grow_id && k <= 100000) {
      for (uint32_t i = 0; i < k; ++i) {
        if (!TableInsertRow(sheet, grow_id, -1)) return;
      }
      s0 = S(sheet);
      if (!s0) return;
    }
  }
  // whole rows (columns) filled down (right): only the columns (rows) that hold something anywhere have lanes; Copy
  // cut whole rows down to the used range and the lanes past it read outside the copy (a crash, dragging rows 3:4)
  Rect lanes_src = src;
  if (vertical && src.c1 >= core::kMaxCols - 1) lanes_src.c1 = s0->has_used ? std::min(src.c1, CutToUsed(*s0, src).c1) : src.c0;
  if (!vertical && src.r1 >= s0->row_limit - 1) lanes_src.r1 = s0->has_used ? std::min(src.r1, CutToUsed(*s0, src).r1) : src.r0;
  if (lanes_src.c1 < lanes_src.c0 || lanes_src.r1 < lanes_src.r0) return;
  const uint32_t lanes = vertical ? static_cast<uint32_t>(lanes_src.Cols()) : static_cast<uint32_t>(lanes_src.Rows());
  const uint32_t n = vertical ? static_cast<uint32_t>(src.Rows()) : static_cast<uint32_t>(src.Cols());
  const uint32_t total = vertical ? static_cast<uint32_t>(dest.Rows()) : static_cast<uint32_t>(dest.Cols());
  if (lanes_src.Count() > 20'000'000) {  // (more than a copy holds)
    NoteTooLarge(sheet, lanes_src);
    return;
  }
  // every cell filled is written by itself: past 20,000,000 of them the fill is refused, as Fill Down and a copy that
  // large are (a whole row's handle dragged past a million hidden rows, on a sheet used to its last column, is a paste
  // for each of 17 billion cells: hours, and memory by the gigabyte until none is left)
  if (total > n && uint64_t{lanes} * (total - n) > 20'000'000) {
    NoteTooLarge(sheet, dest);
    return;
  }
  const ClipData clip = Copy(sheet, lanes_src);
  if (clip.rows * clip.cols == 0 || (vertical ? clip.cols : clip.rows) != lanes || (vertical ? clip.rows : clip.cols) != n) return;
  // cells beside each other across the fill that belong to one series (10 and 20, Jan and Feb, Item1 and Item2; blanks
  // between them don't part them) are a row of headers or values: each repeats where it would count on alone
  // (Excel 16, measured 2026-12-01: 1,035 fills). A number alone in its lane beside other kinds counts on: AAPL, 10
  // filled down is AAPL, 11; each number repeated
  std::vector<char> joined(clip.cells.size(), 0);
  if (lanes > 1) {
    for (uint32_t k = 0; k < n; ++k) {
      auto at = [&](uint32_t lane) { return vertical ? static_cast<size_t>(k) * clip.cols + lane : static_cast<size_t>(lane) * clip.cols + k; };
      std::vector<size_t> run;
      FillKind kind = FillKind::General;
      auto end_run = [&] {
        if (run.size() > 1) {
          for (size_t x : run) joined[x] = 1;
        }
        run.clear();
      };
      for (uint32_t lane = 0; lane < lanes; ++lane) {
        const ClipCell& cc = clip.cells[at(lane)];
        if (cc.value.IsEmpty() && !cc.formula) continue;
        if (cc.formula || (!cc.value.IsNumber() && !cc.value.IsString())) {
          end_run();
          continue;
        }
        bool same = false;
        FillKind mine = FillKind::General;
        if (cc.value.IsNumber()) {
          mine = cc.has_style ? KindOfFormat(wb_.styles->Str(cc.style.numfmt)) : FillKind::General;
          same = !run.empty() && clip.cells[run.back()].value.IsNumber() && SameFillKind(kind, mine);
        } else if (!run.empty()) {
          TextSeries ts;
          same = LaneTextSeries({&clip.cells[run.back()], &cc}, &ts);
        }
        if (!same) {
          end_run();
          kind = mine;
        } else if (kind == FillKind::General) {
          kind = mine;
        }
        run.push_back(at(lane));
      }
      end_run();
    }
  }

  // The conditional formats under the filled cells, once for the fill: left as they are where each lane's filled cells
  // are under the rules its source cells are under and under no other (a fill down its own list), else made to go
  // together and written after the cells, each under its source cell's rules. A paste a cell with its source's rules,
  // each asking every rule and writing its formulas for that cell: two rows of a list with a rule filled down its
  // 300,000 rows took 15 s. (A few cells go one by one as they did.)
  Rect under_fill = dest;
  if (dir == 0) under_fill.r0 = src.r1 + 1;
  else if (dir == 1) under_fill.c0 = src.c1 + 1;
  else if (dir == 2) under_fill.r1 = src.r0 - 1;
  else under_fill.c1 = src.c0 - 1;
  if (vertical) under_fill.c0 = lanes_src.c0, under_fill.c1 = lanes_src.c1;
  else under_fill.r0 = lanes_src.r0, under_fill.r1 = lanes_src.r1;
  enum class Rules { ACell, Stay, Together } rules_go = Rules::ACell;
  if (type != 4 && total > n && uint64_t{lanes} * (total - n) > 256 && !keep_rules_ && !cf_made_way_ && !tile_rules_ && !S(sheet)->cond_formats->empty()) {
    std::vector<std::pair<Rect, Rect>> pairs;
    pairs.reserve(lanes);
    for (uint32_t lane = 0; lane < lanes; ++lane) {
      if (vertical) pairs.emplace_back(Rect{src.r0, src.c0 + lane, src.r1, src.c0 + lane}, Rect{under_fill.r0, src.c0 + lane, under_fill.r1, src.c0 + lane});
      else pairs.emplace_back(Rect{src.r0 + lane, src.c0, src.r0 + lane, src.c1}, Rect{src.r0 + lane, under_fill.c0, src.r0 + lane, under_fill.c1});
    }
    rules_go = SameFormatsAcross(sheet, pairs) ? Rules::Stay : Rules::Together;
  }
  struct KeepRules {
    bool& flag;
    const bool was;
    ~KeepRules() { flag = was; }
  } keep_rules{keep_rules_, keep_rules_};
  if (rules_go != Rules::ACell) keep_rules_ = true;  // (each cell's paste leaves the rules alone)

  for (uint32_t lane = 0; lane < lanes; ++lane) {
    // source sequence
    std::vector<const ClipCell*> seq(n);
    for (uint32_t k = 0; k < n; ++k) {
      const uint32_t i = vertical ? k : lane, j = vertical ? lane : k;
      seq[k] = &clip.cells[static_cast<size_t>(i) * clip.cols + j];
    }
    // the source cells' hyperlinks repeat with them (Excel 16, measured: AutoFill of a linked cell)
    std::vector<const model::Hyperlink*> seq_link(n, nullptr);
    for (const auto& [idx, l] : clip.links) {
      const uint32_t i = static_cast<uint32_t>(idx / clip.cols), j = static_cast<uint32_t>(idx % clip.cols);
      if ((vertical ? j : i) == lane) seq_link[vertical ? i : j] = &l;
    }
    // detect the kind of sequence
    bool all_num = true, any_formula = false, mixed_kinds = false;
    std::vector<FillKind> kinds(n, FillKind::General);
    FillKind lane_kind = FillKind::General;
    bool have_kind = false;
    for (uint32_t k = 0; k < n; ++k) {
      const ClipCell* cc = seq[k];
      all_num = all_num && cc->value.IsNumber() && !cc->formula;
      any_formula = any_formula || cc->formula;
      if (!cc->value.IsNumber() || cc->formula) continue;
      kinds[k] = cc->has_style ? KindOfFormat(wb_.styles->Str(cc->style.numfmt)) : FillKind::General;
      if (!have_kind) {
        lane_kind = kinds[k];
        have_kind = true;
      } else if (!SameFillKind(lane_kind, kinds[k])) {
        mixed_kinds = true;
      } else if (lane_kind == FillKind::General) {
        lane_kind = kinds[k];
      }
    }
    // [1, 9:30]: run by run, not one trend ([2023/12/31, 9:00] with Fill Weekdays: the date moves, the time repeats)
    if (type == 1 || type == 3) mixed_kinds = false;
    if (mixed_kinds) all_num = false;
    double step = 0, base0 = 0;
    bool linear = false;
    if (all_num && n >= 2) {  // Excel's trend fill for two or more numbers
      std::vector<double> ys(n);
      for (uint32_t k = 0; k < n; ++k) ys[k] = seq[k]->value.number();
      TrendLine(ys, &base0, &step);
      linear = true;
    }
    // dates, times, blanks among the cells and text series: worked out for the whole lane
    std::string fmt_item;  // the number format of the first cell that isn't blank
    for (auto* cc : seq) {
      if (cc->value.IsEmpty()) continue;
      if (cc->has_style) fmt_item = std::string(wb_.styles->Str(cc->style.numfmt));
      break;
    }
    std::vector<Value> planned;
    auto joined_at = [&](uint32_t k) { return (type == 0 || type == 4) && joined[vertical ? static_cast<size_t>(k) * clip.cols + lane : static_cast<size_t>(lane) * clip.cols + k] != 0; };
    size_t filled = 0, only = 0;
    for (uint32_t k = 0; k < n; ++k) {
      if (!seq[k]->value.IsEmpty()) ++filled, only = k;
    }
    if (filled == 1 && n == 1 && all_num && lanes > 1 && (type == 0 || type == 4) && !joined_at(0)) all_num = false;  // counts on by one
    const bool plan = !mixed_kinds && !(filled == 1 && joined_at(static_cast<uint32_t>(only))) && PlanFillLane(seq, fmt_item, type, total, dir >= 2, &planned);
    // growth trend: a least-squares fit of log(y): the values follow the fitted curve a * ratio^x (Excel: 1, 3, 4 go
    // on with 9.1577, 18.3154), not the last value times the ratio
    double ratio = 0, growth_a = 0;
    if (type == 10 && all_num && n >= 2) {
      bool positive = true;
      for (auto* cc : seq) positive = positive && cc->value.number() > 0;
      if (positive) {
        double sx = 0, sy = 0, sxx = 0, sxy = 0;
        for (uint32_t k = 0; k < n; ++k) {
          const double x = k, y = std::log(seq[k]->value.number());
          sx += x;
          sy += y;
          sxx += x * x;
          sxy += x * y;
        }
        const double slope = (n * sxy - sx * sy) / (n * sxx - sx * sx);
        ratio = std::exp(slope);
        growth_a = std::exp((sy - slope * sx) / n);
      }
    }
    // mixed patterns (e.g. 1, 2, Jan): each run of numbers of one kind forms its own linear series, advancing by
    // "slope x run length" per round (Excel behavior); blanks inside a run don't end it (1, blank, 5, a -> 9, blank,
    // 13, a), text, a formula or a number of another kind does. One number alone counts on by 1 a round, a time by an
    // hour, a date shown without its day by a month (Excel 16, measured)
    std::vector<double> run_step(n, 0.0);
    // a run's seed goes on from the run's trend line at its place, not from itself: 20, 5, $5 above a date fill on with
    // -5, -12.5, -20 (Excel 16, measured 2026-12-03 by data_diff seed 901; from the seeds, -2.5, -17.5, -17.5)
    std::vector<double> run_fit(n, std::numeric_limits<double>::quiet_NaN());
    std::vector<char> by_month(n, 0);
    // a run of dates a whole number of months apart goes on by months, its length times the step a round: Jan 5, Feb 5,
    // AAPL filled up is Nov 5, Dec 5, AAPL (Excel 16, measured 2026-12-04 by data_diff seed 907; a fit of the days gave
    // Nov 4, Mar 8 going down)
    std::vector<int64_t> run_months(n, 0);
    std::vector<char> run_ends(n, 0);
    // a run of numbers with blanks inside goes on as that run would alone, its span the period: the items on their
    // line through their places with the blanks repeating, or a trend that fills the blanks too (h, 1, 2, blank, 4 ->
    // h, 5, 6, blank, 8; h, 1, 2, blank, 3 -> h, 3.71, 4.36, 5, 5.64: Excel 16, measured 2026-12-04 by macro_diff seed
    // 437 over 16 lanes; a fit of its numbers in order gave 5.83, 7.33)
    std::vector<int> run_plan_of(n, -1);
    std::vector<uint32_t> run_first(n, 0), run_span(n, 0);
    std::vector<std::vector<Value>> run_plans;
    if (!plan && !all_num) {
      uint32_t i = 0;
      while (i < n) {
        if (!seq[i]->value.IsNumber() || seq[i]->formula) {
          ++i;
          continue;
        }
        std::vector<uint32_t> run{i};
        FillKind run_kind = kinds[i];
        uint32_t j = i + 1;
        for (; j < n && !seq[j]->formula && (seq[j]->value.IsNumber() || seq[j]->value.IsEmpty()); ++j) {
          if (!seq[j]->value.IsNumber()) continue;
          if (!SameFillKind(run_kind, kinds[j])) break;
          if (run_kind == FillKind::General) run_kind = kinds[j];
          run.push_back(j);
        }
        const uint32_t L = static_cast<uint32_t>(run.size());
        if (L >= 2) {
          double sx = 0, sy = 0, sxx = 0, sxy = 0;
          for (uint32_t k2 = 0; k2 < L; ++k2) {
            const double x = k2, y = seq[run[k2]]->value.number();
            sx += x;
            sy += y;
            sxx += x * x;
            sxy += x * y;
          }
          const double slope = (L * sxy - sx * sy) / (L * sxx - sx * sx);
          const double intercept = (sy - slope * sx) / L;
          for (uint32_t k2 = 0; k2 < L; ++k2) {
            run_step[run[k2]] = slope * L;
            run_fit[run[k2]] = intercept + slope * k2;
          }
          const uint32_t span = run.back() - run.front() + 1;
          if (span > L && run_kind != FillKind::Date && run_kind != FillKind::Time) {
            const std::vector<const ClipCell*> sub(seq.begin() + run.front(), seq.begin() + run.back() + 1);
            const ClipCell& c0 = *seq[run.front()];
            const std::string fmt = c0.has_style ? std::string(wb_.styles->Str(c0.style.numfmt)) : std::string();
            const uint32_t rounds = total / n + 2;
            std::vector<Value> pl;
            if (PlanFillLane(sub, fmt, type, span * (rounds + 1), dir >= 2, &pl)) {
              run_plans.push_back(std::move(pl));
              for (uint32_t k2 = run.front(); k2 <= run.back(); ++k2) {
                run_plan_of[k2] = static_cast<int>(run_plans.size()) - 1;
                run_first[k2] = run.front();
                run_span[k2] = span;
              }
            }
          }
          if (run_kind == FillKind::Date && type < 5) {
            std::vector<double> ds;
            for (uint32_t k2 = 0; k2 < L; ++k2) ds.push_back(seq[run[k2]]->value.number());
            bool ends = false;
            if (const int64_t months = MonthStep(ds, &ends); months != 0) {
              for (uint32_t k2 = 0; k2 < L; ++k2) {
                run_months[run[k2]] = months * L;
                run_ends[run[k2]] = ends ? 1 : 0;
              }
            }
          }
        } else if (joined_at(i)) {
          run_step[i] = 0;  // beside its like across the fill: repeats
        } else if (type == 9 && (kinds[i] == FillKind::Date || kinds[i] == FillKind::Time)) {
          run_step[i] = 0;  // a linear trend leaves one date or time among other cells (measured)
        } else if (kinds[i] == FillKind::Time) {
          run_step[i] = 1.0 / 24;  // 9:30, a -> 10:30, a
        } else if (kinds[i] == FillKind::Date && seq[i]->has_style && !FormatShowsDay(wb_.styles->Str(seq[i]->style.numfmt))) {
          by_month[i] = 1;  // 12/2024 (Dec-24), a -> Jan-25, a
        } else {
          run_step[i] = 1;  // one number among texts counts on by one a round (1, a -> 2, a, 3)
        }
        i = j;
      }
    }
    // Fill Days, Weekdays, Months, Years: a date among other cells moves by the unit a round (2024/1/31, a -> Feb 29,
    // a), other numbers repeat; the growth trend repeats them all (Excel 16, measured)
    std::vector<char> date_unit(n, 0);
    if (!plan && !all_num && type >= 5 && type != 9) {
      for (uint32_t k2 = 0; k2 < n; ++k2) {
        if (type <= 8 && kinds[k2] == FillKind::Date) date_unit[k2] = static_cast<char>(type - 4);
        run_step[k2] = 0;
        run_fit[k2] = std::numeric_limits<double>::quiet_NaN();
        by_month[k2] = 0;
      }
    }
    // runs of texts of one series among other cells ([Item10, Item2, a99] -> Item18 above, a98): each run goes on by
    // its own step, as numbers do (Item1, Item1 repeat)
    std::vector<TextSeries> text_runs;
    constexpr int kTextRunRepeats = -2;  // in a run of texts that repeats
    std::vector<int> text_run_of(n, -1);
    std::vector<double> text_run_pos(n, 0), text_run_len(n, 0);
    if (!plan && !all_num && type < 5) {
      uint32_t i = 0;
      while (i < n) {
        uint32_t j = i + 1;
        if (seq[i]->value.IsString() && !seq[i]->formula) {
          TextSeries ts;
          while (j < n) {
            std::vector<const ClipCell*> items(seq.begin() + i, seq.begin() + j + 1);
            if (!LaneTextSeries(items, &ts)) break;
            ++j;
          }
          if (j - i >= 2) {
            std::vector<const ClipCell*> items(seq.begin() + i, seq.begin() + j);
            std::vector<double> tpos;
            LaneTextSeries(items, &ts, &tpos);
            // a run whose numbers aren't evenly spaced repeats, as a lane of them alone does (Excel 16, measured
            // 2026-12-06, data_diff seed 916: Jan, Item7, Item1, Item7 fills Feb, Item7, Item1, Item7)
            double even_step = 0;
            const bool even = Evenly(tpos, &even_step);
            if (even) text_runs.push_back(ts);
            for (uint32_t k2 = i; k2 < j; ++k2) {
              text_run_of[k2] = even ? static_cast<int>(text_runs.size()) - 1 : kTextRunRepeats;
              text_run_pos[k2] = k2 - i;
              text_run_len[k2] = j - i;
            }
          }
        }
        i = j;
      }
    }

    for (uint32_t t = n; t < total; ++t) {
      // destination cell position
      uint32_t dr, dc;
      const uint32_t off = t;
      if (dir == 0) {
        dr = src.r0 + off;
        dc = src.c0 + lane;
      } else if (dir == 1) {
        dr = src.r0 + lane;
        dc = src.c0 + off;
      } else if (dir == 2) {
        dr = src.r1 - off;
        dc = src.c0 + lane;
      } else {
        dr = src.r0 + lane;
        dc = src.c1 - off;
      }
      const uint32_t k = (dir == 0 || dir == 1) ? t % n : (n - 1) - (t % n);
      const ClipCell& base = *seq[k];
      // single-cell paste (with formatting and relative formulas)
      ClipData one;
      one.rows = one.cols = 1;
      one.cells.push_back(base);
      if (seq_link[k]) one.links.emplace_back(0, *seq_link[k]);
      // the source cell's conditional formats come with its formats (Excel 16, measured 2026-11-29: B2:C3 filled down
      // to row 5 over a rule on C2:C6 keeps it on C4:C5); without them, the paste took the rule off the filled cells
      if (rules_go == Rules::ACell) {
        const uint32_t si = vertical ? k : lane, sj = vertical ? lane : k;
        for (const ClipData::Rule& cr : clip.rules) {
          if (std::none_of(cr.rule.ranges.begin(), cr.rule.ranges.end(), [&](const Rect& x) { return x.Contains(si, sj); })) continue;
          ClipData::Rule mine = cr;
          mine.rule.ranges = {Rect::Cell(0, 0)};
          one.rules.push_back(std::move(mine));
        }
      }
      const int64_t sign = (dir == 0 || dir == 1) ? 1 : -1;
      // Copy Cells / Fill Formatting Only: the source repeats
      if (type == 1 || type == 3) {
        Paste(sheet, dr, dc, one, type == 3 ? PasteMode::Formats : PasteMode::All);
        continue;
      }
      // the destination's position counted from the first source cell
      const double xpos = (dir == 0 || dir == 1) ? static_cast<double>(t) : -static_cast<double>(t - n + 1);
      // a number the series works out is kept at 15 significant digits, as Excel's: 0.1, 0.2 fill 0.3, 0.4 exactly
      // (Excel 16, measured 2026-12-14 through Range.AutoFill of every type), where the sums left 0.29999999999999993
      // and =INT(A4*10) was 2; a seed repeated keeps every digit it has
      auto series15 = [&](Value v) {
        if (v.IsNumber() && !(base.value.IsNumber() && v.number() == base.value.number())) v = Value::Number(formula::Round15(v.number()));
        return v;
      };
      if (plan) {
        one.cells[0].value = series15(planned[t - n]);
        Paste(sheet, dr, dc, one, type == 4 ? PasteMode::Values : PasteMode::All);
        continue;
      }
      const bool num0 = seq[0]->value.IsNumber();
      const double first = num0 ? seq[0]->value.number() : 0;
      if (!any_formula && all_num && type >= 5 && type <= 8) {
        // Fill Days / Weekdays / Months / Years on numbers that aren't dates: they repeat (Excel)
        Paste(sheet, dr, dc, one);
        continue;
      }
      if (!any_formula && all_num && (type == 2 || type == 9) && n == 1) {
        // Fill Series / linear trend from one number: steps of 1
        one.cells[0].value = series15(Value::Number(first + xpos));
        Paste(sheet, dr, dc, one, type == 4 ? PasteMode::Values : PasteMode::All);
        continue;
      }
      if (!any_formula && type == 10 && all_num && ratio > 0) {
        one.cells[0].value = series15(Value::Number(growth_a * std::pow(ratio, xpos)));
        Paste(sheet, dr, dc, one);
        continue;
      }
      // a run of numbers with blanks inside: the run's own plan at the round and place (a blank in it too)
      const Value* from_run = nullptr;
      if (run_plan_of[k] >= 0 && type < 5) {
        const int64_t m = run_span[k];
        const int64_t r = (dir == 0 || dir == 1) ? static_cast<int64_t>(t / n) : FloorDiv(-(static_cast<int64_t>(t) - n + 1), n);
        const int64_t xs = r * m + (static_cast<int64_t>(k) - run_first[k]);
        const int64_t idx = (dir == 0 || dir == 1) ? xs - m : -1 - xs;
        const auto& pl = run_plans[static_cast<size_t>(run_plan_of[k])];
        if (idx >= 0 && idx < static_cast<int64_t>(pl.size())) from_run = &pl[static_cast<size_t>(idx)];
      }
      if (from_run) {
        one.cells[0].value = series15(*from_run);
      } else if (!base.formula) {
        Value v = base.value;
        const int64_t rounds = sign * static_cast<int64_t>(t / n);
        if (linear) {
          v = Value::Number(base0 + step * xpos);
        } else if (base.value.IsNumber() && date_unit[k]) {
          const double d = base.value.number(), day = std::floor(d);
          const double moved = date_unit[k] == 1 ? day + static_cast<double>(rounds)
                               : date_unit[k] == 2 ? AddWeekdays(day, rounds)
                                                   : ShiftMonths(day, date_unit[k] == 3 ? rounds : 12 * rounds, true);
          v = Value::Number(moved + (d - day));
        } else if (type >= 5 && base.value.IsString()) {
          // Fill Days... among other cells: a day or month name the type steps moves, any other text repeats
          int list = -1, idx = 0;
          if (FindInFillLists(std::string(base.value.str()), &list, &idx) && ListStepsUnder(list, type)) {
            const auto L = AllFillLists()[static_cast<size_t>(list)];
            const int64_t cycle = static_cast<int64_t>(L.size());
            const int64_t ni = type == 6 ? WeekdayNameAfter(idx, rounds) : ((idx + rounds) % cycle + cycle) % cycle;
            v = Value::String(L[static_cast<size_t>(ni)]);
          }
        } else if (base.value.IsNumber() && run_months[k] != 0) {
          const double d = base.value.number();
          v = Value::Number(ShiftMonths(std::floor(d), run_months[k] * rounds, run_ends[k] != 0) + (d - std::floor(d)));
        } else if (base.value.IsNumber() && by_month[k]) {
          const double d = base.value.number();
          v = Value::Number(ShiftMonths(std::floor(d), rounds, true) + (d - std::floor(d)));
        } else if (base.value.IsNumber() && (run_step[k] != 0.0 || !std::isnan(run_fit[k]))) {
          // a flat run goes on at its trend line too: 20, 10, 20, ab fills 16.67 three times (Excel 16, measured by
          // data_diff seed 915), not its seeds again
          const double y = (std::isnan(run_fit[k]) ? base.value.number() : run_fit[k]) + run_step[k] * static_cast<double>(rounds);
          v = Value::Number(kinds[k] == FillKind::Time ? WrapTime(y) : y);
        } else if (text_run_of[k] == kTextRunRepeats) {
          // the seed again
        } else if (text_run_of[k] >= 0) {
          const TextSeries& ts = text_runs[static_cast<size_t>(text_run_of[k])];
          v = Value::String(TextSeriesAt(ts, text_run_pos[k] + text_run_len[k] * static_cast<double>(rounds)));
        } else if (base.value.IsString() && !joined_at(k)) {
          const std::string str(base.value.str());
          int64_t num = 0;
          TextSeries ts;
          if (SplitTextSeries(str, &ts, &num)) v = Value::String(TextSeriesAt(ts, static_cast<double>(sign * static_cast<int64_t>(t / n))));
        }
        one.cells[0].value = series15(v);
      }
      // Fill Without Formatting: values (or formulas) only
      Paste(sheet, dr, dc, one, type == 4 ? (any_formula ? PasteMode::Formulas : PasteMode::Values) : PasteMode::All);
      if (base.formula && !vertical) {
        const uint32_t sr = src.r0 + lane, sc = src.c0 + k;  // the source cell of this one
        ShiftTableColumns(sheet, dr, dc, sr, sc, int64_t{dc} - int64_t{sc});
      }
    }
  }
  keep_rules_ = keep_rules.was;
  if (rules_go == Rules::Together) {
    ClearCondFormats(sheet, under_fill);
    // a lane's filled cells take the rules its source cells are under: one range a lane where they are all under the
    // same ones (lanes beside each other make one block), a cell at a time where they differ
    std::vector<std::vector<Rect>> add(clip.rules.size());
    std::vector<std::vector<size_t>> under(n);
    for (uint32_t lane = 0; lane < lanes; ++lane) {
      bool same = true;
      for (uint32_t k = 0; k < n; ++k) {
        const uint32_t si = vertical ? k : lane, sj = vertical ? lane : k;
        under[k].clear();
        for (size_t i = 0; i < clip.rules.size(); ++i) {
          const std::vector<Rect>& held = clip.rules[i].rule.ranges;
          if (std::any_of(held.begin(), held.end(), [&](const Rect& x) { return x.Contains(si, sj); })) under[k].push_back(i);
        }
        same = same && under[k] == under[0];
      }
      if (same) {
        const Rect run = vertical ? Rect{under_fill.r0, src.c0 + lane, under_fill.r1, src.c0 + lane} : Rect{src.r0 + lane, under_fill.c0, src.r0 + lane, under_fill.c1};
        for (const size_t i : under[0]) {
          Rect* last = add[i].empty() ? nullptr : &add[i].back();
          if (last && vertical && last->r0 == run.r0 && last->r1 == run.r1 && uint64_t{last->c1} + 1 == run.c0) last->c1 = run.c1;
          else if (last && !vertical && last->c0 == run.c0 && last->c1 == run.c1 && uint64_t{last->r1} + 1 == run.r0) last->r1 = run.r1;
          else add[i].push_back(run);
        }
        continue;
      }
      for (uint32_t t = n; t < total; ++t) {
        const uint32_t k = (dir == 0 || dir == 1) ? t % n : (n - 1) - (t % n);
        const uint32_t dr = dir == 0 ? src.r0 + t : dir == 2 ? src.r1 - t : src.r0 + lane;
        const uint32_t dc = dir == 1 ? src.c0 + t : dir == 3 ? src.c1 - t : src.c0 + lane;
        for (const size_t i : under[k]) add[i].push_back(Rect::Cell(dr, dc));
      }
    }
    for (size_t i = 0; i < add.size(); ++i) {
      Sheet* ws = M(sheet);
      if (add[i].empty() || !ws) continue;
      NoteTouched();
      const ClipData::Rule& cr = clip.rules[i];
      bool grown = false;
      for (model::CfRule& y : ws->cond_formats.mut()) {
        if (y.id != cr.rule.id) continue;
        y.ranges.insert(y.ranges.end(), add[i].begin(), add[i].end());
        TidyRuleAreas(y);
        grown = true;
      }
      if (grown) continue;
      model::CfRule nr = cr.rule;  // (the rule is gone: its filled cells are a rule of their own)
      nr.id = 0;
      nr.ranges = std::move(add[i]);
      const core::CellPos nb{nr.ranges.front().r0, nr.ranges.front().c0};
      nr.formula1 = MovedRuleFormula(nr.formula1, cr.base, nb);
      nr.formula2 = MovedRuleFormula(nr.formula2, cr.base, nb);
      for (auto& th : nr.icon_thresholds) th.formula = MovedRuleFormula(th.formula, cr.base, nb);
      AddCondFormat(sheet, std::move(nr));
    }
  }
  // the parts of Ctrl+Shift+Enter arrays in the source repeat as arrays, as a paste makes them: each its formula moved
  // from the array's first cell to the part's (Excel 16, measured: cse_autofill_ cases; written above as values)
  for (const ClipData::ArrayPart& part : clip.arrays) {
    const auto* f = static_cast<const formula::CompiledFormula*>(part.formula.get());
    if (!f) continue;
    const int64_t len = static_cast<int64_t>(n);
    for (int64_t k = 1; k * len < static_cast<int64_t>(total) + len; ++k) {
      const int64_t off = (dir == 0 || dir == 1) ? k * len : -k * len;
      int64_t r0 = int64_t{lanes_src.r0} + part.rect.r0, r1 = int64_t{lanes_src.r0} + part.rect.r1;
      int64_t c0 = int64_t{lanes_src.c0} + part.rect.c0, c1 = int64_t{lanes_src.c0} + part.rect.c1;
      if (vertical) r0 += off, r1 += off;
      else c0 += off, c1 += off;
      r0 = std::max<int64_t>(r0, dest.r0), c0 = std::max<int64_t>(c0, dest.c0);
      r1 = std::min<int64_t>(r1, dest.r1), c1 = std::min<int64_t>(c1, dest.c1);
      if (r0 > r1 || c0 > c1) continue;
      const Rect x{static_cast<uint32_t>(r0), static_cast<uint32_t>(c0), static_cast<uint32_t>(r1), static_cast<uint32_t>(c1)};
      if (src.Intersects(x)) continue;
      formula::Node copy = f->root;
      FixOutOfBounds(copy, core::CellPos{x.r0, x.c0}, M(sheet)->row_limit);
      SetArrayFormula(sheet, x, formula::ToA1(copy, core::CellPos{x.r0, x.c0}, this), nullptr, kSrcUser);
    }
  }
  // the source's data validation repeats with it (FillValidations), Fill Without Formatting's too; Fill Formatting Only
  // leaves it (Excel 16, measured 2026-12-10: AutoFill Type:=xlFillValues takes B2:B4's list to B6, xlFillFormats
  // doesn't; feature walk f2-27)
  if (type != 3) {
    Rect target = dest;
    if (dir == 0) target.r0 = src.r1 + 1;
    else if (dir == 1) target.c0 = src.c1 + 1;
    else if (dir == 2) target.r1 = src.r0 - 1;
    else target.c1 = src.c0 - 1;
    FillValidations(sheet, src, target, vertical, dir == 2 || dir == 3);
  }
  // the source's merged cells repeat with it, as Excel 16's fill handle does (measured: B2:C3 merged and filled down
  // to C7 merges B4:C5 and B6:C7); Fill Without Formatting leaves them
  if (type == 4) return;
  const Sheet* s1 = S(sheet);
  if (!s1) return;
  {
    const bool whole = vertical ? src.c0 == 0 && src.c1 >= s1->col_limit - 1 : src.r0 == 0 && src.r1 >= s1->row_limit - 1;
    if (whole && vertical) FillLineSizes(sheet, true, src.r0, src.r1, dir == 0 ? src.r1 + 1 : dest.r0, dir == 0 ? dest.r1 : src.r0 - 1);
    if (whole && !vertical) FillLineSizes(sheet, false, src.c0, src.c1, dir == 1 ? src.c1 + 1 : dest.c0, dir == 1 ? dest.c1 : src.c0 - 1);
    s1 = S(sheet);
  }
  if (s1->merges->empty()) return;
  std::vector<Rect> from;
  for (const Rect& m : *s1->merges) {
    // (a merged cell the source cuts on the side away from the fill: its part in the source, two cells or more, when its
    // first cell is in the source: one that starts before a fill down or right isn't repeated, Excel 16 measured
    // 2026-12-06, data_diff seed 913: C3:D4 merged, C4:D4 filled down to C8:D8 merges nothing; up or left Excel makes
    // merged cells that overlap, which YCGrid doesn't, see docs/excel-parity-backlog.md)
    if (!m.Intersects(src) || !src.Contains(m.r0, m.c0)) continue;
    const Rect part{std::max(m.r0, src.r0), std::max(m.c0, src.c0), std::min(m.r1, src.r1), std::min(m.c1, src.c1)};
    if (part.Count() > 1) from.push_back(part);
  }
  if (from.empty()) return;
  const int64_t len = static_cast<int64_t>(n);
  std::vector<Rect> made;
  // none over a table's cells, as a paste's (the table holds no merged cells; doc_fuzz seed 32027683)
  const auto& tabs = *s1->tables;
  auto on_table = [&](const Rect& x) { return std::any_of(tabs.begin(), tabs.end(), [&](const model::Table& t) { return t.range.Intersects(x); }); };
  for (int64_t k = 1; k * len < static_cast<int64_t>(total) + len; ++k) {
    const int64_t off = (dir == 0 || dir == 1) ? k * len : -k * len;
    for (const Rect& m : from) {
      const int64_t r0 = vertical ? int64_t{m.r0} + off : m.r0, r1 = vertical ? int64_t{m.r1} + off : m.r1;
      const int64_t c0 = vertical ? m.c0 : int64_t{m.c0} + off, c1 = vertical ? m.c1 : int64_t{m.c1} + off;
      if (r0 < 0 || c0 < 0) continue;
      const Rect x{static_cast<uint32_t>(r0), static_cast<uint32_t>(c0), static_cast<uint32_t>(r1), static_cast<uint32_t>(c1)};
      if (dest.Contains(x) && !src.Intersects(x) && !on_table(x)) made.push_back(x);
    }
  }
  if (made.empty()) return;
  // the merged areas are part of the step even when every value the fill wrote was already there: unnoted, the
  // merges changed without an Undo step (doc_fuzz seed 17480302)
  // the merged areas in the cells filled make way (the pastes there removed them too), compared with the filled cells
  // as one rectangle: each against every area made was a million squared steps down a whole column, as the fill's
  // paste a line was (doc_fuzz --wide seed 24120027)
  Rect target = dest;
  if (dir == 0) target.r0 = src.r1 + 1;
  else if (dir == 1) target.c0 = src.c1 + 1;
  else if (dir == 2) target.r1 = src.r0 - 1;
  else target.c1 = src.c0 - 1;
  NoteTouched();
  NoteFormat(sheet, target);
  auto& mg = M(sheet)->merges.mut();
  mg.erase(std::remove_if(mg.begin(), mg.end(), [&](const Rect& x) { return x.Intersects(target); }), mg.end());
  mg.insert(mg.end(), made.begin(), made.end());
}

// the fill handle dragged across moves a formula's table column names by the columns it moved, as Excel does:
// =SUM(Sales[Jan]) filled right is =SUM(Sales[Feb]), [@Qty] is [@Px]; past the table's last column it is #REF!.
// A copy, a paste and Ctrl+R keep the names.
void Document::ShiftTableColumns(uint32_t sheet, uint32_t r, uint32_t c, uint32_t src_r, uint32_t src_c, int64_t delta) {
  const Sheet* s = S(sheet);
  if (!s || delta == 0) return;
  const uint32_t fid = s->GetFormula(r, c);
  const formula::CompiledFormula* f = fid ? Formula(fid) : nullptr;
  if (!f || f->key.find("T'") == std::string::npos) return;  // no table reference
  formula::Node root = f->root;
  bool changed = false;
  std::function<void(formula::Node&)> walk = [&](formula::Node& n) {
    for (auto& k : n.kids) walk(k);
    if (n.kind != formula::NK::StructRef || n.kids.size() < 2 || n.kids[0].str.empty()) return;
    const model::Table* tb = n.str.empty() ? model::TableAt(wb_, sheet, src_r, src_c) : model::FindTable(wb_, n.str);
    if (!tb) return;
    std::string names[2] = {n.kids[0].str, n.kids[1].str};
    for (std::string& col : names) {
      if (col.empty()) continue;
      const int at = tb->ColumnIndex(col);
      if (at < 0) return;
      const int64_t to = at + delta;
      if (to < 0 || to >= static_cast<int64_t>(tb->columns.size())) {
        n = formula::Node{};
        n.kind = formula::NK::Err;
        n.err = core::Err::Ref;
        changed = true;
        return;
      }
      col = tb->columns[static_cast<size_t>(to)].name;
    }
    n.kids[0].str = names[0];
    n.kids[1].str = names[1];
    changed = true;
  };
  walk(root);
  if (!changed) return;
  const uint32_t nid = InternFormula(std::move(root));
  UnregisterFormulaCell(sheet, r, c);
  M(sheet)->SetFormula(r, c, nid);
  RegisterFormulaCell(sheet, r, c, nid);
}

bool Document::HasSubtotalRows(uint32_t sheet, const Rect& rect_in) const {
  const Sheet* s = S(sheet);
  if (!s) return false;
  const Rect rect = ClampToUsed(*s, rect_in);
  const auto& lv = s->rows->Levels();
  // a total sits where the level changes: only those rows are asked (an outline of a million rows has few of them)
  for (auto it = lv.lower_bound(rect.r0); it != lv.end() && it->first <= int64_t{rect.r1}; ++it) {
    const int64_t r = it->first;
    if (s->rows->Level(r + 1) == it->second) continue;
    for (const int64_t q : {r, r + 1}) {  // the last grouped row of a run, and the row after it
      if (q >= int64_t{rect.r0} && q <= int64_t{rect.r1} && IsSubtotalRow(sheet, static_cast<uint32_t>(q), rect.c0, rect.c1)) return true;
    }
  }
  return false;
}

void Document::DropFillRecord(uint32_t sheet) {
  const Sheet* s = S(sheet);
  if (!s || !s->has_fill_record) return;
  Sheet* ms = M(sheet);
  ms->has_fill_record = false;
  ms->fill_record = Rect{};
  ms->ComputeUsedRange();  // (the estimate had grown to the record)
}

namespace {

// the rows of r that hold what a sort moves with its line: a value, a formula, a format of the cell's or of the row's
// own, fonts inside a text, a hyperlink. The other rows are all alike: what they show is their columns'
std::vector<char> RowsHolding(const model::Sheet& s, const Rect& r) {
  std::vector<char> holds(r.Rows(), 0);
  ForEachCellInTiles(s.values, r, [](const model::ValueTile& t) { return t.count > 0; },
                     [&](uint32_t row, uint32_t, const model::ValueTile& t, uint32_t i) { holds[row - r.r0] |= t.Occupied(i) ? 1 : 0; });
  ForEachCellInTiles(s.meta, r, [](const model::MetaTile& t) { return t.formula_count > 0 || t.style_count > 0; },
                     [&](uint32_t row, uint32_t, const model::MetaTile& t, uint32_t i) { holds[row - r.r0] |= t.formula[i] || t.style[i] ? 1 : 0; });
  for (auto it = s.row_styles->lower_bound(r.r0); it != s.row_styles->end() && it->first <= r.r1; ++it) holds[it->first - r.r0] = 1;
  for (const auto& kv : *s.rich) {
    const uint32_t row = static_cast<uint32_t>(kv.first >> 16), col = static_cast<uint32_t>(kv.first & 0xFFFF);
    if (r.Contains(row, col)) holds[row - r.r0] = 1;
  }
  for (auto it = s.links->lower_bound(uint64_t{r.r0} << 16); it != s.links->end() && (it->first >> 16) <= r.r1; ++it) {
    const uint32_t row = static_cast<uint32_t>(it->first >> 16), col = static_cast<uint32_t>(it->first & 0xFFFF);
    if (r.Contains(row, col)) holds[row - r.r0] = 1;
  }
  return holds;
}

}  // namespace

ClipData CopyRowRuns(const Document& d, uint32_t sheet, const Rect& at, const std::vector<std::pair<uint32_t, uint32_t>>& runs) {
  ClipData out;
  out.cols = static_cast<uint32_t>(at.Cols());
  out.src_sheet = sheet;
  out.src = at;
  for (const auto& [a, b] : runs) {
    ClipData part = d.Copy(sheet, Rect{at.r0 + a, at.c0, at.r0 + b, at.c1});
    const size_t base = out.cells.size();
    const uint32_t rows = b - a + 1, row0 = out.rows;
    out.cells.resize(base + size_t{rows} * out.cols);  // (a copy cut down to the used range holds fewer: the rest is empty)
    auto index = [&](size_t idx) -> int64_t {
      const size_t i = part.cols ? idx / part.cols : 0, j = part.cols ? idx % part.cols : 0;
      return i < rows && j < out.cols ? static_cast<int64_t>(base + i * out.cols + j) : -1;
    };
    for (size_t idx = 0; idx < part.cells.size(); ++idx) {
      if (const int64_t x = index(idx); x >= 0) out.cells[static_cast<size_t>(x)] = std::move(part.cells[idx]);
    }
    for (auto& [idx, rt] : part.rich) {
      if (const int64_t x = index(idx); x >= 0) out.rich.emplace_back(static_cast<size_t>(x), std::move(rt));
    }
    for (auto& [idx, l] : part.links) {
      if (const int64_t x = index(idx); x >= 0) out.links.emplace_back(static_cast<size_t>(x), std::move(l));
    }
    for (ClipData::ArrayPart& p : part.arrays) {
      p.rect.r0 += row0;
      p.rect.r1 += row0;
      out.arrays.push_back(std::move(p));
    }
    out.rows += rows;
  }
  return out;
}

bool Document::SortRemovesSubtotals(uint32_t sheet, const Rect& rect_in) const {
  const Sheet* s = S(sheet);
  if (!s) return false;
  const Rect rect = ClampToUsed(*s, rect_in);
  const auto& lv = s->rows->Levels();
  for (auto it = lv.lower_bound(rect.r0); it != lv.end() && it->first < int64_t{rect.r1}; ++it) {
    const uint32_t r = static_cast<uint32_t>(it->first) + 1;
    if (s->rows->Level(r) != 0) continue;
    const Rect reg = CurrentRegion(*s, rect.r0, rect.c0);
    if (!IsSubtotalRow(sheet, r, std::min(reg.c0, rect.c0), std::max(reg.c1, rect.c1))) continue;
    // groups closed: they are sorted, not taken apart. A row hidden by hand outside the outline (the list's header,
    // level 0) closes no group: the totals still go and the shown rows are sorted (Excel 16, measured 2026-12-15,
    // macro_diff seed 606: Header=xlNo over a list whose row 1 was hidden sorted nothing)
    for (uint32_t k = rect.r0; k <= rect.r1; ++k) {
      if (s->rows->IsHidden(k) && s->rows->Level(k) != 0) return false;
    }
    return true;
  }
  return false;
}

void Document::Sort(uint32_t sheet, const Rect& rect_in, const std::vector<SortKey>& keys, bool has_header, bool visible_only, bool match_case,
                    bool left_to_right, bool as_given) {
  if (Refuse(sheet, &rect_in, Allow::Sort)) return;
  const Sheet* s = S(sheet);
  if (!s || keys.empty()) return;
  Rect rect = ClampToUsed(*s, rect_in);
  // the range as given, empty cells past the table included: A1:D4 over a table on A1:C4 is refused though D is empty
  // (Excel 16, measured 2026-12-10; feature walk f8-22 sorted it); whole lines keep the used part
  const bool whole_lines = rect_in.r1 >= s->row_limit - 1 || rect_in.c1 >= s->col_limit - 1;
  if (RefuseTableOutsideList(sheet, whole_lines ? rect : Rect{rect_in.r0, rect_in.c0, std::min(rect_in.r1, s->row_limit - 1), std::min(rect_in.c1, s->col_limit - 1)})) return;
  // cells inside a table sort the table: its whole data body, whatever part of it was given and whether a header was
  // named (Excel 16's Range.Sort with a header, measured: A2:G4 of a table over A1:G6 sorts A2:G6; without one Excel
  // sorts the header row in as a record, which YCGrid leaves out on purpose: docs/excel-parity-backlog.md, Kept on
  // purpose, macro_diff seed 726)
  // Worksheet.Sort's SetRange is the range as given inside a table: B2:C4 of a table on A1:E6 sorts B2:C4 alone, and a
  // range that meets the totals row changes nothing (Excel 16, measured 2026-12-10; feature walk f2-13 sorted the table)
  if (as_given && !left_to_right) {
    for (const model::Table& t : *s->tables) {
      if (t.totals && t.range.Contains(rect) && rect.r1 == t.range.r1) return;
    }
  }
  if (!left_to_right && !as_given) {
    for (const model::Table& t : *s->tables) {
      if (!t.range.Contains(rect) || !t.HasData()) continue;
      // down to the used range, as the list given: a table as large as the sheet has a million blank rows under its data,
      // and the key's column, copied to the used range, held fewer lines than the table (doc_fuzz --wide seed 992000070)
      rect = ClampToUsed(*s, t.Data());
      has_header = false;
      break;
    }
  }
  // merged cells taller than a row over the list (all of one size: refused below otherwise) make records of their
  // height, sorted by their first row and moved whole while the merged cells stay; the header is then ignored (Excel
  // 16, measured 2026-12-07, macro_diff seed 503: 2x2 blocks over A1:B6 holding c, a, b sort to a, b, c with xlNo and
  // xlYes alike). Sorted row by row, the values of the blocks' first rows went up together and every merge came apart
  uint32_t rec = 1;
  if (!left_to_right) {
    for (const Rect& m : *s->merges) {
      if (m.Intersects(rect) && m.Rows() > 1) {
        rec = static_cast<uint32_t>(m.Rows());
        break;
      }
    }
  }
  if (rec > 1) has_header = false;
  if (has_header) {
    if (left_to_right) ++rect.c0;  // a left-to-right list's first column holds its labels
    else ++rect.r0;
  }
  // merged cells it would split are refused before a list of one line sorts nothing (Excel 16, measured 2026-12-04,
  // macro_diff seed 433: B6:E8 with a header over A7:D7 merged raises, so does B6:E6 over A6:B6). Whole rows are
  // asked over every column, not only the used ones (measured 2026-12-07: A1:Z2, A3:Z4, A5:Z6 merged, 1:6 raises,
  // while 1:2, 3:4, 5:6 merged sort)
  Rect asked = rect;
  if (!left_to_right && rect_in.c1 >= core::kMaxCols - 1 && rect_in.c0 == 0) asked.c0 = 0, asked.c1 = core::kMaxCols - 1;
  // whole columns are asked down to the last row holding a value or a formula, whatever the merged cells reach
  // (measured 2026-12-07: E:E merged whole over values in E1:E6 raises, so do E1:E10 and E11:E20 merged with values in
  // E1 and E11, while E1:E1048576 named sorts)
  if (!left_to_right && rect_in.r0 == 0 && rect_in.r1 >= s->row_limit - 1 && s->has_used) {
    bool meets = false;
    for (const Rect& m : *s->merges) meets = meets || m.Intersects(asked);
    if (meets) {
      uint32_t last = 0;
      const Rect all{0, 0, s->used.r1, core::kMaxCols - 1};
      ForEachCellInTiles(s->values, all, [&](uint32_t r, uint32_t, const model::ValueTile& t, uint32_t idx) {
        if (r > last && t.Occupied(idx)) last = r;
      });
      ForEachCellInTiles(s->meta, all, [&](uint32_t r, uint32_t, const model::MetaTile& t, uint32_t idx) {
        if (r > last && t.formula[idx]) last = r;
      });
      // one line holding something sorts nothing, whatever merged cells reach past it (E:E merged whole with a value
      // in E1 sorts; Excel refuses it when E2:E6 held values before the merge, records of cleared cells YCGrid keeps none of)
      if (last <= asked.r0) return;
      asked.r1 = std::min(asked.r1, last);
    }
  }
  if (rect.r0 <= rect.r1 && rect.c0 <= rect.c1 && RefuseMergedSort(sheet, asked)) return;
  if (left_to_right ? rect.c0 >= rect.c1 : rect.r0 >= rect.r1) return;
  // a list with Subtotal's totals, all of its rows shown: the totals go and its rows are sorted (Excel 16, measured
  // 2026-12-02; the UI asks first); sorted as rows, the totals were mixed in with their own data
  if (!left_to_right && SortRemovesSubtotals(sheet, rect)) {
    const Rect reg = CurrentRegion(*s, rect.r0, rect.c0);
    const uint32_t gone = RemoveSubtotal(sheet, Rect{rect.r0 ? rect.r0 - 1 : 0, std::min(reg.c0, rect.c0), rect.r1, std::max(reg.c1, rect.c1)});
    s = S(sheet);
    rect.r1 -= std::min(gone, rect.r1 - rect.r0);
    if (rect.r0 >= rect.r1) return;
  }
  if (RefuseMergedSort(sheet, asked.c0 == 0 && asked.c1 == core::kMaxCols - 1 ? Rect{rect.r0, 0, rect.r1, core::kMaxCols - 1} : rect)) return;  // the merges would be split up (Excel refuses too)
  // an array formula entered with Ctrl+Shift+Enter in the list, whole or in part: Excel 16 sorts nothing (measured
  // 2026-11-20: G:G, G2:G4 or A1:G4 over G2:G4's array raise). Whole, its cells were sorted as values and the array
  // moved with its references shifted (=B1:B3*2 in G1). An array of one cell is sorted as a cell (measured)
  if (RefuseArrayOperation(sheet, rect, /*multi_cell_only=*/true) || RefuseSpillRearrange(sheet, rect)) return;
  // a list past the 20,000,000 cells a copy holds (a million rows of 25 columns, or the whole sheet selected with a value in
  // its last cell) is copied by its key columns, then moved a few columns at a time, the ones that hold nothing left
  // out: the copy came back empty and the sort did nothing, without a word (feature walk f37-17)
  // a list with rows that hold nothing (the whole sheet or whole columns selected, a thousand rows of a list and one
  // cell left in the sheet's last row): only the rows that hold something are copied and written, by their key columns
  // first as a list past a copy. Copied whole and every row written, a million rows of 30 columns took 6 s to sort, of
  // 300 a minute, and of every column the program didn't come back
  std::vector<uint32_t> row_in;                      // a row of the list -> its row in a block's copy (CopyRowRuns)
  std::vector<std::pair<uint32_t, uint32_t>> held;   // the rows that hold something, as runs, then an empty one
  uint32_t held_rows = 0, empty_row = 0;
  if (!left_to_right && rec == 1 && rect.Count() >= 1'000'000) {
    const std::vector<char> holds = RowsHolding(*s, rect);
    const uint32_t n = static_cast<uint32_t>(holds.size());
    bool any_empty = false;
    for (uint32_t i = 0; i < n; ++i) {
      if (!holds[i]) {
        if (!any_empty) empty_row = i;
        any_empty = true;
        continue;
      }
      ++held_rows;
      if (!held.empty() && held.back().second + 1 == i) held.back().second = i;
      else held.emplace_back(i, i);
    }
    if (any_empty && held.size() <= 4096) {  // (rows scattered in more runs than that are copied whole)
      row_in.assign(n, held_rows);  // (the empty row is the copy's last)
      uint32_t at = 0;
      for (const auto& [a, b] : held) {
        for (uint32_t i = a; i <= b; ++i) row_in[i] = at++;
      }
      held.emplace_back(empty_row, empty_row);
    }
  }
  const bool sparse = !row_in.empty();
  const bool wide = sparse || rect.Count() > kMaxCopyCells;
  if (wide && (left_to_right || rect.Rows() > 4'000'000)) {
    NoteTooLarge(sheet, rect);
    return;
  }
  const ClipData whole = wide ? ClipData{} : Copy(sheet, rect);
  std::map<uint32_t, ClipData> key_cols;  // wide: a key's column (from the list's first) -> its cells
  if (wide) {
    for (const SortKey& k : keys) {
      if (k.col >= rect.c0 && k.col <= rect.c1 && !key_cols.count(k.col - rect.c0)) key_cols[k.col - rect.c0] = Copy(sheet, Rect{rect.r0, k.col, rect.r1, k.col});
    }
  }
  if (!wide && whole.rows == 0) return;
  const auto cf_before = s->cond_formats;  // copy on write: cheap
  std::vector<std::pair<uint64_t, model::CellNote>> notes_before;
  for (const auto& [key, n] : *s->notes) {
    if (rect.Contains(static_cast<uint32_t>(key >> 16), static_cast<uint32_t>(key & 0xFFFF))) notes_before.emplace_back(key, n);
  }
  std::vector<std::pair<uint64_t, std::string>> live_before;  // live bindings go with their lines too (finder f19-6)
  for (const auto& [key, n] : *s->live) {
    if (rect.Contains(static_cast<uint32_t>(key >> 16), static_cast<uint32_t>(key & 0xFFFF))) live_before.emplace_back(key, n);
  }
  // the lines moved: rows, or columns when sorting left to right; the keys name a column (a row) of the list
  const uint32_t lines = wide ? static_cast<uint32_t>(rect.Rows()) : left_to_right ? whole.cols : whole.rows;
  auto cell = [&](uint32_t line, uint32_t key) -> const ClipCell& {
    if (wide) return key_cols.find(key)->second.cells[line];
    return left_to_right ? whole.cells[static_cast<size_t>(key) * whole.cols + line] : whole.cells[static_cast<size_t>(line) * whole.cols + key];
  };
  const uint32_t k0 = left_to_right ? rect.r0 : rect.c0, k1 = left_to_right ? rect.r1 : rect.c1;
  // hidden rows (a filtered list) don't move, as in Excel: the visible rows are sorted among themselves
  // rows in an outline move as their groups, each with its summary row's keys (below)
  std::vector<int> level(left_to_right || lines > 1'000'000 || rec > 1 ? 0 : lines, 0);
  bool outline = false, outline_moves = false;
  if (!level.empty() && !TableAt(sheet, rect.r0, rect.c0)) {
    const auto& lv = s->rows->Levels();
    for (auto it = lv.lower_bound(rect.r0); it != lv.end() && it->first <= int64_t{rect.r0} + lines - 1; ++it) level[static_cast<size_t>(it->first - rect.r0)] = it->second;
    outline = std::any_of(level.begin(), level.end(), [&](int x) { return x != level[0]; });
    for (uint32_t i = 0; i < lines && outline; ++i) {
      if (s->rows->IsHidden(rect.r0 + i) && FilterHidRow(*s, rect.r0 + i)) outline = false;
    }
  }
  std::vector<uint32_t> slots;
  slots.reserve(lines);
  for (uint32_t i = 0; i < lines; ++i) {
    const bool hidden = outline ? false : left_to_right ? s->cols->IsHidden(rect.c0 + i) : s->rows->IsHidden(rect.r0 + i);
    if ((!visible_only || !hidden) && i % rec == 0) slots.push_back(i);
  }
  if (slots.size() < 2) return;
  UndoSelects(rect);  // the cells it sorts (Excel 16, measured: A2:D6, the active cell staying)
  std::vector<uint32_t> order = slots;
  auto rank = [](const Value& v) {
    if (v.IsNumeric()) return 0;
    if (v.IsString()) return 1;
    if (v.IsBool()) return 2;
    if (v.IsError()) return 3;
    return 4;  // blanks always last
  };
  // custom list orders: position of each text in its list
  const auto lists = AllFillLists();
  auto list_pos = [&](const SortKey& k, const Value& v) -> int {
    const bool own = !k.custom_items.empty();
    if ((!own && (k.custom_list < 0 || k.custom_list >= static_cast<int>(lists.size()))) || !v.IsString()) return -1;
    // Case sensitive takes the list's items as they are written: high isn't High (Excel 16, measured 2026-11-28)
    const std::string low = match_case ? std::string(v.str()) : Lower(v.str());
    const auto& L = own ? k.custom_items : lists[static_cast<size_t>(k.custom_list)];
    for (size_t i = 0; i < L.size(); ++i) {
      if ((match_case ? L[i] : Lower(L[i])) == low) return static_cast<int>(i);
    }
    return -1;
  };
  // Sort On Conditional Formatting Icon: the icon each line shows in the key's cell
  std::map<std::pair<size_t, uint32_t>, int> icons;  // (key index, line) -> icon_set * 100 + icon, -1 none
  for (size_t ki = 0; ki < keys.size(); ++ki) {
    const SortKey& k = keys[ki];
    if (k.sort_on != 3 || k.col < k0 || k.col > k1) continue;
    CondFormatEval cf(wb_, sheet);
    for (uint32_t line : slots) {
      const uint32_t r = left_to_right ? k.col : rect.r0 + line, c = left_to_right ? rect.c0 + line : k.col;
      CfVisual vis;
      int got = -1;
      if (!cf.Empty() && cf.Eval(r, c, &vis) && vis.icon >= 0) got = vis.icon_style * 100 + vis.icon;
      icons[{ki, line}] = got;
    }
  }
  // Sort by Color: the color each line shows in the key's cell, a conditional format's over the cell's own (Excel 16,
  // measured 2026-12-10, feature walk f3-21: a rule's red over 8 and 9 sorted by red put them on top)
  std::map<std::pair<size_t, uint32_t>, uint32_t> shown_color;  // (key index, line) -> ARGB
  for (size_t ki = 0; ki < keys.size(); ++ki) {
    const SortKey& k = keys[ki];
    if ((k.sort_on != 1 && k.sort_on != 2) || k.col < k0 || k.col > k1) continue;
    CondFormatEval cf(wb_, sheet);
    if (cf.Empty()) continue;
    for (uint32_t line : slots) {
      const uint32_t r = left_to_right ? k.col : rect.r0 + line, c = left_to_right ? rect.c0 + line : k.col;
      CfVisual vis;
      if (!cf.Eval(r, c, &vis)) continue;
      if (k.sort_on == 1 && vis.has_fill) shown_color[{ki, line}] = vis.fill;
      if (k.sort_on == 2 && vis.has_font) shown_color[{ki, line}] = vis.font;
    }
  }
  // each value key's texts lowered once: the comparison lowered (and copied) both sides every time, and a million
  // rows took four seconds to sort
  std::vector<std::vector<std::string>> lowered(keys.size());
  for (size_t ki = 0; ki < keys.size() && !match_case; ++ki) {
    const SortKey& k = keys[ki];
    if (k.col < k0 || k.col > k1 || k.sort_on != 0) continue;
    std::vector<std::string>& low = lowered[ki];
    low.resize(lines);
    for (uint32_t line : slots) {
      const Value& v = cell(line, k.col - k0).value;
      if (v.IsString()) low[line] = formula::fn::Lower(v.str());
    }
  }
  auto before = [&](uint32_t a, uint32_t b) {
    for (size_t ki = 0; ki < keys.size(); ++ki) {
      const SortKey& k = keys[ki];
      if (k.col < k0 || k.col > k1) continue;
      const uint32_t j = k.col - k0;
      if (k.sort_on == 3) {
        const int want = k.icon_set * 100 + k.icon;
        const bool ha = icons[{ki, a}] == want, hb = icons[{ki, b}] == want;
        if (ha != hb) return k.descending ? hb : ha;
        continue;
      }
      if (k.sort_on == 1 || k.sort_on == 2) {
        // Sort by Color: the rows with the color on top (on bottom when descending)
        auto has = [&](uint32_t line) {
          const ClipCell& cc = cell(line, j);
          const auto sc = shown_color.find({ki, line});
          const uint32_t have = sc != shown_color.end() ? sc->second : k.sort_on == 1 ? cc.style.fill_color : cc.style.font_color;
          const bool none = (have >> 24) == 0, want_none = (k.color >> 24) == 0;
          return none ? want_none : (!want_none && (have & 0xFFFFFF) == (k.color & 0xFFFFFF));
        };
        const bool ha = has(a), hb = has(b);
        if (ha != hb) return k.descending ? hb : ha;
        continue;
      }
      const Value& va = cell(a, j).value;
      const Value& vb = cell(b, j).value;
      if (k.custom_list >= 0 || !k.custom_items.empty()) {
        // the list's order; values not in the list come after it, and before it when descending (the whole order
        // reversed); blanks stay last (Excel 16, measured 2026-11-28)
        const int pa = list_pos(k, va), pb = list_pos(k, vb);
        if (pa >= 0 || pb >= 0) {
          if (pa < 0) return k.descending && rank(va) != 4;
          if (pb < 0) return !(k.descending && rank(vb) != 4);
          if (pa != pb) return k.descending ? pa > pb : pa < pb;
          continue;
        }
      }
      const int ra = rank(va), rb = rank(vb);
      if (ra == 4 || rb == 4) {
        if (ra != rb) return rb == 4;
        continue;
      }
      int cmp;
      if (ra != rb) {
        cmp = ra < rb ? -1 : 1;
      } else if (match_case && ra == 1) {
        // Case sensitive (Sort Options): Windows' order with case, which weighs case before hyphens and apostrophes
        // (a'b before AB, ab- before Ab), as Excel does
        cmp = formula::CollateCased(va.str(), vb.str());
      } else if (ra == 1 && !lowered[ki].empty()) {
        cmp = formula::CollateLowered(lowered[ki][a], lowered[ki][b]);  // Evaluator::Compare's order for texts
      } else if (ra == 0) {  // Evaluator::Compare's order for numbers (15 significant digits)
        cmp = va.IsDecimal() && vb.IsDecimal() ? core::DecCompare(core::DecFromValue(va), core::DecFromValue(vb))
                                               : formula::Compare15(va.AsDouble(), vb.AsDouble());
      } else {
        bool ok;
        cmp = formula::Evaluator::Compare(va, vb, &ok);
      }
      if (cmp != 0) return k.descending ? cmp > 0 : cmp < 0;
    }
    return false;
  };
  if (!outline) {
    std::stable_sort(order.begin(), order.end(), before);
  } else {
    // an outlined list: a group's rows stay together with their summary row, the groups are sorted by the summary rows'
    // keys; what is in a group keeps its order, except in the only group there is, and rows whose summary row isn't in the
    // range stay at its end (Excel 16, measured 2026-12-02: rows grouped by hand, and a Subtotal list whose details are
    // closed, its groups inside the grand total's)
    const bool below = s->outline_below;
    outline_moves = true;
    // lines [lo, hi); only: all of them are one group's
    std::function<std::vector<uint32_t>(uint32_t, uint32_t, bool)> sorted = [&](uint32_t lo, uint32_t hi, bool only) {
      std::vector<uint32_t> out;
      const int base = *std::min_element(level.begin() + lo, level.begin() + hi);
      struct Unit {
        uint32_t key, lo, hi;
      };
      std::vector<Unit> units;
      bool groups = false;
      for (uint32_t i = lo; i < hi;) {
        uint32_t e = i;
        if (below) {
          while (e < hi && level[e] > base) ++e;
          if (e > i && e < hi) groups = true;
          if (e < hi) ++e;  // its summary row
          else if (e > i) break;  // (without one)
          units.push_back(Unit{e - 1, i, e});
        } else {
          ++e;
          while (e < hi && level[e] > base) ++e;
          if (e > i + 1) groups = true;
          units.push_back(Unit{i, i, e});
        }
        i = e;
      }
      if (!groups) {
        if (lo == 0 && hi == lines) outline_moves = false;  // no group in the range: a plain sort, the outline stays
        for (uint32_t i = lo; i < hi; ++i) out.push_back(i);
        if (only) {  // the rows shown among themselves
          std::vector<uint32_t> at, shown;
          for (uint32_t i = lo; i < hi; ++i) {
            if (!s->rows->IsHidden(rect.r0 + i)) at.push_back(i - lo), shown.push_back(i);
          }
          std::stable_sort(shown.begin(), shown.end(), before);
          for (size_t k = 0; k < at.size(); ++k) out[at[k]] = shown[k];
        }
        return out;
      }
      const bool one = only && units.size() == 1;
      std::stable_sort(units.begin(), units.end(), [&](const Unit& a, const Unit& b) { return before(a.key, b.key); });
      for (const Unit& u : units) {
        const uint32_t d0 = below ? u.lo : u.lo + 1, d1 = below ? (level[u.hi - 1] == base ? u.hi - 1 : u.hi) : u.hi;
        if (!below) out.push_back(u.key);
        if (one && d0 < d1) {
          const std::vector<uint32_t> in = sorted(d0, d1, true);
          out.insert(out.end(), in.begin(), in.end());
        } else {
          for (uint32_t i = d0; i < d1; ++i) out.push_back(i);
        }
        if (below && d1 < u.hi) out.push_back(u.key);
      }
      for (uint32_t i = units.empty() ? lo : std::max_element(units.begin(), units.end(), [](const Unit& a, const Unit& b) { return a.hi < b.hi; })->hi; i < hi; ++i) out.push_back(i);
      return out;
    };
    order = sorted(0, lines, true);
  }
  // a merged cell of one row goes with its row (Excel 16, measured 2026-12-10, feature walk f4-23: rows each merged
  // across, sorted, are all still merged; the rows that moved came apart)
  std::vector<Rect> row_merges;
  if (!left_to_right && rec == 1) {
    for (const Rect& m : *s->merges) {
      if (m.r0 == m.r1 && rect.Contains(m)) row_merges.push_back(m);
    }
  }
  // a record's lines follow its first one, and the merged cells stay where they are (put back after the lines' pastes)
  std::vector<Rect> merges_kept;
  if (rec > 1) {
    std::vector<uint32_t> o, sl;
    for (size_t k = 0; k < slots.size(); ++k) {
      for (uint32_t d = 0; d < rec && order[k] + d < lines && slots[k] + d < lines; ++d) o.push_back(order[k] + d), sl.push_back(slots[k] + d);
    }
    order = std::move(o);
    slots = std::move(sl);
    for (const Rect& m : *s->merges) {
      if (m.Intersects(rect)) merges_kept.push_back(m);
    }
  }
  // a formula moves with its line as a copy does, except that its references to other sheets keep naming the same
  // cells, and a range moved partly past the sheet's edge is cut to it (Excel 16, measured: =A3 two rows down is =A5,
  // =Other!A2 stays =Other!A2, absolute parts stay; =SUM(B2:B4) two rows up is =SUM(B1:B2), =A2 there is #REF!)
  const int64_t limit = left_to_right ? int64_t{core::kMaxCols} : int64_t{S(sheet)->row_limit};
  auto fit_line = [&](ClipCell& cc, int64_t delta, int64_t at) {  // at: the line's row (column) where it goes
    if (!cc.formula || delta == 0) return;
    formula::Node root = static_cast<const formula::CompiledFormula*>(cc.formula.get())->root;
    bool changed = false;
    formula::ForEachRef(root, [&](formula::RefSpec& ref) {
      if (!ref.HasCells() || (left_to_right ? ref.whole_rows : ref.whole_cols)) return;
      formula::RefCoord& lo = left_to_right ? ref.c0 : ref.r0;
      formula::RefCoord& hi = left_to_right ? ref.c1 : ref.r1;
      if (ref.TargetSheet(static_cast<int32_t>(sheet)) != static_cast<int32_t>(sheet)) {
        for (formula::RefCoord* x : {&lo, &hi}) {
          if (x == &hi && !ref.is_range) break;
          if (!x->abs) x->v -= delta, changed = true;
        }
        return;
      }
      if (!ref.is_range) return;  // one cell past the edge: #REF! (the paste's FixOutOfBounds)
      // the range's ends by their places, not by the order they are written in: `$A$1:A1` moved a row up is A1:A0,
      // whose first end written is its bottom (Excel 16 cuts it to $A$1:A1, measured; feature walk f3-1)
      const bool in_order = lo.Resolve(at) <= hi.Resolve(at);
      formula::RefCoord& top = in_order ? lo : hi;
      formula::RefCoord& bottom = in_order ? hi : lo;
      const int64_t a = top.Resolve(at), z = bottom.Resolve(at);
      if (z < 0 || a >= limit) return;  // all of it past the edge: #REF! too
      if (a < 0) top.v = top.abs ? 0 : -at, changed = true;
      if (z >= limit) bottom.v = bottom.abs ? limit - 1 : limit - 1 - at, changed = true;
    });
    if (!changed) return;
    // two statements: in one, `wb_.formulas->` is read before InternFormula copies a table a snapshot shares, and
    // the new formula was looked up in the old table (nothing: the cell was pasted as its value)
    const uint32_t id = InternFormula(std::move(root));
    cc.formula = wb_.formulas->Share(id);
  };
  // a sort that leaves every line where it was is still a step, as Excel's (measured 2026-11-16: Undo is enabled after
  // sorting 1, 2, 3): a Ctrl+Z after it took back the edit before it
  if (std::equal(order.begin(), order.end(), slots.begin(), slots.end())) NoteRegion(sheet, rect);
  // the borders stay on their cells, every other format moves with its line (Excel 16, measured 2026-12-02)
  auto keep_borders = [&](ClipCell& cc, const ClipCell& there) {
    if (!cc.has_style && !there.has_style) return;
    const Style at = there.has_style ? there.style : Style{};
    if (!cc.has_style) cc.style = Style{};
    for (int e = 0; e < model::kEdgeCount; ++e) cc.style.border[e] = at.border[e];
    cc.has_style = true;
  };
  struct MarkOnce {  // (the readers of what the lines changed, marked once when the lines are written)
    Document& d;
    bool was;
    ~MarkOnce() {
      d.deferred_marks_.on = was;
      if (!was) {
        for (const auto& [ds, dr] : std::exchange(d.deferred_marks_.rects, {})) d.MarkDependentsOf(ds, dr);
      }
    }
  } mark_once{*this, deferred_marks_.on};
  deferred_marks_.on = true;
  // the lines of the cells at `at`, copied in `data`, moved to their places; rows: a line's row in data when it isn't
  // the line's own number (the rows that hold something, then an empty one: CopyRowRuns)
  auto move_lines = [&](const Rect& at, const ClipData& data, const std::vector<uint32_t>* rows) {
    // the fonts inside a line's texts and its hyperlinks move with it (Excel 16, measured 2026-11-28 for the links): the
    // paste of the line takes those of the cells under it away. place(i, j): the cell's index in the line, -1 off it
    auto carry = [&](ClipData& line, const auto& place) {
      for (const auto& [idx, rt] : data.rich) {
        const int64_t x = place(static_cast<uint32_t>(idx / data.cols), static_cast<uint32_t>(idx % data.cols));
        if (x >= 0) line.rich.emplace_back(static_cast<size_t>(x), rt);
      }
      for (const auto& [idx, l] : data.links) {
        const int64_t x = place(static_cast<uint32_t>(idx / data.cols), static_cast<uint32_t>(idx % data.cols));
        if (x >= 0) line.links.emplace_back(static_cast<size_t>(x), l);
      }
    };
    for (size_t k = 0; k < slots.size(); ++k) {
      if (order[k] == slots[k]) continue;
      const uint32_t from = rows ? (*rows)[order[k]] : order[k], to = rows ? (*rows)[slots[k]] : slots[k];
      if (from == to) continue;  // a row that holds nothing goes where another one was
      ClipData line;
      const int64_t delta = static_cast<int64_t>(slots[k]) - static_cast<int64_t>(order[k]);
      if (left_to_right) {
        line.rows = data.rows;
        line.cols = 1;
        for (uint32_t i = 0; i < data.rows; ++i) line.cells.push_back(data.cells[static_cast<size_t>(i) * data.cols + order[k]]);
        for (auto& cc : line.cells) fit_line(cc, delta, int64_t{at.c0} + static_cast<int64_t>(slots[k]));
        for (uint32_t i = 0; i < data.rows; ++i) keep_borders(line.cells[i], data.cells[static_cast<size_t>(i) * data.cols + slots[k]]);
        for (const ClipData::ArrayPart& part : data.arrays) {  // a one-cell array stays an array (as below)
          if (part.rect.c0 != order[k] || !part.rect.IsCell()) continue;
          ClipCell tmp;
          tmp.formula = part.formula;
          fit_line(tmp, delta, int64_t{at.c0} + static_cast<int64_t>(slots[k]));
          line.arrays.push_back(ClipData::ArrayPart{Rect{part.rect.r0, 0, part.rect.r0, 0}, tmp.formula});
        }
        carry(line, [&](uint32_t i, uint32_t j) { return j == order[k] ? static_cast<int64_t>(i) : -1; });
        sorting_lines_ = true;
        Paste(sheet, at.r0, at.c0 + slots[k], line);
        sorting_lines_ = false;
      } else {
        line.rows = 1;
        line.cols = data.cols;
        line.cells.assign(data.cells.begin() + static_cast<ptrdiff_t>(from) * data.cols, data.cells.begin() + static_cast<ptrdiff_t>(from + 1) * data.cols);
        for (auto& cc : line.cells) fit_line(cc, delta, int64_t{at.r0} + static_cast<int64_t>(slots[k]));
        for (uint32_t j = 0; j < data.cols; ++j) keep_borders(line.cells[j], data.cells[static_cast<size_t>(to) * data.cols + j]);
        // a one-cell array of the line stays an array (the copy writes its cell as a value): pasted alone, it came back
        // as a plain formula, which spilled (#SPILL!) where Excel 16 shows the array's first value (measured)
        for (const ClipData::ArrayPart& part : data.arrays) {
          if (part.rect.r0 != from || !part.rect.IsCell()) continue;
          ClipCell tmp;
          tmp.formula = part.formula;
          fit_line(tmp, delta, int64_t{at.r0} + static_cast<int64_t>(slots[k]));
          line.arrays.push_back(ClipData::ArrayPart{Rect{0, part.rect.c0, 0, part.rect.c0}, tmp.formula});
        }
        carry(line, [&](uint32_t i, uint32_t j) { return i == from ? static_cast<int64_t>(j) : -1; });
        sorting_lines_ = true;
        Paste(sheet, at.r0 + slots[k], at.c0, line);
        sorting_lines_ = false;
      }
    }
  };
  if (!wide) {
    move_lines(rect, whole, nullptr);
  } else if (!sparse) {
    for (const Rect& at : CopyParts(*s, rect)) move_lines(at, Copy(sheet, at), nullptr);
  } else {
    for (const Rect& at : CopyParts(*s, rect, uint64_t{held_rows} + 1)) move_lines(at, CopyRowRuns(*this, sheet, at, held), &row_in);
  }
  if (!merges_kept.empty()) {
    NoteTouched();  // a part of the workbook changed directly: in the step, for Undo
    NoteFormat(sheet, rect);
    auto& mm = M(sheet)->merges.mut();
    std::erase_if(mm, [&](const Rect& x) { return x.Intersects(rect); });
    mm.insert(mm.end(), merges_kept.begin(), merges_kept.end());
    wb_.dirty = true;
  }
  if (!row_merges.empty()) {
    std::unordered_map<uint32_t, uint32_t> to;  // a line's old place -> its new one
    for (size_t k = 0; k < order.size() && k < slots.size(); ++k) to[order[k]] = slots[k];
    NoteTouched();
    NoteFormat(sheet, rect);
    auto& mm = M(sheet)->merges.mut();
    std::erase_if(mm, [&](const Rect& x) { return x.r0 == x.r1 && rect.Contains(x); });
    for (const Rect& m : row_merges) {
      const uint32_t line = m.r0 - rect.r0;
      const auto it = to.find(line);
      const uint32_t r = rect.r0 + (it == to.end() ? line : it->second);
      mm.push_back(Rect{r, m.c0, r, m.c1});
    }
    wb_.dirty = true;
  }
  if (outline_moves && order != slots) {  // the levels, the closed groups and their hidden rows go with the lines
    const std::vector<uint32_t> at = order;
    std::vector<std::pair<bool, bool>> was;  // hidden, collapsed
    for (uint32_t i = 0; i < lines; ++i) was.emplace_back(S(sheet)->rows->IsHidden(rect.r0 + i), S(sheet)->rows->IsCollapsed(rect.r0 + i));
    auto& dim = M(sheet)->rows.mut();
    for (uint32_t k = 0; k < lines; ++k) {
      const uint32_t r = rect.r0 + k;
      if (dim.Level(r) != level[at[k]]) dim.SetLevel(r, level[at[k]]);
      if (dim.IsHidden(r) != was[at[k]].first) dim.Hide(r, was[at[k]].first);
      if (dim.IsCollapsed(r) != was[at[k]].second) dim.SetCollapsed(r, was[at[k]].second);
    }
    NoteTouched();
    MarkRowsColsChanged(sheet, Rect{rect.r0, 0, rect.r1, core::kMaxCols - 1});
  }
  // conditional formats stay on their cells and notes move with their lines (Excel 16, measured 2026-11-29 by
  // excel_diff's rules state): the line pastes took the rules of every line that moved away, and left the notes
  if (S(sheet)->cond_formats.operator->() != cf_before.operator->()) {
    M(sheet)->cond_formats = cf_before;
    NoteTouched();
  }
  if (!live_before.empty()) {
    std::vector<uint32_t> to(lines);
    for (uint32_t k = 0; k < lines; ++k) to[k] = k;
    for (size_t k = 0; k < slots.size(); ++k) to[order[k]] = slots[k];
    auto& live = M(sheet)->live.mut();
    for (const auto& [key, n] : live_before) live.erase(key);
    for (const auto& [key, n] : live_before) {
      uint32_t r = static_cast<uint32_t>(key >> 16), c = static_cast<uint32_t>(key & 0xFFFF);
      if (left_to_right) c = rect.c0 + to[c - rect.c0];
      else r = rect.r0 + to[r - rect.r0];
      live[(uint64_t{r} << 16) | c] = n;
    }
  }
  if (!notes_before.empty()) {
    std::vector<uint32_t> to(lines);  // a line's place after the sort
    for (uint32_t k = 0; k < lines; ++k) to[k] = k;
    for (size_t k = 0; k < slots.size(); ++k) to[order[k]] = slots[k];
    auto& notes = M(sheet)->notes.mut();
    for (const auto& [key, n] : notes_before) notes.erase(key);
    for (const auto& [key, n] : notes_before) {
      uint32_t r = static_cast<uint32_t>(key >> 16), c = static_cast<uint32_t>(key & 0xFFFF);
      if (left_to_right) c = rect.c0 + to[c - rect.c0];
      else r = rect.r0 + to[r - rect.r0];
      notes[(uint64_t{r} << 16) | c] = n;
    }
    NoteTouched();
    wb_.dirty = true;
  }
}

std::vector<core::CellPos> Document::FindAll(uint32_t sheet, const Rect& within, std::string_view what, bool by_rows, bool match_case, bool whole_cell,
                                             bool look_in_formulas, size_t max, const FormatSpec* fmt) const {
  std::vector<core::CellPos> out;
  if (max == 0) return out;
  // one walk from the first cell (a Find a match walked every tile again for each one found)
  ScanFind(sheet, within, what, nullptr, by_rows, match_case, whole_cell, look_in_formulas, fmt, [&](uint32_t r, uint32_t c) {
    out.push_back(core::CellPos{r, c});
    return out.size() < max;
  });
  return out;
}

namespace {
// a series' line written as two parts where it leaves a table past its last row (column), so the part beyond grows it
// as the cells written one by one did (Excel 16, measured: B2:B20's series grows A1:D6 to A1:D20)
void WriteLine(Document& d, uint32_t sheet, const Rect& line, const std::vector<Value>& vals, bool by_cols) {
  const model::Sheet* s = d.S(sheet);
  uint32_t cut = 0;  // values before the cut go in the first part
  if (s) {
    for (const model::Table& tb : *s->tables) {
      if (by_cols && line.c0 >= tb.range.c0 && line.c0 <= tb.range.c1 && line.r0 <= tb.range.r1 && line.r1 > tb.range.r1)
        cut = tb.range.r1 - line.r0 + 1;
      if (!by_cols && line.r0 >= tb.range.r0 && line.r0 <= tb.range.r1 && line.c0 <= tb.range.c1 && line.c1 > tb.range.c1)
        cut = tb.range.c1 - line.c0 + 1;
    }
  }
  if (cut == 0) {
    d.SetValues(sheet, line, vals, kSrcUser);
    return;
  }
  const Rect a = by_cols ? Rect{line.r0, line.c0, line.r0 + cut - 1, line.c0} : Rect{line.r0, line.c0, line.r0, line.c0 + cut - 1};
  const Rect b = by_cols ? Rect{line.r0 + cut, line.c0, line.r1, line.c0} : Rect{line.r0, line.c0 + cut, line.r0, line.c1};
  d.SetValues(sheet, a, std::vector<Value>(vals.begin(), vals.begin() + cut), kSrcUser);
  d.SetValues(sheet, b, std::vector<Value>(vals.begin() + cut, vals.end()), kSrcUser);
}
}  // namespace

bool Document::RefuseSeries(uint32_t sheet, const Rect& rect) {
  const Sheet* s = S(sheet);
  if (!s) return false;
  if (ProtectionApplies(sheet)) return Refuse(sheet, nullptr, Allow::Never);  // (over unlocked cells too, measured)
  for (const Rect& m : *s->merges) {
    if (!m.Intersects(rect)) continue;
    if (!(m == rect)) NoteMergeSizeBlock(sheet, rect);  // (one merged cell: nothing to fill)
    return true;
  }
  return false;
}

void Document::FillSeries(uint32_t sheet, const Rect& rect, bool by_cols, int type, int unit, double step, bool has_stop, double stop) {
  if (RefuseReadOnly(sheet)) return;
  const Sheet* s0 = S(sheet);
  if (!s0) return;
  // a range none of whose lines starts with a number does nothing, and says nothing about the merged cells it cuts
  // (Excel 16, measured 2026-12-19, macro_diff seed 725: C1:D9 or C:D across A2:D3 merged with C1 empty or text); a
  // protected sheet still refuses it (not measured without a number)
  {
    const uint32_t n = static_cast<uint32_t>(std::min<uint64_t>(by_cols ? rect.Cols() : rect.Rows(), 16384));
    bool any = false;
    for (uint32_t li = 0; li < n && !any; ++li) {
      any = s0->GetValue(by_cols ? rect.r0 : rect.r0 + li, by_cols ? rect.c0 + li : rect.c0).IsNumeric();
    }
    if (!any) {
      if (ProtectionApplies(sheet)) Refuse(sheet, nullptr, Allow::Never);
      return;
    }
  }
  // merged cells take no series (Excel 16 raises over a range that cuts one, measured 2026-12-01): it wrote values into
  // the cells a merged cell hides
  if (RefuseSeries(sheet, rect)) return;
  if (MeetsSpill(sheet, rect)) return;  // over a spill: nothing, and no message (Excel 16, measured 2026-12-12; finder f25-5)
  // a step of 0 with a Stop value fills nothing, of any type (Excel 16's DataSeries raises, measured 2026-12-06; without a
  // Stop value it repeats the start, a growth gives 0)
  if (has_stop && step == 0) return;
  // a series down from a table's rows above its last, past it onto rows that hold something, inserts table rows for
  // it as FillDown does, a line at a time, so a range wider than the table too (Excel 16, measured: D4:D7 or D3:F7 of a
  // table over A1:D5 moves row 6 down two rows; D5:D7 writes over it; macro_diff seed 726). Once room is made the rows
  // under the table are empty, and its other lines make none
  if (by_cols && !s0->tables->empty()) {
    for (uint32_t c = rect.c0; c <= rect.c1 && c < core::kMaxCols; ++c) {
      if (!MakeTableRoomBelow(sheet, Rect{rect.r0, c, rect.r1, c}, true, nullptr, true)) return;
    }
    s0 = S(sheet);
    if (!s0) return;
  }
  const uint32_t lines = static_cast<uint32_t>(by_cols ? rect.Cols() : rect.Rows());
  // a selection one cell long with a Stop value goes on past it to the Stop value, as far as the sheet's edge
  // (Excel 16, measured: 1 in A1, step 3, stop 10 fills A1:A4); a longer one stops at its end or the Stop value
  const bool to_stop = has_stop && (by_cols ? rect.Rows() : rect.Cols()) == 1;
  const uint32_t edge = by_cols ? s0->row_limit - rect.r0 : s0->col_limit - rect.c0;
  const uint32_t len = to_stop ? edge : static_cast<uint32_t>(by_cols ? rect.Rows() : rect.Cols());
  uint32_t extent = 0;  // the most values a line took
  std::vector<std::pair<uint32_t, uint32_t>> took;  // each line and the values it took
  bool seen_number = false;  // a line before this one started with a number
  // a series of months or years with a Stop value takes as many steps as the whole months (years) between a line's
  // start and the Stop value, the days left out, divided by the step: the most any line of the selection may take, each
  // line also ending at a value past the Stop value (Excel 16, measured 2026-12-06, data_diff seed 913: 1/5/2026 by half
  // a month up to 3/19/2026 is 1/5, 1/5, 2/5, 2/5, 3/5 alone, and 3/5 once more beside a line of 1900 dates; 4 by half a
  // month up to 20 fills nothing). A time alone (day 0) counts from January 1900
  int64_t max_steps = -1;
  if (has_stop && type == 2 && unit >= 2 && step != 0) {
    auto index = [&](double v) -> int64_t {
      int y = 1900, mo = 1, dd = 0;
      if (std::floor(v) >= 1 && !formula::SerialToYmd(std::floor(v), &y, &mo, &dd)) return INT64_MIN;
      return unit == 2 ? int64_t{y} * 12 + (mo - 1) : int64_t{y};
    };
    const int64_t stop_at = stop < 0 ? INT64_MIN : index(stop);
    max_steps = 0;
    for (uint32_t li = 0; li < lines && li < 16384 && stop_at != INT64_MIN; ++li) {
      const Value v = S(sheet)->GetValue(by_cols ? rect.r0 : rect.r0 + li, by_cols ? rect.c0 + li : rect.c0);
      if (!v.IsNumeric() || v.AsDouble() < 0) continue;
      const int64_t from = index(v.AsDouble());
      if (from == INT64_MIN) continue;
      const double n = std::floor(static_cast<double>(stop_at - from) / step + 1e-9);
      max_steps = std::max<int64_t>(max_steps, n > 1e9 ? int64_t{1000000000} : static_cast<int64_t>(std::max(0.0, n)));
    }
  }
  for (uint32_t li = 0; li < lines && li < 16384; ++li) {
    const uint32_t r0 = by_cols ? rect.r0 : rect.r0 + li, c0 = by_cols ? rect.c0 + li : rect.c0;
    const Value v0 = S(sheet)->GetValue(r0, c0);
    if (!v0.IsNumeric()) {
      // a line that doesn't start with a number is emptied when it comes before the first line that does, and left as it
      // is after one (Excel 16, measured 2026-12-10 in fresh Excels: a, 5, 3 in A beside 4s in B is emptied, in B beside
      // 4s in A kept; h, 7, 8 in B beside 0 in A kept: feature walk f9-30, where YCGrid emptied it)
      took.emplace_back(li, seen_number ? UINT32_MAX : 0);
      continue;
    }
    seen_number = true;
    const uint32_t style0 = S(sheet)->GetStyle(r0, c0);
    const double start = v0.AsDouble();
    double x = start;
    // the line's values are written at once: a cell at a time, each one below a table grew it by a row (its
    // calculated columns copied, its headers synced), and a series down a whole column took minutes
    std::vector<Value> vals;
    for (uint32_t k = 1; k < len && k < 10000000; ++k) {
      if (max_steps >= 0 && int64_t{k} > max_steps) break;
      // the k-th value is worked out from the start, as Excel 16 does to the last bit (measured 2026-12-01: 3 by 0.1 is 3.3,
      // 3.4, 3.5; step by step the errors added up and the formula bar showed 3.3000000000000003)
      bool bad = false;
      if (type == 0 || (type != 1 && unit == 0)) {
        x = start + k * step;
      } else if (type == 1) {
        double pow = 1, b = step;  // (its power by squaring, as Excel's)
        for (uint32_t e = k; e; e >>= 1, b *= b) {
          if (e & 1) pow *= b;
        }
        x = start * pow;
      } else {
        // weekdays, months, years: as many whole ones as the steps so far make (Excel 16, measured: months by 1.5 are 1, 3, 4,
        // 6 on, by -0.5 1, 1, 2, 2 back); #NUM! from a negative date and to a date there isn't
        const double steps = std::floor(k * step);
        const double day = std::floor(start), frac = start - day;
        int y = 0, mo = 0, dd = 0;
        if (start < 0 || std::fabs(steps) > 3e6) {
          bad = true;
        } else if (unit == 1) {
          const int wd = formula::Weekday(day);  // 1 = Sunday, 7 = Saturday
          x = (steps != 0 ? AddWeekdays(day, static_cast<int64_t>(steps)) : wd == 7 ? day + 2 : wd == 1 ? day + 1 : day) + frac;
        } else if (day == 0 && unit != 1) {
          // a time alone is day 0, the last day of month 0 of 1900: n months on is the last day of month n - 1, day 0
          // itself a month on, and February 1900 has Excel's 29th (Excel 16, measured 2026-12-06: 8:30 by months is
          // 8:30, 1900/1/31, serial 60, 1900/3/31; by 7 months 1900/6/30; by years 1900/11/30; back from it #NUM!)
          const double months = steps * (unit == 2 ? 1 : 12);
          if (months < 0) {
            bad = true;
          } else if (months >= 2) {
            const int mi = static_cast<int>(months) - 2;  // 0 = January 1900
            const int ny = 1900 + mi / 12, nm = mi % 12 + 1;
            bad = ny > 9999;
            if (!bad) x = formula::DateSerial(ny, nm + 1, 1) - 1 + frac;  // (the day before the next month's first)
          } else {
            x = start;  // (no month yet, or one month: day 0)
          }
        } else if (formula::SerialToYmd(day, &y, &mo, &dd)) {
          // like EDATE: 1/31 -> 2/28 -> 3/31
          const int total = y * 12 + (mo - 1) + static_cast<int>(steps) * (unit == 2 ? 1 : 12);
          const int ny = total / 12, nm = total % 12 + 1;
          bad = total < 0 || ny < 1900 || ny > 9999;
          if (!bad) x = formula::DateSerial(ny, nm, std::min(dd, formula::DaysInMonth(ny, nm))) + frac;
        }
      }
      if (bad) {
        if (has_stop) break;
        vals.push_back(Value::Error(core::Err::Num));
        continue;
      }
      // a growth series goes the way its first step takes it: up when start x step is above the start (2 by 0.5 with
      // stop 46100 fills nothing; -100 by 0.5 up to -1 halves toward it: Excel 16, measured 2026-12-10; feature walk f3-4
      // took the way from the factor alone, the opposite for a negative start)
      const bool up = type == 1 ? start * step > start : step >= 0;
      if (has_stop && (up ? x > stop : x < stop)) break;
      // with a Stop value a growth by 1 ends at once, its value not moving (Excel 16, measured by data_diff over blocks,
      // seed 912: 1/31/2026 by a factor of 1 up to 20 fills nothing); months and years by part of one go on, the steps
      // they may take counted above (2 by half a month up to 46100 is 2, 2, 33, 33: seed 913), and weekdays by half a
      // day 5, 5, 6, 6 (seed 909)
      if (has_stop && type == 1 && x == (vals.empty() ? start : vals.back().AsDouble())) break;
      // past the selection only while each value comes nearer the Stop value: step 0 or a growth by 1 fills nothing
      // (Excel 16, measured), where it would have filled the sheet down to its last row
      if (to_stop && std::fabs(stop - x) >= std::fabs(stop - (vals.empty() ? v0.AsDouble() : vals.back().AsDouble()))) break;
      vals.push_back(Value::Number(x));
    }
    took.emplace_back(li, static_cast<uint32_t>(vals.size()));
    if (vals.empty()) continue;
    const auto n = static_cast<uint32_t>(vals.size());
    extent = std::max(extent, n);
    const Rect line = by_cols ? Rect{r0 + 1, c0, r0 + n, c0} : Rect{r0, c0 + 1, r0, c0 + n};
    WriteLine(*this, sheet, line, vals, by_cols);
    // date series: keep the start's number format
    if (type == 2 && style0) {
      const uint32_t fmt = wb_.styles->Get(style0).numfmt;
      if (fmt) ModifyStyle(sheet, line, [fmt](model::Style& st) { st.numfmt = fmt; });
    }
  }
  // every line is emptied after its own values as far as the longest line went: one that doesn't start with a number
  // (before the first that does) or stops at once at the Stop value keeps only its first cell (Excel 16, measured by
  // data_diff over two-line blocks, each case in an Excel of its own: `a`, 5, 3 beside 4 and a step of 2 leaves `a` and
  // blanks, 1/5/2026 twice by 7 up to 20 beside 4, 11, 18 leaves 1/5/2026 alone; seeds 909, 910)
  if (extent > 0) {
    for (const auto& [li, n] : took) {
      if (n >= extent) continue;  // (and the lines that don't start with a number)
      const uint32_t r0 = by_cols ? rect.r0 : rect.r0 + li, c0 = by_cols ? rect.c0 + li : rect.c0;
      const Rect line = by_cols ? Rect{r0 + n + 1, c0, r0 + extent, c0} : Rect{r0, c0 + n + 1, r0, c0 + extent};
      const Sheet* sh = S(sheet);
      bool any = false;
      for (uint32_t k = n + 1; k <= extent && !any; ++k) {
        const uint32_t r = by_cols ? r0 + k : r0, c = by_cols ? c0 : c0 + k;
        any = !sh->IsEmptyCell(r, c);
      }
      if (any) ClearContents(sheet, line);
    }
    // the block the series wrote or emptied, every line of it as far as the longest went, keeps a record as a fill's
    // blank cells do (Sheet::fill_record): the last cell and what cuts a range to it see it (Excel 16, measured: 4 in E3,
    // DataSeries over E3:G7 makes the last cell G7, and RemoveDuplicates by column F then works; with a Stop value
    // reached at E5 it is E5; macro_diff seed 726)
    if (Sheet* ms = M(sheet)) {
      const Rect rec = by_cols ? Rect{rect.r0, rect.c0, rect.r0 + extent, rect.c1} : Rect{rect.r0, rect.c0, rect.r1, rect.c0 + extent};
      if (!ms->has_fill_record || !ms->fill_record.Contains(rec)) {
        NoteTouched();  // a part of the sheet beside its cells: Undo takes it back with the workbook's version
        ms->fill_record = ms->has_fill_record ? ms->fill_record.Union(rec) : rec;
        ms->has_fill_record = true;
        ms->Touch(rec.r0, rec.c0);
        ms->Touch(rec.r1, rec.c1);
      }
    }
  }
}

bool Document::FillTrend(uint32_t sheet, const Rect& rect, bool by_cols, bool growth) {
  if (RefuseReadOnly(sheet)) return false;
  const Sheet* s0 = S(sheet);
  if (!s0) return false;
  if (RefuseSeries(sheet, rect)) return true;
  const uint32_t lines = static_cast<uint32_t>(by_cols ? rect.Cols() : rect.Rows());
  const uint32_t len = static_cast<uint32_t>(by_cols ? rect.Rows() : rect.Cols());
  bool any = false;
  for (uint32_t li = 0; li < lines && li < 16384; ++li) {
    const uint32_t r0 = by_cols ? rect.r0 : rect.r0 + li, c0 = by_cols ? rect.c0 + li : rect.c0;
    // the numbers in the line are the known points at their places (x = 1, 2, ...), a blank among them left out of the
    // fit, as Excel's Series > Trend reads them (Excel 16, measured 2026-12-10, feature walk f3-12: 1, blank, 3 fills
    // 1, 2, 3 ... 8); a text ends them. A growth trend over a number at or below 0 has no fit: the seeds stay and the
    // rest of the line is emptied
    std::vector<double> xs, ys;
    bool no_fit = false;
    uint32_t last = 0;
    for (uint32_t k = 0; k < len && k < 1000000; ++k) {
      const Value& v = S(sheet)->GetValue(by_cols ? r0 + k : r0, by_cols ? c0 : c0 + k);
      if (v.IsEmpty()) continue;
      if (!v.IsNumeric()) break;
      const double y = v.AsDouble();
      last = k;
      if (growth && y <= 0) no_fit = true;
      xs.push_back(static_cast<double>(k + 1));
      ys.push_back(growth && y > 0 ? std::log(y) : y);
    }
    if (ys.size() < 2) continue;  // one point has no trend
    if (no_fit) {
      if (last + 1 < len) ClearContents(sheet, by_cols ? Rect{r0 + last + 1, c0, r0 + len - 1, c0} : Rect{r0, c0 + last + 1, r0, c0 + len - 1});
      any = true;
      continue;
    }
    double mx = 0, my = 0;
    for (size_t i = 0; i < ys.size(); ++i) mx += xs[i], my += ys[i];
    mx /= static_cast<double>(ys.size());
    my /= static_cast<double>(ys.size());
    double sxy = 0, sxx = 0;
    for (size_t i = 0; i < ys.size(); ++i) {
      const double dx = xs[i] - mx;
      sxy += dx * (ys[i] - my);
      sxx += dx * dx;
    }
    const double b = sxx > 0 ? sxy / sxx : 0, a = my - b * mx;
    std::vector<Value> vals;  // written at once, as FillSeries does
    for (uint32_t k = 0; k < len && k < 10000000; ++k) {
      const double fit = a + b * static_cast<double>(k + 1);
      vals.push_back(Value::Number(growth ? std::exp(fit) : fit));
    }
    const auto n = static_cast<uint32_t>(vals.size());
    WriteLine(*this, sheet, by_cols ? Rect{r0, c0, r0 + n - 1, c0} : Rect{r0, c0, r0, c0 + n - 1}, vals, by_cols);
    any = true;
  }
  return any;
}

bool WildFind(std::string_view pattern, std::string_view text, size_t from, bool whole, size_t* start, size_t* len) {
  // the pattern as tokens: 0 a literal byte, 1 one character (?), 2 any run (*)
  struct Tok {
    int kind;
    char ch;
  };
  std::vector<Tok> toks;
  for (size_t i = 0; i < pattern.size(); ++i) {
    const char ch = pattern[i];
    if (ch == '~' && i + 1 < pattern.size()) toks.push_back({0, pattern[++i]});
    else if (ch == '?') toks.push_back({1, 0});
    else if (ch == '*') {
      if (toks.empty() || toks.back().kind != 2) toks.push_back({2, 0});
    } else toks.push_back({0, ch});
  }
  const size_t n = text.size();
  auto char_len = [&](size_t p) {  // one UTF-8 character
    size_t q = p + 1;
    while (q < n && (static_cast<unsigned char>(text[q]) & 0xC0) == 0x80) ++q;
    return q - p;
  };
  // the ends reachable from s after all tokens (a set of positions, kept as flags)
  std::vector<char> cur(n + 1), next(n + 1);
  for (size_t s = from; s <= n; ++s) {
    std::fill(cur.begin(), cur.end(), char{0});
    cur[s] = 1;
    bool any = true;
    for (const Tok& t : toks) {
      std::fill(next.begin(), next.end(), char{0});
      any = false;
      if (t.kind == 2) {
        size_t lo = n + 1;
        for (size_t p = 0; p <= n; ++p) {
          if (cur[p]) {
            lo = p;
            break;
          }
        }
        for (size_t p = lo; p <= n; ++p) next[p] = 1, any = true;
      } else {
        for (size_t p = 0; p < n; ++p) {
          if (!cur[p]) continue;
          if (t.kind == 1) next[p + char_len(p)] = 1, any = true;
          else if (text[p] == t.ch) next[p + 1] = 1, any = true;
        }
      }
      cur.swap(next);
      if (!any) break;
    }
    if (toks.empty()) any = true;
    if (any) {
      if (whole) {
        if (cur[n]) {
          *start = s;
          *len = n - s;
          return true;
        }
      } else if (!toks.empty() && toks.back().kind == 2) {
        // a pattern ending in * runs to the end of the text
        for (size_t p = n + 1; p-- > s;) {
          if (cur[p]) {
            *start = s;
            *len = p - s;
            return true;
          }
        }
      } else {
        // otherwise the shortest match: Replace "a*e" in "Apple pie" gives "Z pie", as Excel
        for (size_t p = s; p <= n; ++p) {
          if (cur[p]) {
            *start = s;
            *len = p - s;
            return true;
          }
        }
      }
    }
    if (whole) return false;  // anchored at the start
  }
  return false;
}

// a ~ with nothing after it matches nothing in Find and Replace ("~" finds no tilde, "~~" does: Excel 16, measured)
bool UnpairedTilde(std::string_view p) {
  size_t k = 0;
  while (k < p.size() && p[p.size() - 1 - k] == '~') ++k;
  return k % 2 == 1;
}

// what Find and Replace look at in a cell's formula: a text's leading apostrophe isn't part of it (Excel searches
// '123 as 123 and keeps it text)
std::string SearchedInput(const Document& d, uint32_t sheet, uint32_t r, uint32_t c, bool* apostrophe) {
  std::string text = d.GetInputText(sheet, r, c);
  *apostrophe = !text.empty() && text[0] == '\'' && d.S(sheet)->GetValue(r, c).IsString() && !d.S(sheet)->GetFormula(r, c);
  if (*apostrophe) text.erase(0, 1);
  return text;
}

// full-width ASCII forms and the ideographic space as their half-width characters: Find matches 2330 in ２３３０ with
// MatchByte False, Excel's default (Excel 16, measured 2026-12-12; finder f27-6 skipped it)
static std::string FoldWidth(std::string s, std::vector<size_t>* map = nullptr) {
  if (map) {
    // where each byte of the folded text came from, one past the end too: Replace changes the text it read
    map->clear();
    std::string out;
    for (size_t i = 0; i < s.size(); ++i) {
      const unsigned char b0 = static_cast<unsigned char>(s[i]);
      map->push_back(i);
      if (b0 == 0xEF && i + 2 < s.size()) {
        const uint32_t cp = ((b0 & 0x0Fu) << 12) | ((static_cast<unsigned char>(s[i + 1]) & 0x3Fu) << 6) | (static_cast<unsigned char>(s[i + 2]) & 0x3Fu);
        if (cp >= 0xFF01 && cp <= 0xFF5E) {
          out += static_cast<char>(cp - 0xFEE0);
          i += 2;
          continue;
        }
      }
      if (b0 == 0xE3 && i + 2 < s.size() && s[i + 1] == '\x80' && s[i + 2] == '\x80') {
        out += ' ';
        i += 2;
        continue;
      }
      out += s[i];
    }
    map->push_back(s.size());
    return out;
  }
  if (s.find("\xEF\xBC") == std::string::npos && s.find("\xEF\xBD") == std::string::npos && s.find("\xE3\x80\x80") == std::string::npos) return s;
  std::string out;
  out.reserve(s.size());
  for (size_t i = 0; i < s.size(); ++i) {
    const unsigned char b0 = static_cast<unsigned char>(s[i]);
    if (b0 == 0xEF && i + 2 < s.size()) {
      const uint32_t cp = ((b0 & 0x0Fu) << 12) | ((static_cast<unsigned char>(s[i + 1]) & 0x3Fu) << 6) | (static_cast<unsigned char>(s[i + 2]) & 0x3Fu);
      if (cp >= 0xFF01 && cp <= 0xFF5E) {
        out += static_cast<char>(cp - 0xFEE0);
        i += 2;
        continue;
      }
    }
    if (b0 == 0xE3 && i + 2 < s.size() && s[i + 1] == '\x80' && s[i + 2] == '\x80') {
      out += ' ';
      i += 2;
      continue;
    }
    out += s[i];
  }
  return out;
}

bool Document::Find(uint32_t sheet, const Rect& within, std::string_view what, uint32_t start_r, uint32_t start_c, bool by_rows, bool match_case, bool whole_cell,
                    bool look_in_formulas, uint32_t* out_r, uint32_t* out_c, const FormatSpec* fmt) const {
  const core::CellPos start{start_r, start_c};
  bool found = false;
  ScanFind(sheet, within, what, &start, by_rows, match_case, whole_cell, look_in_formulas, fmt, [&](uint32_t r, uint32_t c) {
    *out_r = r, *out_c = c;
    found = true;
    return false;
  });
  return found;
}

bool Document::FindInAreas(uint32_t sheet, const std::vector<Rect>& ar, std::string_view what, const core::CellPos* from, bool previous, bool by_rows,
                           bool match_case, bool whole_cell, bool look_in_formulas, uint32_t* out_r, uint32_t* out_c, const FormatSpec* fmt,
                           bool* wrapped) const {
  const Sheet* s = S(sheet);
  if (!s || !s->has_used || ar.empty()) return false;
  auto key = [&](uint32_t r, uint32_t c) { return by_rows ? (uint64_t{r} << 32 | c) : (uint64_t{c} << 32 | r); };
  bool over = false;
  if (!wrapped) wrapped = &over;
  *wrapped = false;
  size_t k = 0;
  for (size_t i = 0; from && i < ar.size(); ++i) {
    if (!ar[i].Contains(from->row, from->col)) continue;
    k = i;
    break;
  }
  const uint64_t sk = from ? key(from->row, from->col) : 0;
  if (previous) {
    // the last match of an area before `below`, found from the area's end a band at a time: a list of the first million
    // matches ended before the last ones (Cells.Find("*", SearchDirection:=xlPrevious) over 200,000 rows of five columns
    // gave $E$200000 where Excel 16 gives $E$200001; finder f18-25)
    auto last_in = [&](Rect a, uint64_t below) {
      a.r1 = std::min(a.r1, s->used.r1);
      a.c1 = std::min(a.c1, s->used.c1);
      if (a.r0 > a.r1 || a.c0 > a.c1) return false;
      const uint64_t across = by_rows ? uint64_t{a.c1} - a.c0 + 1 : uint64_t{a.r1} - a.r0 + 1;
      const int64_t step = static_cast<int64_t>(std::max<uint64_t>(1, 500000 / across));
      const int64_t first = by_rows ? a.r0 : a.c0;
      for (int64_t hi = by_rows ? a.r1 : a.c1; hi >= first; hi -= step) {
        Rect b = a;
        const uint32_t lo = static_cast<uint32_t>(std::max<int64_t>(first, hi - step + 1));
        if (by_rows) b.r0 = lo, b.r1 = static_cast<uint32_t>(hi);
        else b.c0 = lo, b.c1 = static_cast<uint32_t>(hi);
        if (key(b.r0, b.c0) >= below) continue;  // all of the band is at or after the start
        bool found = false;
        ScanFind(sheet, b, what, nullptr, by_rows, match_case, whole_cell, look_in_formulas, fmt, [&](uint32_t r, uint32_t c) {
          if (key(r, c) >= below) return false;
          *out_r = r, *out_c = c;
          return found = true;
        });
        if (found) return true;
      }
      return false;
    };
    if (from && last_in(ar[k], sk)) return true;
    for (size_t i = from ? k : ar.size(); i-- > 0;) {
      if (last_in(ar[i], UINT64_MAX)) return true;
    }
    if (!from) return false;
    *wrapped = true;
    for (size_t i = ar.size(); i-- > k + 1;) {
      if (last_in(ar[i], UINT64_MAX)) return true;
    }
    return last_in(ar[k], UINT64_MAX) && key(*out_r, *out_c) >= sk;
  }
  auto first_in = [&](const Rect& a) { return Find(sheet, a, what, a.r1, a.c1, by_rows, match_case, whole_cell, look_in_formulas, out_r, out_c, fmt); };
  if (from && Find(sheet, ar[k], what, from->row, from->col, by_rows, match_case, whole_cell, look_in_formulas, out_r, out_c, fmt) && key(*out_r, *out_c) > sk)
    return true;
  for (size_t i = from ? k + 1 : 0; i < ar.size(); ++i) {
    if (first_in(ar[i])) return true;
  }
  if (!from) return false;
  *wrapped = true;
  for (size_t i = 0; i < k; ++i) {
    if (first_in(ar[i])) return true;
  }
  return first_in(ar[k]) && key(*out_r, *out_c) <= sk;
}

void Document::ScanFind(uint32_t sheet, const Rect& within_in, std::string_view what, const core::CellPos* after, bool by_rows, bool match_case,
                        bool whole_cell, bool look_in_formulas, const FormatSpec* fmt, const std::function<bool(uint32_t, uint32_t)>& hit) const {
  const Sheet* s = S(sheet);
  if (fmt && !fmt->Any()) fmt = nullptr;
  if (!s || !s->has_used || (what.empty() && !fmt)) return;
  const Rect within = ClampToUsed(*s, within_in);
  const std::string needle = FoldWidth(match_case ? std::string(what) : Lower(what));
  const bool wild = what.find_first_of("*?~") != std::string_view::npos;
  if (wild && UnpairedTilde(what)) return;
  // rows a filter hides are passed over, values and formulas alike (Excel 16, measured 2026-11-20: Find("AAPL") in a
  // list whose filter hides AAPL's row finds nothing); they were found
  auto filtered = [&](uint32_t r) {
    if (!s->rows->IsHidden(r)) return false;
    if (s->autofilter->hidden.count(r)) return true;
    for (const auto& tb : *s->tables) {
      if (tb.filter.hidden.count(r)) return true;
    }
    return false;
  };
  // ... unless it hides every row searched: then they are searched, as what acts on the rows a filter shows acts on
  // the cells themselves (Excel 16, measured 2026-12-10: Range("A3:B4").Find("c", xlFormulas) over rows 3:4 filtered
  // out is A4; feature walk f2-6 found nothing)
  bool all_filtered = within.r0 <= within.r1;
  for (uint32_t r = within.r0; r <= within.r1 && all_filtered; ++r) all_filtered = filtered(r);
  auto matches = [&](uint32_t r, uint32_t c) {
    if (!all_filtered && filtered(r)) return false;
    // Look in Values searches what the sheet shows: a hidden row or column is passed over, where Look in Formulas
    // finds it (Excel 16, measured 2026-11-28: Find("TSMC", LookIn:=xlValues) skips D2 in a hidden column)
    if (!look_in_formulas && (s->rows->IsHidden(r) || s->cols->IsHidden(c))) return false;
    if (fmt && !FormatMatches(wb_.styles->Get(s->GetStyle(r, c)), *wb_.styles, *fmt)) return false;
    if (what.empty()) return true;  // by format only
    std::string text;
    bool apostrophe = false;
    uint32_t ar = 0, ac = 0;
    if (look_in_formulas && !s->GetFormula(r, c) && ArrayMemberAt(sheet, r, c, &ar, &ac)) {
      // the other cells of an array: a Ctrl+Shift+Enter array's hold its formula, a dynamic array's spilled values
      // hold none (Excel 16, measured 2026-12-10: Find("2", LookIn:=xlFormulas) finds neither G3 of {=B2:B4*2} nor I3
      // of =SEQUENCE(3); feature walk f2-14 found both)
      const model::SpillRange* sp = s->SpillOf(ar, ac);
      if (!sp || !sp->cse) return false;
      text = GetFormulaA1(sheet, ar, ac);
    } else if (look_in_formulas) {
      text = SearchedInput(*this, sheet, r, c, &apostrophe);
    } else {
      const Value& v = s->GetValue(r, c);
      if (v.IsEmpty()) return false;
      text = DisplayTextOf(v, wb_.styles->NumberFormat(wb_.styles->Get(s->GetStyle(r, c))));
      while (v.IsNumeric() && !text.empty() && text.back() == ' ') text.pop_back();  // ($#,##0_) leaves a space: $5 is whole)
    }
    if (text.empty()) return false;
    if (!match_case) text = Lower(text);
    text = FoldWidth(std::move(text));
    if (wild) {
      size_t at = 0, len = 0;
      return WildFind(needle, text, 0, whole_cell, &at, &len);
    }
    return whole_cell ? text == needle : text.find(needle) != std::string::npos;
  };
  // from the cell after `after` round to it (from the first cell to the last without one)
  auto key = [&](uint32_t r, uint32_t c) { return by_rows ? (uint64_t{r} << 32 | c) : (uint64_t{c} << 32 | r); };
  const bool from_start = after == nullptr;
  // (a start past the used range keeps its own place in the order: clamped to it, a search from A20 over A1:B5 began at B5
  // instead of going round to A1)
  const uint64_t start = from_start ? 0 : key(after->row, after->col);
  const uint64_t rows = within.Rows(), cols = within.Cols(), total = rows * cols;
  if (what.empty() && total <= 50000000) {
    // by format only: the empty cells a row's or column's format shows on count too, so each cell is asked
    const uint64_t minor = by_rows ? cols : rows;
    uint64_t at = total - 1;
    if (!from_start && start < key(within.r1, within.c1)) {
      const uint32_t sr = std::clamp(after->row, within.r0, within.r1), sc = std::clamp(after->col, within.c0, within.c1);
      at = by_rows ? uint64_t{sr - within.r0} * minor + (sc - within.c0) : uint64_t{sc - within.c0} * minor + (sr - within.r0);
    }
    for (uint64_t k = 1; k <= total; ++k) {
      const uint64_t i = (at + k) % total;
      const uint32_t major = static_cast<uint32_t>(i / minor), rest = static_cast<uint32_t>(i % minor);
      const uint32_t r = within.r0 + (by_rows ? major : rest), c = within.c0 + (by_rows ? rest : major);
      if (s->IsEmptyCell(r, c) && !s->GetStyle(r, c)) continue;
      if (matches(r, c) && !hit(r, c)) return;
    }
    return;
  }
  // the tiles that hold something, in the search order: asked cell by cell, a range past 50,000,000 cells was given up as
  // "nothing found", and a value in the sheet's last cell hid AAPL in A5 from Find (feature walk f37-1)
  struct Block {
    uint32_t major, minor;  // tile numbers along the search order
    const model::ValueTile* v = nullptr;
    const model::MetaTile* m = nullptr;
  };
  std::vector<Block> blocks;
  ForEachTileInRect(s->values, within, [&](uint32_t rt, uint32_t ct, const model::ValueTile& t) {
    if (t.count) blocks.push_back(Block{by_rows ? rt : ct, by_rows ? ct : rt, &t, nullptr});
  });
  const bool styles = what.empty();
  ForEachTileInRect(s->meta, within, [&](uint32_t rt, uint32_t ct, const model::MetaTile& t) {
    if (t.formula_count || (styles && t.style_count)) blocks.push_back(Block{by_rows ? rt : ct, by_rows ? ct : rt, nullptr, &t});
  });
  std::sort(blocks.begin(), blocks.end(), [](const Block& a, const Block& b) { return a.major != b.major ? a.major < b.major : a.minor < b.minor; });
  size_t n = 0;
  for (size_t i = 0; i < blocks.size(); ++i) {
    if (n > 0 && blocks[n - 1].major == blocks[i].major && blocks[n - 1].minor == blocks[i].minor) {
      if (blocks[i].v) blocks[n - 1].v = blocks[i].v;
      if (blocks[i].m) blocks[n - 1].m = blocks[i].m;
    } else {
      blocks[n++] = blocks[i];
    }
  }
  blocks.resize(n);
  const uint32_t major_size = by_rows ? model::kTileRows : model::kTileCols, minor_size = by_rows ? model::kTileCols : model::kTileRows;
  const uint32_t a0 = by_rows ? within.r0 : within.c0, a1 = by_rows ? within.r1 : within.c1;
  const uint32_t b0 = by_rows ? within.c0 : within.r0, b1 = by_rows ? within.c1 : within.r1;
  // the cells whose key lies in [lo, hi]; false: stopped
  auto walk = [&](uint64_t lo, uint64_t hi) {
    for (size_t i = 0; i < blocks.size();) {
      size_t j = i;
      while (j < blocks.size() && blocks[j].major == blocks[i].major) ++j;
      const uint32_t base = blocks[i].major * major_size;
      const uint32_t m0 = std::max({a0, base, static_cast<uint32_t>(lo >> 32)});
      const uint32_t m1 = std::min({a1, base + major_size - 1, static_cast<uint32_t>(hi >> 32)});
      for (uint32_t m = m0; m <= m1; ++m) {
        for (size_t x = i; x < j; ++x) {
          const Block& bl = blocks[x];
          const uint32_t sub = bl.minor * minor_size;
          for (uint32_t q = std::max(b0, sub); q <= std::min(b1, sub + minor_size - 1); ++q) {
            const uint32_t r = by_rows ? m : q, c = by_rows ? q : m;
            const uint32_t idx = model::TileIndex(r, c);
            if (!(bl.v && bl.v->Occupied(idx)) && !(bl.m && (bl.m->formula[idx] || (styles && bl.m->style[idx])))) continue;
            const uint64_t k = key(r, c);
            if (k < lo || k > hi) continue;
            if (matches(r, c) && !hit(r, c)) return false;
          }
        }
      }
      i = j;
    }
    return true;
  };
  if (from_start) {
    walk(0, UINT64_MAX);
  } else if (walk(start + 1, UINT64_MAX)) {
    walk(0, start);
  }
}

uint32_t Document::Replace(uint32_t sheet, const Rect& within_in, std::string_view what, std::string_view with, bool match_case, bool whole_cell,
                           const FormatSpec* find_fmt, const FormatSpec* repl_fmt, bool by_rows) {
  if (RefuseReadOnly(sheet)) return 0;  // read-only mode: refused once (the UI tells it from "nothing found")
  const Sheet* s = S(sheet);
  if (find_fmt && !find_fmt->Any()) find_fmt = nullptr;
  if (repl_fmt && !repl_fmt->Any()) repl_fmt = nullptr;
  // nothing to find and something to put: every empty cell of the range, within the used range, takes it (Excel 16,
  // measured 2026-12-12, finder f18-16: the habit of replacing nothing with 0 in a list with gaps; it changed nothing)
  if (s && s->has_used && what.empty() && !find_fmt && !repl_fmt && !with.empty()) {
    const Rect area = ClampToUsed(*s, within_in);
    if (area.Count() > 20'000'000) {
      NoteTooLarge(sheet, area);
      return 0;
    }
    std::vector<std::pair<uint32_t, uint32_t>> blanks;
    for (uint32_t r = area.r0; r <= area.r1; ++r) {
      for (uint32_t c = area.c0; c <= area.c1; ++c) {
        if (s->IsEmptyCell(r, c) && !s->GetFormula(r, c)) blanks.emplace_back(r, c);
      }
    }
    if (blanks.empty() || Refuse(sheet, &area)) return 0;
    for (const auto& [r, c] : blanks) SetInput(sheet, r, c, std::string(with));
    return static_cast<uint32_t>(blanks.size());
  }
  if (!s || !s->has_used || (what.empty() && !find_fmt && !repl_fmt)) return 0;
  if (UnpairedTilde(what)) return 0;
  const Rect within = ClampToUsed(*s, within_in);
  std::vector<std::pair<uint32_t, uint32_t>> cells;
  ForEachValueRowMajor(*s, within, [&](uint32_t r, uint32_t c, const Value&) {
    cells.emplace_back(r, c);
    return true;
  });
  // includes formula cells too (their value may be empty)
  ForEachCellInTiles(s->meta, within, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
    if (t.formula[idx] && s->GetValue(r, c).IsEmpty()) cells.emplace_back(r, c);
  });
  if (what.empty()) {
    // by format only: the formatted empty cells too
    ForEachCellInTiles(s->meta, within, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
      if (t.style[idx] && s->IsEmptyCell(r, c)) cells.emplace_back(r, c);
    });
  }
  // in the search order, by rows or by columns from the range's first cell: a formula Excel can't read stops the
  // Replace there (below), so the order decides what is changed (Excel 16, measured 2026-12-06, data_diff seed 914:
  // 10 replaced by =1 by columns changed A4 and stopped at B1's 10a; the formulas without a value came last)
  if (by_rows) std::sort(cells.begin(), cells.end());
  else std::sort(cells.begin(), cells.end(), [](const auto& a, const auto& b) { return a.second != b.second ? a.second < b.second : a.first < b.first; });
  // by columns the range's first cell comes last: Excel 16 starts after it there, and by rows at it (measured
  // 2026-12-16, data_diff seed 1901: =1 for 10 over A1:D5 by columns with 1000 in A1 and B2 and 10a in A3 changes
  // nothing, by rows A1 and stops at the 10a after it)
  if (!by_rows) {
    const auto first = std::find(cells.begin(), cells.end(), std::pair<uint32_t, uint32_t>{within_in.r0, within_in.c0});
    if (first != cells.end()) std::rotate(first, first + 1, cells.end());
  }
  uint32_t count = 0;
  // full-width letters and digits match their half-width forms, as Find's (Excel 16, MatchByte False, measured
  // 2026-12-12, finder f27-6: AAPL replaced in a full-width AAPL)
  const std::string needle = FoldWidth(match_case ? std::string(what) : Lower(what));
  uint32_t font_id = 0, numfmt_id = 0;
  if (repl_fmt) {
    auto& tbl = wb_.styles.mut();
    if (repl_fmt->mask & kFmFontName) font_id = repl_fmt->font.empty() || repl_fmt->font == tbl.default_font ? 0 : tbl.InternString(repl_fmt->font);
    if (repl_fmt->mask & kFmNumber) numfmt_id = repl_fmt->numfmt.empty() || repl_fmt->numfmt == "General" ? 0 : tbl.InternString(repl_fmt->numfmt);
  }
  auto reformat = [&](uint32_t r, uint32_t c) {
    if (repl_fmt) ModifyStyle(sheet, Rect::Cell(r, c), [&](model::Style& x) { ApplyFormatSpec(x, *repl_fmt, font_id, numfmt_id); });
  };
  // the wildcards Find uses (* ? and ~), so Replace changes the cells Find Next stops on. The new texts are found
  // first and written after: a locked cell among them on a protected sheet leaves every cell as it was (Excel 16,
  // measured 2026-11-20: Replace over locked A3 and unlocked C3 changes neither and raises nothing); the unlocked ones
  // were changed
  struct Change {
    uint32_t r, c;
    std::string text;
    bool format_only;
    Rect array{};  // an array entered with Ctrl+Shift+Enter: all its cells
    bool is_array = false;
  };
  std::unordered_map<uint64_t, Rect> in_array;  // the cells of such arrays -> all of the array's
  for (const auto& [k, sp] : *s->spills) {
    if (!sp.cse || !sp.rect.Intersects(within)) continue;
    for (uint32_t rr = std::max(sp.rect.r0, within.r0); rr <= std::min(sp.rect.r1, within.r1); ++rr) {
      for (uint32_t cc = std::max(sp.rect.c0, within.c0); cc <= std::min(sp.rect.c1, within.c1); ++cc) in_array.emplace((uint64_t{rr} << 16) | cc, sp.rect);
    }
  }
  std::vector<Change> todo;
  for (auto [r, c] : cells) {
    if (find_fmt && !FormatMatches(wb_.styles->Get(S(sheet)->GetStyle(r, c)), *wb_.styles, *find_fmt)) continue;
    if (what.empty()) {
      todo.push_back(Change{r, c, std::string(), true});
      continue;
    }
    // an array entered with Ctrl+Shift+Enter is one formula, changed where the range holds its first cell, all of it
    // or part (Excel 16, measured 2026-12-01 and 2026-12-10: rows 2:3 and A2:H3 change {=B2:B4*2} in G2:G4, G3:G4 and
    // A3:H3 leave it); its cells were refused one by one, and one of a single cell became a plain formula
    Rect array;
    bool is_array = false;
    if (const auto it = in_array.find((uint64_t{r} << 16) | c); it != in_array.end()) {
      array = it->second;
      if (array.r0 != r || array.c0 != c) continue;
      is_array = true;
    }
    bool apostrophe = false;
    std::string text = SearchedInput(*this, sheet, r, c, &apostrophe);
    std::vector<size_t> from_folded;
    std::string cmp = FoldWidth(text, &from_folded);
    if (!match_case) cmp = Lower(cmp);
    std::string out = apostrophe ? "'" : "";
    size_t at = 0, len = 0;
    if (whole_cell) {
      if (!WildFind(needle, cmp, 0, true, &at, &len)) continue;
      out += std::string(with);
    } else {
      size_t pos = 0, from = 0;
      bool any = false;
      while (from <= cmp.size() && WildFind(needle, cmp, from, false, &at, &len) && len > 0) {  // (a lone * at the end matches nothing more)
        any = true;
        const size_t a0 = from_folded[at], a1 = from_folded[at + len];
        out.append(text, pos, a0 - pos);
        out += with;
        pos = a1;
        from = at + len;
      }
      if (!any) continue;
      out.append(text, pos, std::string::npos);
    }
    todo.push_back(Change{r, c, std::move(out), false, array, is_array});
  }
  // a protected sheet takes no Replace, over unlocked cells neither (Excel 16, measured 2026-12-01)
  if (!todo.empty() && ProtectionApplies(sheet)) {
    Refuse(sheet, nullptr, Allow::Never);
    return 0;
  }
  // a formula Replace changes in a table's column isn't the column's new one (Excel 16, measured 2026-12-01: B replaced by C
  // in D3:D4 changed D2 and D5 too)
  no_column_fill_ = true;
  for (const Change& ch : todo) {
    if (ch.is_array ? ch.text.size() > 1 && ch.text[0] == '=' && SetArrayFormula(sheet, ch.array, std::string_view(ch.text).substr(1)) : ch.format_only || SetInput(sheet, ch.r, ch.c, ch.text)) {
      reformat(ch.r, ch.c);
      ++count;
    } else if (!ch.format_only && !ch.text.empty() && ch.text[0] == '=') {
      // a formula Excel can't read stops the Replace there: the cells after it stay as they were (Excel 16, measured
      // 2026-12-03 by data_diff: 1 replaced by =1 changed C1, then =1+9 in B3 would be ==1+9, and C3:D5 kept theirs)
      break;
    }
  }
  no_column_fill_ = false;
  return count;
}

}  // namespace yc::engine
