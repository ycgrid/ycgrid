// SPDX-License-Identifier: Apache-2.0
// document_trace.cpp - formula auditing: precedents and dependents (Range.Precedents / DirectPrecedents / Dependents / DirectDependents)
// Like Excel: only cells on the same sheet are returned (OtherSheet*: the ones on other sheets, for the sheet icon arrow).
#include "engine/document.h"
#include "engine/navigate.h"
#include "engine/tile_iter.h"
#include "formula/parser.h"

#include <algorithm>
#include <unordered_set>
#include <array>
#include <deque>
#include <set>

namespace yc::engine {

namespace {
constexpr size_t kTraceLimit = 4000000;  // limit on visited formula cells (so huge workbooks don't hang)
}

std::vector<Rect> Document::Precedents(uint32_t sheet, const Rect& range, bool direct) {
  const model::Sheet* s = S(sheet);
  std::vector<Rect> out;
  if (!s || !s->has_used) return out;
  std::unordered_set<uint64_t> seen;
  std::set<std::array<uint32_t, 4>> listed;  // each range once: a find over the list so far was quadratic in a long chain
  std::deque<Rect> frontier{range};  // level by level, as Excel lists every precedent (its own, then theirs)
  auto add = [&](Rect r) {
    if (r.r0 >= s->row_limit) return;                 // entirely past the sheet: nothing to select (r0 > r1 otherwise)
    if (r.r1 >= s->row_limit) r.r1 = core::kRowEnd;  // entire columns stay entire columns
    if (listed.insert({r.r0, r.c0, r.r1, r.c1}).second) out.push_back(r);
    if (!direct) frontier.push_back(r);
  };
  while (!frontier.empty() && seen.size() < kTraceLimit) {
    Rect cur = frontier.front();
    frontier.pop_front();
    cur.r1 = std::min(cur.r1, s->used.r1);
    cur.c1 = std::min(cur.c1, s->used.c1);
    if (cur.r0 > cur.r1 || cur.c0 > cur.c1) continue;
    std::vector<core::CellPos> cells;
    // a cell of an array formula (Ctrl+Shift+Enter) other than its first is the array's formula, which is kept at its
    // first cell: H3 of {=B2:B3*2} in H2:H3 has B2:B3 for precedents (Excel 16, measured 2026-12-12; finder f20-8 found
    // none from H3)
    for (const auto& [k, spr] : *s->spills) {
      if (!spr.cse || !spr.rect.Intersects(cur) || cur.Contains(spr.rect.r0, spr.rect.c0)) continue;
      if (seen.insert(core::CellKey(sheet, spr.rect.r0, spr.rect.c0)).second) cells.push_back(core::CellPos{spr.rect.r0, spr.rect.c0});
    }
    ForEachTileInRect(s->meta, cur, [&](uint32_t rt, uint32_t ct, const model::MetaTile& t) {
      if (t.formula_count == 0) return;
      const uint32_t br = rt * model::kTileRows, bc = ct * model::kTileCols;
      for (uint32_t r = std::max(br, cur.r0); r <= std::min(br + model::kTileRows - 1, cur.r1); ++r) {
        for (uint32_t c = std::max(bc, cur.c0); c <= std::min(bc + model::kTileCols - 1, cur.c1); ++c) {
          if (t.formula[model::TileIndex(r, c)] && seen.insert(core::CellKey(sheet, r, c)).second) cells.push_back(core::CellPos{r, c});
        }
      }
    });
    // a column at a time, as Excel lists them (measured by keys 2026-12-06, key_diff seed 7925: Ctrl+[ over A1:C5 with
    // B3 =B2+A3 and C1:C4 {=A1:A4*2} selects B2,A1:A4, B3's first)
    std::sort(cells.begin(), cells.end(), [](const core::CellPos& a, const core::CellPos& b) { return a.col != b.col ? a.col < b.col : a.row < b.row; });
    for (const core::CellPos& p : cells) {
      ForEachPrecedent(sheet, p, add);
    }
  }
  return out;
}

void Document::ForEachPrecedent(uint32_t sheet, core::CellPos p, const std::function<void(Rect)>& add) {
  const model::Sheet* s = S(sheet);
  const formula::CompiledFormula* f = s ? Formula(s->GetFormula(p.row, p.col)) : nullptr;
  if (!f) return;
  std::vector<formula::ResolvedRef> refs;
  formula::CollectRefs(f->root, p, &refs);
  for (const auto& ref : refs) {
    if (ref.sheet < 0 || static_cast<uint32_t>(ref.sheet) == sheet) add(ref.rect);
  }
  // names used in formulas: resolved to ranges (dynamic names too)
  std::vector<std::string> names;
  formula::CollectNames(f->root, &names);
  for (const std::string& n : names) {
    uint32_t sid = 0;
    Rect r;
    if (ResolveNameRef(n, sheet, &sid, &r, nullptr, p) && sid == sheet) add(r);
  }
}

namespace {

// Excel lists what a trace found from the last one back, each joining the first area it makes a rectangle with (up, down,
// across or inside; the area grown joins the next it fits, and stays where the oldest of them was), then the areas made
// the other way round: =B4+C3 over =A4*2 and =SUM(A1:A3) is B4,C3,A1:A4 (A4 joined A1:A3 before B4 came), =H6+I5 over
// =H5*1 is H6,H5:I5, =G8+E9 over =F8 and =E8 is E9,E8:G8. False when it would take too long (many areas apart)
bool JoinTraced(const std::vector<Rect>& found, std::vector<Rect>* areas) {
  auto joins = [](const Rect& a, const Rect& b) {
    return a.Contains(b) || b.Contains(a) ||
           (a.r0 == b.r0 && a.r1 == b.r1 && int64_t{b.c0} <= int64_t{a.c1} + 1 && int64_t{a.c0} <= int64_t{b.c1} + 1) ||
           (a.c0 == b.c0 && a.c1 == b.c1 && int64_t{b.r0} <= int64_t{a.r1} + 1 && int64_t{a.r0} <= int64_t{b.r1} + 1);
  };
  size_t work = 0;
  std::vector<Rect> built;
  for (size_t i = found.size(); i-- > 0;) {
    Rect x = found[i];
    size_t pos = built.size();
    for (bool more = true; more;) {
      more = false;
      for (size_t j = 0; j < built.size(); ++j) {
        if (!joins(built[j], x)) continue;
        const Rect& o = built[j];
        x = Rect{std::min(x.r0, o.r0), std::min(x.c0, o.c0), std::max(x.r1, o.r1), std::max(x.c1, o.c1)};
        built.erase(built.begin() + static_cast<std::ptrdiff_t>(j));
        pos = std::min(pos, j);
        more = true;
        break;
      }
      work += built.size() + 1;
    }
    if (work > 200000000) return false;
    pos = std::min(pos, built.size());
    built.insert(built.begin() + static_cast<std::ptrdiff_t>(pos), x);
  }
  areas->assign(built.rbegin(), built.rend());
  return true;
}

}  // namespace

// Ctrl+[, Ctrl+], with Shift, Go To Special and Range.Precedents / Dependents over any areas, as Excel 16 lists them
// (measured 2026-12-22 over 22 sheets of random formulas and 265 selections, key_diff seed 18601): level by level; the
// dependents of a level are those of all its cells together, a row at a time; the precedents are those of each area's
// formulas in turn, a row at a time, every formula once
std::vector<Rect> Document::TraceAreas(uint32_t sheet, const std::vector<Rect>& from, bool precedents, bool direct) {
  std::vector<Rect> found;
  const model::Sheet* s = S(sheet);
  if (!s || !s->has_used) return found;
  std::unordered_set<uint64_t> seen;
  auto by_row = [](std::vector<core::CellPos>& cells) {
    std::sort(cells.begin(), cells.end(), [](const core::CellPos& a, const core::CellPos& b) { return a.row != b.row ? a.row < b.row : a.col < b.col; });
  };
  // an array formula (Ctrl+Shift+Enter) is one formula, kept at its first cell, and all of its cells
  auto whole = [&](const core::CellPos& p) {
    if (!s->spills->empty()) {
      if (auto it = s->spills->find((uint64_t{p.row} << 16) | p.col); it != s->spills->end() && it->second.cse) return it->second.rect;
    }
    return Rect::Cell(p.row, p.col);
  };
  std::vector<Rect> level = from;
  while (!level.empty() && seen.size() < kTraceLimit) {
    std::vector<core::CellPos> cells;
    if (precedents) {
      std::vector<core::CellPos> area;
      for (Rect cur : level) {
        cur.r1 = std::min(cur.r1, s->used.r1);
        cur.c1 = std::min(cur.c1, s->used.c1);
        if (cur.r0 > cur.r1 || cur.c0 > cur.c1) continue;
        area.clear();
        // H3 of {=B2:B3*2} in H2:H3 has B2:B3 for precedents (Excel 16, measured 2026-12-12; finder f20-8)
        for (const auto& [k, spr] : *s->spills) {
          if (!spr.cse || !spr.rect.Intersects(cur) || cur.Contains(spr.rect.r0, spr.rect.c0)) continue;
          if (seen.insert(core::CellKey(sheet, spr.rect.r0, spr.rect.c0)).second) area.push_back(core::CellPos{spr.rect.r0, spr.rect.c0});
        }
        ForEachCellInTiles(s->meta, cur, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
          if (t.formula[idx] && seen.insert(core::CellKey(sheet, r, c)).second) area.push_back(core::CellPos{r, c});
        });
        by_row(area);
        cells.insert(cells.end(), area.begin(), area.end());
      }
      level.clear();
      for (const core::CellPos& p : cells) {
        ForEachPrecedent(sheet, p, [&](Rect r) {
          if (r.r0 >= s->row_limit) return;                 // entirely past the sheet: nothing to select
          if (r.r1 >= s->row_limit) r.r1 = core::kRowEnd;  // entire columns stay entire columns
          level.push_back(r);
        });
      }
      found.insert(found.end(), level.begin(), level.end());
    } else {
      for (const Rect& cur : level) {
        deps_.QueryRect(sheet, cur, [&](uint64_t key) {
          if (KeySheet(key) == sheet && seen.insert(key).second) cells.push_back(core::CellPos{KeyRow(key), KeyCol(key)});
        });
      }
      by_row(cells);
      level.clear();
      for (const core::CellPos& p : cells) level.push_back(whole(p));
      found.insert(found.end(), level.begin(), level.end());
      if (std::vector<Rect> joined; JoinTraced(level, &joined)) level = std::move(joined);  // fewer questions of the index
    }
    if (direct) break;
  }
  std::vector<Rect> areas;
  if (!JoinTraced(found, &areas)) {
    areas = std::move(found);
    core::TidyAreas(&areas);
  }
  return areas;
}

std::vector<Rect> Document::Dependents(uint32_t sheet, const Rect& range, bool direct) {
  std::vector<core::CellPos> cells;
  std::vector<Rect> arrays;  // a multi-cell array whole: listed a cell at a time, 4,000,000 of them took 2.4 s
  std::unordered_set<uint64_t> seen;
  std::vector<Rect> frontier{range};
  while (!frontier.empty() && seen.size() < kTraceLimit) {
    const Rect cur = frontier.back();
    frontier.pop_back();
    deps_.QueryRect(sheet, cur, [&](uint64_t key) {
      if (static_cast<uint32_t>(key >> 48) != sheet) return;
      const uint32_t r = static_cast<uint32_t>((key >> 16) & 0xFFFFFFFFull), c = static_cast<uint32_t>(key & 0xFFFF);
      if (!seen.insert(key).second) return;
      // an array formula (Ctrl+Shift+Enter) is registered at its first cell and is every one of its cells (Excel 16,
      // measured: B2's dependents are $G$1:$G$2 for {=B2:B3*2} in G1:G2)
      Rect whole = Rect::Cell(r, c);
      if (const model::Sheet* s = S(sheet); s && !s->spills->empty()) {
        if (auto it = s->spills->find((uint64_t{r} << 16) | c); it != s->spills->end() && it->second.cse) whole = it->second.rect;
      }
      // only its first cell is in the dependency index, so its other cells never come back as keys
      if (whole.IsCell()) cells.push_back(core::CellPos{r, c});
      else arrays.push_back(whole);
      if (!direct) frontier.push_back(whole);
    });
  }
  std::vector<Rect> out = CellsToRects(std::move(cells));
  if (!arrays.empty()) {
    // the arrays among the cells' areas in CellsToRects' order (by first row, one column by its last, then left to
    // right): appended after them, {=A1:A2*2} in A5:B6 came after D2:D6 where Excel 16 lists A5:B6,D2:D6 (measured by
    // keys 2026-12-15, key_diff seed 10001)
    // (an array by its first row whatever its width: {=B2:B3*2} in G1:G2 comes before H1, measured)
    std::vector<std::pair<std::pair<uint32_t, uint32_t>, Rect>> keyed;
    for (const Rect& x : out) keyed.push_back({{x.c0 == x.c1 ? x.r1 : x.r0, x.c0}, x});
    for (const Rect& x : arrays) keyed.push_back({{x.r0, x.c0}, x});
    std::stable_sort(keyed.begin(), keyed.end(), [](const auto& x, const auto& y) { return x.first < y.first; });
    out.clear();
    for (const auto& k : keyed) out.push_back(k.second);
  }
  return out;
}

std::vector<std::pair<int32_t, Rect>> Document::OtherSheetPrecedents(uint32_t sheet, uint32_t r, uint32_t c) {
  std::vector<std::pair<int32_t, Rect>> out;
  const model::Sheet* s = S(sheet);
  const formula::CompiledFormula* f = s ? Formula(s->GetFormula(r, c)) : nullptr;
  if (!f) return out;
  auto add = [&](int32_t sid, Rect q) {
    if (const model::Sheet* qs = sid >= 0 ? S(static_cast<uint32_t>(sid)) : nullptr; qs && q.r1 >= qs->row_limit) q.r1 = core::kRowEnd;
    const std::pair<int32_t, Rect> x{sid, q};
    if (std::find(out.begin(), out.end(), x) == out.end()) out.push_back(x);  // lesson-ok: find-push one formula's references
  };
  std::vector<formula::ResolvedRef> refs;
  formula::CollectRefs(f->root, core::CellPos{r, c}, &refs);
  for (const auto& ref : refs) {
    if (ref.sheet >= 0 && static_cast<uint32_t>(ref.sheet) != sheet) add(ref.sheet, ref.rect);
  }
  std::vector<std::string> names;
  formula::CollectNames(f->root, &names);
  for (const std::string& n : names) {
    uint32_t sid = 0;
    Rect q;
    if (ResolveNameRef(n, sheet, &sid, &q, nullptr, core::CellPos{r, c}) && sid != sheet) add(static_cast<int32_t>(sid), q);
  }
  return out;
}

std::vector<std::pair<int32_t, Rect>> Document::OtherSheetDependents(uint32_t sheet, uint32_t r, uint32_t c) {
  std::vector<std::pair<int32_t, Rect>> out;
  deps_.QueryRect(sheet, Rect::Cell(r, c), [&](uint64_t key) {
    const uint32_t ks = static_cast<uint32_t>(key >> 48);
    if (ks == sheet || out.size() >= 1000) return;
    const std::pair<int32_t, Rect> x{static_cast<int32_t>(ks), Rect::Cell(static_cast<uint32_t>((key >> 16) & 0xFFFFFFFFull), static_cast<uint32_t>(key & 0xFFFF))};
    if (std::find(out.begin(), out.end(), x) == out.end()) out.push_back(x);  // lesson-ok: find-push at most 1,000
  });
  return out;
}

}  // namespace yc::engine
