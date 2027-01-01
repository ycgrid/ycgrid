// SPDX-License-Identifier: Apache-2.0
// document_data.cpp - data tools: Remove Duplicates, Text to Columns, outline (group rows / columns), moving cells,
// Evaluate Formula steps
#include "engine/document.h"
#include "core/i18n.h"

#include "engine/external.h"
#include "engine/tile_iter.h"
#include "formula/datetime.h"
#include "formula/numfmt.h"
#include "model/ref_texts.h"

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <optional>
#include <map>
#include <set>
#include <unordered_map>
#include <unordered_set>

namespace yc::engine {

using model::Sheet;

namespace {

// the hyperlinks of the rows Remove Duplicates keeps go up with them (the rows of `out`, in the order of `keep`)
void CarryKeptLinks(const ClipData& all, const std::vector<uint32_t>& keep, ClipData* out) {
  if (all.links.empty() || all.cols == 0) return;
  std::unordered_map<uint32_t, uint32_t> at;  // source row -> its row in out
  for (uint32_t p = 0; p < keep.size() && p < out->rows; ++p) at.emplace(keep[p], p);
  for (const auto& [idx, l] : all.links) {
    const auto it = at.find(static_cast<uint32_t>(idx / all.cols));
    if (it != at.end()) out->links.emplace_back(static_cast<size_t>(it->second) * all.cols + idx % all.cols, l);
  }
}

// a cell as a comparable key: Excel judges duplicates by the value shown (1.001 and 1.002 shown as "1.00" are the
// same; one date shown two ways is not), text case-insensitively; TRUE and the text "true" are one, while 1 and the
// text "1" or #N/A and the text "#N/A" are not (Excel 16, measured)
void ValueKey(const Value& v, std::string_view numfmt, std::string& k) {
  k += v.IsNumeric() ? 'n' : (v.IsString() || v.IsBool()) ? 's' : v.IsError() ? 'e' : '_';
  // in General the exact value counts, not the eleven characters shown nor 15 digits (10 and 10.0000000001 are two,
  // =0.1+0.2 and 0.3 too, =1/3 and 0.333333333333333 too: Excel 16, measured 2026-12-10, feature walks f3-3, f8-5)
  if (v.IsNumber() && (numfmt.empty() || numfmt == "General")) {
    char buf[40];
    std::snprintf(buf, sizeof buf, "%.17g", v.number() == 0 ? 0.0 : v.number());
    k += buf;
  }
  else if (!v.IsEmpty()) k += Lower(DisplayTextOf(v, numfmt));
  k += '\x1f';
}

// UTF-8 code points of s (for fixed-width splitting)
std::vector<std::string> CodePoints(const std::string& s) {
  std::vector<std::string> out;
  for (size_t i = 0; i < s.size();) {
    const unsigned char c = static_cast<unsigned char>(s[i]);
    const size_t n = c < 0x80 ? 1 : (c >> 5) == 6 ? 2 : (c >> 4) == 14 ? 3 : (c >> 3) == 30 ? 4 : 1;
    out.push_back(s.substr(i, n));
    i += n;
  }
  return out;
}

std::string Trim(const std::string& s) {
  const size_t a = s.find_first_not_of(' ');
  if (a == std::string::npos) return {};
  return s.substr(a, s.find_last_not_of(' ') - a + 1);
}

// a formula that calls one of the functions Excel reads as a total (anywhere in it: =IF(TRUE,SUM(B2:B5)) too)
bool CallsTotalFunction(const formula::Node& n) {
  if (n.kind == formula::NK::Func) {
    static const char* const kTotals[] = {"SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "SUBTOTAL", "AGGREGATE"};
    for (const char* f : kTotals) {
      if (n.str == f) return true;
    }
  }
  return std::any_of(n.kids.begin(), n.kids.end(), [](const formula::Node& k) { return CallsTotalFunction(k); });
}

}  // namespace

// ---- Remove Duplicates ----

uint32_t Document::RemoveDuplicates(uint32_t sheet, const Rect& rect_in, const std::vector<uint32_t>& cols, bool header) {
  // a protected sheet refuses it whatever cells are unlocked (Excel 16, measured 2026-11-28: B2:C3 with B:D unlocked
  // raises)
  if (Refuse(sheet, nullptr, Allow::Never)) return 0;
  const Sheet* s = S(sheet);
  if (!s || !s->has_used) return 0;
  // the range as given meets a table it isn't inside (whole column B through a table in A1:E6, C2:C9 past its last
  // row): refused (measured); cut to the used range first, B:B was B1:B6, inside the table
  if (RefuseTableOutsideList(sheet, Rect{rect_in.r0, rect_in.c0, std::min(rect_in.r1, s->row_limit - 1), std::min(rect_in.c1, core::kMaxCols - 1)})) return 0;
  Rect rect = rect_in;
  // any part of a table is the whole table's data, its header never compared (Excel 16, measured 2026-12-02: A2:A6, A3:B5 or one
  // cell of it, xlYes and xlNo alike)
  for (const auto& tb : *s->tables) {
    if (!tb.HasData() || !tb.range.Contains(rect_in)) continue;
    rect = tb.Data();
    header = false;
    break;
  }
  rect.r1 = std::min(rect.r1, s->used.r1);
  rect.c1 = std::min(rect.c1, s->used.c1);
  if (rect_in.r1 >= s->row_limit - 1 && rect.r0 <= rect.r1) {
    // whole columns: as far as their own cells go (Excel 16, measured 2026-12-02: empty merged cells below them in the used
    // range aren't in the way)
    uint32_t last = rect.r0;
    ForEachCellInTiles(s->values, rect, [&](uint32_t r, uint32_t, const model::ValueTile& t, uint32_t idx) {
      if (t.Occupied(idx)) last = std::max(last, r);
    });
    ForEachCellInTiles(s->meta, rect, [&](uint32_t r, uint32_t, const model::MetaTile& t, uint32_t idx) {
      if (t.formula[idx]) last = std::max(last, r);
    });
    rect.r1 = last;
  }
  if (RefuseTableOutsideList(sheet, rect)) return 0;
  const uint32_t first = rect.r0 + (header ? 1 : 0);
  if (first > rect.r1 || rect.c0 > rect.c1) return 0;
  {  // rows that hold nothing are no duplicates to remove: their formats stay (Excel 16, measured 2026-12-10, feature
     // walk f1-7: A1:E6 filled red and empty kept its red; every row was taken as a duplicate of the first)
    bool any = false;
    const Rect body{first, rect.c0, rect.r1, rect.c1};
    ForEachCellInTiles(s->values, body, [&](uint32_t, uint32_t, const model::ValueTile& t, uint32_t idx) { any = any || t.Occupied(idx); });
    ForEachCellInTiles(s->meta, body, [&](uint32_t, uint32_t, const model::MetaTile& t, uint32_t idx) { any = any || t.formula[idx] != 0; });
    if (!any) return 0;
  }
  // merged cells in the rows compared: refused as a sort is, unless all are of one size and inside them (measured: B2:C3
  // through B3:C4 merged, and A1's region holding it, raise). A merged header is no part of it, a header row that cuts
  // a merged cell is (Excel 16, measured 2026-12-07, macro_diff seed 503: A1:B1 merged over 1:6 with xlYes removes
  // the duplicates, 2x2 blocks over A1:B6 with xlYes raise)
  if (RefuseMergedSort(sheet, Rect{first, rect.c0, rect.r1, rect.c1})) return 0;
  // a last row with a total (a formula calling SUM, AVERAGE, COUNT, COUNTA, MAX, MIN, SUBTOTAL or AGGREGATE, whatever
  // it reads) is left out: it is neither compared nor moved, and the rows above close up under it. Rows above it with
  // such formulas are compared as any; PRODUCT, ROWS or =B2+B3 make no total (Excel 16, measured: dedupe_tot_ cases)
  if (rect.r1 > first && !TableAt(sheet, first, rect.c0)) {
    bool total = false;
    ForEachCellInTiles(s->meta, Rect{rect.r1, rect.c0, rect.r1, rect.c1}, [&](uint32_t, uint32_t, const model::MetaTile& t, uint32_t idx) {
      if (!total && t.formula[idx]) {
        const formula::CompiledFormula* f = Formula(t.formula[idx]);
        total = f && CallsTotalFunction(f->root);
      }
    });
    if (total) --rect.r1;
  }
  // an array entered with Ctrl+Shift+Enter over several rows among those compared: refused, the total row left out, and when
  // nothing would go too; one along a row moves with it (Excel 16, measured 2026-12-02)
  if (Refuse(sheet, &rect)) return 0;
  for (const auto& [key, sp] : *s->spills) {
    if (sp.cse && sp.rect.r0 != sp.rect.r1 && sp.rect.Intersects(Rect{first, rect.c0, rect.r1, rect.c1})) {
      RefuseArrayOperation(sheet, sp.rect, true);
      return 0;
    }
  }
  if (RefuseSpillRearrange(sheet, Rect{first, rect.c0, rect.r1, rect.c1})) return 0;
  // the columns that hold something in the rows compared: an empty cell's key is the same in every row, so only those
  // with values tell rows apart, and only those with values, formulas or formats of their own have cells to move up.
  // Over the whole sheet with a value in XFD1048576 every row was compared and copied across 16,384 columns (17
  // billion cells; scale_sweep: Remove Duplicates' OK never answered)
  // a column outside the list is refused (Excel 16, measured 2026-12-02: Columns=2 of one column); compared as empty, every
  // row but the first went
  for (uint32_t c : cols) {
    if (c < rect.c0 || c > rect.c1) return 0;
  }
  const Rect rows_rect{first, rect.c0, rect.r1, rect.c1};
  std::set<uint32_t> with_values;
  std::map<uint32_t, uint32_t> with_cells;  // column -> its last row that holds something
  auto note = [&](uint32_t r, uint32_t c) {
    auto [it, fresh] = with_cells.try_emplace(c, r);
    if (!fresh) it->second = std::max(it->second, r);
  };
  ForEachCellInTiles(s->values, rows_rect, [&](uint32_t r, uint32_t c, const model::ValueTile& t, uint32_t idx) {
    if (t.Occupied(idx)) with_values.insert(c), note(r, c);
  });
  ForEachCellInTiles(s->meta, rows_rect, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
    if (t.style[idx] || t.formula[idx]) note(r, c);
  });
  std::vector<uint32_t> keys;
  if (cols.empty()) keys.assign(with_values.begin(), with_values.end());
  for (uint32_t c : cols) {
    if (with_values.count(c)) keys.push_back(c);
  }
  // the rows with a value in a column compared; the others all have an empty row's key, and the first of them is kept.
  // A key made for every row of a list that ends at a cell left in the sheet's last row read 63 million cells
  std::vector<char> valued(rect.r1 - first + 1, 0);
  {
    std::vector<char> is_key(rect.Cols(), 0);
    for (uint32_t c : keys) is_key[c - rect.c0] = 1;
    ForEachCellInTiles(s->values, rows_rect, [](const model::ValueTile& t) { return t.count > 0; },
                       [&](uint32_t r, uint32_t c, const model::ValueTile& t, uint32_t idx) { valued[r - first] |= t.Occupied(idx) && is_key[c - rect.c0] ? 1 : 0; });
  }
  std::string empty_key;
  for (size_t i = 0; i < keys.size(); ++i) ValueKey(Value(), {}, empty_key);
  bool empty_met = false;
  std::unordered_set<std::string> seen;
  std::vector<uint32_t> keep;
  std::string k;
  for (uint32_t r = first; r <= rect.r1; ++r) {
    if (!valued[r - first]) {
      if (!empty_met && seen.insert(empty_key).second) keep.push_back(r - first);
      empty_met = true;
      continue;
    }
    k.clear();
    for (uint32_t c : keys) {
      if (c >= rect.c0 && c <= rect.c1) ValueKey(s->GetValue(r, c), wb_.styles->NumberFormat(wb_.styles->Get(s->GetStyle(r, c))), k);
    }
    if (seen.insert(k).second) keep.push_back(r - first);
  }
  const uint32_t total = rect.r1 - first + 1;
  const uint32_t removed = total - static_cast<uint32_t>(keep.size());
  if (removed == 0) return 0;
  // notes move with their rows as in a sort: the kept rows' up with them, the removed rows' after them in their order
  // (Excel 16, measured 2026-12-02: a note on a removed row 5 of six went to row 6; formats stay on their cells)
  std::vector<std::pair<uint64_t, model::CellNote>> notes_before;
  for (const auto& [key, n] : *s->notes) {
    if (rows_rect.Contains(static_cast<uint32_t>(key >> 16), static_cast<uint32_t>(key & 0xFFFF))) notes_before.emplace_back(key, n);
  }
  // live bindings go up with the rows kept, and a removed row's goes with it: left where it was, each kept row showed
  // the price of the symbol that had been there, and the cells cleared under the list went on ticking
  std::vector<std::pair<uint64_t, std::string>> live_before;
  for (const auto& [key, n] : *s->live) {
    if (rows_rect.Contains(static_cast<uint32_t>(key >> 16), static_cast<uint32_t>(key & 0xFFFF))) live_before.emplace_back(key, n);
  }
  auto move_live = [&] {
    if (live_before.empty()) return;
    std::vector<uint32_t> to(total, UINT32_MAX);  // a kept row's place after the removal, from `first`
    for (uint32_t p = 0; p < keep.size(); ++p) to[keep[p]] = p;
    auto& live = M(sheet)->live.mut();
    uint32_t c0 = UINT32_MAX, c1 = 0;
    for (const auto& [key, n] : live_before) {
      live.erase(key);
      c0 = std::min(c0, static_cast<uint32_t>(key & 0xFFFF));
      c1 = std::max(c1, static_cast<uint32_t>(key & 0xFFFF));
    }
    for (const auto& [key, n] : live_before) {
      const uint32_t p = to[static_cast<uint32_t>(key >> 16) - first];
      if (p != UINT32_MAX) live[(uint64_t{first + p} << 16) | (key & 0xFFFF)] = n;
    }
    NoteRegion(sheet, Rect{first, c0, rect.r1, c1});  // (a bound cell no price has reached yet is in no block moved)
  };
  // the conditional formats stay on their cells and lose the rows left at the bottom, as cells deleted up would (Excel
  // 16, measured 2026-12-10: a rule on B2:B6 is on B2:B5 after one row goes, a rule on the list's first row stays;
  // feature walk f1-24 moved them with the pasted cells: B6 alone, or none)
  const std::vector<model::CfRule> rules_before = *s->cond_formats;
  auto keep_rules = [&] {
    const Rect cleared{first + static_cast<uint32_t>(keep.size()), rect.c0, rect.r1, rect.c1};
    std::vector<model::CfRule> rules;
    for (model::CfRule rule : rules_before) {
      std::vector<Rect> ranges;
      for (const Rect& a : rule.ranges) {
        if (!a.Intersects(cleared)) {
          ranges.push_back(a);
          continue;
        }
        for (const Rect& part : SubtractRect(a, cleared)) ranges.push_back(part);
      }
      if (ranges.empty()) continue;
      rule.ranges = std::move(ranges);
      rules.push_back(std::move(rule));
    }
    if (rules != *S(sheet)->cond_formats) SetCondFormats(sheet, std::move(rules));
  };
  auto move_notes = [&] {
    if (notes_before.empty()) return;
    std::vector<uint32_t> to(total);  // a row's place after the removal, from `first`
    std::vector<bool> kept(total, false);
    for (uint32_t p = 0; p < keep.size(); ++p) to[keep[p]] = p, kept[keep[p]] = true;
    uint32_t next = static_cast<uint32_t>(keep.size());
    for (uint32_t i = 0; i < total; ++i) {
      if (!kept[i]) to[i] = next++;
    }
    auto& notes = M(sheet)->notes.mut();
    for (const auto& [key, n] : notes_before) notes.erase(key);
    for (const auto& [key, n] : notes_before) {
      const uint32_t r = first + to[static_cast<uint32_t>(key >> 16) - first];
      notes[(uint64_t{r} << 16) | (key & 0xFFFF)] = n;
    }
    NoteTouched();
    wb_.dirty = true;
  };
  // inside a table's data body whole table rows go: the table gets shorter and its totals row moves up, the cells under
  // it stay where they are (Excel 16, measured 2026-12-02: they moved up with it)
  const model::Table* t = TableAt(sheet, first, rect.c0);
  if (t && t->HasData() && t->Data().r0 <= first && rect.r1 <= t->Data().r1 && rect.c0 >= t->range.c0 && rect.c1 <= t->range.c1 && !keep.empty()) {
    const Rect body{first, t->range.c0, rect.r1, t->range.c1};
    const model::Table was = *t;
    for (const Rect& part : body.Count() > kMaxCopyCells ? CopyParts(*s, body) : std::vector<Rect>{body}) {
      const ClipData all = Copy(sheet, part);
      ClipData out;
      out.rows = static_cast<uint32_t>(keep.size());
      out.cols = all.cols;
      out.src_sheet = sheet;
      out.src = part;
      for (uint32_t i : keep) {
        for (uint32_t j = 0; j < all.cols; ++j) out.cells.push_back(all.cells[static_cast<size_t>(i) * all.cols + j]);
      }
      CarryKeptLinks(all, keep, &out);
      Paste(sheet, first, part.c0, out, PasteMode::All);
    }
    ClearAll(sheet, Rect{first + static_cast<uint32_t>(keep.size()), body.c0, rect.r1, body.c1}, kSrcUser);
    Rect nr = was.range;
    nr.r1 -= removed;
    ResizeTable(sheet, was.id, nr, nullptr);
    ClearAll(sheet, Rect{nr.r1 + 1, body.c0, was.range.r1, body.c1}, kSrcUser);
    // the rows the filter hid that the shorter table leaves are shown (Excel 16, measured 2026-12-18, macro_diff seed
    // 708: a table filtered to nothing over A1:E6 loses one row and shows row 6); they stayed hidden, filtered by nothing
    if (Sheet* ms = M(sheet)) {
      std::vector<uint32_t> shown;
      auto leave = [&](std::map<uint32_t, int32_t>& hidden) {
        for (auto it = hidden.upper_bound(nr.r1); it != hidden.end() && it->first <= was.range.r1;) {
          shown.push_back(it->first);
          it = hidden.erase(it);
        }
      };
      auto holds = [&](const std::map<uint32_t, int32_t>& hidden) {
        const auto it = hidden.upper_bound(nr.r1);
        return it != hidden.end() && it->first <= was.range.r1;
      };
      if (holds(ms->autofilter->hidden)) leave(ms->autofilter.mut().hidden);
      for (size_t i = 0; i < ms->tables->size(); ++i) {
        if ((*ms->tables)[i].id == was.id && holds((*ms->tables)[i].filter.hidden)) leave(ms->tables.mut()[i].filter.hidden);
      }
      if (!shown.empty()) {
        auto& d = ms->rows.mut();
        for (const uint32_t r : shown) d.Hide(r, false);
        NoteTouched();
        // (rows only, not a write to their cells)
        MarkRowsColsChanged(sheet, Rect{*std::min_element(shown.begin(), shown.end()), 0, *std::max_element(shown.begin(), shown.end()), core::kMaxCols - 1});
      }
    }
    keep_rules();
    move_notes();
    move_live();
    return removed;
  }
  // the unique rows move up inside the range (contents and formats); the rows left at the bottom are cleared. Each run
  // of columns that hold something moves; the others have nothing to move
  // ... as far down as the run holds something: the kept rows below it are empty there, and land on rows it clears
  // merged cells stay where they are while the values move up row by row, and those that reach the rows left at the
  // bottom come apart (Excel 16, measured 2026-12-07, macro_diff seeds 492 and 503: A1:C6 merged across leaves A1:C4
  // merged row by row; 2x2 blocks over A1:B6 keeping three rows leave A1:B2 merged and A3 holding the fifth row's value;
  // 3x2 blocks keeping three rows leave A1:B3 merged with the fourth row's value in A3). Moved a column at a time, the
  // runs cut them and they came apart
  std::vector<Rect> row_merges;
  for (const Rect& m : *s->merges) {
    if (rows_rect.Contains(m)) row_merges.push_back(m);
  }
  for (const Rect& m : row_merges) {
    for (uint32_t c = m.c0; c <= m.c1; ++c) note(m.r0, c);
  }
  struct Run {
    uint32_t c0, c1, last;
  };
  std::vector<Run> runs;
  for (const auto& [c, last] : with_cells) {
    if (!runs.empty() && runs.back().c1 + 1 == c) runs.back().c1 = c, runs.back().last = std::max(runs.back().last, last);
    else runs.push_back(Run{c, c, last});
  }
  // (a block at a time past what a copy holds: a list of a million rows and 25 columns was copied as nothing, cleared, and
  // nothing came back; feature walk f37-18)
  // the rows kept, as runs: a block's copy holds those alone unless they are scattered (a list that ends at a cell left in
  // the sheet's last row is a million rows, copied whole 4 million cells at a time)
  std::vector<std::pair<uint32_t, uint32_t>> kept;
  for (uint32_t i : keep) {
    if (!kept.empty() && kept.back().second + 1 == i) kept.back().second = i;
    else kept.emplace_back(i, i);
  }
  const bool by_rows = kept.size() <= 4096;
  std::vector<Rect> blocks;
  for (const auto& [c0, c1, last] : runs) {
    const Rect body{first, c0, std::min(last, rect.r1), c1};
    const uint64_t copied = by_rows ? uint64_t{keep.size()} * body.Cols() : body.Count();
    const std::vector<Rect> parts = copied > kMaxCopyCells ? CopyParts(*s, body, by_rows ? keep.size() : 0) : std::vector<Rect>{body};
    blocks.insert(blocks.end(), parts.begin(), parts.end());
  }
  for (const Rect& body : blocks) {
    ClipData out;
    if (by_rows) {
      std::vector<std::pair<uint32_t, uint32_t>> in;  // the kept rows the block reaches
      for (const auto& [a, b] : kept) {
        if (first + a > body.r1) break;
        in.emplace_back(a, std::min(b, body.r1 - first));
      }
      out = CopyRowRuns(*this, sheet, body, in);
      out.rich.clear();  // (as the copy of every row below: the fonts inside a text and a one-cell array don't move up)
      out.arrays.clear();
    } else {
      const ClipData all = Copy(sheet, body);
      out.cols = all.cols;
      out.src_sheet = sheet;
      out.src = body;
      for (uint32_t i : keep) {
        if (first + i > body.r1) break;
        for (uint32_t j = 0; j < all.cols; ++j) out.cells.push_back(all.cells[static_cast<size_t>(i) * all.cols + j]);
        ++out.rows;
      }
      CarryKeptLinks(all, keep, &out);
    }
    ClearAll(sheet, body, kSrcUser, false, /*to_lines=*/true);
    if (out.rows) Paste(sheet, first, body.c0, out, PasteMode::All);
  }
  if (!row_merges.empty()) {
    const uint32_t last_kept = first + static_cast<uint32_t>(keep.size()) - 1;
    NoteTouched();  // a part of the workbook changed directly: in the step, for Undo
    NoteFormat(sheet, rows_rect);
    auto& mm = M(sheet)->merges.mut();
    std::erase_if(mm, [&](const Rect& x) { return x.Intersects(rows_rect); });
    for (const Rect& m : row_merges) {
      if (m.r1 <= last_kept) mm.push_back(m);
    }
    wb_.dirty = true;
  }
  keep_rules();
  move_notes();
  move_live();
  // the sheet's AutoFilter over the list shrinks with it and filters the rows now there again (Excel 16, measured
  // 2026-12-10: x, y, x, z, x filtered on x keeps x, y, z, the filter's range A1:B4 with y and z hidden; the rows the
  // filter had hidden stayed hidden, one failing it showed: feature walks f8-4, f1-20). The filter's header row may be
  // the list's first row, read without a header (Header=xlNo over A1:D6 filtered from A1 leaves A1:D5; measured
  // 2026-12-15, macro_diff seed 612)
  if (removed) {
    const Sheet* fs = S(sheet);
    if (fs && fs->autofilter->on && fs->autofilter->range.r0 <= first && fs->autofilter->range.r1 >= rect.r1 &&
        fs->autofilter->range.c0 <= rect.c1 && rect.c0 <= fs->autofilter->range.c1) {
      NoteTouched();
      auto& af = M(sheet)->autofilter.mut();
      af.range.r1 = std::max(af.range.r0, af.range.r1 - std::min(removed, af.range.r1 - af.range.r0));
      ApplyAutoFilter(sheet);
    }
  }
  return removed;
}

// ---- Text to Columns ----

std::vector<std::string> SplitColumns(const std::string& text, const TextToColumnsOptions& o) {
  std::vector<std::string> parts;
  if (o.fixed) {
    const auto cps = CodePoints(text);
    std::vector<uint32_t> br = o.breaks;
    std::sort(br.begin(), br.end());
    br.erase(std::unique(br.begin(), br.end()), br.end());
    size_t start = 0;
    for (uint32_t b : br) {
      if (b <= start || b >= cps.size()) continue;
      std::string p;
      for (size_t i = start; i < b; ++i) p += cps[i];
      parts.push_back(Trim(p));
      start = b;
    }
    std::string p;
    for (size_t i = start; i < cps.size(); ++i) p += cps[i];
    parts.push_back(Trim(p));
    return parts;
  }
  // the Other delimiter is one character, a full-width or Chinese one too (its UTF-8 bytes): its first byte alone cut
  // the text inside a character (finder f27-9: a full-width comma left two broken bytes before each field)
  std::string other;
  if (!o.other.empty()) {
    const unsigned char b0 = static_cast<unsigned char>(o.other[0]);
    const size_t n = b0 >= 0xF0 ? 4 : b0 >= 0xE0 ? 3 : b0 >= 0xC0 ? 2 : 1;
    other = o.other.substr(0, std::min(n, o.other.size()));
  }
  // the delimiter's length at i, 0 when none starts there
  auto delim_at = [&](size_t i) -> size_t {
    const char ch = text[i];
    if ((o.tab && ch == '\t') || (o.semicolon && ch == ';') || (o.comma && ch == ',') || (o.space && ch == ' ')) return 1;
    if (!other.empty() && text.compare(i, other.size(), other) == 0) return other.size();
    return 0;
  };
  // Excel (measured): a qualifier opens a quoted field only as the field's first character; inside, a doubled one is
  // the character itself and a single one closes it, and the rest of the field follows unquoted ("a,b"c is a,bc); a
  // qualifier anywhere else is an ordinary character (ab"cd stays ab"cd, ' "a' too)
  std::string cur;
  bool quoted = false, last_delim = false, field_start = true;
  for (size_t i = 0; i < text.size(); ++i) {
    const char ch = text[i];
    if (o.qualifier && ch == o.qualifier && (quoted || field_start)) {
      if (!quoted) {
        quoted = true;
      } else if (i + 1 < text.size() && text[i + 1] == o.qualifier) {
        cur += ch;  // doubled qualifier inside a quoted field
        ++i;
      } else {
        quoted = false;
      }
      field_start = false;
      last_delim = false;
      continue;
    }
    if (const size_t dl = quoted ? 0 : delim_at(i); dl > 0) {
      i += dl - 1;
      if (o.consecutive && last_delim) continue;
      parts.push_back(cur);
      cur.clear();
      last_delim = true;
      field_start = true;
      continue;
    }
    cur += ch;
    last_delim = false;
    field_start = false;
  }
  parts.push_back(cur);
  return parts;
}

std::string TextToColumnsDate(const std::string& field_in, int type) {
  if (type < 3 || type > 8) return "";
  // a date with a time after it (2026/01/05 09:30): the date in the column's order, the time as typed (Excel 16,
  // measured 2026-12-10, feature walk f8-14: 46027.3958333333 in yyyy/m/d hh:mm; YCGrid left it text)
  std::string field = field_in, time;
  if (const size_t sp = field_in.find(' '); sp != std::string::npos && field_in.find(':', sp) != std::string::npos) {
    field = field_in.substr(0, sp);
    time = Trim(field_in.substr(sp + 1));
    const formula::InputParse tp = formula::ParseInput(time);
    if (!tp.value.IsNumeric() || tp.value.AsDouble() < 0 || tp.value.AsDouble() >= 1) return "";
  }
  // three numbers separated by anything else (1/2/2026, 2026-01-02, 2.1.26), or one run of 6 or 8 digits
  std::vector<std::string> nums;
  std::string cur;
  for (char ch : field) {
    if (ch >= '0' && ch <= '9') {
      cur += ch;
    } else if (!cur.empty()) {
      nums.push_back(cur);
      cur.clear();
    }
  }
  if (!cur.empty()) nums.push_back(cur);
  // where the year, the month and the day are in the order (Excel's xlMDYFormat ... xlYDMFormat)
  static const char* kOrder[6] = {"MDY", "DMY", "YMD", "MYD", "DYM", "YDM"};
  const char* order = kOrder[type - 3];
  int yi = 0, mi = 0, di = 0;
  for (int k = 0; k < 3; ++k) {
    if (order[k] == 'Y') yi = k;
    if (order[k] == 'M') mi = k;
    if (order[k] == 'D') di = k;
  }
  if (nums.size() == 1 && (nums[0].size() == 8 || nums[0].size() == 6)) {
    const std::string d = nums[0];
    const size_t ylen = d.size() == 8 ? 4 : 2;
    nums.clear();
    size_t at = 0;
    for (int k = 0; k < 3; ++k) {
      const size_t len = order[k] == 'Y' ? ylen : 2;
      nums.push_back(d.substr(at, len));
      at += len;
    }
  }
  if (nums.size() != 3) return "";
  for (const auto& n : nums) {
    if (n.size() > 4) return "";
  }
  // a date written year first (2026-01-05, 2026/1/5) is read year, month, day under any order: a CSV's ISO dates in a
  // column marked MDY or DMY (Excel 16, measured 2026-12-10; feature walks f3-17, f8-14 left them text)
  if (nums[0].size() == 4 && yi != 0 && std::string_view(field).find_first_not_of("0123456789") != std::string_view::npos) {
    yi = 0, mi = 1, di = 2;
  }
  int64_t y = std::stoll(nums[static_cast<size_t>(yi)]);
  const int64_t m = std::stoll(nums[static_cast<size_t>(mi)]), d = std::stoll(nums[static_cast<size_t>(di)]);
  if (nums[static_cast<size_t>(yi)].size() <= 2) y += y < 30 ? 2000 : 1900;  // two-digit years, as Excel reads them
  static const int kDays[12] = {31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31};
  if (y < 1900 || y > 9999 || m < 1 || m > 12 || d < 1 || d > kDays[m - 1]) return "";
  if (m == 2 && d == 29 && !((y % 4 == 0 && y % 100 != 0) || y % 400 == 0)) return "";
  char buf[16];
  std::snprintf(buf, sizeof(buf), "%04lld-%02lld-%02lld", static_cast<long long>(y), static_cast<long long>(m), static_cast<long long>(d));
  return time.empty() ? std::string(buf) : std::string(buf) + " " + time;
}

namespace {

// Text to Columns > Advanced: a number written with other separators or a trailing minus, as the usual "1234.5"
std::string TextToColumnsNumber(const std::string& field, const TextToColumnsOptions& o) {
  const char dec = o.decimal ? o.decimal : '.', th = o.thousands ? o.thousands : ',';
  std::string t = Trim(field);
  bool minus = false;
  if (o.trailing_minus && t.size() > 1 && t.back() == '-') {
    minus = true;
    t.pop_back();
  }
  if (!minus && dec == '.' && th == ',') return field;  // the usual reading
  // written again with the usual separators, so the typing that reads it gives a number with a thousands separator its
  // #,##0 format and a percent its own (Excel 16, measured 2026-12-12: 1.234,56 with "," / "." is 1,234.56 in #,##0.00,
  // 12,5% is 0.125 in 0.00%; finder f19-14 left them General and the percent text). Thousands separators stand between
  // groups of three digits, the first of one to three: 0,25- and 12,34- stay text (they read -25 and -1234)
  std::string out;
  bool digit = false, decimals = false, grouped = false, percent = false;
  int run = 0;  // digits since the last separator
  for (size_t i = 0; i < t.size(); ++i) {
    const char ch = t[i];
    if (percent) return "'" + field;  // (the % ends it)
    if (ch >= '0' && ch <= '9') {
      out += ch;
      digit = true;
      ++run;
    } else if (ch == th && th != dec) {
      // a thousands separator after the decimal one isn't a number: the text as it is (Excel 16, measured 2026-12-10,
      // feature walk f8-15: 1,234.5 with "," for decimals and "." for thousands stays text; it read 1.2345)
      if (decimals) return "'" + field;
      if (grouped ? run != 3 : (run < 1 || run > 3)) return "'" + field;
      grouped = true;
      run = 0;
      out += ',';
    } else if (ch == dec) {
      if (decimals) return "'" + field;
      if (grouped && run != 3) return "'" + field;
      decimals = true;
      out += '.';
    } else if ((ch == '-' || ch == '+') && i == 0 && !minus) {
      out += ch;
    } else if (ch == '%' && digit) {
      percent = true;
      out += '%';
    } else {
      return field;  // not a number: as it is
    }
  }
  if (!digit) return field;
  if (grouped && !decimals && run != 3) return "'" + field;
  return minus ? "-" + out : out;
}

}  // namespace

uint32_t Document::TextToColumns(uint32_t sheet, const Rect& src_in, uint32_t dest_r, uint32_t dest_c, const TextToColumnsOptions& o) {
  if (RefuseReadOnly(sheet)) return 0;
  // a protected sheet refuses it whole, unlocked cells or not (Excel 16, measured 2026-12-12, finder f26-7: split into
  // the unlocked cells, the column's text was lost at the first locked one)
  if (Refuse(sheet, nullptr, Allow::Never)) return 0;
  const Sheet* s = S(sheet);
  if (!s || !s->has_used) return 0;
  Rect src = src_in;
  src.c1 = src.c0;  // one column, like Excel
  // only the rows of the used range are read, from its first row, and written from the destination: over A1:A4 with
  // A1 blank and nothing else in row 1, A2:A4's fields go into rows 1:3 and A4 keeps its text (Excel 16, measured
  // 2026-12-09, data_diff seed 931: with a value in H1 they stay in their rows)
  src.r0 = std::max(src.r0, s->used.r0);
  src.r1 = std::min(src.r1, s->used.r1);
  if (src.r0 > src.r1) return 0;
  struct Row {
    std::vector<std::string> parts;
    bool text = false;
    Value value;
  };
  std::vector<Row> rows;
  for (uint32_t r = src.r0; r <= src.r1; ++r) {
    Row row;
    const Value& v = s->GetValue(r, src.c0);
    if (s->GetFormula(r, src.c0)) {
      // a formula is split as its text, and one whose text holds no delimiter stays as it is (Excel 16, measured
      // 2026-12-10, feature walk f9-38: =B2&C3 split at commas kept; ="p,q" is ="p | q"; YCGrid wrote its value)
      std::vector<std::string> parts = SplitColumns(GetFormulaA1(sheet, r, src.c0), o);
      if (parts.size() > 1) {
        row.text = true;
        row.parts = std::move(parts);
      } else {
        row.value = v;
      }
    } else if (v.IsString()) {
      row.text = true;
      row.parts = SplitColumns(std::string(v.str()), o);
    } else if (v.IsNumeric() && !s->GetFormula(r, src.c0)) {
      // a number is split as the formula bar shows it, not as the cell does (Excel 16, measured: 20240115 at fixed
      // widths 4, 2 gives 2024 | 1 | 15; 12.5 at "." 12 | 5; 1,234 in #,##0 by commas stays 1234, $5 by $ stays 5:
      // feature walks f3-8, f1-35 cut every number over 999 in two)
      const auto& st = *wb_.styles;
      row.text = true;
      row.parts = SplitColumns(InputTextOf(v, st.NumberFormat(st.Get(s->GetStyle(r, src.c0)))), o);
    } else {
      row.value = v;  // blanks, logical values and formulas stay as they are
    }
    rows.push_back(std::move(row));
  }
  // the block the text goes into is as wide as the row with the most fields (empty ones at its end don't count): a row
  // with fewer fields gets the rest of the block emptied (Excel 16, measured: 1;2;3 split at commas beside a,b,c,d,e
  // clears what was in its row's D; ,lead,,trail, with consecutive commas as one is three fields wide)
  uint32_t width = 1;
  for (const Row& row : rows) {
    if (!row.text) continue;
    uint32_t n = 0, filled = 0;
    for (size_t j = 0; j < row.parts.size(); ++j) {
      if (j < o.types.size() && o.types[j] == 9) continue;
      ++n;
      if (!row.parts[j].empty()) filled = n;
    }
    width = std::max(width, filled);
  }
  width = std::min<uint32_t>(width, core::kMaxCols - std::min<uint32_t>(dest_c, core::kMaxCols));
  if (!rows.empty() && !(dest_r == src.r0 && dest_c == src.c0) && RefuseIntoSpill(sheet, Rect{dest_r, dest_c, dest_r + static_cast<uint32_t>(rows.size()) - 1, dest_c + width - 1})) return 0;
  for (uint32_t i = 0; i < rows.size(); ++i) {
    const uint32_t r = dest_r + i;
    if (!rows[i].text) {
      if (!(r == src.r0 + i && dest_c == src.c0)) SetValue(sheet, r, dest_c, rows[i].value);
      continue;
    }
    uint32_t col = dest_c;
    for (size_t j = 0; j < rows[i].parts.size(); ++j) {
      const int type = j < o.types.size() ? o.types[j] : 1;
      if (type == 9) continue;  // skip this column
      if (col >= core::kMaxCols || col >= dest_c + width) break;  // (only empty fields lie past the block)
      const std::string& p = rows[i].parts[j];
      if (p.empty()) {
        ClearContents(sheet, Rect::Cell(r, col));
      } else if (type == 2) {
        SetValue(sheet, r, col, Value::String(p));  // a Text column
        // a Text column's cells are formatted as Text, as Excel's (and so what is typed there later stays text)
        ModifyStyle(sheet, Rect::Cell(r, col), [&](model::Style& x) { x.numfmt = wb_.styles.mut().InternString("@"); });
      } else if (p[0] == '=') {
        // a General field that is a formula becomes one (Excel: =1+1 gives 2, =D5*2 refers to D5); one that isn't
        // (=SUM(1 cut at a comma) stays text
        std::string why;
        if (p.size() < 2 || !SetFormula(sheet, r, col, std::string_view(p).substr(1), &why)) SetValue(sheet, r, col, Value::String(p));
      } else if (type == 10) {
        // xlEMDFormat: a date in Taiwan's era years, year / month / day (115/01/05 is 2026/1/5, 99/12/31 2010/12/31; any
        // separator, no such day stays text), shown in the era's form (Excel 16, measured 2026-12-12; finder f19-15 left
        // them text)
        std::vector<int64_t> n;
        std::string digits;
        bool ok = true;
        for (const char ch : p + "/") {
          if (ch >= '0' && ch <= '9') {
            digits += ch;
          } else if (!digits.empty()) {
            if (digits.size() > 4) ok = false;
            n.push_back(ok ? std::stoll(digits) : 0);
            digits.clear();
          }
        }
        const int64_t y = n.size() == 3 ? n[0] + 1911 : 0;
        if (ok && n.size() == 3 && n[1] >= 1 && n[1] <= 12 && n[2] >= 1 && y <= 9999 && n[2] <= formula::DaysInMonth(static_cast<int>(y), static_cast<int>(n[1]))) {
          SetValue(sheet, r, col, Value::Number(formula::DateSerial(y, n[1], n[2])));
          ModifyStyle(sheet, Rect::Cell(r, col), [&](model::Style& x) { x.numfmt = wb_.styles.mut().InternString("[$-404]e/m/d"); });
        } else {
          SetValue(sheet, r, col, Value::String(p));
        }
      } else if (type >= 3 && type <= 8) {
        // Date (MDY, DMY...): the field's numbers in that order; a field that isn't such a date stays text, as in Excel
        const std::string iso = TextToColumnsDate(p, type);
        if (iso.empty()) SetValue(sheet, r, col, Value::String(p));
        else SetInput(sheet, r, col, iso);
      } else if (p[0] == '\'') {
        SetValue(sheet, r, col, Value::String(p));  // an apostrophe is part of the text here ('5 stays '5: Excel 16, measured)
      } else {
        SetInput(sheet, r, col, TextToColumnsNumber(p, o));  // General: numbers and dates are recognized
      }
      ++col;
    }
    if (width > 0 && col <= dest_c + width - 1) ClearContents(sheet, Rect{r, col, r, dest_c + width - 1});
  }
  return width;
}

// ---- Outline (group rows / columns) ----

void Document::GroupOutline(uint32_t sheet, bool rows, uint32_t a, uint32_t b_in, bool group) {
  if (Refuse(sheet, nullptr, Allow::Never)) return;
  Sheet* s = M(sheet);
  // a whole column's end marker (0xFFFFFFFF) set four billion levels and took the memory
  const uint32_t b = std::min<uint32_t>(b_in, rows ? s ? s->row_limit - 1 : 0 : core::kMaxCols - 1);
  if (!s || a > b) return;
  // nothing grouped there to ungroup: no step (Excel 16, measured by keys 2026-12-04: Alt+Shift+Left on a row without
  // an outline changes nothing, and Ctrl+Z after it takes back the typing before; key_diff seed 7903)
  if (!group) {
    const model::DimIndex& cur = rows ? *s->rows : *s->cols;
    bool any = false;
    for (uint64_t i = a; i <= b && !any; ++i) any = cur.Level(static_cast<int64_t>(i)) > 0;
    if (!any) return;
  }
  NoteTouched();
  if (group) {  // the records the group gives its lines, and a row group the row under it (Sheet::outline_last_row)
    if (rows) s->outline_last_row = std::max<int64_t>(s->outline_last_row, std::min<int64_t>(int64_t{b} + 1, int64_t{s->row_limit} - 1));
    else s->outline_last_col = std::max<int64_t>(s->outline_last_col, b);
  }
  auto& d = rows ? s->rows.mut() : s->cols.mut();
  for (uint64_t i = a; i <= b; ++i) {
    const int l = d.Level(static_cast<int64_t>(i));
    if (group) {
      d.SetLevel(static_cast<int64_t>(i), std::min(l + 1, model::DimIndex::kMaxOutline));
    } else if (l > 0) {
      // a hidden row that leaves its last group stays hidden (Excel 16, measured: Alt+Shift+Left and Range.Ungroup
      // over collapsed rows); Clear Outline shows them
      d.SetLevel(static_cast<int64_t>(i), l - 1);
    }
  }
  // lines hidden by hand, then grouped, make a closed group under a summary line that shows (Excel 16, measured
  // 2026-12-12: ShowDetail reads False, finder f36-3); lines hidden after the grouping leave its state alone
  // (tests/data/excel_lines.json's outline cases), so the flag is decided here, not read from what is hidden
  if (group) {
    uint32_t ga, gb;
    const int lv = d.Level(a);
    if (lv > 0 && OutlineBlock(sheet, rows, a, lv, &ga, &gb)) {
      const int64_t sum = SummaryLine(sheet, rows, ga, gb);
      bool all = sum >= 0 && d.Level(sum) == lv - 1 && !d.IsHidden(sum);
      for (uint64_t i = ga; i <= gb && all; ++i) all = d.IsHidden(static_cast<int64_t>(i));
      if (all) d.SetCollapsed(sum, true);
    }
  }
  changes_.push_back(CellChange{sheet, rows ? Rect{a, 0, b, core::kMaxCols - 1} : Rect{0, a, core::kRowEnd, b}, kSrcUser});
  wb_.dirty = true;
}

void Document::SetIgnoreErrors(uint32_t sheet, const Rect& rect, bool ignore) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  auto& v = s->ignored_errors.mut();
  // what was there for these cells goes; ignoring adds the rectangle back
  std::vector<Rect> kept;
  for (const Rect& a : v) {
    if (!a.Intersects(rect)) {
      kept.push_back(a);
      continue;
    }
    // the parts of a outside rect stay (up to four bands)
    if (a.r0 < rect.r0) kept.push_back(Rect{a.r0, a.c0, rect.r0 - 1, a.c1});
    if (a.r1 > rect.r1) kept.push_back(Rect{rect.r1 + 1, a.c0, a.r1, a.c1});
    const uint32_t r0 = std::max(a.r0, rect.r0), r1 = std::min(a.r1, rect.r1);
    if (a.c0 < rect.c0) kept.push_back(Rect{r0, a.c0, r1, rect.c0 - 1});
    if (a.c1 > rect.c1) kept.push_back(Rect{r0, rect.c1 + 1, r1, a.c1});
  }
  if (ignore) kept.push_back(rect);
  v = std::move(kept);
  changes_.push_back(CellChange{sheet, rect, kSrcUser});
  wb_.dirty = true;
}

void Document::SetOutlineSettings(uint32_t sheet, bool summary_below, bool summary_right, bool automatic_styles) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  if (s->outline_below == summary_below && s->outline_right == summary_right && s->outline_styles == automatic_styles) return;
  NoteTouched();
  s->outline_below = summary_below;
  s->outline_right = summary_right;
  s->outline_styles = automatic_styles;
  changes_.push_back(CellChange{sheet, Rect{0, 0, core::kRowEnd, core::kMaxCols - 1}, kSrcUser});
  wb_.dirty = true;
}

int Document::AutoOutline(uint32_t sheet, const Rect& area_in) {
  if (RefuseReadOnly(sheet)) return 0;
  const Sheet* s = S(sheet);
  if (!s || !s->has_used) return 0;
  Rect area = area_in;
  area.r1 = std::min(area.r1, s->used.r1);
  area.c1 = std::min(area.c1, s->used.c1);
  if (area.r0 > area.r1 || area.c0 > area.c1) return 0;
  // Excel's Auto Outline (measured): a formula that refers to two or more cells above it in its column (left of it in
  // its row), with only blank cells between them and it, makes the rows (columns) from the first of them to the one
  // before it a group; a referenced cell that is itself such a total brings its group in (=SUM(A3,A6) over the totals
  // of rows 1-2 and 4-5 groups rows 1-6, nesting the two). One cell (=A3*2) or a value in between makes no group
  // The summaries are below (right of) their details or above (left of) them, whichever the first such total in
  // reading order is, and only that side's totals group then; the side becomes the sheet's Summary rows below /
  // columns to the right (Excel 16, measured 2026-11-28: =SUM(B2:B3) in B1 groups rows 2:3 and sets xlAbove, a total
  // below it after that one is left out; =SUM(B3:B4) in B1 over a blank B2 groups 2:4)
  std::set<std::pair<uint32_t, uint32_t>> row_groups, col_groups;
  auto blank = [&](uint32_t r, uint32_t c) { return !s->GetFormula(r, c) && s->GetValue(r, c).IsEmpty(); };
  std::vector<formula::ResolvedRef> refs;
  // the formula cells only, in reading order (a total takes in the groups of the totals found before it): asking every
  // cell of the whole sheet took 12 s (scale_sweep)
  std::vector<std::pair<uint32_t, uint32_t>> formula_cells;
  ForEachCellInTiles(s->meta, area, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
    if (t.formula[idx]) formula_cells.emplace_back(r, c);
  });
  std::sort(formula_cells.begin(), formula_cells.end());
  // the details a formula adds up along one axis on one side (after: they come after it, above / left summaries):
  // false when it isn't such a total there; otherwise the first and last line it reads
  auto details = [&](uint32_t r, uint32_t c, bool by_rows, bool after, uint32_t* first, uint32_t* last) {
    const formula::CompiledFormula* f = Formula(s->GetFormula(r, c));
    if (!f) return false;
    refs.clear();
    formula::CollectRefs(f->root, core::CellPos{r, c}, &refs);
    if (refs.empty()) return false;
    uint64_t cells = 0;
    *first = UINT32_MAX;
    *last = 0;
    for (const auto& ref : refs) {
      const Rect& x = ref.rect;
      const bool own = ref.sheet < 0 || ref.sheet == static_cast<int32_t>(sheet);
      if (!own) return false;
      if (by_rows ? (x.c0 != c || x.c1 != c || (after ? x.r0 <= r : x.r1 >= r)) : (x.r0 != r || x.r1 != r || (after ? x.c0 <= c : x.c1 >= c))) return false;
      cells += by_rows ? x.Rows() : x.Cols();
      *first = std::min(*first, by_rows ? x.r0 : x.c0);
      *last = std::max(*last, by_rows ? x.r1 : x.c1);
    }
    if (cells < 2) return false;
    const uint32_t at = by_rows ? r : c;
    const uint32_t from = after ? at + 1 : *last + 1, to = after ? *first : at;  // only blanks between it and them
    for (uint32_t k = from; k < to; ++k) {
      if (!(by_rows ? blank(k, c) : blank(r, k))) return false;
    }
    return true;
  };
  // the side of each axis: the first total in reading order (a formula is a row total before a column total)
  int side_rows = -1, side_cols = -1;  // 0: below / right, 1: above / left
  for (const auto& [r, c] : formula_cells) {
    if (side_rows >= 0 && side_cols >= 0) break;
    uint32_t f0, f1;
    for (const bool by_rows : {true, false}) {
      int& side = by_rows ? side_rows : side_cols;
      bool found = false;
      for (const bool after : {false, true}) {
        if (!details(r, c, by_rows, after, &f0, &f1)) continue;
        if (side < 0) side = after ? 1 : 0;
        found = true;
        break;
      }
      if (found) break;
    }
  }
  for (const bool by_rows : {true, false}) {
    const int side = by_rows ? side_rows : side_cols;
    if (side < 0) continue;
    const bool after = side == 1;
    // a total that reads another total takes in that one's group: the totals below (right) are met in reading order,
    // those above (left) from the end, so the inner ones are found first
    std::map<std::pair<uint32_t, uint32_t>, uint32_t> ends;  // a total's (line, place) -> its group's far end
    auto& groups = by_rows ? row_groups : col_groups;
    auto visit = [&](uint32_t r, uint32_t c) {
      uint32_t first, last;
      // a formula that is a row total isn't a column total too
      if (!by_rows && (details(r, c, true, false, &first, &last) || details(r, c, true, true, &first, &last))) return;
      if (!details(r, c, by_rows, after, &first, &last)) return;
      const uint32_t at = by_rows ? r : c, line = by_rows ? c : r;
      uint32_t end = after ? last : first;
      for (auto it = ends.lower_bound({line, first}); it != ends.end() && it->first.first == line && it->first.second <= last; ++it) {
        end = after ? std::max(end, it->second) : std::min(end, it->second);
      }
      ends[{line, at}] = end;
      groups.insert(after ? std::make_pair(at + 1, end) : std::make_pair(end, at - 1));
    };
    if (after) {
      for (auto it = formula_cells.rbegin(); it != formula_cells.rend(); ++it) visit(it->first, it->second);
    } else {
      for (const auto& [r, c] : formula_cells) visit(r, c);
    }
  }
  if (row_groups.empty() && col_groups.empty()) return 0;
  ClearOutline(sheet, true);
  ClearOutline(sheet, false);
  for (const auto& [a, b] : row_groups) GroupOutline(sheet, true, a, b, true);
  for (const auto& [a, b] : col_groups) GroupOutline(sheet, false, a, b, true);
  if (const Sheet* now = S(sheet)) {
    SetOutlineSettings(sheet, row_groups.empty() ? now->outline_below : side_rows == 0, col_groups.empty() ? now->outline_right : side_cols == 0,
                       now->outline_styles);
  }
  return static_cast<int>(row_groups.size() + col_groups.size());
}

void Document::ClearOutline(uint32_t sheet, bool rows, uint32_t a, uint32_t b) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  auto& d = rows ? s->rows.mut() : s->cols.mut();
  std::vector<int64_t> idx;
  for (auto it = d.Levels().lower_bound(a); it != d.Levels().end() && it->first <= b; ++it) idx.push_back(it->first);
  for (int64_t i : idx) {
    if (d.IsHidden(i)) d.Hide(i, false);
    d.SetLevel(i, 0);
  }
  if (!d.Collapsed().empty()) {  // the groups go, and so does what was collapsed of them (a summary line beside them too)
    std::set<int64_t> keep;
    for (const int64_t i : d.Collapsed()) {
      if (i + 1 < int64_t{a} || i > int64_t{b} + 1) keep.insert(i);
    }
    d.LoadCollapsed(std::move(keep));
  }
  changes_.push_back(CellChange{sheet, Rect{0, 0, core::kRowEnd, core::kMaxCols - 1}, kSrcUser});
  wb_.dirty = true;
}

void Document::ShowOutlineLevel(uint32_t sheet, bool rows, int level) {
  if (RefuseReadOnly(sheet)) return;
  outline_toggle_ = true;
  struct Off {
    bool* f;
    ~Off() { *f = false; }
  } off{&outline_toggle_};
  const Sheet* s = S(sheet);
  if (!s) return;
  // a group at that level already hidden whole, and ending at the edge of the one around it, keeps what it was
  std::set<uint32_t> shut_before;
  // (the group around it, found once for all the groups in it: looked for again for each, a long list's 3,000 subtotals
  // went through its whole outline 3,000 times)
  uint32_t oa = 1, ob = 0;
  ForEachOutlineGroup(sheet, rows, level, 0, UINT32_MAX - 1, [&](uint32_t a, uint32_t b, int64_t) {
    if (level < 2) return;
    if ((a < oa || a > ob) && !OutlineBlock(sheet, rows, a, level - 1, &oa, &ob)) {
      oa = 1, ob = 0;
      return;
    }
    if ((rows ? s->outline_below : s->outline_right) ? oa != a : ob != b) return;
    const auto& d = rows ? *s->rows : *s->cols;
    for (uint64_t i = a; i <= b; ++i) {
      if (!d.IsHidden(static_cast<int64_t>(i))) return;
    }
    shut_before.insert(a);
  });
  std::vector<std::pair<int64_t, bool>> todo;
  for (const auto& [i, l] : (rows ? *s->rows : *s->cols).Levels()) todo.emplace_back(i, l >= level);
  HideLineRuns(sheet, rows, todo);
  // the groups the level button closes are collapsed, those of the levels it shows are not, and those inside the closed
  // ones keep what they were: after the button for level 2, a subtotal's group stays closed when the grand total's is
  // closed and opened again; after level 1 it opens with it (Excel 16, measured 2026-11-28 and 2026-12-02)
  std::vector<int64_t> closed, opened;
  for (int k = 1; k <= level; ++k) {
    ForEachOutlineGroup(sheet, rows, k, 0, UINT32_MAX - 1, [&](uint32_t a, uint32_t b, int64_t at) {
      if (at < 0) return;
      if (k < level) opened.push_back(at);
      else if (!shut_before.count(a)) closed.push_back(at);
      (void)b;
    });
  }
  {
    const auto& d = rows ? *S(sheet)->rows : *S(sheet)->cols;
    std::set<int64_t> now = d.Collapsed();
    for (const int64_t i : opened) now.erase(i);
    for (const int64_t i : closed) now.insert(i);
    if (now == d.Collapsed()) return;
    NoteTouched();
    (rows ? M(sheet)->rows.mut() : M(sheet)->cols.mut()).LoadCollapsed(std::move(now));
  }
  wb_.dirty = true;
}

// the groups at `level` that meet lines [from, to], each with its summary line: the line beside it that is one level out
// (-1: none; a line beside a deeper group sums up its outermost level only)
void Document::ForEachOutlineGroup(uint32_t sheet, bool rows, int level, uint32_t from, uint32_t to,
                                   const std::function<void(uint32_t, uint32_t, int64_t)>& fn) const {
  const Sheet* s = S(sheet);
  if (!s) return;
  const auto& d = rows ? *s->rows : *s->cols;
  const auto& lv = d.Levels();
  for (auto it = lv.lower_bound(from); it != lv.end() && it->first <= int64_t{to};) {
    uint32_t a, b;
    if (it->second < level || !OutlineBlock(sheet, rows, static_cast<uint32_t>(it->first), level, &a, &b)) {
      ++it;
      continue;
    }
    const int64_t at = SummaryLine(sheet, rows, a, b);
    fn(a, b, at >= 0 && d.Level(at) == level - 1 ? at : -1);
    it = lv.upper_bound(b);
  }
}

bool Document::OutlineGroupClosed(uint32_t sheet, bool rows, const OutlineGroup& g) const {
  const Sheet* s = S(sheet);
  if (!s || g.summary < 0) return false;
  const auto& d = rows ? *s->rows : *s->cols;
  if (!d.IsCollapsed(g.summary)) return false;
  for (uint64_t i = g.a; i <= g.b; ++i) {
    if (!d.IsHidden(static_cast<int64_t>(i))) return false;
  }
  return true;
}

bool Document::OutlineGroupAt(uint32_t sheet, bool rows, uint32_t index, bool hide, OutlineGroup* out) const {
  const Sheet* s = S(sheet);
  if (!s) return false;
  const auto& d = rows ? *s->rows : *s->cols;
  const bool after = rows ? s->outline_below : s->outline_right;
  const int own = d.Level(index);
  const int64_t beside = after ? int64_t{index} - 1 : int64_t{index} + 1;
  auto find = [&](uint32_t at, int level) {  // the group of `at` at that level, or the next one out with a summary line
    for (; level >= 1; --level) {
      uint32_t a, b;
      if (!OutlineBlock(sheet, rows, at, level, &a, &b)) continue;
      const int64_t sum = SummaryLine(sheet, rows, a, b);
      if (sum >= 0 && d.Level(sum) != level - 1) continue;
      *out = OutlineGroup{a, b, level, sum, false};
      out->closed = OutlineGroupClosed(sheet, rows, *out);
      return true;
    }
    return false;
  };
  const bool summary = beside >= 0 && d.Level(beside) > own;
  if (!(summary ? find(static_cast<uint32_t>(beside), own + 1) : find(index, own))) return false;
  if (hide && summary && out->closed && out->summary == int64_t{index} && own > 0) return find(index, own);
  return true;
}

void Document::NoteOutlineHidden(uint32_t sheet, bool rows, uint32_t a, uint32_t b, bool hidden) {
  if (outline_toggle_) return;
  const Sheet* s = S(sheet);
  if (!s) return;
  const auto& d = rows ? *s->rows : *s->cols;
  const int deepest = d.MaxLevel();
  if (deepest == 0) return;
  std::set<int64_t> now = d.Collapsed();
  std::vector<std::pair<uint32_t, uint32_t>> shut;  // groups hidden whole: those inside them keep what they were
  for (int k = 1; k <= deepest; ++k) {
    std::vector<std::pair<uint32_t, uint32_t>> found;
    ForEachOutlineGroup(sheet, rows, k, a, b, [&](uint32_t ga, uint32_t gb, int64_t at) {
      if (at < 0) return;
      if (!hidden) {
        now.erase(at);
        return;
      }
      for (const auto& [x, y] : shut) {
        if (x <= ga && gb <= y) return;
      }
      for (uint64_t i = ga; i <= gb; ++i) {
        if (!d.IsHidden(static_cast<int64_t>(i))) return;
      }
      now.insert(at);
      found.emplace_back(ga, gb);
    });
    shut.insert(shut.end(), found.begin(), found.end());
  }
  if (now == d.Collapsed()) return;
  NoteTouched();
  (rows ? M(sheet)->rows.mut() : M(sheet)->cols.mut()).LoadCollapsed(std::move(now));
}

// the summary line of the group over lines [a, b]: below it (right of it) or above it (left), as the sheet's outline
// settings say; -1 off the sheet
int64_t Document::SummaryLine(uint32_t sheet, bool rows, int64_t a, int64_t b) const {
  const Sheet* s = S(sheet);
  if (!s) return -1;
  const bool after = rows ? s->outline_below : s->outline_right;
  const int64_t at = after ? b + 1 : a - 1;
  const int64_t limit = rows ? int64_t{s->row_limit} : int64_t{core::kMaxCols};
  return at >= 0 && at < limit ? at : -1;
}

// consecutive lines given the same choice are hidden or shown in one call: a line at a time, the million rows of a
// whole sheet's group took 8 s to show
void Document::HideLineRuns(uint32_t sheet, bool rows, const std::vector<std::pair<int64_t, bool>>& lines) {
  if (lines.empty()) return;
  hide_marks_ = rows ? 1 : 0;  // what reads hidden rows is asked once, for all of them (HideRows)
  uint32_t lo = UINT32_MAX, hi = 0;
  // the runs of rows that follow each other with one choice go together (HideRowRuns), in the order they came
  std::vector<std::pair<uint32_t, uint32_t>> together;
  bool choice = false;
  const auto flush = [&] {
    if (!together.empty()) HideRowRuns(sheet, std::move(together), choice);
    together.clear();
  };
  for (size_t k = 0; k < lines.size();) {
    size_t e = k;
    while (e + 1 < lines.size() && lines[e + 1].first == lines[e].first + 1 && lines[e + 1].second == lines[k].second) ++e;
    const auto a = static_cast<uint32_t>(lines[k].first), b = static_cast<uint32_t>(lines[e].first);
    if (rows) {
      // (a run before the last one of the batch would be sorted behind it: such runs go as they came)
      if (!together.empty() && (choice != lines[k].second || a <= together.back().second)) flush();
      choice = lines[k].second;
      together.emplace_back(a, b);
    } else {
      HideCols(sheet, a, b, lines[k].second);
    }
    lo = std::min(lo, a), hi = std::max(hi, b);
    k = e + 1;
  }
  flush();
  const bool hid = hide_marks_ == 2;  // (none on a sheet that refuses it)
  hide_marks_ = 0;
  if (const Sheet* s = S(sheet); hid && s && lo < s->row_limit) MarkRowsColsChanged(sheet, Rect{lo, 0, std::min(hi, s->row_limit - 1), core::kMaxCols - 1});
}

bool Document::OutlineBlock(uint32_t sheet, bool rows, uint32_t index, int level, uint32_t* a, uint32_t* b) const {
  const Sheet* s = S(sheet);
  if (!s) return false;
  const auto& d = rows ? *s->rows : *s->cols;
  if (d.Level(index) < level) return false;
  if (level <= 0) {  // every line is at level 0 or deeper
    *a = 0;
    *b = (rows ? s->row_limit : core::kMaxCols) - 1;
    return true;
  }
  // walked along the levels kept (consecutive keys), not a lookup a line: a million rows grouped took 2 s on a debug build
  const auto& lv = d.Levels();
  auto it = lv.find(index);
  uint32_t lo = index, hi = index;
  for (auto bk = it; bk != lv.begin();) {
    --bk;
    if (bk->first != int64_t{lo} - 1 || bk->second < level) break;
    --lo;
  }
  for (auto f = std::next(it); f != lv.end() && f->first == int64_t{hi} + 1 && f->second >= level; ++f) ++hi;
  *a = lo;
  *b = hi;
  return true;
}

void Document::SetGroupCollapsed(uint32_t sheet, bool rows, uint32_t index, int level, bool collapse) {
  if (RefuseReadOnly(sheet)) return;
  outline_toggle_ = true;
  struct Off {
    bool* f;
    ~Off() { *f = false; }
  } off{&outline_toggle_};
  uint32_t a, b;
  if (!OutlineBlock(sheet, rows, index, level, &a, &b)) return;
  // the group's summary line keeps whether a person collapsed it (Excel's collapsed flag)
  auto mark = [&](int64_t at, bool on) {
    if (at < 0) return;
    const auto& d = rows ? *S(sheet)->rows : *S(sheet)->cols;
    if (d.IsCollapsed(at) == on) return;
    NoteTouched();
    (rows ? M(sheet)->rows.mut() : M(sheet)->cols.mut()).SetCollapsed(at, on);
    wb_.dirty = true;
  };
  // the group's own summary line: the line beside it one level out (a line beside a deeper group is another one's)
  auto own_summary = [&](uint32_t ga, uint32_t gb, int lv) {
    const int64_t at = SummaryLine(sheet, rows, ga, gb);
    return at >= 0 && (rows ? *S(sheet)->rows : *S(sheet)->cols).Level(at) == lv - 1 ? at : int64_t{-1};
  };
  if (collapse) {
    // as hiding its lines by hand: inside a group that is closed already, the group's own state stays, and one around it
    // that is hidden whole now is the one closed (Excel 16, measured 2026-12-02)
    if (rows) HideRows(sheet, a, b, true);
    else HideCols(sheet, a, b, true);
    outline_toggle_ = false;
    NoteOutlineHidden(sheet, rows, a, b, true);
    return;
  }
  // expanding shows the lines of this level and every inner group but those a person collapsed, which stay closed
  // (Excel 16, measured 2026-11-28: a subtotal's group closed by its own button stays closed when the grand total's
  // opens; one hidden only with the grand total's opens with it)
  const auto& d = rows ? *S(sheet)->rows : *S(sheet)->cols;
  std::vector<std::pair<int64_t, bool>> show;
  // the lines of [lo, hi] at level k and deeper, skipping the inner groups whose summary is collapsed
  std::vector<std::tuple<int64_t, int64_t, int>> todo{{a, b, level}};
  while (!todo.empty()) {
    const auto [lo, hi, k] = todo.back();
    todo.pop_back();
    int64_t run0 = -1, prev = -2;
    auto end_run = [&] {
      if (run0 < 0) return;
      const int64_t at = own_summary(static_cast<uint32_t>(run0), static_cast<uint32_t>(prev), k + 1);
      if (at < 0 || !d.IsCollapsed(at)) todo.emplace_back(run0, prev, k + 1);
      run0 = -1;
    };
    for (auto it = d.Levels().lower_bound(lo); it != d.Levels().end() && it->first <= hi; ++it) {
      const int64_t i = it->first;
      if (it->second <= k || i != prev + 1) end_run();
      if (it->second == k) show.emplace_back(i, false);
      else if (it->second > k && run0 < 0) run0 = i;
      prev = i;
    }
    end_run();
  }
  std::sort(show.begin(), show.end());
  mark(own_summary(a, b, level), false);
  // the groups around it are not closed any more
  for (int k = level - 1; k >= 1; --k) {
    uint32_t oa, ob;
    if (OutlineBlock(sheet, rows, a, k, &oa, &ob)) mark(own_summary(oa, ob, k), false);
  }
  HideLineRuns(sheet, rows, show);
}

// ---- Moving cells (drag and drop, cut and paste) ----

namespace {

// A block of cells as references and moves see it, rows (index 0) and columns (1): whole rows / columns reach kEnd
struct Box {
  int64_t lo[2], hi[2];
};
constexpr int64_t kEnd = int64_t{1} << 40;

bool Meets(const Box& a, const Box& b) {
  return a.lo[0] <= b.hi[0] && b.lo[0] <= a.hi[0] && a.lo[1] <= b.hi[1] && b.lo[1] <= a.hi[1];
}
bool Within(const Box& a, const Box& b) {
  return a.lo[0] >= b.lo[0] && a.hi[0] <= b.hi[0] && a.lo[1] >= b.lo[1] && a.hi[1] <= b.hi[1];
}
bool Empty(const Box& a) { return a.lo[0] > a.hi[0] || a.lo[1] > a.hi[1]; }

// the bounding box of the cells of a that are not in b
Box Minus(Box a, const Box& b) {
  if (!Meets(a, b)) return a;
  for (int x = 0; x < 2; ++x) {
    const int y = 1 - x;
    if (b.lo[y] > a.lo[y] || b.hi[y] < a.hi[y]) continue;  // b leaves some of a's extent across
    if (b.lo[x] <= a.lo[x] && b.hi[x] >= a.hi[x]) {
      a.lo[x] = 1;
      a.hi[x] = 0;
      return a;
    }
    if (b.lo[x] <= a.lo[x]) a.lo[x] = b.hi[x] + 1;
    else if (b.hi[x] >= a.hi[x]) a.hi[x] = b.lo[x] - 1;
  }
  return a;
}

// a move of the cells `s` (on src_sheet) to `d` (s + off, on dst_sheet)
struct MoveSpec {
  uint32_t src_sheet, dst_sheet;
  Box s, d;
  int64_t off[2];
};

bool Has(const Box& a, int64_t r, int64_t c) { return a.lo[0] <= r && r <= a.hi[0] && a.lo[1] <= c && c <= a.hi[1]; }

// What MoveEdges makes of a range
enum class EdgeMove { kKeep, kChanged, kRef };

// How a range not wholly in the moved cells changes, as in Excel 16 (measured: 13,617 cuts over one column, over B2:D5,
// over C2:C11 and over random ranges, tests/unit/excel_measured_moves.inc). r is changed when kChanged is returned;
// on_src / on_dst: the range is on that sheet; dim_ok[k]: the range has its own extent along k (not whole rows / columns).
// - The moved cells hold a whole edge of it (all its columns of its first or last rows, or all its rows of its first
//   or last columns):
//   - moved along it, it becomes the bounding box of that edge where it went and what stays of it, the cells written
//     over at the stay's far end left out (B2 of B2:B5 cut to B3 gives B3:B5, B4 of B2:B4 cut to B9 gives B2:B9); all
//     of what stays when the cells written over leave nothing of it or only its middle (C1:C3 cut to C4 makes C2:C5
//     into C4:C6, C2 cut to C4 makes it C3:C5), except that cells from beyond the edge landing inside what stays leave
//     only the part past them (C1:C2 cut to C4 makes C2:C11 into C5:C11). Moved to beyond its other edge with the
//     cells it lands on all outside it (B2 to B7), it keeps its cells. This holds where it lies wholly in the cells
//     written over (C1:C4 cut to C2 makes C2:C5 into C3:C5, not #REF!).
//   - moved across (diagonally) onto cells covering its far edge, it is the moved part where it went (C4:D6 cut to B1
//     makes C2:C5 into B1:B2); moved straight sideways, or diagonally elsewhere, it keeps its cells.
//   - moved to another sheet it loses that edge (B2 gone: B3:B5).
// - The moved cells hold one corner of it: moved straight it keeps its cells (no cells written over leave it), and
//   moved diagonally onto cells covering all of it it is #REF!. Diagonally onto cells that span all of it one way (y)
//   and reach its far edge the other way (x), it reaches along y from the moved corner, where it went, to the opposite
//   corner, and along x the moved part (its top left or bottom right corner moved: A1:C3 cut to C5 makes B2:D5 into
//   C5:D6) or what the cells written over leave of it past that edge (its top right or bottom left: C2:E4 cut to B4
//   makes B2:D5 into B2:C3). Elsewhere it keeps its cells.
// - Otherwise cells written over at its edge by a block that reaches past that edge leave it (B2:B3 cut to B4 makes
//   B5:B9 into B6:B9); cells written over inside it don't change it (B5 cut to B4 leaves B2:B4).
EdgeMove MoveEdges(Box& r, const bool dim_ok[2], bool on_src, bool on_dst, const MoveSpec& mv) {
  Box stay = r;
  auto moved_part = [&] {
    Box m;
    for (int k = 0; k < 2; ++k) {
      m.lo[k] = std::max(r.lo[k], mv.s.lo[k]) + mv.off[k];
      m.hi[k] = std::min(r.hi[k], mv.s.hi[k]) + mv.off[k];
    }
    return m;
  };
  if (on_src && Meets(r, mv.s)) {
    for (int x = 0; x < 2; ++x) {
      const int y = 1 - x;
      if (!dim_ok[x] || mv.s.lo[y] > r.lo[y] || mv.s.hi[y] < r.hi[y]) continue;  // not a whole edge along x
      const bool low = mv.s.lo[x] <= r.lo[x] && mv.s.hi[x] < r.hi[x];
      const bool high = mv.s.lo[x] > r.lo[x] && mv.s.hi[x] >= r.hi[x];
      if (!low && !high) continue;  // the middle of it
      if (low) stay.lo[x] = mv.s.hi[x] + 1;
      else stay.hi[x] = mv.s.lo[x] - 1;
      if (mv.src_sheet != mv.dst_sheet) {
        r = stay;
        return EdgeMove::kChanged;
      }
      if (mv.off[y] != 0) {  // moved sideways: the moved part when it went across onto cells covering its far edge
        const int64_t far = low ? r.hi[x] : r.lo[x];
        if (mv.off[x] == 0 || mv.d.lo[y] > r.lo[y] || mv.d.hi[y] < r.hi[y] || far < mv.d.lo[x] || far > mv.d.hi[x]) return EdgeMove::kKeep;
        r = moved_part();
        return EdgeMove::kChanged;
      }
      if (low ? mv.d.lo[x] > r.hi[x] : mv.d.hi[x] < r.lo[x]) return EdgeMove::kKeep;  // past its other edge
      Box moved = moved_part();
      Box left = Minus(stay, mv.d);
      const bool same = left.lo[0] == stay.lo[0] && left.hi[0] == stay.hi[0] && left.lo[1] == stay.lo[1] && left.hi[1] == stay.hi[1];
      if (Empty(left) || same) {
        left = stay;  // nothing of it left, or only its middle written over: all of it
        // unless cells from beyond its moved edge land inside what stays: then only the part past them stays
        const bool across = mv.d.lo[y] <= stay.lo[y] && mv.d.hi[y] >= stay.hi[y];
        const bool within = stay.lo[x] < mv.d.lo[x] && mv.d.hi[x] < stay.hi[x];
        const bool beyond = low ? mv.s.lo[x] < r.lo[x] : mv.s.hi[x] > r.hi[x];
        if (across && within && beyond) {
          if (low) left.lo[x] = mv.d.hi[x] + 1;
          else left.hi[x] = mv.d.lo[x] - 1;
        }
      }
      if (!Empty(left)) {
        for (int k = 0; k < 2; ++k) {
          moved.lo[k] = std::min(moved.lo[k], left.lo[k]);
          moved.hi[k] = std::max(moved.hi[k], left.hi[k]);
        }
      }
      r = moved;
      return EdgeMove::kChanged;
    }
    // the moved cells hold one corner of it, not a whole edge
    const bool tl = Has(mv.s, r.lo[0], r.lo[1]), br = Has(mv.s, r.hi[0], r.hi[1]);
    const bool tr = Has(mv.s, r.lo[0], r.hi[1]), bl = Has(mv.s, r.hi[0], r.lo[1]);
    if (dim_ok[0] && dim_ok[1] && on_dst && (tl || br || tr || bl)) {
      if (Within(r, mv.d)) return EdgeMove::kRef;
      if (mv.off[0] == 0 || mv.off[1] == 0 || !Meets(r, mv.d)) return EdgeMove::kKeep;
      const Box moved = moved_part();
      for (int x = 0; x < 2; ++x) {
        const int y = 1 - x;
        if (mv.d.lo[y] > r.lo[y] || mv.d.hi[y] < r.hi[y]) continue;  // the cells written over don't span it across
        int64_t edge;  // its far edge along x from the corner moved
        if (tl || br) edge = tl ? r.hi[x] : r.lo[x];
        else if (x == 0) edge = tr ? r.hi[0] : r.lo[0];
        else edge = tr ? r.lo[1] : r.hi[1];
        if (edge < mv.d.lo[x] || edge > mv.d.hi[x]) continue;
        // across (y) it reaches from the moved corner, where it went, to the opposite one
        int64_t corner[2], opp[2];
        if (tl || br) {
          corner[0] = tl ? r.lo[0] : r.hi[0];
          corner[1] = tl ? r.lo[1] : r.hi[1];
        } else {
          corner[0] = tr ? r.lo[0] : r.hi[0];
          corner[1] = tr ? r.hi[1] : r.lo[1];
        }
        opp[0] = corner[0] == r.lo[0] ? r.hi[0] : r.lo[0];
        opp[1] = corner[1] == r.lo[1] ? r.hi[1] : r.lo[1];
        Box out;
        out.lo[y] = std::min(corner[y] + mv.off[y], opp[y]);
        out.hi[y] = std::max(corner[y] + mv.off[y], opp[y]);
        if (tl || br) {  // along x: the moved part
          out.lo[x] = moved.lo[x];
          out.hi[x] = moved.hi[x];
        } else {  // along x: what the cells written over leave of it past that edge
          out.lo[x] = r.lo[x];
          out.hi[x] = r.hi[x];
          if (mv.d.lo[x] < r.lo[x] && mv.d.hi[x] < r.hi[x]) out.lo[x] = mv.d.hi[x] + 1;
          else if (mv.d.hi[x] > r.hi[x] && mv.d.lo[x] > r.lo[x]) out.hi[x] = mv.d.lo[x] - 1;
        }
        r = out;
        return EdgeMove::kChanged;
      }
      return EdgeMove::kKeep;
    }
  }
  if (!on_dst || !Meets(r, mv.d)) return EdgeMove::kKeep;
  bool trimmed = false;
  for (int x = 0; x < 2; ++x) {
    const int y = 1 - x;
    if (!dim_ok[x] || mv.d.lo[y] > r.lo[y] || mv.d.hi[y] < r.hi[y]) continue;
    if (mv.d.lo[x] < r.lo[x] && r.lo[x] <= mv.d.hi[x] && mv.d.hi[x] < r.hi[x]) {
      stay.lo[x] = std::max(stay.lo[x], mv.d.hi[x] + 1);
      trimmed = true;
    } else if (r.lo[x] < mv.d.lo[x] && mv.d.lo[x] <= r.hi[x] && r.hi[x] < mv.d.hi[x]) {
      stay.hi[x] = std::min(stay.hi[x], mv.d.lo[x] - 1);
      trimmed = true;
    }
  }
  if (!trimmed) return EdgeMove::kKeep;
  r = stay;
  return EdgeMove::kChanged;
}

// re-encode the references of a formula that moves from (old sheet, old origin) to (new sheet, new origin): references
// into the moved cells follow them, those wholly in the cells written over are #REF!, ranges whose edge moves or is
// written over change as MoveEdges says; all others keep pointing at the same cells. only_absolute: references with
// a relative part are left as they are (a rule or a name read from cells that didn't move points from each of them)
// keep_implicit: a reference without a sheet to cells that don't move keeps it, and reads the sheet it is on now (a
// rule cut to another sheet: Excel 16 keeps its =$C$1:$C$2, measured 2026-12-10, feature walk f9-42)
bool RebaseRefs(formula::Node& root, uint32_t old_sheet, uint32_t new_sheet, core::CellPos old_o, core::CellPos new_o, const MoveSpec& mv,
                bool only_absolute = false, bool keep_implicit = false) {
  bool changed = false;
  formula::ForEachRef(root, [&](formula::RefSpec& ref) {
    if (!ref.HasCells()) return;
    if (only_absolute && !(ref.r0.abs && ref.c0.abs && (!ref.is_range || (ref.r1.abs && ref.c1.abs)))) return;
    const int32_t target_sheet = ref.TargetSheet(static_cast<int32_t>(old_sheet));
    const formula::RefCoord* lo_c[2] = {&ref.r0, &ref.c0};
    const formula::RefCoord* hi_c[2] = {ref.is_range ? &ref.r1 : &ref.r0, ref.is_range ? &ref.c1 : &ref.c0};
    const int64_t origin_old[2] = {old_o.row, old_o.col}, origin_new[2] = {new_o.row, new_o.col};
    const bool whole[2] = {ref.whole_cols, ref.whole_rows};  // the dimension it spans whole
    Box b;
    bool swapped[2];
    for (int k = 0; k < 2; ++k) {
      const int64_t a = lo_c[k]->Resolve(origin_old[k]), z = hi_c[k]->Resolve(origin_old[k]);
      swapped[k] = a > z;
      b.lo[k] = whole[k] ? 0 : std::min(a, z);
      b.hi[k] = whole[k] ? kEnd : std::max(a, z);
    }
    const bool plain = ref.sheet2 < 0;  // 3-D references don't follow one sheet's cells
    const bool on_src = plain && target_sheet == static_cast<int32_t>(mv.src_sheet);
    const bool on_dst = plain && target_sheet == static_cast<int32_t>(mv.dst_sheet);
    const bool inside = on_src && Within(b, mv.s);
    // a range whose edge or corner moves or is written over changes as MoveEdges says
    EdgeMove edges = EdgeMove::kKeep;
    if (!inside && ref.is_range && !ref.spill && (on_src || on_dst)) {
      // a range over every row (column) is the whole column (row) to a move: A$1:A1048576 keeps its edges when A1 is
      // cut to A4 (Excel 16, measured 2026-12-04, macro_diff seed 443); its start followed to A$2
      const bool full[2] = {b.lo[0] == 0 && b.hi[0] == int64_t{core::kDefaultRows} - 1, b.lo[1] == 0 && b.hi[1] == int64_t{core::kMaxCols} - 1};
      const bool dim_ok[2] = {!whole[0] && !full[0], !whole[1] && !full[1]};
      edges = MoveEdges(b, dim_ok, on_src, on_dst, mv);
    }
    // cells the move writes over are gone: a reference to them (not to the moved cells) is #REF!, as in Excel, unless
    // an edge of the range moved
    if (edges == EdgeMove::kRef || (!inside && edges == EdgeMove::kKeep && on_dst && Within(b, mv.d))) {
      ref.bad = true;
      changed = true;
      return;
    }
    int32_t new_target = target_sheet;
    if (inside) {
      for (int k = 0; k < 2; ++k) {
        b.lo[k] += mv.off[k];
        b.hi[k] += mv.off[k];
      }
      new_target = static_cast<int32_t>(mv.dst_sheet);
    }
    auto enc = [&](formula::RefCoord& rc, int64_t abs_v, int64_t origin) {
      const int64_t v = rc.abs ? abs_v : abs_v - origin;
      if (v != rc.v) {
        rc.v = v;
        changed = true;
      }
    };
    formula::RefCoord* lo_m[2] = {&ref.r0, &ref.c0};
    formula::RefCoord* hi_m[2] = {&ref.r1, &ref.c1};
    for (int k = 0; k < 2; ++k) {
      if (whole[k]) continue;  // 1:3 keeps reaching every column
      if (!ref.is_range) {
        enc(*lo_m[k], b.lo[k], origin_new[k]);
        continue;
      }
      enc(*lo_m[k], swapped[k] ? b.hi[k] : b.lo[k], origin_new[k]);
      enc(*hi_m[k], swapped[k] ? b.lo[k] : b.hi[k], origin_new[k]);
    }
    const int32_t want = (ref.sheet < 0 && (new_target == static_cast<int32_t>(new_sheet) || (keep_implicit && !inside))) ? -1 : new_target;
    if (want != ref.sheet) {
      ref.sheet = want;
      changed = true;
    }
  });
  return changed;
}

}  // namespace

// Insert Copied / Cut Cells is several writes: every part is asked before the first, or a refused insertion in a
// filtered list let the cut cells be moved over the rows there and their old place closed up, a row of data lost under
// the refusal's message (feature walk f10-16, a Shift+drag of a row in an AutoFilter list)
bool Document::InsertClipAt(uint32_t sheet, int what, const Rect& dest, uint32_t src_sheet, const Rect& src, bool cut, const ClipData& clip) {
  const uint32_t n_rows = static_cast<uint32_t>(src.Rows()), n_cols = static_cast<uint32_t>(src.Cols());
  if (what == 1 ? RefuseRowsCols(sheet, true, true, dest.r0, n_rows)
      : what == 2 ? RefuseRowsCols(sheet, false, true, dest.c0, n_cols)
                  : RefuseInsertCells(sheet, dest, what == 3)) {
    return false;
  }
  if (cut && (what == 1 ? RefuseRowsCols(src_sheet, true, false, src.r0, n_rows)
              : what == 2 ? RefuseRowsCols(src_sheet, false, false, src.c0, n_cols)
                          : RefuseDeleteCells(src_sheet, src, what == 3))) {
    return false;
  }
  Rect from = src;  // where the source is after the insert
  const bool same = src_sheet == sheet;
  if (what == 1) {
    InsertRows(sheet, dest.r0, n_rows);
    if (same && from.r0 >= dest.r0) from.r0 += n_rows, from.r1 += n_rows;
  } else if (what == 2) {
    InsertCols(sheet, dest.c0, n_cols);
    if (same && from.c0 >= dest.c0) from.c0 += n_cols, from.c1 += n_cols;
  } else {
    if (!InsertCells(sheet, dest, what == 3)) return false;
    if (same && what == 3 && from.c0 >= dest.c0 && from.c1 <= dest.c1 && from.r0 >= dest.r0) from.r0 += n_rows, from.r1 += n_rows;
    if (same && what == 4 && from.r0 >= dest.r0 && from.r1 <= dest.r1 && from.c0 >= dest.c0) from.c0 += n_cols, from.c1 += n_cols;
  }
  if (!cut) {
    Paste(sheet, dest.r0, dest.c0, clip);
    return true;
  }
  MoveCells(src_sheet, from, sheet, dest.r0, dest.c0);
  // the cut cells' old place closes up (Excel moves them: no empty row / column is left behind)
  if (what == 1) DeleteRows(src_sheet, from.r0, n_rows);
  else if (what == 2) DeleteCols(src_sheet, from.c0, n_cols);
  else DeleteCells(src_sheet, from, what == 3);
  return true;
}

bool Document::MoveCells(uint32_t src_sheet, const Rect& src_in, uint32_t dst_sheet, uint32_t dr, uint32_t dc) {
  if (!S(src_sheet)) return false;
  // whole columns (rows open-ended, as Python's D:D sends them) end at the sheet's last row
  Rect src = src_in;
  if (src.r1 >= S(src_sheet)->row_limit) src.r1 = S(src_sheet)->row_limit - 1;
  if (src.r0 > src.r1) return false;
  if (Refuse(src_sheet, &src)) return false;
  {
    const Rect want{dr, dc, static_cast<uint32_t>(dr + src.Rows() - 1), static_cast<uint32_t>(dc + src.Cols() - 1)};
    if (Refuse(dst_sheet, &want)) return false;
  }
  if (!S(src_sheet) || !S(dst_sheet)) return false;
  if (uint64_t{dr} + src.Rows() > core::kMaxRows || uint64_t{dc} + src.Cols() > core::kMaxCols) return false;
  const int64_t drow = int64_t{dr} - src.r0, dcol = int64_t{dc} - src.c0;
  if (drow == 0 && dcol == 0 && src_sheet == dst_sheet) return true;
  const Rect dst{dr, dc, static_cast<uint32_t>(dr + src.Rows() - 1), static_cast<uint32_t>(dc + src.Cols() - 1)};
  // the sizes of whole rows (columns) cut, taken before anything moves (set at the end)
  ClipLines line_sizes[2];
  if (src_in.c0 == 0 && src_in.c1 >= core::kMaxCols - 1) line_sizes[0] = LinesOf(src_sheet, true, src.r0, std::min(src.r1, S(src_sheet)->row_limit - 1));
  if (src_in.r0 == 0 && src.r1 >= S(src_sheet)->row_limit - 1) line_sizes[1] = LinesOf(src_sheet, false, src.c0, src.c1);
  // an array entered over several cells doesn't land in a table, as it can't be entered there: its value became a
  // header's text, and a calculation on open made it a number again (doc_fuzz seed 99007204). A table cut with it
  // goes along and isn't in the way.
  for (const auto& [k, sp] : *S(src_sheet)->spills) {
    if (!sp.cse || sp.rect.IsCell() || !src.Contains(sp.rect)) continue;
    const Rect to{static_cast<uint32_t>(sp.rect.r0 + drow), static_cast<uint32_t>(sp.rect.c0 + dcol), static_cast<uint32_t>(sp.rect.r1 + drow),
                  static_cast<uint32_t>(sp.rect.c1 + dcol)};
    for (const auto& t : *S(dst_sheet)->tables) {
      if (src_sheet == dst_sheet && src.Contains(t.range)) continue;
      if (!t.range.Intersects(to)) continue;
      CountBlock(BlockReason::Array);
      block_sheet_ = dst_sheet;
      block_cells_ = to;
      block_range_ = -1;
      block_python_ = python_call;
      block_pivot_ = block_table_ = block_param_ = block_read_only_ = block_off_sheet_ = block_merge_size_ = block_table_shift_ = false;
      return false;
    }
  }
  // cells cut from part of a table and from around it don't go into a table (Excel 16, measured 2026-12-10, feature walk
  // f8-37: C6:F7 from a table's last row and the cells below and beside it, cut to B6, raises; to B9 they move)
  {
    const bool straddles = std::any_of(S(src_sheet)->tables->begin(), S(src_sheet)->tables->end(), [&](const model::Table& t) {
      return t.range.Intersects(src) && !t.range.Contains(src) && !src.Contains(t.range);
    });
    const bool into = straddles && std::any_of(S(dst_sheet)->tables->begin(), S(dst_sheet)->tables->end(), [&](const model::Table& t) {
      return t.range.Intersects(dst) && !(src_sheet == dst_sheet && src.Contains(t.range));
    });
    if (into) {
      CountBlock(BlockReason::TableShift);
      block_sheet_ = dst_sheet;
      block_cells_ = dst;
      block_range_ = -1;
      block_python_ = python_call;
      block_pivot_ = block_table_ = block_param_ = block_read_only_ = block_off_sheet_ = block_merge_size_ = false;
      block_table_shift_ = true;
      block_filter_shift_ = false;
      return false;
    }
  }
  // the move as references see it: cut whole columns (rows) reach the end of a whole column's (row's) reference
  MoveSpec mv{src_sheet, dst_sheet, {}, {}, {drow, dcol}};
  {
    const bool all_rows = src.r0 == 0 && uint64_t{src.r1} + 1 >= S(src_sheet)->row_limit;
    const bool all_cols = src.c0 == 0 && uint64_t{src.c1} + 1 >= core::kMaxCols;
    mv.s = Box{{src.r0, src.c0}, {all_rows ? kEnd : int64_t{src.r1}, all_cols ? kEnd : int64_t{src.c1}}};
    mv.d = Box{{dst.r0, dst.c0}, {all_rows ? kEnd : int64_t{dst.r1}, all_cols ? kEnd : int64_t{dst.c1}}};
  }
  // undo puts back the two rectangles and every formula the move rewrote; spilled arrays on the sheets (cleared and
  // spilled again) change more than that: then the whole version goes back
  {
    auto has = [&](uint32_t id) {
      const Sheet* s = S(id);
      return s && !s->spills->empty();
    };
    if (has(src_sheet) || has(dst_sheet) || CutHoldsTable(src_sheet, src)) NoteStructural();
  }
  NoteRegion(src_sheet, src);
  NoteRegion(dst_sheet, dst);
  ClearSheetSpills(src_sheet);
  if (dst_sheet != src_sheet) ClearSheetSpills(dst_sheet);
  EnsureRowLimit(dst_sheet, dst.r1);

  // 1. the new definition of every formula
  struct Fix {
    uint32_t sheet, r, c, id;
  };
  std::vector<Fix> fixes;
  std::vector<std::tuple<uint32_t, uint32_t, uint32_t, uint32_t>> all;  // sheet, r, c, id
  for (const auto& sc : wb_.sheets) {
    const Sheet& sh = sc.get();
    sh.meta.ForEach([&](uint32_t rt, uint32_t ct, const model::MetaTile& t) {
      if (t.formula_count == 0) return;
      for (uint32_t idx = 0; idx < model::kTileCells; ++idx) {
        if (t.formula[idx]) all.emplace_back(sh.id, rt * model::kTileRows + idx % model::kTileRows, ct * model::kTileCols + idx / model::kTileRows, t.formula[idx]);
      }
    });
  }
  for (const auto& [fs, r, c, id] : all) {
    const bool moved = fs == src_sheet && src.Contains(r, c);
    if (!moved && fs == dst_sheet && dst.Contains(r, c)) continue;  // overwritten by the move
    const formula::CompiledFormula* f = Formula(id);
    if (!f) continue;
    formula::Node copy = f->root;
    const core::CellPos old_o{r, c};
    const core::CellPos new_o = moved ? core::CellPos{static_cast<uint32_t>(r + drow), static_cast<uint32_t>(c + dcol)} : old_o;
    const uint32_t new_sheet = moved ? dst_sheet : fs;
    const bool changed = RebaseRefs(copy, fs, new_sheet, old_o, new_o, mv);
    if (!changed && !moved) continue;
    if (!moved) NoteRegion(new_sheet, Rect::Cell(new_o.row, new_o.col));  // a formula elsewhere pointing at the cells
    fixes.push_back(Fix{new_sheet, new_o.row, new_o.col, changed ? InternFormula(std::move(copy)) : id});
  }

  // 1b. what reads the cells as text follows them too, as in Excel: defined names and chart series (their fixed
  // references) at once; conditional formats and data validation move with the cells, the rules of the cells written
  // over go, and every rule's formulas follow the moved cells (worked out from the rules as they are, set after the
  // cells are cleared). Left alone, a cut and paste left the names and charts on the emptied cells, the formats'
  // rules behind, and dropped the validation.
  constexpr uint32_t kNoSheet = 0xFFFFFFFFu;  // a global name's references without a sheet: never the moved cells
  // text read at parse_at; references resolved at old_o (sheet ctx) and written for new_o (sheet new_ctx), at `at`
  bool keep_implicit = false;  // set while a rule's formulas cut to another sheet are rebased (RebaseRefs)
  auto rebase_text = [&](std::string& text, core::CellPos parse_at, uint32_t ctx, core::CellPos old_o, uint32_t new_ctx, core::CellPos new_o,
                         core::CellPos at, bool only_absolute, bool constants_ok) {
    if (text.empty()) return;
    std::string_view t = text;
    const bool eq = t[0] == '=';
    if (!eq && constants_ok) return;  // a list of values (Buy,Sell) is no formula
    if (eq) t.remove_prefix(1);
    formula::ParseResult pr = formula::Parse(t, parse_at, this);
    if (!pr.ok) return;
    const bool changed = RebaseRefs(pr.root, ctx, new_ctx, old_o, new_o, mv, only_absolute, keep_implicit);
    if (changed || at.row != parse_at.row || at.col != parse_at.col) text = (eq ? "=" : "") + formula::ToA1(pr.root, at, this);
  };
  {
    std::vector<model::NameDef> names = *wb_.names;
    bool any = false;
    for (auto& n : names) {
      const std::string before = n.refers_to;
      const uint32_t ctx = n.sheet_scope >= 0 ? static_cast<uint32_t>(n.sheet_scope) : kNoSheet;
      rebase_text(n.refers_to, core::CellPos{0, 0}, ctx, core::CellPos{0, 0}, ctx, core::CellPos{0, 0}, core::CellPos{0, 0}, true, false);
      any = any || n.refers_to != before;
    }
    if (any) wb_.names.mut() = std::move(names);
  }
  for (auto& sc : wb_.sheets) {  // the objects' fixed references: charts, controls, sparklines' date axes, Solver
    const uint32_t sid = sc->id;
    model::EditObjectRefTexts(sc, [&](std::string& s) {
      rebase_text(s, core::CellPos{0, 0}, sid, core::CellPos{0, 0}, sid, core::CellPos{0, 0}, core::CellPos{0, 0}, true, false);
    });
  }
  model::EditWorkbookRefTexts(wb_, [&](std::string& s) {  // custom panels' texts, which name their sheet
    rebase_text(s, core::CellPos{0, 0}, kNoSheet, core::CellPos{0, 0}, kNoSheet, core::CellPos{0, 0}, core::CellPos{0, 0}, true, false);
  });
  // what keeps a block of cells as a rectangle follows it when all of it moves, as a reference does (Excel 16,
  // measured: a range a protected sheet lets people edit and the cells a linked picture shows; YCGrid's alert rules
  // and parameter cells). The cells error checking leaves alone don't (Excel: the cut cell is checked again).
  auto follows = [&](uint32_t sid, Rect* r) {
    if (sid != src_sheet || !src.Contains(*r)) return false;
    *r = Rect{static_cast<uint32_t>(r->r0 + drow), static_cast<uint32_t>(r->c0 + dcol), static_cast<uint32_t>(r->r1 + drow),
              static_cast<uint32_t>(r->c1 + dcol)};
    return true;
  };
  // whole rows cut on their sheet take their manual page breaks along, and rows pasted over a break's row take it away
  // (Excel 16, measured 2026-12-12, finder f28-2: the break stayed at its row number)
  if (src_sheet == dst_sheet && dcol == 0 && src.c0 == 0 && src.c1 >= core::kMaxCols - 1 && !S(src_sheet)->page_setup->row_breaks.empty()) {
    model::PageSetup ps = *S(src_sheet)->page_setup;
    const int64_t d0 = int64_t{src.r0} + drow, d1 = int64_t{src.r1} + drow;
    std::vector<uint32_t> out;
    for (const uint32_t b : ps.row_breaks) {
      if (b >= src.r0 && b <= src.r1) out.push_back(static_cast<uint32_t>(b + drow));  // its row moved
      else if (static_cast<int64_t>(b) < d0 || static_cast<int64_t>(b) > d1) out.push_back(b);  // (pasted over: gone)
    }
    std::sort(out.begin(), out.end());
    out.erase(std::unique(out.begin(), out.end()), out.end());
    if (out != ps.row_breaks) {
      ps.row_breaks = std::move(out);
      M(src_sheet)->page_setup.mut() = std::move(ps);
    }
  }
  if (src_sheet == dst_sheet && S(src_sheet)->page_setup->has_area) {  // the print area: Excel's Print_Area name
    model::PageSetup ps = *S(src_sheet)->page_setup;
    bool any = follows(src_sheet, &ps.area);
    for (auto& m : ps.more_areas) any = follows(src_sheet, &m) || any;
    if (any) M(src_sheet)->page_setup.mut() = std::move(ps);
  } else if (src_sheet != dst_sheet) {
    // cut to another sheet, a print area or print titles wholly in the cut cells go with their names' cells: the sheet
    // prints its data again (Excel 16, measured 2026-12-12, finder f28-11 printed one blank page of the emptied cells)
    model::PageSetup ps = *S(src_sheet)->page_setup;
    bool any = false;
    if (ps.has_area && src.Contains(ps.area) && std::all_of(ps.more_areas.begin(), ps.more_areas.end(), [&](const Rect& m) { return src.Contains(m); })) {
      ps.has_area = false;
      ps.more_areas.clear();
      any = true;
    }
    const bool whole_rows = src.c0 == 0 && src.c1 >= core::kMaxCols - 1, whole_cols = src.r0 == 0 && src.r1 >= S(src_sheet)->row_limit - 1;
    if (ps.has_title_rows && whole_rows && src.r0 <= ps.title_r0 && ps.title_r1 <= src.r1) {
      ps.has_title_rows = false;
      any = true;
    }
    if (ps.has_title_cols && whole_cols && src.c0 <= ps.title_c0 && ps.title_c1 <= src.c1) {
      ps.has_title_cols = false;
      any = true;
    }
    if (any) M(src_sheet)->page_setup.mut() = std::move(ps);
  }
  if (src_sheet == dst_sheet && !S(src_sheet)->protection->ranges.empty()) {
    std::vector<model::AllowEditRange> v = S(src_sheet)->protection->ranges;
    bool any = false;
    for (auto& e : v) any = follows(src_sheet, &e.rect) || any;
    if (any) M(src_sheet)->protection.mut().ranges = std::move(v);
  }
  for (auto& sc : wb_.sheets) {
    if (sc->linked_pictures->empty()) continue;
    std::vector<Sheet::LinkedPicture> v = *sc->linked_pictures;
    bool any = false;
    for (auto& lp : v) {
      if (follows(lp.sheet, &lp.rect)) lp.sheet = dst_sheet, any = true;
    }
    if (any) sc.mut().linked_pictures.mut() = std::move(v);
  }
  {
    std::vector<model::AlertRule> v = *wb_.alerts;
    bool any = false;
    for (auto& a : v) {
      if (follows(a.sheet, &a.range)) a.sheet = dst_sheet, any = true;
    }
    if (any) wb_.alerts.mut() = std::move(v);
  }
  {
    std::vector<model::ParameterDef> v = *wb_.parameters;
    bool any = false;
    for (auto& p : v) {
      Rect cell = Rect::Cell(p.row, p.col);
      if (!follows(p.sheet, &cell)) continue;
      p.sheet = dst_sheet, p.row = cell.r0, p.col = cell.c0;
      any = true;
    }
    if (any) wb_.parameters.mut() = std::move(v);
  }
  // a data table's input cells and a scenario's changing cells follow their cells cut on their sheet (Excel 16, measured
  // 2026-12-12: B2 cut to K2 makes =TABLE(,K2), and B2:B3 of a scenario's B2:B3,D4 are K2:K3; finder f23-10, f23-11 kept
  // B2, and the table and Show Scenario wrote into the emptied cells)
  if (src_sheet == dst_sheet) {
    auto cell_follows = [&](uint32_t* r, uint32_t* c) {
      Rect cell = Rect::Cell(*r, *c);
      if (!follows(src_sheet, &cell)) return false;
      *r = cell.r0, *c = cell.c0;
      return true;
    };
    if (!S(src_sheet)->data_tables->empty()) {
      std::vector<model::DataTable> v = *S(src_sheet)->data_tables;
      bool any = false;
      for (auto& t : v) {
        if (t.has_row) any = cell_follows(&t.row_r, &t.row_c) || any;
        if (t.has_col) any = cell_follows(&t.col_r, &t.col_c) || any;
      }
      if (any) {
        M(src_sheet)->data_tables.mut() = std::move(v);
        tables_dirty_ = true;
      }
    }
    if (!S(src_sheet)->scenarios->empty()) {
      std::vector<model::Scenario> v = *S(src_sheet)->scenarios;
      bool any = false;
      for (auto& sc : v) {
        for (auto& p : sc.cells) any = cell_follows(&p.row, &p.col) || any;
      }
      if (any) M(src_sheet)->scenarios.mut() = std::move(v);
    }
  }
  // a rule's ranges: the part on the moved cells goes with them, the part on the cells written over goes where a moved
  // rule of the same kind lands on them: cells cut without a rule keep the destination's (Excel 16, measured
  // 2026-12-10: B5:D5 cut onto A3 under a validation and a format on A1:C3 leaves both on A1:C3; a copy takes them off;
  // feature walk f9-50 took them off on a cut)
  auto landed = [&](const auto& rules) {
    std::vector<Rect> out;
    for (const auto& r : rules) {
      for (const Rect& x : r.ranges) {
        if (!x.Intersects(src)) continue;
        const Rect i{std::max(x.r0, src.r0), std::max(x.c0, src.c0), std::min(x.r1, src.r1), std::min(x.c1, src.c1)};
        out.push_back(Rect{static_cast<uint32_t>(i.r0 + drow), static_cast<uint32_t>(i.c0 + dcol), static_cast<uint32_t>(i.r1 + drow),
                           static_cast<uint32_t>(i.c1 + dcol)});
      }
    }
    return out;
  };
  const std::vector<Rect> cf_landed = landed(*S(src_sheet)->cond_formats), dv_landed = landed(*S(src_sheet)->validations);
  const std::vector<Rect>* covered = nullptr;  // the kind being split: where its moved rules land
  auto split = [&](const std::vector<Rect>& ranges, uint32_t sid, std::vector<Rect>* stay, std::vector<Rect>* moved) {
    for (const Rect& x : ranges) {
      std::vector<Rect> rest{x};
      if (sid == src_sheet && x.Intersects(src)) {
        const Rect i{std::max(x.r0, src.r0), std::max(x.c0, src.c0), std::min(x.r1, src.r1), std::min(x.c1, src.c1)};
        moved->push_back(Rect{static_cast<uint32_t>(i.r0 + drow), static_cast<uint32_t>(i.c0 + dcol), static_cast<uint32_t>(i.r1 + drow),
                              static_cast<uint32_t>(i.c1 + dcol)});
        rest = SubtractRect(x, src);
      }
      for (const Rect& y : rest) {
        if (sid != dst_sheet || !covered) {
          stay->push_back(y);
          continue;
        }
        std::vector<Rect> left{y};
        for (const Rect& cov : *covered) {
          std::vector<Rect> next;
          for (const Rect& z : left) {
            if (!z.Intersects(cov)) next.push_back(z);
            else
              for (const Rect& w : SubtractRect(z, cov)) next.push_back(w);
          }
          left.swap(next);
        }
        stay->insert(stay->end(), left.begin(), left.end());
      }
    }
  };
  // a rule's formulas for its cells that stayed (written for their first cell) and for the moved ones (read as at the
  // first moved cell, as a cell formula moved there)
  auto stay_text = [&](std::string& f, core::CellPos o, uint32_t sid, core::CellPos at, bool constants_ok) {
    rebase_text(f, o, sid, o, sid, o, at, true, constants_ok);
  };
  auto moved_text = [&](std::string& f, core::CellPos o, uint32_t sid, const Rect& first_moved, bool constants_ok) {
    const core::CellPos at{first_moved.r0, first_moved.c0};
    const core::CellPos from{static_cast<uint32_t>(first_moved.r0 - drow), static_cast<uint32_t>(first_moved.c0 - dcol)};
    keep_implicit = sid != dst_sheet;
    rebase_text(f, o, sid, from, dst_sheet, at, at, false, constants_ok);
    keep_implicit = false;
  };
  auto cf_texts = [](model::CfRule& r, const std::function<void(std::string&)>& fn) { model::ForEachCfRefText(r, fn); };
  std::vector<std::pair<uint32_t, std::vector<model::CfRule>>> new_cf;
  std::vector<std::pair<uint32_t, std::vector<model::DvRule>>> new_dv;
  std::vector<model::CfRule> cf_across;  // moved to the other sheet
  std::vector<model::DvRule> dv_across;
  for (const auto& sc : wb_.sheets) {
    const uint32_t sid = sc->id;
    if (!sc->cond_formats->empty()) {
      std::vector<model::CfRule> out;
      bool any = false;
      for (const model::CfRule& r : *sc->cond_formats) {
        if (r.ranges.empty()) {
          out.push_back(r);
          continue;
        }
        std::vector<Rect> stay, moved;
        covered = &cf_landed;
        split(r.ranges, sid, &stay, &moved);
        any = any || (sid == dst_sheet && std::any_of(r.ranges.begin(), r.ranges.end(), [&](const Rect& x) { return x.Intersects(dst); }));
        const core::CellPos o{r.ranges.front().r0, r.ranges.front().c0};
        model::CfRule kept;
        if (!stay.empty()) {
          kept = r;
          kept.ranges = stay;
          cf_texts(kept, [&](std::string& f) { stay_text(f, o, sid, core::CellPos{stay.front().r0, stay.front().c0}, false); });
          any = any || !(kept == r);
        } else {
          any = true;
        }
        if (!moved.empty()) {
          model::CfRule k = r;
          k.ranges = moved;
          cf_texts(k, [&](std::string& f) { moved_text(f, o, sid, moved.front(), false); });
          any = true;
          // part of a rule cut on its sheet stays in the rule, its range now of several areas, when its formulas read
          // the same from the rule's first cell (Excel 16, measured 2026-12-02: B3:B4 of B2:B7 cut to G3 is one rule
          // over $B$2,$B$5:$B$7,$G$3:$G$4); else it is a rule of its own
          const core::CellPos kb{stay.empty() ? 0 : stay.front().r0, stay.empty() ? 0 : stay.front().c0};
          const model::CfRule as_kept = stay.empty() ? model::CfRule{} : RebasedRule(k, core::CellPos{moved.front().r0, moved.front().c0}, kb);
          if (!stay.empty() && dst_sheet == sid && as_kept.formula1 == kept.formula1 && as_kept.formula2 == kept.formula2 &&
              std::equal(as_kept.icon_thresholds.begin(), as_kept.icon_thresholds.end(), kept.icon_thresholds.begin(), kept.icon_thresholds.end(),
                         [](const auto& a, const auto& b) { return a.formula == b.formula; })) {
            kept.ranges.insert(kept.ranges.end(), moved.begin(), moved.end());
            out.push_back(std::move(kept));
            stay.clear();
          } else {
            if (!stay.empty()) out.push_back(std::move(kept)), k.id = 0;  // another rule (SetCondFormats numbers it)
            if (dst_sheet != sid) k.id = 0;
            if (dst_sheet == sid) out.push_back(std::move(k));
            else cf_across.push_back(std::move(k));
          }
          stay.clear();
        }
        if (!stay.empty()) out.push_back(std::move(kept));
      }
      if (any) new_cf.emplace_back(sid, std::move(out));
    }
    if (!sc->validations->empty()) {
      std::vector<model::DvRule> out;
      bool any = false;
      for (const model::DvRule& r : *sc->validations) {
        if (r.ranges.empty()) {
          out.push_back(r);
          continue;
        }
        std::vector<Rect> stay, moved;
        covered = &dv_landed;
        split(r.ranges, sid, &stay, &moved);
        // (ClearAll over the destination below takes its rules off: one that stays there is set again)
        any = any || (sid == dst_sheet && std::any_of(r.ranges.begin(), r.ranges.end(), [&](const Rect& x) { return x.Intersects(dst); }));
        const core::CellPos o{r.ranges.front().r0, r.ranges.front().c0};
        if (!stay.empty()) {
          model::DvRule k = r;
          k.ranges = stay;
          const core::CellPos at{stay.front().r0, stay.front().c0};
          model::ForEachDvRefText(k, [&](std::string& f, bool constants_ok) { stay_text(f, o, sid, at, constants_ok); });
          any = any || k.ranges != r.ranges || k.formula1 != r.formula1 || k.formula2 != r.formula2;
          out.push_back(std::move(k));
        } else {
          any = true;
        }
        if (!moved.empty()) {
          model::DvRule k = r;
          k.ranges = moved;
          model::ForEachDvRefText(k, [&](std::string& f, bool constants_ok) { moved_text(f, o, sid, moved.front(), constants_ok); });
          any = true;
          if (dst_sheet == sid) out.push_back(std::move(k));
          else dv_across.push_back(std::move(k));
        }
      }
      if (any) new_dv.emplace_back(sid, std::move(out));
    }
  }
  // rules moved to another sheet go first there (as a new rule does)
  if (!cf_across.empty()) {
    auto it = std::find_if(new_cf.begin(), new_cf.end(), [&](const auto& e) { return e.first == dst_sheet; });
    if (it == new_cf.end()) it = new_cf.emplace(new_cf.end(), dst_sheet, *S(dst_sheet)->cond_formats);
    for (auto& r : cf_across) r.priority = -1;
    it->second.insert(it->second.begin(), cf_across.begin(), cf_across.end());
  }
  if (!dv_across.empty()) {
    auto it = std::find_if(new_dv.begin(), new_dv.end(), [&](const auto& e) { return e.first == dst_sheet; });
    if (it == new_dv.end()) it = new_dv.emplace(new_dv.end(), dst_sheet, *S(dst_sheet)->validations);
    it->second.insert(it->second.end(), dv_across.begin(), dv_across.end());
  }

  // 2. move contents, formats, merges, notes and hyperlinks
  // (more cells than a copy holds are written from the sheet as it was, a block of columns at a time: the copy came back
  // empty, the cells were cleared, and a cut of a million rows of 25 columns lost them all; feature walk f37-19)
  const bool large = src.Count() > kMaxCopyCells;
  std::optional<Sheet> was_src;
  ClipData clip;
  if (!large) {
    clip = Copy(src_sheet, src);
  } else {
    const Sheet* s = S(src_sheet);
    was_src = *s;
    clip.cols = static_cast<uint32_t>(src.Cols());
    for (const Rect& m : *s->merges) {
      if (src.Contains(m)) clip.merges.push_back(Rect{m.r0 - src.r0, m.c0 - src.c0, m.r1 - src.r0, m.c1 - src.c0});
    }
    for (const auto& [k, rt] : *s->rich) {
      const uint32_t r = static_cast<uint32_t>(k >> 16), c = static_cast<uint32_t>(k & 0xFFFF);
      if (!src.Contains(r, c)) continue;
      if (const model::RichText* live = RichTextAt(src_sheet, r, c)) clip.rich.emplace_back(static_cast<size_t>(r - src.r0) * clip.cols + (c - src.c0), *live);
    }
  }
  std::vector<std::pair<uint64_t, model::CellNote>> notes;
  std::vector<std::pair<uint64_t, model::Hyperlink>> links;
  {
    const Sheet* s = S(src_sheet);
    for (const auto& [k, n] : *s->notes) {
      if (src.Contains(static_cast<uint32_t>(k >> 16), static_cast<uint32_t>(k & 0xFFFF))) notes.emplace_back(k, n);
    }
    for (const auto& [k, l] : *s->links) {
      if (src.Contains(static_cast<uint32_t>(k >> 16), static_cast<uint32_t>(k & 0xFFFF))) links.emplace_back(k, l);
    }
  }
  // tables wholly inside the cut cells go with them, to this sheet or another, under their names (Excel 16, measured):
  // left behind, the emptied header renamed the columns Column1, Column2 and the formulas followed that rename. One
  // whose buttons were the sheet's AutoFilter takes it along on this sheet.
  std::vector<model::Table> moving;
  bool moving_filter = false;
  model::AutoFilter moved_af;  // the sheet's AutoFilter, moved with its table on this sheet
  if (CutHoldsTable(src_sheet, src)) {
    Sheet* ss = M(src_sheet);
    auto& v = ss->tables.mut();
    for (const model::Table& t : v) {
      if (!src.Contains(t.range)) continue;
      moving_filter = moving_filter || TableOwnsSheetFilter(*ss, t);
      moving.push_back(t);
    }
    v.erase(std::remove_if(v.begin(), v.end(), [&](const model::Table& t) { return src.Contains(t.range); }), v.end());
    if (moving_filter) {
      model::AutoFilter af = *ss->autofilter;
      ss->autofilter.mut() = model::AutoFilter{};
      if (dst_sheet == src_sheet) {
        af.range = Rect{static_cast<uint32_t>(af.range.r0 + drow), static_cast<uint32_t>(af.range.c0 + dcol), static_cast<uint32_t>(af.range.r1 + drow),
                        static_cast<uint32_t>(af.range.c1 + dcol)};
        moved_af = af;
      }
    }
  }
  // arrays entered with Ctrl+Shift+Enter inside the cut go with it as arrays (Excel 16, measured): pasted cell by cell,
  // their results became constants under the anchor's formula, which then showed #SPILL!
  std::vector<model::SpillRange> cse_moving;
  for (const auto& [k, sp] : *S(src_sheet)->spills) {
    if (sp.cse && src.Contains(sp.rect)) cse_moving.push_back(sp);
  }
  ClearAll(src_sheet, src, kSrcUser, false, /*to_lines=*/true);  // what a cut leaves shows its row's or column's formats
  ClearAll(dst_sheet, dst);
  // a merged area the moved cells land on part of is undone (Excel 16, measured: A2:B3 merged cut to E3 over F3:G5
  // merged leaves E3:F4 merged and G5 alone); kept, the two merged areas overlapped (doc_fuzz seed 33003351)
  {
    const auto& ms = *S(dst_sheet)->merges;
    if (std::any_of(ms.begin(), ms.end(), [&](const Rect& m) { return m.Intersects(dst); })) {
      NoteTouched();  // a part of the workbook changed directly: in the step, for Undo
      for (const Rect& m : ms) {
        if (m.Intersects(dst)) NoteFormat(dst_sheet, m);
      }
      auto& mm = M(dst_sheet)->merges.mut();
      mm.erase(std::remove_if(mm.begin(), mm.end(), [&](const Rect& m) { return m.Intersects(dst); }), mm.end());
    }
  }
  std::vector<std::string> merged_away;  // tables cut into another table: their cells are its cells now
  if (!moving.empty()) {
    auto& v = M(dst_sheet)->tables.mut();
    const size_t staying = v.size();
    for (model::Table t : moving) {
      t.range = Rect{static_cast<uint32_t>(t.range.r0 + drow), static_cast<uint32_t>(t.range.c0 + dcol), static_cast<uint32_t>(t.range.r1 + drow),
                     static_cast<uint32_t>(t.range.c1 + dcol)};
      // a table cut onto a table that stays goes into it as cells (Excel 16, measured: one table left, its header
      // taking the moved one's text, and what named the moved table #REF!); kept as a table, the two overlapped and
      // fought over their headers' names, and Redo gave back the other name (doc_fuzz seed 20411091)
      if (std::any_of(v.begin(), v.begin() + static_cast<std::ptrdiff_t>(staying), [&](const model::Table& o) { return o.range.Intersects(t.range); })) {
        merged_away.push_back(t.name);
        continue;
      }
      v.push_back(std::move(t));
    }
    if (moved_af.on) M(dst_sheet)->autofilter.mut() = moved_af;
  }
  // what reads the moved cells as a block follows them too (Excel 16, measured): the sheet's AutoFilter and an
  // advanced filter's list cut whole within the sheet, sparklines' data and PivotTables' sources anywhere
  if (src_sheet == dst_sheet && !moving_filter) {
    model::AutoFilter af = *S(src_sheet)->autofilter;
    bool any = af.on && follows(src_sheet, &af.range);
    if (!(af.adv_range == Rect{})) any = follows(src_sheet, &af.adv_range) || any;
    if (any) M(src_sheet)->autofilter.mut() = std::move(af);
  }
  for (auto& sc : wb_.sheets) {
    if (!sc->sparklines->empty()) {
      std::vector<model::SparklineGroup> v = *sc->sparklines;
      bool any = false;
      for (auto& g : v) {
        for (auto& it : g.items) {
          if (follows(it.src_sheet, &it.src)) it.src_sheet = dst_sheet, any = true;
        }
      }
      if (any) sc.mut().sparklines.mut() = std::move(v);
    }
    if (!sc->pivots->empty()) {
      std::vector<model::PivotTable> v = *sc->pivots;
      bool any = false;
      for (auto& p : v) {
        if (p.src_table.empty() && follows(p.src_sheet, &p.src)) p.src_sheet = dst_sheet, any = true;
      }
      if (any) sc.mut().pivots.mut() = std::move(v);
    }
  }
  for (auto& [sid, rules] : new_cf) {
    std::stable_sort(rules.begin(), rules.end(), [](const model::CfRule& a, const model::CfRule& b) { return a.priority < b.priority; });
    SetCondFormats(sid, std::move(rules));
  }
  for (auto& [sid, rules] : new_dv) {
    NoteTouched();
    rules.erase(std::remove_if(rules.begin(), rules.end(), [](const model::DvRule& r) { return r.ranges.empty(); }), rules.end());
    M(sid)->validations.mut() = std::move(rules);
  }
  Sheet* d = M(dst_sheet);
  auto& table = wb_.styles.mut();
  // cells cut out of a table take its look with them as their own formats, as a copy does, to a place outside every
  // table (Excel 16, measured 2026-12-19, macro_diff seed 726: A2:C5 of a table over A1:C5 cut to F4 fills F4:H4 with
  // the first band's color); a table cut whole went with the cells and lies at the destination
  const bool with_look = !clip.look.empty() && clip.look.size() == clip.cells.size() &&
                         std::none_of(d->tables->begin(), d->tables->end(), [&](const model::Table& t) {
                           const bool beside = t.range.c1 + 1 == dst.c0 && dst.r0 <= t.range.r1 && t.range.r0 <= dst.r1;
                           const bool under = t.range.r1 + 1 == dst.r0 && dst.c0 <= t.range.c1 && t.range.c0 <= dst.c1;
                           return t.range.Intersects(dst) || beside || under;
                         });
  auto put = [&](const ClipData& part, uint32_t r0, uint32_t c0) {
    for (uint32_t i = 0; i < part.rows; ++i) {
      for (uint32_t j = 0; j < part.cols; ++j) {
        const ClipCell& cc = part.cells[static_cast<size_t>(i) * part.cols + j];
        if (!cc.value.IsEmpty()) d->SetValue(r0 + i, c0 + j, cc.value);
        if (with_look) {
          if (const uint32_t sid = table.Intern(part.look[static_cast<size_t>(i) * part.cols + j])) d->SetStyle(r0 + i, c0 + j, sid);
          else if (d->protection->on) d->ShowStyle(r0 + i, c0 + j, 0);
        } else if (cc.has_style) {
          const uint32_t sid = table.Intern(cc.style);
          if (sid) d->SetStyle(r0 + i, c0 + j, sid);
        } else if (d->protection->on) {
          // a plain cell arrives plain, locked as Normal is, on a protected sheet too: what the clearing kept of the
          // destination doesn't stay (Excel 16, measured 2026-12-12, finder f26-17: an unlocked input cell stayed unlocked)
          d->ShowStyle(r0 + i, c0 + j, 0);
        }
      }
    }
  };
  if (!large) {
    put(clip, dst.r0, dst.c0);
  } else {
    for (const Rect& at : CopyParts(*was_src, src))
      put(CopyFrom(*was_src, src_sheet, at), static_cast<uint32_t>(at.r0 + drow), static_cast<uint32_t>(at.c0 + dcol));
  }
  // merged cells cut onto a table's cells come unmerged (Excel 16, measured): the table holds no merged cells
  for (const Rect& m : clip.merges) {
    const Rect x{dst.r0 + m.r0, dst.c0 + m.c0, dst.r0 + m.r1, dst.c0 + m.c1};
    const auto& tabs = *d->tables;
    if (std::none_of(tabs.begin(), tabs.end(), [&](const model::Table& t) { return t.range.Intersects(x); })) d->merges.mut().push_back(x);
  }
  if (!clip.rich.empty()) {
    for (const auto& [idx, rt] : clip.rich) {
      const uint64_t rr = dst.r0 + idx / clip.cols, cc = dst.c0 + idx % clip.cols;
      d->rich.mut()[(rr << 16) | cc] = rt;
    }
  }
  // the cut cells' notes and links take the place of those under them, none where they have none (Excel 16, measured
  // 2026-12-10: a cell without a note cut onto D1 takes D1's note away; feature walk f9-36)
  auto held_in = [&](const auto& m) {
    return std::any_of(m.begin(), m.end(), [&](const auto& kv) { return dst.Contains(static_cast<uint32_t>(kv.first >> 16), static_cast<uint32_t>(kv.first & 0xFFFF)); });
  };
  if (const Sheet* ds = S(dst_sheet); ds && (held_in(*ds->notes) || held_in(*ds->links))) {
    std::vector<uint64_t> gone;
    for (const auto& [k, n] : *ds->notes) {
      if (dst.Contains(static_cast<uint32_t>(k >> 16), static_cast<uint32_t>(k & 0xFFFF))) gone.push_back(k);
    }
    std::vector<uint64_t> gone_links;
    for (const auto& [k, l] : *ds->links) {
      if (dst.Contains(static_cast<uint32_t>(k >> 16), static_cast<uint32_t>(k & 0xFFFF))) gone_links.push_back(k);
    }
    Sheet* w = M(dst_sheet);
    for (const uint64_t k : gone) w->notes.mut().erase(k);
    for (const uint64_t k : gone_links) w->links.mut().erase(k);
    NoteTouched();
    d = M(dst_sheet);
  }
  {
    std::vector<std::pair<uint64_t, std::string>> live;  // live bindings go with the cut cells (finder f19-6)
    for (const auto& [k, n] : *S(src_sheet)->live) {
      if (src.Contains(static_cast<uint32_t>(k >> 16), static_cast<uint32_t>(k & 0xFFFF))) live.emplace_back(k, n);
    }
    if (!live.empty()) {
      for (const auto& [k, n] : live) M(src_sheet)->live.mut().erase(k);
      for (const auto& [k, n] : live) M(dst_sheet)->live.mut()[((k >> 16) + drow) << 16 | ((k & 0xFFFF) + dcol)] = n;
      d = M(dst_sheet);
    }
  }
  if (!notes.empty() || !links.empty()) {
    Sheet* s = M(src_sheet);
    for (const auto& [k, n] : notes) s->notes.mut().erase(k);
    for (const auto& [k, l] : links) s->links.mut().erase(k);
    d = M(dst_sheet);
    for (const auto& [k, n] : notes) d->notes.mut()[((k >> 16) + drow) << 16 | ((k & 0xFFFF) + dcol)] = n;
    for (const auto& [k, l] : links) d->links.mut()[((k >> 16) + drow) << 16 | ((k & 0xFFFF) + dcol)] = l;
  }
  d->Touch(dst.r0, dst.c0);
  d->Touch(dst.r1, dst.c1);

  // 3. write the formulas back and rebuild the dependencies
  for (const Fix& fx : fixes) {
    Sheet* s = M(fx.sheet);
    if (s) s->SetFormula(fx.r, fx.c, fx.id);
  }
  for (model::SpillRange sp : cse_moving) {
    M(src_sheet)->spills.mut().erase((uint64_t{sp.rect.r0} << 16) | sp.rect.c0);
    sp.rect = Rect{static_cast<uint32_t>(sp.rect.r0 + drow), static_cast<uint32_t>(sp.rect.c0 + dcol), static_cast<uint32_t>(sp.rect.r1 + drow),
                   static_cast<uint32_t>(sp.rect.c1 + dcol)};
    Sheet* ds = M(dst_sheet);
    for (uint32_t r = sp.rect.r0; r <= sp.rect.r1; ++r) {
      for (uint32_t c = sp.rect.c0; c <= sp.rect.c1; ++c) {
        if (!(r == sp.rect.r0 && c == sp.rect.c0)) ds->SetValue(r, c, Value());  // the array writes them again
      }
    }
    ds->spills.mut()[(uint64_t{sp.rect.r0} << 16) | sp.rect.c0] = sp;
  }
  // what reads the two sheets is all a move can change (the whole workbook was calculated again at every cut and paste)
  RebuildForSheet(src_sheet);
  if (dst_sheet != src_sheet) RebuildForSheet(dst_sheet);
  for (const model::SpillRange& sp : cse_moving) AddPending(Key(dst_sheet, sp.rect.r0, sp.rect.c0));
  // the cells were written without MarkChanged: a table header they cover or leave holds text again (a number or a
  // formula cut onto it, a name cut away), as any other write makes it (doc_fuzz seeds 10280369, 10270301)
  SyncTableHeaders(dst_sheet);
  if (src_sheet != dst_sheet) SyncTableHeaders(src_sheet);
  for (const std::string& name : merged_away) RewriteTableRefs(name, std::string(), std::string(), std::string());  // #REF!
  // whole rows (columns) cut move their heights (widths): the rows left take the standard height, those pasted onto
  // the cut ones' (Excel 16, measured 2026-11-28: Rows(1).Cut Rows(9) gives row 9 row 1's 30 points, row 1 the
  // standard height)
  // (and their outline levels: measured 2026-12-02)
  for (int k = 0; k < 2; ++k) {
    if (!line_sizes[k].count) continue;
    const bool rows = k == 0;
    ClipLines standard;
    standard.count = line_sizes[k].count;
    const uint32_t a = rows ? src.r0 : src.c0;
    PutLines(src_sheet, rows, a, standard, true, false);
    // and their formats: the lines left have none of their own, those pasted onto take the cut ones' (Excel 16, measured
    // 2026-12-06, macro_diff seed 484: Columns("A:B") bold and red cut to F1 leave A1 and A100 plain, F100 bold and
    // F1000000 red; Rows("1:2") cut to A5 likewise)
    if (Sheet* s = M(src_sheet); s && !(rows ? s->row_styles : s->col_styles)->empty()) {
      const auto& now = rows ? *s->row_styles : *s->col_styles;
      const uint32_t b = a + line_sizes[k].count - 1;
      if (now.lower_bound(a) != now.upper_bound(b)) {
        auto& m = rows ? s->row_styles.mut() : s->col_styles.mut();
        m.erase(m.lower_bound(a), m.upper_bound(b));
      }
    }
    PutLines(dst_sheet, rows, rows ? dr : dc, line_sizes[k], true, true);
  }
  changes_.push_back(CellChange{src_sheet, src, kSrcUser});
  changes_.push_back(CellChange{dst_sheet, dst, kSrcUser});
  wb_.dirty = true;
  RebuildTopicCells();
  return true;
}

// ---- Evaluate Formula ----

namespace {

formula::Node Literal(const Value& v) {
  formula::Node n;
  switch (v.type()) {
    case core::VType::Number: n.kind = formula::NK::Num; n.num = v.number(); break;
    case core::VType::Decimal: n.kind = formula::NK::Num; n.num = v.AsDouble(); break;
    case core::VType::Bool: n.kind = formula::NK::Bool; n.b = v.boolean(); break;
    case core::VType::Error: n.kind = formula::NK::Err; n.err = v.error(); break;
    case core::VType::Pending: n.kind = formula::NK::Err; n.err = core::Err::GettingData; break;
    case core::VType::StrInline:
    case core::VType::StrHeap: n.kind = formula::NK::Str; n.str = std::string(v.str()); break;
    default: n.kind = formula::NK::Num; n.num = 0; break;
  }
  return n;
}

// the parts of a formula Evaluate Formula steps through, innermost first (paths of child indexes)
void StepNodes(const formula::Node& n, std::vector<size_t>& path, std::vector<std::vector<size_t>>* out) {
  using formula::NK;
  switch (n.kind) {
    case NK::Num: case NK::Str: case NK::Bool: case NK::Err: case NK::Missing: case NK::Array: return;
    case NK::Ref:
      if (!n.ref.is_range && !n.ref.spill && !n.ref.bad) out->push_back(path);  // a single cell shows its value
      return;
    case NK::Name: out->push_back(path); return;
    case NK::Call: out->push_back(path); return;
    case NK::Binary:
      if (n.op == ':') return;  // A1:B2 built from parts: evaluated with its function
      break;
    case NK::Func:
      if (n.str == "LET" || n.str == "LAMBDA") {  // their names only mean something inside: one step
        out->push_back(path);
        return;
      }
      break;
    default: break;
  }
  for (size_t i = 0; i < n.kids.size(); ++i) {
    path.push_back(i);
    StepNodes(n.kids[i], path, out);
    path.pop_back();
  }
  if (n.kind != NK::Paren) out->push_back(path);
}

formula::Node& At(formula::Node& root, const std::vector<size_t>& path) {
  formula::Node* n = &root;
  for (size_t i : path) n = &n->kids[i];
  return *n;
}

}  // namespace

std::vector<EvalStep> Document::EvaluateSteps(uint32_t sheet, uint32_t r, uint32_t c, bool step_in_constant) {
  std::vector<EvalStep> steps;
  const Sheet* s = S(sheet);
  const formula::CompiledFormula* f = s ? Formula(s->GetFormula(r, c)) : nullptr;
  if (!f) {
    // Step In on a cell holding a constant: its value, the only step (Excel: "contains a constant")
    if (s && step_in_constant) {
      const Value& v = s->GetValue(r, c);
      steps.push_back(EvalStep{formula::ToA1(Literal(v), core::CellPos{r, c}, this), 0, 0});
    }
    return steps;
  }
  Recalc();
  const core::CellPos origin{r, c};
  formula::Node work = f->root;
  std::vector<std::vector<size_t>> order;
  std::vector<size_t> path;
  StepNodes(work, path, &order);
  const uint64_t saved = current_cell_;
  current_cell_ = Key(sheet, r, c);
  for (const auto& p : order) {
    formula::Node& target = At(work, p);
    // the formula text with the part to evaluate next marked
    formula::Node keep = target;
    target = formula::Node{};
    target.kind = formula::NK::Name;
    target.str = "\x01\x01";
    std::string text = formula::ToA1(work, origin, this);
    target = std::move(keep);
    const std::string piece = formula::ToA1(target, origin, this);
    const size_t pos = text.find("\x01\x01");
    if (pos == std::string::npos) continue;
    text.replace(pos, 2, piece);
    steps.push_back(EvalStep{"=" + text, pos + 1, piece.size()});
    if (target.kind == formula::NK::Ref && !target.ref.is_range && !target.ref.spill && !target.ref.bad && target.ref.sheet2 < 0) {
      formula::ResolvedRef rr;
      if (formula::ResolveRef(target.ref, origin, &rr) && !IsExternalSheet(rr.sheet < 0 ? static_cast<int32_t>(sheet) : rr.sheet)) {
        steps.back().in_sheet = rr.sheet < 0 ? static_cast<int32_t>(sheet) : rr.sheet;
        steps.back().in_r = rr.rect.r0;
        steps.back().in_c = rr.rect.c0;
      }
    }
    // evaluate that part and put its value in its place
    const formula::EV e = EvaluateNodeAt(sheet, origin, target);
    if (e.k == formula::EV::K::Scalar) {
      target = Literal(e.s);
    } else if (e.k == formula::EV::K::Array && e.a && e.a->v.size() <= 100 && !e.a->v.empty()) {
      formula::Node arr;
      arr.kind = formula::NK::Array;
      arr.rows = e.a->rows;
      arr.cols = e.a->cols;
      for (const Value& v : e.a->v) arr.kids.push_back(Literal(v));
      target = std::move(arr);
    } else if (e.k == formula::EV::K::Lambda) {
      target = Literal(Value::Error(core::Err::Calc));
    }
    // a large range or array stays as written
  }
  current_cell_ = saved;
  steps.push_back(EvalStep{"=" + formula::ToA1(work, origin, this), 0, 0});
  return steps;
}

}  // namespace yc::engine

namespace yc::engine {

bool Document::CutHoldsTable(uint32_t sheet, const Rect& cells) const {
  const Sheet* s = S(sheet);
  if (!s || s->tables->empty()) return false;
  return std::any_of(s->tables->begin(), s->tables->end(), [&](const model::Table& t) { return cells.Contains(t.range); });
}

}  // namespace yc::engine
