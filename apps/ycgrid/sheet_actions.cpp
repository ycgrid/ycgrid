// SPDX-License-Identifier: Apache-2.0
// sheet_actions.cpp - engine operations on the current selection (shared by the ribbon, shortcuts, context menus and the grid)
#include "app_state.h"
#include "model/cell_layout.h"
#include "commands/command_registry.h"
#include "core/utf8.h"
#include "frame/frame_context.h"
#include "settings.h"
#include "trust.h"
#include "screenshot.h"
#include "core/i18n.h"
#include "error_log.h"
#include "io/clip_bytes.h"

#include "engine/navigate.h"
#include "engine/tile_iter.h"
#include "fonts/cell_fonts.h"
#include "fonts/fonts.h"
#include "formula/datetime.h"
#include "formula/functions.h"
#include "formula/numfmt.h"
#include "formula/parser.h"

#include "imgui.h"

#include <algorithm>
#include <cmath>
#include <cstring>
#include <map>
#include <sstream>
#include <tuple>
#include <unordered_set>

namespace yc::app {

using engine::Document;

namespace {
// the cells every merged cell of the sheet lies in (nothing when it has none): an area outside them touches none
Rect MergesBounds(const model::Sheet& sh) {
  Rect all{UINT32_MAX, UINT32_MAX, 0, 0};
  for (const Rect& m : *sh.merges) all = Rect{std::min(all.r0, m.r0), std::min(all.c0, m.c0), std::max(all.r1, m.r1), std::max(all.c1, m.c1)};
  return all;
}

// one area of the selection as the commands take it
Rect AreaAsTaken(const model::Sheet& sh, const render::Selection& sel, Rect a, const Rect& merged) {
  if (sel.mode == render::SelectMode::Rows || sel.mode == render::SelectMode::All) {
    a.c0 = 0;
    a.c1 = sh.col_limit - 1;
  }
  if (sel.mode == render::SelectMode::Cols || sel.mode == render::SelectMode::All) {
    a.r0 = 0;
    a.r1 = sh.row_limit - 1;
  }
  // expand to the whole merged area: not whole rows or columns, nor an area kept as it was made (Excel 16, measured by
  // clicks 2026-12-01: Delete over row 4 that cuts B3:C4 merged is refused, Ctrl+B formats row 4 alone; grown to rows
  // 3:4, Delete cleared rows nobody selected)
  const bool lines = (a.c0 == 0 && a.c1 >= sh.col_limit - 1) || (a.r0 == 0 && a.r1 >= sh.row_limit - 1);
  const bool grows = !lines && a.Intersects(merged) && !sel.AsIs(a);
  for (bool changed = grows; changed;) {
    changed = false;
    for (const Rect& m : *sh.merges) {
      if (a.Intersects(m) && !a.Contains(m)) {
        a = a.Union(m);
        changed = true;
      }
    }
  }
  return a;
}
}  // namespace

std::vector<Rect> SelAreas(AppState& s) {
  std::vector<Rect> out;
  const model::Sheet* sh = s.FocusSheet();
  if (!sh) return out;
  const auto& sel = s.FocusView().sel;
  out.reserve(sel.areas.size());
  const Rect merged = MergesBounds(*sh);
  for (const Rect& a : sel.areas) out.push_back(AreaAsTaken(*sh, sel, a, merged));
  return out;
}

// (the last area alone: asked in every frame, and the cells a filter shows, selected with Alt+;, are 100,000 areas)
Rect SelRect(AppState& s) {
  const model::Sheet* sh = s.FocusSheet();
  const auto& sel = s.FocusView().sel;
  return !sh || sel.areas.empty() ? Rect{} : AreaAsTaken(*sh, sel, sel.areas.back(), MergesBounds(*sh));
}

Rect SelRectOrCell(AppState& s) {
  const Rect r = SelRect(s);
  const model::Sheet* sh = s.FocusSheet();
  if (r.IsCell() || !sh || s.FocusView().sel.areas.size() != 1) return r;
  return std::find(sh->merges->begin(), sh->merges->end(), r) != sh->merges->end() ? Rect::Cell(r.r0, r.c0) : r;
}

namespace {

// a font's line height for one pixel of em size (its ascent + descent from the font file, as Windows and Excel measure
// it: Calibri 1.22, a script or CJK font more); a font that isn't installed uses the default font's
float LineHeightPerEm(const std::string& name, bool bold, bool italic) {
  static std::map<std::string, float> cache;
  std::string family = name;
  const auto& fams = ui::SystemFontFamilies();
  if (std::find(fams.begin(), fams.end(), family) == fams.end()) family = "Calibri";
  const std::string key = family + (bold ? "|b" : "|") + (italic ? "i" : "");
  if (auto it = cache.find(key); it != cache.end()) return it->second;
  float ratio = 1.0f;
  if (HDC dc = ::CreateCompatibleDC(nullptr)) {
    const std::wstring w = FromUtf8(family);
    HFONT f = ::CreateFontW(-100, 0, 0, 0, bold ? FW_BOLD : FW_NORMAL, italic, FALSE, FALSE, DEFAULT_CHARSET, OUT_TT_PRECIS, CLIP_DEFAULT_PRECIS,
                            CLEARTYPE_QUALITY, DEFAULT_PITCH, w.c_str());
    if (f) {
      HGDIOBJ old = ::SelectObject(dc, f);
      TEXTMETRICW tm{};
      if (::GetTextMetricsW(dc, &tm) && tm.tmHeight > 0) ratio = static_cast<float>(tm.tmHeight) / 100.0f;
      ::SelectObject(dc, old);
      ::DeleteObject(f);
    }
    ::DeleteDC(dc);
  }
  cache[key] = ratio;
  return ratio;
}

// the height of a cell's text at px (the em size): its lines times the font's own line height, so a taller font
// such as a CJK or script font needs a taller row at the same size, as in Excel
float TextBlockHeight(ImFont* font, float px, float wrap_w, const std::string& text, const std::string& name, bool bold, bool italic) {
  const ImVec2 ts = font->CalcTextSizeA(px, FLT_MAX, wrap_w, text.c_str());
  const float lines = std::max(1.0f, std::round(ts.y / std::max(1.0f, px)));
  // each line takes a whole one-line row (its pixels and the 2 around them): Excel 16 fits wrapped Calibri 11 at a
  // multiple of one line's height (measured: 29, 43.5, 58, 72.5 for 2 to 5 lines where one line is 14.5), where
  // the lines rounded together came 1.5 points short at two lines and 3.5 at five. The caller adds the last 2
  const float line = std::ceil(std::max(px, px * LineHeightPerEm(name, bold, italic))) + 2.0f;
  return lines * line - 2.0f;
}

// Excel: a row that sizes itself fits its text again after a change (wrapped text, line breaks, a bigger font).
// A row sizes itself when it has the standard height or exactly the height its text needed before the change; a
// height set by hand stays. restyle: the style change about to be made to areas; typed: the text about to go into
// (typed_r, typed_c). Returns the rows whose height changes, with their new heights.
std::vector<std::pair<uint32_t, int32_t>> RowsToFit(AppState& s, uint32_t sheet, const std::vector<Rect>& areas,
                                                    const std::function<void(model::Style&)>* restyle, const std::string* typed = nullptr,
                                                    uint32_t typed_r = 0, uint32_t typed_c = 0, const std::string* new_font = nullptr,
                                                    bool cleared = false, bool cleared_formats = false,
                                                    const std::map<uint64_t, std::string>* writes = nullptr, bool entry = false) {
  std::vector<std::pair<uint32_t, int32_t>> out;
  const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr;
  // a protected sheet keeps its row heights unless it lets the user format rows, or an entry into its unlocked cells
  // grows them (Excel 16, measured by keys 2026-12-13: x, Alt+Enter, y typed into an unlocked cell)
  if (!sh || (sh->protection->on && !sh->protection->format_rows && !entry)) return out;
  const model::StyleTable& styles = *s.snap->wb.styles;
  // (many areas, the rows a filter shows of a long list: by their first rows, and how far down the areas up to each
  // reach. Every area asked for every cell measured was a second of a frame with 120,000 of them)
  std::vector<uint32_t> by_row;
  std::vector<uint32_t> reach;
  if (areas.size() > 16) {
    by_row.resize(areas.size());
    for (uint32_t i = 0; i < by_row.size(); ++i) by_row[i] = i;
    std::sort(by_row.begin(), by_row.end(), [&](uint32_t a, uint32_t b) { return areas[a].r0 < areas[b].r0; });
    reach.resize(areas.size());
    uint32_t deepest = 0;
    for (size_t k = 0; k < by_row.size(); ++k) reach[k] = deepest = std::max(deepest, areas[by_row[k]].r1);
  }
  auto in_areas = [&](uint32_t r, uint32_t c) {
    if (by_row.empty()) {
      for (const Rect& a : areas) {
        if (a.Contains(r, c)) return true;
      }
      return false;
    }
    size_t k = static_cast<size_t>(std::upper_bound(by_row.begin(), by_row.end(), r, [&](uint32_t row, uint32_t i) { return row < areas[i].r0; }) - by_row.begin());
    while (k-- > 0 && reach[k] >= r) {
      if (areas[by_row[k]].Contains(r, c)) return true;
    }
    return false;
  };
  int cells = 0;  // cells measured: a big selection stops early (the rows done so far still fit)
  // the columns' styles by style, a few columns each (one of them empty in a row is enough to measure the style there)
  std::vector<std::pair<uint32_t, std::vector<uint32_t>>> col_groups;
  for (const auto& [col, sid] : *sh->col_styles) {
    if (!sid) continue;
    auto g = std::find_if(col_groups.begin(), col_groups.end(), [&](const auto& x) { return x.first == sid; });
    if (g == col_groups.end()) {
      if (col_groups.size() >= 64) continue;
      col_groups.push_back({sid, {}});
      g = col_groups.end() - 1;
    }
    if (g->second.size() < 16) g->second.push_back(col);
  }
  auto measure = [&](uint32_t row, bool after) {
    float best = 0;
    auto cell = [&](uint32_t col, model::Style st, const std::string& text, bool numeric) {
      const bool changed = after && restyle && in_areas(row, col);
      if (changed) (*restyle)(st);
      if (st.rotation || text.empty()) return;  // rotated text: AutoFit Row Height measures it
      // a font name chosen in Format Cells may not be in the table yet: measured by its name
      ImFont* font = ui::CellFont(changed && new_font ? *new_font : styles.FontName(st), st.bold, st.italic);
      const float px = styles.FontSize(st) * (96.0f / 72.0f);
      const float wrap_w = (st.wrap || model::SpreadsText(st)) && !numeric ? std::max(1.0f, static_cast<float>(sh->cols->Size(col)) - 8.0f) : 0.0f;
      best = std::max(best, TextBlockHeight(font, px, wrap_w, text, changed && new_font ? *new_font : styles.FontName(st), st.bold, st.italic));
    };
    if (sh->has_used) {
      engine::ForEachValueRowMajor(*sh, Rect{row, sh->used.c0, row, sh->used.c1}, [&](uint32_t, uint32_t col, const core::Value& v) {
        for (const Rect& m : *sh->merges) {
          if (m.Contains(row, col) && !m.IsCell()) return true;
        }
        // the typed text is measured below (a formula's result isn't known yet: the old one stands in)
        if (after && typed && row == typed_r && col == typed_c && !formula::LooksLikeFormula(*typed)) return true;
        if (after && writes && writes->count((uint64_t{row} << 16) | col)) return true;  // (below too)
        // cells being cleared (cleared: areas are what Delete or Clear empties) keep one line of their font, or of
        // the standard one when their formats go too (Excel 16: a 28 pt cell cleared keeps its row's 39 points)
        if (after && cleared && in_areas(row, col)) {
          cell(col, cleared_formats ? styles.Get(0) : styles.Get(sh->GetStyle(row, col)), "x", false);
          return ++cells < 200000;
        }
        const model::Style& st = styles.Get(sh->GetStyle(row, col));
        cell(col, st, render::FormatCellText(*s.snap, st, v, -1, nullptr, nullptr, nullptr), v.IsNumeric());
        return ++cells < 200000;
      });
      // an empty cell sizes its row by its font too, one line of it: a row grown by a bigger font over empty cells fits
      // again once they are cleared or their font is set back (Excel 16, measured 2026-12-08, data_diff seed 930:
      // Font.Size = 16 on E5:F6, then Clear, ClearFormats or Font.Size = 11 gives row 5 the standard height, and
      // ClearFormats on E5 alone keeps F5's). Each style is measured once a row: a row of bordered cells is one style
      std::vector<std::pair<uint32_t, bool>> seen;
      engine::ForEachCellInTiles(sh->meta, Rect{row, sh->used.c0, row, sh->used.c1}, [&](uint32_t, uint32_t col, const model::MetaTile& t, uint32_t i) {
        const uint32_t sid = t.style[i];
        if (!sid || cells >= 200000 || !sh->IsEmptyCell(row, col)) return;
        if (after && typed && row == typed_r && col == typed_c) return;
        if (after && writes && writes->count((uint64_t{row} << 16) | col)) return;
        for (const Rect& m : *sh->merges) {
          if (m.Contains(row, col) && !m.IsCell()) return;
        }
        const bool gone = after && cleared && in_areas(row, col);
        const bool changed = after && restyle && in_areas(row, col);
        const uint32_t key = gone && cleared_formats ? 0 : sid;
        if (std::find(seen.begin(), seen.end(), std::make_pair(key, changed)) != seen.end()) return;
        seen.emplace_back(key, changed);
        ++cells;
        cell(col, styles.Get(key), "x", false);
      });
      // and so does a row's or a column's font in the row's empty cells without a style of their own (a row's style
      // before the columns', as GetStyle): Font.Size = 16 on columns B:C grows every row (Excel 16, measured
      // 2026-12-08), and Cells.Clear takes it back; read as "sized by hand", the rows kept it (data_diff seed 930)
      auto line = [&](uint32_t sid, uint32_t col) {
        if (cells >= 200000) return;
        const bool gone = after && cleared && in_areas(row, col);
        const bool changed = after && restyle && in_areas(row, col);
        const uint32_t key = gone && cleared_formats ? 0 : sid;
        if (std::find(seen.begin(), seen.end(), std::make_pair(key, changed)) != seen.end()) return;
        seen.emplace_back(key, changed);
        ++cells;
        cell(col, styles.Get(key), "x", false);
      };
      auto bare = [&](uint32_t col) { return !sh->GetOwnStyle(row, col) && sh->IsEmptyCell(row, col); };
      if (const auto it = sh->row_styles->find(row); it != sh->row_styles->end()) {
        for (uint32_t col = sh->used.c0; col <= sh->used.c1 + 1 && col < core::kMaxCols; ++col) {
          if (bare(col)) {
            line(it->second, col);
            break;
          }
        }
      } else {
        for (const auto& [sid, cols] : col_groups) {
          for (const uint32_t col : cols) {
            if (bare(col)) {
              line(sid, col);
              break;
            }
          }
        }
      }
      // whole lines being formatted: their empty cells take the change too (no line style of their own yet)
      if (after && (restyle || cleared)) {
        for (const Rect& a : areas) {
          if (!a.Contains(row, a.c0) || !(a.r0 == 0 && a.r1 + 1 >= sh->row_limit) && !(a.c0 == 0 && a.c1 + 1 >= core::kMaxCols)) continue;
          for (uint32_t col = a.c0, k = 0; col <= a.c1 && k < 16; ++col, ++k) {
            if (bare(col)) {
              line(sh->GetStyle(row, col), col);
              break;
            }
          }
        }
      }
    }
    if (after && typed && row == typed_r && !formula::LooksLikeFormula(*typed)) {
      model::Style st = styles.Get(sh->GetStyle(typed_r, typed_c));
      if (typed->find('\n') != std::string::npos) st.wrap = true;  // CommitEdit turns Wrap Text on for line breaks
      cell(typed_c, st, *typed, false);
    }
    if (after && writes) {  // what a script writes into the row: each value's text (an empty cell keeps one line)
      for (auto it = writes->lower_bound(uint64_t{row} << 16); it != writes->end() && (it->first >> 16) == row; ++it) {
        const uint32_t col = static_cast<uint32_t>(it->first & 0xFFFF);
        cell(col, styles.Get(sh->GetStyle(row, col)), it->second.empty() ? std::string("x") : it->second, false);
      }
    }
    const int32_t def = sh->rows->default_size();
    return best > 0 ? std::max(def, static_cast<int32_t>(std::ceil(best)) + 2) : def;
  };
  int budget = 2000;  // rows measured (a whole-column selection fits the used rows only)
  for (const Rect& a : areas) {
    uint32_t r0 = a.r0, r1 = a.r1;
    if (!typed && !writes) {
      if (!sh->has_used) break;
      r0 = std::max(r0, sh->used.r0);
      r1 = std::min(r1, sh->used.r1);
    }
    for (uint32_t row = r0; r0 <= r1 && row <= r1; ++row) {
      if (--budget < 0 || cells >= 200000) return out;
      if (sh->rows->IsHidden(row)) continue;
      const int32_t cur = sh->rows->Size(row);
      if (sh->rows->IsCustom(row) && cur != measure(row, false)) continue;  // a height set by hand
      const int32_t want = measure(row, true);
      if (want != cur) out.emplace_back(row, want);
    }
  }
  return out;
}

}  // namespace

// whether an area holds part of a merged cell, not all of it
static bool CutsMerge(const model::Sheet& sh, const std::vector<Rect>& areas) {
  for (const Rect& m : *sh.merges) {
    for (const Rect& a : areas) {
      if (a.Intersects(m) && !a.Contains(m)) return true;
    }
  }
  return false;
}

// the areas without the merged cells they cut: whole rows or columns, and a Shift+click's area, leave those as they are
using engine::WithoutCutMerges;

std::vector<Rect> FormatAreas(AppState& s) {
  std::vector<Rect> areas = SelAreas(s);
  if (const model::Sheet* sh = s.snap ? s.snap->Sheet(s.focus_sheet) : nullptr; sh && !areas.empty()) {
    for (Rect& a : areas) a.r1 = std::min(a.r1, sh->row_limit - 1);
    // (cells selected before the lines: the lines cut merged cells as cells do, and they are formatted; Excel 16, measured
    // by keys 2026-12-01: A1 and Ctrl+click on column B's header, Ctrl+B over B3:C4 merged makes B3:B4 bold)
    // (first as Excel lists them: Shift+Tab into the cells keeps B6,B:B, where the grid moved the active area last; key_diff
    // seed 7932)
    size_t at = 0;
    const auto& sel = s.FocusView().sel;
    if (const std::vector<Rect> order = render::AreasInExcelOrder(sel); !order.empty() && sel.areas.size() == areas.size()) {
      const auto it = std::find(sel.areas.begin(), sel.areas.end(), order.front());
      if (it != sel.areas.end()) at = static_cast<size_t>(it - sel.areas.begin());
    }
    const Rect& first = areas[at];
    const bool lines_first = areas.size() == 1 || first.c1 >= core::kMaxCols - 1 || first.r1 >= sh->row_limit - 1 || CutsMerge(*sh, {first});
    // (and the columns hidden in it, while the filter hides rows: Excel 16, measured through ExecuteMso; feature walk f4-1)
    areas = engine::FilterVisibleCells(*sh, lines_first ? WithoutCutMerges(*sh, std::move(areas)) : std::move(areas), true);
    // the runs of whole rows a filter shows are whole rows still, and leave the merged cells they cut alone: rows 2:3
    // over A1:A2 merged select 1:3, and with row 2 filtered out Bold and the borders keep off A1:A2 (Excel 16, measured
    // through ExecuteMso, data_diff seed 2601); a whole column's runs are blocks of cells and format it (A:A bolds A1)
    if (lines_first && !sh->merges->empty()) {
      std::vector<Rect> rows, rest;
      for (const Rect& a : areas) (a.c0 == 0 && a.c1 >= core::kMaxCols - 1 ? rows : rest).push_back(a);
      if (!rows.empty() && CutsMerge(*sh, rows)) {
        rows = WithoutCutMerges(*sh, std::move(rows));
        rest.insert(rest.end(), rows.begin(), rows.end());
        areas = std::move(rest);
      }
    }
  }
  return areas;
}

void ApplyStyle(AppState& s, const std::string& label, std::function<void(model::Style&)> fn) {
  if (!s.engine) return;
  EndCopyMode(s);  // Excel: formatting cells ends cut / copy mode (a later Enter mustn't paste over the selection)
  const auto areas = FormatAreas(s);
  const uint32_t sheet = s.focus_sheet;
  const auto fit = RowsToFit(s, sheet, areas, &fn);
  const std::vector<uint32_t> group = GroupTargets(s, sheet);  // grouped sheets get the format too (Excel)
  s.engine->PostUser(label, [areas, sheet, fn, fit, group](Document& d) {
    for (const uint32_t g : group) {
      for (const Rect& a : areas) d.ModifyStyle(g, a, fn);
    }
    for (const auto& [row, h] : fit) d.FitRowHeight(sheet, row, h);
  });
}

int32_t OneLineRowHeight(AppState& s, const model::Style& st) {
  if (!s.snap) return 0;
  const model::StyleTable& styles = *s.snap->wb.styles;
  const std::string name = styles.FontName(st);
  const float px = styles.FontSize(st) * (96.0f / 72.0f);
  return static_cast<int32_t>(std::ceil(TextBlockHeight(ui::CellFont(name, st.bold, st.italic), px, 0.0f, "x", name, st.bold, st.italic))) + 2;
}

bool RowHasUnmergedCell(const model::Sheet& sh, const Rect& area, uint32_t r) {
  std::vector<std::pair<uint32_t, uint32_t>> spans;  // the area's columns merged cells take in row r
  for (const Rect& m : *sh.merges) {
    if (m.IsCell() || r < m.r0 || r > m.r1 || m.c1 < area.c0 || m.c0 > area.c1) continue;
    spans.emplace_back(std::max(m.c0, area.c0), std::min(m.c1, area.c1));
  }
  std::sort(spans.begin(), spans.end());
  uint64_t next = area.c0;  // the first column not yet covered
  for (const auto& [a, b] : spans) {
    if (a > next) return true;
    next = std::max<uint64_t>(next, uint64_t{b} + 1);
  }
  return next <= area.c1;
}

std::vector<std::pair<uint32_t, int32_t>> FitRowsForStyle(AppState& s, uint32_t sheet, const std::vector<Rect>& areas,
                                                          const std::function<void(model::Style&)>& restyle, const std::string* font) {
  return RowsToFit(s, sheet, areas, &restyle, nullptr, 0, 0, font);
}

// a row that sizes itself fits what is left once areas are cleared (Excel 16, measured 2026-11-28: two lines typed
// with Alt+Enter, then Delete, and the row is back at the standard height; ClearContents alike)
std::vector<std::pair<uint32_t, int32_t>> FitRowsAfterClear(AppState& s, uint32_t sheet, const std::vector<Rect>& areas, bool formats) {
  return RowsToFit(s, sheet, areas, nullptr, nullptr, 0, 0, nullptr, true, formats);
}

// a row that sizes itself fits the values a script writes (Excel 16's Range.Value, measured 2026-11-28: two lines
// replaced by "c" put the row back at the standard height)
std::vector<std::pair<uint32_t, int32_t>> FitRowsForWrite(AppState& s, uint32_t sheet, const Rect& rect, const std::map<uint64_t, std::string>& texts) {
  return RowsToFit(s, sheet, {rect}, nullptr, nullptr, 0, 0, nullptr, false, false, &texts);
}

namespace {

Rect AnchorOf(const model::Sheet& sh, uint32_t r, uint32_t c) {
  for (const Rect& m : *sh.merges) {
    if (m.Contains(r, c)) return m;
  }
  return Rect::Cell(r, c);
}

// Excel: missing closing parentheses are added when a formula is confirmed
std::string AutoCloseParens(std::string t) {
  if (t.size() < 2 || t[0] != '=') return t;
  int depth = 0;
  bool in_str = false;
  for (char ch : t) {
    if (ch == '"') in_str = !in_str;
    else if (!in_str && ch == '(') ++depth;
    else if (!in_str && ch == ')') --depth;
  }
  if (!in_str && depth > 0) t.append(static_cast<size_t>(depth), ')');
  return t;
}

// what Enter closes without asking: one function's parenthesis left open with nothing opened after it (=SUM(A1:B1,
// =ROUND(A1); every other one left open is a typo Formula AutoCorrect offers to close (=(1+2, =SUM((1+2),
// =SUM(A1,SUM(B1): Excel 16, measured by keys 2026-11-29)
std::string AutoCloseParensQuietly(std::string t) {
  if (t.size() < 2 || t[0] != '=') return t;
  int depth = 0;
  bool in_str = false;
  size_t last_open = std::string::npos;
  for (size_t i = 0; i < t.size(); ++i) {
    const char ch = t[i];
    if (ch == '"') in_str = !in_str;
    else if (!in_str && ch == '(') ++depth, last_open = i;
    else if (!in_str && ch == ')') --depth;
  }
  if (in_str || depth != 1 || last_open == std::string::npos || last_open == 0) return t;
  const unsigned char before = static_cast<unsigned char>(t[last_open - 1]);
  if (!(std::isalnum(before) || before == '_' || before == '.')) return t;  // a group's parenthesis, not a function's
  int d = 0;  // the one left open must be the last opened: nothing nested after it is closed
  for (size_t i = last_open; i < t.size(); ++i) {
    if (t[i] == '(') ++d;
    else if (t[i] == ')') --d;
  }
  return d == 1 ? t + ")" : t;
}

// move: 1 Enter, 2 Shift+Enter, 3 Tab, 4 Shift+Tab, 5-8 an arrow key (down, up, right, left) that ended the entry
// Tab in a table's last cell (render::TabTarget's add_row, on the sheet or after an entry): a row at the table's end,
// the active cell already on the row's first cell (Excel)
void AddTableRowAfterTab(AppState& s, uint32_t sheet_id, int64_t table) {
  if (table < 0 || !s.engine || RefuseReadOnlyUi(s)) return;
  const uint32_t id = static_cast<uint32_t>(table);
  s.engine->PostUser(TR("Insert Table Rows"), [sheet_id, id](Document& d) { d.TableInsertRow(sheet_id, id, -1, true); });
}

}  // namespace

void ProtectionCellRules(const model::Sheet& sh, const model::StyleTable* styles, std::function<bool(uint32_t, uint32_t)>* unlocked,
                         std::function<bool(uint32_t, uint32_t)>* selectable) {
  *unlocked = nullptr;
  *selectable = nullptr;
  const model::SheetProtection& prot = *sh.protection;
  if (!prot.on || !styles) return;
  const model::Sheet* p = &sh;
  const bool sel_locked = prot.select_locked && prot.select_unlocked, sel_unlocked = prot.select_unlocked;
  *unlocked = [p, styles](uint32_t r, uint32_t c) { return !styles->Get(p->GetStyle(r, c)).locked; };
  if (!sel_locked) *selectable = [p, styles, sel_unlocked](uint32_t r, uint32_t c) { return sel_unlocked && !styles->Get(p->GetStyle(r, c)).locked; };
}

namespace {

// Before an entry ends: the sheet Enter and Tab move over after it. A table grows by the row the entry makes under it (A7
// under A1:D6, Shift+Tab: D6; D7, Tab: A8), and not by a column it makes (E2, Tab: F2, Shift+Enter: E1; Excel 16, measured
// by keys 2026-12-01). Worked out from the sheet before the entry: the snapshot with the entry is out or not yet, and the
// move went one way or the other by that (found under load)
std::shared_ptr<const model::Sheet> SheetToMoveOver(const AppState& s, uint32_t sheet, uint32_t r, uint32_t c, const std::string& text, bool* grew) {
  const std::shared_ptr<const engine::Snapshot> now = s.engine ? s.engine->Current() : s.snap;
  const model::Sheet* sh = now ? now->Sheet(sheet) : nullptr;
  if (!sh) return nullptr;
  auto out = std::make_shared<model::Sheet>(*sh);
  if (text.empty() || text[0] == '=' || sh->protection->on) return out;
  for (size_t k = 0; k < sh->tables->size(); ++k) {
    const model::Table& t = (*sh->tables)[k];
    if (t.totals || r != t.range.r1 + 1 || c < t.range.c0 || c > t.range.c1) continue;
    bool free = true;
    for (uint32_t x = t.range.c0; x <= t.range.c1 && free; ++x) free = x == c || sh->IsEmptyCell(r, x);
    if (free) out->tables.mut()[k].range.r1 = r, *grew = true;
    break;
  }
  return out;
}

// before: SheetToMoveOver, taken before the entry ended; grew: the entry makes a row of the table, whose last cell adds none more
// (D7 under A1:D6, Tab: A8 and no row 8, measured)
void MoveActive(AppState& s, int move, std::shared_ptr<const model::Sheet> before = nullptr, bool grew = false) {
  if (move == 0) return;
  const std::shared_ptr<const engine::Snapshot> now = s.engine ? s.engine->Current() : s.snap;
  const model::Sheet* sh = before && before->id == s.focus_sheet ? before.get() : now ? now->Sheet(s.focus_sheet) : nullptr;
  if (!sh) return;
  // every row or every column hidden: Enter and Tab after an entry leave the active cell where it is; with every row
  // hidden Up and Down don't move it and Left and Right go to the next shown column, as on the sheet (Excel 16, measured
  // by keys 2026-12-15, key_diff seed 11201: 7, Left in B1 is A1, 7, Right C1; "no arrow moves it" had been written from
  // Up and Down alone); with every column hidden Down and Up still go on
  const bool no_rows = sh->rows->Offset(sh->row_limit) == 0, no_cols = sh->cols->Offset(sh->col_limit) == 0;
  if ((no_rows && (move < 5 || move - 4 <= 2)) || (no_cols && move < 5)) return;
  auto& v = s.FocusView();
  auto& sel = v.sel;
  // an arrow that pointed into a merged cell during the entry: Enter and Shift+Enter go on from the edited cell's row in
  // the column it came in by, Tab and Shift+Tab from the edited cell's column in its row, past the merged cell they land
  // in (Excel 16, measured by keys 2026-12-06, key_diff seeds 7926 and 7929, 161 sequences: = Left in D3 beside B3:C4,
  // Enter is C5, Shift+Enter C2, Tab E3; = Up in B5 under it, Tab is D4; = click B2, Down in H6, Enter is B7, Tab I3)
  const bool from_set = s.edit.kp_from_set && sel.areas.size() == 1 && SelRect(s) == AnchorOf(*sh, s.edit.r, s.edit.c);
  // within a selection of more than one cell Enter and Tab move as usual, and the arrows after them leave from that place
  // (Selection::pt_r; Excel 16, measured by keys 2026-12-14, key_diff seed 8601)
  const bool from_kept = s.edit.kp_from_set && !from_set && move <= 4;
  const uint32_t from_r = s.edit.kp_from_r, from_c = s.edit.kp_from_c;
  s.edit.kp_from_set = false;
  const Rect anchor = AnchorOf(*sh, sel.act_r, sel.act_c);
  // one visible row / column on from the edge of the (merged) active cell
  auto step = [&](int dir, const Rect& from, int64_t* r, int64_t* c) {
    if (dir == 1) *r = sh->rows->NextVisible(int64_t{from.r1} + 1, +1, sh->row_limit);
    if (dir == 2) *r = from.r0 == 0 ? -1 : sh->rows->NextVisible(int64_t{from.r0} - 1, -1, sh->row_limit);
    if (dir == 3) *c = sh->cols->NextVisible(int64_t{from.c1} + 1, +1, sh->col_limit);
    if (dir == 4) *c = from.c0 == 0 ? -1 : sh->cols->NextVisible(int64_t{from.c0} - 1, -1, sh->col_limit);
  };
  if (move >= 5) {
    // an arrow key ends the entry like a move (Excel): one cell that way, the selection collapses to it, no Tab chain.
    // The merged cell it leaves is the one at the place it starts from, as the grid's arrows (Selection::pt_r)
    const core::CellPos came = render::CameIn(*sh, sel);
    const bool vert = move - 4 <= 2;
    const Rect from = AnchorOf(*sh, vert ? sel.act_r : came.row, vert ? came.col : sel.act_c);
    int64_t r = came.row, c = came.col;
    step(move - 4, from, &r, &c);
    if (r < 0) r = from.Contains(came.row, came.col) ? came.row : sel.act_r;
    if (c < 0) c = from.Contains(came.row, came.col) ? came.col : sel.act_c;
    render::SelectLanding(*sh, v, r, c);
    sel.tab_from = UINT32_MAX;
    render::EnsureVisible(*sh, v, sel.act_r, sel.act_c);
    return;
  }
  const bool tab = move == 3 || move == 4;
  if (!tab) {
    // File > Options: After pressing Enter, move selection (and which way; Shift+Enter goes the other way)
    if (!Config().move_after_return) return;
    static const int kDir[4] = {1, 3, 2, 4};  // down, right, up, left
    static const int kBack[5] = {0, 2, 1, 4, 3};
    const int d = kDir[std::clamp(Config().move_after_return_dir, 0, 3)];
    move = move == 2 ? kBack[d] : d;
  }
  if (from_set) {
    const bool vertical = move <= 2;
    render::SelectLanding(*sh, v, vertical ? s.edit.r : s.edit.kp_from_r, vertical ? s.edit.kp_from_c : s.edit.c);
  }
  const Rect a = SelRect(s);
  std::function<bool(uint32_t, uint32_t)> unlocked, selectable;
  ProtectionCellRules(*sh, &now->wb.styles.get(), &unlocked, &selectable);
  if (tab && sel.areas.size() == 1 && (a.IsCell() || a == anchor)) {
    // the sheet's own rules for Tab (a protected sheet's unlocked cells, a table's rows), as Tab on the sheet does
    uint32_t tr = 0, tc = 0;
    int64_t add_row = -1;
    if (render::TabTarget(*sh, sel.act_r, sel.act_c, move == 4, unlocked, selectable, &tr, &tc, &add_row)) {
      // Tab over a table's row end goes on with the chain Enter returns by (Excel 16, measured by keys 2026-12-01: Tab
      // from D3 to A4 of a table, then Enter is D5)
      if (!unlocked) sel.NoteTab(move == 3);
      render::SelectCell(v, tr, tc, false);
      if (unlocked) sel.tab_from = UINT32_MAX;
      else sel.NoteTabDone();
      AddTableRowAfterTab(s, sh->id, grew ? -1 : add_row);
      render::EnsureVisible(*sh, v, sel.act_r, sel.act_c);
      return;
    }
    if (unlocked) return;  // a protected sheet without another unlocked cell: the active cell stays
  }
  // Enter and Tab on the sheet and after an entry move alike: an entry's own rule went onto the hidden rows of a
  // filtered list and walked whole rows and columns within the used range
  if (selectable) render::WalkSelectable(*sh, v, move, false, selectable);
  else render::StepInSelection(*sh, v, move, tab, tab ? unlocked : std::function<bool(uint32_t, uint32_t)>{});
  if (from_kept && !sel.IsSingleCell()) sel.pt_r = from_r, sel.pt_c = from_c;
}

}  // namespace

bool EditHasTextSelection(const AppState& s) {
  const auto& e = s.edit;
  return e.active && e.sel_start != e.sel_end && !(e.text.size() > 0 && e.text[0] == '=');
}

bool EditSelectionFormat(AppState& s, const std::function<void(model::RichRun&, const model::RunFont& at_start)>& fn) {
  if (!EditHasTextSelection(s)) return false;
  auto& e = s.edit;
  const size_t b0 = static_cast<size_t>(std::clamp(std::min(e.sel_start, e.sel_end), 0, static_cast<int>(e.text.size())));
  const size_t b1 = static_cast<size_t>(std::clamp(std::max(e.sel_start, e.sel_end), 0, static_cast<int>(e.text.size())));
  model::RichText rt = model::RemapRuns(s.edit_rich, e.text);
  const size_t a = model::CharCount(std::string_view(e.text).substr(0, b0)), n = model::CharCount(std::string_view(e.text).substr(b0, b1 - b0));
  const model::Sheet* sh = s.snap ? s.snap->Sheet(e.sheet) : nullptr;
  const model::Style cell = sh ? s.snap->wb.styles->Get(sh->GetStyle(e.r, e.c)) : model::Style{};
  const model::RunFont at = model::ResolveRunFont(*s.snap->wb.styles, cell, model::RunAt(rt, a));
  model::ApplyToChars(&rt, a, n, [&](model::RichRun& r) { fn(r, at); });
  s.edit_rich = std::move(rt);
  e.focus_request = true;
  return true;
}

// a cell that shows a value a dynamic array spilled (not its anchor, not an array entered with Ctrl+Shift+Enter)
static bool SpilledValueAt(const AppState& s, uint32_t sheet, uint32_t r, uint32_t c) {
  const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr;
  if (!sh || sh->spills->empty() || sh->GetFormula(r, c)) return false;
  uint32_t ar = 0, ac = 0;
  const model::SpillRange* sp = sh->SpillAt(r, c, &ar, &ac);
  return sp && !sp->cse && (ar != r || ac != c);
}

void StartEdit(AppState& s, bool replace, std::string initial, bool in_formula_bar) {
  const model::Sheet* sh = s.FocusSheet();
  if (!sh || !s.snap) return;
  // F2 shows the cell as the entries before it left it: while the engine still takes them it waits, as a key typed
  // ahead does (finder f22-5: 50 Enter, Up, F2 opened an empty editor under a recalculation and 1 Enter left 1)
  if (!replace && DeferWhileEngineBusy(s, [in_formula_bar](AppState& st) { StartEdit(st, false, {}, in_formula_bar); }, true)) return;
  const auto& sel = s.FocusView().sel;
  const Rect anchor = AnchorOf(*sh, sel.act_r, sel.act_c);
  // the inner corner of a merged cell Ctrl+. went to takes no entry: 7 typed there and Enter change nothing and go on
  // below the merged cell (Excel 16, measured by keys 2026-12-16, key_diff seed 11001)
  if (sel.corner_r == sel.act_r && sel.corner_c == sel.act_c && (anchor.r0 != sel.act_r || anchor.c0 != sel.act_c)) return;
  if (RefuseLockedEdit(s, s.focus_sheet, anchor.r0, anchor.c0)) return;  // protected sheet: like Excel, refuse before typing
  if (trust::InProtectedView()) return trust::ProtectedViewBlocked(s);  // Protected View: no cell goes into editing
  if (!s.operator_mode) {  // read-only mode: no cell goes into editing; clicking and selecting still work
    s.SetStatus(TR("Read-only mode: the sheet can't be changed. Turn on Trading > Operator Mode to edit."), 5.0);
    return;
  }
  auto& e = s.edit;
  e = render::EditState{};
  s.edit_selection = SelectionContext(s);
  e.active = true;
  e.sheet = s.focus_sheet;
  e.r = anchor.r0;
  e.c = anchor.c0;
  e.r1c1 = Config().r1c1;
  e.view_id = s.focus_win;
  e.text = replace ? std::move(initial) : engine::InputTextOf(s.snap->wb, e.sheet, e.r, e.c, e.r1c1);
  uint32_t ar = 0, ac = 0;
  if (!replace && ArrayFormulaAt(s, e.sheet, e.r, e.c, &ar, &ac)) e.text = engine::FormulaTextOf(s.snap->wb, e.sheet, ar, ac, e.r1c1);
  // a value a dynamic array spilled: the editor starts empty, and Enter without typing leaves the array alone (Excel 16,
  // measured by keys 2026-12-01: F2, Enter on F2 of =SEQUENCE(3) in F1 changes nothing, F2, 5, Enter puts 5 there); the
  // value was put back as a constant and the array showed #SPILL!
  else if (!replace && SpilledValueAt(s, e.sheet, e.r, e.c)) e.text.clear();
  e.original = e.text;
  // the fonts inside the text come along (typing over the cell starts plain)
  s.edit_rich = model::RichText{};
  if (!replace) {
    auto it = sh->rich->find((uint64_t{e.r} << 16) | e.c);
    const core::Value& v = sh->GetValue(e.r, e.c);
    if (it != sh->rich->end() && v.IsString() && v.str() == it->second.text) s.edit_rich = it->second;
  }
  e.enter_mode = replace;
  e.focus_request = true;
  e.cursor_to_end = true;
  e.in_formula_bar = in_formula_bar;
  e.caret = static_cast<int>(e.text.size());
  // a percent cell: a number typed is a percentage, Excel's automatic percent entry; the % goes in after the first digit
  // with the caret before it, and stays when the entry turns out not to be a number (Excel 16, measured: 5 then 1
  // shows 51%, 5a is the text 5a%). The text that starts an entry can hold several characters at once (a Chinese IME
  // commits 12.5% together): one with its own % gets none more, or it was the text 12.5%%
  if (replace && !e.text.empty() && e.text[0] >= '0' && e.text[0] <= '9' && e.text.find('%') == std::string::npos) {
    const std::string code = s.snap->wb.styles->NumberFormat(s.snap->wb.styles->Get(sh->GetStyle(e.r, e.c)));
    if (formula::IsPercentFormat(code)) {
      e.text += '%';
      e.pending_caret = e.caret;
      e.cursor_to_end = false;
      e.auto_pct = true;
    }
  }
  // Ctrl+Z in the editor: typing over a cell is one run from the cell's own content (Excel 16, measured: abc, Ctrl+Z,
  // Enter keeps 10); editing it starts with nothing to take back
  if (replace) {
    e.undo.push_back(render::EditState::UndoStep{engine::InputTextOf(s.snap->wb, e.sheet, e.r, e.c, e.r1c1), 0, 0});
    e.undo.back().caret = static_cast<int>(e.undo.back().text.size());
    e.undo_run = true;
  }
  e.undo_last = e.text;
  e.undo_last_caret = e.pending_caret >= 0 ? e.pending_caret : e.caret;
  e.autocomplete = Config().enable_autocomplete;
  e.formula_list = Config().formula_autocomplete;
  e.formula_tips = Config().function_tooltips;
  EndCopyMode(s);  // Excel: typing in a cell ends cut / copy mode
  render::EnsureVisible(*sh, s.FocusView(), e.r, e.c);
}

const model::SpillRange* ArrayFormulaAt(const AppState& s, uint32_t sheet, uint32_t r, uint32_t c, uint32_t* anchor_r, uint32_t* anchor_c) {
  const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr;
  if (!sh || sh->spills->empty()) return nullptr;
  const model::SpillRange* sp = sh->SpillAt(r, c, anchor_r, anchor_c);
  return sp && sp->cse ? sp : nullptr;
}

bool RefusePartOfArray(AppState& s, uint32_t sheet, const std::vector<Rect>& areas) {
  const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr;
  if (!sh || sh->spills->empty()) return false;
  for (const auto& [k, sp] : *sh->spills) {
    if (!sp.cse) continue;
    for (const Rect& a : areas) {
      if (a.Intersects(sp.rect) && !a.Contains(sp.rect)) {
        s.ShowError("YCGrid", TR("You can't change part of an array."));
        return true;
      }
    }
  }
  return false;
}

// Ctrl+Enter fills the selection from the active cell. An entry that grew a table over the active cell made it a
// header, whose text is the entry's as text: the fill then starts from the first cell of the selection that isn't a
// header, typed again there, so the data cells get the entry as typed (1 Ctrl+Enter over E2:E6 beside a table: E2 the
// header "1", E3:E6 the number 1, Excel 16 measured by keys); the header is made text again at Commit
// Ctrl+Enter over merged cells writes each merged cell's first cell only, its other cells keep what they hold (Excel
// 16, measured by keys 2026-11-29: 7 over B2:C4 with B3:C4 merged fills B2, C2 and B3); they took the entry too (engine::WithoutMergedTails)
static bool FillSourceCell(Document& d, uint32_t sheet, const std::vector<Rect>& areas, std::string_view text, bool r1c1, uint32_t* r, uint32_t* c) {
  const model::Sheet* s = d.S(sheet);
  if (!s || s->tables->empty()) return true;
  auto header = [&](uint32_t hr, uint32_t hc) {
    for (const model::Table& t : *s->tables) {
      if (t.header && t.range.r0 == hr && t.range.c0 <= hc && hc <= t.range.c1) return true;
    }
    return false;
  };
  if (!header(*r, *c)) return true;
  for (const Rect& a : areas) {
    for (uint32_t rr = a.r0; rr <= a.r1 && rr - a.r0 < 2; ++rr) {  // a table's header row is one row
      for (uint32_t cc = a.c0; cc <= a.c1; ++cc) {
        if (header(rr, cc)) continue;
        std::string ignored;
        // (the formula as the active cell has it, moved to this cell: =A1*2 in A1 is =A2*2 in A2)
        std::string moved(text);
        if (!r1c1 && moved.size() > 1 && moved[0] == '=') moved = "=" + formula::MoveRelativeText(moved.substr(1), core::CellPos{*r, *c}, core::CellPos{rr, cc}, &d);
        if (!d.SetInput(sheet, rr, cc, moved, &ignored, engine::kSrcUser, r1c1)) return false;
        *r = rr, *c = cc;
        return true;
      }
    }
  }
  return true;  // every cell filled is a header: they all take the active cell's text
}

// Ctrl+Enter: the format the entry gave its cell (5%, a date, =TODAY()) goes to every cell filled, as in Excel
void FillEntryFormat(Document& d, uint32_t sheet, uint32_t r, uint32_t c, uint32_t before, const std::vector<Rect>& areas, const std::string& text) {
  const model::Sheet* s = d.S(sheet);
  if (!s) return;
  // a text entry carries the active cell's bold, italic and underline into every cell (Excel 16, measured by keys
  // 2026-12-12, finder f17-7: xy Ctrl+Entered from a bold A1 over A1:B3 bolds them all, from a plain one takes B3's
  // underline away; a number entry leaves each cell its own font)
  if (!text.empty() && !formula::LooksLikeFormula(text) && formula::ParseInput(text).value.IsString()) {
    const model::Style act = d.wb().styles->Get(s->GetStyle(r, c));
    for (const Rect& a : areas) {
      d.ModifyStyle(sheet, a, [act](model::Style& x) {
        x.bold = act.bold;
        x.italic = act.italic;
        x.underline = act.underline;
      });
    }
    s = d.S(sheet);
    if (!s) return;
  }
  // every cell takes what the entry typed into it would: F2 on a 0% cell holding 50%, then Ctrl+Enter over it and a
  // General cell, makes both 0% (Excel 16, measured by keys 2026-12-06, key_diff seed 7928), though the active cell's
  // format didn't change; a cell in another format keeps it where typing would (TypedFormatReplaces)
  if (!text.empty() && !formula::LooksLikeFormula(text)) {
    const formula::InputParse p = formula::ParseInput(text);
    if (p.value.IsNumber() && !p.format.empty()) {
      const std::string fmt = p.format;
      const uint32_t id = d.wb_mut().styles.mut().InternString(fmt);
      for (const Rect& a : areas) {
        d.ModifyStyle(sheet, a, [&d, fmt, id](model::Style& x) {
          const std::string code = x.numfmt ? std::string(d.wb().styles->NumberFormat(x)) : std::string();
          if (x.numfmt != id && formula::TypedFormatReplaces(code, fmt)) x.numfmt = id;
        });
      }
      return;
    }
  }
  const uint32_t now = d.wb().styles->Get(s->GetStyle(r, c)).numfmt;
  if (now == before) return;
  for (const Rect& a : areas) {
    d.ModifyStyle(sheet, a, [now](model::Style& x) { x.numfmt = now; });
  }
}

// a number typed into a percent cell without its % is a percentage too, Excel's automatic percent entry (Excel 16,
// measured: .5 is 0.5%, and F2 on 10%, Backspace, Enter keeps 10%); only typing, never Range.Value from Python
static std::string PercentTyped(const AppState& s, const render::EditState& e, std::string text) {
  const model::Sheet* sh = s.snap ? s.snap->Sheet(e.sheet) : nullptr;
  if (!sh) return text;
  return formula::PercentEntry(text, s.snap->wb.styles->NumberFormat(s.snap->wb.styles->Get(sh->GetStyle(e.r, e.c))));
}

namespace {

// Formula AutoCorrect: a formula that doesn't read, which a typo explains (=12+, =2x3, =A1=<B1, a parenthesis too
// many or left open), is offered corrected with Yes as the default, as Excel 16 does (measured by keys 2026-11-29:
// Enter takes the correction; No shows the problem and the entry stays). False: no correction, show the problem.
bool OfferFormulaFix(AppState& s, const std::string& problem, bool array, int move, bool cse) {
  auto& e = s.edit;
  if (!e.active || !s.engine || !formula::LooksLikeFormula(e.text)) return false;
  // a formula typed with + or - first is fixed as one typed with =, and the fix is typed in its own form: -3+ becomes
  // the number -3, -1 2 the number -12, +(1 the formula =+(1) (Excel 16, measured by keys 2026-12-19, key_diff seed 15701)
  const bool sign = e.text[0] == '+' || e.text[0] == '-';
  const std::string fix = formula::ProposeFormulaFix(sign ? "=" + e.text : e.text);
  if (fix.empty()) return false;
  const std::string typed = sign ? fix.substr(1) : fix;
  const uint32_t r = e.r, c = e.c;
  const bool r1c1 = e.r1c1;
  // an = typed after the sign is dropped only when what is left names nothing that isn't there: +=A1 is =+A1, +=a stays
  // a formula with a problem (Excel 16, measured by keys 2026-12-21, key_diff seed 17901)
  const size_t lead = e.text.find_first_not_of(sign ? "" : "=");
  const bool sign_eq = lead != std::string::npos && lead + 1 < e.text.size() && (e.text[lead] == '+' || e.text[lead] == '-') && e.text[lead + 1] == '=';
  const bool reads = s.engine->Call([&](Document& d) {
    formula::ParseResult pr = formula::Parse(std::string_view(fix).substr(1), core::CellPos{r, c}, &d, r1c1);
    if (!pr.ok) return false;
    if (sign_eq) {
      std::vector<std::string> names;
      formula::CollectNames(pr.root, &names);
      if (!names.empty()) return false;
    }
    return true;
  });
  if (!reads) return false;
  AskChoice(
      s, "YCGrid", TR("We found a typo in your formula and tried to correct it to:\n\n") + fix + TR("\n\nDo you accept this correction?"),
      TR("Yes"),
      [&s, typed, array, move, cse] {
        if (!s.edit.active) return;
        render::SetEditText(s.edit, typed, static_cast<int>(typed.size()));
        s.edit.ac_full.clear();
        CommitEdit(s, array, move, cse);
      },
      TR("No"),
      [&s, problem] {
        s.ShowError("YCGrid", TR("There's a problem with this formula.\n\n") + problem +
                                 TR("\n\nNot trying to type a formula? Start with an apostrophe (') and the cell will be treated as text."));
        s.edit.focus_request = true;
      });
  e.focus_request = true;
  return true;
}

}  // namespace

namespace {
// Ctrl+Enter over whole arrays entered with Ctrl+Shift+Enter replaces them, over a large selection too
void ClearWholeArrays(Document& d, uint32_t sheet, const std::vector<Rect>& areas) {
  // a whole table under the entry goes too, as when it is cleared (Excel 16, measured by keys 2026-12-10: 7 Ctrl+Entered
  // over A1:D6, a table, leaves 24 sevens and no table; part of it, header included, keeps it; feature walk f5-3)
  for (const Rect& a : areas) d.ClearTablesIn(sheet, a);
  const model::Sheet* as = d.S(sheet);
  if (!as || as->spills->empty()) return;
  std::vector<Rect> whole;
  for (const auto& [k, sp] : *as->spills) {
    if (!sp.cse || sp.rect.IsCell()) continue;
    for (const Rect& a : areas) {
      if (a.Contains(sp.rect)) whole.push_back(sp.rect);
    }
  }
  for (const Rect& w : whole) d.ClearContents(sheet, w);
}
// a typed date, time or formatted number wider than a column of the standard width, or one an entry widened before,
// widens it, as in Excel (General numbers shrink to fit instead; formulas and columns the user sized are left alone)
void WidenForTyped(Document& d, uint32_t sheet, uint32_t r, uint32_t c, const std::string& entry) {
  const model::Sheet* ds = d.S(sheet);
  if (!ds || entry.empty() || formula::LooksLikeFormula(entry) || ds->cols->IsHidden(c)) return;  // (a hidden one stays hidden)
  if (ds->cols->IsCustom(c) && !d.WidenedByTyping(sheet, c)) return;
  const core::Value& v = d.GetValue(sheet, r, c);
  if (!v.IsNumber()) return;
  int32_t want = 0;
  const std::string& code = d.wb().styles->NumberFormat(d.wb().styles->Get(ds->GetStyle(r, c)));
  if (!code.empty() && code != "General") {
    want = static_cast<int32_t>(engine::DisplayTextOf(v, code).size() * 7 + 12);
  } else if (const double x = v.AsDouble(); x == std::floor(x) && std::fabs(x) < 1e11) {
    // a whole number in General that can't be shortened without the E+ form widens the column too, up to 11 digits
    // (Excel 16, measured by keys 2026-12-12, finder f30-6: 1234567890 showed 1.23E+09); decimals shrink to fit
    want = static_cast<int32_t>(engine::DisplayTextOf(v, "General").size() * 7 + 5);  // (8 digits fit 8.43)
  }
  if (want <= ds->cols->Size(c)) return;
  d.SetColWidth(sheet, c, c, want);
  if (const model::Sheet* now = d.S(sheet); now && now->cols->Size(c) == want) d.typed_widths[{sheet, c}].insert(want);
}
}  // namespace

void CommitEdit(AppState& s, bool array, int move, bool cse) {
  auto& e = s.edit;
  if (!e.active || !s.engine) return;
  // AutoComplete's entry as the column has it (APP, then Enter, is Apple), AutoCorrect's words (Spelling >
  // AutoCorrect), then a percent cell's percentage
  const std::string typed = !e.ac_full.empty() && formula::FoldCase(e.text) == formula::FoldCase(e.ac_full) ? e.ac_full : e.text;
  const std::string corrected = ApplyAutoCorrect(AutoCloseParensQuietly(typed));
  const std::string text = PercentTyped(s, e, corrected);
  const uint32_t sheet = e.sheet, r = e.r, c = e.c;
  const bool r1c1 = e.r1c1;
  if (!cse && e.text.empty() && e.original.empty() && SpilledValueAt(s, sheet, r, c)) {
    e.active = false;  // nothing typed over a spilled value: it stays (F2, Enter)
    if (!array) MoveActive(s, move);
    return;
  }
  // nothing entered in a cell with nothing in it, not even a format of its own, is no step (Excel 16, measured by keys
  // 2026-12-02: Ctrl+' under an empty cell, Enter, Ctrl+Z left the active cell where Enter moved it; over a bold empty cell
  // the entry is a step, and Ctrl+Z goes back to it)
  if (!array && !cse && text.empty() && s.snap) {
    const model::Sheet* esh = s.snap->Sheet(sheet);
    if (esh && esh->IsEmptyCell(r, c) && esh->GetStyle(r, c) == 0 && !esh->notes->count((uint64_t{r} << 16) | c)) {
      // in a column of the used range, whatever the row, it is a step of its own, which Ctrl+Z takes back first (Excel 16,
      // measured by keys 2026-12-07 and 2026-12-08, key_diff seeds 7940 and 7951: 7 typed in F3, then F2, Enter on F1 or
      // F2 is a step, on G2 or H2 none, nor on a fresh list's E2 or F3; with B2 and D2 used, C5 and B1 are steps, F2 and
      // F5 none). The exact used range, not the grow-only estimate; the engine asks, since the typing before it may not
      // be in this frame's snapshot yet
      const std::string label = std::string(TR("Typing \"")) + TR("\" in ") + core::CellA1(r, c);
      s.engine->Post([sheet, r, c, label](Document& d) {
        const model::Sheet* ds = d.S(sheet);
        core::Rect u;
        if (!ds || !engine::UsedArea(*ds, &u) || c < u.c0 || c > u.c1) return;
        d.Begin(label);
        d.NoteEntryCell(sheet, r, c);
        d.Commit();
      });
      e.active = false;
      MoveActive(s, move);
      return;
    }
  }
  // Enter on Flash Fill's grey suggestions fills the column with them (datatools_ui.cpp)
  if (!array && !cse && FlashFillAccept(s)) {
    e.active = false;
    MoveActive(s, move);
    return;
  }
  // Ctrl+Shift+Enter: an array formula over the array being edited, or else the selection
  if (cse && text.size() > 1 && text[0] == '=') {
    Rect target = Rect::Cell(r, c);
    // one cell of an array (or of the cells a dynamic array spilled): all of it; several cells: those, with every array
    // they hold, and never part of one (Excel 16, measured by keys 2026-12-01 over D1:D4 and a spilled F1:F3: D2:D3
    // and D2:D6 are refused, D1:D6 is one array of six rows; D2:D3 changed all of D1:D4, D1:D6 only D1:D4)
    const auto areas = SelAreas(s);  // (several areas: the active one, the last)
    if (!areas.empty() && !areas.back().IsCell() && areas.back().Contains(r, c)) {
      target = areas.back();
      if (RefusePartOfArray(s, sheet, {target})) {
        e.focus_request = true;
        return;
      }
    } else if (const model::Sheet* ash = s.snap ? s.snap->Sheet(sheet) : nullptr; ash && !ash->spills->empty()) {
      uint32_t ar = 0, ac = 0;
      if (const model::SpillRange* sp = ash->SpillAt(r, c, &ar, &ac)) target = sp->rect;
    }
    // the array taken from one of its cells leaves the cells from its first one to the active cell selected, the active
    // cell where it was (Excel 16, measured by keys 2026-12-05 over D1:D4 and a spilled F1:F3: D4 gives D1:D4, D2 D1:D2,
    // F2 F1:F2, F1 F1; key_diff seed 7909)
    auto select_from_array = [&s, target, r, c]() {
      if (target.IsCell()) return;
      render::GridView& v = s.FocusView();
      if (v.sel.areas.size() != 1 || !v.sel.areas[0].IsCell()) return;
      render::SelectRange(v, Rect{target.r0, target.c0, std::max(r, target.r0), std::max(c, target.c0)});
      v.sel.act_r = r;
      v.sel.act_c = c;
    };
    std::string error;
    ArmCircularWarning(s);
    // a one-cell array in a table's column makes it a calculated column, a step of its own after the entry, as a formula
    // typed there does (Excel 16, measured by keys 2026-12-15, key_diff seed 10001: =a1:a2*2 Ctrl+Shift+Entered in F2
    // beside A1:E6 fills F3:F6 with =A2:A3*2 to =A5:A6*2; YCGrid left them empty)
    auto calc_column = [&s, sheet, target] {
      if (!target.IsCell()) return;
      s.engine->PostUser(TR("Calculated Column"), [sheet, target](Document& d) {
        const model::Sheet* cs = d.S(sheet);
        if (!cs || !cs->GetFormula(target.r0, target.c0)) return;
        d.SettleForRead();
        d.FillCalculatedColumn(sheet, target.r0, target.c0, true);
      });
    };
    if (EngineBehind(s) && !s.in_request) {  // handed over, as an entry below (ApplyPendingCommit)
      auto pc = std::make_shared<AppState::PendingCommit>();
      pc->edit = e;
      pc->hint = false;
      if (!s.pending_commits.empty()) pc->before = s.pending_commits.back();
      s.pending_commits.push_back(pc);
      s.engine->Post([pc, sheet, target, text, r1c1, eng = s.engine.get()](Document& d) {
        if (const auto cur = eng->Current()) pc->published = cur->version;
        if (pc->SkipAfterRefused()) return;
        d.Begin(TR("Enter"));
        pc->ok = d.SetArrayFormula(sheet, target, std::string_view(text).substr(1), &pc->error, engine::kSrcUser, r1c1);
        if (pc->ok && target.IsCell()) d.GrowTablesOver(sheet, target);  // (beside a table, as a formula typed there)
        d.Commit();
        pc->done = true;
      });
      calc_column();
      e.active = false;
      select_from_array();
      return;
    }
    const bool ok = s.engine->Call([&](Document& d) {
      if (const auto cur = s.engine->Current()) s.entry_after_version = cur->version;
      d.Begin(TR("Enter"));
      const bool r_ok = d.SetArrayFormula(sheet, target, std::string_view(text).substr(1), &error, engine::kSrcUser, r1c1);
      if (r_ok && target.IsCell()) d.GrowTablesOver(sheet, target);
      d.Commit();
      return r_ok;
    });
    if (!ok) {
      if (!OfferFormulaFix(s, error, array, move, cse)) s.ShowError("YCGrid", TR("There's a problem with this formula.\n\n") + error);
      e.focus_request = true;
      return;
    }
    calc_column();
    e.active = false;
    select_from_array();
    return;
  }
  // a cell of a multi-cell array formula can't be changed on its own (like Excel)
  if (const model::SpillRange* sp = array ? nullptr : ArrayFormulaAt(s, sheet, r, c); sp && !sp->rect.IsCell()) {
    s.ShowError("YCGrid", TR("You can't change part of an array."));
    e.focus_request = true;
    return;
  }
  if (array && RefusePartOfArray(s, sheet, SelAreas(s))) {
    e.focus_request = true;
    return;
  }
  // a PivotTable report: typing over a caption or a label renames it (Excel); other cells are refused below
  if (!array && PivotCommitText(s, sheet, r, c, text)) {
    e.active = false;
    return;
  }
  // data validation (Stop / Warning / Information)
  switch (CheckValidation(s, sheet, r, c, text)) {
    case ValidationResult::Retry:
      e.focus_request = true;
      return;
    case ValidationResult::Cancel:
      e.active = false;
      return;
    default:
      break;
  }
  // [YC] parameter cells: operator mode, type and range, confirmation (safety_ui.cpp)
  bool param = false, cancel = false;
  if (!array && !SafetyBeforeCommit(s, sheet, r, c, text, &param, &cancel)) {
    if (cancel) e.active = false;
    else e.focus_request = true;
    return;
  }
  std::vector<Rect> areas;
  if (array) areas = SelAreas(s);
  // Ctrl+Enter in a filtered list fills the rows it shows (Excel)
  // an active cell the filter hides takes the entry only to give it to them, and keeps what it held (Excel 16,
  // measured by keys 2026-11-29: 7 with Ctrl+Enter over B2:C3, row 2 filtered out, fills B3:C3 alone)
  bool keep_active = false;
  if (const model::Sheet* fsh = s.snap ? s.snap->Sheet(sheet) : nullptr; array && fsh) {
    areas = engine::FilterShownRuns(*fsh, areas);
    if (!fsh->merges->empty()) {
      // a block of cells that cuts a merged cell (B1:B6 Shift+clicked from column B over B3:C4) still writes it when it
      // holds its first cell; whole lines leave it alone (Excel 16, measured by keys 2026-12-14, key_diff seed 9001), unless
      // the entry is blank, which empties it as it empties the rest (A:A over A3:B4 holding 20, F2 on an empty A7,
      // Ctrl+Enter: A3 is empty; 7 leaves 20. Measured by keys 2026-12-15, key_diff seed 10901)
      std::vector<Rect> firsts;
      if (fsh->merges->size() <= 100'000) {
        for (const Rect& a : areas) {
          if (!text.empty() && ((a.r0 == 0 && a.r1 + 1 >= fsh->row_limit) || (a.c0 == 0 && a.c1 + 1 >= fsh->col_limit))) continue;
          for (const Rect& m : *fsh->merges) {
            if (!a.Intersects(m) || a.Contains(m) || !a.Contains(m.r0, m.c0)) continue;
            if (std::none_of(firsts.begin(), firsts.end(), [&](const Rect& f) { return f.r0 == m.r0 && f.c0 == m.c0; })) firsts.push_back(Rect::Cell(m.r0, m.c0));
          }
        }
      }
      areas = engine::WithoutMergedTails(*fsh, WithoutCutMerges(*fsh, std::move(areas)));
      areas.insert(areas.end(), firsts.begin(), firsts.end());
    }
    keep_active = std::none_of(areas.begin(), areas.end(), [&](const Rect& a) { return a.Contains(r, c); });
  }
  std::string error;
  const model::RichText rich = model::RemapRuns(s.edit_rich, e.text);
  // a line break (Alt+Enter) turns Wrap Text on, and the row grows to fit the text, as in Excel
  const model::Sheet* esh = s.snap ? s.snap->Sheet(sheet) : nullptr;
  // (Ctrl+Enter too: every cell it fills, Excel 16, measured by keys 2026-12-13: x, Alt+Enter, y, Ctrl+Enter over
  // B10:B11 wraps both and grows both rows)
  // (a protected sheet's unlocked cell too: the wrap is part of the entry, Excel 16, measured by keys 2026-12-13)
  const bool wrap_on = text.find('\n') != std::string::npos && !formula::LooksLikeFormula(text) && esh;
  // the rows the entry fits on a sheet (a grouped sheet's rows by its own cells)
  auto rows_to_fit = [&](uint32_t on) -> std::vector<std::pair<uint32_t, int32_t>> {
    if (on == sheet && !array) return RowsToFit(s, on, {Rect::Cell(r, c)}, nullptr, &text, r, c, nullptr, false, false, nullptr, true);
    if (!wrap_on) return {};
    const std::vector<Rect> at = array ? areas : std::vector<Rect>{Rect::Cell(r, c)};
    uint64_t n = 0;
    for (const Rect& a : at) n += a.Count();
    if (n > 20000) return {};  // (a larger selection is wrapped, its rows left as they are)
    std::map<uint64_t, std::string> writes;
    for (const Rect& a : at) {
      for (uint32_t rr = a.r0; rr <= a.r1; ++rr) {
        for (uint32_t cc = a.c0; cc <= a.c1; ++cc) writes[(uint64_t{rr} << 16) | cc] = text;
      }
    }
    const std::function<void(model::Style&)> wrap = [](model::Style& x) { x.wrap = true; };
    return RowsToFit(s, on, at, &wrap, nullptr, 0, 0, nullptr, false, false, &writes, true);
  };
  const std::vector<std::pair<uint32_t, int32_t>> fit = rows_to_fit(sheet);
  // Ctrl+Enter over a large selection (whole columns: millions of cells) fills it on the engine thread, like Excel
  // fills all of it, while the screen stays live. The formula is checked first, so a typo still comes back here.
  uint64_t fill_cells = 0;
  for (const Rect& a : areas) fill_cells += a.Count();
  if (array && fill_cells > 20'000'000 && text.empty()) {
    // nothing typed: Ctrl+Enter empties the cells it reaches, as Delete does, whatever their number (Excel 16, measured
    // by keys 2026-12-06, key_diff seed 7927: F2, Ctrl+Enter on an empty cell with the whole sheet selected over a
    // filtered list empties every row the filter shows); filled cell by cell it was refused as too large
    s.engine->PostUser(TR("Enter"), [sheet, areas](Document& d) {
      ClearWholeArrays(d, sheet, areas);
      for (const Rect& a : d.UnlockedParts(sheet, areas)) d.ClearContents(sheet, a);
    });
    e.active = false;
    return;
  }
  if (array && fill_cells > 20'000'000) {  // the whole sheet (Ctrl+A) has 17 billion cells: memory and time run out
    s.ShowMessage("YCGrid", TR("The selection is too large to fill: ") + std::to_string(fill_cells) + TR(" cells. Select fewer cells, such as whole columns."));
    e.focus_request = true;
    return;
  }
  if (array && fill_cells > 100'000) {
    if (formula::LooksLikeFormula(text)) {
      const bool parses = s.engine->Call([&](Document& d) {
        const auto pr = formula::Parse(std::string_view(text).substr(text[0] == '=' ? 1 : 0), core::CellPos{r, c}, &d, r1c1);
        if (!pr.ok) error = pr.error;
        return pr.ok;
      });
      if (!parses) {
        if (!OfferFormulaFix(s, error, array, move, cse)) {
          s.ShowError("YCGrid", TR("There's a problem with this formula.\n\n") + error +
                                   TR("\n\nNot trying to type a formula? Start with an apostrophe (') and the cell will be treated as text."));
        }
        e.focus_request = true;
        return;
      }
    }
    // the fill can make a circular reference as a typed one does (=A1 Ctrl+Entered over A:A: Excel 16 warns, measured by
    // keys 2026-12-05, key_diff seed 7912); this path returned before arming the check
    ArmCircularWarning(s);
    // a table the cells written go on from grows over them, as with a smaller selection (Excel 16, measured by keys
    // 2026-12-09, key_diff seed 7960: F2, Ctrl+Enter over column B of a table in A1:D6 grows it down the sheet and its
    // calculated column with it); this path wrote the cells and grew nothing. Whole rows grow no table
    // nor does a whole column among other areas (Excel 16, measured by keys 2026-12-10, feature walk f5-11: 7 Ctrl+Entered
    // over F2,B:B writes both and leaves the table A1:D6; B:B alone grows it)
    const bool several_with_column = areas.size() > 1 && std::any_of(areas.begin(), areas.end(), [](const Rect& a) {
      return a.r0 == 0 && a.r1 + 1 >= core::kDefaultRows;
    });
    const bool whole_rows = s.FocusView().sel.mode == render::SelectMode::Rows || several_with_column;
    s.engine->PostUser(TR("Enter"), [sheet, r, c, text, r1c1, areas, keep_active, whole_rows](Document& d) {
      std::string err;
      const uint32_t fmt0 = d.S(sheet) ? d.wb().styles->Get(d.S(sheet)->GetStyle(r, c)).numfmt : 0;
      const engine::ClipData kept = keep_active ? d.Copy(sheet, Rect::Cell(r, c)) : engine::ClipData{};
      ClearWholeArrays(d, sheet, areas);
      d.defer_table_growth = true;
      if (!d.SetInput(sheet, r, c, text, &err, engine::kSrcUser, r1c1)) {
        d.DropDeferredGrowth();
        d.defer_table_growth = false;
        return;
      }
      const std::vector<Rect> fill = d.UnlockedParts(sheet, areas);  // a protected sheet: its unlocked cells
      uint32_t fr = r, fc = c;
      if (FillSourceCell(d, sheet, fill, text, r1c1, &fr, &fc)) {
        d.FillFrom(sheet, fr, fc, fill);
        FillEntryFormat(d, sheet, fr, fc, fmt0, fill, text);
        // (no new calculated column from it: =ROW() Ctrl+Entered over D6:D1048576 from the table's last row leaves its
        // =B*C column, measured case 5798; the growth continues the column's formula into its new rows)
      }
      if (keep_active) d.Paste(sheet, r, c, kept);
      if (whole_rows) d.DropDeferredGrowth();
    });
    s.engine->PostUser(TR("Table AutoExpansion"), [](Document& d) { d.GrowDeferredTables(); });
    s.SetStatus(TR("Filling ") + std::to_string(fill_cells) + TR(" cells..."), 3.0);
    e.active = false;
    return;
  }
  ArmCircularWarning(s);
  // the undo list names the typing, as Excel does: Typing "1250" in B4
  std::string shown = text.size() > 24 ? std::string(core::Utf8Prefix(text, 21)) + "..." : text;
  const std::string label = TR("Typing \"") + shown + TR("\" in ") + core::CellA1(r, c);
  std::vector<uint32_t> group = GroupTargets(s, sheet);  // grouped sheets: the same entry in the same cells (Excel)
  group.erase(group.begin());
  // and its line break's wrap and rows (Excel 16, measured by keys 2026-12-13 over two grouped sheets, Enter and
  // Ctrl+Enter alike: the other sheet's cell stayed unwrapped on one line)
  std::map<uint32_t, std::vector<std::pair<uint32_t, int32_t>>> group_fit;
  for (const uint32_t g : group) group_fit[g] = rows_to_fit(g);
  // what a table does by itself after the typing (growing, filling a calculated column) is a step of its own: the
  // first Ctrl+Z takes back only that (Excel 16, measured by keys)
  const bool defer_growth = true;
  // AutoFormat As You Type: a web or e-mail address typed into one cell becomes a link with the Hyperlink style, in
  // a step of its own after the typing (Excel 16: the first Ctrl+Z takes back the link and keeps the text, measured)
  // (not over grouped sheets: Excel 16 makes no link on any of them, measured by keys 2026-12-13)
  const std::string link_to = !array && group.empty() && Config().autoformat_hyperlinks ? engine::AutoLinkAddress(text) : std::string();
  // Extend data range formats and formulas: a value typed in the row under a list (Excel's, in the typing's step)
  // (not over something: 7 typed over =SUM(C2:C6) extends nothing, measured by keys 2026-12-01)
  // (nor over grouped sheets, on any of them: Excel 16, measured by keys 2026-12-13)
  const bool extend = !array && group.empty() && Config().extend_list && !formula::LooksLikeFormula(text) && esh && esh->IsEmptyCell(r, c);
  const bool whole_rows = array && s.FocusView().sel.mode == render::SelectMode::Rows;
  auto work = [=](Document& d, std::string* error) {
    d.defer_table_growth = defer_growth;
    d.Begin(label);
    d.param_commit = param;
    // a percent cell's percentage as the cell is now: the Percent Style just before may be in no snapshot yet (finder
    // f22-4: under a recalculation 50 typed after Ctrl+Shift+% went in as 50, 5000%)
    const model::Sheet* ps = d.S(sheet);
    const std::string entry = ps ? formula::PercentEntry(corrected, d.wb().styles->NumberFormat(d.wb().styles->Get(ps->GetStyle(r, c)))) : text;
    const uint32_t fmt_before = d.S(sheet) ? d.wb().styles->Get(d.S(sheet)->GetStyle(r, c)).numfmt : 0;
    const engine::ClipData kept = keep_active ? d.Copy(sheet, Rect::Cell(r, c)) : engine::ClipData{};
    // Ctrl+Enter over whole arrays entered with Ctrl+Shift+Enter replaces them (Excel 16, measured by keys: 7 over
    // D1:D4 or D1:D6 that holds {D1:D4}); the active cell was refused as part of an array
    if (array) ClearWholeArrays(d, sheet, areas);
    const bool r_ok = d.SetInput(sheet, r, c, entry, error, engine::kSrcUser, r1c1);
    d.param_commit = false;
    if (r_ok && extend) {
      d.ExtendList(sheet, r, c);
      // a percent format the list gave the cell reads the typed number as a percentage, as one already there would (Excel
      // 16, measured by keys 2026-12-12, finder f30-4: 7 under a column of 0% cells is 7%, it was 700%). Not beside a
      // table, which grows over the cell after the entry and keeps the number as typed: 7 under a table column of 0%
      // cells is 7, shown 700% (Excel 16, measured by keys 2026-12-19, key_diff seed 16401)
      const model::Sheet* es2 = d.S(sheet);
      const bool table_grows = es2 && std::any_of(es2->tables->begin(), es2->tables->end(), [&](const model::Table& t) {
        return (!t.totals && r == t.range.r1 + 1 && c >= t.range.c0 && c <= t.range.c1) || (c == t.range.c1 + 1 && r >= t.range.r0 && r <= t.range.r1);
      });
      if (es2 && !table_grows) {
        const std::string& now_code = d.wb().styles->NumberFormat(d.wb().styles->Get(es2->GetStyle(r, c)));
        const std::string as_percent = formula::PercentEntry(corrected, now_code);
        if (as_percent != entry) d.SetInput(sheet, r, c, as_percent, error, engine::kSrcUser, r1c1);
      }
    }
    for (const uint32_t g : group) {
      if (!r_ok) break;
      std::string ignored;
      if (!d.SetInput(g, r, c, entry, &ignored, engine::kSrcUser, r1c1)) continue;
      // the column widens on every grouped sheet (Excel 16, measured by keys 2026-12-13: 1234567890 typed over two
      // grouped sheets widens column C on both)
      if (!array) {
        const bool was = d.entry_format;
        d.entry_format = true;
        WidenForTyped(d, g, r, c, entry);
        d.entry_format = was;
      }
      if (array) {
        uint32_t fr = r, fc = c;
        if (FillSourceCell(d, g, areas, entry, r1c1, &fr, &fc)) d.FillFrom(g, fr, fc, areas);
      }
      if (wrap_on) {
        const bool was = d.entry_format;
        d.entry_format = true;
        for (const Rect& a : array ? d.UnlockedParts(g, areas) : std::vector<Rect>{Rect::Cell(r, c)}) d.ModifyStyle(g, a, [](model::Style& x) { x.wrap = true; });
        if (const auto it = group_fit.find(g); it != group_fit.end()) {
          for (const auto& [row, h] : it->second) d.FitRowHeight(g, row, h);
        }
        d.entry_format = was;
      }
    }
    // what the entry does besides its value (the widened column, Alt+Enter's wrap, a row fitted to it) is part of the
    // entry: an unlocked cell of a protected sheet gets it too (Excel 16, measured by keys 2026-11-29: 2026/12/25 widens
    // B from 8.09 to 9.73 either way); YCGrid refused the width and said the sheet is protected
    const bool was_entry_format = d.entry_format;
    d.entry_format = r_ok && !array;
    // fonts inside the text: follow the edits, or go away when the cell no longer holds text
    if (r_ok && !array) {
      const model::Sheet* ds = d.S(sheet);
      const bool had = ds && ds->rich->count((uint64_t{r} << 16) | c);
      const core::Value& v = d.GetValue(sheet, r, c);
      if (!rich.runs.empty() && v.IsString()) d.SetRichText(sheet, r, c, model::RemapRuns(rich, std::string(v.str())));
      else if (had) d.SetRichText(sheet, r, c, model::RichText{});
      WidenForTyped(d, sheet, r, c, entry);
    }
    if (r_ok && !array) {
      if (wrap_on) d.ModifyStyle(sheet, Rect::Cell(r, c), [](model::Style& x) { x.wrap = true; });
      for (const auto& [row, h] : fit) d.FitRowHeight(sheet, row, h);
    }
    d.entry_format = was_entry_format;
    if (r_ok && array) {
      // a protected sheet: the unlocked cells take the entry, the locked ones are refused with the sheet's message
      // (Excel 16, measured by keys 2026-11-29: 7 over B2:D4 with B2:C4 unlocked fills B2:C4); only the active cell did
      const std::vector<Rect> fill = d.UnlockedParts(sheet, areas);
      uint32_t fr = r, fc = c;
      if (FillSourceCell(d, sheet, fill, entry, r1c1, &fr, &fc)) {
        d.FillFrom(sheet, fr, fc, fill);
        FillEntryFormat(d, sheet, fr, fc, fmt_before, fill, entry);
        d.NoteCalculatedColumns(sheet, fill, fr, fc);
      }
      if (keep_active) d.Paste(sheet, r, c, kept);
      if (wrap_on) {  // (part of the entry: a protected sheet's unlocked cells take it too)
        const bool was = d.entry_format;
        d.entry_format = true;
        for (const Rect& a : fill) d.ModifyStyle(sheet, a, [](model::Style& x) { x.wrap = true; });
        for (const auto& [row, h] : fit) d.FitRowHeight(sheet, row, h);
        d.entry_format = was;
      }
      // whole rows grow no table, the header row among them (Excel 16, measured by keys 2026-12-04: Ctrl+Enter over rows
      // 1:2 beside a table in A1:D6 leaves it A1:D6 and E1 holds the entry; key_diff seed 7905). The areas were cut to
      // the used columns above, and the part beside the table grew it by a column
      if (whole_rows) d.DropDeferredGrowth();
    }
    // grouped sheets: no table grows by the typing, on any of them (Excel 16, measured by keys 2026-12-13: z typed under
    // A1:B3 on two grouped sheets leaves both tables A1:B3)
    if (!group.empty()) d.DropDeferredGrowth();
    d.Commit();
    d.GrowDeferredTables();
    if (r_ok && !link_to.empty()) {
      const model::Sheet* ls = d.S(sheet);
      const core::Value& v = d.GetValue(sheet, r, c);
      if (ls && v.IsString() && !ls->links->count((uint64_t{r} << 16) | c)) {
        d.Begin(TR("Hyperlink"));
        model::Hyperlink link;
        link.address = link_to;
        d.SetHyperlink(sheet, r, c, link);
        d.ApplyCellStyle(sheet, Rect::Cell(r, c), "Hyperlink");
        d.Commit();
      }
    }
    return r_ok;
  };
  // the engine is busy (recalculating millions of formulas after a reload, a fill a frame before): the entry is handed
  // over and the editor closes at once, instead of the screen waiting for the engine; a refused formula comes back
  // with its message and the editor (ApplyPendingCommit). Busy for any time at all: Enter a frame after a million
  // formulas were filled waited 1.5 s while the engine had been busy for less than the 0.1 s asked before
  bool grew = false;
  const std::shared_ptr<const model::Sheet> over = array ? nullptr : SheetToMoveOver(s, sheet, r, c, text, &grew);
  if (EngineBehind(s) && !s.in_request) {
    auto pc = std::make_shared<AppState::PendingCommit>();
    pc->edit = e;
    pc->array = array;
    pc->move = move;
    if (!s.pending_commits.empty()) pc->before = s.pending_commits.back();
    s.pending_commits.push_back(pc);
    s.engine->Post([work, pc, eng = s.engine.get()](Document& d) {
      if (const auto cur = eng->Current()) pc->published = cur->version;
      if (pc->SkipAfterRefused()) return;
      pc->ok = work(d, &pc->error);
      pc->done = true;
    });
    e.active = false;
    if (!array) MoveActive(s, move, over, grew);
    return;
  }
  const bool ok = s.engine->Call([&](Document& d) {
    if (const auto cur = s.engine->Current()) s.entry_after_version = cur->version;
    return work(d, &error);
  });
  if (!ok) {
    // an entry the engine refused without a reason (a data table's cell) has its refusal's own message (Cannot change
    // part of a data table.), as Excel shows only that; a formula problem says what it is
    if (!error.empty() && !OfferFormulaFix(s, error, array, move, cse)) {
      s.ShowError("YCGrid", TR("There's a problem with this formula.\n\n") + error + TR("\n\nNot trying to type a formula? Start with an apostrophe (') and the cell will be treated as text."));
    }
    e.focus_request = true;
    return;
  }
  // (typing isn't repeated by F4 / Ctrl+Y and doesn't end what they repeat: Excel 16, measured)
  e.active = false;
  if (!array) MoveActive(s, move, over, grew);
}

// an entry handed to a busy engine (CommitEdit): when it was refused, its message and the editor come back
void ApplyPendingCommit(AppState& s) {
  std::shared_ptr<AppState::PendingCommit> pc;
  while (!s.pending_commits.empty()) {
    if (!s.pending_commits.front()->done || !s.snap || s.snap->version <= s.pending_commits.front()->published) {
      ui::RequestRedrawIn(1.0 / 30);
      return;
    }
    pc = s.pending_commits.front();
    s.pending_commits.erase(s.pending_commits.begin());
    if (!pc->ok && !pc->skipped) break;
    pc = nullptr;
  }
  if (!pc) return;
  // refused: the editor comes back in its cell with what was typed after it, as the keys went on into it where the
  // engine wasn't busy (=SUM()) Enter, 42 is =SUM())42 in B2's editor; the 42 went into B2 under the new text, or into
  // B3 with the formula lost, finder f22-3). The entries typed after it were never made (SkipAfterRefused)
  std::string later;
  for (const auto& next : s.pending_commits) later += next->edit.text;
  s.pending_commits.clear();
  if (s.edit.active) later += s.edit.text;
  s.edit = pc->edit;
  if (!later.empty()) render::SetEditText(s.edit, s.edit.text + later, static_cast<int>(s.edit.text.size() + later.size()));
  if (s.edit.sheet == s.focus_sheet) {
    auto& v = s.FocusView();
    if (v.sel.areas.size() == 1 && v.sel.areas[0].IsCell() && (v.sel.act_r != s.edit.r || v.sel.act_c != s.edit.c)) {
      render::SelectRange(v, Rect::Cell(s.edit.r, s.edit.c));
    } else if (!v.sel.areas.empty() && v.sel.areas.back().Contains(s.edit.r, s.edit.c)) {
      // within a selection the Enter that ended it moved the active cell on: it comes back to the edited cell, or Yes to
      // Formula AutoCorrect's fix moved it a second time (A2 of 1:3 went to B1, not A3: key_diff seed 17101, one run in
      // eight while the engine was busy)
      v.sel.act_r = s.edit.r;
      v.sel.act_c = s.edit.c;
    }
  }
  s.edit.focus_request = true;
  if (pc->error.empty()) return;  // refused: the refusal says why (as above)
  // a correction taken is entered where the editor is, and the active cell moves as the key that ended the entry did,
  // as where the engine wasn't busy (Excel 16: -1) Enter, Yes is -1 and the cell under it; key case 15477 stayed on the
  // cell when the entry before it still kept the engine busy, two runs in ten)
  if (OfferFormulaFix(s, pc->error, pc->array, pc->move, !pc->hint)) return;
  if (!pc->hint) {
    s.ShowError("YCGrid", TR("There's a problem with this formula.\n\n") + pc->error);
    return;
  }
  s.ShowError("YCGrid", TR("There's a problem with this formula.\n\n") + pc->error +
                           TR("\n\nNot trying to type a formula? Start with an apostrophe (') and the cell will be treated as text."));
}

bool EngineBehind(const AppState& s) {
  if (!s.engine) return false;
  const auto now = s.engine->Current();
  return s.engine->BusySeconds() > 0 || (now && s.engine->UserActionsPending(*now));
}

bool DeferWhileEngineBusy(AppState& s, std::function<void(AppState&)> run, bool keep_selection) {
  if (!s.engine || s.in_request || s.running_deferred) return false;
  if (s.deferred.empty() && !EngineBehind(s)) return false;  // (behind one put off already: after it, in order)
  auto ready = std::make_shared<std::atomic<bool>>(false);
  s.engine->Post([ready](Document&) { ready->store(true, std::memory_order_release); });  // after all sent so far
  AppState::Deferred d;
  d.ready = std::move(ready);
  d.sheet = s.focus_sheet;
  d.sel = s.FocusView().sel;
  d.keep_selection = keep_selection;
  d.run = std::move(run);
  s.deferred.push_back(std::move(d));
  ui::RequestRedrawIn(1.0 / 30);
  return true;
}

void RunDeferred(AppState& s) {
  while (!s.deferred.empty() && s.deferred.front().ready->load(std::memory_order_acquire)) {
    AppState::Deferred d = std::move(s.deferred.front());
    s.deferred.erase(s.deferred.begin());
    if (d.sheet != s.focus_sheet) continue;  // the person went to another sheet meanwhile: nothing acts out of sight
    if (d.keep_selection) s.FocusView().sel = d.sel;
    s.running_deferred = true;
    d.run(s);
    s.running_deferred = false;
  }
  if (!s.deferred.empty()) ui::RequestRedrawIn(1.0 / 30);
}

bool UiWaitsForEngine(const AppState& s) {
  return !s.deferred.empty() || s.after_copy != nullptr || !s.pending_commits.empty() ||
         (s.engine && s.snap && s.engine->UserActionsPending(*s.snap)) || (s.snap && s.snap->version <= s.entry_after_version);
}

void CancelEdit(AppState& s) { s.edit.active = false; }

void SelectSpecial(AppState& s, int kind, int values) {
  const model::Sheet* sh = s.FocusSheet();
  if (!sh) return;
  auto& view = s.FocusView();
  // within the selection, or the used range when one cell is selected (as Go To Special)
  Rect within = SelRect(s);
  // notes, conditional formats and validation can sit on empty cells, outside the used range: the whole sheet
  const auto sk = static_cast<engine::Special>(kind);
  if (sk == engine::Special::Visible) {
    // Alt+; and Visible cells only: the shown cells of the selection itself, the active cell staying where it is; one
    // cell stands for the whole sheet, and stays alone when nothing is hidden (Excel 16, measured by keys 2026-12-01
    // over 168 cases: A1:D6 under a filter that hides row 2 is A1:D1,A3:D6, 3:5 stays 3:5, B3 beside hidden row 4 and
    // column C the sheet's shown cells; they were cut to the used range and its first cell was made active, and one
    // cell of a list without hidden rows selected the list)
    if (sh->rows->Offset(sh->row_limit) == 0 || sh->cols->Offset(sh->col_limit) == 0) {
      s.ShowMessage("YCGrid", TR("No cells were found."));
      return;
    }
    std::vector<Rect> from = render::AreasInExcelOrder(view.sel);
    if (from.size() == 1 && (within.IsCell() || within == AnchorOf(*sh, within.r0, within.c0))) {
      bool hidden = false;
      for (const auto* dim : {&*sh->rows, &*sh->cols}) {
        for (const auto& e : dim->Entries()) hidden = hidden || e.size == 0;
      }
      if (!hidden) return;
      from.assign(1, Rect{0, 0, sh->row_limit - 1, sh->col_limit - 1});
    } else if (from.size() == 1 && view.sel.mode == render::SelectMode::Cells && !(from[0].r0 == 0 && from[0].r1 >= sh->row_limit - 1) &&
               !(from[0].c0 == 0 && from[0].c1 >= sh->col_limit - 1)) {
      from[0] = within;  // (whole rows and columns stay as selected: they never grow over the merged cells they cut)
    }
    // an area without a hidden row or column in it is its own shown cells, whatever merged cells it cuts (Excel 16,
    // measured by keys 2026-12-05, key_diff seed 7912: A:A through A3:B4 merged stays A:A; it grew to A:B)
    auto hides = [](const model::DimIndex& dim, uint32_t a, uint32_t b) {
      for (const auto& e : dim.Entries()) {
        if (e.size == 0 && e.index >= a && e.index <= b) return true;
      }
      return false;
    };
    std::vector<Rect> shown;
    for (const Rect& f : from) {
      if (!hides(*sh->rows, f.r0, f.r1) && !hides(*sh->cols, f.c0, f.c1)) {
        shown.push_back(f);
        continue;
      }
      std::vector<Rect> part = engine::SpecialCells(*sh, f, sk, values);
      shown.insert(shown.end(), part.begin(), part.end());
    }
    if (shown.empty()) {
      s.ShowMessage("YCGrid", TR("No cells were found."));
      return;
    }
    auto& sel = view.sel;
    size_t at = 0;
    while (at < shown.size() && !shown[at].Contains(sel.act_r, sel.act_c)) ++at;
    const bool active_shown = at < shown.size();
    const uint32_t ar = sel.act_r, ac = sel.act_c;
    if (!active_shown) at = 0;
    const std::vector<Rect> order = shown;
    std::rotate(shown.begin(), shown.begin() + static_cast<ptrdiff_t>(at) + 1, shown.end());
    sel.areas = std::move(shown);
    sel.excel_order = order.size() > 1 ? order : std::vector<Rect>{};
    sel.act_r = active_shown ? ar : sel.areas.back().r0;
    sel.act_c = active_shown ? ac : sel.areas.back().c0;
    sel.anc_r = sel.act_r;
    sel.anc_c = sel.act_c;
    sel.mode = render::SelectMode::Cells;
    // (the shown cells of the lines selected, not lines given by an address: they take in no merged cell they cut)
    render::NormalizeWholeSelection(view, *sh, false);
    render::EnsureVisible(*sh, view, sel.act_r, sel.act_c);
    return;
  }
  within = SelRectOrCell(s);
  const bool rules = sk == engine::Special::Comments || sk == engine::Special::AllFormatConditions || sk == engine::Special::AllValidation;
  if (within.IsCell() && rules) {
    within = Rect{0, 0, sh->row_limit - 1, sh->col_limit - 1};
  } else {
    if (core::CellPos corner; engine::SearchCorner(*sh, &corner)) {
      if (within.IsCell()) within = Rect{0, 0, corner.row, corner.col};
      within.r1 = std::min(within.r1, corner.row);
      within.c1 = std::min(within.c1, corner.col);
    }
  }
  std::vector<Rect> areas;
  if (view.sel.areas.size() > 1) {
    // several areas: every one is searched, in Excel's order, a one-cell area as that cell (Excel 16, measured
    // 2026-12-10 through ExecuteMso: Formulas over A1:D1,D3:D4 gives D3:D4, Constants over A1:A2,C1:D2 A1:A2,D1,C1:C2;
    // feature walk f4-5 searched the active area alone and said "No cells were found.")
    core::CellPos corner{};
    const bool clip = !rules && engine::SearchCorner(*sh, &corner);
    for (Rect a : render::AreasInExcelOrder(view.sel)) {
      if (clip) {
        if (a.r0 > corner.row || a.c0 > corner.col) continue;
        a.r1 = std::min(a.r1, corner.row);
        a.c1 = std::min(a.c1, corner.col);
      }
      std::vector<Rect> part = engine::SpecialCells(*sh, a, sk, values);
      areas.insert(areas.end(), part.begin(), part.end());
    }
  } else {
    areas = engine::SpecialCells(*sh, within, sk, values);
  }
  if (areas.empty()) {
    s.ShowMessage("YCGrid", TR("No cells were found."));
    return;
  }
  render::SetAreasActiveFirst(view.sel, areas);  // the first area holds the active cell
  render::EnsureVisible(*sh, view, view.sel.act_r, view.sel.act_c);
}

void EditInsertText(AppState& s, const std::string& text) {
  auto& e = s.edit;
  if (!e.active) return;
  const int n = static_cast<int>(e.text.size());
  int a = std::clamp(e.caret, 0, n), b = a;
  if (e.sel_start != e.sel_end) {
    a = std::clamp(std::min(e.sel_start, e.sel_end), 0, n);
    b = std::clamp(std::max(e.sel_start, e.sel_end), 0, n);
  }
  std::string next = e.text;
  next.replace(static_cast<size_t>(a), static_cast<size_t>(b - a), text);
  render::SetEditText(e, std::move(next), a + static_cast<int>(text.size()));
  e.focus_request = true;
}

std::string TodayText() {
  int y = 0, m = 0, d = 0;
  formula::SerialToYmd(std::floor(formula::NowSerial()), &y, &m, &d);
  char buf[32];
  std::snprintf(buf, sizeof(buf), "%d/%d/%d", y, m, d);
  return buf;
}

// Ctrl+Shift+;: the time as Excel types it, on the 12-hour clock with AM / PM, so the cell takes h:mm AM/PM (Excel 16,
// measured by keys 2026-12-14: 12:19 AM in h:mm AM/PM; typed 0:19 it was h:mm)
std::string NowTimeText() {
  int h = 0, mi = 0, se = 0, ms = 0;
  formula::SerialToHms(formula::NowSerial(), &h, &mi, &se, &ms);
  char buf[32];
  std::snprintf(buf, sizeof(buf), "%d:%02d %s", h % 12 == 0 ? 12 : h % 12, mi, h < 12 ? "AM" : "PM");
  return buf;
}

void ArmCircularWarning(AppState& s) {
  if (!s.engine) return;
  const auto cur = s.engine->Current();
  s.circ_check = true;
  s.circ_after = cur ? cur->version : 0;
  s.circ_before = cur ? cur->circular : 0;
}

// Excel: "Circular References: B2" for one on the sheet shown, just "Circular References" when they are elsewhere
std::string CircularStatusText(const AppState& s) {
  if (!s.snap || !s.snap->circular) return {};
  std::string msg = TR("Circular References");
  for (const uint64_t k : s.snap->circular_cells) {
    if (engine::KeySheet(k) != s.focus_sheet) continue;
    msg += ": " + core::CellA1(engine::KeyRow(k), engine::KeyCol(k));
    break;
  }
  return msg;
}

// Excel: a formula that makes a circular reference (iterative calculation off) brings a message, once per workbook;
// the status bar then names the cell
void CheckCircularWarning(AppState& s) {
  if (!s.circ_check || !s.snap) return;
  // (a fill posted to the engine finishes several snapshots later: the first one is no answer)
  if (s.snap->version <= s.circ_after || s.snap->calculating || EngineBehind(s)) {
    ui::RequestRedrawIn(1.0 / 30);
    return;
  }
  s.circ_check = false;
  if (s.circ_warned || Config().iterative || s.snap->circular <= s.circ_before) return;
  s.circ_warned = true;
  // clang-format off
  s.ShowMessage("YCGrid", TR("There are one or more circular references where a formula refers to its own cell either directly or indirectly. This might cause them to calculate incorrectly.\n\nTry removing or changing these references, or moving the formulas to different cells."));
  // clang-format on
}

namespace {

// a value as a formula writes it: 42, "text" (quotes doubled), TRUE, #N/A, an empty cell's 0, an array {1,2;3,4}
std::string ConstantText(const core::Value& v) {
  if (v.IsString()) {
    std::string lit = "\"";
    for (const char ch : v.str()) {
      lit += ch;
      if (ch == '"') lit += '"';
    }
    return lit + "\"";
  }
  if (v.IsEmpty()) return "0";
  return engine::InputTextOf(v, "");
}

// F9 while editing a formula (Excel 16, measured by keys 2026-11-29): the selected part is replaced by its value
// written as a constant (42, "text", TRUE, #N/A, {1,2}); with nothing selected, or all of it, the whole formula, its
// = too, becomes the value as typed (3, the text without quotes, so "1/2" is then read as a date; an array stays
// ={1,2}). The value is left selected, so typing replaces it; Escape still throws the whole edit away
void EvaluateEditPart(AppState& s, int b, int en) {
  auto& e = s.edit;
  if (!e.active || !s.engine) return;
  // the engine still works: F9 acts once it has caught up, on the same text (typing on meanwhile drops it)
  if (DeferWhileEngineBusy(s, [b, en, text = e.text](AppState& st) {
        if (st.edit.active && st.edit.text == text) EvaluateEditPart(st, b, en);
      }, false)) {
    return;
  }
  const int n = static_cast<int>(e.text.size());
  b = std::clamp(b, 0, n);
  en = std::clamp(en, b, n);
  const bool eq = n > 0 && e.text[0] == '=';
  const bool whole = eq && b <= 1 && en == n;
  if (whole) b = 1;
  while (b < en && e.text[static_cast<size_t>(b)] == ' ') ++b;
  while (en > b && e.text[static_cast<size_t>(en) - 1] == ' ') --en;
  if (b >= en) return;
  const std::string part = AutoCloseParens(e.text.substr(static_cast<size_t>(b), static_cast<size_t>(en - b)));
  const uint32_t sheet = e.sheet;
  std::string err;
  std::shared_ptr<formula::Array> arr;
  const core::Value v = s.engine->Call([&](Document& d) { return d.EvaluateFormula(sheet, part, &err, &arr); });
  if (!err.empty()) {
    s.ShowError("YCGrid", TR("There's a problem with this formula.\n\n") + err);
    e.focus_request = true;
    return;
  }
  std::string lit;
  if (arr && arr->rows * arr->cols > 1) {
    lit = "{";
    for (uint32_t r = 0; r < arr->rows; ++r) {
      for (uint32_t c = 0; c < arr->cols; ++c) {
        if (c) lit += ',';
        else if (r) lit += ';';
        lit += ConstantText(arr->At(r, c));
      }
    }
    lit += "}";
    if (whole) lit = "=" + lit;
  } else if (whole) {
    lit = v.IsString() ? std::string(v.str()) : ConstantText(v);
  } else {
    lit = ConstantText(v);
  }
  if (whole) b = 0, en = n;
  std::string next = e.text;
  next.replace(static_cast<size_t>(b), static_cast<size_t>(en - b), lit);
  render::SetEditText(e, std::move(next), b + static_cast<int>(lit.size()));
  e.pending_sel_from = b;  // the value stays selected (after SetEditText, which clears it)
  e.sel_start = b;
  e.ref_begin = e.ref_end = -1;
  e.focus_request = true;
}

}  // namespace

// ---- Clipboard ----

namespace {

std::wstring Wide(const std::string& u) { return FromUtf8(u); }

// a hidden instance (tests, agents) keeps a clipboard of its own: copying there never replaces what the user copied
std::string g_private_clip;
std::string g_private_image;  // a picture copied in a hidden instance (PNG)
DWORD g_private_seq = 1;

}  // namespace

bool SystemClipboard() {
  // A hidden instance on a window station of a tool's own (scripts/clipboard_check.py) has that station's clipboard,
  // which is nobody's: two hidden windows there copy to one another through Windows, as two windows on a desk do
  return UserStateSaved() || OnOwnStation();
}

// Another program can hold the clipboard for a moment (a clipboard manager, Remote Desktop). One refusal left what was
// copied before on it, and nobody was told: it is asked again for a quarter of a second
bool OpenClipboardPatiently(HWND hwnd) {
  for (int i = 0; i < 10; ++i) {
    if (::OpenClipboard(hwnd)) return true;
    ::Sleep(i < 4 ? 5 : 40);
  }
  return false;
}

namespace {

bool OpenClip(HWND hwnd) { return OpenClipboardPatiently(hwnd); }

// the copied cells as another YCGrid window reads them (io/clip_bytes.h)
UINT CellsFormat() {
  static const UINT f = ::RegisterClipboardFormatW(L"YCGrid.Cells");
  return f;
}

HGLOBAL GlobalBytes(const std::string& bytes) {
  HGLOBAL h = ::GlobalAlloc(GMEM_MOVEABLE, std::max<size_t>(1, bytes.size()));
  if (!h) return nullptr;
  void* p = ::GlobalLock(h);
  if (!p) {
    ::GlobalFree(h);
    return nullptr;
  }
  std::memcpy(p, bytes.data(), bytes.size());
  ::GlobalUnlock(h);
  return h;
}

std::string ClipToTsv(const engine::Snapshot& snap, const engine::ClipData& clip);

// copied cells whose text isn't written yet: a large copy puts its text on the clipboard only when a program (or
// YCGrid's own paste of text, the Clipboard pane) reads it, as Excel does. Writing a million copied rows out at every
// Ctrl+C froze the window for over a second, though nothing ever read that text.
struct LazyClipText {
  std::shared_ptr<const engine::Snapshot> snap;  // what the cells showed when they were copied: kept while their text isn't written
  std::shared_ptr<const engine::ClipData> clip;
  io::ClipSource source;  // what the cells need of their workbook to be another window's (RenderClipboard)
  HWND owner = nullptr;
  bool rendered = false;
  std::string text;
  const std::string& Text() {
    if (!rendered && snap && clip) text = ClipToTsv(*snap, *clip);
    rendered = true;
    return text;
  }
};
LazyClipText g_lazy;

DWORD ClipSeq() { return SystemClipboard() ? ::GetClipboardSequenceNumber() : g_private_seq; }

HGLOBAL GlobalText(const std::string& text) {
  const std::wstring w = Wide(text);
  HGLOBAL h = ::GlobalAlloc(GMEM_MOVEABLE, (w.size() + 1) * sizeof(wchar_t));
  if (!h) return nullptr;
  void* p = ::GlobalLock(h);
  if (!p) {
    ::GlobalFree(h);
    return nullptr;
  }
  std::memcpy(p, w.c_str(), (w.size() + 1) * sizeof(wchar_t));
  ::GlobalUnlock(h);
  return h;
}

// false: another program kept the clipboard, which holds what it held
bool SetSystemClipboardText(HWND hwnd, const std::string& text) {
  if (!SystemClipboard()) {
    g_private_clip = text;
    g_private_image.clear();
    g_lazy = {};
    ++g_private_seq;
    return true;
  }
  if (!OpenClip(hwnd)) return false;
  ::EmptyClipboard();  // tells the previous owner (perhaps this window, ClipboardReleased) that its copy is gone
  g_lazy = {};
  if (HGLOBAL h = GlobalText(text)) {
    if (!::SetClipboardData(CF_UNICODETEXT, h)) ::GlobalFree(h);
  }
  ::CloseClipboard();
  return true;
}

// copied cells. A usual copy writes its text at once; one of more cells than this promises it and writes it when a
// program asks for it (WM_RENDERFORMAT, RenderClipboard). A hidden instance's own clipboard always waits. The cells as
// another YCGrid window reads them are always promised: written when one pastes. false: another program kept the
// clipboard, which holds what it held
constexpr uint64_t kTextAtOnceCells = 250'000;
// a window that closes writes what it promised, so its copy can still be pasted: the cells up to this many (their text
// whatever their number, as before)
constexpr uint64_t kCellsAtCloseCells = 2'000'000;

bool SetSystemClipboardCopy(HWND hwnd, std::shared_ptr<const engine::Snapshot> snap, std::shared_ptr<const engine::ClipData> clip) {
  if (!snap || !clip) return true;
  if (!SystemClipboard()) {
    g_private_clip.clear();
    g_private_image.clear();
    g_lazy = {};
    g_lazy.snap = std::move(snap), g_lazy.clip = std::move(clip);
    ++g_private_seq;
    return true;
  }
  const bool at_once = static_cast<uint64_t>(clip->rows) * clip->cols <= kTextAtOnceCells;
  HGLOBAL text = at_once ? GlobalText(ClipToTsv(*snap, *clip)) : nullptr;  // Windows' clipboard history (Win+V) keeps it
  if (!OpenClip(hwnd)) {
    if (text) ::GlobalFree(text);
    return false;
  }
  ::EmptyClipboard();  // tells the previous owner (perhaps this window, ClipboardReleased) that its copy is gone
  g_lazy = {};
  g_lazy.source = io::ClipSourceOf(snap->wb);
  g_lazy.clip = std::move(clip), g_lazy.owner = hwnd;
  if (at_once) {
    if (text && !::SetClipboardData(CF_UNICODETEXT, text)) ::GlobalFree(text);
  } else {
    g_lazy.snap = std::move(snap);
    ::SetClipboardData(CF_UNICODETEXT, nullptr);  // delayed rendering
    // too large for Windows' clipboard history (4 MB an item) anyway: kept out of it, or its service asks for the text
    // at once and the copy waits for it after all
    for (const wchar_t* f : {L"CanIncludeInClipboardHistory", L"CanUploadToCloudClipboard"}) {
      if (HGLOBAL h = ::GlobalAlloc(GMEM_MOVEABLE, sizeof(DWORD))) {
        if (void* p = ::GlobalLock(h)) {
          *static_cast<DWORD*>(p) = 0;
          ::GlobalUnlock(h);
        }
        if (!::SetClipboardData(::RegisterClipboardFormatW(f), h)) ::GlobalFree(h);
      }
    }
  }
  ::SetClipboardData(CellsFormat(), nullptr);
  ::CloseClipboard();
  return true;
}

std::string GetSystemClipboardText(HWND hwnd) {
  if (!SystemClipboard()) return g_lazy.clip ? g_lazy.Text() : g_private_clip;
  // this window's own copy, still the clipboard's, its text not written yet: without a round trip through Windows
  if (g_lazy.snap && g_lazy.owner && ::GetClipboardOwner() == g_lazy.owner) return g_lazy.Text();
  std::string out;
  if (!OpenClip(hwnd)) return out;
  if (HANDLE h = ::GetClipboardData(CF_UNICODETEXT)) {
    if (const wchar_t* p = static_cast<const wchar_t*>(::GlobalLock(h))) {
      out = ToUtf8(p);
      ::GlobalUnlock(h);
    }
  }
  ::CloseClipboard();
  return out;
}

}  // namespace

void SetPrivateClipboardImage(const std::string& png) {
  g_private_image = png;
  g_private_clip.clear();
  g_lazy = {};
  ++g_private_seq;
}

void RenderClipboard(AppState& s, unsigned format) {
  if (!g_lazy.clip || !g_lazy.owner) return;
  const auto put = [](UINT f) {
    HGLOBAL h = nullptr;
    if (f == CF_UNICODETEXT && g_lazy.snap) h = GlobalText(g_lazy.Text());  // (without snap: written at the copy)
    if (f == CellsFormat()) h = GlobalBytes(io::ClipToBytes(*g_lazy.clip, g_lazy.source));
    if (h && !::SetClipboardData(f, h)) ::GlobalFree(h);
  };
  if (format == 0) {
    // the window closes while its copy is still on the clipboard: write what was promised, so it can be pasted later
    if (!OpenClip(g_lazy.owner)) return;
    if (::GetClipboardOwner() == g_lazy.owner) {
      put(CF_UNICODETEXT);
      if (static_cast<uint64_t>(g_lazy.clip->rows) * g_lazy.clip->cols <= kCellsAtCloseCells) put(CellsFormat());
    }
    ::CloseClipboard();
    return;
  }
  // a program pastes: it holds the clipboard open while this answers (no OpenClipboard here)
  const bool ours = s.clip_seq == ::GetClipboardSequenceNumber();
  put(format);
  if (ours) s.clip_seq = ::GetClipboardSequenceNumber();  // writing what was promised keeps the copy mode
}

void ClipboardReleased() { g_lazy = {}; }

namespace {

// Cells another YCGrid window copied. `dims` says where they came from and how large they are, which is all the checks
// before a paste ask; the cells are read for this workbook by the engine, when it pastes them (Cells), so a paste
// behind a long calculation waits in the engine's queue, not in the window
struct ForeignCopy {
  std::shared_ptr<const std::string> bytes;
  std::shared_ptr<const engine::ClipData> dims;
  std::shared_ptr<const engine::ClipData> Cells(Document& d) const {
    auto read = std::make_shared<engine::ClipData>();
    if (!io::ClipFromBytes(*bytes, d.wb_mut().styles.mut(), read.get())) return nullptr;
    read->src_sheet = 0;  // no sheet of this workbook
    read->cut = false;    // a cut is the other window's to finish: here its cells are a copy
    return read;
  }
};
std::shared_ptr<const ForeignCopy> g_foreign;
DWORD g_foreign_seq = 0;

}  // namespace

bool ForeignCellsOnClipboard() {
  if (!SystemClipboard()) return false;
  if (g_lazy.clip && g_lazy.owner && ::GetClipboardOwner() == g_lazy.owner) return false;  // this window's own copy
  return ::IsClipboardFormatAvailable(CellsFormat()) != 0;
}

namespace {

std::shared_ptr<const ForeignCopy> ForeignCells(AppState& s) {
  if (!ForeignCellsOnClipboard()) {
    g_foreign = nullptr;
    return nullptr;
  }
  if (g_foreign && g_foreign_seq == ::GetClipboardSequenceNumber()) return g_foreign;  // read once (Paste Special, then the paste)
  g_foreign = nullptr;
  auto bytes = std::make_shared<std::string>();
  if (!OpenClip(s.hwnd)) return nullptr;
  if (HANDLE h = ::GetClipboardData(CellsFormat())) {  // the other window writes them now
    if (const void* p = ::GlobalLock(h)) {
      bytes->assign(static_cast<const char*>(p), ::GlobalSize(h));
      ::GlobalUnlock(h);
    }
  }
  ::CloseClipboard();
  auto dims = std::make_shared<engine::ClipData>();
  if (bytes->empty() || !io::ClipDimsFromBytes(*bytes, dims.get())) return nullptr;  // (a later YCGrid's: its text is pasted)
  dims->src_sheet = 0;
  dims->cut = false;
  auto f = std::make_shared<ForeignCopy>();
  f->bytes = std::move(bytes);
  f->dims = std::move(dims);
  if (f->bytes->size() > (size_t{16} << 20)) return f;  // a long list isn't kept after its paste: asked for again if pasted again
  g_foreign = f;
  g_foreign_seq = ::GetClipboardSequenceNumber();  // (writing them counted as a change)
  return f;
}

}  // namespace

// a picture on the clipboard (a screenshot, a picture copied in a browser or Office): "PNG", else CF_DIB as a PNG
bool ClipboardImage(HWND hwnd, std::string* png) {
  if (!SystemClipboard()) {
    *png = g_private_image;
    return !png->empty();
  }
  bool ok = false;
  if (!OpenClip(hwnd)) return false;
  if (HANDLE h = ::GetClipboardData(::RegisterClipboardFormatW(L"PNG"))) {
    if (const void* p = ::GlobalLock(h)) {
      png->assign(static_cast<const char*>(p), ::GlobalSize(h));
      ::GlobalUnlock(h);
      ok = !png->empty();
    }
  }
  if (!ok) {
    if (HANDLE h = ::GetClipboardData(CF_DIB)) {
      if (const auto* bih = static_cast<const BITMAPINFOHEADER*>(::GlobalLock(h))) {
        const int w = bih->biWidth, hh = std::abs(bih->biHeight), bpp = bih->biBitCount;
        if (w > 0 && hh > 0 && (bpp == 24 || bpp == 32) && (bih->biCompression == BI_RGB || bih->biCompression == BI_BITFIELDS) &&
            static_cast<int64_t>(w) * hh < 50'000'000) {
          const BYTE* px = reinterpret_cast<const BYTE*>(bih) + bih->biSize + (bih->biCompression == BI_BITFIELDS ? 12 : 0) + bih->biClrUsed * 4;
          const size_t stride = ((static_cast<size_t>(w) * bpp + 31) / 32) * 4;
          Image img;
          img.w = w, img.h = hh;
          img.rgba.resize(static_cast<size_t>(w) * hh * 4);
          for (int y = 0; y < hh; ++y) {
            const BYTE* row = px + stride * static_cast<size_t>(bih->biHeight > 0 ? hh - 1 - y : y);
            for (int x = 0; x < w; ++x) {
              uint8_t* d = &img.rgba[(static_cast<size_t>(y) * w + x) * 4];
              d[0] = row[x * (bpp / 8) + 2], d[1] = row[x * (bpp / 8) + 1], d[2] = row[x * (bpp / 8)], d[3] = 255;
            }
          }
          ok = EncodePng(img, png);
        }
        ::GlobalUnlock(h);
      }
    }
  }
  ::CloseClipboard();
  return ok;
}

namespace {

// TSV (Excel's plain-text clipboard format): fields with tabs, line breaks or quotes are wrapped in double quotes
std::string ClipToTsv(const engine::Snapshot& snap, const engine::ClipData& clip) {
  std::string out;
  for (uint32_t i = 0; i < clip.rows; ++i) {
    for (uint32_t j = 0; j < clip.cols; ++j) {
      if (j) out += '\t';
      const auto& cc = clip.cells[static_cast<size_t>(i) * clip.cols + j];
      std::string t = render::FormatCellText(snap, cc.style, cc.value, -1, nullptr, nullptr, nullptr);
      if (cc.value.IsDecimal()) t = core::DecToString(core::DecFromValue(cc.value));  // all digits (PLAN §5.2a)
      if (t.find_first_of("\t\r\n\"") != std::string::npos) {
        std::string q = "\"";
        for (char ch : t) {
          if (ch == '"') q += '"';
          q += ch;
        }
        t = q + "\"";
      }
      out += t;
    }
    out += "\r\n";
  }
  return out;
}

std::vector<std::vector<std::string>> ParseTsv(const std::string& s) {
  std::vector<std::vector<std::string>> rows(1);
  std::string cell;
  bool quoted = false;
  // a quote opens a quoted field only when it is closed later; otherwise it is text (it used to swallow the rest)
  auto closes = [&](size_t from) {
    for (size_t j = from + 1; j < s.size(); ++j) {
      if (s[j] != '"') continue;
      if (j + 1 < s.size() && s[j + 1] == '"') {
        ++j;
        continue;
      }
      return true;
    }
    return false;
  };
  for (size_t i = 0; i < s.size(); ++i) {
    const char ch = s[i];
    if (quoted) {
      if (ch == '"') {
        if (i + 1 < s.size() && s[i + 1] == '"') {
          cell += '"';
          ++i;
        } else {
          quoted = false;
        }
      } else {
        cell += ch;
      }
      continue;
    }
    if (ch == '"' && cell.empty() && closes(i)) quoted = true;
    else if (ch == '\t') {
      rows.back().push_back(cell);
      cell.clear();
    } else if (ch == '\r' && i + 1 < s.size() && s[i + 1] == '\n') {
    } else if (ch == '\n' || ch == '\r') {  // LF, CRLF or a lone CR (old Mac text) ends the line
      rows.back().push_back(cell);
      cell.clear();
      rows.emplace_back();
    } else {
      cell += ch;
    }
  }
  if (!cell.empty() || !rows.back().empty()) rows.back().push_back(cell);
  while (!rows.empty() && rows.back().empty()) rows.pop_back();
  return rows;
}

}  // namespace

void SetClipboardTextUtf8(HWND hwnd, const std::string& text) { SetSystemClipboardText(hwnd, text); }
std::string ClipboardTextUtf8(HWND hwnd) { return GetSystemClipboardText(hwnd); }
bool ClipboardHasText(HWND hwnd) {
  // copied cells always give text (each row ends with a line break): no need to write it out to know
  if (g_lazy.clip && g_lazy.clip->rows > 0 && (!SystemClipboard() || (g_lazy.owner && ::GetClipboardOwner() == g_lazy.owner))) return true;
  return !GetSystemClipboardText(hwnd).empty();
}

bool CopyModeOn(const AppState& s) { return s.marquee && s.has_clip && ClipSeq() == s.clip_seq; }

void EndCopyMode(AppState& s) { s.marquee = false; }

uint32_t ClipboardSequence() { return static_cast<uint32_t>(ClipSeq()); }

uint32_t ClaimClipboard(AppState& s) {
  SetSystemClipboardText(s.hwnd, "");
  s.has_clip = false;
  s.marquee = false;
  return static_cast<uint32_t>(ClipSeq());
}

namespace {

// the copied cells become the clipboard's: outlined, and on Windows' clipboard (or the hidden instance's own)
void FinishCopy(AppState& s, engine::ClipData copied) {
  if (copied.rows == 0 || copied.cols == 0) {  // more than 20 million cells: the engine refused it
    s.has_clip = false;
    s.marquee = false;
    s.ShowError("YCGrid", TR("The selection is too large to copy (at most 20,000,000 cells)."));
    return;
  }
  s.clip = std::make_shared<const engine::ClipData>(std::move(copied));
  // the text is written when something reads it; the Clipboard pane collects it while it is shown (misc_ui.cpp)
  if (!SetSystemClipboardCopy(s.hwnd, s.snap, s.clip)) {
    // this window pastes its copy all the same; another program would paste what was copied before, so the person is told
    ReportError("YCGrid", TR("Copy"), TR("Another program is using the clipboard, so the copied cells aren't on it. They can be pasted in this window; "
                                         "to paste them elsewhere, copy them again."));
  }
  s.clip_seq = ClipSeq();
}

}  // namespace

void ApplyPendingCopy(AppState& s) {
  if (!s.pending_copy) return;
  if (!s.pending_copy->done.load(std::memory_order_acquire)) {
    ui::RequestRedrawIn(1.0 / 30);
    return;
  }
  const std::shared_ptr<AppState::PendingCopy> pc = std::move(s.pending_copy);
  s.pending_copy = nullptr;
  // something else took the clipboard meanwhile (a copy in another program): that copy came last and stays
  if (ClipSeq() != s.clip_seq) {
    s.clip = std::make_shared<const engine::ClipData>(std::move(pc->data));
    s.after_copy = nullptr;
    return;
  }
  FinishCopy(s, std::move(pc->data));
  if (std::function<void(AppState&)> paste = std::move(s.after_copy)) {
    s.after_copy = nullptr;
    if (CopyModeOn(s)) paste(s);
  }
}

void WaitForPendingCopy(AppState& s) {
  if (!s.pending_copy) return;
  if (s.engine) s.engine->Sync();  // the copy was posted before: it is done once everything sent so far is
  ApplyPendingCopy(s);
}

bool PasteAfterCopy(AppState& s, std::function<void(AppState&)> paste) {
  if (s.pending_copy && s.pending_copy->done.load(std::memory_order_acquire)) ApplyPendingCopy(s);
  if (!s.pending_copy) return false;
  // Excel pastes where the selection was when the key was pressed, on that sheet
  const uint32_t sheet = s.focus_sheet;
  const render::Selection sel = s.FocusView().sel;
  s.after_copy = [sheet, sel, paste = std::move(paste)](AppState& st) {
    if (st.focus_sheet != sheet) return;  // the person went to another sheet meanwhile: no paste lands out of sight
    st.FocusView().sel = sel;
    paste(st);
  };
  return true;
}

void CopySelection(AppState& s, bool cut, bool wait) {
  if (!s.engine || !s.snap) return;
  // a copy still with the engine and a paste waiting for it: the paste takes that copy, as it was asked first
  if (s.after_copy) WaitForPendingCopy(s);
  auto areas = SelAreas(s);
  // Excel copies a multiple selection whose areas share the same rows (or the same columns): side by side as one block
  bool same_rows = areas.size() > 1, same_cols = areas.size() > 1;
  for (const Rect& a : areas) {
    same_rows = same_rows && a.r0 == areas[0].r0 && a.r1 == areas[0].r1;
    same_cols = same_cols && a.c0 == areas[0].c0 && a.c1 == areas[0].c1;
  }
  if (areas.size() != 1 && (cut || !(same_rows || same_cols))) {
    s.ShowError("YCGrid", TR("This command can't be used on multiple selections."));
    return;
  }
  const uint32_t sheet = s.focus_sheet;
  std::function<engine::ClipData(Document&)> make;
  if (areas.size() > 1) {
    std::sort(areas.begin(), areas.end(), [&](const Rect& x, const Rect& y) { return same_rows ? x.c0 < y.c0 : x.r0 < y.r0; });
    make = [areas, sheet, same_rows, same_cols](Document& d) {
      engine::ClipData out;
      for (const Rect& a : areas) {
        engine::ClipData part = d.CopyShown(sheet, a);
        if (out.rows == 0) {
          out = std::move(part);
          continue;
        }
        if (same_rows && part.rows == out.rows) {  // columns side by side
          std::vector<engine::ClipCell> cells;
          cells.reserve(static_cast<size_t>(out.rows) * (out.cols + part.cols));
          for (uint32_t i = 0; i < out.rows; ++i) {
            cells.insert(cells.end(), out.cells.begin() + static_cast<ptrdiff_t>(i) * out.cols, out.cells.begin() + static_cast<ptrdiff_t>(i + 1) * out.cols);
            cells.insert(cells.end(), part.cells.begin() + static_cast<ptrdiff_t>(i) * part.cols, part.cells.begin() + static_cast<ptrdiff_t>(i + 1) * part.cols);
          }
          out.cells = std::move(cells);
          const uint32_t wide = out.cols + part.cols;  // the hyperlinks keep their cells
          for (auto& [idx, l] : out.links) idx = idx / out.cols * wide + idx % out.cols;
          for (auto& [idx, l] : part.links) out.links.emplace_back(idx / part.cols * wide + out.cols + idx % part.cols, std::move(l));
          out.cols += part.cols;
          out.col_widths.insert(out.col_widths.end(), part.col_widths.begin(), part.col_widths.end());
          out.merges.clear();
          out.rich.clear();
        } else if (same_cols && part.cols == out.cols) {  // rows one under the other
          engine::AppendRows(&out, std::move(part));
          out.merges.clear();
        }
      }
      out.src = Rect{areas.front().r0, areas.front().c0, areas.back().r1, areas.back().c1};
      return out;
    };
  } else {
    const Rect a = areas[0];
    // a filtered list: the rows it shows (Excel); a cut moves all of them
    make = [a, sheet, cut](Document& d) {
      engine::ClipData out = cut ? d.CopyCut(sheet, a) : d.CopyShown(sheet, a);
      out.carry_notes = true;
      return out;
    };
  }
  const Rect r = areas.size() == 1 ? areas[0] : Rect{areas.front().r0, areas.front().c0, areas.back().r1, areas.back().c1};
  s.has_clip = true;
  s.marquee = true;
  s.marquee_rect = r;
  s.marquee_sheet = sheet;
  s.status_until = 0.0;  // the status bar shows the paste hint while the copied cells are outlined (main.cpp)
  // the engine is still working on what came before (a million formulas filled, an Undo): the copy waits in its queue,
  // behind that work, and the screen goes on (Ctrl+C waited up to 2.4 s in a frame). The copied cells are outlined at
  // once; until they are ready `clip` says only where they came from, and a paste waits for them (PasteAfterCopy).
  if (!wait && !s.in_request && EngineBehind(s)) {
    auto pc = std::make_shared<AppState::PendingCopy>();
    s.engine->Post([pc, make, cut](Document& d) {
      pc->data = make(d);
      pc->data.cut = cut;
      pc->done.store(true, std::memory_order_release);
    });
    auto where = std::make_shared<engine::ClipData>();
    where->src = r, where->src_sheet = sheet, where->cut = cut;
    s.clip = std::move(where);
    s.pending_copy = std::move(pc);
    s.after_copy = nullptr;
    s.clip_seq = ClipSeq();
    ui::RequestRedrawIn(1.0 / 30);
    return;
  }
  s.pending_copy = nullptr;
  s.after_copy = nullptr;
  engine::ClipData copied = s.engine->Call([&](Document& d) { return make(d); });
  copied.cut = cut;
  FinishCopy(s, std::move(copied));
}

void PasteLink(AppState& s) {
  if (!s.engine || !s.snap || !CopyModeOn(s)) return;
  const auto areas = SelAreas(s);
  if (areas.empty()) return;
  const uint32_t sheet = s.focus_sheet;
  const Rect dst = areas.back();
  const engine::ClipData& clip = *s.clip;
  const model::Sheet* src = s.snap->Sheet(clip.src_sheet);
  if (!src) return;
  // Excel: one cell links absolutely (=$A$1), a block relatively (=A1, =A2...); another sheet's name comes first
  const std::string prefix = clip.src_sheet == sheet ? std::string() : core::QuoteSheetName(src->name) + "!";
  const bool one = clip.src.r0 == clip.src.r1 && clip.src.c0 == clip.src.c1;
  const Rect from = clip.src;
  s.engine->PostUser(TR("Paste Link"), [=](Document& d) {
    for (uint32_t i = 0; i <= from.r1 - from.r0; ++i) {
      for (uint32_t j = 0; j <= from.c1 - from.c0; ++j) d.SetFormula(sheet, dst.r0 + i, dst.c0 + j, prefix + core::CellA1(from.r0 + i, from.c0 + j, one, one));
    }
  });
  render::SelectRange(s.FocusView(), Rect{dst.r0, dst.c0, dst.r0 + (from.r1 - from.r0), dst.c0 + (from.c1 - from.c0)});
}

// File > Options > Advanced > "Alert the user when a potentially time consuming operation occurs"
// (Application.EnableLargeOperationAlert, LargeOperationCellThousandCount): a person's paste or Fill Down / Right over more cells
// than the count asks first, and runs again once it is answered Yes; a script's (inside a request) is never asked
bool AskBeforeLargeOperation(AppState& s, uint64_t cells, std::function<void()> again) {
  static bool answered = false;
  if (answered) {
    answered = false;
    return false;
  }
  const Settings& c = Config();
  if (!c.large_operation_alert || s.in_request || cells <= static_cast<uint64_t>(c.large_operation_thousands) * 1000u) return false;
  AskYesNo(s, "YCGrid",
           TR("This operation will affect a large number of cells and may take a significant amount of time to complete. Are you sure you want to continue?"),
           [again = std::move(again)]() {
             answered = true;
             again();
           });
  return true;
}

namespace {
// the cells of the selection's areas, each clamped to the sheet
uint64_t SelectionCells(AppState& s) {
  const model::Sheet* sh = s.snap ? s.snap->Sheet(s.focus_sheet) : nullptr;
  uint64_t n = 0;
  for (Rect a : SelAreas(s)) {
    if (sh) a.r1 = std::min<uint32_t>(a.r1, static_cast<uint32_t>(sh->row_limit - 1)), a.c1 = std::min<uint32_t>(a.c1, static_cast<uint32_t>(sh->col_limit - 1));
    n += static_cast<uint64_t>(a.r1 - a.r0 + 1) * (a.c1 - a.c0 + 1);
  }
  return n;
}
}  // namespace

void PasteClipboard(AppState& s, engine::PasteMode mode, bool transpose, bool skip_blanks, engine::PasteOp op) {
  if (!s.engine || !s.snap) return;
  if (PasteAfterCopy(s, [mode, transpose, skip_blanks, op](AppState& st) { PasteClipboard(st, mode, transpose, skip_blanks, op); })) return;
  const uint32_t blocks0 = s.engine->protect_blocks();  // (the Paste Options button goes when the paste is refused)
  {
    // the cells the paste reaches: the selection, or the copied block at one cell
    uint64_t cells = SelectionCells(s);
    if (CopyModeOn(s) && s.clip) cells = std::max<uint64_t>(cells, static_cast<uint64_t>(s.clip->rows) * s.clip->cols);
    if (AskBeforeLargeOperation(s, cells, [&s, mode, transpose, skip_blanks, op]() { PasteClipboard(s, mode, transpose, skip_blanks, op); })) return;
  }
  const auto areas = SelAreas(s);
  if (areas.empty()) return;
  const uint32_t sheet = s.focus_sheet;
  const Rect dst = areas.back();
  // copied cells paste while they are outlined; after Esc (or typing, an insert...) there is nothing of them to paste
  if (s.has_clip && ClipSeq() == s.clip_seq && !CopyModeOn(s)) return;
  // cells another YCGrid window copied are pasted as this window's own are: what they hold, their formulas and formats
  const std::shared_ptr<const ForeignCopy> foreign = CopyModeOn(s) ? nullptr : ForeignCells(s);
  if (CopyModeOn(s) || foreign) {
    const std::shared_ptr<const engine::ClipData> held = foreign ? foreign->dims : s.clip;  // (shared: the step below and Paste Options hold it)
    const engine::ClipData& clip = *held;
    // the cells a step pastes: this window's copy, or the other window's read for this workbook as the step runs
    const auto cells = [held, foreign](Document& d) { return foreign ? foreign->Cells(d) : held; };
    // the block as selected: whole rows / columns, though the clip holds only their used part
    uint32_t rows = transpose ? clip.cols : clip.rows, cols = transpose ? clip.rows : clip.cols;
    const model::Sheet* dsh = s.snap->Sheet(sheet);
    if (dsh) engine::PasteSize(clip, *dsh, transpose, &rows, &cols);
    Rect into = dst;
    if (dsh) into.r1 = std::min(into.r1, dsh->row_limit - 1);
    const auto end_at = [&](uint32_t tiles_r, uint32_t tiles_c) {  // the cells the paste covers, cut to the sheet
      Rect out{dst.r0, dst.c0, 0, 0};
      out.r1 = static_cast<uint32_t>(std::min<uint64_t>(uint64_t{dst.r0} + uint64_t{rows} * tiles_r, dsh ? dsh->row_limit : core::kMaxRows) - 1);
      out.c1 = static_cast<uint32_t>(std::min<uint64_t>(uint64_t{dst.c0} + uint64_t{cols} * tiles_c, core::kMaxCols) - 1);
      return out;
    };
    Rect from = clip.area.Cols() > 1 || clip.area.Rows() > 1 ? clip.area : clip.src;
    if (!clip.cut_down) from = clip.src;
    // several areas selected: the block in each of them, or Excel's refusal (Excel 16, measured 2026-12-02: a cell copied
    // and pasted on A2,A5 fills both; only the last area was)
    if (areas.size() > 1 && clip.rows && clip.cols) {
      std::vector<Rect> dests = areas;
      for (Rect& a : dests) a.r1 = std::min(a.r1, dsh ? dsh->row_limit - 1 : a.r1);
      std::vector<engine::PasteTiles> each;
      bool fits = !clip.cut && engine::TileAreas(rows, cols, dests, clip.src_sheet == sheet ? &from : nullptr, &each);
      for (const engine::PasteTiles& t : each) fits = fits && !engine::PasteTooLarge(clip, t);
      if (!fits) {
        s.ShowError("YCGrid", TR("This action won't work on multiple selections."));
        return;
      }
      const std::vector<uint32_t> group = GroupTargets(s, sheet);
      s.engine->PostUser(TR("Paste"), [=](Document& d) {
        const std::shared_ptr<const engine::ClipData> now = cells(d);
        if (!now) return;
        for (const uint32_t g : group) {
          for (size_t k = 0; k < dests.size(); ++k) {
            d.PasteRepeated(g, dests[k].r0, dests[k].c0, each[k].r, each[k].c, *now, mode, transpose, skip_blanks, op);
            if (PastesContents(mode)) d.GrowTablesOver(g, dests[k]);
          }
        }
      });
      return;
    }
    // paste repeatedly where the target is a whole multiple of the clipboard's size (Excel: a column of two pasted on
    // I1:J1 fills I1:J2, two copies side by side)
    const engine::PasteTiles tiles = engine::TilePaste(rows, cols, into, clip.src_sheet == sheet && clip.rows * clip.cols ? &from : nullptr);
    const uint32_t tile_r = tiles.r, tile_c = tiles.c;
    if (tiles.overlaps) {
      s.ShowError("YCGrid", TR("The selection isn't valid. Make sure the copy and paste areas don't overlap unless they're the same size and shape."));
      return;
    }
    // the copy area runs past the sheet's last row or column from here: Excel refuses (measured), YCGrid pasted the
    // used part and selected cells past XFD (basics seq 268656)
    if (engine::PasteRunsOffSheet(clip, dst.r0, dst.c0, transpose)) {
      s.ShowError("YCGrid", TR("We can't paste here because the Copy area and paste area aren't the same size.\n\nSelect just one cell in the "
                               "paste area or an area that's the same size, and try pasting again."));
      return;
    }
    if (engine::PasteTooLarge(clip, tiles)) {
      s.ShowError("YCGrid", TR("The selection is too large: it would write more than 20,000,000 cells. Select fewer cells."));
      return;
    }
    // a merged cell cut by the paste's edge: Excel refuses ("We can't do that to a merged cell."), YCGrid split it. One
    // the cut takes with it isn't in the way: H8:L14 merged, cut and pasted at J2 moves (Excel 16, Range.Cut and the
    // keys alike; basics seq651700 was refused)
    if (dsh) {
      const Rect out = end_at(tile_r, tile_c);
      const Rect cut_from = clip.cut_down ? clip.area : clip.src;
      for (const Rect& m : *dsh->merges) {
        if (clip.cut && clip.src_sheet == sheet && cut_from.Contains(m)) continue;
        if (m.Intersects(out) && !(m.r0 >= out.r0 && m.c0 >= out.c0 && m.r1 <= out.r1 && m.c1 <= out.c1)) {
          s.ShowError("YCGrid", TR("We can't do that to a merged cell."));
          return;
        }
      }
    }
    if (clip.cut && mode == engine::PasteMode::All && !transpose && !skip_blanks && op == engine::PasteOp::None) {
      const uint32_t src_sheet = clip.src_sheet;
      const Rect src = clip.cut_down ? clip.area : clip.src, cut_to = end_at(1, 1);  // whole rows / columns move whole, with their sizes
      s.engine->PostUser(TR("Cut"), [=](Document& d) {
        if (d.MoveCells(src_sheet, src, sheet, dst.r0, dst.c0)) d.GrowTablesOver(sheet, cut_to);
      });
      render::SelectRange(s.FocusView(), cut_to);
      // the cut cells are used up: has_clip stays, so a second Ctrl+V pastes nothing, as in Excel (it pasted the
      // copied text from the system clipboard again, formulas as values)
      s.marquee = false;
      return;
    }
    const std::vector<uint32_t> group = clip.cut ? std::vector<uint32_t>{sheet} : GroupTargets(s, sheet);  // grouped sheets (Excel)
    const Rect pasted = end_at(tile_r, tile_c);
    s.engine->PostUser(clip.cut ? TR("Cut") : TR("Paste"), [=](Document& d) {
      const std::shared_ptr<const engine::ClipData> now = cells(d);
      if (!now) return;
      d.UndoSelects(pasted);
      for (const uint32_t g : group) {
        d.PasteRepeated(g, dst.r0, dst.c0, tile_r, tile_c, *now, mode, transpose, skip_blanks, op);
        if (PastesContents(mode)) d.GrowTablesOver(g, pasted);
      }
    });
    auto& v = s.FocusView();
    render::SelectRange(v, pasted);
    // the Paste Options button: the same cells can be pasted again another way (values, formulas, transposed...)
    if (!foreign && !clip.cut && mode == engine::PasteMode::All && !transpose && !skip_blanks && op == engine::PasteOp::None && tile_r == 1 && tile_c == 1) {
      s.last_paste = AppState::LastPaste{};
      s.last_paste.active = true;
      s.last_paste.sheet = sheet;
      s.last_paste.dest = pasted;
      s.last_paste.clip = held;
      s.last_paste.blocks = blocks0;
    }
    if (clip.cut) s.marquee = false;  // used up (see above)
    return;
  }
  // external source: plain text (TSV); without text, a picture goes on the sheet at the active cell (Excel)
  const std::string text = GetSystemClipboardText(s.hwnd);
  if (text.empty() && mode == engine::PasteMode::All) {
    std::string png;
    if (ClipboardImage(s.hwnd, &png)) InsertPictureBytes(s, std::move(png));
    return;
  }
  if (text.empty()) return;
  const auto rows = ParseTsv(text);
  if (rows.empty()) return;
  size_t ncols = 0;
  for (const auto& r : rows) ncols = std::max(ncols, r.size());
  s.engine->PostUser(TR("Paste"), [=](Document& d) {
    for (size_t i = 0; i < rows.size(); ++i) {
      for (size_t j = 0; j < rows[i].size(); ++j) {
        if (rows[i][j].empty()) {  // an empty field empties its cell (the format stays), as in Excel
          const uint32_t er = dst.r0 + static_cast<uint32_t>(i), ec = dst.c0 + static_cast<uint32_t>(j);
          if (!d.GetValue(sheet, er, ec).IsEmpty() || (d.S(sheet) && d.S(sheet)->GetFormula(er, ec))) d.ClearContents(sheet, Rect::Cell(er, ec));
          continue;
        }
        d.SetInput(sheet, dst.r0 + static_cast<uint32_t>(i), dst.c0 + static_cast<uint32_t>(j), rows[i][j]);
      }
    }
  });
  render::SelectRange(s.FocusView(), Rect{dst.r0, dst.c0, dst.r0 + static_cast<uint32_t>(rows.size()) - 1, dst.c0 + static_cast<uint32_t>(std::max<size_t>(1, ncols)) - 1});
  s.marquee = false;
}

void ClearSelection(AppState& s, int what) {
  if (!s.engine) return;
  EndCopyMode(s);  // Excel: Delete ends cut / copy mode
  auto areas = SelAreas(s);
  const uint32_t sheet = s.focus_sheet;
  if (what != 1 && RefusePartOfArray(s, sheet, areas)) return;
  if (const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr; sh && !sh->merges->empty() && CutsMerge(*sh, areas)) {
    if (what != 1) return s.ShowError("YCGrid", TR("We can't do that to a merged cell."));
    areas = WithoutCutMerges(*sh, std::move(areas));
  }
  // a filtered list: only the rows it shows are cleared (Excel)
  // and the columns hidden in it, while the filter hides rows (Excel 16, measured through ExecuteMso: Clear Contents over
  // B2:D6 with column C hidden keeps C3:C6; feature walk f4-1, they were wiped)
  // and the rows hidden by hand while the filter is on, as the formats and Ctrl+D skip them (Excel 16, measured by keys:
  // Delete over B1:D7 with rows 5:6 hidden under a filter keeps B5:D6; key_diff seed 16601)
  // whether a whole table is cleared is asked of the selection, not of the rows its filter shows: the table goes, its
  // hidden rows shown with their data (Excel 16, measured by keys 2026-12-12, finder f17-13; it kept the table and its
  // header became Column1..Column4)
  const std::vector<Rect> selected = areas;
  if (const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr) areas = engine::FilterVisibleCells(*sh, areas, true);
  const std::vector<uint32_t> group = GroupTargets(s, sheet);  // grouped sheets are cleared too (Excel)
  // Delete on one empty cell beside the data (in a column the used range doesn't reach, or on an empty sheet) changes
  // nothing and leaves no Undo step: Ctrl+Z after it takes back the edit before (Excel 16, measured by keys 2026-12-12,
  // finder f30-1)
  if (const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr;
      what == 0 && group.size() == 1 && selected.size() == 1 && selected[0].IsCell() && sh && sh->IsEmptyCell(selected[0].r0, selected[0].c0)) {
    Rect used;
    if (!engine::UsedArea(*sh, &used) || selected[0].c0 < used.c0 || selected[0].c0 > used.c1) return;
  }
  // (Clear Formats too: a row grown by a font fits again once the formats go; Excel 16, measured 2026-12-08)
  const auto fit = FitRowsAfterClear(s, sheet, areas, what != 0);
  // an AutoFilter whose whole header row the selection's first area holds goes (Clear Formats too: Excel 16, measured
  // 2026-12-10 through ExecuteMso: A1:D1 of a filtered A1:D6 turns the filter off and shows its rows, A1:B6 keeps it;
  // feature walk f4-8). Only the first area, in Excel's order, is asked: Delete over B6,A1:D1, or over Ctrl+A's list
  // with B6 deselected (A5:D6,A4:C4,A1:D3), keeps the filter (measured by keys 2026-12-14, key_diff seed 8201)
  const std::vector<Rect> in_order = render::AreasInExcelOrder(s.FocusView().sel);
  const Rect first_area = in_order.empty() ? (selected.empty() ? Rect{} : selected.front()) : in_order.front();
  const bool has_first = !in_order.empty() || !selected.empty();
  s.engine->PostUser(what == 0 ? TR("Clear Contents") : (what == 1 ? TR("Clear Formats") : TR("Clear All")), [=](Document& d) {
    for (const uint32_t g : group) {
      if (what != 1) {
        for (const Rect& a : selected) d.ClearTablesIn(g, a);  // a whole table cleared goes away (Excel)
      }
      if (has_first) d.ClearFilterIn(g, first_area);
      for (const Rect& a : areas) {
        if (what == 0) d.ClearContents(g, a);
        else if (what == 1) d.ClearFormats(g, a);
        else d.ClearAll(g, a, engine::kSrcUser, /*everything=*/true);
      }
    }
    for (const auto& [row, h] : fit) d.FitRowHeight(sheet, row, h);
  });
}

namespace {

// Insert Copied Cells / Insert Cut Cells: room is made at the selection for the copied cells (whole rows, whole columns,
// or cells shifted right / down), then they are pasted there, or moved there and their old place closed up, in one step
void InsertCellsAt(AppState& s, int what, const Rect& at, uint32_t src_sheet, const Rect& src, bool cut, std::shared_ptr<const engine::ClipData> clip) {
  const uint32_t sheet = s.focus_sheet;
  const uint32_t n_rows = static_cast<uint32_t>(src.Rows()), n_cols = static_cast<uint32_t>(src.Cols());
  Rect dest;
  if (what == 1) dest = Rect{at.r0, src.c0, at.r0 + n_rows - 1, src.c1};
  else if (what == 2) dest = Rect{src.r0, at.c0, src.r1, at.c0 + n_cols - 1};
  else dest = Rect{at.r0, at.c0, at.r0 + n_rows - 1, at.c0 + n_cols - 1};
  s.engine->PostUser(cut ? TR("Insert Cut Cells") : TR("Insert Copied Cells"),
                     [=](Document& d) { d.InsertClipAt(sheet, what, dest, src_sheet, src, cut, *clip); });
  // the inserted cells end up where they were inserted (a source above them closed up first)
  Rect sel = dest;
  if (cut && src_sheet == sheet) {
    if (what == 1 && src.r0 < at.r0) sel.r0 -= n_rows, sel.r1 -= n_rows;
    if (what == 2 && src.c0 < at.c0) sel.c0 -= n_cols, sel.c1 -= n_cols;
  }
  if (cut && src_sheet == sheet && what == 3 && src.c0 == dest.c0 && src.c1 == dest.c1 && src.r0 < at.r0) sel.r0 -= n_rows, sel.r1 -= n_rows;
  if (cut && src_sheet == sheet && what == 4 && src.r0 == dest.r0 && src.r1 == dest.r1 && src.c0 < at.c0) sel.c0 -= n_cols, sel.c1 -= n_cols;
  if (what == 1) sel.c0 = 0, sel.c1 = s.FocusSheet() ? s.FocusSheet()->col_limit - 1 : sel.c1;
  if (what == 2) sel.r0 = 0, sel.r1 = s.FocusSheet() ? s.FocusSheet()->row_limit - 1 : sel.r1;
  render::SelectRange(s.FocusView(), sel);
  if (what == 1) s.FocusView().sel.mode = render::SelectMode::Rows;
  if (what == 2) s.FocusView().sel.mode = render::SelectMode::Cols;
}

void InsertClip(AppState& s, int what, const Rect& at) {
  if (PasteAfterCopy(s, [what, at](AppState& st) { InsertClip(st, what, at); })) return;
  const std::shared_ptr<const engine::ClipData> held = s.clip;
  InsertCellsAt(s, what, at, s.marquee_sheet, s.marquee_rect, held->cut, held);
  if (held->cut) EndCopyMode(s);
}

}  // namespace

void InsertDrop(AppState& s, uint32_t sheet, const Rect& src, int dir, uint32_t r, uint32_t c, bool copy) {
  const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr;
  if (!sh || !s.engine) return;
  const bool full_rows = src.c0 == 0 && src.c1 >= sh->col_limit - 1, full_cols = src.r0 == 0 && src.r1 >= sh->row_limit - 1;
  const int what = full_rows ? 1 : full_cols ? 2 : dir == 1 ? 3 : 4;
  // inserted right where the cells are (or just after them): nothing moves
  if (!copy && ((what == 1 || what == 3) ? (r >= src.r0 && r <= src.r1 + 1 && (what == 1 || c == src.c0))
                                         : (c >= src.c0 && c <= src.c1 + 1 && (what == 2 || r == src.r0)))) {
    return;
  }
  engine::ClipData clip;
  if (copy) clip = s.engine->Call([&](Document& d) { return d.Copy(sheet, src); });
  clip.cut = !copy;
  s.focus_sheet = sheet;
  InsertCellsAt(s, what, Rect{r, c, r, c}, sheet, src, !copy, std::make_shared<const engine::ClipData>(std::move(clip)));
}

bool InsertCopiedAt(AppState& s, const Rect& at, int what) {
  // Python's Range.Insert while cells are copied or cut: Insert Copied Cells / Insert Cut Cells there (Excel)
  if (!CopyModeOn(s)) return false;
  InsertClip(s, what, at);
  return true;
}

const model::Table* SelectionTable(AppState& s, Rect* area) {
  const model::Sheet* sh = s.FocusSheet();
  const auto& sel = s.FocusView().sel;
  if (!sh || sh->tables->empty() || sel.areas.size() != 1 || sel.mode != render::SelectMode::Cells) return nullptr;
  const Rect a = sel.areas.back();
  for (const model::Table& t : *sh->tables) {
    if (t.range.Contains(a.r0, a.c0) && t.range.Contains(a.r1, a.c1)) {
      if (area) *area = a;
      return &t;
    }
  }
  return nullptr;
}

bool TableRowsCols(AppState& s, bool insert, int what) {
  Rect a{};
  const model::Table* t = SelectionTable(s, &a);
  if (!t || !s.engine) return false;
  const uint32_t sheet = s.focus_sheet, id = t->id;
  // a table its filter hides rows of: its rows are deleted as shown, and none is inserted (Excel 16, measured by keys
  // 2026-12-12, finders f17-11, f17-12: Shift+Space, Ctrl+- over A2:D6 keeps the hidden AAPL row; Ctrl+Shift+= changes
  // nothing, Insert Table Rows is grayed there)
  const model::Sheet* fsh = s.FocusSheet();
  const bool filtered = !t->filter.hidden.empty() ||
                        (fsh && fsh->autofilter->on && fsh->autofilter->range == t->range && !fsh->autofilter->hidden.empty());
  if (filtered && insert) return true;
  std::vector<uint32_t> lines;  // the table's data rows or columns the selection takes, as indexes
  if (what == 1) {
    const Rect d = t->Data();
    for (uint32_t r = std::max(a.r0, d.r0); d.r0 <= d.r1 && r <= std::min(a.r1, d.r1); ++r) {
      if (filtered && fsh && fsh->rows->IsHidden(r)) continue;
      lines.push_back(r - d.r0);
    }
  } else {
    for (uint32_t c = a.c0; c <= a.c1; ++c) lines.push_back(c - t->range.c0);
  }
  // the header or totals row alone: Ctrl+- does nothing, Ctrl+Shift+= takes them as cells and opens the Insert dialog
  // (Excel 16, measured by keys 2026-12-05 in Excels of their own, key_diff seed 7913: Shift+Space on the header then
  // Ctrl+Shift+= waits in a dialog; YCGrid did nothing)
  // ... but Ctrl+- over the totals row's cells takes the totals row away, the cells above selected (Excel 16, measured by
  // keys 2026-12-12, finder f17-9: Shift+Space, Ctrl+- on row 7 of A1:D7 leaves A1:D6 without totals, A6:D6 selected)
  if (lines.empty() && !insert && what == 1 && t->totals && a.r0 == t->range.r1 && a.r1 == t->range.r1) {
    if (RefuseReadOnlyUi(s)) return true;
    s.engine->PostUser(TR("Delete Table Rows"), [=](Document& d) { d.UpdateTable(sheet, id, [](model::Table& x) { x.totals = false; }); });
    auto& sel = s.FocusView().sel;
    if (a.r0 > 0) {
      sel.areas.assign(1, Rect{a.r0 - 1, a.c0, a.r1 - 1, a.c1});
      sel.act_r = sel.anc_r = a.r0 - 1;
    }
    return true;
  }
  if (lines.empty()) return !insert;
  if (RefuseReadOnlyUi(s)) return true;
  s.repeat_command.clear();
  EndCopyMode(s);  // Excel: an insert or delete ends cut / copy mode
  s.last_insert = AppState::LastInsert{};
  const char* label = what == 1 ? (insert ? TR("Insert Table Rows") : TR("Delete Table Rows"))
                                : (insert ? TR("Insert Table Columns") : TR("Delete Table Columns"));
  s.engine->PostUser(label, [=](Document& d) {
    if (what == 1) {
      // rows: as many as are selected above the first one, or each run of them from the last one up, a run in one move
      // of the cells (a row at a time, 50 rows of a 300,000-row table took 25 s)
      if (insert) {
        d.TableInsertRows(sheet, id, lines.front(), static_cast<uint32_t>(lines.size()));
        return;
      }
      // the rows a filter shows go as whole sheet rows, every run of them in one shift: what stands beside them goes
      // too, and a range over them shrinks (Excel 16, measured 2026-12-27: the visible rows of A1:C9 deleted take E2,
      // E4 and E5 with them and =SUM(A2:E9) beside the table is =SUM(A2:E4)). A run at a time, each moving the table's
      // cells under it, the shown rows of a 300,000-row table never ended
      if (const model::Table* tb = filtered ? d.TableById(sheet, id) : nullptr) {
        const uint32_t first = tb->Data().r0;
        std::vector<Rect> runs;
        for (const uint32_t line : lines) {
          if (!runs.empty() && runs.back().r1 + 1 == first + line) runs.back().r1 = first + line;
          else runs.push_back(Rect{first + line, 0, first + line, core::kMaxCols - 1});
        }
        if (runs.size() == 1) d.DeleteRows(sheet, runs[0].r0, static_cast<uint32_t>(runs[0].Rows()));
        else d.DeleteRowRuns(sheet, runs);
        return;
      }
      for (size_t hi = lines.size(); hi > 0;) {
        size_t lo = hi - 1;
        while (lo > 0 && lines[lo - 1] + 1 == lines[lo]) --lo;
        if (!d.TableDeleteRows(sheet, id, lines[lo], static_cast<uint32_t>(hi - lo))) break;
        hi = lo;
      }
      return;
    }
    if (insert) {
      // as many columns as are selected, left of the first one
      for (size_t i = 0; i < lines.size(); ++i) {
        if (!d.TableInsertColumn(sheet, id, lines.front() + static_cast<int64_t>(i))) break;  // (named left to right: Column1, Column2)
      }
    } else {
      for (auto it = lines.rbegin(); it != lines.rend(); ++it) {
        if (!d.TableDeleteColumn(sheet, id, *it)) break;
      }
    }
  });
  return true;
}

void InsertOrDelete(AppState& s, bool insert, int what) {
  if (!s.engine) return;
  s.repeat_command.clear();
  const auto areas = SelAreas(s);
  if (areas.empty()) return;
  const auto mode = s.FocusView().sel.mode;
  const model::Sheet* sh = s.FocusSheet();
  // in a table Ctrl+- and Ctrl+Shift+= insert and delete its rows or columns without a dialog: columns when the
  // selection is taller than wide, else rows; deleting across every column deletes rows, and the whole table its
  // cells (Excel 16, measured by keys posted to its sheet window)
  Rect ta{};
  if (what == 0 && !(insert && CopyModeOn(s))) {
    if (const model::Table* t = SelectionTable(s, &ta)) {
      if (!insert && ta == t->range) {
        what = 4;
      } else {
        const bool all_cols = ta.c0 == t->range.c0 && ta.c1 == t->range.c1;
        if (TableRowsCols(s, insert, ta.Rows() > ta.Cols() && (insert || !all_cols) ? 2 : 1)) return;
      }
    }
  }
  // whole rows / columns selected any way (header, Name Box, Go To, Python) insert and delete rows / columns
  const Rect sa = areas.back();
  const bool all_rows = sh && sa.r0 == 0 && sa.r1 >= sh->row_limit - 1, all_cols = sh && sa.c0 == 0 && sa.c1 >= sh->col_limit - 1;
  // whole rows or columns among other cells (Ctrl+Space after Ctrl+clicks): refused (Excel 16, measured by keys
  // 2026-12-01); the columns of every area were inserted or deleted
  if (what == 0 && sh && areas.size() > 1) {
    size_t lines = 0;
    for (const Rect& x : areas) lines += (x.r0 == 0 && x.r1 >= sh->row_limit - 1) || (x.c0 == 0 && x.c1 >= sh->col_limit - 1) ? 1 : 0;
    if (lines && lines < areas.size()) {
      s.ShowMessage("YCGrid", TR("This command cannot be used with selections that contain entire rows or columns, and also other cells. "
                       "Try selecting only entire rows, entire columns, or just groups of cells."));
      return;
    }
  }
  if (what == 0) {
    // whole columns with whole rows (B:C and 4:4): Excel 16 does nothing and says nothing (measured by keys 2026-12-03)
    if (sh && areas.size() > 1) {
      bool rows = false, cols = false;
      for (const Rect& x : areas) {
        // (the whole sheet counts as both: B:C with 1:1048576, as Shift+Space gives over a merged cell down every row,
        // changes nothing and says nothing either, measured by keys 2026-12-05; it said "overlapping selections")
        const bool all_r = x.r0 == 0 && x.r1 >= sh->row_limit - 1, all_c = x.c0 == 0 && x.c1 >= sh->col_limit - 1;
        rows = rows || (all_c && (!all_r || areas.size() > 1));
        cols = cols || (all_r && (!all_c || areas.size() > 1));
      }
      if (rows && cols) return;
    }
    for (size_t i = 0; i < areas.size(); ++i) {
      for (size_t k = i + 1; k < areas.size(); ++k) {
        if (areas[i].Intersects(areas[k])) return s.ShowMessage("YCGrid", TR("Cannot use that command on overlapping selections."));
      }
    }
  }
  // cells copied or cut (outlined): Insert becomes Insert Copied Cells / Insert Cut Cells
  const bool paste_in = insert && CopyModeOn(s) && sh;
  const model::Sheet* src_sh = paste_in && s.snap ? s.snap->Sheet(s.marquee_sheet) : nullptr;
  const bool clip_rows = src_sh && s.marquee_rect.c0 == 0 && s.marquee_rect.c1 >= src_sh->col_limit - 1;
  const bool clip_cols = src_sh && s.marquee_rect.r0 == 0 && s.marquee_rect.r1 >= src_sh->row_limit - 1;
  if (what == 0) {
    if (paste_in && clip_rows) what = 1;
    else if (paste_in && clip_cols) what = 2;
    else if (paste_in) {
      s.OpenDialog(Dialog::InsertCells);  // Insert Paste: shift the cells right or down
      return;
    } else if (mode == render::SelectMode::Rows || (all_cols && !all_rows) || (!insert && all_rows && all_cols)) {
      // (the whole sheet: Ctrl+- deletes its rows without asking, Excel 16 measured by keys 2026-12-03)
      what = 1;
    } else if (mode == render::SelectMode::Cols || (all_rows && !all_cols)) what = 2;
    else {
      s.OpenDialog(insert ? Dialog::InsertCells : Dialog::DeleteCells);
      return;
    }
  }
  // F4 repeats what this did: whole rows / columns again, not Insert... with its dialog on a single cell (Excel)
  if (what == 1 || what == 2) s.repeat_command = std::string(insert ? "Insert" : "Delete") + (what == 1 ? "Rows" : "Columns");
  const uint32_t sheet = s.focus_sheet;
  const Rect a = areas.back();
  if (paste_in && ((what == 1 && clip_rows) || (what == 2 && clip_cols) || ((what == 3 || what == 4) && !clip_rows && !clip_cols))) {
    InsertClip(s, what, a);
    return;
  }
  EndCopyMode(s);  // Excel: an insert or delete ends cut / copy mode
  s.last_insert = AppState::LastInsert{};
  if (insert) {  // the Insert Options button: the inserted cells can take their formats from the other side, or none
    s.last_insert.active = true;
    s.last_insert.sheet = sheet;
    s.last_insert.what = what;
    s.last_insert.rect = a;
    s.last_insert.sel = SelRect(s);
  }
  const char* label = insert ? TR("Insert") : TR("Delete");
  // a multiple selection: every area (Excel), the last ones first so the others stay where they are. Rows (columns) of
  // several areas, Excel 16 (measured through ExecuteMso 2026-12-06, data_diff seed 913): the same lines once; lines next
  // to each other each inserted at their own place (A1:A2,C3:C4 inserts two rows above row 1 and two above row 3);
  // lines that overlap the first up to where the next begins (A1:A2,C2:C3: one row above row 1, two above row 2); areas
  // whose cells overlap nothing. They were joined into one span, four rows above row 1
  std::vector<Rect> order = areas;
  if (what == 1 || what == 2) {
    for (size_t i = 0; i < areas.size(); ++i) {
      for (size_t k = i + 1; k < areas.size(); ++k) {
        if (areas[i].Intersects(areas[k])) return s.ShowMessage("YCGrid", TR("Cannot use that command on overlapping selections."));
      }
    }
    auto lo = [&](const Rect& x) { return what == 1 ? x.r0 : x.c0; };
    auto hi = [&](const Rect& x) { return what == 1 ? x.r1 : x.c1; };
    std::sort(order.begin(), order.end(), [&](const Rect& x, const Rect& y) { return lo(x) != lo(y) ? lo(x) < lo(y) : hi(x) > hi(y); });
    std::vector<Rect> spans;
    for (const Rect& x : order) {
      if (!spans.empty() && lo(x) == lo(spans.back())) continue;  // (the same first line: the longer span, sorted first)
      if (!spans.empty() && lo(x) <= hi(spans.back())) {
        Rect& prev = spans.back();
        if (what == 1) prev.r1 = x.r0 - 1;
        else prev.c1 = x.c0 - 1;
      }
      spans.push_back(x);
    }
    order = std::move(spans);
  }
  // rows of a filtered list: only the rows it shows are deleted, the ones it hides between them stay (Excel); every
  // row picked hidden (the Name Box): those rows themselves. Python's Rows(...).Delete deletes them all, as Excel's
  if (insert && what == 1 && sh) {
    // rows inserted over rows a filter hides: as many as it shows (Excel 16, measured by keys 2026-12-01: rows 1:6 with
    // row 2 filtered out insert five; rows hidden by hand count)
    // (and while the filter hides rows, those hidden by hand: rows 3:5 with row 4 hidden by hand insert two; Excel 16,
    // measured through ExecuteMso 2026-12-10, feature walk f4-25)
    const bool filtered = engine::FilterHidesRows(*sh);
    for (Rect& x : order) {
      uint32_t hid = 0;
      for (uint32_t r = x.r0; r <= std::min(x.r1, sh->row_limit - 1); ++r) hid += engine::FilterHidRow(*sh, r) || (filtered && sh->rows->IsHidden(r)) ? 1 : 0;
      if (hid && hid < x.Rows()) x.r1 -= hid;
    }
    if (order.size() == 1 && areas.size() == 1 && !(order[0] == a) && s.FocusView().sel.mode == render::SelectMode::Rows) {
      auto& rsel = s.FocusView().sel;
      rsel.areas[0].r1 = order[0].r1;
      if (rsel.act_r > order[0].r1) rsel.act_r = order[0].r0;
    }
  }
  // while a filter hides rows a person deletes the lines they can see: the rows hidden by hand and the hidden columns in
  // the selection stay (Excel 16, measured through ExecuteMso 2026-12-10: B3:D3 with column C hidden deletes B and D,
  // B3:B5 with row 4 hidden by hand rows 3 and 5; feature walk f4-25, the hidden data went with them)
  if (!insert && what == 1 && sh) {
    std::vector<Rect> shown = engine::FilterShownRuns(*sh, order, true);
    if (!shown.empty()) order = std::move(shown);
  }
  if (!insert && what == 2 && sh && engine::FilterHidesRows(*sh)) {
    // an area whose rows the filter hides all is no column a person sees: B2,D4 with row 2 filtered out deletes column D
    // alone, A2,D2 (nothing shown) both (Excel 16, measured through ExecuteMso 2026-12-15, data_diff seed 1701)
    std::vector<Rect> seen;
    for (const Rect& x : order) {
      const int64_t last = std::min<int64_t>(x.r1, int64_t{sh->row_limit} - 1);
      if (sh->rows->NextVisible(x.r0, 1, last + 1) >= 0) seen.push_back(x);
    }
    if (!seen.empty()) order = std::move(seen);
    std::vector<Rect> shown;
    for (const Rect& x : order) {
      uint32_t from = x.c0;
      for (uint32_t c = x.c0; c <= std::min(x.c1, core::kMaxCols - 1); ++c) {
        if (!sh->cols->IsHidden(c)) continue;
        if (c > from) shown.push_back(Rect{x.r0, from, x.r1, c - 1});
        from = c + 1;
      }
      if (from <= x.c1) shown.push_back(Rect{x.r0, from, x.r1, x.c1});
    }
    if (!shown.empty()) order = std::move(shown);
  }
  std::sort(order.begin(), order.end(), [&](const Rect& x, const Rect& y) {
    if (what == 2 || what == 4) return x.c0 != y.c0 ? x.c0 > y.c0 : x.r0 > y.r0;
    return x.r0 != y.r0 ? x.r0 > y.r0 : x.c0 > y.c0;
  });
  if (order.size() > 1) s.last_insert.active = false;
  const std::vector<uint32_t> group = GroupTargets(s, sheet);  // grouped sheets too (Excel)
  // the whole sheet deleted: its columns too, whose widths and hidden columns go with them (Excel 16, measured by keys
  // 2026-12-05: column C hidden comes back after Ctrl+- over the whole sheet; key_diff seed 7907)
  // (a filter hiding rows: only the rows it shows go, the columns stay, measured: key_diff fixture case 4210)
  const bool whole_sheet = !insert && what == 1 && sh && areas.size() == 1 && all_rows && all_cols && !engine::FilterHidesRows(*sh);
  const std::shared_ptr<std::atomic<bool>> refused_flag = s.last_insert.refused;
  s.engine->PostUser(label, [=](Document& d) {
    // every area of every grouped sheet is asked first: one refused refuses the command, as in Excel (the first areas
    // were deleted, then a later one refused with a message: a change half made)
    for (const uint32_t g : group) {
      for (const Rect& x : order) {
        const bool refused = what == 1   ? d.RefuseRowsCols(g, true, insert, x.r0, static_cast<uint32_t>(x.Rows()))
                             : what == 2 ? d.RefuseRowsCols(g, false, insert, x.c0, static_cast<uint32_t>(x.Cols()))
                             : insert    ? d.RefuseInsertCells(g, x, what == 3)
                                         : d.RefuseDeleteCells(g, x, what == 3);
        if (refused) {
          refused_flag->store(true);  // no Insert Options button for an insert that wasn't made
          return;
        }
      }
    }
    for (const uint32_t g : group) {
      // many runs of whole rows (the rows a filter shows): deleted together, the cells moved once (finder f21-2)
      if (what == 1 && !insert && order.size() > 1 && !whole_sheet) {
        d.DeleteRowRuns(g, order);
        continue;
      }
      for (const Rect& x : order) {
        switch (what) {
          case 1:
            if (insert) d.InsertRows(g, x.r0, static_cast<uint32_t>(x.Rows())), d.RecordInsertedLines(g, true, x.r0, static_cast<uint32_t>(x.Rows()));
            else d.DeleteRows(g, x.r0, static_cast<uint32_t>(x.Rows()));
            if (whole_sheet) d.DeleteCols(g, 0, core::kMaxCols);
            break;
          case 2:
            if (insert) d.InsertCols(g, x.c0, static_cast<uint32_t>(x.Cols())), d.RecordInsertedLines(g, false, x.c0, static_cast<uint32_t>(x.Cols()));
            else d.DeleteCols(g, x.c0, static_cast<uint32_t>(x.Cols()));
            break;
          case 3:
            if (insert) {
              const bool rows_of = d.CoversTableWidth(g, x);
              if (d.InsertCells(g, x, true) && rows_of) d.FillCalculatedColumns(g, x.r0, static_cast<uint32_t>(x.Rows()));
            } else {
              d.DeleteCells(g, x, true);
            }
            break;
          default:
            if (insert) d.InsertCells(g, x, false);
            else d.DeleteCells(g, x, false);
            break;
        }
      }
    }
  });
}

namespace {

// the totals AutoSum writes over one area, and the area grown to take them in (several areas: each one's, written
// together as one step)
struct AutoSumOut {
  std::vector<std::pair<core::CellPos, std::string>> cells;
  Rect grown{};
  bool any = false;
  bool edit = false;  // its one cell is edited instead
  std::optional<core::CellPos> first;  // whole lines: their first number, where a label before it gives way
};
using AutoSumWritten = std::map<std::pair<uint32_t, uint32_t>, std::string>;  // the totals of the areas before, by row and column

void AutoSumIn(AppState& s, const char* fn, const Rect sel, AutoSumOut* collect, const AutoSumWritten& written = {});

// AutoSum's formulas, entered as typed. A table's column takes a typed formula down all its rows, and looks through
// the column before it does: for the first formula written into a column, not again for each one under it (they are
// the same formula, moved). A total for each row beside a table of 300,000 rows looked through the column 300,000
// times and never ended
void EnterTotals(Document& d, uint32_t sheet, const std::vector<std::pair<core::CellPos, std::string>>& cells, const char* lead) {
  const bool was = d.no_calculated_fill;
  std::unordered_set<uint32_t> columns;
  for (const auto& [at, text] : cells) {
    d.no_calculated_fill = was || !columns.insert(at.col).second;
    d.SetInput(sheet, at.row, at.col, lead + text);
  }
  d.no_calculated_fill = was;
}

}  // namespace

void AutoSum(AppState& s, const char* fn) {
  if (!s.FocusSheet() || !s.engine || !s.snap) return;
  auto& v = s.FocusView();
  // several areas: each one gets its totals as if it were selected alone, all written as one step, and every area
  // grows to take its totals in (Excel 16, measured by keys 2026-11-29: Alt+= over A1:B2,D4:E5 writes =SUM(A1:A2)
  // in A3 and =SUM(D4:D5) in D6, the selection A1:B3,D4:E6); only the active area got its totals. Whole columns or rows
  // alike: D:D,B:B gets both columns' totals, F:F,B:B (F empty) edits F1 alone, E:XFD,A:C on an empty sheet edits E1
  // (Excel 16, measured by keys 2026-12-21, key_diff seed 17301, 24 cases on three sheets)
  if (v.sel.areas.size() > 1) {
    const std::vector<Rect> order = render::AreasInExcelOrder(v.sel);
    // Cells selected one by one (B7, Ctrl+click on D7) get each its proposal, one after the other, the later seeing the
    // earlier totals; the first that holds something, or has nothing to add up, is edited alone instead and the areas
    // after it get nothing (measured by keys 2026-12-01: E5,B3 is =SUM(B5:D5) in E5 and =SUM(B2) edited in B3)
    std::vector<std::pair<core::CellPos, std::string>> all;
    std::vector<Rect> grown;
    AutoSumWritten written;
    std::optional<core::CellPos> edit;
    Rect edit_area{};
    std::vector<std::optional<core::CellPos>> firsts;
    const int64_t rows = s.FocusSheet()->row_limit;
    for (const Rect& a : order) {
      AutoSumOut o;
      AutoSumIn(s, fn, a, &o, written);
      // whole columns that hold the active cell, among other areas: the active cell gets its own proposal, written, in
      // place of the total in the sheet's last row, and the active cell goes one down (Excel 16, measured by keys and
      // through ExecuteMso 2026-12-09, key_diff seed 7958: F2,D:D with 7 in D1 and D2 active writes =SUM(D1) in D2 and
      // nothing in D1048576, D:D alone =SUM(D1:D1048575) there; with D1:D5 filled and D6 active =SUM(D1:D5) in D6)
      if (!o.edit && a.r0 == 0 && int64_t{a.r1} >= rows - 1 && a.Contains(v.sel.act_r, v.sel.act_c)) {
        // (numbers above it in the column: from the column's first row to the cell above, =SUM(D1:D5) in D6 over 11 in
        // D5 alone; none: the cell's own proposal, =SUM(B2:C2) in D2 under an empty D1)
        const model::Sheet* fs = s.FocusSheet();
        bool above = false;
        for (uint32_t r = 0; r < v.sel.act_r && !above; ++r) above = fs->GetValue(r, v.sel.act_c).IsNumeric();
        o.cells.clear();
        if (above) {
          const std::string top = core::CellA1(0, v.sel.act_c), last = core::CellA1(v.sel.act_r - 1, v.sel.act_c);
          o.cells.push_back({core::CellPos{v.sel.act_r, v.sel.act_c}, std::string(fn) + "(" + (v.sel.act_r == 1 ? top : top + ":" + last) + ")"});
        } else {
          AutoSumOut one;
          AutoSumIn(s, fn, Rect::Cell(v.sel.act_r, v.sel.act_c), &one, written);
          if (!one.edit) o.cells = one.cells;
        }
      }
      // whole rows that hold the active cell, among other areas, total the active cell's row up to it, and nothing at the
      // row's end (Excel 16, measured by keys 2026-12-18, key_diff seed 14901, 84 cases on two sheets): an empty active
      // cell gets the sum of the cells left of it, from after the last label (else column A): E4 =SUM(B4:D4) beside
      // TSMC, 30, 3, =B4*C4, B7 =SUM(A7) under nothing; a filled one gives the row up to it its total, as if selected
      // alone, when that holds two numbers or more: C4 active, =SUM(B4:C4) in E4 past D4; B4 or A4 active, nothing
      const model::Sheet* fs = s.FocusSheet();
      auto holds = [&](uint32_t r, uint32_t c) { return !fs->GetValue(r, c).IsEmpty() || fs->GetFormula(r, c) != 0; };
      // (an empty active cell in a row that holds nothing, with no other area in it, keeps the row's own totals: C9,4:4
      // with C4 active over numbers in rows 2:3 writes each column's total in row 4)
      auto row_or_area = [&](uint32_t r) {
        for (const Rect& other : order) {
          if (!(other == a) && a.Contains(other)) return true;
        }
        for (uint32_t k = 0; k <= std::min<uint32_t>(fs->used.c1, core::kMaxCols - 1); ++k) {
          if (holds(r, k)) return true;
        }
        return false;
      };
      if (!o.edit && a.c0 == 0 && a.c1 >= core::kMaxCols - 1 && !(a.r0 == 0 && int64_t{a.r1} >= rows - 1) &&
          a.Contains(v.sel.act_r, v.sel.act_c) && (holds(v.sel.act_r, v.sel.act_c) || row_or_area(v.sel.act_r))) {
        const uint32_t r = v.sel.act_r, c = v.sel.act_c;
        o.cells.clear();
        if (!holds(r, c)) {
          uint32_t start = 0;
          for (uint32_t k = c; k-- > 0;) {
            if (fs->GetValue(r, k).IsString()) {
              start = k + 1;
              break;
            }
          }
          if (start < c) {
            const std::string from = core::CellA1(r, start), to = core::CellA1(r, c - 1);
            o.cells.push_back({core::CellPos{r, c}, std::string(fn) + "(" + (start + 1 == c ? from : from + ":" + to) + ")"});
          }
        } else {
          int numbers = 0;
          for (uint32_t k = 0; k <= c && numbers < 2; ++k) numbers += fs->GetValue(r, k).IsNumeric();
          AutoSumOut part;
          if (numbers >= 2) AutoSumIn(s, fn, Rect{r, 0, r, c}, &part, written);
          if (numbers >= 2 && !part.edit) o.cells = part.cells;
        }
      }
      // empty whole rows that don't hold the active cell, among other areas: the row's first cell is edited, the row
      // selected (Excel 16, measured by keys 2026-12-18, key_diff seed 14901: B7,4:4 with B7 active over numbers in
      // rows 2:3 writes =SUM(B5:B6) in B7 and edits A4 of 4:4; with C4 active the columns' totals go in row 4)
      if (!o.edit && order.size() > 1 && a.c0 == 0 && a.c1 >= core::kMaxCols - 1 && !(a.r0 == 0 && int64_t{a.r1} >= rows - 1) &&
          !a.Contains(v.sel.act_r, v.sel.act_c) && fs->has_used) {
        bool filled = false;
        const Rect in_rows{a.r0, fs->used.c0, std::min(a.r1, fs->used.r1), fs->used.c1};
        if (in_rows.r0 <= in_rows.r1) {
          engine::ForEachCellInTiles(fs->values, in_rows, [&](uint32_t, uint32_t, const model::ValueTile& tl, uint32_t idx) { filled = filled || tl.Occupied(idx); });
          engine::ForEachCellInTiles(fs->meta, in_rows, [&](uint32_t, uint32_t, const model::MetaTile& tl, uint32_t idx) { filled = filled || tl.formula[idx] != 0; });
        }
        if (!filled) {
          o.edit = true;
          o.cells.clear();
        }
      }
      // whole lines that hold only totals the areas before them just wrote get nothing, the active cell left where it
      // is: Alt+= over A5:B6,7:7 of a list with A7 active writes =SUM(B5:B6) in B7, the selection B5:B7,7:7, and Enter
      // goes on to B7 (Excel 16, measured by keys 2026-12-16, key_diff seed 13901, three sheets)
      const bool whole = (a.r0 == 0 && int64_t{a.r1} >= rows - 1) || (a.c0 == 0 && a.c1 >= core::kMaxCols - 1);
      if (o.edit && whole) {
        for (const auto& [at, text] : written) {
          if (!a.Contains(at.first, at.second)) continue;
          o.edit = false;
          o.cells.clear();
          o.any = false;
          o.first.reset();
          break;
        }
      }
      if (o.edit) {
        edit = core::CellPos{a.r0, a.c0};
        edit_area = a;
        break;
      }
      grown.push_back(o.any ? o.grown : a);
      firsts.push_back(o.first);
      for (const auto& [at, text] : o.cells) written[{at.row, at.col}] = text;
      all.insert(all.end(), o.cells.begin(), o.cells.end());
    }
    const uint32_t sheet = s.focus_sheet;
    if (!all.empty()) {
      s.engine->PostUser(TR("AutoSum"), [sheet, all](Document& d) { EnterTotals(d, sheet, all, "="); });
    }
    if (edit) {
      // the edited area keeps its place, the other areas go: Excel 16 edits F1 of A5:B6,F:F with F:F selected, and A7 of
      // E8,7:7 with 7:7 (measured by keys 2026-12-16, key_diff seed 13901, 13 cases on three sheets), and a block too:
      // A7 of A7:A9,C7,F2 with A7:A9, B8 of B8:XFD8,B3 with B8:XFD8 (measured by keys 2026-12-20, key_diff seed 17101)
      const bool whole_lines = (edit_area.r0 == 0 && int64_t{edit_area.r1} >= rows - 1) ||
                               (edit_area.c0 == 0 && edit_area.c1 >= core::kMaxCols - 1);
      render::SelectRange(v, edit_area);
      if (whole_lines)
        if (const model::Sheet* fs = s.FocusSheet()) render::NormalizeWholeSelection(v, *fs, false);
      v.sel.act_r = v.sel.anc_r = edit->row;
      v.sel.act_c = v.sel.anc_c = edit->col;
      AutoSumIn(s, fn, Rect::Cell(edit->row, edit->col), nullptr, written);
      return;
    }
    if (all.empty()) return;
    // the areas grown in place, the active cell where it was (its area keeps its place: the grid's last is active)
    uint32_t ar = v.sel.act_r, ac = v.sel.act_c;
    size_t active = grown.size() - 1;
    for (size_t k = 0; k < order.size(); ++k)
      if (order[k].Contains(ar, ac)) active = k;
    // (a label before the numbers of whole lines gives way to the first number, as with those lines alone: D1 of
    // A5:B6,D:D goes to D3 over D2 with row 4 hidden, Excel 16, measured by keys 2026-12-08, key_diff seed 7955)
    if (const auto& f = firsts[active]; f && (ar < f->row || ac < f->col)) ar = f->row, ac = f->col;
    v.sel.act_r = ar, v.sel.act_c = ac;
    std::vector<Rect> areas;
    for (size_t k = 0; k < grown.size(); ++k)
      if (k != active) areas.push_back(grown[k]);
    areas.push_back(grown[active]);
    v.sel.areas = areas;
    v.sel.excel_order = grown;
    v.sel.anc_r = ar, v.sel.anc_c = ac;
    return;
  }
  AutoSumIn(s, fn, SelRect(s), nullptr);
}

namespace {

// the first row of each area a total's arguments name (=SUM(D:D) row 0, =SUM(2:2) row 1, =SUM(B3,D5) rows 2 and 4);
// false when an argument isn't a plain reference
bool TotalAreaFirstRows(const std::string& text, size_t open, std::vector<uint32_t>* rows) {
  const size_t close = text.rfind(')');
  if (close == std::string::npos || close <= open) return false;
  const std::string args = text.substr(open + 1, close - open - 1);
  if (args.find('(') != std::string::npos) return false;
  size_t at = 0;
  while (at <= args.size()) {
    size_t end = args.find(',', at);
    if (end == std::string::npos) end = args.size();
    std::string part = args.substr(at, end - at);
    const size_t bang = part.rfind('!');
    if (bang != std::string::npos) part = part.substr(bang + 1);
    std::erase(part, '$');
    const std::string first = part.substr(0, part.find(':'));
    if (first.empty()) return false;
    core::CellPos p;
    if (core::ParseCellA1(first, &p)) rows->push_back(p.row);
    else if (std::all_of(first.begin(), first.end(), [](char ch) { return ch >= '0' && ch <= '9'; })) rows->push_back(static_cast<uint32_t>(std::stoul(first.substr(0, 7))) - 1);
    else if (std::all_of(first.begin(), first.end(), [](char ch) { return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z'); })) rows->push_back(0);
    else return false;
    at = end + 1;
  }
  return !rows->empty();
}

void AutoSumIn(AppState& s, const char* fn, const Rect selected, AutoSumOut* collect, const AutoSumWritten& written) {
  Rect sel = selected;
  const model::Sheet* sh = s.FocusSheet();
  if (!sh || !s.engine || !s.snap) return;
  const uint32_t sheet = s.focus_sheet;
  const std::string f = fn;
  // an earlier total: a =SUM(...) when Sum is pressed; numbers are the other numeric cells, also those
  // formulas give (a Total column of =B2*C2), as in Excel
  // A total is one of its own column (1), as =SUM(B2:B6) in B7, or of its own row (2): a row's total is a plain number for
  // the column it stands in (Excel 16, measured by keys 2026-12-01: E2:E6 totals of their rows, Alt+= in E7 is
  // =SUM(E2:E6), and beside B7:D7, totals of their columns, E7 is =SUM(B7:D7)); 3 when its text doesn't say
  // the text of a total as =FN(...) ("" when the cell holds none): while a filter hides rows the totals are the
  // SUBTOTAL(9, ...) ones AutoSum writes there, and a SUM is a plain number (Excel 16, measured by keys 2026-12-15,
  // key_diff seed 10501: Alt+= in A3 under =SUM(B3,D5) in A1 and a filtered-out text in A2 is =SUBTOTAL(9,A1:A2))
  bool filtering_totals = false;  // (set with `filtering` below)
  // `any`: a total of either kind, SUM or SUBTOTAL(9, ...), filtered or not: what stops the numbers going up and makes a
  // total right above (Excel 16, measured by keys 2026-12-18, key_diff seed 15601: D4 under =SUM(D3:D5) beside B4:C4 of
  // a filtered list is =SUBTOTAL(9,B4:C4), D4 under =SUBTOTAL(9,D2:D2) of a plain one =SUM(B4:C4), and 90 in D4 under a
  // filtered list's =SUM(B2:C2) in D3, AutoSum in D5, =SUBTOTAL(9,D4))
  // Only Sum has earlier totals: to Average, Count Numbers, Max and Min every formula is a number, a SUM and one of their
  // own function too (Excel 16, measured through ExecuteMso and by keys 2026-12-23, 1,344 sequences: Average twice over
  // B2:B6 is =AVERAGE(B2:B6) in B7 and in B8, with the selection grown to B7 =AVERAGE(B2:B7); Sum twice redoes B7)
  auto total_text = [&](uint32_t r, uint32_t c, bool any = false) -> std::string {
    if (f != "SUM") return {};
    const auto w = written.find({r, c});
    if (w == written.end() && !sh->GetFormula(r, c)) return {};
    std::string t = w != written.end() ? "=" + w->second : engine::FormulaTextOf(s.snap->wb, sheet, r, c);
    if (filtering_totals || any) {
      for (const char* p : {"=SUBTOTAL(9,", "=SUBTOTAL(109,"}) {
        const size_t n = std::strlen(p);
        if (t.size() > n && t.compare(0, n, p) == 0) return "=" + f + "(" + t.substr(n);
      }
      if (!any) return {};
    }
    return t;
  };
  auto total_of = [&](uint32_t r, uint32_t c, bool any = false) -> int {
    const std::string t = total_text(r, c, any);
    if (t.empty()) return 0;
    if (!(t.size() > f.size() + 1 && t.compare(1, f.size(), f) == 0 && t[f.size() + 1] == '(')) return 0;
    const size_t end = t.find_first_of(",:)", f.size() + 2);
    core::CellPos p0;
    if (end == std::string::npos || !core::ParseCellA1(t.substr(f.size() + 2, end - f.size() - 2), &p0)) return 3;
    core::CellPos p1 = p0;
    size_t after = end;
    if (t[end] == ':') {
      const size_t e2 = t.find_first_of(",)", end + 1);
      if (e2 == std::string::npos || !core::ParseCellA1(t.substr(end + 1, e2 - end - 1), &p1)) return 3;
      after = e2;
    }
    // several arguments: not its row's or column's by the first one alone (=SUM(B3,D5) in A3 is a total above 7 in A4:
    // Alt+= in A5 is =SUM(A4), Excel 16, measured by keys 2026-12-15)
    if (t[after] == ',') return 3;
    if (p0.col == c && p1.col == c) return 1;
    if (p0.row == r && p1.row == r) return 2;
    return 3;
  };
  auto is_total = [&](uint32_t r, uint32_t c) { return total_of(r, c) != 0; };
  int not_numbers = 3;  // the totals that aren't numbers of the range: both kinds, changed below for one row or column
  bool bools_numbers = false;  // whole lines cut at the active cell: TRUE, FALSE and errors are numbers there (below)
  // a block of several rows and columns: a formula is a number whatever it shows (an error, a text, TRUE), as Excel 16
  // totals each column of =1/0 or ="a" formulas in B8:C9 (measured through ExecuteMso 2026-12-17, key_diff seed 12901);
  // typed texts are none. Set below, once the selection is known
  bool formulas_count = false;
  auto numeric = [&](uint32_t r, uint32_t c) {
    const core::Value& v = sh->GetValue(r, c);
    if (formulas_count && sh->GetFormula(r, c) && !total_of(r, c)) return true;
    return (v.IsNumeric() || (bools_numbers && (v.IsBool() || v.IsError()))) && !(total_of(r, c) & not_numbers);
  };
  // a sheet whose AutoFilter hides rows: every AutoSum on it is a SUBTOTAL, a row's total and one away from the list too
  // (Excel 16, measured by keys 2026-12-01: E3 beside A1:D6 is =SUBTOTAL(9,B3:D3), G10 under typed G8:G9 =SUBTOTAL(9,G8:G9))
  // (Sum only: Average, Count Numbers, Max and Min there write the plain function, =AVERAGE(B2:B6) over a filtered B2:B6;
  // Excel 16, measured 2026-12-10 through ExecuteMso, feature walk f4-2)
  const int sub = f == "SUM" ? 9 : 0;
  // a row's total in a table or right beside it isn't a filtered sum: the table grows a calculated column of
  // =SUM(Table1[@[Qty]:[Total]]) as without the filter (Excel 16, measured by keys 2026-12-12, finder f17-6)
  const bool by_table = std::any_of(sh->tables->begin(), sh->tables->end(), [&](const model::Table& t) {
    return selected.r0 > t.range.r0 && selected.r1 <= t.range.r1 && selected.c0 >= t.range.c0 && selected.c0 <= t.range.c1 + 1;
  });
  const bool filtering = sub && sh->autofilter->on && !sh->autofilter->hidden.empty() && !by_table;
  filtering_totals = filtering;
  auto call = [f, sub, filtering](const std::string& range) {
    return filtering ? "SUBTOTAL(" + std::to_string(sub) + "," + range + ")" : f + "(" + range + ")";
  };
  // the table a cell is right under, without its totals row: AutoSum there makes the row the totals row and sums
  // with SUBTOTAL(109...) as Excel 16 does (measured: Alt+= in C7 under B2:D6 is =SUBTOTAL(109,[Qty]), over C7:D7
  // =SUBTOTAL(109,C3:C6) and =SUBTOTAL(109,D3:D6))
  // (and a cell of its totals row: =SUBTOTAL(109,[Qty]) there too, Excel 16, measured by keys 2026-12-10, feature
  // walk f5-13; YCGrid wrote =SUM([Qty]), which counts the rows a filter hides)
  auto under_table = [&](uint32_t r, uint32_t c) -> const model::Table* {
    for (const model::Table& t : *sh->tables) {
      const bool row = t.totals ? r == t.range.r1 : r == t.range.r1 + 1;
      if (row && c >= t.range.c0 && c <= t.range.c1 && t.HasData()) return &t;
    }
    return nullptr;
  };
  // SUBTOTAL's code that leaves hidden rows out, as a totals row's: under a table every function of the button is one
  // (Excel 16, measured through ExecuteMso, autosum_presses.py "table"). Written =AVERAGE([Qty]), it counted the rows a
  // filter hides
  const int sub_total = f == "SUM" ? 109 : f == "AVERAGE" ? 101 : f == "COUNT" ? 102 : f == "MAX" ? 104 : f == "MIN" ? 105 : 0;
  // B2, or B2:B4 (Excel writes =SUM(C2) for one cell, not C2:C2)
  auto ref = [](uint32_t r0, uint32_t c0, uint32_t r1, uint32_t c1) {
    return r0 == r1 && c0 == c1 ? core::CellA1(r0, c0) : core::CellA1(r0, c0) + ":" + core::CellA1(r1, c1);
  };
  const int64_t row_limit = sh->row_limit, col_limit = sh->col_limit;
  // the last row and column that hold a value (a formula holds its result): the used range counts formats too, and a
  // number format over XFD4:XFD1048576 made AutoSum's empty column a million totals long (basics seq417545: 18 s)
  uint32_t used_r1 = 0, used_c1 = 0;
  if (sh->has_used) {
    engine::ForEachCellInTiles(sh->values, sh->used, [&](uint32_t rr, uint32_t cc, const model::ValueTile& tile, uint32_t idx) {
      if (!tile.Occupied(idx)) return;
      used_r1 = std::max(used_r1, rr);
      used_c1 = std::max(used_c1, cc);
    });
  }

  // ---- one cell's proposal (Excel 16, measured): upwards first, past the blanks and labels just above (x in B5,
  // then AutoSum in B6 sums B2:B5; TRUE or an error there stops it), to the first number. A plain number starts a run that a
  // text, a blank or an earlier total ends, and the range goes from its top to the cell above, blanks included (B2:B7
  // numbers, AutoSum in B9: =SUM(B2:B8); 5, 6 under a total: =SUM(B5:B6)). A total first: the totals of the numbers
  // above are added, the lowest first (=SUM(B7,B4)). No number above: the same to the left (=SUM(B5:E5)).
  struct Proposal {
    bool ok = false, up = true;
    Rect range{};                      // the run summed
    std::vector<core::CellPos> totals;  // or the earlier totals added
  };
  auto is_empty = [&](uint32_t rr, uint32_t cc) { return sh->IsEmptyCell(rr, cc) && !written.count({rr, cc}); };
  auto any_number = [&](uint32_t rr, uint32_t cc) { return sh->GetValue(rr, cc).IsNumeric() || written.count({rr, cc}); };
  // the first row of a total's areas, for the total of another column found going up (empty: not known)
  auto total_rows = [&](uint32_t rr, uint32_t cc, bool any = false) {
    std::vector<uint32_t> rows;
    const std::string t = total_text(rr, cc, any);
    if (t.empty() || !TotalAreaFirstRows(t, f.size() + 1, &rows)) rows.clear();
    return rows;
  };
  auto propose = [&](uint32_t r, uint32_t c, bool up) {
    // a total going up: of its own column always; of another range only when that range starts at or above the top of
    // the numbers it stands among, and one of several areas only at their top (Excel 16, measured by keys 2026-12-15,
    // key_diff seed 9701, 102 layouts: 7 over =SUM(2:2) in A2 is =SUM(A1:A2), =SUM(2:2) in A2 under nothing is a total)
    auto num_total = [&](uint32_t rr, uint32_t cc, bool any = false) {
      if (!any_number(rr, cc)) return false;
      const int kind = total_of(rr, cc, any);
      if (!(kind & (up ? 1 : 2))) return false;
      if (!up || kind != 3) return true;
      const std::vector<uint32_t> rows = total_rows(rr, cc, any);
      if (rows.empty()) return true;
      uint32_t top = rr;
      while (top > 0 && any_number(top - 1, cc)) --top;
      return rows.size() > 1 ? rr == top : rows[0] <= top;
    };
    Proposal p;
    p.up = up;
    const int64_t from = (up ? static_cast<int64_t>(r) : static_cast<int64_t>(c)) - 1;
    auto at = [&](int64_t k) { return up ? core::CellPos{static_cast<uint32_t>(k), c} : core::CellPos{r, static_cast<uint32_t>(k)}; };
    int64_t last = up ? used_r1 : used_c1;
    for (const auto& w : written) last = std::max<int64_t>(last, up ? w.first.first : w.first.second);
    int64_t k = std::min<int64_t>(from, last);
    while (k >= 0 && (is_empty(at(k).row, at(k).col) || sh->GetValue(at(k).row, at(k).col).IsString())) --k;
    if (k < 0 || !any_number(at(k).row, at(k).col)) return p;
    if (num_total(at(k).row, at(k).col)) {
      while (k >= 0 && any_number(at(k).row, at(k).col)) {
        if (num_total(at(k).row, at(k).col)) {
          p.totals.push_back(at(k));
          // the next total is looked for above the cells this one adds up: two =SUM(D:D) one over the other are one total
          // (=SUM(A2) under them, Excel 16, measured by keys 2026-12-15); a column's subtotals one under the other's
          // numbers are each added (=SUM(B7,B4))
          if (up) {
            const std::vector<uint32_t> rows = total_rows(at(k).row, at(k).col);
            if (rows.size() == 1 && int64_t{rows[0]} <= k) {
              k = int64_t{rows[0]} - 1;
              continue;
            }
          }
        }
        --k;
      }
    } else {
      // numbers going up stop at a total of their own row, SUM or SUBTOTAL (2 under =SUM(B2:C2) in D2, AutoSum in D4 is
      // =SUM(D3)); a run of row totals is one of numbers (=SUM(D2:D3) under two of them; Excel 16, measured by keys
      // 2026-12-18, key_diff seed 15601). A total of another range is a number there (7 under =SUM(B2:B4) or =SUM(2:2)
      // in A1, AutoSum in A3 is =SUM(A1:A2); key cases 10670, 10708), unless it is one going up, filtered or not (90 in
      // D4 under =SUM(B2:C2) in D3 of a filtered list, AutoSum in D5 is =SUBTOTAL(9,D4); key case 15320)
      const bool plain = !up || total_of(at(k).row, at(k).col, true) == 0;
      while (k >= 0 && any_number(at(k).row, at(k).col) && !num_total(at(k).row, at(k).col) &&
             !(up && plain && (total_of(at(k).row, at(k).col, true) == 2 || num_total(at(k).row, at(k).col, true)))) {
        --k;
      }
    }
    const core::CellPos t0 = at(k + 1), t1 = at(from);
    p.range = Rect{t0.row, t0.col, t1.row, t1.col};
    // the range takes in the merged cells it cuts, as a selection does (Excel 16, measured by keys 2026-12-17, key_diff
    // seed 14201: B5 under B3:C4 merged is =SUM(B2:C4), H2 beside F2:G3 =SUM(B2:G4), over B3:C4 too, H3 =SUM(D2:G3))
    if (p.totals.empty()) {
      for (bool grew = true; grew;) {
        grew = false;
        for (const Rect& mg : *sh->merges) {
          if (mg.Intersects(p.range) && !p.range.Contains(mg)) p.range = p.range.Union(mg), grew = true;
        }
      }
    }
    p.ok = true;
    return p;
  };
  auto propose_cell = [&](uint32_t r, uint32_t c) {
    Proposal p;
    // no number right above, but one right beside: the row's numbers come first (measured by keys 2026-12-01: C8 beside a
    // 7, with C2:C6 above a blank, is =SUM(B8))
    const bool above = r > 0 && (any_number(r - 1, c) || (!sh->IsEmptyCell(r - 1, c) && !sh->GetValue(r - 1, c).IsString()));
    // (one total of its column alone beside isn't the row's number: C8 beside =SUM(B2:B7) is =SUM(C2:C7), beside two D8 is
    // =SUM(B8:C8))
    const bool beside = c > 0 && any_number(r, c - 1) && (!(total_of(r, c - 1) & 1) || (c > 1 && any_number(r, c - 2)));
    // a total right above (=SUM of its own column or any other) isn't a number to go on from: the row's numbers come first,
    // past blanks, and only a row without any adds the totals above (Excel 16, measured by keys 2026-12-04: C4 under
    // =SUM(C1:C2), or C2 under =SUM(B:B), beside A:B is =SUM(A4:B4); F2 under =SUM(E:E) beside D2 and an empty E2
    // =SUM(D2:E2); key_diff seed 7902)
    // A total of its own row above is a number for the column when another number is above it (E6 under E3:E5's row
    // totals is =SUM(E3:E5)), and alone it is a total too (C2 under C1's =SUM(A1:B1) beside A2:B2 is =SUM(A2:B2), C3
    // under two of them =SUM(C1:C2); a column's total above it is no number for that: Excel 16, measured by keys
    // 2026-12-04, key_diff seed 7903)
    // (a total of either kind, filtered or not: SUBTOTAL above a plain list and SUM above a filtered one are totals right
    // above too; and a row's total over another number than a row's total: D4 under =SUM(B3:C3) over D2's =B2*C2 is
    // =SUM(B4:C4); Excel 16, measured by keys 2026-12-18, key_diff seed 15601)
    const int kind_above = r > 0 && any_number(r - 1, c) ? total_of(r - 1, c, true) : 0;
    const bool total_above = (kind_above & 1) || (kind_above == 2 && (r < 2 || !any_number(r - 2, c) || total_of(r - 2, c, true) != 2));
    if (total_above || (!above && beside)) p = propose(r, c, false);
    if (!p.ok && r > 0) p = propose(r, c, true);
    if (!p.ok && c > 0) p = propose(r, c, false);
    // right under a table's column of text: its total all the same (Excel 16, measured by keys 2026-12-01: A7 under Name is
    // =SUBTOTAL(109,[Name]), A7:D7 a total under each column)
    if (!p.ok && sub_total) {
      if (const model::Table* t = under_table(r, c)) {
        p.ok = p.up = true;
        p.range = Rect{t->Data().r0, c, t->Data().r1, c};
      }
    }
    return p;
  };
  // its formula for the cell (dr, dc) away: the same range moved, as a formula copied there (Excel: AutoSum over
  // B5:C5 writes =SUM(B2:B4) and =SUM(C2:C4), over C5:C6 =SUM(C2:C4) and =SUM(C3:C5))
  auto proposal_text = [&](const Proposal& p, uint32_t dr, uint32_t dc) -> std::string {
    if (!p.totals.empty()) {
      std::string list;
      for (size_t i = 0; i < p.totals.size(); ++i) list += (i ? "," : "") + core::CellA1(p.totals[i].row + dr, p.totals[i].col + dc);
      return "=" + f + "(" + list + ")";
    }
    const Rect g{p.range.r0 + dr, p.range.c0 + dc, p.range.r1 + dr, p.range.c1 + dc};
    const std::string range = ref(g.r0, g.c0, g.r1, g.c1);
    return "=" + call(range);
  };
  // one cell, as Excel: the proposal in the cell's editor for the user to confirm, the range selected (typing replaces
  // it) and pointed at (the arrows move it from its first cell, Shift its other end; a drag replaces it)
  auto edit_cell = [&](uint32_t r, uint32_t c) {
    Proposal p = propose_cell(r, c);
    // in a table's data below its first row, the column's data above, whatever it holds: texts and errors don't stop it
    // there (Excel 16, measured by keys 2026-12-15, key_diff seed 12301, 32 cases: ab in B3, then Alt+= in B5 is
    // =SUBTOTAL(109,B2:B4), ab in B2 then B3 =SUBTOTAL(109,B2); in a plain list the text stops it, =SUM(B4))
    if (sub_total && (!p.ok || (p.up && p.totals.empty()))) {
      for (const model::Table& tb : *sh->tables) {
        const Rect dt = tb.Data();
        if (!tb.HasData() || !dt.Contains(r, c) || r <= dt.r0) continue;
        p.ok = p.up = true;
        p.totals.clear();
        p.range = Rect{dt.r0, c, r - 1, c};
        break;
      }
    }
    if (collect && (!p.ok || !is_empty(r, c) || !sel.IsCell())) {
      // one area of several: an empty cell gets its proposal, any other (or one with nothing to add up) is edited alone
      collect->edit = true;
      return;
    }
    if (!p.ok) {
      StartEdit(s, true, std::string("=") + fn + "()");
      s.edit.pending_caret = static_cast<int>(s.edit.text.size()) - 1;
      s.edit.cursor_to_end = false;
      return;
    }
    // under a table: its column's total
    bool table_total = false;
    std::string text = proposal_text(p, 0, 0);
    if (const model::Table* t = sub_total ? under_table(r, c) : nullptr; t && p.up && p.totals.empty()) {
      const uint32_t j = c - t->range.c0;
      const std::string name = j < t->columns.size() ? t->columns[j].name : std::string();
      if (!name.empty()) {
        std::string esc;
        for (char ch : name) {
          if (ch == '[' || ch == ']' || ch == '#' || ch == '\'') esc += '\'';
          esc += ch;
        }
        text = "=SUBTOTAL(" + std::to_string(sub_total) + ",[" + esc + "])";
        table_total = true;
      }
    }
    // a column's part of a table, written as the table's (Excel 16, measured: Alt+= under a totals row proposes
    // =SUM(Table1[[#Data],[#Totals],[Qty]]))
    // in a table's data an upward total is SUBTOTAL(109,...), as its totals row's (Excel 16, measured by keys
    // 2026-12-01: Alt+= in B3 of A1:D6 proposes =SUBTOTAL(109,B2), in D2 =SUM(Table1[@[Qty]:[Price]]))
    const model::Table* in_t = nullptr;
    for (const model::Table& t : *sh->tables) {
      if (t.Data().Contains(r, c)) in_t = &t;
    }
    if (table_total) {
    } else if (in_t && sub_total && p.up && p.totals.empty() && text.compare(0, f.size() + 2, "=" + f + "(") == 0) {
      text = "=SUBTOTAL(" + std::to_string(sub_total) + "," + text.substr(f.size() + 2);
    } else if (p.totals.empty()) {
      const std::string a1 = ref(p.range.r0, p.range.c0, p.range.r1, p.range.c1);
      if (const std::string st = TableRefFor(s, sheet, p.range, r); !st.empty() && text.find("(" + a1 + ")") != std::string::npos) {
        text.replace(text.find("(" + a1 + ")") + 1, a1.size(), st);
      }
    }
    if (collect) {
      collect->cells.push_back({core::CellPos{r, c}, text.substr(1)});
      collect->grown = sel;
      collect->any = true;
      return;
    }
    if (table_total) {
      StartEdit(s, true, text);
      return;
    }
    StartEdit(s, true, text);
    const size_t open = text.find('(');
    const size_t b = text.compare(1, 9, "SUBTOTAL(") == 0 ? text.find(',') + 1 : open + 1;
    if (!s.edit.active || open == std::string::npos || b >= text.size()) return;
    s.edit.ref_begin = static_cast<int>(b);
    s.edit.ref_end = static_cast<int>(text.size()) - 1;
    const core::CellPos first = p.totals.empty() ? core::CellPos{p.range.r0, p.range.c0} : p.totals.front();
    const core::CellPos last = p.totals.empty() ? core::CellPos{p.range.r1, p.range.c1} : p.totals.front();
    s.edit.kpoint = true;
    s.edit.kp_ar = s.edit.ref_r0 = first.row;
    s.edit.kp_ac = s.edit.ref_c0 = first.col;
    s.edit.kp_r = last.row;
    s.edit.kp_c = last.col;
    s.edit.pending_sel_from = s.edit.sel_start = s.edit.ref_begin;
    s.edit.pending_caret = s.edit.sel_end = s.edit.caret = s.edit.ref_end;
    s.edit.cursor_to_end = false;
  };
  if (sel.IsCell() || sel == AnchorOf(*sh, sel.r0, sel.c0)) return edit_cell(sel.r0, sel.c0);  // (a merged cell is one cell)
  // the whole sheet: no row below it and no column beside it for totals, and Excel 16 writes none (measured
  // 2026-11-15: it starts editing the active cell, and Escape leaves the sheet as it was); whole columns get their totals
  // in the last row and whole rows in the last column, as below. Totals in both wrote a million formulas (chaos 5324)
  if (int64_t{sel.r0} == 0 && int64_t{sel.r1} + 1 >= row_limit && sel.c0 == 0 && int64_t{sel.c1} + 1 >= col_limit) {
    const auto& av = s.FocusView().sel;
    return edit_cell(av.act_r, av.act_c);
  }

  // a block of filled cells in a table's data under its first row: each cell takes the first cell's proposal, its
  // column's data above it (=SUBTOTAL(109,B2:B5)), moved to it as a copied formula (B3:C4 gives B4 =SUBTOTAL(109,B3)),
  // written over what it held, the selection kept (Excel 16, measured by
  // keys 2026-12-15, key_diff seed 13101: A3:C3, B3:B4, B3:C4, B6:C6, A6:D6 of a table on A1:D6, and A3:D3, whose
  // =B3*C3 column took D3's new formula throughout; B2:C2 in its first data row gets row totals beside it, as a plain
  // list's cells do). YCGrid wrote row totals in a new column E and grew the table over it
  // (not whole rows or columns: a row header clicked in a table took the rule to 16,384 cells, each written as typed,
  // and YCGrid stood still for half a minute; basics seq685234, from the rule widened the same day)
  const bool block_lines = (sel.r0 == 0 && int64_t{sel.r1} + 1 >= row_limit) || (sel.c0 == 0 && int64_t{sel.c1} + 1 >= col_limit);
  if (sub_total && !collect && sh->has_used && !block_lines) {
    // (the block may reach past the table, and hold empty cells: its first cell decides, as B4:B7 over a table on A1:D6
    // writes B7 =SUBTOTAL(109,B5:B6) and D6:E7 the column E beside it too; measured by keys, fixture cases 3469-3495)
    for (const model::Table& tb : *sh->tables) {
      const Rect dt = tb.Data();
      if (!tb.HasData() || !dt.Contains(sel.r0, sel.c0) || sel.r0 <= dt.r0 || sh->IsEmptyCell(sel.r0, sel.c0)) continue;
      if (sel.Count() > 100000) break;
      std::vector<std::pair<core::CellPos, std::string>> out;
      for (uint32_t r = sel.r0; r <= sel.r1; ++r) {
        for (uint32_t c = sel.c0; c <= sel.c1; ++c) {
          out.push_back({core::CellPos{r, c}, "=SUBTOTAL(" + std::to_string(sub_total) + "," + ref(dt.r0 + (r - sel.r0), c, r - 1, c) + ")"});
        }
      }
      s.engine->PostUser(TR("AutoSum"), [sheet, out](Document& d) { EnterTotals(d, sheet, out, ""); });
      return;
    }
  }

  // ---- a range (Excel 16, measured) ----
  const auto& v = s.FocusView().sel;
  // whether a cell of the rectangle answers pred, asked only of the tiles that hold values or formulas: a walk of
  // every cell met 17 billion of them over D5:XFD1048576 when the sheet's last cell held a value (the used range is
  // then the whole sheet), and the UI stood still (basics seq539251)
  auto any_in = [&](Rect q, auto&& pred) {
    q.r1 = std::min(q.r1, used_r1);
    q.c1 = std::min(q.c1, used_c1);
    if (!sh->has_used || q.r0 > q.r1 || q.c0 > q.c1) return false;
    bool hit = false;
    engine::ForEachCellInTiles(sh->values, q, [&](uint32_t rr, uint32_t cc, const auto&, uint32_t) { hit = hit || pred(rr, cc); });
    if (!hit) engine::ForEachCellInTiles(sh->meta, q, [&](uint32_t rr, uint32_t cc, const auto&, uint32_t) { hit = hit || pred(rr, cc); });
    return hit;
  };
  auto row_any = [&](uint32_t r, uint32_t c0, uint32_t c1, auto&& pred) { return any_in(Rect{r, c0, r, c1}, pred); };
  auto col_any = [&](uint32_t c, uint32_t r0, uint32_t r1, auto&& pred) { return any_in(Rect{r0, c, r1, c}, pred); };
  auto taken = [&](uint32_t r, uint32_t c) { return !sh->IsEmptyCell(r, c) && !is_total(r, c); };  // not free for a total
  // whole columns end at the active cell's row, whole rows at its column, when that leaves two of them or more from the
  // first number on (Excel 16, measured by keys 2026-12-01: A3 active, columns B:D of A1:D6 are =SUM(B2:B3) in B7, G4
  // active in 4:4 is =SUM(B4:F4) in G4; from row 1 or 2 they go to the sheet's last row)
  const bool full_cols = sel.r0 == 0 && int64_t{sel.r1} + 1 >= row_limit, full_rows = sel.c0 == 0 && int64_t{sel.c1} + 1 >= col_limit;
  bool cut_at_active = false;
  if (!collect && full_cols != full_rows && sel.Contains(v.act_r, v.act_c)) {
    // (a TRUE counts as a number there, for its row's total and the column's: TRUE in A1, 7 in A2, A:D with A3 active
    // gives =SUM(A1:C1) in D1 and =SUM(A1:A2) in A3, where one cell's AutoSum stops at the TRUE; Excel 16, measured by
    // keys 2026-12-15, key_diff seed 10601; a text counts for neither), and so does an error: #DIV/0! in D8 left of E8
    // active in 8:8 gives =SUM(A8:D8) in E8, where YCGrid summed the column above (measured by keys 2026-12-21, key_diff
    // seed 17901)
    bools_numbers = true;
    Rect cut = sel;
    if (full_cols) cut.r1 = v.act_r;
    else cut.c1 = v.act_c;
    uint32_t first = UINT32_MAX;
    any_in(cut, [&](uint32_t rr, uint32_t cc) {
      if (numeric(rr, cc)) first = std::min(first, full_cols ? rr : cc);
      return false;
    });
    // counted from the first line when nothing above the first number is a label: B:B with B2 active over an empty B1
    // and a number in B2 is =SUM(B1:B2) under it (Excel 16, measured by keys 2026-12-05, key_diff seed 7906), where
    // a label in B1 sends the totals to the sheet's last row
    const uint32_t start = full_cols ? cut.r0 : cut.c0;
    // (one column, and one row: B3 active in 3:3 over 5 in B3 and 8 in E3 is =SUM(A3:B3) in C3, D3 when C3 holds a value;
    // Excel 16, measured by keys 2026-12-08, key_diff seed 7948)
    if (first != UINT32_MAX && first > start && (full_cols ? cut.c0 == cut.c1 : cut.r0 == cut.r1)) {
      const Rect above = full_cols ? Rect{cut.r0, cut.c0, first - 1, cut.c1} : Rect{cut.r0, cut.c0, cut.r1, first - 1};
      if (!any_in(above, [&](uint32_t rr, uint32_t cc) { return sh->GetValue(rr, cc).IsString(); })) first = start;
    }
    if (first < (full_cols ? cut.r1 : cut.c1)) {
      sel = cut;
      cut_at_active = true;
    } else {
      bools_numbers = false;
    }
  }
  // (earlier totals count as empty: they are redone; with a blank in the one row or column selected they are numbers unless
  // they total it, and those too when nothing else is there: E6:E7 with a total in E6 is =SUM(E6) in E7, measured)
  if (sel.r0 == sel.r1 || sel.c0 == sel.c1) {
    uint64_t filled = 0;
    if (sh->has_used) {
      const Rect q{sel.r0, sel.c0, std::min(sel.r1, used_r1), std::min(sel.c1, used_c1)};
      if (q.r0 <= q.r1 && q.c0 <= q.c1) {
        engine::ForEachCellInTiles(sh->values, q, [&](uint32_t, uint32_t, const model::ValueTile& tile, uint32_t idx) { filled += tile.Occupied(idx) ? 1 : 0; });
      }
    }
    if (filled < sel.Count()) {
      not_numbers = sel.c0 == sel.c1 ? 1 : 2;
      // (but not one in its last cell: that total is redone over the cells before it, E1:E2 with E1 blank and
      // =SUM(E1,D2) in E2 is =SUM(E1) in E2; Excel 16, measured by keys 2026-12-08, key_diff seed 7952)
      if (!any_in(sel, numeric) && !(total_of(sel.r1, sel.c1) & not_numbers)) not_numbers = 0;
    }
  }
  formulas_count = sel.r0 < sel.r1 && sel.c0 < sel.c1 && !full_rows && !full_cols;
  const bool any_numeric = any_in(sel, numeric), any_filled = any_numeric || any_in(sel, taken);
  // empty cells: a row or a column of them gets the first cell's proposal, moved for each cell; a block of them, or
  // a first cell without a proposal, the editor as for one cell (and so do cells with no number at all)
  // a line of blanks ending in its own total: that total redone over the cells before it (E1:E2 with E1 blank and
  // =SUM(E1,D2) in E2 is =SUM(E1) in E2, the active cell staying; Excel 16, measured by keys 2026-12-08, key_diff seed 7952)
  if (!any_filled && !collect && !full_rows && !full_cols && (sel.r0 == sel.r1) != (sel.c0 == sel.c1) &&
      (total_of(sel.r1, sel.c1) & (sel.c0 == sel.c1 ? 1 : 2))) {
    const core::CellPos at{sel.r1, sel.c1};
    const std::string text = "=" + call(sel.c0 == sel.c1 ? ref(sel.r0, sel.c0, sel.r1 - 1, sel.c0) : ref(sel.r0, sel.c0, sel.r0, sel.c1 - 1));
    s.engine->PostUser(TR("AutoSum"), [sheet, at, text](Document& d) { d.SetInput(sheet, at.row, at.col, text); });
    return;
  }
  if (!any_filled && (sel.r0 == sel.r1 || sel.c0 == sel.c1)) {
    // whole lines take the active cell's proposal, moved along them: B4 active in an empty 4:4 under numbers in B2:B3 writes
    // =SUM(A2:A3) to =SUM(XFD2:XFD3), and D4 with nothing above it is edited alone (Excel 16, measured by keys and through
    // ExecuteMso 2026-12-08, key_diff seed 7948); the first cell's proposal left the line without totals
    const bool whole_line = full_rows || full_cols;
    const uint32_t br = whole_line ? v.act_r : sel.r0, bc = whole_line ? v.act_c : sel.c0;
    const Proposal p = propose_cell(br, bc);
    if (!p.ok) return edit_cell(v.act_r, v.act_c);
    // (a whole empty column: down to the used area's end, not a million formulas; a row's 16,384 are Excel's). A block
    // of blanks to the sheet's end takes the proposal in every cell, as Excel 16 does: A8:A1048576 under 7 in A7 is
    // =SUM(A7) in A8 down to =SUM(A1048575) (measured by keys 2026-12-19, key_diff seed 16201), filled as one formula
    const uint32_t r_end = full_cols && sel.Rows() > 65536 ? std::max(sel.r0, used_r1 + 1) : sel.r1;
    const uint32_t c_end = sel.c1;
    std::vector<std::pair<core::CellPos, std::string>> out;
    const bool filtered = engine::FilterHidesRows(*sh);
    if (!collect && !filtered && sel.c0 == sel.c1 && r_end - sel.r0 > 65536 && p.totals.empty() &&
        std::none_of(sh->tables->begin(), sh->tables->end(), [&](const model::Table& tb) {
          const uint32_t row = tb.totals ? tb.range.r1 : tb.range.r1 + 1;
          return row >= sel.r0 && row <= r_end && tb.range.c0 <= sel.c0 && sel.c0 <= tb.range.c1;
        })) {
      // (only under a number: B8:B1048576 under a blank B7 edits B8 with its proposal and keeps the block, where B7:B1048576
      // under B6's number fills; blocks a few rows long fill either way: Excel 16, measured by keys 2026-12-20, key_diff
      // seed 17101, 48 cases on two sheets); a row's total beside numbers fills either way (F4:F1048576 beside A1:C6 is
      // =SUM(A4:E4) down to the last row, measured 2026-12-20)
      if (p.up && (sel.r0 == 0 || !sh->GetValue(sel.r0 - 1, sel.c0).IsNumeric())) return edit_cell(v.act_r, v.act_c);
      const std::string first = proposal_text(p, sel.r0 - br, sel.c0 - bc);
      const Rect rest{sel.r0 + 1, sel.c0, r_end, sel.c0};
      const uint32_t r0 = sel.r0, c0 = sel.c0;
      s.engine->PostUser(TR("AutoSum"), [sheet, r0, c0, first, rest](Document& d) {
        if (d.SetInput(sheet, r0, c0, first)) d.FillFrom(sheet, r0, c0, {rest});
      });
      return;
    }
    for (uint32_t r = sel.r0; r <= r_end; ++r) {
      // a row the filter hides gets none (Excel 16, measured by keys 2026-12-12: E2:E6 beside A1:D6 filtered on row 2
      // writes E3:E6; finder f17-5 wrote into the hidden E2 too)
      if (filtered && sh->rows->IsHidden(r)) continue;
      for (uint32_t c = sel.c0; c <= c_end; ++c) {
        // (a proposal moved past the sheet's first row or column: no formula there)
        if (p.totals.empty() && (int64_t{p.range.r0} + r < br || int64_t{p.range.c0} + c < bc)) continue;
        std::string text = proposal_text(p, r - br, c - bc);
        // under a table: the row becomes its totals row, summed with SUBTOTAL (=SUBTOTAL(109,C3:C6))
        if (sub_total && p.up && p.totals.empty() && under_table(r, c) && text.compare(0, f.size() + 2, "=" + f + "(") == 0) {
          text = "=SUBTOTAL(" + std::to_string(sub_total) + "," + text.substr(f.size() + 2);
        }
        out.push_back({core::CellPos{r, c}, text});
      }
    }
    if (out.empty()) return edit_cell(v.act_r, v.act_c);
    if (collect) {  // one area of several: its proposals (their texts without the "=" the caller adds)
      for (const auto& [at, text] : out) collect->cells.push_back({at, text.substr(1)});
      collect->grown = sel;
      collect->any = true;
      return;
    }
    // entered as typed: a total under a table makes its row the totals row (as typing it does), in a step of its own
    // after the AutoSum's: the first Ctrl+Z takes back the totals row and leaves the SUBTOTAL (Excel 16, measured by keys
    // 2026-12-12, finder f17-33)
    s.engine->PostUser(TR("AutoSum"), [sheet, out](Document& d) {
      d.defer_table_growth = true;
      d.no_calculated_fill = out.front().first.row != out.back().first.row;
      for (const auto& [at, text] : out) d.SetInput(sheet, at.row, at.col, text);
      d.no_calculated_fill = false;
    });
    s.engine->PostUser(TR("Table AutoExpansion"), [](Document& d) { d.GrowDeferredTables(); });
    return;
  }
  // a line of labels: its last cell is edited, as the one cell the labels before it leave (Excel 16, measured by keys
  // 2026-12-19, key_diff seed 16561: A1:B1 or A2:A3 of a list edits B1, A3, Enter going on to A1, A2; D1:E1 with E1
  // empty edits D1)
  const bool one_line = (sel.r0 == sel.r1) != (sel.c0 == sel.c1);
  auto edit_at = [&](uint32_t r, uint32_t c) {
    auto& av = s.FocusView().sel;
    av.act_r = av.anc_r = r;
    av.act_c = av.anc_c = c;
    edit_cell(r, c);
  };
  if (!any_numeric) {
    // (a block too, over a text typed in its last cell: E1:F2 with E2, F2 texts edits F2; a formula's text there edits the
    // active cell, measured)
    const bool typed_text = sh->GetValue(sel.r1, sel.c1).IsString() && !sh->GetFormula(sel.r1, sel.c1);
    if (!collect && (one_line || typed_text) && !full_rows && !full_cols && taken(sel.r1, sel.c1)) return edit_at(sel.r1, sel.c1);
    return edit_cell(v.act_r, v.act_c);
  }
  // the labels at its start are left out: leading rows and columns without a number (A1:C4 with a header row and a
  // label column sums B2:C4 and selects from B2)
  Rect a = sel, kept = sel;  // kept: the selection afterwards starts past the texts only, a total skipped stays in it
  for (int pass = 0; pass < 2; ++pass) {
    // (one column or one row: blanks at its start stay in, measured by keys 2026-12-01: E2:E7 with E2 blank is =SUM(E2:E6);
    // and so do errors and logicals, only a text is a label: #N/A, =1/0 or TRUE in B4 of B4:C4 is =SUM(B4:C4) in D4,
    // measured through ExecuteMso 2026-12-06, key_diff seed 7922)
    // (and a total there: D2:D6 with =SUM(D1) in D2 is =SUM(D3:D6) in D7; Excel 16, measured by keys 2026-12-08,
    // key_diff seed 7954)
    // (a total whose text doesn't say whose it is, =SUM(B2:B4) or =SUM(C2,C3) in D2 of D1:D7, is no label: =SUM(D2:D6);
    // a blank under a label is one: Total, blank, numbers in D1:D6 is =SUM(D3:D6); Excel 16, measured through ExecuteMso
    // 2026-12-17, key_diff seed 14401)
    auto label = [&](uint32_t r, uint32_t c) {
      const int k = total_of(r, c);
      return sh->GetValue(r, c).IsString() || (k != 3 && (k & not_numbers) != 0);
    };
    while (a.r0 < a.r1 && !row_any(a.r0, a.c0, a.c1, numeric) &&
           (sel.c0 < sel.c1 || label(a.r0, a.c0) || (a.r0 > sel.r0 && is_empty(a.r0, a.c0)))) {
      ++a.r0;
    }
    while (a.c0 < a.c1 && !col_any(a.c0, a.r0, a.r1, numeric) && (sel.r0 < sel.r1 || label(a.r0, a.c0))) ++a.c0;
    auto text = [&](uint32_t r, uint32_t c) { return sh->GetValue(r, c).IsString(); };
    while (kept.r0 < kept.r1 && !row_any(kept.r0, kept.c0, kept.c1, numeric) && (sel.c0 < sel.c1 || text(kept.r0, kept.c0))) ++kept.r0;
    while (kept.c0 < kept.c1 && !col_any(kept.c0, kept.r0, kept.r1, numeric) && (sel.r0 < sel.r1 || text(kept.r0, kept.c0))) ++kept.c0;
  }
  // what the labels leave is one cell: it is edited with its own proposal, as one cell selected alone (Excel 16, measured
  // by keys 2026-12-19, key_diff seed 16561, 139 blocks of a list: MSFT, 20 in A3:B3 proposes =SUM(B2) in B3, Enter
  // goes on to A3; Price, 1.5 in C1:C2 =SUM(B2) in C2; AAPL, 10 in A2:B2 =SUM() in B2); YCGrid looked right for a free
  // column and wrote =SUM(B3) in E3
  if (!collect && !full_rows && !full_cols && a.IsCell() && numeric(a.r0, a.c0)) return edit_at(a.r0, a.c0);
  // (what the labels leave is no block: a formula counts there only by its number; texts in B8:C8 and B9 over ="a" in C9
  // edit the active cell, measured)
  if (formulas_count && (a.r0 == a.r1 || a.c0 == a.c1)) {
    formulas_count = false;
    if (!any_in(a, numeric)) return edit_cell(v.act_r, v.act_c);
  }
  // a last row (column) without a number gets the column (row) totals: inside it when it is empty, below it (to its
  // right) when it holds a label; both: the grand total in the corner too. Otherwise the totals go below each column
  // (one row selected: to its right), in the first row (column) where they overwrite nothing but earlier totals.
  const bool multi_row = a.r1 > a.r0, multi_col = a.c1 > a.c0;
  const bool last_row = multi_row && !row_any(a.r1, a.c0, a.c1, numeric);
  const bool last_row_in = last_row && !row_any(a.r1, a.c0, a.c1, taken);
  const bool last_col = multi_col && !col_any(a.c1, a.r0, a.r1, numeric);
  const bool last_col_in = last_col && !col_any(a.c1, a.r0, a.r1, taken);
  auto free_row = [&](int64_t from) -> int64_t {
    for (int64_t r = from; r < row_limit; ++r) {
      if (!row_any(static_cast<uint32_t>(r), a.c0, a.c1, taken)) return r;
    }
    return -1;
  };
  auto free_col = [&](int64_t from, uint32_t r0, uint32_t r1) -> int64_t {
    for (int64_t c = from; c < col_limit; ++c) {
      if (!col_any(static_cast<uint32_t>(c), r0, r1, taken)) return c;
    }
    return -1;
  };
  // a total inside a column splits it: a SUM of one range of one column (its own or another) that starts at or below the
  // column's first row of data. The total under the column adds the cells after the lowest such total, without the
  // texts, blanks and SUMs right under it, and that total alone when nothing is left (Excel 16, measured through ExecuteMso
  // 2026-12-17, key_diff seed 14401: numbers in D2:D6 with =SUM(D2:D3) or =SUM(B2:B4) in D4 is =SUM(D5:D6) in D7, in D6
  // =SUM(D6); a SUM of several areas or of a row, a reference, a text or a blank there changes nothing)
  auto splits_column = [&](uint32_t r, uint32_t c, uint32_t top) {
    std::string t = total_text(r, c);
    std::erase(t, '$');
    const size_t at = f.size() + 2;
    if (t.size() <= at || t.compare(1, f.size(), f) != 0 || t[at - 1] != '(' || t.back() != ')') return false;
    const size_t colon = t.find(':', at);
    if (colon == std::string::npos || t.find_first_of(",()", at) != t.size() - 1) return false;
    core::CellPos p0, p1;
    if (!core::ParseCellA1(t.substr(at, colon - at), &p0) || !core::ParseCellA1(t.substr(colon + 1, t.size() - 2 - colon), &p1)) return false;
    return p0.col == p1.col && p0.row >= top;
  };
  auto is_sum = [&](uint32_t r, uint32_t c) {
    const std::string t = total_text(r, c);
    return t.size() > f.size() + 1 && t.compare(1, f.size(), f) == 0 && t[f.size() + 1] == '(';
  };
  auto col_total = [&](uint32_t c, uint32_t r0, uint32_t r1) {
    if (r1 > r0 && r1 - r0 < 65536) {  // (a whole column's million rows: as one range)
      for (uint32_t r = r1; r > r0; --r) {
        if (!splits_column(r, c, r0)) continue;
        uint32_t s0 = r + 1;
        while (s0 <= r1 && (is_empty(s0, c) || sh->GetValue(s0, c).IsString() || is_sum(s0, c))) ++s0;
        return s0 > r1 ? call(ref(r, c, r, c)) : call(ref(s0, c, r1, c));
      }
    }
    return call(ref(r0, c, r1, c));
  };
  // a column of totals alone (row totals beside the list, a =SUM(D:D)) gets its total under it like a column of numbers
  // (Excel 16, measured by keys 2026-12-15, key_diff seed 13201: E2:E6 of =SUM(B2:D2) under rows 1:7 selected is
  // =SUM(E2:E6) in E7, one =SUM(B5:D5) in E5 too); YCGrid left the column without a total
  auto counts = [&](uint32_t r, uint32_t c) { return numeric(r, c) || is_total(r, c); };
  auto row_total = [&](uint32_t r, uint32_t c0, uint32_t c1) { return call(ref(r, c0, r, c1)); };
  std::vector<std::pair<core::CellPos, std::string>> out;
  Rect grown = a;
  grown.r0 = std::min(grown.r0, kept.r0), grown.c0 = std::min(grown.c0, kept.c0);  // (D2:D7 after the total in D2, measured)
  // whole columns (rows): the totals beside each row (under each column) go as far as the data, not to the sheet's end
  // (Excel 16, measured 2026-11-16: E:I with I empty writes I5:I9 for data in rows 5:9 and the totals in row
  // 1048576, ten formulas; 5:9 with row 9 empty writes E9:I9 and XFD5:XFD9). Every row of E:I got one, a million
  // formulas that kept a debug build busy for 80 s (chaos seed 5643)
  // So does a selection that reaches the sheet's last row (column) from further in: B10:J1048576 wrote a row total in
  // every row to the end (chaos seed 6089, a million formulas); Excel 16 totals B and C, the columns with numbers, in
  // row 1048576 and the grand total in J (measured with CommandBars.ExecuteMso("AutoSum"))
  const bool whole_cols = int64_t{sel.r1} + 1 >= row_limit, whole_rows = int64_t{sel.c1} + 1 >= col_limit;
  // the data's last row (column): the values that aren't totals, not the used range, which the totals in the sheet's
  // last row reach after a first Alt+= (the second wrote a row total in every row again: chaos seed 6089)
  uint32_t data_last_r = a.r0, data_last_c = a.c0;
  if (whole_cols || whole_rows) {
    engine::ForEachValueRowMajor(*sh, Rect{a.r0, a.c0, std::min(a.r1, used_r1), std::min(a.c1, used_c1)}, [&](uint32_t r, uint32_t c, const core::Value&) {
      // (the totals in the sheet's last row or column are a former AutoSum's; other totals are the data's, a column of
      // row totals beside the list among them: Excel 16 totals it, measured by keys 2026-12-15, key_diff seed 13201)
      const bool edge = int64_t{r} + 1 >= row_limit || int64_t{c} + 1 >= col_limit;
      if (!is_total(r, c) || !edge) data_last_r = std::max(data_last_r, r), data_last_c = std::max(data_last_c, c);
      return true;
    });
  }
  auto rows_to = [&](uint32_t r1) { return whole_cols ? std::max(a.r0, std::min(r1, data_last_r)) : r1; };
  auto cols_to = [&](uint32_t c1) { return whole_rows ? std::max(a.c0, std::min(c1, data_last_c)) : c1; };
  if (last_row || last_col) {
    const uint32_t data_r1 = rows_to(last_row ? a.r1 - 1 : a.r1), data_c1 = cols_to(last_col ? a.c1 - 1 : a.c1);
    const int64_t tr = !last_row ? -1 : last_row_in ? static_cast<int64_t>(a.r1) : free_row(int64_t{a.r1} + 1);
    const int64_t tc = !last_col ? -1 : last_col_in ? static_cast<int64_t>(a.c1) : free_col(int64_t{a.c1} + 1, a.r0, a.r1);
    if (tr >= 0) {
      const uint32_t sr1 = last_row_in ? a.r1 - 1 : a.r1;
      for (uint32_t c = a.c0; c <= data_c1; ++c) {
        if (c != a.c0 && !col_any(c, a.r0, sr1, counts)) continue;  // a column without a number: no total (measured)
        out.push_back({core::CellPos{static_cast<uint32_t>(tr), c}, col_total(c, a.r0, sr1)});
      }
      if (!last_row_in) grown.r1 = a.r1 + 1;
    }
    if (tc >= 0) {
      const uint32_t sc1 = last_col_in ? a.c1 - 1 : a.c1;
      const bool filtered = engine::FilterHidesRows(*sh);
      for (uint32_t r = a.r0; r <= data_r1; ++r) {
        if (r != a.r0 && !row_any(r, a.c0, sc1, numeric)) continue;  // a row without a number: no total (measured)
        // a row the filter hides gets none (Excel 16, measured by keys 2026-12-12: E2:E6 beside A1:D6 filtered on
        // row 2 writes E3:E6; finder f17-5 wrote into the hidden E2 too)
        if (filtered && sh->rows->IsHidden(r)) continue;
        out.push_back({core::CellPos{r, static_cast<uint32_t>(tc)}, row_total(r, a.c0, sc1)});
      }
      if (!last_col_in) grown.c1 = a.c1 + 1;
    }
    if (tr >= 0 && tc >= 0) out.push_back({core::CellPos{static_cast<uint32_t>(tr), static_cast<uint32_t>(tc)}, row_total(static_cast<uint32_t>(tr), a.c0, static_cast<uint32_t>(tc) - 1)});
  } else if (multi_row) {
    if (const int64_t tr = free_row(int64_t{a.r1} + 1); tr >= 0) {
      for (uint32_t c = a.c0; c <= cols_to(a.c1); ++c) {
        // no total under a column without a number (Excel 16, measured by keys: A1:F6 with E empty and 7 in F3 gets none in E7)
        if (c != a.c0 && !col_any(c, a.r0, a.r1, counts)) continue;
        out.push_back({core::CellPos{static_cast<uint32_t>(tr), c}, col_total(c, a.r0, a.r1)});
      }
      grown.r1 = a.r1 + 1;
    } else if (cut_at_active && full_cols && a.c0 == a.c1 && a.r1 > a.r0) {
      // whole columns cut at the active row with every row under it filled: the active row takes the totals of the rows
      // above it (Excel 16, measured by keys 2026-12-05: 7 Ctrl+Entered down D:D, Alt+= with D6 active is =SUM(D1:D5)
      // in D6; key_diff seed 7906)
      for (uint32_t c = a.c0; c <= cols_to(a.c1); ++c) {
        if (c != a.c0 && !col_any(c, a.r0, a.r1 - 1, numeric)) continue;
        out.push_back({core::CellPos{a.r1, c}, col_total(c, a.r0, a.r1 - 1)});
      }
    }
  } else if (const int64_t tc = free_col(int64_t{a.c1} + 1, a.r0, a.r0); tc >= 0) {
    out.push_back({core::CellPos{a.r0, static_cast<uint32_t>(tc)}, row_total(a.r0, a.c0, a.c1)});
    grown.c1 = a.c1 + 1;
  }
  grown.r1 = static_cast<uint32_t>(std::min<int64_t>(grown.r1, row_limit - 1));
  grown.c1 = static_cast<uint32_t>(std::min<int64_t>(grown.c1, col_limit - 1));
  // never into a merged cell's hidden cells (Excel 16, measured by keys 2026-12-01: Alt+= over B2:C4 with B3:C4 merged
  // writes nothing, A2:G6 with F2:G3 merged no total in G2 and G3; they were written over what nobody sees)
  if (!sh->merges->empty()) {
    std::erase_if(out, [&](const auto& x) {
      const Rect m = AnchorOf(*sh, x.first.row, x.first.col);
      return m.r0 != x.first.row || m.c0 != x.first.col;
    });
  }
  // whole rows and columns stay whole, as selected
  if (full_cols) grown.r0 = 0, grown.r1 = static_cast<uint32_t>(row_limit - 1);
  if (full_rows) grown.c0 = 0, grown.c1 = static_cast<uint32_t>(col_limit - 1);
  // whole lines with no cell free for their totals (7 Ctrl+Entered over all of 7:7): the active cell takes its own
  // proposal in place of what it holds, and is edited when it has none (Excel 16, measured by keys 2026-12-17, key_diff
  // seed 14701: C7 active is =SUM(C2:C6) under numbers, =SUM(A7:B7) under none, B2 =SUM(A2); A7 and D1 open the editor)
  if (out.empty() && !collect && (full_rows || full_cols) && sel.Contains(v.act_r, v.act_c)) {
    const Proposal p = propose_cell(v.act_r, v.act_c);
    if (!p.ok) return edit_cell(v.act_r, v.act_c);
    const core::CellPos at{v.act_r, v.act_c};
    const std::string text = proposal_text(p, 0, 0);
    s.engine->PostUser(TR("AutoSum"), [sheet, at, text](Document& d) { d.SetInput(sheet, at.row, at.col, text); });
    return;
  }
  if (out.empty()) return;
  if (collect) {
    collect->cells = out;
    collect->grown = grown;
    collect->any = true;
    if (full_cols || full_rows) collect->first = core::CellPos{a.r0, a.c0};
    return;
  }
  // entered as typed: a total written under a table makes its row the totals row (Excel 16, measured: Alt+= over
  // C3:C6 writes =SUM(C3:C6) in C7 and the table shows its totals row)
  s.engine->PostUser(TR("AutoSum"), [sheet, out](Document& d) { EnterTotals(d, sheet, out, "="); });
  // the selection takes in the row (column) of totals below (beside) it, from its first number; the active cell stays
  // (Excel 16, measured by keys: B5 of B3:D6 is still the active one of B3:D7)
  auto& gv = s.FocusView().sel;
  const uint32_t ar = gv.act_r, ac = gv.act_c;
  render::SelectRange(s.FocusView(), grown);
  render::NormalizeWholeSelection(s.FocusView(), *sh, false);
  if (grown.Contains(ar, ac)) gv.act_r = gv.anc_r = ar, gv.act_c = gv.anc_c = ac;
  // (in whole lines a label before the numbers gives way to the first number: B1 to B2, A4 to B4, measured)
  if ((full_cols || full_rows) && !a.Contains(ar, ac) && ar <= a.r1 && ac <= a.c1) gv.act_r = gv.anc_r = a.r0, gv.act_c = gv.anc_c = a.c0;
}

}  // namespace

// a filter hides rows between two rows of a it shows
static bool FilterSplits(const Document& d, uint32_t sheet, const Rect& a) {
  const model::Sheet* s = d.S(sheet);
  bool shown = false, gap = false;
  for (uint32_t r = a.r0; s && r <= std::min(a.r1, s->row_limit - 1); ++r) {
    const bool hid = engine::FilterHidRow(*s, r);
    if (!hid && gap) return true;
    if (hid && shown) gap = true;
    if (!hid) shown = true;
  }
  return false;
}

// Ctrl+D (Ctrl+R) on one line whose line before it crosses merged cells one line deep (a title merged across): each
// cell takes the merged cell's value, no merge made (Excel 16, measured 2026-12-12 by keys and ExecuteMso, finder
// f17-15: A2 or B2 under A1:D1 merged takes "Report"; refused before). Deeper merged cells keep their own rules
static bool FillFromThinMerge(Document& d, uint32_t sheet, const Rect& a, int dir) {
  const model::Sheet* s = d.S(sheet);
  if (!s || (dir == 0 ? a.r0 == 0 : a.c0 == 0)) return false;
  const Rect line = dir == 0 ? Rect{a.r0 - 1, a.c0, a.r0 - 1, a.c1} : Rect{a.r0, a.c0 - 1, a.r1, a.c0 - 1};
  bool any = false;
  for (const Rect& m : *s->merges) {
    if (m.Intersects(a)) return false;  // (merged cells filled into merged cells: the block rule, FillKeysOverMerges)
    if (!m.Intersects(line)) continue;
    if (dir == 0 ? m.r0 != m.r1 : m.c0 != m.c1) return false;
    any = true;
  }
  if (!any) return false;
  engine::ClipData clip = d.Copy(sheet, line);
  clip.merges.clear();
  for (uint32_t i = 0; i < clip.rows; ++i) {
    for (uint32_t j = 0; j < clip.cols; ++j) {
      const uint32_t pr = line.r0 + i, pc = line.c0 + j;
      const Rect* m = s->MergeAt(pr, pc);
      if (!m || (m->r0 == pr && m->c0 == pc)) continue;
      engine::ClipCell& cc = clip.cells[static_cast<size_t>(i) * clip.cols + j];
      cc.value = s->GetValue(m->r0, m->c0);
      cc.formula = nullptr;
    }
  }
  d.Paste(sheet, a.r0, a.c0, clip);
  return true;
}

void FillSelection(AppState& s, int dir) {
  if (!s.engine) return;
  if (AskBeforeLargeOperation(s, SelectionCells(s), [&s, dir]() { FillSelection(s, dir); })) return;
  EndCopyMode(s);  // Excel: Ctrl+D / Ctrl+R end cut / copy mode
  const uint32_t focus = s.focus_sheet;
  const std::vector<uint32_t> group = GroupTargets(s, focus);  // grouped sheets fill too (Excel)
  // several areas (Excel 16, measured by keys and through ExecuteMso 2026-11-29): when every area takes the same
  // columns (Fill Down / Up; the same rows for Right / Left) they are one block, filled from the first row (column)
  // of the topmost (leftmost) area, going up from the last row of the bottom one, the rows between them left
  // (A1:B2,A4:B5: A4:B5 takes row 1); otherwise each area is filled on its own. Only the active area was filled.
  std::vector<Rect> areas = render::AreasInExcelOrder(s.FocusView().sel);
  const bool down_up = dir == 0 || dir == 2;
  // several areas on a sheet a filter hides rows of: each area is the runs of rows it shows, as Alt+; would make them
  // (A1:A3 with row 2 filtered out is A1 and A3, two lines with nothing to take), a line in row 1 stops nothing, and the
  // selection keeps its order (Excel 16, measured by keys 2026-12-14, key_diff seed 8401: Ctrl+D over B3:B4,A1:A3 fills
  // B4 only, B3:B4,D4:D5,A1 fills B4 and D5)
  const model::Sheet* fsel = s.FocusSheet();
  const std::vector<Rect> picked = areas;  // as selected, before a filter splits them
  const bool filtered_many = areas.size() > 1 && fsel && engine::FilterHidesRows(*fsel);
  if (filtered_many) {
    std::vector<Rect> shown;
    for (const Rect& x : areas) {
      const std::vector<Rect> runs = x.Rows() < core::kMaxRows ? engine::FilterShownRuns(*fsel, {x}, true) : std::vector<Rect>{x};
      shown.insert(shown.end(), runs.begin(), runs.end());
    }
    if (shown.empty()) return;
    areas = std::move(shown);
  }
  // among several areas, the first (Excel's order) a single row in row 1 (Fill Down) or a single column in column A (Fill
  // Right) has no line to take, and the command fills none of them, the areas left in their order; such an area after
  // the first is passed over and the others are filled (Excel 16, measured by keys 2026-12-01 and 2026-12-15, key_diff
  // seed 9901: A2,C4:D5 and A5,4:4 with Ctrl+R and C1,C4:D5 with Ctrl+D change nothing; 2:2,A1 and 2:2,A1,4:4 with
  // Ctrl+R fill the rows, D:D,A1 with Ctrl+D column D). Every area was asked, and 2:2,A1 filled nothing
  // (a filtered sheet too, asked of the areas as selected: A1,D:E with Ctrl+D fills nothing there, key_diff seed 10501,
  // where B3:B4,D4:D5,A1 fills B4 and D5, seed 8401)
  if (picked.size() > 1) {
    bool same_lines = true;
    for (const Rect& x : picked) same_lines = same_lines && (down_up ? x.c0 == picked[0].c0 && x.c1 == picked[0].c1 : x.r0 == picked[0].r0 && x.r1 == picked[0].r1);
    const Rect& first = picked[0];
    // (on a filtered sheet areas of the same columns are no block either: B1,B3:B6 or B1,B3:B1048576 that Alt+; made of
    // column B with row 2 filtered out fill nothing; Excel 16, measured by keys, key_diff seed 16701)
    if ((!same_lines || filtered_many) && ((dir == 0 && first.r0 == 0 && first.r1 == 0) || (dir == 1 && first.c0 == 0 && first.c1 == 0))) return;
  }
  if (areas.size() > 1) {
    // afterwards Excel lists the areas by place, top to bottom, then left to right (A4:B5,A1:B2 reads A1:B2,A4:B5),
    // the active cell where it was (measured for Fill Down and Right)
    if (!filtered_many) {
      std::vector<Rect> by_place = areas;
      std::stable_sort(by_place.begin(), by_place.end(), [](const Rect& x, const Rect& y) { return std::tie(x.r0, x.c0) < std::tie(y.r0, y.c0); });
      auto& fs = s.FocusView().sel;
      fs.excel_order = by_place;
      // and Enter and Tab go on in that order: the grid keeps it with the active area last (D8,C7:D7,E5 with E5 active,
      // Ctrl+R, Enter is C7, where the order as selected went to D8; Excel 16, measured by keys 2026-12-17, key_diff
      // seed 14201)
      if (fs.areas.size() == by_place.size()) {
        size_t at = by_place.size();
        for (size_t k = 0; k < by_place.size(); ++k)
          if (by_place[k] == fs.areas.back()) at = k;
        if (at < by_place.size()) {
          std::vector<Rect> grid = by_place;
          std::rotate(grid.begin(), grid.begin() + static_cast<ptrdiff_t>(at) + 1, grid.end());
          fs.areas = std::move(grid);
        }
      }
    }
    bool same = true;
    for (const Rect& x : areas) same = same && (down_up ? x.c0 == areas[0].c0 && x.c1 == areas[0].c1 : x.r0 == areas[0].r0 && x.r1 == areas[0].r1);
    if (same) {
      // the line copied: the first row (column) of all, or the last going up (left)
      uint32_t at = dir < 2 ? UINT32_MAX : 0;
      for (const Rect& x : areas) {
        const uint32_t lo = down_up ? x.r0 : x.c0, hi = down_up ? x.r1 : x.c1;
        at = dir < 2 ? std::min(at, lo) : std::max(at, hi);
      }
      s.engine->PostUser(TR("Fill"), [=](Document& d) {
        for (const uint32_t sheet : group) {
          // (one of them cuts a merged cell: nothing at all, as below)
          if (std::any_of(areas.begin(), areas.end(), [&](const Rect& x) { return d.CutsMerge(sheet, x); })) continue;
          // a line a filter hides (or that is hidden while it filters) is no source: nothing (Excel 16, measured through
          // ExecuteMso 2026-12-10: Fill Up over A1:A2,C1:C2 with row 2 filtered out leaves the headers; feature walk f4-12)
          if (const model::Sheet* fs0 = d.S(sheet); fs0 && engine::FilterHidesRows(*fs0) && (down_up ? fs0->rows->IsHidden(at) : fs0->cols->IsHidden(at))) continue;
          const Rect line = down_up ? Rect{at, areas[0].c0, at, areas[0].c1} : Rect{areas[0].r0, at, areas[0].r1, at};
          const engine::ClipData clip = d.Copy(sheet, line);
          for (Rect x : areas) {
            // the area the line is in: the rest of it
            if (dir == 0 && x.r0 == at) x.r0 += 1;
            if (dir == 2 && x.r1 == at) x.r1 = at == 0 ? 0 : at - 1, x.r0 = at == 0 ? 1 : x.r0;
            if (dir == 1 && x.c0 == at) x.c0 += 1;
            if (dir == 3 && x.c1 == at) x.c1 = at == 0 ? 0 : at - 1, x.c0 = at == 0 ? 1 : x.c0;
            if (x.r0 > x.r1 || x.c0 > x.c1) continue;
            // a filtered sheet: the rows it shows only, hidden by the filter or by hand, as every ribbon fill there (Excel
            // 16, measured 2026-12-06, data_diff seed 913: Fill Left over A1:A2,C1:C2 with row 2 filtered out leaves A2)
            const model::Sheet* fs = d.S(sheet);
            const std::vector<Rect> runs = fs && x.Rows() < core::kMaxRows ? engine::FilterShownRuns(*fs, {x}, true) : std::vector<Rect>{x};
            if (runs.size() == 1 && runs[0] == x) {
              d.PasteRepeated(sheet, x.r0, x.c0, down_up ? x.r1 - x.r0 + 1 : 1u, down_up ? 1u : x.c1 - x.c0 + 1, clip);
              // whole rows (columns) take the line's height (width) too, as one area's fill does: a row hidden among them
              // shows again (Excel 16, measured by keys 2026-12-15, key_diff seed 10501: Ctrl+D over 8:1048576,1:6,7:7
              // with row 4 hidden shows it)
              if (down_up && x.c0 == 0 && x.c1 >= core::kMaxCols - 1) d.FillLineSizes(sheet, true, at, at, x.r0, x.r1);
              if (!down_up && x.r0 == 0 && fs && x.r1 >= fs->row_limit - 1) d.FillLineSizes(sheet, false, at, at, x.c0, x.c1);
              continue;
            }
            for (const Rect& r : runs) {
              if (down_up) {
                d.PasteRepeated(sheet, r.r0, r.c0, r.r1 - r.r0 + 1, 1u, clip);
              } else {
                const engine::ClipData part = d.Copy(sheet, Rect{r.r0, at, r.r1, at});
                d.PasteRepeated(sheet, r.r0, r.c0, 1u, r.c1 - r.c0 + 1, part);
              }
            }
          }
        }
      });
      return;
    }
  }
  const std::vector<Rect> each = areas.size() > 1 ? areas : std::vector<Rect>{SelRect(s)};
  s.engine->PostUser(TR("Fill"), [=](Document& d) {
   d.ui_fill = true;  // (a filtered sheet's rows hidden by hand are skipped too, as Excel's keys and ribbon do)
   for (const uint32_t sheet : group) {
   for (const Rect& a : each) {
    // Ctrl+D down into a table's totals row makes it a data row: a row is added above the totals row, which moves down,
    // and the fill lands in it (Excel 16, measured by keys 2026-12-12, finder f17-8: A6:D7 or D7 alone over the totals
    // row in row 7 gives a data row 7 and the totals in row 8; the totals were written over)
    if (dir == 0 && each.size() == 1) {
      if (const model::Sheet* ts = d.S(sheet)) {
        for (const model::Table& tb : *ts->tables) {
          if (!tb.totals || !tb.HasData() || a.r1 != tb.range.r1 || a.c0 < tb.range.c0 || a.c1 > tb.range.c1) continue;
          if (a.r0 == a.r1 && a.r0 == tb.Data().r0) continue;  // (nothing above it in the data)
          d.TableInsertRow(sheet, tb.id, -1);
          break;
        }
      }
    }
    // among several areas, one line has nothing to take (Excel 16, measured by keys 2026-12-01: Ctrl+D over A5:C5,B3 or
    // A5:C5,4:4 changes nothing); each took the line before it and wrote over what it held
    if (each.size() > 1 && (dir == 0 || dir == 2 ? a.r0 == a.r1 : a.c0 == a.c1)) continue;
    // Fill Right / Left whose source column holds a dynamic array's spilled values without its anchor: nothing (Excel
    // 16, measured 2026-12-12: G3:H3 over =SEQUENCE(5) in G1; finder f25-9 typed the spilled 3 into G3 and the array
    // showed #SPILL!). With the anchor's row in the area the anchor is copied and spills (G1:G3, G1:G5 or G:G right of
    // =SEQUENCE(3) in F1 make G1 =SEQUENCE(3); G2:G3 nothing: measured by keys 2026-12-19, key_diff seed 16201)
    if (dir == 1 || dir == 3) {
      const model::Sheet* fs1 = d.S(sheet);
      // (one column takes the column left of it: Ctrl+R in C4 of a spill copies B4, measured)
      const uint32_t src_c = dir == 1 ? (a.c0 == a.c1 && a.c0 > 0 ? a.c0 - 1 : a.c0) : a.c1;
      bool from_spill = false;
      if (fs1) {
        for (const auto& [key, sp] : *fs1->spills) {
          if (sp.cse || sp.rect.c0 > src_c || sp.rect.c1 < src_c || sp.rect.r1 < a.r0 || sp.rect.r0 > a.r1) continue;
          // (with its anchor out of the area, what the area's rows hold of it in the source column is spilled values)
          if (!(sp.rect.c0 == src_c && a.r0 <= sp.rect.r0 && sp.rect.r0 <= a.r1)) from_spill = true;
        }
      }
      if (from_spill) continue;
    }
    // an area that cuts a merged cell (a row among others, a Shift+click's): nothing (Excel 16, measured by clicks 2026-12-01:
    // Ctrl+R over F4 and row 4 beside B3:C4 merged wrote A4 over the whole row)
    if ((each.size() > 1 || dir >= 2) && d.CutsMerge(sheet, a)) continue;
    // among several areas, one whose source line a filter hides (or that is hidden while it filters) takes nothing (Excel 16,
    // measured through ExecuteMso 2026-12-10: Fill Up over A1:A2,C1:C2 with row 2 filtered out leaves the headers, where
    // one area A1:A2 takes row 2; feature walk f4-12)
    if (each.size() > 1) {
      const model::Sheet* fs0 = d.S(sheet);
      const uint32_t src = dir == 0 ? a.r0 : dir == 2 ? a.r1 : dir == 1 ? a.c0 : a.c1;
      if (fs0 && engine::FilterHidesRows(*fs0) && (dir == 0 || dir == 2 ? fs0->rows->IsHidden(src) : fs0->cols->IsHidden(src))) continue;
    }
    // one line takes the line before it (Ctrl+D on a single row copies the row above)
    const Rect with_src = dir == 0 && a.r0 == a.r1 && a.r0 > 0   ? Rect{a.r0 - 1, a.c0, a.r1, a.c1}
                          : dir == 1 && a.c0 == a.c1 && a.c0 > 0 ? Rect{a.r0, a.c0 - 1, a.r1, a.c1}
                                                                 : a;
    if (dir == 0 && d.FillDownShown(sheet, a)) {
      // a filtered list: the top row went into the rows it shows only (Excel)
    } else if (dir == 1 && !(with_src == a) && a.r0 < a.r1 && FilterSplits(d, sheet, a)) {
      // one column over two runs of rows a filter shows: nothing (Excel 16, measured by keys 2026-12-01: Ctrl+R over B1:B6
      // or E1:E6 with row 2 filtered out; over E3:E6, or C2:C9, it fills)
    } else if (!(with_src == a) && (dir == 0 || dir == 1) && each.size() == 1 && FillFromThinMerge(d, sheet, a, dir)) {
      // a title merged across above it: its value
    } else if (!(with_src == a) && d.CutsMerge(sheet, dir == 0 ? Rect{with_src.r0, a.c0, with_src.r0, a.c1} : Rect{a.r0, with_src.c0, a.r1, with_src.c0})) {
      // the line before it is part of a merged cell: nothing (Excel 16, measured by keys 2026-12-01: Ctrl+R in D3 beside
      // B3:C4, Ctrl+D in B5 under it; they emptied the cell)
    } else if ((dir == 0 || dir == 1) && d.FillKeysOverMerges(sheet, with_src, dir)) {
      // merged cells: the block they make repeated, nothing, or refused (Excel)
    } else if (dir == 0) {
      if (a.r0 == a.r1 && a.r0 > 0) d.FillDown(sheet, Rect{a.r0 - 1, a.c0, a.r1, a.c1}, false);  // Ctrl+D on a single row: copy the row above
      else d.FillDown(sheet, a);
    } else if (dir == 1) {
      // Fill Right beside a table grows it in a step of its own after the fill's (Excel 16's first Ctrl+Z takes back
      // the growth only; Fill Down's one Ctrl+Z takes back both, measured by keys): the next post makes it
      d.defer_table_growth = true;
      if (d.FillRightShown(sheet, a)) {
        // a filtered list: each run of rows it shows filled on its own, the hidden rows left (Excel's Ctrl+R)
      } else if (a.c0 == a.c1 && a.c0 > 0) d.FillRight(sheet, Rect{a.r0, a.c0 - 1, a.r1, a.c1}, false);
      else d.FillRight(sheet, a);
      d.defer_table_growth = false;
    } else if (dir == 2 && d.FillDownShown(sheet, a, true)) {
      // a filtered list: the bottom row went into the rows it shows only (Excel, as Fill Down)
    } else if (dir >= 2 && d.FillKeysOverMerges(sheet, a, dir)) {
      // merged cells: as Fill Down and Fill Right, mirrored (Excel 16, 238 fills measured through ExecuteMso 2026-12-01)
    } else if (dir == 2 && a.r0 == a.r1 && a.r1 + 1 < core::kMaxRows) {
      // one row takes the row below it, one column the column right of it (Excel 16, measured through ExecuteMso 2026-12-01)
      if (!d.CutsMerge(sheet, Rect{a.r0, a.c0, a.r1 + 1, a.c1})) d.FillEdge(sheet, Rect{a.r0, a.c0, a.r1 + 1, a.c1}, dir);
    } else if (const std::vector<Rect> runs = dir == 3 && d.S(sheet) && a.r0 < a.r1 && a.Rows() < core::kMaxRows ? engine::FilterShownRuns(*d.S(sheet), {a}, true) : std::vector<Rect>{a};
               dir == 3 && !(runs.size() == 1 && runs[0] == a)) {
      // a filtered list: each run of rows it shows filled on its own, the hidden rows left; one column over two runs nothing
      // (Excel 16, measured through ExecuteMso 2026-12-01); the hidden rows were written over
      if (a.c0 < a.c1 || runs.size() == 1) {
        for (const Rect& r : runs) d.FillEdge(sheet, Rect{r.r0, r.c0, r.r1, a.c0 == a.c1 ? std::min(a.c1 + 1, core::kMaxCols - 1) : r.c1}, dir);
      }
    } else if (dir == 3 && a.c0 == a.c1 && a.c1 + 1 < core::kMaxCols) {
      if (!d.CutsMerge(sheet, Rect{a.r0, a.c0, a.r1, a.c1 + 1})) d.FillEdge(sheet, Rect{a.r0, a.c0, a.r1, a.c1 + 1}, dir);
    } else {
      d.FillEdge(sheet, a, dir);  // up: the bottom row up; left: the right column left
    }
   }
   }
   d.ui_fill = false;
  });
  if (dir == 1) s.engine->PostUser(TR("Table AutoExpansion"), [](Document& d) { d.GrowDeferredTables(); });
}


void SortSelection(AppState& s, bool descending) {
  if (!s.FocusSheet() || !s.engine) return;
  // several areas: Excel 16 sorts nothing (measured through ExecuteMso 2026-11-29); the active area was sorted
  if (SelAreas(s).size() > 1) {
    s.ShowError("YCGrid", TR("This command can't be used on multiple selections."));
    return;
  }
  RunDataAction(s, descending ? 1 : 0, FindDataRange(s));
}

void SortDataRange(AppState& s, bool descending, const DataRange& t) {
  if (!s.FocusSheet() || !s.engine) return;
  const Rect a = t.rect;
  const bool header = t.header;
  const auto& sel = s.FocusView().sel;
  const uint32_t sheet = s.focus_sheet, key = t.KeyColumn(sel.act_c);
  const model::AutoFilter& af = *s.FocusSheet()->autofilter;
  // sorting the AutoFilter's list (or a table's) records the sort: the column's button shows it, Reapply sorts again
  const bool in_filter = af.on && a.c0 == af.range.c0 && a.c1 == af.range.c1 && a.r0 == af.range.r0 + (header ? 0 : 1);
  const uint32_t table = t.table;
  s.engine->PostUser(TR("Sort"), [=](Document& d) {
    d.Sort(sheet, a, {{key, descending}}, header);
    if (in_filter) d.SetFilterSort(sheet, {model::SortLevel{key - a.c0, descending}});
    else if (table) d.SetTableFilterSort(sheet, table, {model::SortLevel{key - a.c0, descending}});  // a table's own filter
  });
  // the selection stays: Sort A to Z from B4 of a list leaves B4 selected (Excel 16, measured 2026-12-10 through
  // ExecuteMso; feature walk f4-6 selected the list); the Sort Warning's Expand selects the list itself
}

void SplitWindow(AppState& s) {
  auto& v = s.FocusView();
  v.mirror_left = false;  // a split replaces a T layout
  if (v.split) {
    // the window shows its top-left pane's cells again, as Excel's (measured: ScrollRow 1 after the split goes)
    v.split = false;
    UnfreezeView(v);
    return;
  }
  // like Excel: above and left of the active cell; from the top-left cell the window splits into four at its middle
  const uint32_t r = v.sel.act_r, c = v.sel.act_c;
  v.frozen_top = static_cast<uint32_t>(v.v.first);
  v.frozen_left = static_cast<uint32_t>(v.h.first);
  uint32_t nr = r > v.v.first ? static_cast<uint32_t>(r - v.v.first) : 0, nc = c > v.h.first ? static_cast<uint32_t>(c - v.h.first) : 0;
  if (nr == 0 && nc == 0) {
    nr = static_cast<uint32_t>(std::max<int64_t>(1, v.vis_rows / 2));
    nc = static_cast<uint32_t>(std::max<int64_t>(1, v.vis_cols / 2));
  }
  v.freeze_rows = nr;
  v.freeze_cols = nc;
  v.split = true;
  v.v.first = v.frozen_top + nr;
  v.h.first = v.frozen_left + nc;
}

void FreezePanes(AppState& s, int kind) {
  auto& v = s.FocusView();
  if (kind == 3) {
    // [YC] T layout: the selected columns stay in the middle, rows above the active cell on top (an option chain:
    // calls | strike | puts with the strike frozen)
    const Rect a = v.sel.areas.empty() ? Rect::Cell(v.sel.act_r, v.sel.act_c) : v.sel.areas.back();
    if (a.c0 == 0) {
      s.SetStatus(TR("Select the columns to keep in the middle (not column A): the columns on their left scroll the other way"));
      return;
    }
    v.split = false;
    const uint32_t r = v.sel.act_r;
    v.frozen_top = static_cast<uint32_t>(std::min<int64_t>(v.v.first, r));
    v.freeze_rows = r - v.frozen_top;
    v.v.first = r;
    v.frozen_left = a.c0;
    v.freeze_cols = std::min<uint32_t>(a.c1, core::kMaxCols - 2) - a.c0 + 1;
    v.h.first = v.frozen_left + v.freeze_cols;
    v.mirror_left = true;
    s.SetStatus(TR("Panes frozen with the selected columns in the middle"));
    return;
  }
  v.mirror_left = false;
  if (v.split) {
    // freezing replaces a split (kept where it was)
    v.split = false;
    if (kind == 0 && (v.freeze_rows || v.freeze_cols)) {
      s.SetStatus(TR("Panes frozen"));
      return;
    }
  }
  if (kind == 0 && (v.freeze_rows || v.freeze_cols)) {
    UnfreezeView(v);
    s.SetStatus(TR("Panes unfrozen"));
    return;
  }
  if (kind == 1) {
    v.frozen_top = static_cast<uint32_t>(v.v.first);
    v.freeze_rows = 1;
    v.freeze_cols = 0;
    v.v.first = v.frozen_top + 1;
  } else if (kind == 2) {
    v.frozen_left = static_cast<uint32_t>(v.h.first);
    v.freeze_cols = 1;
    v.freeze_rows = 0;
    v.h.first = v.frozen_left + 1;
  } else {
    const uint32_t r = v.sel.act_r, c = v.sel.act_c;
    v.frozen_top = static_cast<uint32_t>(std::min<int64_t>(v.v.first, r));
    v.frozen_left = static_cast<uint32_t>(std::min<int64_t>(v.h.first, c));
    v.freeze_rows = r - v.frozen_top;
    v.freeze_cols = c - v.frozen_left;
    // from the window's top-left cell it freezes at the window's middle, as View > Split does (Excel 16, measured
    // 2026-12-10 through ExecuteMso: A1 gives SplitRow 20, SplitColumn 9 in its window; feature walk f4-16 froze nothing
    // and said "Panes frozen")
    if (v.freeze_rows == 0 && v.freeze_cols == 0) {
      v.freeze_rows = static_cast<uint32_t>(std::max<int64_t>(1, v.vis_rows / 2));
      v.freeze_cols = static_cast<uint32_t>(std::max<int64_t>(1, v.vis_cols / 2));
    }
    v.v.first = v.frozen_top + v.freeze_rows;
    v.h.first = v.frozen_left + v.freeze_cols;
  }
  s.SetStatus(TR("Panes frozen"));
}

void CopySheetWin(AppState& s, uint32_t from, uint32_t to) {
  if (!to || from == to) return;
  const SheetWin src = s.Win(from);
  SheetWin& w = s.Win(to);
  w.gridlines = src.gridlines;
  w.headings = src.headings;
  w.formulas = src.formulas;
  w.outline = src.outline;
  w.zeros = src.zeros;
  w.gridline_color = src.gridline_color;
  render::GridView& v = w.view;
  v.v = src.view.v;
  v.h = src.view.h;
  v.sel = src.view.sel;
  v.zoom = src.view.zoom;
  v.page_view = src.view.page_view;
  v.freeze_rows = src.view.freeze_rows;
  v.freeze_cols = src.view.freeze_cols;
  v.frozen_top = src.view.frozen_top;
  v.frozen_left = src.view.frozen_left;
  v.split = src.view.split;
  v.mirror_left = src.view.mirror_left;
}

void ActivateSheet(AppState& s, uint32_t id) {
  if (!s.snap || !s.snap->Sheet(id)) return;
  if (!s.group_sheets.empty() && std::find(s.group_sheets.begin(), s.group_sheets.end(), id) == s.group_sheets.end()) SetSheetGroup(s, {}, id);
  auto& w = s.Win(id);
  if (w.floating) {
    ImGui::SetWindowFocus(s.SheetWindowName(id).c_str());
  } else {
    s.active_sheet = id;
  }
  s.focus_sheet = id;
}

namespace {

// split at top-level commas (not inside quotes or parentheses)
std::vector<std::string> SplitUnion(const std::string& t) {
  std::vector<std::string> out;
  std::string cur;
  int depth = 0;
  bool q = false;
  for (char ch : t) {
    if (ch == 0x27) q = !q;  // single quote (sheet names)
    else if (!q && ch == '(') ++depth;
    else if (!q && ch == ')') --depth;
    if (!q && depth == 0 && ch == ',') {
      out.push_back(cur);
      cur.clear();
      continue;
    }
    cur += ch;
  }
  out.push_back(cur);
  for (auto& x : out) {
    while (!x.empty() && x.back() == ' ') x.pop_back();
    while (!x.empty() && x.front() == ' ') x.erase(x.begin());
  }
  return out;
}

// one address or name -> sheet + range (names may be dynamic, e.g. OFFSET(...))
bool ResolveGotoPart(AppState& s, const std::string& part, uint32_t* sheet, Rect* r) {
  std::string sheet_name;
  std::string_view addr;
  *sheet = s.focus_sheet;
  if (core::SplitSheetRef(part, &sheet_name, &addr) && !sheet_name.empty()) {
    const int32_t i = s.snap->wb.FindSheet(sheet_name);
    if (i < 0) return false;
    *sheet = s.snap->wb.sheets[static_cast<size_t>(i)]->id;
  } else {
    addr = part;
  }
  std::string clean(addr);
  clean.erase(std::remove(clean.begin(), clean.end(), '$'), clean.end());
  if (core::ParseRectA1(clean, r)) return true;
  if (!s.engine) return false;
  const uint32_t focus = s.focus_sheet;
  const core::CellPos at{s.FocusView().sel.act_r, s.FocusView().sel.act_c};  // a relative name reads from the active cell
  if (s.engine->Call([&](engine::Document& d) { return d.ResolveNameRef(part, focus, sheet, r, nullptr, at); })) return true;
  // a table's name or a structured reference to it (Trades, Trades[Qty], Trades[#All]): Excel 16 goes there (measured
  // through Application.Goto, the Name Box's and Go To's path)
  return ResolveRangeText(s.snap->wb, focus, part, sheet, r);
}

}  // namespace

void Goto(AppState& s, const std::string& ref_in) {
  if (!s.snap) return;
  std::string ref = ref_in;
  while (!ref.empty() && ref.back() == ' ') ref.pop_back();
  while (!ref.empty() && (ref.front() == ' ' || ref.front() == '=')) ref.erase(ref.begin());
  if (ref.empty()) return;
  // a name asks the engine what it refers to: while the engine works, Go To waits for it out of the frame
  bool names = false;
  for (const std::string& part : SplitUnion(ref)) {
    std::string sheet_name;
    std::string_view addr;
    if (!(core::SplitSheetRef(part, &sheet_name, &addr) && !sheet_name.empty())) addr = part;
    std::string clean(addr);
    clean.erase(std::remove(clean.begin(), clean.end(), '$'), clean.end());
    Rect r;
    names = names || !core::ParseRectA1(clean, &r);
  }
  if (names && DeferWhileEngineBusy(s, [ref_in](AppState& st) { Goto(st, ref_in); }, false)) return;
  std::vector<Rect> rects;
  uint32_t sheet = s.focus_sheet;
  for (const std::string& part : SplitUnion(ref)) {
    uint32_t sid = 0;
    Rect r;
    if (part.empty() || !ResolveGotoPart(s, part, &sid, &r)) {
      s.ShowError("YCGrid", TR("Invalid reference: ") + ref_in);
      return;
    }
    if (rects.empty()) sheet = sid;
    else if (sid != sheet) continue;  // a multiple selection must be on one sheet
    rects.push_back(r);
  }
  const model::Sheet* sh = s.snap->Sheet(sheet);
  if (!sh || rects.empty()) return;
  for (Rect& r : rects) {
    if (r.r1 == core::kRowEnd || r.r1 >= sh->row_limit) r.r1 = sh->row_limit - 1;
    if (r.c1 == core::kColEnd || r.c1 >= sh->col_limit) r.c1 = sh->col_limit - 1;
    if (r.r0 >= sh->row_limit) {
      s.ShowMessage("YCGrid", TR("The reference is outside the sheet (currently ") + std::to_string(sh->row_limit) + TR(" rows)."));
      return;
    }
  }
  ActivateSheet(s, sheet);
  ClearObjectSelection();  // Excel: the Name Box / Go To selects cells, a selected chart or shape lets go
  auto& v = s.ViewFor(sheet);
  const bool extra = &v != &s.Win(sheet).view;
  render::SelectRange(v, rects.back());
  if (rects.size() > 1) v.sel.areas = rects;
  render::NormalizeWholeSelection(v, *sh);  // C:C, 5:5: whole columns / rows, as a header click selects them
  render::EnsureVisible(*sh, v, rects.back().r0, rects.back().c0);
  // Excel: after the Name Box or Go To, the keyboard is the sheet's (a pane clicked before keeps it no longer)
  if (extra) ImGui::SetWindowFocus(("###yc_xwin" + std::to_string(s.focus_win)).c_str());
  else ImGui::SetWindowFocus(s.Win(sheet).floating ? s.SheetWindowName(sheet).c_str() : "###yc_gridhost");
}

namespace {

// the code Increase / Decrease Decimal gives a General cell, from what General shows (`shown`, Excel 16, measured):
// one decimal more or less than it shows (1234.5678 -> 0.00000 / 0.000), in E notation when General shows that
// (2.5E-10 -> 0.00E+00 / 0E+00, 1.23457E+11 -> 0.000000E+00); "" keeps General: a text, or fewer decimals than none
// (1, 100 and 1E+20 decreased)
std::string GeneralShiftedCode(const std::string& shown, int delta) {
  const size_t e = shown.find('E');
  const std::string mant = shown.substr(0, e);
  const size_t p = mant.find('.');
  const int dec = (p == std::string::npos ? 0 : static_cast<int>(mant.size() - p - 1)) + delta;
  if (dec < 0) return "";
  std::string code = dec ? "0." + std::string(static_cast<size_t>(dec), '0') : "0";
  if (e != std::string::npos) code += "E+00";
  return code;
}

}  // namespace

void ChangeDecimals(AppState& s, int delta) {
  const model::Sheet* sh = s.FocusSheet();
  if (!sh || !s.snap) return;
  const auto& sel = s.FocusView().sel;
  const model::Style& st = s.snap->wb.styles->Get(sh->GetStyle(sel.act_r, sel.act_c));
  const std::string old_code = s.snap->wb.styles->NumberFormat(st);
  std::string code;
  if (old_code == "General" || old_code.empty()) {
    // based on the decimals General shows; a text, a logical value, an error or nothing keeps General (Excel)
    const auto& v = sh->GetValue(sel.act_r, sel.act_c);
    if (!v.IsNumeric()) return;  // (an empty cell too: Excel 16, measured through ExecuteMso 2026-12-01)
    // what General shows at the column's width (0.333333 in a default column, so 7 decimals up and 5 down; 0.3333333
    // where it is wider), as the grid drew it lately; eleven characters when the cell isn't on the screen
    const auto& view = s.FocusView();
    // (drawn for this cell: an active cell a filter hides isn't drawn, and the text of the cell active before it, 2.25
    // in C3, made Increase Decimal over B2,D4 give 0.000 where Excel gives 0.0; data_diff seed 913)
    const bool drawn = ImGui::GetFrameCount() - view.active_shown_frame <= 2 && !view.active_shown.empty() &&
                       view.active_shown_r == sel.act_r && view.active_shown_c == sel.act_c &&
                       view.active_shown.find('#') == std::string::npos;
    code = GeneralShiftedCode(drawn ? view.active_shown : formula::FormatGeneral(v.AsDouble(), 11), delta);
    if (code.empty()) return;
  } else {
    code = formula::ShiftCodeDecimals(old_code, delta);
    if (code == old_code) return;  // a date, a time, a fraction or text: Excel changes nothing
  }
  ApplyNumberFormat(s, code, delta > 0 ? TR("Increase Decimal") : TR("Decrease Decimal"));
}

// the columns of areas a number format widens, as Excel does (16, measured: Increase Decimal, Comma Style, Percent
// Style, Range.NumberFormat): a number the new code shows wider than its column widens a column whose width nobody set
// (or that a format widened before); a column of a set width shows ####. Measured on the UI thread (the font atlas)
std::vector<std::pair<uint32_t, int32_t>> ColumnsToWidenForFormat(AppState& s, uint32_t sheet, const std::vector<Rect>& areas, const std::string& code) {
  std::vector<std::pair<uint32_t, int32_t>> out;
  const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr;
  if (!sh || !sh->has_used) return out;
  const auto fmt = formula::CompileFormat(code);
  if (!fmt) return out;
  std::set<uint32_t> seen;
  for (const Rect& a0 : areas) {
    const Rect a{std::max(a0.r0, sh->used.r0), std::max(a0.c0, sh->used.c0), std::min(a0.r1, sh->used.r1), std::min(a0.c1, sh->used.c1)};
    if (a.r0 > a.r1 || a.c0 > a.c1) continue;
    for (uint32_t c = a.c0; c <= a.c1 && seen.size() < 1000; ++c) {
      if (!seen.insert(c).second || sh->cols->IsHidden(c)) continue;
      const int32_t now = sh->cols->Size(c);
      const auto aw = s.auto_widened.find({sheet, c});
      if (sh->cols->IsCustom(c) && (aw == s.auto_widened.end() || aw->second != now)) continue;
      int32_t best = now;
      size_t longest = 0;
      uint32_t longest_style = ~0u;
      engine::ForEachValueRowMajor(*sh, Rect{a.r0, c, a.r1, c}, [&](uint32_t row, uint32_t, const core::Value& v) {
        if (!v.IsNumeric()) return true;
        for (const Rect& m : *sh->merges) {
          if (m.Contains(row, c) && !m.IsCell()) return true;
        }
        const uint32_t sid = sh->GetStyle(row, c);
        const model::Style& st = s.snap->wb.styles->Get(sid);
        const std::string text = formula::FormatValue(v, *fmt).text;
        // digits are of one width: a shorter text in the same style isn't laid out (every row of the list is asked; only
        // the first 200,000 were, and a wide number under them showed ####)
        if (sid == longest_style && text.size() + 1 < longest) return true;
        longest = sid == longest_style ? std::max(longest, text.size()) : text.size();
        longest_style = sid;
        ImFont* font = ui::CellFont(s.snap->wb.styles->FontName(st), st.bold, st.italic);
        const float px = s.snap->wb.styles->FontSize(st) * (96.0f / 72.0f);
        best = std::max(best, static_cast<int32_t>(std::ceil(font->CalcTextSizeA(px, FLT_MAX, 0.0f, text.c_str()).x)) + 8);
        return true;
      });
      if (best > now) out.emplace_back(c, best);
    }
  }
  return out;
}

void ApplyNumberFormat(AppState& s, const std::string& code, const std::string& label) {
  if (!s.engine) return;
  EndCopyMode(s);  // Excel: formatting ends cut / copy mode
  // format code strings must be interned on the engine thread (the style table is only written there)
  const auto areas = FormatAreas(s);
  // grouped sheets get the format too (Excel 16, measured by keys 2026-12-12, finder f17-32: Ctrl+Shift+% reached the
  // active sheet only)
  const std::vector<uint32_t> group = GroupTargets(s, s.focus_sheet);
  std::vector<std::pair<uint32_t, std::vector<std::pair<uint32_t, int32_t>>>> widen;  // sheet, its columns widened
  for (const uint32_t sheet : group) {
    widen.emplace_back(sheet, ColumnsToWidenForFormat(s, sheet, areas, code));
    for (const auto& [c, px] : widen.back().second) s.auto_widened[{sheet, c}] = px;
  }
  // one Undo step: the format and the columns it widened
  s.engine->PostUser(label, [areas, code, widen](Document& d) {
    const uint32_t id = code == "General" ? 0 : d.wb_mut().styles.mut().InternString(code);
    for (const auto& [sheet, cols] : widen) {
      for (const Rect& a : areas) d.ModifyStyle(sheet, a, [id](model::Style& x) { x.numfmt = id; });
      for (const auto& [c, px] : cols) d.SetColWidth(sheet, c, c, px);
    }
  });
}

std::string SelectionAddress(AppState& s) {
  const auto& sel = s.FocusView().sel;
  return core::CellA1(sel.act_r, sel.act_c);
}

void ApplyFormatPainter(AppState& s) {
  if (!s.format_painter || !s.engine) return;
  const uint32_t sheet = s.focus_sheet;
  const engine::ClipData clip = s.painter;
  // the cells the formats came from, painted again from their own corner, keep them: each takes its own format back,
  // nothing to do (the whole sheet merged, painted onto itself by a click, which selects the merged cell)
  std::vector<Rect> areas;
  const Rect& from = clip.area;
  for (const Rect& a : SelAreas(s)) {
    const bool itself = clip.src_sheet == sheet && a.r0 == from.r0 && a.c0 == from.c0 && a.r1 <= from.r1 && a.c1 <= from.c1;
    if (!itself) areas.push_back(a);
  }
  if (areas.empty()) {
    if (!s.format_painter_sticky) s.format_painter = false;
    return;
  }
  // a paste a copy of the painted cells: over a large selection that is billions of pastes (a click on a sheet
  // merged whole selects all of it: Format Painter froze YCGrid, basics seq338133). One cell's formats go over the
  // selection at once, as a format of the cells does (whole lines take line styles); a larger copy that many times is
  // refused with the reason
  {
    const uint64_t rr = std::max<uint32_t>(1, clip.rows), cc = std::max<uint32_t>(1, clip.cols);
    uint64_t tiles = 0;
    for (const Rect& a : areas) tiles += ((uint64_t{a.Rows()} + rr - 1) / rr) * ((uint64_t{a.Cols()} + cc - 1) / cc);
    if (tiles > 100'000) {
      const bool one = clip.rows == 1 && clip.cols == 1 && clip.merges.empty() && clip.rules.empty() && !clip.cells.empty();
      if (!one) {
        s.ShowMessage("YCGrid", TR("The selection is too large to paint: the copied formats would be pasted more than 100,000 times. Select fewer cells."));
        if (!s.format_painter_sticky) s.format_painter = false;
        return;
      }
      const model::Style st = clip.cells[0].has_style ? clip.cells[0].style : model::Style{};
      s.engine->PostUser(TR("Format Painter"), [=](Document& d) {
        for (const Rect& a : areas) d.ModifyStyle(sheet, a, [st](model::Style& x) { x = st; });
      });
      if (!s.format_painter_sticky) s.format_painter = false;
      return;
    }
  }
  s.engine->PostUser(TR("Format Painter"), [=](Document& d) {
    for (const Rect& a : areas) {
      for (uint32_t r = a.r0; r <= a.r1; r += std::max<uint32_t>(1, clip.rows)) {
        for (uint32_t c = a.c0; c <= a.c1; c += std::max<uint32_t>(1, clip.cols)) d.Paste(sheet, r, c, clip, engine::PasteMode::Formats);
      }
    }
  });
  if (!s.format_painter_sticky) s.format_painter = false;
}

namespace {

// AutoFit column width: measured on the UI thread (the font atlas can only be used there)
// rows: only these rows' cells (Home > Format > AutoFit Column Width fits the selected cells); nullptr: the column
int32_t MeasureColumn(AppState& s, const model::Sheet& sh, uint32_t c, const std::vector<Rect>* rows = nullptr) {
  if (!sh.has_used) return -1;
  int32_t best = -1;
  std::vector<Rect> parts;
  if (rows) {
    for (const Rect& a : *rows) {
      if (a.c0 > c || a.c1 < c) continue;
      const Rect x{std::max(a.r0, sh.used.r0), c, std::min(a.r1, sh.used.r1), c};
      if (x.r0 <= x.r1) parts.push_back(x);
    }
    if (parts.empty()) return -1;
  } else {
    parts.push_back(Rect{sh.used.r0, c, sh.used.r1, c});
  }
  for (const Rect& r : parts)
  engine::ForEachValueRowMajor(sh, r, [&](uint32_t row, uint32_t col, const core::Value& v) {
    for (const Rect& m : *sh.merges) {
      if (m.Contains(row, col) && !m.IsCell()) return true;
    }
    const model::Style& st = s.snap->wb.styles->Get(sh.GetStyle(row, col));
    const std::string text = render::FormatCellText(*s.snap, st, v, -1, nullptr, nullptr, nullptr);
    ImFont* font = ui::CellFont(s.snap->wb.styles->FontName(st), st.bold, st.italic);
    const float px = s.snap->wb.styles->FontSize(st) * (96.0f / 72.0f);
    // wrapped text, or text with line breaks, fits its widest line as it is laid out in the column now: AutoFit never
    // widens a column for it (Excel 16, measured 2026-11-28: "ab" and a 24-letter line wrapped, or not wrapped but on
    // two lines, leave the column near its standard width, where one line of 26 letters widens it to 26)
    const bool lines = !v.IsNumeric() && (st.wrap || model::SpreadsText(st) || text.find('\n') != std::string::npos);
    const float wrap_w = lines ? std::max(1.0f, static_cast<float>(sh.cols->Size(col)) - 8.0f) : 0.0f;
    float w = font->CalcTextSizeA(px, FLT_MAX, wrap_w, text.c_str()).x;
    // AutoFilter header cells also hold the 17 px drop-down button (rules_ui.cpp), keep the text clear of it
    const auto& af = *sh.autofilter;
    if (af.on && row == af.range.r0 && col >= af.range.c0 && col <= af.range.c1) w += 19.0f;
    best = std::max(best, static_cast<int32_t>(std::ceil(w)) + 8);
    return true;
  });
  return best;
}

// the height a row needs for its text: font sizes, wrapped text, line breaks and rotated text (-1 = nothing to fit)
int32_t MeasureRow(AppState& s, const model::Sheet& sh, uint32_t row) {
  if (!sh.has_used) return -1;
  float best = 0;
  bool small = false;  // a font smaller than the standard one
  const Rect r{row, sh.used.c0, row, sh.used.c1};
  engine::ForEachValueRowMajor(sh, r, [&](uint32_t, uint32_t col, const core::Value& v) {
    for (const Rect& m : *sh.merges) {
      if (m.Contains(row, col) && !m.IsCell()) return true;
    }
    const model::Style& st = s.snap->wb.styles->Get(sh.GetStyle(row, col));
    const std::string text = render::FormatCellText(*s.snap, st, v, -1, nullptr, nullptr, nullptr);
    ImFont* font = ui::CellFont(s.snap->wb.styles->FontName(st), st.bold, st.italic);
    const float px = s.snap->wb.styles->FontSize(st) * (96.0f / 72.0f);
    float h;
    if (st.rotation == 255) {
      size_t chars = 0;
      for (unsigned char ch : text) chars += (ch & 0xC0) != 0x80;
      h = px * 1.05f * static_cast<float>(std::max<size_t>(1, chars));
    } else if (st.rotation) {
      const ImVec2 ts = font->CalcTextSizeA(px, FLT_MAX, 0.0f, text.c_str());
      const float a = static_cast<float>(st.rotation) * 3.14159265f / 180.0f;
      h = std::fabs(ts.x * std::sin(a)) + std::fabs(ts.y * std::cos(a));
    } else {
      const float wrap_w = (st.wrap || model::SpreadsText(st)) && !v.IsNumeric() ? std::max(1.0f, static_cast<float>(sh.cols->Size(col)) - 8.0f) : 0.0f;
      h = TextBlockHeight(font, px, wrap_w, text, s.snap->wb.styles->FontName(st), st.bold, st.italic);
    }
    best = std::max(best, h);
    small = small || s.snap->wb.styles->FontSize(st) < std::max(1.0f, s.snap->wb.styles->FontSize(model::Style{}));
    return true;
  });
  // an empty cell fits its row to one line of its font too, as RowsToFit's measure does: its own style, else the row's,
  // else its column's (Excel 16, measured 2026-12-14: Rows.AutoFit over an empty B3 in 24 pt gives row 3 33.5 points,
  // an empty C3 in 30 pt beside "Big" in 24 pt 41.5; AutoFit gave the standard height and 24 pt's)
  {
    const model::StyleTable& styles = *s.snap->wb.styles;
    std::vector<uint32_t> seen;
    auto line = [&](uint32_t sid) {
      if (!sid || std::find(seen.begin(), seen.end(), sid) != seen.end() || seen.size() >= 64) return;  // lesson-ok: find-push at most 64 styles
      seen.push_back(sid);
      const model::Style& st = styles.Get(sid);
      if (st.rotation) return;
      const float px = styles.FontSize(st) * (96.0f / 72.0f);
      best = std::max(best, TextBlockHeight(ui::CellFont(styles.FontName(st), st.bold, st.italic), px, 0.0f, "x", styles.FontName(st), st.bold, st.italic));
      small = small || styles.FontSize(st) < std::max(1.0f, styles.FontSize(model::Style{}));
    };
    engine::ForEachCellInTiles(sh.meta, r, [&](uint32_t, uint32_t col, const model::MetaTile& t, uint32_t i) {
      if (!t.style[i] || !sh.IsEmptyCell(row, col)) return;
      for (const Rect& m : *sh.merges) {
        if (m.Contains(row, col) && !m.IsCell()) return;
      }
      line(t.style[i]);
    });
    if (const auto it = sh.row_styles->find(row); it != sh.row_styles->end()) line(it->second);
    else
      for (const auto& [col, sid] : *sh.col_styles) line(sid);
  }
  // a row of small text fits below the standard height (8 pt: 11.25 pt); otherwise the standard height is the least
  if (best <= 0) return -1;
  const int32_t fit = static_cast<int32_t>(std::ceil(best)) + 2;
  return small ? fit : std::max<int32_t>(sh.rows->default_size(), fit);
}

}  // namespace

void AutoFitDims(AppState& s, uint32_t sheet, bool cols, const std::vector<std::pair<uint32_t, uint32_t>>& spans, const std::vector<Rect>* rows) {
  const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet) : nullptr;
  if (!sh || !s.engine) return;
  // every row / column once, limited to the used range (a whole sheet selected fits at once), one undo step
  std::vector<std::pair<uint32_t, uint32_t>> todo;
  for (auto [lo, hi] : spans) {
    if (cols) {
      if (sh->has_used) hi = std::min(hi, sh->used.c1);
    } else {
      hi = std::min(hi, sh->has_used ? sh->used.r1 : lo);
    }
    if (lo <= hi) todo.emplace_back(lo, hi);
  }
  std::sort(todo.begin(), todo.end());
  std::vector<std::pair<uint32_t, int32_t>> sizes;
  int64_t next = 0;  // overlapping spans are measured once
  for (auto [lo, hi] : todo) {
    for (int64_t i = std::max<int64_t>(lo, next); i <= hi && sizes.size() < core::kMaxRows; ++i) {
      const uint32_t k = static_cast<uint32_t>(i);
      if (cols) {
        const int32_t w = MeasureColumn(s, *sh, k, rows);
        if (w > 0) sizes.emplace_back(k, w);
      } else if (!sh->rows->IsHidden(k)) {
        // each row to its tallest cell (rows without text go back to the standard height)
        const int32_t h = MeasureRow(s, *sh, k);
        sizes.emplace_back(k, h > 0 ? h : sh->rows->default_size());
      }
    }
    next = std::max<int64_t>(next, int64_t{hi} + 1);
  }
  if (sizes.empty()) return;
  s.engine->PostUser(cols ? TR("AutoFit Column Width") : TR("AutoFit Row Height"), [=](Document& d) {
    for (auto [k, px] : sizes) {
      if (cols) d.SetColWidth(sheet, k, k, px);
      else d.SetRowHeight(sheet, k, k, px);
    }
  });
}

namespace {

}  // namespace

void HandleGridActions(AppState& s, uint32_t sheet_id, const render::GridActions& act) {
  if (act.clicked) s.focus_sheet = sheet_id;
  // Enter or Escape for a formula typed on another sheet (pointing at this one): back to that sheet first, where the
  // entry is written and the active cell moves (Excel)
  if ((act.commit_edit || act.cancel_edit) && s.edit.active && s.edit.sheet != sheet_id && s.snap && s.snap->Sheet(s.edit.sheet)) {
    s.active_sheet = s.focus_sheet = s.edit.sheet;
  }
  if (act.commit_edit) {
    const uint32_t edited_sheet = s.edit.sheet;
    CommitEdit(s, act.commit_array, act.commit_move, act.commit_cse);
    // refused (part of an array, a validation's Retry, a formula with a problem): the cell stays edited and selected,
    // as in Excel, and the click selects nothing (measured by keys 2026-12-06, key_diff seed 7923)
    if (act.click_commit && s.edit.active && edited_sheet == sheet_id) {
      render::GridView& v = s.FocusView();
      v.sel = act.sel_before_click;
      v.dragging = false;
    }
    // a navigation key ended it in Enter mode: it acts on the sheet once the editor is gone (Excel commits, then moves)
    if (act.nav_key != ImGuiKey_None && !s.edit.active) s.FocusView().nav_replay = {act.nav_key, act.nav_ctrl, act.nav_shift, ImGui::GetFrameCount()};
  }
  if (act.cancel_edit) CancelEdit(s);
  AddTableRowAfterTab(s, sheet_id, act.table_add_row);
  if (act.eval_part) EvaluateEditPart(s, act.eval_begin, act.eval_end);
  if (act.fn_args) OpenFunctionArgsForCell(s);
  if (act.clear_contents) {
    ClearSelection(s, 0);
    ui::Commands().NoteLast("ClearContents");  // F4 repeats it (Excel 16, measured: Delete, Down, F4 clears that cell)
  }
  if (act.paste_enter) {
    PasteClipboard(s, engine::PasteMode::All, false, false);
    s.marquee = false;
  }
  if (act.move_menu && s.engine) OpenMoveDropMenu(s, sheet_id, act.move_src, act.move_r, act.move_c);
  if (act.move_cells && s.engine && act.move_insert) {
    // Shift: the cells go in between rows / columns there, the others make room (Excel); a move closes up their place
    if (act.move_copy || !RefusePartOfArray(s, sheet_id, {act.move_src})) InsertDrop(s, sheet_id, act.move_src, act.move_insert, act.move_r, act.move_c, act.move_copy);
  } else if (act.move_cells && s.engine && !act.move_copy && PivotMoveCells(s, sheet_id, act.move_src, act.move_r, act.move_c)) {
    // a PivotTable's label dragged to another label: the item moves there (Excel)
  } else if (act.move_cells && s.engine) {
    // drag and drop: move (formulas pointing at the cells follow them) or, with Ctrl, copy
    const Rect src = act.move_src;
    const uint32_t r = act.move_r, c = act.move_c;
    AppState* sp = &s;
    std::function<void()> drop;
    if (act.move_copy) {
      drop = [sp, sheet_id, r, c, src]() { sp->engine->PostUser(TR("Copy"), [=](Document& d) {
        d.Paste(sheet_id, r, c, d.Copy(sheet_id, src));
        d.GrowTablesOver(sheet_id, Rect{r, c, r + static_cast<uint32_t>(src.Rows()) - 1, c + static_cast<uint32_t>(src.Cols()) - 1});
      }); };
    } else if (!RefusePartOfArray(s, sheet_id, {src})) {
      drop = [sp, sheet_id, r, c, src]() { sp->engine->PostUser(TR("Move"), [=](Document& d) {
        if (d.MoveCells(sheet_id, src, sheet_id, r, c)) d.GrowTablesOver(sheet_id, Rect{r, c, r + static_cast<uint32_t>(src.Rows()) - 1, c + static_cast<uint32_t>(src.Cols()) - 1});
      }); };
    }
    // Excel asks before dropping onto cells that hold something (outside the cells being moved)
    bool filled = false;
    if (const model::Sheet* dsh = s.snap ? s.snap->Sheet(sheet_id) : nullptr; drop && dsh) {
      for (uint32_t rr = r; rr <= r + (src.r1 - src.r0) && !filled && rr - r < 2000; ++rr) {
        for (uint32_t cc = c; cc <= c + (src.c1 - src.c0) && !filled && cc - c < 500; ++cc) {
          if (!act.move_copy && src.Contains(rr, cc)) continue;
          filled = !dsh->IsEmptyCell(rr, cc);
        }
      }
    }
    // (unless Options > Advanced > "Alert before overwriting cells" is off: Application.AlertBeforeOverwriting)
    if (drop && filled && Config().alert_before_overwriting) AskYesNo(s, "YCGrid", TR("There's already data here. Do you want to replace it?"), drop);
    else if (drop) drop();
    s.audit_arrows.clear();  // like Excel: editing removes the tracer arrows
  }
  if (act.outline_level > 0 && s.engine) {
    const bool rows = act.outline_level_rows;
    const int level = act.outline_level;
    s.engine->PostUser(TR("Show Levels"), [=](Document& d) { d.ShowOutlineLevel(sheet_id, rows, level); });
  }
  if (act.outline_toggle && s.engine) {
    const bool rows = act.outline_rows, collapse = act.outline_collapse;
    const uint32_t index = act.outline_index;
    const int level = act.outline_toggle_level;
    s.engine->PostUser(collapse ? TR("Hide Detail") : TR("Show Detail"), [=](Document& d) { d.SetGroupCollapsed(sheet_id, rows, index, level, collapse); });
  }
  if (act.fill_menu && s.engine) OpenFillDropMenu(s, sheet_id, act.autofill_src, act.autofill_dest);
  if (act.fill_shift && s.engine) {
    // Shift-drag of the fill handle: the band dragged over is inserted (out) or deleted (back in), as in Excel
    const Rect band = act.fill_shift_rect;
    const bool ins = act.fill_shift == 1, down = act.fill_shift_down;
    s.engine->PostUser(ins ? TR("Insert") : TR("Delete"), [=](Document& d) {
      if (ins) d.InsertCells(sheet_id, band, down);
      else d.DeleteCells(sheet_id, band, down);
    });
  }
  bool fill_cut = false;
  if (act.autofill && s.engine) {
    const model::Sheet* msh = s.snap ? s.snap->Sheet(sheet_id) : nullptr;
    bool sizes = false;
    fill_cut = msh && engine::FillCutsMerge(*msh, act.autofill_src, act.autofill_dest, &sizes);
    if (fill_cut) {
      render::SelectRange(s.FocusView(), act.autofill_src);
      s.ShowError("YCGrid", sizes ? TR("To do this, all the merged cells need to be the same size.") : TR("We can't do that to a merged cell."));
    }
  }
  if (act.autofill && s.engine && !fill_cut) {
    const Rect src = act.autofill_src, dst = act.autofill_dest;
    NoteAutoFill(s, sheet_id, src, dst);
    // Ctrl as the button goes up: the other kind of fill (a copy becomes a series and a series copies), as in Excel
    const int type = act.autofill_ctrl && dst.Contains(src) ? (s.last_fill.series ? 1 : 2) : 0;
    if (type) s.last_fill.type = type;
    // a filtered list: the rows the filter hides keep what they hold (Excel fills the cells it shows)
    std::vector<Rect> hidden;
    if (const model::Sheet* fsh = s.snap ? s.snap->Sheet(sheet_id) : nullptr; fsh && dst.Contains(src) && fsh->autofilter->on) {
      const Rect added = dst.r1 > src.r1 ? Rect{src.r1 + 1, dst.c0, dst.r1, dst.c1} : dst.r0 < src.r0 ? Rect{dst.r0, dst.c0, src.r0 - 1, dst.c1} : Rect{};
      if (added.r1 >= added.r0 && (dst.r1 > src.r1 || dst.r0 < src.r0)) {
        for (uint32_t r = added.r0; r <= added.r1; ++r) {
          if (!engine::FilterHidRow(*fsh, r)) continue;
          if (!hidden.empty() && hidden.back().r1 + 1 == r) hidden.back().r1 = r;
          else hidden.push_back(Rect{r, added.c0, r, added.c1});
        }
      }
    }
    s.engine->PostUser(TR("AutoFill"), [=](Document& d) {
      if (dst.Contains(src)) {
        std::vector<engine::ClipData> kept;
        for (const Rect& h : hidden) kept.push_back(d.Copy(sheet_id, h));
        d.AutoFill(sheet_id, src, dst, type);
        for (size_t i = 0; i < hidden.size(); ++i) {
          d.ClearAll(sheet_id, hidden[i], engine::kSrcUser, true);
          d.Paste(sheet_id, hidden[i].r0, hidden[i].c0, kept[i]);
        }
        if (type != 3) d.GrowTablesOver(sheet_id, engine::FilledPart(src, dst));  // (3: formats only)
      } else {
        // dragged back inside the selection: only the cells dragged over are cleared (Excel)
        if (dst.r1 < src.r1) d.ClearContents(sheet_id, Rect{dst.r1 + 1, src.c0, src.r1, src.c1});
        else if (dst.c1 < src.c1) d.ClearContents(sheet_id, Rect{src.r0, dst.c1 + 1, src.r1, src.c1});
      }
    });
  }
  const model::Sheet* sh = s.snap ? s.snap->Sheet(sheet_id) : nullptr;
  if (act.resize_kind && sh && s.engine) {
    // the dragged row/column is inside selected entire rows/columns: apply to all selected
    auto& sel = (s.focus_sheet == sheet_id ? s.FocusView() : s.Win(sheet_id).view).sel;
    std::vector<std::pair<uint32_t, uint32_t>> spans;
    const bool cols = act.resize_kind == 1;
    bool in_sel = false;
    if ((cols && sel.mode == render::SelectMode::Cols) || (!cols && sel.mode == render::SelectMode::Rows) || sel.mode == render::SelectMode::All) {
      for (const Rect& a : sel.areas) {
        const uint32_t lo = cols ? a.c0 : a.r0, hi = cols ? a.c1 : a.r1;
        if (act.resize_index >= lo && act.resize_index <= hi) in_sel = true;
      }
      if (in_sel) {
        for (const Rect& a : sel.areas) spans.emplace_back(cols ? a.c0 : a.r0, cols ? a.c1 : a.r1);
        if (sel.mode == render::SelectMode::All) spans.assign(1, {0, cols ? sh->col_limit - 1 : sh->row_limit - 1});
      }
    }
    if (!in_sel || act.resize_hidden) spans.assign(1, {act.resize_index, act.resize_index});
    const std::vector<uint32_t> group = GroupTargets(s, sheet_id);  // grouped sheets get the width / height too (Excel)
    if (act.autofit && act.resize_hidden) {
      // a double-click just past hidden columns / rows unhides the last of them, fitted to its contents (Excel)
      const uint32_t k = act.resize_index;
      const int32_t fit = cols ? MeasureColumn(s, *sh, k, nullptr) : MeasureRow(s, *sh, k);
      const int32_t px = fit > 0 ? fit : (cols ? sh->cols->default_size() : sh->rows->default_size());
      s.engine->PostUser(cols ? TR("Unhide Columns") : TR("Unhide Rows"), [=](Document& d) {
        if (cols) d.SetColWidth(sheet_id, k, k, px);
        else d.SetRowHeight(sheet_id, k, k, px);
      });
    } else if (act.autofit) {
      AutoFitDims(s, sheet_id, cols, spans);
    } else {
      const int32_t px = act.resize_px;
      s.engine->PostUser(cols ? TR("Column Width") : TR("Row Height"), [=](Document& d) {
        for (const uint32_t g : group) {
          for (auto [lo, hi] : spans) {
            if (cols) d.SetColWidth(g, lo, hi, px);
            else d.SetRowHeight(g, lo, hi, px);
          }
        }
      });
    }
  }
  if (act.context_cells && !s.suppress_cell_menu) {
    // Worksheet_BeforeRightClick(Target = the selection, Cancel): the menu opens unless a handler cancels
    const std::vector<Rect> target = (s.focus_sheet == sheet_id ? s.FocusView() : s.Win(sheet_id).view).sel.areas;
    AskThenAct(s, "Worksheet_BeforeRightClick", sheet_id, &target, io::MV::Map(), [sheet_id](AppState& st) {
      if (st.focus_sheet == sheet_id) OpenCellContextMenu();
    });
  }
  s.suppress_cell_menu = false;
  if (act.context_col_header) OpenColHeaderContextMenu();
  if (act.context_row_header) OpenRowHeaderContextMenu();
  // a double-click in a PivotTable report shows the details of a value instead of editing
  // a cell with a click action (click-to-trade) works like a button: quick clicks are each a click (an order), and
  // a double-click must not open the editor, which would take the clicks after it
  bool click_action = false;
  if (act.double_click_cell) {
    const auto& sel = s.FocusView().sel;
    for (const auto& cr : s.click_ranges) click_action = click_action || (cr.left && cr.sheet == s.focus_sheet && cr.rect.Contains(sel.act_r, sel.act_c));
  }
  if (click_action) {
  } else if (act.double_click_cell) {
    // Worksheet_BeforeDoubleClick(Target = the cell, Cancel) comes first: a handler that sets Cancel keeps the cell out of
    // edit mode (and a PivotTable from showing details), as in Excel
    const auto& sel = s.FocusView().sel;
    const uint32_t r = sel.act_r, c = sel.act_c;
    Rect cell = Rect::Cell(r, c);
    if (sh) {
      if (const Rect* mg = sh->MergeAt(r, c)) cell = *mg;
    }
    const std::vector<Rect> target{cell};
    const float click_x = act.click_x;
    AskThenAct(s, "Worksheet_BeforeDoubleClick", sheet_id, &target, io::MV::Map(), [sheet_id, r, c, click_x](AppState& st) {
      const auto& now = st.FocusView().sel;
      if (st.focus_sheet != sheet_id || now.act_r != r || now.act_c != c) return;  // moved on meanwhile
      if (PivotDoubleClick(st)) return;
      StartEdit(st, false, {}, !Config().edit_directly_in_cell);
      // a double-click puts the caret on the character clicked (the grid works it out on the editor's first frame)
      if (st.edit.active && !st.edit.in_formula_bar) st.edit.click_x = click_x;
    });
  } else if (act.start_edit_f2) {
    // File > Options: with editing directly in cells off, F2 and a double-click edit in the formula bar
    StartEdit(s, false, {}, !Config().edit_directly_in_cell);
  }
  if (act.start_edit_typing) StartEdit(s, true, act.start_edit_text);
  if (act.clicked && s.format_painter) s.painter_armed = true;
  // the border pen: the grid's own drag (the selection stays), or a click Page Layout view selected the cells for
  if (act.pen_done) BorderDrawApply(s, act.pen_rect);
  else if (act.clicked && BorderDrawOn() && !act.pen_started) BorderDrawArm(s);
}

}  // namespace yc::app
