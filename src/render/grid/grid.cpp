// SPDX-License-Identifier: Apache-2.0
// grid.cpp - the grid: drawing (panes, formats, borders, merged cells, overflowing text) and input (selection, editing, scrolling)
#include "core/utf8.h"
#include "grid/grid.h"
#include "model/cell_layout.h"
#include "model/cf_icons.h"
#include "core/i18n.h"

#include "engine/error_check.h"
#include "engine/navigate.h"
#include "engine/rule_eval.h"
#include "engine/sparkline.h"
#include "fonts/cell_fonts.h"
#include "fonts/fonts.h"
#include "formula/functions.h"
#include "formula/numfmt.h"
#include "formula/parser.h"
#include "frame/frame_context.h"
#include "yc_ui_items.h"
#include "theme/theme.h"

#include <windows.h>

#include <algorithm>
#include <optional>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <memory>
#include <unordered_set>
#include <unordered_map>

namespace yc::render {

std::unordered_set<uint32_t>& CfFrozen() {
  static std::unordered_set<uint32_t> s;
  return s;
}


using ui::Dpi;
using ui::F;
using ui::RequestRedrawIn;
using ui::S;
using ui::T;
using ui::Theme;

// a table's style on one of its cells: header, totals row, banded rows / columns, first / last column; the cell's own
// fill and font color win
void ApplyTableLook(const model::Table& t, uint32_t r, uint32_t col, model::Style* s, const std::map<std::string, std::string>* store) {
  static const std::map<std::string, std::string> kNone;
  if (const model::TableStyleDef* d = model::FindTableStyle(store ? *store : kNone, t.style)) model::ApplyTableStyle(t, *d, r, col, s);
  else if (t.header && r == t.range.r0) s->bold = true;  // TableStyleNone: only the bold header
}

namespace {

constexpr float kScrollW = 17.0f;
constexpr float kBottomH = 26.0f;
constexpr float kHeaderH = 20.0f;
constexpr double kRepeatDelay = 0.40;
constexpr double kRepeatInterval = 0.05;
constexpr int kOverflowLookback = 48;  // look left for text cells that may overflow into the visible area

// reference highlight colors (the colored boxes while editing a formula in Excel, to be calibrated)
constexpr ImU32 kRefColors[] = {IM_COL32(0x41, 0x72, 0xC4, 255), IM_COL32(0xC0, 0x3B, 0x3B, 255), IM_COL32(0x7B, 0x3F, 0xA6, 255),
                                IM_COL32(0x2E, 0x8B, 0x57, 255), IM_COL32(0xD3, 0x7A, 0x00, 255), IM_COL32(0x00, 0x89, 0x9A, 255)};

ImU32 ToCol(uint32_t argb) {
  // model color 0xAARRGGBB -> ImGui ABGR (theme colors resolved first)
  argb = model::ResolveColor(argb);
  const uint32_t a = (argb >> 24) & 0xFF, r = (argb >> 16) & 0xFF, g = (argb >> 8) & 0xFF, b = argb & 0xFF;
  return IM_COL32(r, g, b, a ? a : 255);
}

struct Line {
  int64_t index;
  float pos;
  float size;
};

struct Pane {
  ImRect rect;
  float col_x = 0;  // screen x of first_col (rect.Min.x, except the T layout's left pane, right-aligned)
  int64_t first_row = 0, first_col = 0;
  int64_t row_end = 0, col_end = 0;  // exclusive
  bool scroll_rows = true, scroll_cols = true;
  std::vector<Line> rows, cols;
  bool Valid() const { return !rows.empty() && !cols.empty() && rect.GetWidth() > 0 && rect.GetHeight() > 0; }
};

void Collect(const model::DimIndex& dim, int64_t first, int64_t end, float start, float stop, double sc, std::vector<Line>& out) {
  out.clear();
  // every line from first on hidden (all 1,048,576 rows): nothing to walk through one by one every frame
  if (first >= end || dim.Offset(end) == dim.Offset(first)) return;
  double pos = start;
  for (int64_t i = first; i < end && pos < stop && out.size() < 4096; ++i) {
    const int32_t sz = dim.Size(i);
    if (sz <= 0) {
      // the hidden lines after it in one step: a million hidden rows under a report cost every frame 50 ms
      i = dim.NextVisible(i, +1, end);
      if (i < 0) break;
      --i;
      continue;
    }
    const double next = pos + sz * sc;
    const float a = static_cast<float>(std::floor(pos + 0.5));
    const float b = static_cast<float>(std::floor(next + 0.5));
    out.push_back({i, a, b - a});
    pos = next;
  }
}

int WheelLines() {
  UINT lines = 3;
  ::SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
  return lines == WHEEL_PAGESCROLL ? 20 : static_cast<int>(lines);
}

void DrawArrow(ImDrawList* dl, ImVec2 c, int dir, float s, ImU32 col) {
  const float w = s, h = s * 0.6f;
  switch (dir) {
    case 0: dl->AddTriangleFilled(ImVec2(c.x - w, c.y + h * 0.5f), ImVec2(c.x + w, c.y + h * 0.5f), ImVec2(c.x, c.y - h * 0.5f), col); break;
    case 1: dl->AddTriangleFilled(ImVec2(c.x - w, c.y - h * 0.5f), ImVec2(c.x + w, c.y - h * 0.5f), ImVec2(c.x, c.y + h * 0.5f), col); break;
    case 2: dl->AddTriangleFilled(ImVec2(c.x + h * 0.5f, c.y - w), ImVec2(c.x + h * 0.5f, c.y + w), ImVec2(c.x - h * 0.5f, c.y), col); break;
    default: dl->AddTriangleFilled(ImVec2(c.x - h * 0.5f, c.y - w), ImVec2(c.x - h * 0.5f, c.y + w), ImVec2(c.x + h * 0.5f, c.y), col); break;
  }
}

void ScrollBy(ScrollAxis& ax, const model::DimIndex& dim, int64_t lo, int64_t limit, int64_t delta) {
  int64_t target = std::clamp<int64_t>(ax.first + delta, lo, limit - 1);
  const int dir = delta >= 0 ? 1 : -1;
  int64_t vis = dim.NextVisible(target, dir, limit);
  if (vis < 0) vis = dim.NextVisible(target, -dir, limit);
  if (vis >= lo) ax.first = vis;
}

std::string ColName(int64_t c) { return core::ColumnName(static_cast<uint32_t>(c)); }

// the line `n` shown lines on from `from` in `dir` (hidden lines not counted), stopping at the last shown one before
// `lo` or the limit
int64_t ShownStep(const model::DimIndex& dim, int64_t from, int64_t n, int dir, int64_t lo, int64_t limit) {
  int64_t at = from;
  for (int64_t k = 0; k < n; ++k) {
    const int64_t nx = dim.NextVisible(at + dir, dir, limit);
    if (nx < 0 || nx < lo || nx >= limit) break;
    at = nx;
  }
  return at;
}

// how many shown lines lie from `first` to `x` (x's place on the screen), -1 when x is before `first`, cap + 1 past `cap`
int64_t ShownOffset(const model::DimIndex& dim, int64_t first, int64_t x, int64_t limit, int64_t cap) {
  if (x < first) return -1;
  int64_t k = 0, at = first;
  while (at < x) {
    const int64_t nx = dim.NextVisible(at + 1, +1, limit);
    if (nx < 0 || nx > x) break;
    at = nx;
    if (++k > cap) return cap + 1;
  }
  return k;
}

// Excel scroll bars (PLAN §8.2)
void Scrollbar(const char* id, bool vertical, const ImRect& r, ScrollAxis& ax, const model::DimIndex& dim, int64_t lo, int64_t limit, int64_t used,
               int64_t last_visible, int64_t active, float view_len, double sc, int64_t page) {
  ImDrawList* dl = ImGui::GetWindowDrawList();
  const Theme& t = T();
  ui::NoteUiItem(id, r);  // tests see the scroll bar ("##vscroll" / "##hscroll") as a person does (Options can hide it)
  dl->AddRectFilled(r.Min, r.Max, t.scroll_track);
  const float thick = vertical ? r.GetWidth() : r.GetHeight();
  const ImRect a1 = vertical ? ImRect(r.Min, ImVec2(r.Max.x, r.Min.y + thick)) : ImRect(r.Min, ImVec2(r.Min.x + thick, r.Max.y));
  const ImRect a2 = vertical ? ImRect(ImVec2(r.Min.x, r.Max.y - thick), r.Max) : ImRect(ImVec2(r.Max.x - thick, r.Min.y), r.Max);
  const ImRect track = vertical ? ImRect(ImVec2(r.Min.x, a1.Max.y), ImVec2(r.Max.x, a2.Min.y)) : ImRect(ImVec2(a1.Max.x, r.Min.y), ImVec2(a2.Min.x, r.Max.y));
  if (!ax.thumb_drag) ax.extent = std::clamp<int64_t>(std::max({used, last_visible + 1, active + 1}), 1, limit);
  const int64_t base = dim.Offset(lo);
  const int64_t content = dim.Offset(ax.extent) - base;
  const int64_t view_b = static_cast<int64_t>(view_len / sc);
  const int64_t max_top = std::max<int64_t>(0, content - view_b);
  const int64_t top = dim.Offset(ax.first) - base;
  const float track_len = vertical ? track.GetHeight() : track.GetWidth();
  const double frac_view = content > 0 ? std::min(1.0, static_cast<double>(view_b) / static_cast<double>(std::max(content, view_b))) : 1.0;
  const float thumb_len = std::min(track_len, std::max(S(16), static_cast<float>(track_len * frac_view)));
  const double frac_pos = max_top > 0 ? std::clamp(static_cast<double>(top) / static_cast<double>(max_top), 0.0, 1.0) : 0.0;
  const float thumb0 = (vertical ? track.Min.y : track.Min.x) + static_cast<float>((track_len - thumb_len) * frac_pos);
  const ImRect thumb = vertical ? ImRect(ImVec2(track.Min.x + S(3), thumb0), ImVec2(track.Max.x - S(3), thumb0 + thumb_len))
                                : ImRect(ImVec2(thumb0, track.Min.y + S(3)), ImVec2(thumb0 + thumb_len, track.Max.y - S(3)));
  const double now = ImGui::GetTime();
  auto step = [&](int part) {
    switch (part) {
      case 1: ScrollBy(ax, dim, lo, limit, -1); break;
      case 2: ScrollBy(ax, dim, lo, limit, +1); break;
      case 3: ScrollBy(ax, dim, lo, limit, -page); break;
      case 4: ScrollBy(ax, dim, lo, limit, +page); break;
      default: break;
    }
  };
  ImGui::PushID(id);
  for (int i = 0; i < 2; ++i) {
    const ImRect& ar = i == 0 ? a1 : a2;
    ImGui::SetCursorScreenPos(ar.Min);
    ImGui::PushID(i);
    ImGui::InvisibleButton("##arrow", ar.GetSize());
    const int part = i == 0 ? 1 : 2;
    if (ImGui::IsItemActivated()) {
      step(part);
      ax.repeat_part = part;
      ax.repeat_next = now + kRepeatDelay;
    }
    if (ImGui::IsItemActive() && ax.repeat_part == part) {
      if (now >= ax.repeat_next) {
        step(part);
        ax.repeat_next = now + kRepeatInterval;
      }
      RequestRedrawIn(std::max(0.0, ax.repeat_next - now));
    }
    const bool hov = ImGui::IsItemHovered();
    ImGui::PopID();
    if (hov) dl->AddRectFilled(ar.Min, ar.Max, IM_COL32(0xE0, 0xE0, 0xE0, 255));
    DrawArrow(dl, ar.GetCenter(), vertical ? (i == 0 ? 0 : 1) : (i == 0 ? 2 : 3), S(3.5f), t.scroll_arrow);
  }
  ImGui::SetCursorScreenPos(track.Min);
  ImGui::InvisibleButton("##track", ImVec2(std::max(1.0f, track.GetWidth()), std::max(1.0f, track.GetHeight())));
  const ImVec2 mouse = ImGui::GetIO().MousePos;
  const float m = vertical ? mouse.y : mouse.x;
  if (ImGui::IsItemActivated()) {
    if (vertical ? (m >= thumb.Min.y && m < thumb.Max.y) : (m >= thumb.Min.x && m < thumb.Max.x)) {
      ax.thumb_drag = true;
      ax.drag_mouse0 = m;
      ax.drag_px0 = top;
    } else {
      ax.repeat_part = m < (vertical ? thumb.Min.y : thumb.Min.x) ? 3 : 4;
      step(ax.repeat_part);
      ax.repeat_next = now + kRepeatDelay;
    }
  }
  if (ImGui::IsItemActive()) {
    if (ax.thumb_drag) {
      const float usable = std::max(1.0f, track_len - thumb_len);
      const double px = static_cast<double>(ax.drag_px0) + (m - ax.drag_mouse0) * static_cast<double>(max_top) / usable;
      const int64_t clamped = std::clamp<int64_t>(static_cast<int64_t>(px), 0, max_top);
      ax.first = std::clamp<int64_t>(dim.IndexAt(clamped + base), lo, limit - 1);
      char tip[64];
      if (vertical) std::snprintf(tip, sizeof(tip), TR("Row: %lld"), static_cast<long long>(ax.first + 1));
      else std::snprintf(tip, sizeof(tip), TR("Column: %s"), ColName(ax.first).c_str());
      ImGui::SetNextWindowPos(vertical ? ImVec2(r.Min.x - S(8), mouse.y) : ImVec2(mouse.x, r.Min.y - S(8)), ImGuiCond_Always,
                              vertical ? ImVec2(1.0f, 0.5f) : ImVec2(0.5f, 1.0f));
      ImGui::BeginTooltip();
      ImGui::TextUnformatted(tip);
      ImGui::EndTooltip();
    } else if (ax.repeat_part == 3 || ax.repeat_part == 4) {
      const bool reached = ax.repeat_part == 3 ? m >= (vertical ? thumb.Min.y : thumb.Min.x) : m <= (vertical ? thumb.Max.y : thumb.Max.x);
      if (!reached && now >= ax.repeat_next) {
        step(ax.repeat_part);
        ax.repeat_next = now + kRepeatInterval;
      }
      RequestRedrawIn(std::max(0.0, ax.repeat_next - now));
    }
  } else {
    ax.thumb_drag = false;
    if (ax.repeat_part >= 3) ax.repeat_part = 0;
  }
  if (!ImGui::IsAnyItemActive()) ax.repeat_part = 0;
  const bool thumb_hover = ImGui::IsItemHovered() && thumb.Contains(mouse);
  ImGui::PopID();
  dl->AddRectFilled(thumb.Min, thumb.Max, ax.thumb_drag ? t.scroll_thumb_active : (thumb_hover ? t.scroll_thumb_hover : t.scroll_thumb), S(4));
}

// ---- Number format cache (by numfmt string id; rebuilt when the style table changes) ----
struct FmtCache {
  const void* owner = nullptr;
  std::vector<std::shared_ptr<const formula::NumberFormat>> by_id;
};
FmtCache g_fmt;

const formula::NumberFormat& FormatFor(const model::StyleTable& table, uint32_t numfmt) {
  const void* owner = &table;
  if (g_fmt.owner != owner) {
    g_fmt.owner = owner;
    g_fmt.by_id.clear();
  }
  // an id the table doesn't hold shows General, never grows the cache to it: a style a paste had read from past its
  // copy's end held one of a billion, and each frame grew the cache to it and cleared it again (basics seq698902)
  if (numfmt >= table.StrCount()) numfmt = 0;
  if (numfmt >= g_fmt.by_id.size()) g_fmt.by_id.resize(numfmt + 1);
  auto& p = g_fmt.by_id[numfmt];
  if (!p) p = formula::CompileFormat(numfmt ? table.Str(numfmt) : std::string("General"));
  return *p;
}

std::vector<Line> g_rows_tmp, g_cols_tmp;

// drawing context of one frame
struct Ctx {
  const engine::Snapshot& snap;
  const model::Sheet& sheet;
  const model::StyleTable& styles;
  GridView& view;
  const GridOptions& opt;
  ImDrawList* dl;
  double sc;
  float zoom;
  float pad;
  GridStats& stats;
  std::vector<Rect> merges;  // merged areas intersecting the visible area
  // conditional formatting: per-cell results cached for the frame (shared by the fill and text passes)
  engine::CondFormatEval* cf = nullptr;
  struct CfCell {
    bool has = false;
    engine::CfVisual vis;
    model::Style style;
  };
  std::unordered_map<uint64_t, CfCell> cf_cells;
  std::unordered_map<uint64_t, model::Style> preview_cells;  // styles with the live preview applied (this frame)
};

bool InPreview(const Ctx& c, uint32_t r, uint32_t col) {
  if (c.opt.preview_table && c.opt.preview_table->range.Contains(r, col)) return true;  // a table style under the mouse
  if (!c.opt.preview_style || !c.opt.preview_areas) return false;
  for (const Rect& a : *c.opt.preview_areas) {
    if (a.Contains(r, col)) return true;
  }
  return false;
}

// the cell's own style, or the live-preview version of it
// a sparkline in cell box b: line, column or win / loss of the values (NaN = a gap)
void DrawSparkline(ImDrawList* dl, const ImRect& cell, const model::SparklineGroup& g, const std::vector<double>& v, float scale, double lo_fix = NAN,
                   double hi_fix = NAN, const std::vector<double>* xfrac = nullptr) {
  if (v.empty()) return;
  const float pad = std::max(2.0f, 2.0f * scale);
  const ImRect b(ImVec2(cell.Min.x + pad, cell.Min.y + pad), ImVec2(cell.Max.x - pad, cell.Max.y - pad));
  if (b.GetWidth() < 4 || b.GetHeight() < 3) return;
  double lo = 1e300, hi = -1e300;
  size_t ifirst = SIZE_MAX, ilast = 0;
  for (size_t i = 0; i < v.size(); ++i) {
    if (std::isnan(v[i])) continue;
    lo = std::min(lo, v[i]);
    hi = std::max(hi, v[i]);
    if (ifirst == SIZE_MAX) ifirst = i;
    ilast = i;
  }
  if (ifirst == SIZE_MAX) return;
  const size_t n = v.size();
  // the high / low points are the data's; the scale may be the group's or custom (Axis > Vertical Axis options)
  const double dlo = lo, dhi = hi;
  if (!std::isnan(lo_fix)) lo = lo_fix;
  if (!std::isnan(hi_fix)) hi = hi_fix;
  const bool dated = xfrac && xfrac->size() == n;
  auto xat = [&](size_t i) {
    if (dated && !std::isnan((*xfrac)[i])) return b.Min.x + b.GetWidth() * static_cast<float>((*xfrac)[i]);
    return b.Min.x + b.GetWidth() * (static_cast<float>(i) + 0.5f) / static_cast<float>(n);  // in the middle of its slot, as a column
  };
  auto special = [&](size_t i, uint32_t* col) {
    if (g.high && v[i] == dhi) return *col = g.high_color, true;  // (every point as high)
    if (g.low && v[i] == dlo) return *col = g.low_color, true;
    if (g.first && i == ifirst) return *col = g.first_color, true;
    if (g.last && i == ilast) return *col = g.last_color, true;
    if (g.negative && v[i] < 0) return *col = g.negative_color, true;
    return false;
  };
  if (g.type == 0) {
    const double span = hi > lo ? hi - lo : 1.0;
    auto pt = [&](size_t i) {
      const float x = xat(i);
      const float y = hi > lo ? b.Max.y - static_cast<float>((std::clamp(v[i], lo, hi) - lo) / span) * b.GetHeight() : b.GetCenter().y;
      return ImVec2(x, y);
    };
    const float w = std::max(1.0f, g.line_weight * 4.0f / 3.0f * scale);
    if (g.axis && lo < 0 && hi > 0) {
      const float y0 = b.Max.y - static_cast<float>((0 - lo) / span) * b.GetHeight();
      dl->AddLine(ImVec2(b.Min.x, y0), ImVec2(b.Max.x, y0), ToCol(g.axis_color), 1.0f);
    }
    for (size_t i = 1; i < n; ++i) {
      if (std::isnan(v[i - 1]) || std::isnan(v[i])) continue;
      dl->AddLine(pt(i - 1), pt(i), ToCol(g.color), w);
    }
    // diamonds that grow with the line (Excel 16's PDF)
    const float r = std::max(2.0f, (0.6f + g.line_weight) * 4.0f / 3.0f * scale);
    for (size_t i = 0; i < n; ++i) {
      if (std::isnan(v[i])) continue;
      uint32_t col = g.marker_color;
      if (!special(i, &col) && !g.markers) continue;
      const ImVec2 q = pt(i);
      dl->AddQuadFilled(ImVec2(q.x, q.y - r), ImVec2(q.x + r, q.y), ImVec2(q.x, q.y + r), ImVec2(q.x - r, q.y), ToCol(col));
    }
    return;
  }
  // column / win-loss: bars from the zero line
  const float slot = b.GetWidth() / static_cast<float>(n), bw = std::max(1.0f, slot * 0.75f);
  double top = 0, bottom = 0;
  engine::SparklineColumnAxis(g.type == 2, lo, hi, !std::isnan(lo_fix), !std::isnan(hi_fix), &bottom, &top);
  const double span = top > bottom ? top - bottom : 1.0;
  const float y0 = b.Min.y + static_cast<float>((top - std::clamp(0.0, bottom, top)) / span) * b.GetHeight();
  for (size_t i = 0; i < n; ++i) {
    if (std::isnan(v[i])) continue;
    const double x = g.type == 2 ? (v[i] > 0 ? 1.0 : v[i] < 0 ? -1.0 : 0.0) : v[i];
    if (x == 0 && g.type == 2) continue;
    const float y = b.Min.y + static_cast<float>((top - x) / span) * b.GetHeight();
    uint32_t col = v[i] < 0 && g.type == 2 ? g.negative_color : g.color;
    special(i, &col);
    const float x0 = dated && !std::isnan((*xfrac)[i]) ? b.Min.x + (b.GetWidth() - bw) * static_cast<float>((*xfrac)[i]) : b.Min.x + slot * static_cast<float>(i) + (slot - bw) * 0.5f;
    // (the value at the base is a sliver, above it when the base is the bottom)
    float q0 = std::clamp(std::min(y, y0), b.Min.y, b.Max.y), q1 = std::clamp(std::max(y, y0), b.Min.y, b.Max.y);
    if (q1 - q0 < 1.0f) q0 = std::min(q0, b.Max.y - 1.0f), q1 = q0 + 1.0f;
    dl->AddRectFilled(ImVec2(x0, q0), ImVec2(x0 + bw, q1), ToCol(col));
  }
  if (g.axis) dl->AddLine(ImVec2(b.Min.x, y0), ImVec2(b.Max.x, y0), ToCol(g.axis_color), 1.0f);
}

const model::Style& BaseStyle(Ctx& c, uint32_t r, uint32_t col) {
  const model::Style& own = c.styles.Get(c.sheet.GetStyle(r, col));
  const model::Table* table = nullptr;
  if (!c.sheet.tables->empty()) {
    for (const auto& t : *c.sheet.tables) {
      if (t.range.Contains(r, col)) table = &t;
    }
  }
  if (!table && !InPreview(c, r, col)) return own;
  const uint64_t key = (static_cast<uint64_t>(r) << 14) | col;
  auto it = c.preview_cells.find(key);
  if (it == c.preview_cells.end()) {
    model::Style s = own;
    // a table style previewed (Format as Table's gallery): its look on its range, instead of the table's own style
    const bool table_preview = c.opt.preview_table && c.opt.preview_table->range.Contains(r, col);
    if (table_preview) ApplyTableLook(*c.opt.preview_table, r, col, &s, &*c.snap.wb.store);
    else if (table) ApplyTableLook(*table, r, col, &s, &*c.snap.wb.store);
    if (c.opt.preview_style && !table_preview && InPreview(c, r, col)) c.opt.preview_style(s);
    it = c.preview_cells.emplace(key, std::move(s)).first;
  }
  return it->second;
}

// effective style (with conditional formatting); vis returns the conditional-format result (nullptr when none)
// an icon of a conditional-format icon set in box b (index 0 = the lowest icon of the set)
void DrawCfIcon(ImDrawList* dl, const ImRect& b, int style, int index) {
  const ImVec2 c = b.GetCenter();
  const float s = std::min(b.GetWidth(), b.GetHeight()) * 0.5f;
  std::vector<ImVec2> pts;
  for (const model::IconPart& p : model::CfIconParts(style, index)) {
    pts.clear();
    for (const auto& [x, y] : p.points) pts.emplace_back(c.x + x * s, c.y + y * s);
    if (p.convex) dl->AddConvexPolyFilled(pts.data(), static_cast<int>(pts.size()), ToCol(p.color));
    else dl->AddConcavePolyFilled(pts.data(), static_cast<int>(pts.size()), ToCol(p.color));
  }
}

const model::Style& StyleAt(Ctx& c, uint32_t r, uint32_t col, const engine::CfVisual** vis = nullptr) {
  const model::Style& base = BaseStyle(c, r, col);
  if (vis) *vis = nullptr;
  if (!c.cf) return base;
  const uint64_t key = (static_cast<uint64_t>(r) << 14) | col;
  auto it = c.cf_cells.find(key);
  if (it == c.cf_cells.end()) {
    Ctx::CfCell e;
    e.has = c.cf->Eval(r, col, &e.vis);
    if (e.has) {
      e.style = base;
      if (e.vis.has_fill) e.style.fill_color = e.vis.fill;
      if (e.vis.has_font) e.style.font_color = e.vis.font;
      if (e.vis.bold >= 0) e.style.bold = e.vis.bold != 0;
      if (e.vis.italic >= 0) e.style.italic = e.vis.italic != 0;
      if (e.vis.strike >= 0) e.style.strike = e.vis.strike != 0;
      // the rule's Format...: number format (interned by the engine), underline, pattern, lines
      if (!e.vis.numfmt.empty()) e.style.numfmt = e.vis.numfmt == "General" ? 0 : c.styles.FindString(e.vis.numfmt);
      if (e.vis.underline >= 0) e.style.underline = static_cast<model::Underline>(e.vis.underline);
      if (e.vis.pattern >= 0) {
        e.style.pattern = static_cast<model::FillPattern>(e.vis.pattern);
        e.style.pattern_color = e.vis.pattern_color;
        e.style.gradient = model::FillGradient::None;
      }
      static const int kSide[4] = {model::kLeft, model::kTop, model::kRight, model::kBottom};
      for (int k = 0; k < 4; ++k) {
        if (e.vis.side_style[k]) e.style.border[kSide[k]] = model::BorderSide{static_cast<model::LineStyle>(e.vis.side_style[k]), e.vis.side_color[k]};
      }
    }
    it = c.cf_cells.emplace(key, std::move(e)).first;
  }
  if (!it->second.has) return base;
  if (vis) *vis = &it->second.vis;
  return it->second.style;
}

// one conditional-format evaluator per sheet and snapshot version (statistics are computed once)
// the evaluator with a previewed rule on top of the sheet's (built again when the rule or the snapshot changes)
engine::CondFormatEval* CfPreviewFor(const engine::Snapshot& snap, const model::Sheet& sheet, const model::CfRule& rule) {
  static uint64_t version = ~0ull;
  static uint32_t sheet_id = ~0u;
  static model::CfRule last;
  static std::unique_ptr<engine::CondFormatEval> eval;
  if (!eval || version != snap.version || sheet_id != sheet.id || !(last == rule)) {
    version = snap.version;
    sheet_id = sheet.id;
    last = rule;
    model::Workbook wb = snap.wb;
    for (auto& sh : wb.sheets) {
      if (sh->id != sheet.id) continue;
      auto& rules = sh.mut().cond_formats.mut();
      for (auto& x : rules) ++x.priority;
      model::CfRule r = rule;
      r.priority = 0;
      rules.insert(rules.begin(), r);
    }
    eval = std::make_unique<engine::CondFormatEval>(std::move(wb), sheet.id);
  }
  return eval.get();
}

engine::CondFormatEval* CfFor(const engine::Snapshot& snap, const model::Sheet& sheet) {
  if (sheet.cond_formats->empty()) return nullptr;
  static std::unordered_map<uint32_t, std::pair<uint64_t, std::unique_ptr<engine::CondFormatEval>>> cache;
  auto& e = cache[sheet.id];
  // Worksheet.EnableFormatConditionsCalculation = False: the formats stay as they were last evaluated
  if (e.second && CfFrozen().count(sheet.id)) return e.second.get();
  if (!e.second || e.first != snap.version) {
    auto next = std::make_unique<engine::CondFormatEval>(snap.wb, sheet.id);
    if (e.second) next->KeepStatsFrom(*e.second);  // large ranges: their statistics a moment longer (see there)
    e.first = snap.version;
    e.second = std::move(next);
  }
  return e.second.get();
}

float FontPxFor(const Ctx& c, const model::Style& st) {
  const float pt = std::clamp(c.styles.FontSize(st), 1.0f, 409.0f);  // (whatever a file or a request holds)
  return std::max(1.0f, pt * (96.0f / 72.0f) * Dpi() * c.zoom);  // (3 pt at 10% rounds to no size at all, which ImGui refuses)
}

ImFont* FontFor(const Ctx& c, const model::Style& st) { return ui::CellFont(c.styles.FontName(st), st.bold, st.italic); }

// the fonts inside a cell's text, while they still match its value
const model::RichText* RichFor(const Ctx& c, uint32_t r, uint32_t col, const core::Value& v) {
  if (c.sheet.rich->empty() || !v.IsString()) return nullptr;
  auto it = c.sheet.rich->find((uint64_t{r} << 16) | col);
  return it != c.sheet.rich->end() && it->second.text == v.str() ? &it->second : nullptr;
}

const Rect* MergeContaining(const Ctx& c, uint32_t r, uint32_t col) {
  for (const Rect& m : c.merges) {
    if (m.Contains(r, col)) return &m;
  }
  return nullptr;
}

// coordinates: screen y of row r in the pane (may be outside the visible range)
float RowY(const Ctx& c, const Pane& p, int64_t r) {
  return p.rect.Min.y + static_cast<float>(static_cast<double>(c.sheet.rows->Offset(r) - c.sheet.rows->Offset(p.first_row)) * c.sc);
}
float ColX(const Ctx& c, const Pane& p, int64_t col) {
  return p.col_x + static_cast<float>(static_cast<double>(c.sheet.cols->Offset(col) - c.sheet.cols->Offset(p.first_col)) * c.sc);
}

// The dashes of a dashed line that starts at `a` are drawn from DashesStart to DashesEnd along it: those on screen. A
// line a million pixels long (the border of a row that a long text made that tall) was drawn dash by dash with every
// frame, the ones nobody sees too: hundreds of megabytes of rectangles.
float DashesStart(const ImDrawList* dl, bool horizontal, ImVec2 a, float first, float period) {
  const float before = (horizontal ? dl->GetClipRectMin().x - a.x : dl->GetClipRectMin().y - a.y) - first;
  return before > period ? first + std::floor(before / period) * period : first;
}
float DashesEnd(const ImDrawList* dl, bool horizontal, ImVec2 a, float len) {
  return std::min(len, horizontal ? dl->GetClipRectMax().x - a.x : dl->GetClipRectMax().y - a.y);
}

void DrawBorderLine(ImDrawList* dl, model::LineStyle ls, ImU32 col, ImVec2 a, ImVec2 b, bool horizontal, float s) {
  using model::LineStyle;
  auto rect = [&](float off0, float off1) {
    if (horizontal) dl->AddRectFilled(ImVec2(a.x, a.y + off0), ImVec2(b.x, a.y + off1), col);
    else dl->AddRectFilled(ImVec2(a.x + off0, a.y), ImVec2(a.x + off1, b.y), col);
  };
  auto dashed = [&](float dash, float gap, float w0, float w1) {
    const float len = horizontal ? b.x - a.x : b.y - a.y;
    const float end = DashesEnd(dl, horizontal, a, len);
    for (float t = DashesStart(dl, horizontal, a, 0.0f, dash + gap); t < end; t += dash + gap) {
      const float e = std::min(len, t + dash);
      if (horizontal) dl->AddRectFilled(ImVec2(a.x + t, a.y + w0), ImVec2(a.x + e, a.y + w1), col);
      else dl->AddRectFilled(ImVec2(a.x + w0, a.y + t), ImVec2(a.x + w1, a.y + e), col);
    }
  };
  const float one = std::max(1.0f, std::floor(s));
  // a dash of nine and one or two dots of three, three apart (Excel's dash-dot and dash-dot-dot)
  auto dash_dots = [&](int dots, float w0, float w1) {
    const float len = horizontal ? b.x - a.x : b.y - a.y;
    auto seg = [&](float t, float n) {
      if (t >= len) return;
      const float e = std::min(len, t + n);
      if (horizontal) dl->AddRectFilled(ImVec2(a.x + t, a.y + w0), ImVec2(a.x + e, a.y + w1), col);
      else dl->AddRectFilled(ImVec2(a.x + w0, a.y + t), ImVec2(a.x + w1, a.y + e), col);
    };
    const float period = (12.0f + 6.0f * static_cast<float>(dots)) * one, end = DashesEnd(dl, horizontal, a, len);
    for (float t = DashesStart(dl, horizontal, a, 0.0f, period); t < end; t += period) {
      seg(t, 9 * one);
      for (int k = 0; k < dots; ++k) seg(t + (12.0f + 6.0f * static_cast<float>(k)) * one, 3 * one);
    }
  };
  switch (ls) {
    case LineStyle::None: break;
    case LineStyle::Thin: rect(0, one); break;
    case LineStyle::Hair: dashed(1, 1, 0, 1); break;
    case LineStyle::Dotted: dashed(one, one * 2, 0, one); break;
    case LineStyle::Dashed: dashed(3 * one, one, 0, one); break;
    case LineStyle::DashDot: dash_dots(1, 0, one); break;
    case LineStyle::DashDotDot: dash_dots(2, 0, one); break;
    case LineStyle::Medium: rect(-one, one); break;
    case LineStyle::MediumDashed: dashed(9 * one, 3 * one, -one, one); break;
    case LineStyle::MediumDashDot:
    case LineStyle::SlantDashDot: dash_dots(1, -one, one); break;
    case LineStyle::MediumDashDotDot: dash_dots(2, -one, one); break;
    case LineStyle::Thick: rect(-one, 2 * one); break;
    case LineStyle::Double:
      rect(-one, 0);
      rect(one, 2 * one);
      break;
  }
}

// the four edges and diagonal borders of a cell; x0..x1, y0..y1 is the cell's screen area (right and bottom edges are gridline positions)
void DrawCellBorders(const Ctx& c, const model::Style& st, float x0, float y0, float x1, float y1, bool top, bool left, bool bottom, bool right) {
  using model::BorderEdge;
  const float s = Dpi() * c.zoom;
  auto col = [&](const model::BorderSide& b) { return b.color ? ToCol(b.color) : IM_COL32(0, 0, 0, 255); };
  const auto& B = st.border;
  if (top && B[model::kTop].style != model::LineStyle::None) DrawBorderLine(c.dl, B[model::kTop].style, col(B[model::kTop]), ImVec2(x0 - 1, y0 - 1), ImVec2(x1, y0 - 1), true, s);
  if (bottom && B[model::kBottom].style != model::LineStyle::None) DrawBorderLine(c.dl, B[model::kBottom].style, col(B[model::kBottom]), ImVec2(x0 - 1, y1 - 1), ImVec2(x1, y1 - 1), true, s);
  if (left && B[model::kLeft].style != model::LineStyle::None) DrawBorderLine(c.dl, B[model::kLeft].style, col(B[model::kLeft]), ImVec2(x0 - 1, y0 - 1), ImVec2(x0 - 1, y1), false, s);
  if (right && B[model::kRight].style != model::LineStyle::None) DrawBorderLine(c.dl, B[model::kRight].style, col(B[model::kRight]), ImVec2(x1 - 1, y0 - 1), ImVec2(x1 - 1, y1), false, s);
  auto weight = [&](const model::BorderSide& b) {
    using model::LineStyle;
    const bool medium = b.style == LineStyle::Medium || b.style == LineStyle::MediumDashed || b.style == LineStyle::MediumDashDot || b.style == LineStyle::MediumDashDotDot || b.style == LineStyle::SlantDashDot;
    return std::max(1.0f, s) * (b.style == LineStyle::Thick ? 3.0f : medium ? 2.0f : 1.0f);
  };
  if (B[model::kDiagDown].style != model::LineStyle::None) c.dl->AddLine(ImVec2(x0, y0), ImVec2(x1 - 1, y1 - 1), col(B[model::kDiagDown]), weight(B[model::kDiagDown]));
  if (B[model::kDiagUp].style != model::LineStyle::None) c.dl->AddLine(ImVec2(x0, y1 - 1), ImVec2(x1 - 1, y0), col(B[model::kDiagUp]), weight(B[model::kDiagUp]));
}

ImU32 Blend(ImU32 a, ImU32 b, float f) {
  auto ch = [&](int sh) {
    const float x = static_cast<float>((a >> sh) & 0xFF), y = static_cast<float>((b >> sh) & 0xFF);
    return static_cast<ImU32>(x + (y - x) * f + 0.5f) << sh;
  };
  return ch(0) | ch(8) | ch(16) | (0xFFu << 24);
}

}  // namespace

// a view keeps its zoom while another shows, and Page Break Preview opens at 60%, Page Layout at 100% (Excel 16, measured
// 2026-12-12; finder f19-4 shared Normal view's zoom)
void SetPageView(GridView& v, int mode) {
  mode = std::clamp(mode, 0, 2);
  if (mode == v.page_view) return;
  v.zoom_by_view[std::clamp(v.page_view, 0, 2)] = v.zoom;
  static const float kFirst[3] = {1.0f, 0.6f, 1.0f};
  v.zoom = v.zoom_by_view[mode] > 0 ? v.zoom_by_view[mode] : kFirst[mode];
  v.page_view = mode;
}

const char* CursorName(int cursor) {
  switch (cursor) {
    case kCursorCell: return "cell";
    case kCursorFill: return "fill";
    case kCursorColHeader: return "column_header";
    case kCursorRowHeader: return "row_header";
    case kCursorColUnhide: return "column_unhide";
    case kCursorRowUnhide: return "row_unhide";
    case kCursorPencil: return "pencil";
    case kCursorEraser: return "eraser";
    case kCursorCross: return "cross";
    case ImGuiMouseCursor_None: return "none";
    case ImGuiMouseCursor_Arrow: return "arrow";
    case ImGuiMouseCursor_TextInput: return "text";
    case ImGuiMouseCursor_ResizeAll: return "move";
    case ImGuiMouseCursor_ResizeEW: return "resize_ew";
    case ImGuiMouseCursor_ResizeNS: return "resize_ns";
    case ImGuiMouseCursor_ResizeNESW: return "resize_nesw";
    case ImGuiMouseCursor_ResizeNWSE: return "resize_nwse";
    case ImGuiMouseCursor_Hand: return "hand";
    case ImGuiMouseCursor_NotAllowed: return "not_allowed";
    default: return "other";
  }
}

int& LastFrameCursor() {
  static int c = ImGuiMouseCursor_Arrow;
  return c;
}

// Excel's cursors on their 32 x 32 grid (measured from Excel's own cursor resources: the fill handle's thin cross,
// the header arrows, the resize arrows), each pixel '#' the shape, 'o' its 1 px outline, '.' clear
std::vector<std::string> CursorDesign(int cursor, int* hot_x, int* hot_y) {
  std::vector<std::string> g(32, std::string(32, '.'));
  auto fill = [&](int x, int y) {
    if (x >= 0 && y >= 0 && x < 32 && y < 32) g[static_cast<size_t>(y)][static_cast<size_t>(x)] = '#';
  };
  int hx = 15, hy = 15;
  switch (cursor) {
    case kCursorCell:  // the white cross over cells: 3 px arms, 15 px across (17 with the outline)
      for (int d = -7; d <= 7; ++d)
        for (int w = -1; w <= 1; ++w) fill(15 + d, 15 + w), fill(15 + w, 15 + d);
      break;
    case kCursorFill:  // the fill handle's thin black cross: 1 px, 11 px across
      for (int d = -5; d <= 5; ++d) fill(15 + d, 15), fill(15, 15 + d);
      break;
    case kCursorColHeader: {  // a black arrow pointing down: a 3 px stem, a head 7 px wide, its tip the hotspot
      for (int y = 11; y <= 17; ++y)
        for (int x = 13; x <= 15; ++x) fill(x, y);
      const int half[4] = {3, 2, 1, 0};
      for (int k = 0; k < 4; ++k)
        for (int x = 14 - half[k]; x <= 14 + half[k]; ++x) fill(x, 17 + k);
      hx = 14, hy = 20;
      break;
    }
    case kCursorRowHeader: {  // pointing right
      for (int x = 11; x <= 17; ++x)
        for (int y = 16; y <= 18; ++y) fill(x, y);
      const int half[4] = {3, 2, 1, 0};
      for (int k = 0; k < 4; ++k)
        for (int y = 17 - half[k]; y <= 17 + half[k]; ++y) fill(17 + k, y);
      hx = 21, hy = 17;
      break;
    }
    case kCursorColUnhide:
    case kCursorRowUnhide: {  // two bars with an arrow out of each side (Excel's resize arrows, 19 px across)
      const bool cols = cursor == kCursorColUnhide;
      auto f = [&](int a, int b) { cols ? fill(a, b) : fill(b, a); };  // a along the arrows, b across
      for (int b = 8; b <= 22; ++b) f(14, b), f(17, b);
      for (int a = 8; a <= 13; ++a) f(a, 15);
      for (int a = 18; a <= 23; ++a) f(a, 15);
      for (int k = 1; k <= 3; ++k)
        for (int b = 15 - k; b <= 15 + k; ++b) f(8 + k, b), f(23 - k, b);
      break;
    }
    case kCursorPencil: {  // a pencil leaning right, its tip at the lower left (the hotspot)
      for (int t = 0; t <= 17; ++t) {
        const int x = 6 + t, y = 25 - t;
        const int w = t < 2 ? 0 : t < 4 ? 1 : 2;  // the tip narrows to a point
        for (int k = -w; k <= w; ++k) fill(x + (k > 0 ? k : 0), y + (k < 0 ? k : 0)), fill(x + k, y);
      }
      hx = 6, hy = 25;
      break;
    }
    case kCursorEraser: {  // an eraser block leaning right, its lower left corner the hotspot
      for (int t = 0; t <= 11; ++t)
        for (int k = 0; k <= 5; ++k) fill(8 + t + k, 24 - t + k - 5), fill(8 + t + k, 24 - t + k - 4);
      hx = 8, hy = 24;
      break;
    }
    case kCursorCross:  // Windows' drawing cross (IDC_CROSS): 1 px, 19 px across
      for (int d = -9; d <= 9; ++d) fill(15 + d, 15), fill(15, 15 + d);
      break;
    default: break;
  }
  // the outline: every clear pixel next to the shape
  std::vector<std::string> out = g;
  for (int y = 0; y < 32; ++y)
    for (int x = 0; x < 32; ++x) {
      if (g[static_cast<size_t>(y)][static_cast<size_t>(x)] != '.') continue;
      bool edge = false;
      for (int ky = -1; ky <= 1 && !edge; ++ky)
        for (int kx = -1; kx <= 1 && !edge; ++kx) {
          const int xx = x + kx, yy = y + ky;
          edge = xx >= 0 && yy >= 0 && xx < 32 && yy < 32 && g[static_cast<size_t>(yy)][static_cast<size_t>(xx)] == '#';
        }
      if (edge) out[static_cast<size_t>(y)][static_cast<size_t>(x)] = 'o';
    }
  if (hot_x) *hot_x = hx;
  if (hot_y) *hot_y = hy;
  return out;
}

void* NativeCursor(int cursor) {
  if (cursor < kCursorCell || cursor > kCursorCross) return nullptr;
  static HCURSOR made[kCursorCross - kCursorCell + 1] = {};
  HCURSOR& h = made[cursor - kCursorCell];
  if (h) return h;
  // Excel's 32 x 32 design, scaled to the system cursor size (48 at 150%) as Windows scales Excel's own cursors
  int design_hx = 15, design_hy = 15;
  const std::vector<std::string> design = CursorDesign(cursor, &design_hx, &design_hy);
  const int n = std::max(32, ::GetSystemMetrics(SM_CXCURSOR));
  const float u = 32.0f / static_cast<float>(n);
  const bool white_fill = cursor == kCursorCell;
  auto at = [&](int x, int y) {
    const int dx = std::min(31, static_cast<int>((x + 0.5f) * u)), dy = std::min(31, static_cast<int>((y + 0.5f) * u));
    return design[static_cast<size_t>(dy)][static_cast<size_t>(dx)];
  };
  BITMAPV5HEADER bi{};
  bi.bV5Size = sizeof(bi);
  bi.bV5Width = n;
  bi.bV5Height = -n;
  bi.bV5Planes = 1;
  bi.bV5BitCount = 32;
  bi.bV5Compression = BI_BITFIELDS;
  bi.bV5RedMask = 0x00FF0000;
  bi.bV5GreenMask = 0x0000FF00;
  bi.bV5BlueMask = 0x000000FF;
  bi.bV5AlphaMask = 0xFF000000;
  void* bits = nullptr;
  HDC dc = ::GetDC(nullptr);
  HBITMAP color = ::CreateDIBSection(dc, reinterpret_cast<BITMAPINFO*>(&bi), DIB_RGB_COLORS, &bits, nullptr, 0);
  ::ReleaseDC(nullptr, dc);
  if (!color || !bits) return nullptr;
  auto* px = static_cast<uint32_t*>(bits);
  for (int y = 0; y < n; ++y) {
    for (int x = 0; x < n; ++x) {
      const char c = at(x, y);
      uint32_t v = 0;
      if (c == '#') v = white_fill ? 0xFFFFFFFFu : 0xFF000000u;
      else if (c == 'o') v = white_fill ? 0xFF000000u : 0xFFFFFFFFu;
      px[static_cast<size_t>(y) * n + x] = v;
    }
  }
  std::vector<uint8_t> zeros(static_cast<size_t>((n + 15) / 16) * 2 * n, 0);
  HBITMAP mask = ::CreateBitmap(n, n, 1, 1, zeros.data());
  ICONINFO ii{};
  ii.fIcon = FALSE;
  ii.xHotspot = static_cast<DWORD>((design_hx + 0.5f) / u);  // the design's hotspot pixel (an arrow's tip), scaled
  ii.yHotspot = static_cast<DWORD>((design_hy + 0.5f) / u);
  ii.hbmMask = mask;
  ii.hbmColor = color;
  h = reinterpret_cast<HCURSOR>(::CreateIconIndirect(&ii));
  ::DeleteObject(mask);
  ::DeleteObject(color);
  return h;
}

// cell fill: solid, one of Excel's patterns (in the pattern color over the fill color) or a two-color gradient
void DrawCellFill(ImDrawList* dl, const ImRect& r, const model::Style& st, float scale, ImU32 background) {
  using model::FillGradient;
  using model::FillPattern;
  const ImU32 c1 = (st.fill_color >> 24) ? ToCol(st.fill_color) : background;
  if (st.gradient != FillGradient::None) {
    const ImU32 c2 = (st.gradient_color2 >> 24) ? ToCol(st.gradient_color2) : IM_COL32_WHITE;
    if (st.gradient == FillGradient::FromCenter) {
      const ImVec2 c = r.GetCenter();
      const ImVec2 pts[4] = {r.Min, ImVec2(r.Max.x, r.Min.y), r.Max, ImVec2(r.Min.x, r.Max.y)};
      const ImVec2 uv = dl->_Data->TexUvWhitePixel;
      dl->PrimReserve(12, 12);
      for (int i = 0; i < 4; ++i) {
        const auto idx = static_cast<ImDrawIdx>(dl->_VtxCurrentIdx);
        dl->PrimWriteVtx(c, uv, c1);
        dl->PrimWriteVtx(pts[i], uv, c2);
        dl->PrimWriteVtx(pts[(i + 1) % 4], uv, c2);
        dl->PrimWriteIdx(idx);
        dl->PrimWriteIdx(static_cast<ImDrawIdx>(idx + 1));
        dl->PrimWriteIdx(static_cast<ImDrawIdx>(idx + 2));
      }
      return;
    }
    if (st.gradient == FillGradient::FromCorner) {
      // bands around the corner: the first color in the corner, the second at the far sides
      const int corner = std::clamp<int>(st.gradient_angle, 0, 3);
      const bool right = corner == 1 || corner == 3, bottom = corner >= 2;
      const int steps = 24;
      for (int i = 0; i < steps; ++i) {
        const float f = 1.0f - static_cast<float>(i) / steps;
        const float w = r.GetWidth() * f, h = r.GetHeight() * f;
        const ImVec2 a0(right ? r.Max.x - w : r.Min.x, bottom ? r.Max.y - h : r.Min.y);
        dl->AddRectFilled(a0, ImVec2(a0.x + w, a0.y + h), Blend(c1, c2, f));
      }
      return;
    }
    const int a = ((st.gradient_angle % 360) + 360) % 360;
    const ImU32 mid = Blend(c1, c2, 0.5f);
    ImU32 tl = c1, tr = c2, br = c2, bl = c1;  // 0: left to right
    switch (a) {
      case 90: tl = tr = c1, bl = br = c2; break;
      case 180: tl = bl = c2, tr = br = c1; break;
      case 270: tl = tr = c2, bl = br = c1; break;
      case 45: tl = c1, br = c2, tr = bl = mid; break;
      case 135: tr = c1, bl = c2, tl = br = mid; break;
      case 225: br = c1, tl = c2, tr = bl = mid; break;
      case 315: bl = c1, tr = c2, tl = br = mid; break;
      default: break;
    }
    dl->AddRectFilledMultiColor(r.Min, r.Max, tl, tr, br, bl);
    return;
  }
  const ImU32 pc = (st.pattern_color >> 24) ? ToCol(st.pattern_color) : IM_COL32(0, 0, 0, 255);
  // dotted grays look like an even mix of the two colors at screen resolution
  float gray = 0;
  switch (st.pattern) {
    case FillPattern::Gray75: gray = 0.75f; break;
    case FillPattern::Gray50: gray = 0.5f; break;
    case FillPattern::Gray25: gray = 0.25f; break;
    case FillPattern::Gray125: gray = 0.125f; break;
    case FillPattern::Gray0625: gray = 0.0625f; break;
    case FillPattern::SemiGray75: gray = 0.6f; break;
    default: break;
  }
  dl->AddRectFilled(r.Min, r.Max, gray > 0 ? Blend(c1, pc, gray) : c1);
  if (st.pattern == FillPattern::Solid || gray > 0) return;
  const float step = std::max(3.0f, 4.0f * scale);
  const bool light = st.pattern >= FillPattern::LightHorizontal;
  const float th = std::max(1.0f, (light ? 1.0f : 2.0f) * scale);
  const bool horiz = st.pattern == FillPattern::Horizontal || st.pattern == FillPattern::LightHorizontal || st.pattern == FillPattern::Grid;
  const bool vert = st.pattern == FillPattern::Vertical || st.pattern == FillPattern::LightVertical || st.pattern == FillPattern::Grid;
  const bool down = st.pattern == FillPattern::Down || st.pattern == FillPattern::LightDown || st.pattern == FillPattern::Checker ||
                    st.pattern == FillPattern::CrissCross;
  const bool up = st.pattern == FillPattern::Up || st.pattern == FillPattern::LightUp || st.pattern == FillPattern::Checker ||
                  st.pattern == FillPattern::CrissCross;
  dl->PushClipRect(r.Min, r.Max, true);
  if (horiz) {
    for (float y = r.Min.y; y < r.Max.y; y += step) dl->AddRectFilled(ImVec2(r.Min.x, y), ImVec2(r.Max.x, std::min(r.Max.y, y + th)), pc);
  }
  if (vert) {
    for (float x = r.Min.x; x < r.Max.x; x += step) dl->AddRectFilled(ImVec2(x, r.Min.y), ImVec2(std::min(r.Max.x, x + th), r.Max.y), pc);
  }
  const float h = r.GetHeight();
  if (down) {
    for (float k = -h; k < r.GetWidth(); k += step) dl->AddLine(ImVec2(r.Min.x + k, r.Min.y), ImVec2(r.Min.x + k + h, r.Max.y), pc, th);
  }
  if (up) {
    for (float k = -h; k < r.GetWidth(); k += step) dl->AddLine(ImVec2(r.Min.x + k, r.Max.y), ImVec2(r.Min.x + k + h, r.Min.y), pc, th);
  }
  dl->PopClipRect();
}

namespace {

struct CellText {
  std::string text;
  bool numeric = false;
  bool centered = false;  // TRUE, FALSE or an error value: General centers it and it never overflows (Excel 16, measured)
  uint32_t color = 0;
  bool hashes = false;
  bool image = false;  // an IMAGE() value: drawn as the picture (text = its alt text)
  formula::ImageSpec img;
};

// the last column a centered-across or filled cell takes: on over the blank cells beside it that are aligned so too
uint32_t AlignSpan(Ctx& c, uint32_t r, uint32_t col, const model::Style& st) {
  if (st.halign != model::HAlign::CenterAcross && st.halign != model::HAlign::Fill) return col;
  uint32_t k = col;
  while (k + 1 < c.sheet.col_limit && k - col < 2000 && c.sheet.IsEmptyCell(r, k + 1) && !MergeContaining(c, r, k + 1) && StyleAt(c, r, k + 1).halign == st.halign) ++k;
  return k;
}

// Fill: the text as many times as it fits the width (once at least)
void RepeatText(CellText* ct, ImFont* font, float px, float room) {
  const float w = font->CalcTextSizeA(px, FLT_MAX, 0.0f, ct->text.c_str()).x;
  if (w <= 0) return;
  const int n = std::min(2048, static_cast<int>((room + 0.5f) / w));
  const std::string one = ct->text;
  for (int i = 1; i < n; ++i) ct->text += one;
}

// General's alignment: numbers right, text left (Right-to-Left mirrors them), TRUE, FALSE and errors centered
model::HAlign GeneralAlign(bool numeric, bool centered, const model::Style& st) {
  if (centered) return model::HAlign::Center;
  return (numeric != (st.reading_order == 2)) ? model::HAlign::Right : model::HAlign::Left;
}

CellText MakeText(const Ctx& c, const model::Style& st, const core::Value& v, float cell_w, ImFont* font, float px, uint32_t r, uint32_t col) {
  CellText out;
  if (c.opt.show_formulas) {
    std::string f = engine::FormulaTextOf(c.snap.wb, c.sheet.id, r, col, c.opt.r1c1);
    if (!f.empty()) {
      out.text = std::move(f);
      return out;
    }
  }
  if (v.IsString() && formula::ParseImageValue(v.str(), &out.img)) {
    out.image = true;
    out.text = out.img.alt;
    return out;
  }
  // Show Formulas: constants lose their number formats too (a date shows its serial number), as in Excel
  const uint32_t numfmt = c.opt.show_formulas ? 0 : st.numfmt;
  const formula::NumberFormat& fmt = FormatFor(c.styles, numfmt);
  // a column holds as many digits as its width in characters, the digit's width taken in whole pixels as Excel takes
  // it (Calibri 11's 7.43 is 7): measured, the fraction left 99999 as #### in a column 5 wide where Excel shows it
  // (a column w characters wide is w digits and 5 pixels at 96 DPI: render::CharsToColPx), at the zoom and DPI shown
  const float s = Dpi() * c.zoom;
  const float digit_w = std::max(1.0f, std::floor(font->CalcTextSizeA(px, FLT_MAX, 0.0f, "0").x / s)) * s;
  // the minus takes its own width, every other character a digit's (Excel 16, measured over 16 widths: -123456.8 where a
  // ninth digit doesn't fit)
  const float minus = v.IsNumeric() && numfmt == 0 && v.AsDouble() < 0 ? font->CalcTextSizeA(px, FLT_MAX, 0.0f, "-").x : 0.0f;
  const double max_chars = v.IsNumeric() && numfmt == 0 ? std::max(1.0, std::floor((cell_w - 5.0f * s - minus) / digit_w + 0.01) + (minus > 0 ? 1 : 0)) : -1;
  formula::FormatResult fr = formula::FormatValue(v, fmt, max_chars);
  ++c.stats.formats;
  out.text = std::move(fr.text);
  out.numeric = fr.numeric || v.IsNumeric();
  out.centered = v.IsBool() || v.IsError();
  out.color = fr.color;
  out.hashes = fr.hashes;
  if (((out.numeric || out.centered) && !out.text.empty() && max_chars < 0 && !st.shrink) || fr.bad_date) {
    // numbers with a non-General format can't overflow: too wide shows # across the cell, as does a date outside
    // the calendar
    const float w = font->CalcTextSizeA(px, FLT_MAX, 0.0f, out.text.c_str()).x;
    if (fr.bad_date || w > cell_w - 2 * c.pad + 1) {
      out.text.clear();
      out.hashes = true;
    }
  }
  // a # for each character the column is wide, as Excel fills it (measured: ###### in a column 6 wide, ## in 2); the
  // glyph's own width left one or two short
  if (out.hashes) out.text.assign(static_cast<size_t>(std::max(1.0, std::floor((cell_w - 5.0f * s) / digit_w + 0.01))), '#');
  if (!out.hashes && fr.fill_at >= 0 && !fr.fill.empty() && fr.fill_at <= static_cast<int>(out.text.size())) {
    // *x: x repeats where the code puts it until the text spans the cell, so an accounting format's $ sits at the
    // left edge and the number at the right (Excel)
    const float room = cell_w - 2 * c.pad;
    const float w = font->CalcTextSizeA(px, FLT_MAX, 0.0f, out.text.c_str()).x;
    const float fw = font->CalcTextSizeA(px, FLT_MAX, 0.0f, fr.fill.c_str()).x;
    if (fw > 0 && w < room) {
      const int n = std::min(4096, static_cast<int>((room - w) / fw));
      std::string run;
      for (int k = 0; k < n; ++k) run += fr.fill;
      out.text.insert(static_cast<size_t>(fr.fill_at), run);
    }
  }
  return out;
}

// an IMAGE() picture inside its cell (sizing: 0 fit keeping the aspect ratio, 1 fill, 2 original size, 3 height x width);
// false while it isn't available (the alt text is drawn instead)
bool DrawCellImage(const Ctx& c, const CellText& ct, const ImRect& cell, const ImVec4& clip) {
  if (!c.opt.image_for) return false;
  ImVec2 size;
  const ImTextureID tex = c.opt.image_for(ct.img.url, &size);
  if (!tex || size.x <= 0 || size.y <= 0) return false;
  const float s = Dpi() * c.zoom;
  const float cw = cell.GetWidth() - 2, ch = cell.GetHeight() - 2;
  float w = size.x * s, h = size.y * s;
  switch (ct.img.sizing) {
    case 1:
      w = cw;
      h = ch;
      break;
    case 2: break;
    case 3: {
      const double hh = ct.img.height > 0 ? ct.img.height : ct.img.width * size.y / size.x;
      const double ww = ct.img.width > 0 ? ct.img.width : ct.img.height * size.x / size.y;
      w = static_cast<float>(ww) * s;
      h = static_cast<float>(hh) * s;
      break;
    }
    default: {
      const float k = std::min(cw / size.x, ch / size.y);
      w = size.x * k;
      h = size.y * k;
    }
  }
  const ImVec2 p0(cell.Min.x + 1 + (cw - w) * 0.5f, cell.Min.y + 1 + (ch - h) * 0.5f);
  c.dl->PushClipRect(ImVec2(clip.x, clip.y), ImVec2(clip.z + 1, clip.w + 1), true);
  c.dl->AddImage(tex, p0, ImVec2(p0.x + w, p0.y + h));
  c.dl->PopClipRect();
  return true;
}

// rotated text (Format Cells -> Alignment -> Orientation): -90..90 degrees counterclockwise, or 255 = vertical (stacked)
void DrawRotatedText(const Ctx& c, const model::Style& st, const CellText& ct, ImFont* font, float px, const ImRect& cell, const ImVec4& clip, ImU32 col) {
  const float pad = c.pad;
  c.dl->PushClipRect(ImVec2(clip.x, clip.y), ImVec2(clip.z + 1, clip.w + 1), true);
  if (st.rotation == 255) {
    // one character per line, centered
    std::vector<std::string> chars;
    for (size_t i = 0; i < ct.text.size();) {
      const unsigned char b = static_cast<unsigned char>(ct.text[i]);
      const size_t n = b < 0x80 ? 1 : b < 0xE0 ? 2 : b < 0xF0 ? 3 : 4;
      chars.push_back(ct.text.substr(i, n));
      i += n;
    }
    const float lh = px * 1.05f, total = lh * static_cast<float>(chars.size());
    float y;
    switch (st.valign) {
      case model::VAlign::Top: y = cell.Min.y + 1; break;
      case model::VAlign::Center:
      case model::VAlign::Justify:
      case model::VAlign::Distributed: y = (cell.Min.y + cell.Max.y - total) * 0.5f; break;
      default: y = cell.Max.y - 2 - total; break;
    }
    for (const auto& ch : chars) {
      const float w = font->CalcTextSizeA(px, FLT_MAX, 0.0f, ch.c_str()).x;
      float x;
      switch (st.halign) {
        case model::HAlign::Left: x = cell.Min.x + pad; break;
        case model::HAlign::Right: x = cell.Max.x - pad - 1 - w; break;
        default: x = (cell.Min.x + cell.Max.x - 1 - w) * 0.5f; break;
      }
      c.dl->AddText(font, px, ImVec2(IM_ROUND(x), IM_ROUND(y)), col, ch.c_str());
      y += lh;
    }
    c.dl->PopClipRect();
    ++c.stats.texts_drawn;
    return;
  }
  const float a = static_cast<float>(st.rotation) * 3.14159265f / 180.0f, ca = std::cos(a), sa = std::sin(a);
  const ImVec2 ts = font->CalcTextSizeA(px, FLT_MAX, 0.0f, ct.text.c_str());
  // the rotated text's bounding box, aligned in the cell
  const float bw = std::fabs(ts.x * ca) + std::fabs(ts.y * sa), bh = std::fabs(ts.x * sa) + std::fabs(ts.y * ca);
  model::HAlign ha = st.halign;
  // General: text turned up starts at the left, turned down it ends at the right, upright it is the other way round,
  // numbers as text (Excel 16, measured on its PDF: 15, 30, 60, 90, -30, -60, -90)
  if (ha == model::HAlign::General) ha = st.rotation == 90 || (st.rotation < 0 && st.rotation > -90) ? model::HAlign::Right : model::HAlign::Left;
  float cx;
  switch (ha) {
    case model::HAlign::Right: cx = cell.Max.x - pad - 1 - bw * 0.5f; break;
    case model::HAlign::Center:
    case model::HAlign::CenterAcross:
    case model::HAlign::Distributed:
    case model::HAlign::Justify: cx = (cell.Min.x + cell.Max.x - 1) * 0.5f; break;
    default: cx = cell.Min.x + pad + bw * 0.5f; break;
  }
  float cy;
  switch (st.valign) {
    case model::VAlign::Top: cy = cell.Min.y + 1 + bh * 0.5f; break;
    case model::VAlign::Center:
    case model::VAlign::Justify:
    case model::VAlign::Distributed: cy = (cell.Min.y + cell.Max.y - 1) * 0.5f; break;
    default: cy = cell.Max.y - 2 - bh * 0.5f; break;
  }
  // draw horizontally around the center, then turn the new vertices (counterclockwise on screen)
  const int v0 = c.dl->VtxBuffer.Size;
  const ImVec2 pos(cx - ts.x * 0.5f, cy - ts.y * 0.5f);
  // (not cut where it would leave the cell lying flat: AddText leaves out the glyphs past the clip rectangle before they
  // are turned, and upright text in a narrow column lost its last character)
  font->RenderText(c.dl, px, pos, col, ImVec4(-1e9f, -1e9f, 1e9f, 1e9f), ct.text.c_str(), ct.text.c_str() + ct.text.size());
  if (st.underline != model::Underline::None || st.strike) {
    const float th = std::max(1.0f, std::floor(px / 14.0f));
    if (st.underline != model::Underline::None) c.dl->AddRectFilled(ImVec2(pos.x, pos.y + ts.y - th - 1), ImVec2(pos.x + ts.x, pos.y + ts.y - 1), col);
    if (st.strike) c.dl->AddRectFilled(ImVec2(pos.x, pos.y + ts.y * 0.55f), ImVec2(pos.x + ts.x, pos.y + ts.y * 0.55f + th), col);
  }
  for (int i = v0; i < c.dl->VtxBuffer.Size; ++i) {
    ImVec2& v = c.dl->VtxBuffer[i].pos;
    const float dx = v.x - cx, dy = v.y - cy;
    v = ImVec2(cx + dx * ca + dy * sa, cy - dx * sa + dy * ca);
  }
  c.dl->PopClipRect();
  ++c.stats.texts_drawn;
}

// text with several fonts (Characters().Font) or a superscript / subscript cell
void DrawRichText(const Ctx& c, const model::Style& st, const model::RichText& rt, bool numeric, bool centered, const ImRect& cell, const ImVec4& clip, ImU32 def_col) {
  const float k = (96.0f / 72.0f) * Dpi() * c.zoom;
  const size_t nruns = std::max<size_t>(1, rt.runs.size());
  std::vector<model::RunFont> fonts(nruns);
  std::vector<ImFont*> faces(nruns);
  for (size_t i = 0; i < nruns; ++i) {
    fonts[i] = model::ResolveRunFont(c.styles, st, rt.runs.empty() ? nullptr : &rt.runs[i]);
    faces[i] = ui::CellFont(fonts[i].name, fonts[i].bold, fonts[i].italic);
  }
  auto draw_px = [&](size_t i) { return fonts[i].size * k * (fonts[i].script ? 0.65f : 1.0f); };
  model::HAlign ha = st.halign;
  if (ha == model::HAlign::General) ha = GeneralAlign(numeric, centered, st);
  const int hai = ha == model::HAlign::Right ? 2 : (ha == model::HAlign::Left || ha == model::HAlign::Fill) ? 0 : 1;
  const bool wrap = st.wrap && !numeric;
  const float avail_w = cell.GetWidth() - 2 * c.pad - 1;
  const model::RichLayout lay = model::LayoutRich(rt, wrap, avail_w, hai, c.styles.FontSize(st) * k, [&](const std::string& t, size_t i) {
    const float w = faces[i]->CalcTextSizeA(draw_px(i), FLT_MAX, 0.0f, t.c_str()).x;
    return std::pair<float, float>(w, fonts[i].size * k);  // superscripts keep the full line height
  });
  const float indent = st.indent * c.styles.FontSize(st) * k * 0.75f;
  float x0;
  if (wrap) x0 = cell.Min.x + c.pad;
  else if (hai == 2) x0 = cell.Max.x - c.pad - 1 - lay.width - indent;
  else if (hai == 1) x0 = (cell.Min.x + cell.Max.x - 1 - lay.width) * 0.5f;
  else x0 = cell.Min.x + c.pad + indent;
  float y0;
  switch (st.valign) {
    case model::VAlign::Top: y0 = cell.Min.y + std::max(1.0f, S(1) * c.zoom); break;
    case model::VAlign::Center:
    case model::VAlign::Justify:
    case model::VAlign::Distributed: y0 = (cell.Min.y + cell.Max.y - 1 - lay.height) * 0.5f; break;
    default: y0 = cell.Max.y - 1 - lay.height - std::max(0.0f, S(1) * c.zoom); break;
  }
  for (const auto& p : lay.pieces) {
    const model::RunFont& f = fonts[p.run];
    const ImU32 col = f.color ? ToCol(f.color) : def_col;
    const float px = draw_px(p.run);
    float y = y0 + p.y;
    if (f.script == 2) y += p.h - px;  // subscript: on the bottom
    const ImVec2 pos(IM_ROUND(x0 + p.x), IM_ROUND(y));
    c.dl->AddText(faces[p.run], px, pos, col, p.text.c_str(), nullptr, 0.0f, &clip);
    if (f.underline != model::Underline::None || f.strike) {
      const float th = std::max(1.0f, std::floor(px / 14.0f));
      auto hline = [&](float yy) {
        const float a = std::max(pos.x, clip.x), b = std::min(pos.x + p.w, clip.z);
        if (b > a && yy >= clip.y && yy <= clip.w) c.dl->AddRectFilled(ImVec2(a, yy), ImVec2(b, yy + th), col);
      };
      if (f.underline != model::Underline::None) {
        hline(pos.y + px - th - 1);
        if (f.underline == model::Underline::Double || f.underline == model::Underline::DoubleAccounting) hline(pos.y + px - 3 * th - 1);
      }
      if (f.strike) hline(pos.y + px * 0.55f);
    }
  }
  ++c.stats.texts_drawn;
}

// text drawing (horizontal / vertical alignment, wrap text, underline, strikethrough)
void DrawText(const Ctx& c, const model::Style& st, const CellText& ct, ImFont* font, float px, const ImRect& cell, const ImVec4& clip,
              const model::RichText* rich = nullptr) {
  if (ct.text.empty()) return;
  ImU32 col = st.font_color ? ToCol(st.font_color) : T().cell_text;
  if (ct.color) col = ToCol(ct.color);
  if ((rich || st.script) && st.rotation == 0 && !c.opt.show_formulas) {
    if (rich) {
      DrawRichText(c, st, *rich, ct.numeric, ct.centered, cell, clip, col);
    } else {
      model::RichText one;
      one.text = ct.text;
      DrawRichText(c, st, one, ct.numeric, ct.centered, cell, clip, col);
    }
    return;
  }
  if (st.rotation != 0) {
    DrawRotatedText(c, st, ct, font, px, cell, clip, col);
    return;
  }
  model::HAlign ha = st.halign;
  if (ha == model::HAlign::General) ha = GeneralAlign(ct.numeric, ct.centered, st);
  if (ha == model::HAlign::CenterAcross) ha = model::HAlign::Center;
  const float avail_w = cell.GetWidth() - 2 * c.pad - 1;
  const bool wrap = st.wrap && !ct.numeric;
  const float wrap_w = wrap ? std::max(1.0f, avail_w) : 0.0f;
  const float indent = st.indent * px * 0.75f;
  if (model::SpreadsText(st)) {
    // Justify, Distributed: words and lines spread over the cell
    model::CellLayoutOptions lo;
    lo.halign = ha == model::HAlign::Fill ? model::HAlign::Left : ha;
    lo.valign = st.valign;
    lo.width = avail_w;
    lo.height = cell.GetHeight() - 1 - 2 * std::max(1.0f, S(1) * c.zoom);
    lo.line = px;
    lo.indent = indent;
    lo.last_line = st.justify_last_line;
    const float ox = cell.Min.x + c.pad, oy = cell.Min.y + std::max(1.0f, S(1) * c.zoom);
    const float th = std::max(1.0f, std::floor(px / 14.0f));
    for (const model::CellPiece& pc : model::LayoutCell(ct.text, lo, [&](const std::string& t) { return font->CalcTextSizeA(px, FLT_MAX, 0.0f, t.c_str()).x; })) {
      const ImVec2 pos(IM_ROUND(ox + pc.x), IM_ROUND(oy + pc.y));
      c.dl->AddText(font, px, pos, col, pc.text.c_str(), nullptr, 0.0f, &clip);
      auto hline = [&](float yy) {
        const float a = std::max(pos.x, clip.x), b = std::min(pos.x + pc.w, clip.z);
        if (b > a && yy >= clip.y && yy <= clip.w) c.dl->AddRectFilled(ImVec2(a, yy), ImVec2(b, yy + th), col);
      };
      if (st.underline != model::Underline::None) hline(pos.y + px - th - 1);
      if (st.strike) hline(pos.y + px * 0.55f);
    }
    ++c.stats.texts_drawn;
    return;
  }
  ImVec2 ts = font->CalcTextSizeA(px, FLT_MAX, wrap_w, ct.text.c_str());
  if (st.shrink && !wrap && ha != model::HAlign::Fill && ts.x > avail_w - indent && ts.x > 0) {
    // Shrink to Fit: the font that fits
    px = std::max(1.0f, px * std::max(1.0f, avail_w - indent) / ts.x);
    ts = font->CalcTextSizeA(px, FLT_MAX, 0.0f, ct.text.c_str());
  }
  float x;
  switch (ha) {
    case model::HAlign::Right: x = cell.Max.x - c.pad - 1 - ts.x - indent; break;
    case model::HAlign::Center:
    case model::HAlign::Distributed:
    case model::HAlign::Justify: x = (cell.Min.x + cell.Max.x - 1 - ts.x) * 0.5f; break;
    default: x = cell.Min.x + c.pad + indent; break;
  }
  float y;
  switch (st.valign) {
    case model::VAlign::Top: y = cell.Min.y + std::max(1.0f, S(1) * c.zoom); break;
    case model::VAlign::Center:
    case model::VAlign::Justify:
    case model::VAlign::Distributed: y = (cell.Min.y + cell.Max.y - 1 - ts.y) * 0.5f; break;
    default: y = cell.Max.y - 1 - ts.y - std::max(0.0f, S(1) * c.zoom); break;
  }
  ImVec2 pos(IM_ROUND(x), IM_ROUND(y));
  const char* from = ct.text.c_str();
  const char* const text_end = from + ct.text.size();
  const float top = std::max(clip.y, c.dl->GetClipRectMin().y);
  const ImDrawFlags snap = c.dl->Flags;
  if (wrap && ct.text.size() > 4096 && pos.y + px < top) {
    // A long text taller than its row, aligned to the bottom or the middle: the lines above the cell are stepped over
    // here. ImGui steps over them as well, but looks for the text's next line break from the start of every wrapped
    // line: in a text without one that is the rest of the text each time, seconds a frame for a megabyte.
    const char* nl = static_cast<const char*>(std::memchr(from, '\n', static_cast<size_t>(text_end - from)));
    while (pos.y + px < top && from < text_end) {
      if (nl && nl < from) nl = static_cast<const char*>(std::memchr(from, '\n', static_cast<size_t>(text_end - from)));
      from = font->CalcWordWrapPosition(px, from, nl ? nl : text_end, wrap_w);
      from = ImTextCalcWordWrapNextLineStart(from, text_end);
      pos.y += px;  // (a line's height, as ImFont::RenderText counts it)
    }
    // (pos is where ImGui itself would be after these lines, between two pixels for most sizes: not moved to a pixel again)
    c.dl->Flags |= ImDrawFlags_TextNoPixelSnap;
  }
  c.dl->AddText(font, px, pos, col, from, text_end, wrap_w, &clip);
  c.dl->Flags = snap;
  ++c.stats.texts_drawn;
  if ((st.underline != model::Underline::None || st.strike) && !wrap) {
    const float th = std::max(1.0f, std::floor(px / 14.0f));
    // an accounting underline goes across the cell under text, under the digits alone under a number, and lies lower
    const bool accounting = st.underline == model::Underline::SingleAccounting || st.underline == model::Underline::DoubleAccounting;
    const float x1 = pos.x + ts.x;
    auto hline = [&](float yy, bool across = false) {
      const float a = across ? std::max(cell.Min.x + c.pad, clip.x) : std::max(pos.x, clip.x), b = std::min(across ? cell.Max.x - 1 - c.pad : x1, clip.z);
      if (b > a && yy >= clip.y && yy <= clip.w) c.dl->AddRectFilled(ImVec2(a, yy), ImVec2(b, yy + th), col);
    };
    if (st.underline != model::Underline::None) {
      const bool two = st.underline == model::Underline::Double || st.underline == model::Underline::DoubleAccounting;
      const float uy = accounting ? std::min(pos.y + ts.y + (two ? th : 0), clip.w - th) : pos.y + ts.y - th - 1;
      hline(uy, accounting && !ct.numeric);
      if (two) hline(uy - 2 * th, accounting && !ct.numeric);
    }
    if (st.strike) hline(pos.y + ts.y * 0.55f);
  }
}

// Page Layout > Background: the picture tiled from the sheet's top-left corner, under the gridlines and fills
void DrawSheetBackground(Ctx& c, const Pane& p) {
  if (!c.opt.background || c.opt.background_size.x <= 0 || c.opt.background_size.y <= 0 || p.cols.empty() || p.rows.empty()) return;
  const float tw = c.opt.background_size.x * c.zoom * Dpi(), th = c.opt.background_size.y * c.zoom * Dpi();
  if (tw < 2 || th < 2) return;
  // where the sheet's origin would be on screen: from the first visible column / row and their offsets
  const auto& fc = p.cols.front();
  const auto& fr = p.rows.front();
  const double sx = static_cast<double>(c.sheet.cols->Offset(fc.index)), sy = static_cast<double>(c.sheet.rows->Offset(fr.index));
  const double k = static_cast<double>(c.zoom * Dpi());
  const float ox = fc.pos - static_cast<float>(sx * k), oy = fr.pos - static_cast<float>(sy * k);
  const float x0 = ox + std::floor((p.rect.Min.x - ox) / tw) * tw, y0 = oy + std::floor((p.rect.Min.y - oy) / th) * th;
  for (float y = y0; y < p.rect.Max.y; y += th) {
    for (float x = x0; x < p.rect.Max.x; x += tw) c.dl->AddImage(c.opt.background, ImVec2(x, y), ImVec2(x + tw, y + th));
  }
}

// cell contents of one pane
void DrawPane(Ctx& c, const Pane& p) {
  const Theme& t = T();
  ImDrawList* dl = c.dl;
  dl->PushClipRect(p.rect.Min, p.rect.Max, true);
  dl->AddRectFilled(p.rect.Min, p.rect.Max, t.cell_bg);
  DrawSheetBackground(c, p);
  if (c.opt.show_gridlines) {
    const ImU32 gl = c.opt.gridline_color ? ToCol(c.opt.gridline_color | 0xFF000000u) : t.gridline;  // Options > Gridline color
    for (const Line& l : p.cols) dl->AddRectFilled(ImVec2(l.pos + l.size - 1, p.rect.Min.y), ImVec2(l.pos + l.size, p.rect.Max.y), gl);
    for (const Line& l : p.rows) dl->AddRectFilled(ImVec2(p.rect.Min.x, l.pos + l.size - 1), ImVec2(p.rect.Max.x, l.pos + l.size), gl);
  }
  const Rect vis{static_cast<uint32_t>(p.rows.front().index), static_cast<uint32_t>(p.cols.front().index), static_cast<uint32_t>(p.rows.back().index),
                 static_cast<uint32_t>(p.cols.back().index)};

  // a data bar and an icon in a cell's box (a merged cell's whole area)
  auto cf_marks = [&](const ImRect& b, const model::Style& st, const engine::CfVisual* cfv) {
    if (cfv->bar >= 0) {
      const float m = std::max(1.0f, 2.0f * c.zoom * Dpi());
      const float w = b.GetWidth() - 2 * m, axis = b.Min.x + m + w * cfv->bar_axis;
      const float y0 = b.Min.y + m, y1 = b.Max.y - m - 1;
      const float len = w * cfv->bar;
      // positive bars grow right from the axis, negative ones left (red, gradient fading towards the axis);
      // Right-to-Left mirrors the bar in its cell
      float x0 = cfv->bar_negative ? axis - len : axis, x1 = cfv->bar_negative ? axis : axis + len;
      if (cfv->bar_rtl) {
        const float mid = (b.Min.x + b.Max.x) * 0.5f;
        const float from = 2 * mid - x1, to = 2 * mid - x0;
        x0 = from;
        x1 = to;
      }
      const uint32_t argb = cfv->bar_negative ? 0xFFFF0000u : cfv->bar_color;
      if (x1 > x0 + 0.5f) {
        const ImU32 solid = ToCol(argb), fade = ToCol((argb & 0xFF000000u) | 0x00FFFFFFu);
        const bool grow_left = cfv->bar_negative != cfv->bar_rtl;
        const ImU32 left = grow_left ? fade : solid, right = grow_left ? solid : fade;
        if (cfv->bar_gradient) dl->AddRectFilledMultiColor(ImVec2(x0, y0), ImVec2(x1, y1), left, right, right, left);
        else dl->AddRectFilled(ImVec2(x0, y0), ImVec2(x1, y1), solid);
        // Excel: a gradient bar has a border in its color; a solid one only when Border is Solid Border
        if (cfv->bar_border) dl->AddRect(ImVec2(x0, y0), ImVec2(x1, y1), ToCol(cfv->bar_border));
        else if (cfv->bar_gradient) dl->AddRect(ImVec2(x0, y0), ImVec2(x1, y1), solid);
      }
      if (cfv->bar_axis > 0.0f && cfv->bar_axis < 1.0f) {
        // the axis: a dashed black line
        for (float y = y0; y < y1; y += 4.0f) dl->AddLine(ImVec2(axis, y), ImVec2(axis, std::min(y + 2.0f, y1)), IM_COL32(0, 0, 0, 255));
      }
    }
    if (cfv->icon >= 0) {
      // icon set: the icon at the left of the cell (centered when the value is hidden)
      const float sz = std::min(b.GetHeight() - 4.0f, 16.0f * c.zoom * Dpi());
      if (sz >= 4.0f) {
        const float x0 = cfv->icon_only ? b.Min.x + (b.GetWidth() - sz) * 0.5f : b.Min.x + 2.0f;  // (beside the text, where it is)
        const float y0 = st.valign == model::VAlign::Top ? b.Min.y + 2.0f : st.valign == model::VAlign::Bottom ? b.Max.y - sz - 2.0f : b.Min.y + (b.GetHeight() - sz) * 0.5f;
        DrawCfIcon(dl, ImRect(x0, y0, x0 + sz, y0 + sz), cfv->icon_style, cfv->icon);
      }
    }
  };
  // ---- Pass 1: fills (including conditional-format fills and data bars) ----
  for (const Line& rl : p.rows) {
    const uint32_t r = static_cast<uint32_t>(rl.index);
    for (const Line& cl : p.cols) {
      const uint32_t col = static_cast<uint32_t>(cl.index);
      ++c.stats.cells_processed;
      const uint32_t sid = c.sheet.GetStyle(r, col);
      if (!sid && !c.cf && !InPreview(c, r, col) && c.sheet.tables->empty()) continue;
      const engine::CfVisual* cfv = nullptr;
      const model::Style& st = StyleAt(c, r, col, &cfv);
      if (st.HasFill() && !MergeContaining(c, r, col)) DrawCellFill(dl, ImRect(cl.pos, rl.pos, cl.pos + cl.size, rl.pos + rl.size), st, Dpi() * c.zoom, t.cell_bg);
      if (cfv && !MergeContaining(c, r, col)) cf_marks(ImRect(cl.pos, rl.pos, cl.pos + cl.size, rl.pos + rl.size), st, cfv);
    }
  }

  // ---- Sparklines ----
  auto sparklines = [&](const Rect* merged) {  // of the cells shown, or of a merged cell across its whole area
    for (const auto& g : *c.sheet.sparklines) {
      double lo = NAN, hi = NAN;
      bool axis_done = false;
      for (const auto& it : g.items) {
        if (merged ? it.r != merged->r0 || it.c != merged->c0 : it.r < vis.r0 || it.r > vis.r1 || it.c < vis.c0 || it.c > vis.c1 || MergeContaining(c, it.r, it.c)) continue;
        if (c.sheet.rows->IsHidden(it.r) || c.sheet.cols->IsHidden(it.c)) continue;
        if (!axis_done) engine::SparklineAxis(c.snap.wb, g, &lo, &hi), axis_done = true;
        std::vector<double> xfrac;
        std::vector<double> vals = engine::SparklineValues(c.snap.wb, g, it, &xfrac);
        if (vals.empty()) continue;
        engine::ThinSparkline(&vals, &xfrac);
        const uint32_t r1 = merged ? merged->r1 : it.r, c1 = merged ? merged->c1 : it.c;
        const ImRect cell(ColX(c, p, it.c), RowY(c, p, it.r), ColX(c, p, static_cast<int64_t>(c1) + 1), RowY(c, p, static_cast<int64_t>(r1) + 1));
        DrawSparkline(dl, cell, g, vals, c.zoom * Dpi(), lo, hi, &xfrac);
      }
    }
  };
  sparklines(nullptr);

  // ---- Merged areas: background (covers the inner gridlines), text, outline ----
  for (const Rect& m : c.merges) {
    if (!m.Intersects(vis)) continue;
    const float x0 = ColX(c, p, m.c0), x1 = ColX(c, p, m.c1 + 1), y0 = RowY(c, p, m.r0), y1 = RowY(c, p, m.r1 + 1);
    const engine::CfVisual* cfv = nullptr;
    const model::Style& st = StyleAt(c, m.r0, m.c0, &cfv);
    if (st.HasFill()) DrawCellFill(dl, ImRect(x0, y0, x1, y1), st, Dpi() * c.zoom, t.cell_bg);
    else if (!c.opt.background) dl->AddRectFilled(ImVec2(x0, y0), ImVec2(x1 - 1, y1 - 1), t.cell_bg);
    if (cfv) cf_marks(ImRect(x0, y0, x1, y1), st, cfv);  // (the fill above covered what the first cell drew)
    sparklines(&m);
    const core::Value& v = c.sheet.GetValue(m.r0, m.c0);
    if (!v.IsEmpty() && !(cfv && cfv->icon >= 0 && cfv->icon_only)) {
      ImFont* font = FontFor(c, st);
      const float px = FontPxFor(c, st);
      const CellText ct = MakeText(c, st, v, x1 - x0, font, px, m.r0, m.c0);
      if (!c.opt.show_formulas && m.Contains(c.view.sel.act_r, c.view.sel.act_c)) c.view.active_shown = ct.text, c.view.active_shown_frame = ImGui::GetFrameCount(), c.view.active_shown_r = c.view.sel.act_r, c.view.active_shown_c = c.view.sel.act_c;
      const ImVec4 clip(std::max(x0, p.rect.Min.x), std::max(y0, p.rect.Min.y), std::min(x1 - 1, p.rect.Max.x), std::min(y1 - 1, p.rect.Max.y));
      const float icon_w = cfv && cfv->icon >= 0 ? std::min(y1 - y0 - 4.0f, 16.0f * c.zoom * Dpi()) + 2.0f : 0.0f;  // after the icon
      if (!ct.image || !DrawCellImage(c, ct, ImRect(x0, y0, x1, y1), clip)) DrawText(c, st, ct, font, px, ImRect(x0 + icon_w, y0, x1, y1), clip, RichFor(c, m.r0, m.c0, v));
    }
    ++c.stats.merges_drawn;
  }

  // ---- Pass 2: text (with overflow) ----
  auto empty_at = [&](uint32_t r, uint32_t col) { return c.sheet.IsEmptyCell(r, col) && !MergeContaining(c, r, col); };
  for (const Line& rl : p.rows) {
    const uint32_t r = static_cast<uint32_t>(rl.index);
    // cells left of the visible area overflowing to the right into it
    int64_t start_col = p.cols.front().index;
    for (int64_t k = start_col - 1; k >= std::max<int64_t>(0, start_col - kOverflowLookback); --k) {
      if (c.sheet.IsEmptyCell(r, static_cast<uint32_t>(k))) continue;
      start_col = k;
      break;
    }
    for (int64_t ci = start_col; ci < p.cols.front().index; ++ci) {
      const uint32_t col = static_cast<uint32_t>(ci);
      const core::Value& v = c.sheet.GetValue(r, col);
      if (v.IsEmpty() || !v.IsString() || MergeContaining(c, r, col)) continue;
      if (!v.str().empty() && v.str()[0] == '\x1b') continue;  // IMAGE() value
      const model::Style& st = StyleAt(c, r, col);
      if (st.halign == model::HAlign::CenterAcross || st.halign == model::HAlign::Fill) {
        // centered (or filled) across into the window
        const uint32_t end = AlignSpan(c, r, col, st);
        if (st.wrap || st.rotation || end < static_cast<uint32_t>(p.cols.front().index)) continue;
        ImFont* font = FontFor(c, st);
        const float px = FontPxFor(c, st), x0 = ColX(c, p, col), x1 = ColX(c, p, end + 1);
        CellText ct = MakeText(c, st, v, x1 - x0, font, px, r, col);
        if (st.halign == model::HAlign::Fill) RepeatText(&ct, font, px, x1 - x0 - 2 * c.pad);
        for (const Line& ol : p.cols) {
          if (ol.pos + ol.size >= x1 - 1) break;
          if (!StyleAt(c, r, static_cast<uint32_t>(ol.index)).HasFill() && !c.opt.background)
            dl->AddRectFilled(ImVec2(ol.pos + ol.size - 1, rl.pos), ImVec2(ol.pos + ol.size, rl.pos + rl.size - 1), t.cell_bg);
        }
        DrawText(c, st, ct, font, px, ImRect(x0, rl.pos, x1, rl.pos + rl.size), ImVec4(p.rect.Min.x, rl.pos, std::min(x1, p.rect.Max.x) - 1, rl.pos + rl.size - 1),
                 RichFor(c, r, col, v));
        continue;
      }
      if (st.wrap || st.rotation || st.shrink || model::SpreadsText(st) || (st.halign != model::HAlign::General && st.halign != model::HAlign::Left)) continue;
      ImFont* font = FontFor(c, st);
      const float px = FontPxFor(c, st);
      const float x0 = ColX(c, p, col);
      const float w = font->CalcTextSizeA(px, FLT_MAX, 0.0f, std::string(v.str()).c_str()).x;
      float x1 = ColX(c, p, col + 1);
      uint32_t k = col + 1;
      while (x1 < x0 + w + 2 * c.pad && k < c.sheet.col_limit && empty_at(r, k)) x1 = ColX(c, p, ++k);
      if (x1 <= p.rect.Min.x) continue;
      // cover the gridlines the text crosses
      for (const Line& cl : p.cols) {
        if (cl.pos + cl.size >= x1) break;
        if (!c.sheet.GetStyle(r, static_cast<uint32_t>(cl.index)) || !c.styles.Get(c.sheet.GetStyle(r, static_cast<uint32_t>(cl.index))).HasFill())
          if (!c.opt.background) dl->AddRectFilled(ImVec2(cl.pos + cl.size - 1, rl.pos), ImVec2(cl.pos + cl.size, rl.pos + rl.size - 1), t.cell_bg);
      }
      CellText ct;
      ct.text = std::string(v.str());
      DrawText(c, st, ct, font, px, ImRect(x0, rl.pos, x0 + std::max(w + 2 * c.pad + 2, ColX(c, p, col + 1) - x0), rl.pos + rl.size),
               ImVec4(p.rect.Min.x, rl.pos, x1 - 1, rl.pos + rl.size - 1), RichFor(c, r, col, v));
    }
    for (size_t ci = 0; ci < p.cols.size(); ++ci) {
      const Line& cl = p.cols[ci];
      const uint32_t col = static_cast<uint32_t>(cl.index);
      const core::Value& v = c.sheet.GetValue(r, col);
      if (v.IsEmpty()) continue;
      if (!c.opt.show_zeros && !c.opt.show_formulas && v.IsNumeric() && v.AsDouble() == 0.0) continue;  // "Show a zero in cells that have zero value" off
      if (MergeContaining(c, r, col)) continue;
      const engine::CfVisual* cfv = nullptr;
      const model::Style& st = StyleAt(c, r, col, &cfv);
      if (cfv && cfv->icon >= 0 && cfv->icon_only) continue;  // "Show Icon Only"
      if (cfv && cfv->bar >= 0 && cfv->bar_only) continue;    // data bar "Show Bar Only"
      ImFont* font = FontFor(c, st);
      const float px = FontPxFor(c, st);
      const uint32_t span_end = c.opt.show_formulas ? col : AlignSpan(c, r, col, st);
      const float span_w = span_end == col ? cl.size : ColX(c, p, span_end + 1) - cl.pos;
      CellText ct = MakeText(c, st, v, span_w, font, px, r, col);
      if (st.halign == model::HAlign::Fill && !st.wrap && !st.rotation && !ct.hashes && !c.opt.show_formulas) RepeatText(&ct, font, px, span_w - 2 * c.pad);
      if (!c.opt.show_formulas && r == c.view.sel.act_r && col == c.view.sel.act_c) c.view.active_shown = ct.text, c.view.active_shown_frame = ImGui::GetFrameCount(), c.view.active_shown_r = c.view.sel.act_r, c.view.active_shown_c = c.view.sel.act_c;
      if (ct.image && DrawCellImage(c, ct, ImRect(cl.pos, rl.pos, cl.pos + cl.size, rl.pos + rl.size),
                                    ImVec4(cl.pos, rl.pos, cl.pos + cl.size - 1, rl.pos + rl.size - 1)))
        continue;
      if (ct.text.empty()) continue;
      ImRect cell(cl.pos, rl.pos, cl.pos + span_w, rl.pos + rl.size);
      if (cfv && cfv->icon >= 0) cell.Min.x += std::min(rl.size - 4.0f, 16.0f * c.zoom * Dpi()) + 2.0f;  // after the icon
      ImVec4 clip(cl.pos, rl.pos, cl.pos + span_w - 1, rl.pos + rl.size - 1);
      auto no_gridlines = [&](float left, float right) {
        for (const Line& ol : p.cols) {
          const float gx = ol.pos + ol.size - 1;
          if (gx <= left || gx >= right - 1) continue;
          const uint32_t oc = static_cast<uint32_t>(ol.index);
          const uint32_t osid = c.sheet.GetStyle(r, oc);
          if (!osid || !c.styles.Get(osid).HasFill()) dl->AddRectFilled(ImVec2(gx, rl.pos), ImVec2(gx + 1, rl.pos + rl.size - 1), t.cell_bg);
        }
      };
      if (span_end != col) no_gridlines(cl.pos, cl.pos + span_w);  // (no lines between the cells centered or filled across)
      // text overflows into blank cells to the right (left-aligned), the left (right-aligned) or both sides (centered)
      if (!ct.numeric && !ct.centered && !st.wrap && !st.rotation && !st.shrink && st.halign != model::HAlign::Fill && !model::SpreadsText(st) && !c.opt.show_formulas) {
        const float w = font->CalcTextSizeA(px, FLT_MAX, 0.0f, ct.text.c_str()).x + 2 * c.pad;
        if (w > span_w) {
          model::HAlign ha = st.halign == model::HAlign::General ? model::HAlign::Left : st.halign;
          float right = cl.pos + span_w, left = cl.pos;
          if (ha == model::HAlign::Left || ha == model::HAlign::Center || ha == model::HAlign::CenterAcross) {
            const float need = ha == model::HAlign::Left ? cl.pos + w : (cl.pos + span_w * 0.5f + w * 0.5f);
            uint32_t k = span_end + 1;
            while (right < need && k < c.sheet.col_limit && empty_at(r, k)) {
              right = ColX(c, p, k + 1);
              ++k;
            }
          }
          if (ha == model::HAlign::Right || ha == model::HAlign::Center || ha == model::HAlign::CenterAcross) {
            const float need = ha == model::HAlign::Right ? cl.pos + cl.size - w : (cl.pos + span_w * 0.5f - w * 0.5f);
            int64_t k = static_cast<int64_t>(col) - 1;
            while (left > need && k >= 0 && empty_at(r, static_cast<uint32_t>(k))) {
              left = ColX(c, p, k);
              --k;
            }
          }
          if (right > cl.pos + span_w || left < cl.pos) {
            no_gridlines(left, right);
            if (ha == model::HAlign::Left) cell.Max.x = std::max(cell.Max.x, cl.pos + w + 1);
            clip = ImVec4(left, rl.pos, right - 1, rl.pos + rl.size - 1);
          }
        }
      }
      DrawText(c, st, ct, font, px, cell, clip, RichFor(c, r, col, v));
    }
  }

  // ---- Pass 3: borders ----
  for (const Line& rl : p.rows) {
    const uint32_t r = static_cast<uint32_t>(rl.index);
    for (const Line& cl : p.cols) {
      const uint32_t col = static_cast<uint32_t>(cl.index);
      const uint32_t sid = c.sheet.GetStyle(r, col);
      if (!sid && !InPreview(c, r, col) && c.sheet.tables->empty() && !c.cf) continue;
      const model::Style& st = StyleAt(c, r, col);  // with the lines of a conditional format
      bool any = false;
      for (const auto& b : st.border) any = any || b.style != model::LineStyle::None;
      if (!any) continue;
      const Rect* m = MergeContaining(c, r, col);
      const bool top = !m || r == m->r0, bottom = !m || r == m->r1, left = !m || col == m->c0, right = !m || col == m->c1;
      DrawCellBorders(c, st, cl.pos, rl.pos, cl.pos + cl.size, rl.pos + rl.size, top, left, bottom, right);
    }
  }
  // conditional formats with a border (Red Border, the rule's Border): an outline around each cell that meets it
  if (c.cf) {
    for (const Line& rl : p.rows) {
      for (const Line& cl : p.cols) {
        const engine::CfVisual* cfv = nullptr;
        StyleAt(c, static_cast<uint32_t>(rl.index), static_cast<uint32_t>(cl.index), &cfv);
        if (!cfv || !(cfv->border >> 24)) continue;
        const uint32_t bc = model::ResolveColor(cfv->border);
        const ImU32 col = IM_COL32((bc >> 16) & 0xFF, (bc >> 8) & 0xFF, bc & 0xFF, 255);
        dl->AddRect(ImVec2(cl.pos - 1, rl.pos - 1), ImVec2(cl.pos + cl.size, rl.pos + rl.size), col, 0.0f, std::max(1.0f, c.zoom * Dpi()));
      }
    }
  }
  // ---- Background error checking: a green triangle in the upper-left corner (Excel) ----
  if (c.opt.error_check && c.opt.error_check->background && !c.opt.show_formulas) {
    const float tri = std::max(4.0f, 6.0f * c.zoom * Dpi());
    for (const Line& rl : p.rows) {
      const uint32_t r = static_cast<uint32_t>(rl.index);
      for (const Line& cl : p.cols) {
        const uint32_t col = static_cast<uint32_t>(cl.index);
        if (engine::ErrorCheckRule(c.snap.wb, c.sheet, r, col, *c.opt.error_check) == engine::kErrNone) continue;
        const Rect* m = MergeContaining(c, r, col);
        if (m && (r != m->r0 || col != m->c0)) continue;
        const float x0 = cl.pos + 1, y0 = rl.pos + 1;
        dl->AddTriangleFilled(ImVec2(x0, y0), ImVec2(x0 + tri, y0), ImVec2(x0, y0 + tri), IM_COL32(0x10, 0x80, 0x30, 255));
      }
    }
  }
  // ---- Notes: red triangle in the upper-right corner; threaded comments: a purple bubble ----
  if (!c.sheet.notes->empty()) {
    const auto& notes = *c.sheet.notes;
    const float tri = std::max(4.0f, 6.0f * c.zoom * Dpi());
    for (auto it = notes.lower_bound(uint64_t{vis.r0} << 16); it != notes.end() && (it->first >> 16) <= vis.r1; ++it) {
      const uint32_t r = static_cast<uint32_t>(it->first >> 16), col = static_cast<uint32_t>(it->first & 0xFFFF);
      if (col < vis.c0 || col > vis.c1 || c.sheet.rows->IsHidden(r) || c.sheet.cols->IsHidden(col)) continue;
      const Rect* m = MergeContaining(c, r, col);
      const float x1 = ColX(c, p, (m ? m->c1 : col) + 1) - 1, y0 = RowY(c, p, m ? m->r0 : r);
      if (it->second.threaded) {
        // a threaded comment: a small purple speech bubble (gray once resolved)
        const ImU32 bubble = it->second.resolved ? IM_COL32(0x9E, 0x9E, 0x9E, 255) : IM_COL32(0x77, 0x19, 0xAA, 255);
        const float w = tri * 1.25f, h = tri * 0.95f, bx0 = x1 - w - 1, by0 = y0 + 1;
        dl->AddRectFilled(ImVec2(bx0, by0), ImVec2(bx0 + w, by0 + h), bubble, tri * 0.2f);
        dl->AddTriangleFilled(ImVec2(bx0 + w * 0.2f, by0 + h - 0.5f), ImVec2(bx0 + w * 0.5f, by0 + h - 0.5f), ImVec2(bx0 + w * 0.2f, by0 + h + tri * 0.4f), bubble);
      } else {
        dl->AddTriangleFilled(ImVec2(x1 - tri, y0), ImVec2(x1, y0), ImVec2(x1, y0 + tri), IM_COL32(0xC0, 0x00, 0x00, 255));
      }
    }
  }
  dl->PopClipRect();
}

}  // namespace

// ---------------------------------------------------------------------------

std::string FormatCellText(const engine::Snapshot& snap, const model::Style& st, const core::Value& v, double max_chars, bool* numeric, uint32_t* color,
                           bool* hashes) {
  if (formula::ImageSpec img; v.IsString() && formula::ParseImageValue(v.str(), &img)) return img.alt;  // IMAGE(): its alt text
  if (std::string cap; v.IsString() && formula::ParseCubeValue(v.str(), &cap)) return cap;            // CUBEMEMBER(): its caption
  const formula::NumberFormat& fmt = FormatFor(*snap.wb.styles, st.numfmt);
  formula::FormatResult fr = formula::FormatValue(v, fmt, max_chars);
  if (numeric) *numeric = fr.numeric || v.IsNumeric();
  if (color) *color = fr.color;
  if (hashes) *hashes = fr.hashes;
  return fr.text;
}

// the areas without the cells of cut, in Excel's order: below, right, left, above (measured by clicks 2026-12-01)
// (nothing left: `keep`, the first cell of the cut, a merged cell whole; key_diff seed 9601: Ctrl+click on a merged
// F2:G3 selected alone leaves it selected in Excel 16, where its first cell alone was kept)
static std::vector<Rect> CutAreas(const std::vector<Rect>& areas, const Rect& cut, const Rect* keep = nullptr) {
  std::vector<Rect> kept;
  for (const Rect& a : areas) {
    if (!a.Intersects(cut)) {
      kept.push_back(a);
      continue;
    }
    const uint32_t ir0 = std::max(a.r0, cut.r0), ir1 = std::min(a.r1, cut.r1);
    if (cut.r1 < a.r1) kept.push_back(Rect{cut.r1 + 1, a.c0, a.r1, a.c1});
    if (cut.c1 < a.c1) kept.push_back(Rect{ir0, cut.c1 + 1, ir1, a.c1});
    if (cut.c0 > a.c0) kept.push_back(Rect{ir0, a.c0, ir1, cut.c0 - 1});
    if (cut.r0 > a.r0) kept.push_back(Rect{a.r0, a.c0, cut.r0 - 1, a.c1});
  }
  if (kept.empty()) kept.push_back(keep ? *keep : Rect::Cell(cut.r0, cut.c0));  // nothing left: the first cell stays selected
  return kept;
}

// the mode the areas make: whole rows or columns only when every area is (whole rows beside cells are cells: taken as
// rows, what came next was done to the other areas' whole rows, data nobody selected)
static SelectMode ModeOfAreas(const std::vector<Rect>& areas, int64_t row_limit, int64_t col_limit) {
  bool rows_all = true, cols_all = true;
  for (const Rect& a : areas) {
    rows_all = rows_all && a.c0 == 0 && a.c1 >= col_limit - 1;
    cols_all = cols_all && a.r0 == 0 && a.r1 >= row_limit - 1;
  }
  return rows_all && cols_all ? SelectMode::All : rows_all ? SelectMode::Rows : cols_all ? SelectMode::Cols : SelectMode::Cells;
}

// the selection becomes these areas, the last one's first cell the active one wherever it was before (Excel 16, measured)
static void ReplaceAreas(Selection& sel, std::vector<Rect> areas, int64_t row_limit, int64_t col_limit) {
  sel.areas = std::move(areas);
  sel.excel_order = sel.areas.size() > 1 ? sel.areas : std::vector<Rect>{};
  sel.act_r = sel.anc_r = sel.areas.back().r0;
  sel.act_c = sel.anc_c = sel.areas.back().c0;
  sel.in_r = sel.in_c = sel.pt_r = sel.pt_c = UINT32_MAX;
  sel.mode = ModeOfAreas(sel.areas, row_limit, col_limit);
  sel.as_is = sel.areas;
}

core::CellPos CameIn(const model::Sheet& sheet, const Selection& sel) {
  if (sel.in_r != UINT32_MAX) {
    // the place stays once the active cell is no merged cell's: columns inserted beside it moved the merged cell away, or
    // Enter / Tab went on within the selection made from it, and the arrows still leave from that row or column (Excel
    // 16, measured by keys 2026-12-20, key_diff seed 17001: Up from C5 into B3:C4 merged, Ctrl+Space, Ctrl+Shift+=, then
    // Left is A4 and Down C4; Ctrl+Space, Enter to B5, then Left is A4 and Down C6)
    bool in_merge = false;
    for (const Rect& m : *sheet.merges) {
      if (!m.Contains(sel.act_r, sel.act_c)) continue;
      in_merge = true;
      if (m.Contains(sel.in_r, sel.in_c)) return core::CellPos{sel.in_r, sel.in_c};
    }
    if (!in_merge) return core::CellPos{sel.in_r, sel.in_c};
  }
  if (sel.pt_r != UINT32_MAX) return core::CellPos{sel.pt_r, sel.pt_c};
  return core::CellPos{sel.act_r, sel.act_c};
}

void SelectLanding(const model::Sheet& sheet, GridView& view, int64_t r, int64_t c) {
  const uint32_t ur = static_cast<uint32_t>(std::clamp<int64_t>(r, 0, sheet.row_limit - 1)), uc = static_cast<uint32_t>(std::clamp<int64_t>(c, 0, sheet.col_limit - 1));
  for (const Rect& m : *sheet.merges) {
    if (!m.Contains(ur, uc)) continue;
    SelectCell(view, m.r0, m.c0, false);
    view.sel.in_r = ur, view.sel.in_c = uc;
    return;
  }
  SelectCell(view, ur, uc, false);
}

void SelectCell(GridView& view, uint32_t r, uint32_t c, bool extend) {
  Selection& s = view.sel;
  s.in_r = s.in_c = s.pt_r = s.pt_c = UINT32_MAX;
  s.ctrl_a_region = Rect{UINT32_MAX, UINT32_MAX, 0, 0};
  // a move that isn't a Tab ends the Tab chain, though it comes back to the cell the last Tab left (a Tab from a
  // table's last column to A5, Right, Home: Enter goes down from A5, Excel 16 measured by keys 2026-12-03); a Tab notes
  // its cell again after this (NoteTabDone)
  s.tab_r = s.tab_c = UINT32_MAX;
  if (!extend) {
    s.anc_r = r;
    s.anc_c = c;
    s.as_is.clear();
    s.areas.assign(1, Rect::Cell(r, c));
  }
  s.act_r = r;
  s.act_c = c;
  s.mode = SelectMode::Cells;
  s.areas.back() = Rect{std::min(s.anc_r, r), std::min(s.anc_c, c), std::max(s.anc_r, r), std::max(s.anc_c, c)};
}

void SelectRange(GridView& view, const Rect& r) {
  view.sel.in_r = view.sel.in_c = view.sel.pt_r = view.sel.pt_c = UINT32_MAX;
  view.sel.tab_r = view.sel.tab_c = UINT32_MAX;  // the Tab chain ends (SelectCell)
  view.sel.ctrl_a_region = Rect{UINT32_MAX, UINT32_MAX, 0, 0};
  view.sel.as_is.clear();
  view.sel.areas.assign(1, r);
  view.sel.anc_r = r.r0;
  view.sel.anc_c = r.c0;
  view.sel.act_r = r.r0;
  view.sel.act_c = r.c0;
  view.sel.mode = SelectMode::Cells;
}

void NormalizeWholeSelection(GridView& view, const model::Sheet& sheet, bool by_address) {
  Selection& s = view.sel;
  if (s.areas.empty() || s.mode != SelectMode::Cells) return;
  bool rows_all = true, cols_all = true;  // every area spans all rows / all columns
  for (const Rect& a : s.areas) {
    rows_all = rows_all && a.r0 == 0 && a.r1 >= sheet.row_limit - 1;
    cols_all = cols_all && a.c0 == 0 && a.c1 >= sheet.col_limit - 1;
  }
  if (rows_all && cols_all) s.mode = SelectMode::All;
  else if (rows_all) s.mode = SelectMode::Cols;
  else if (cols_all) s.mode = SelectMode::Rows;
  // whole rows or columns given by their address (Go To, the Name Box, Select) take in the merged cells they cross, where a
  // click on their header doesn't (Excel 16, measured 2026-12-01: Range("4:4").Select beside B3:C4 merged is 2:4)
  if (!by_address) return;
  for (Rect& a : s.areas) {
    const bool rows = a.c0 == 0 && a.c1 >= sheet.col_limit - 1, cols = a.r0 == 0 && a.r1 >= sheet.row_limit - 1;
    if (rows == cols) continue;
    for (bool grew = true; grew;) {
      grew = false;
      for (const Rect& m : *sheet.merges) {
        uint32_t &lo = rows ? a.r0 : a.c0, &hi = rows ? a.r1 : a.c1;
        const uint32_t m0 = rows ? m.r0 : m.c0, m1 = rows ? m.r1 : m.c1;
        if (m1 < lo || m0 > hi || (m0 >= lo && m1 <= hi)) continue;
        lo = std::min(lo, m0), hi = std::max(hi, m1);
        grew = true;
      }
    }
  }
}

void SetAreasActiveFirst(Selection& sel, std::vector<Rect> areas) {
  if (areas.empty()) return;
  sel.excel_order = areas.size() > 1 ? areas : std::vector<Rect>{};
  std::rotate(areas.begin(), areas.begin() + 1, areas.end());
  sel.as_is.clear();
  sel.areas = std::move(areas);
  sel.anc_r = sel.act_r = sel.areas.back().r0;
  sel.anc_c = sel.act_c = sel.areas.back().c0;
  sel.mode = SelectMode::Cells;
}

namespace {
// the cells every merged cell of the sheet lies in: an area outside them touches none (asked before the merged cells
// are gone through for each of a selection's areas, 100,000 of them when a filter's shown cells are selected)
Rect MergesBounds(const model::Sheet& sheet) {
  Rect all{UINT32_MAX, UINT32_MAX, 0, 0};
  for (const Rect& m : *sheet.merges) all = Rect{std::min(all.r0, m.r0), std::min(all.c0, m.c0), std::max(all.r1, m.r1), std::max(all.c1, m.c1)};
  return all;
}
}  // namespace

void GrowSelectionOverMerges(Selection& sel, const model::Sheet& sheet) {
  if (sel.mode != SelectMode::Cells || sheet.merges->empty()) return;
  const Rect bounds = MergesBounds(sheet);
  auto grow = [&](Rect& a) {
    if (!a.Intersects(bounds)) return;
    if ((a.r0 == 0 && a.r1 >= sheet.row_limit - 1) || (a.c0 == 0 && a.c1 >= sheet.col_limit - 1)) return;  // (whole lines stay as they are)
    if (sel.AsIs(a)) return;
    for (bool changed = true; changed;) {
      changed = false;
      for (const Rect& m : *sheet.merges) {
        if (a.Intersects(m) && !a.Contains(m)) {
          a = a.Union(m);
          changed = true;
        }
      }
    }
  };
  for (Rect& a : sel.areas) grow(a);
  for (Rect& a : sel.excel_order) grow(a);
}

std::vector<Rect> AreasInExcelOrder(const Selection& sel) {
  const auto& e = sel.excel_order;
  const auto& a = sel.areas;
  if (e.size() < 2 || e.size() != a.size() || e.size() > 4096) return a;
  // the same areas in another order (the active one is kept last here), or the active area changed in place (Shift+
  // arrows, Shift+Space): Excel keeps its place in the list (measured by keys: A1:B2,D4:E5, Shift+Down at A1 is
  // A1:B3,D4:E5)
  std::vector<bool> used(a.size(), false);
  std::vector<Rect> out = e;
  size_t missing = SIZE_MAX;
  for (size_t i = 0; i < e.size(); ++i) {
    size_t j = 0;
    while (j < a.size() && (used[j] || !(a[j] == e[i]))) ++j;
    if (j < a.size()) used[j] = true;
    else if (missing == SIZE_MAX) missing = i;
    else return a;
  }
  if (missing != SIZE_MAX) {
    if (used.back()) return a;
    out[missing] = a.back();
  }
  return out;
}

void StepInSelection(const model::Sheet& sheet, GridView& view, int dir, bool tab, const std::function<bool(uint32_t, uint32_t)>& unlocked) {
  // every row or every column hidden: no cell to land on, Enter and Tab leave the active cell where it is (Excel
  // 16, measured: also right after an entry)
  if (dir < 1 || dir > 4 || sheet.rows->Offset(sheet.row_limit) == 0 || sheet.cols->Offset(sheet.col_limit) == 0) return;
  Selection& sel = view.sel;
  if (sel.areas.empty()) return;
  auto merge_at = [&](uint32_t r, uint32_t c) {
    for (const Rect& m : *sheet.merges) {
      if (m.Contains(r, c)) return m;
    }
    return Rect::Cell(r, c);
  };
  // the active cell in a hidden row or column (picked by the Name Box, Go To, a script or a row deleted above it):
  // Enter, Tab and their Shift forms leave it where it is, one cell selected or many (Excel 16, measured by keys
  // 2026-11-28 for one cell: A3, B3 and E3 in hidden row 3, C4 in hidden column C; 2026-12-09 within whole rows,
  // whole columns and the whole sheet, key_diff seed 7961); YCGrid moved within a selection, as far as C100004
  if (sheet.rows->IsHidden(sel.act_r) || sheet.cols->IsHidden(sel.act_c)) return;
  const bool fwd = dir == 1 || dir == 3, down = dir <= 2;
  const Rect s = sel.areas.back(), am = merge_at(sel.act_r, sel.act_c);
  if (sel.areas.size() == 1 && (s.IsCell() || s == am)) {
    // one merged cell selected is a single cell: Enter and Tab leave it from its edges
    const core::CellPos at = CameIn(sheet, sel);  // out of a merged cell along the row or column the keys came in by
    int64_t r = at.row, c = at.col;
    const uint32_t from = sel.TabFrom();
    if (tab) sel.NoteTab(dir == 3, am.c1);
    if (down) {
      const int64_t n = dir == 1 ? sheet.rows->NextVisible(int64_t{am.r1} + 1, +1, sheet.row_limit)
                                 : am.r0 == 0 ? -1 : sheet.rows->NextVisible(int64_t{am.r0} - 1, -1, sheet.row_limit);
      if (n >= 0) r = n;
      if (dir == 1 && !tab && from != UINT32_MAX) {
        // the row typed with Tab: Enter starts the next one, under the active cell's first row, past a merged cell it
        // would land inside of (Excel 16, measured by keys 2026-12-01 around B3:C4 merged: A3, Tab, Enter is A4; B3 or C2,
        // Tab, Enter is C5)
        // (on the last row there is no next one: Enter leaves the active cell where it is, Excel 16, measured by keys
        // 2026-12-04: H1048576 after G1048576, Tab stays at H1048576; key_diff seed 7904)
        const int64_t under = sheet.rows->NextVisible(int64_t{am.r0} + 1, +1, sheet.row_limit);
        if (under >= 0) {
          c = from, r = under;
          for (Rect dm = merge_at(static_cast<uint32_t>(r), from); dm.c0 != from && !(dm.c0 == dm.c1 && dm.r0 == dm.r1); dm = merge_at(static_cast<uint32_t>(r), from)) {
            const int64_t past = sheet.rows->NextVisible(int64_t{dm.r1} + 1, +1, sheet.row_limit);
            if (past < 0) break;
            r = past;
          }
        }
      }
      // up from a table's first data row or its header: the last data row of the column before, wrapping (Excel 16,
      // measured by keys 2026-12-01 in A1:D6: Shift+Enter from B2 or B1 goes to A6, from A2 to D6)
      if (dir == 2 && !tab) {
        for (const model::Table& tb : *sheet.tables) {
          const Rect d = tb.Data();
          if (!tb.range.Contains(sel.act_r, sel.act_c) || sel.act_r > d.r0 || d.r0 > d.r1) continue;
          const int64_t last = sheet.rows->NextVisible(int64_t{d.r1}, -1, sheet.row_limit);
          if (last < static_cast<int64_t>(d.r0)) break;
          // the column before that is shown, from the first shown one the last shown one: with B hidden Shift+Enter
          // from C1 goes to A6, with A hidden from B2 to D6 (Excel 16, measured by keys 2026-12-09, key_diff seed
          // 7963); c - 1 landed in the hidden column
          int64_t pc = c > tb.range.c0 ? sheet.cols->NextVisible(int64_t{c} - 1, -1, sheet.col_limit) : -1;
          if (pc < static_cast<int64_t>(tb.range.c0)) pc = sheet.cols->NextVisible(tb.range.c1, -1, sheet.col_limit);
          if (pc < static_cast<int64_t>(tb.range.c0)) break;
          r = last;
          c = pc;
          break;
        }
      }
    } else {
      const int64_t n = dir == 3 ? sheet.cols->NextVisible(int64_t{am.c1} + 1, +1, sheet.col_limit)
                                 : am.c0 == 0 ? -1 : sheet.cols->NextVisible(int64_t{am.c0} - 1, -1, sheet.col_limit);
      if (n >= 0) c = n;
    }
    if (r != at.row || c != at.col) {
      // Shift+F8's Add to Selection: the areas from before stay, the active cell is an area of its own
      std::vector<Rect> keep;
      if (view.add_mode) keep.assign(sel.areas.begin(), sel.areas.begin() + std::min(view.add_keep, sel.areas.size()));
      SelectLanding(sheet, view, r, c);
      if (!keep.empty()) sel.areas.insert(sel.areas.begin(), keep.begin(), keep.end());
    }
    if (tab) sel.NoteTabDone();
    // an Enter that moved nowhere (Shift+Enter in row 1) keeps the row Tab typed: the next Enter still starts the next
    // row under its first cell (Excel 16, measured by keys: B1, Tab, Shift+Enter, Enter is B2; key_diff seed 16701)
    else if (r != at.row || c != at.col) sel.tab_from = UINT32_MAX;
    EnsureVisible(sheet, view, sel.act_r, sel.act_c);
    return;
  }
  // within the selection, which stays: down its columns or along its rows, whole rows and columns over their whole
  // length (Excel 16, measured by keys 2026-12-01: Shift+Enter from A3 of 3:4 goes to XFD4, an entry ended with Enter
  // in G9 of A:G to G10; they were walked within the used range, and an entry in an empty A:G went back to A1), past
  // hidden rows and columns and the inside of merged cells, and from one area's end to the next area
  int64_t r = sel.act_r, c = sel.act_c;
  Rect a = s;
  size_t areas_left = sel.areas.size();
  // the first / last shown line of lo..hi from there on, or -1
  auto shown = [](const model::DimIndex& d, int64_t from, int step, int64_t lo, int64_t hi) -> int64_t {
    if (from < lo || from > hi) return -1;
    const int64_t n = d.NextVisible(from, step, hi + 1);
    return n < lo || n > hi ? -1 : n;
  };
  // an area whose rows or columns are all hidden has no cell to land on
  if (sel.areas.size() == 1 && (shown(*sheet.rows, a.r0, 1, a.r0, a.r1) < 0 || shown(*sheet.cols, a.c0, 1, a.c0, a.c1) < 0)) return;
  for (int guard = 0; guard < 100000; ++guard) {
    // backwards the cells are passed one by one, a merged cell taken at its first one (measured by keys 2026-12-01: Shift+Tab
    // over B2:D5 with B3:C4 merged: D5 C5 B5 D4 D3 B3 D2); from its first cell the step leaves it whole
    const Rect mm = merge_at(static_cast<uint32_t>(r), static_cast<uint32_t>(c));
    const Rect m = fwd || (mm.r0 == r && mm.c0 == c) ? mm : Rect::Cell(static_cast<uint32_t>(r), static_cast<uint32_t>(c));
    bool wrap = false;
    if (down) {
      int64_t n = shown(*sheet.rows, fwd ? int64_t{m.r1} + 1 : int64_t{m.r0} - 1, fwd ? 1 : -1, a.r0, a.r1);
      if (n < 0) {
        n = shown(*sheet.rows, fwd ? a.r0 : a.r1, fwd ? 1 : -1, a.r0, a.r1);
        int64_t k = shown(*sheet.cols, fwd ? c + 1 : c - 1, fwd ? 1 : -1, a.c0, a.c1);
        if (k < 0) wrap = true, k = shown(*sheet.cols, fwd ? a.c0 : a.c1, fwd ? 1 : -1, a.c0, a.c1);
        if (k >= 0) c = k;
      }
      if (n >= 0) r = n;
    } else {
      int64_t n = shown(*sheet.cols, fwd ? int64_t{m.c1} + 1 : int64_t{m.c0} - 1, fwd ? 1 : -1, a.c0, a.c1);
      if (n < 0) {
        n = shown(*sheet.cols, fwd ? a.c0 : a.c1, fwd ? 1 : -1, a.c0, a.c1);
        int64_t k = shown(*sheet.rows, fwd ? r + 1 : r - 1, fwd ? 1 : -1, a.r0, a.r1);
        if (k < 0) wrap = true, k = shown(*sheet.rows, fwd ? a.r0 : a.r1, fwd ? 1 : -1, a.r0, a.r1);
        if (k >= 0) r = k;
      }
      if (n >= 0) c = n;
    }
    if (wrap && sel.areas.size() > 1) {
      if (areas_left-- == 0) break;
      if (fwd) std::rotate(sel.areas.begin(), sel.areas.begin() + 1, sel.areas.end());
      else std::rotate(sel.areas.rbegin(), sel.areas.rbegin() + 1, sel.areas.rend());
      a = sel.areas.back();
      r = fwd ? a.r0 : a.r1;
      c = fwd ? a.c0 : a.c1;
      const int64_t sr = shown(*sheet.rows, r, fwd ? 1 : -1, a.r0, a.r1), sc = shown(*sheet.cols, c, fwd ? 1 : -1, a.c0, a.c1);
      if (sr >= 0) r = sr;
      if (sc >= 0) c = sc;
      sel.anc_r = a.r0;
      sel.anc_c = a.c0;
    }
    if (r == sel.act_r && c == sel.act_c) break;  // all the way round: nothing else to land on
    const Rect dm = merge_at(static_cast<uint32_t>(r), static_cast<uint32_t>(c));
    // a merged cell the area cuts is passed over whole (measured by keys 2026-12-01: F:F over F2:G3 merged, Enter from F1 is F4)
    const bool cut = !a.Contains(dm);
    // (cells selected across part of one land on its first cell when the selection holds it: Enter, Tab and Shift+Enter
    // over B3:B6 or A3:B6 with B3:C4 merged reach B3; Excel 16, measured by keys 2026-12-08, key_diff seed 7951). The
    // area decides, not the selection's mode: F:F beside F2:G3 merged and selected is cells of several kinds, and
    // Enter from F1 still goes to F4 (measured, tests.test_excel_keys case 2940)
    const bool a_whole = (a.r0 == 0 && a.r1 >= sheet.row_limit - 1) || (a.c0 == 0 && a.c1 >= sheet.col_limit - 1);
    // a protected sheet: its unlocked cells only (Excel 16, measured by keys 2026-12-12, finder f17-19: Tab in B5:E5 with
    // only B5 unlocked stays at B5; within A1:D6 from B2 it goes to B3)
    if (dm.r0 == r && dm.c0 == c && (!cut || !a_whole) && !sheet.rows->IsHidden(r) && !sheet.cols->IsHidden(c) &&
        (!unlocked || unlocked(static_cast<uint32_t>(r), static_cast<uint32_t>(c)))) {
      break;
    }
    // whole columns (rows) land in it and leave it for the cell under it (to its right), whichever way the step goes:
    // Shift+Enter from F4 of B:F over F2:G3 merged stays at F4, from B5 of B:B over B3:C4 at B5 (Excel 16, measured by
    // keys 2026-12-07, key_diff seed 7936). Whole rows stepped back pass it over instead: Shift+Tab or Shift+Enter from
    // D4 of 4:4 over B3:C4 merged goes to A4 (measured by keys 2026-12-07, key_diff seed 7939)
    // Whole rows stepped down by Enter leave it for the cell under it too, in the column the step reached: Enter from B8
    // of 4:8 over B3:C4 merged goes to C5, from A8 to B5, where Tab goes on to its right (Excel 16, measured by keys
    // 2026-12-15, key_diff seed 13301)
    if (cut && (sel.mode == SelectMode::Cols || (sel.mode == SelectMode::Rows && fwd)) && !sheet.rows->IsHidden(r) && !sheet.cols->IsHidden(c)) {
      const bool cols = sel.mode == SelectMode::Cols;
      const bool under = cols || (!tab && int64_t{dm.r1} + 1 <= int64_t{a.r1});
      if (under && dm.r1 + 1 < sheet.row_limit) r = dm.r1 + 1;
      else if (!under && dm.c1 + 1 < sheet.col_limit) c = dm.c1 + 1;
      break;
    }
  }
  if (unlocked && !unlocked(static_cast<uint32_t>(r), static_cast<uint32_t>(c))) return;  // (no unlocked cell reached)
  sel.act_r = static_cast<uint32_t>(r);
  sel.act_c = static_cast<uint32_t>(c);
  EnsureVisible(sheet, view, sel.act_r, sel.act_c);
}

void WalkSelectable(const model::Sheet& sheet, GridView& view, int dir, bool home, const std::function<bool(uint32_t, uint32_t)>& selectable) {
  if (!selectable || (!dir && !home)) return;
  Selection& sel = view.sel;
  const uint32_t r = sel.act_r, c = sel.act_c;
  Rect area = sheet.has_used ? sheet.used : Rect::Cell(r, c);
  area = area.Union(Rect::Cell(r, c));
  const bool by_cols = dir == 1 || dir == 2, back = dir == 2 || dir == 4;
  const uint64_t h = area.Rows(), w = area.Cols(), n = h * w;
  const uint64_t at = home ? n - 1 : by_cols ? uint64_t{c - area.c0} * h + (r - area.r0) : uint64_t{r - area.r0} * w + (c - area.c0);
  for (uint64_t k = 1; k <= n && k < 4000000; ++k) {
    const uint64_t i = back ? (at + n - k % n) % n : (at + k) % n;
    const uint32_t rr = area.r0 + static_cast<uint32_t>(by_cols ? i % h : i / w), cc = area.c0 + static_cast<uint32_t>(by_cols ? i / h : i % w);
    if (!selectable(rr, cc) || sheet.rows->IsHidden(rr) || sheet.cols->IsHidden(cc)) continue;
    Rect m = Rect::Cell(rr, cc);
    for (const Rect& mm : *sheet.merges) {
      if (mm.Contains(rr, cc)) m = mm;
    }
    if (m.r0 != rr || m.c0 != cc) continue;
    sel.areas.assign(1, m);
    sel.anc_r = sel.act_r = rr;
    sel.anc_c = sel.act_c = cc;
    sel.mode = SelectMode::Cells;
    EnsureVisible(sheet, view, rr, cc);
    break;
  }
}

bool TabTarget(const model::Sheet& sheet, uint32_t r, uint32_t c, bool back, const std::function<bool(uint32_t, uint32_t)>& unlocked,
               const std::function<bool(uint32_t, uint32_t)>& selectable, uint32_t* nr, uint32_t* nc, int64_t* add_row) {
  *add_row = -1;
  if (unlocked) {
    // a protected sheet: the next / previous unlocked cell, in reading order, wrapping
    Rect area = sheet.has_used ? sheet.used : Rect::Cell(r, c);
    area = area.Union(Rect::Cell(r, c));
    const uint64_t w = area.Cols(), n = static_cast<uint64_t>(area.Rows()) * w;
    const uint64_t at = static_cast<uint64_t>(r - area.r0) * w + (c - area.c0);
    for (uint64_t k = 1; k <= n && k < 4000000; ++k) {
      const uint64_t i = back ? (at + n - k % n) % n : (at + k) % n;
      const uint32_t rr = area.r0 + static_cast<uint32_t>(i / w), cc = area.c0 + static_cast<uint32_t>(i % w);
      if (unlocked(rr, cc) && (!selectable || selectable(rr, cc))) {
        *nr = rr, *nc = cc;
        return true;
      }
    }
    return false;
  }
  // a table: along its rows, from its last column to the next row's first and back; its last cell adds a row
  for (const model::Table& tb : *sheet.tables) {
    const Rect body(tb.header ? tb.range.r0 : tb.Data().r0, tb.range.c0, tb.Data().r1, tb.range.c1);
    if (!body.Contains(r, c) || (body.c0 == body.c1 && body.r0 == body.r1)) continue;
    // its first and last columns shown: with A hidden, Shift+Tab from B1 or B2 goes to the last cell and from B6 to D5
    // (Excel 16, measured by keys 2026-12-09, key_diff seed 7961); taken from A, B stayed where it was
    const int64_t first_c = sheet.cols->NextVisible(body.c0, +1, sheet.col_limit), last_c = sheet.cols->NextVisible(body.c1, -1, sheet.col_limit);
    if (first_c < static_cast<int64_t>(body.c0) || first_c > static_cast<int64_t>(body.c1) || last_c < first_c) return false;
    const uint32_t c0 = static_cast<uint32_t>(first_c), c1 = static_cast<uint32_t>(last_c);
    if (!back && c == c1 && r == body.r1) {
      // a totals row under it too: the new row goes in above it, the totals moving down (Excel 16, measured by keys)
      if (body.r1 + 1 >= sheet.row_limit) return false;
      *add_row = tb.id;
      *nr = body.r1 + 1, *nc = c0;
      return true;
    }
    if (!back && c == c1) {
      const int64_t n = sheet.rows->NextVisible(int64_t{r} + 1, +1, sheet.row_limit);
      if (n < 0 || n > body.r1) return false;
      *nr = static_cast<uint32_t>(n), *nc = c0;
      return true;
    }
    if (back && c == c0 && r <= tb.Data().r0) {
      // back from the first cell (the header's too) goes to the last one (Excel 16, measured by keys 2026-12-01)
      const int64_t n = sheet.rows->NextVisible(int64_t{body.r1}, -1, sheet.row_limit);
      if (n < static_cast<int64_t>(tb.Data().r0)) return false;
      *nr = static_cast<uint32_t>(n), *nc = c1;
      return true;
    }
    if (back && c == c0 && r > body.r0) {
      const int64_t n = sheet.rows->NextVisible(int64_t{r} - 1, -1, sheet.row_limit);
      if (n < static_cast<int64_t>(body.r0)) return false;
      *nr = static_cast<uint32_t>(n), *nc = c1;
      return true;
    }
    return false;
  }
  return false;
}

void EnsureVisible(const model::Sheet& sheet, GridView& view, uint32_t r, uint32_t c) {
  // the scale the grid was last drawn with: Dpi() outside a frame (scripts, Python requests run before NewFrame) can
  // be the unscaled 1.0, which made the window look wider than it is and left the cell off the screen
  const double sc = view.px_scale > 0 ? view.px_scale : static_cast<double>(Dpi()) * view.zoom;
  const ImRect& cells = view.cells_rect;
  const uint32_t fr = view.FrozenRowEnd(), fc = view.FrozenColEnd();
  // cells in the frozen area are always visible (split panes scroll like the main pane)
  if (view.split || view.freeze_rows == 0 || r >= fr) {
    const int64_t frozen_px = view.freeze_rows ? sheet.rows->Offset(fr) - sheet.rows->Offset(view.frozen_top) : 0;
    const int64_t view_b = static_cast<int64_t>(std::max(1.0f, cells.GetHeight()) / sc) - frozen_px;
    if (static_cast<int64_t>(r) < view.v.first) {
      view.v.first = r;
    } else {
      const int64_t bottom = sheet.rows->Offset(r + 1) - sheet.rows->Offset(view.v.first);
      if (bottom > view_b) {
        // minimal scrolling: make r the last row
        int64_t first = r;
        int64_t acc = sheet.rows->Size(r);
        while (first > static_cast<int64_t>(view.split ? 0 : fr) && acc + sheet.rows->Size(first - 1) <= view_b) acc += sheet.rows->Size(--first);
        view.v.first = first;
      }
    }
  }
  const bool tee = view.TLayout();
  const int64_t mir_px = tee ? static_cast<int64_t>(view.mirror_w / sc) : 0;
  if (tee && c < view.frozen_left) {
    // the T layout's left pane ends at column frozen_left - 1 - s, s being how far the main pane is scrolled
    int64_t s = std::max<int64_t>(0, view.h.first - fc);
    if (static_cast<int64_t>(c) > int64_t{view.frozen_left} - 1 - s) {
      s = int64_t{view.frozen_left} - 1 - c;  // hidden next to the frozen columns: it becomes the last one
    } else {
      // cut off at the window's left edge: scroll outward until it fits
      while (s < int64_t{view.frozen_left} - 1 - static_cast<int64_t>(c) &&
             sheet.cols->Offset(int64_t{view.frozen_left} - s) - sheet.cols->Offset(c) > mir_px)
        ++s;
    }
    view.h.first = fc + s;
  } else if (view.split || view.freeze_cols == 0 || c >= fc) {
    const int64_t frozen_px = view.freeze_cols ? sheet.cols->Offset(fc) - sheet.cols->Offset(view.frozen_left) : 0;
    const int64_t view_b = static_cast<int64_t>(std::max(1.0f, cells.GetWidth()) / sc) - frozen_px - mir_px;
    if (static_cast<int64_t>(c) < view.h.first) {
      view.h.first = c;
    } else {
      const int64_t right = sheet.cols->Offset(c + 1) - sheet.cols->Offset(view.h.first);
      if (right > view_b) {
        int64_t first = c;
        int64_t acc = sheet.cols->Size(c);
        while (first > static_cast<int64_t>(view.split ? 0 : fc) && acc + sheet.cols->Size(first - 1) <= view_b) acc += sheet.cols->Size(--first);
        view.h.first = first;
      }
    }
  }
}

namespace {

// AutoComplete leaves out a list's header (Excel 16, measured on 24 lists): the first row of the list a column's
// entries are in is one when, across the region around it, it holds text (or nothing) over a row with something else
// in some column, or formatted unlike that row, as Sort guesses a header. The cell being typed counts as empty.
bool ListHeaderRow(const model::Sheet& sheet, const model::StyleTable& styles, uint32_t top, uint32_t col, uint32_t edit_r) {
  if (uint64_t{top} + 1 >= sheet.row_limit) return false;
  const Rect reg = engine::CurrentRegion(sheet, top, col);
  bool any_text = false, second_other = false, styled = false;
  for (uint32_t c = reg.c0; c <= reg.c1 && c - reg.c0 < 256; ++c) {
    const core::Value& v1 = sheet.GetValue(top, c);
    if (!v1.IsString() && !v1.IsEmpty()) return false;  // a number in the first row: no header
    any_text = any_text || v1.IsString();
    const core::Value& v2 = sheet.GetValue(top + 1, c);
    second_other = second_other || (!(top + 1 == edit_r && c == col) && !v2.IsString() && !v2.IsEmpty());
    const model::Style& s1 = styles.Get(sheet.GetStyle(top, c));
    const model::Style& s2 = styles.Get(sheet.GetStyle(top + 1, c));
    styled = styled || s1.bold != s2.bold || s1.italic != s2.italic || s1.underline != s2.underline || s1.fill_color != s2.fill_color ||
             s1.font_color != s2.font_color;
  }
  return any_text && (second_other || styled);
}

// references in the formula (colored boxes while editing)
struct RefBox {
  Rect rect;
  ImU32 color;
  bool pointing = false;  // the reference being pointed with the mouse or arrow keys: draw a marching dashed box (like Excel)
  int begin = -1, end = -1;  // where its text is in the formula (a drag on the box rewrites that text)
};

}  // namespace

// the references of a formula's text in order, with where each is in the text: every word outside strings (sheet
// names, brackets and ranges included) that isn't a function name and parses as one reference
std::vector<FormulaRefSpan> FormulaRefSpans(const std::string& text, const formula::SheetResolver* res, core::CellPos origin, bool r1c1) {
  std::vector<FormulaRefSpan> out;
  // one color for each different reference (Excel: =A1+B1+A1 has two boxes, both "A1" blue)
  for (const formula::RefSpan& sp : formula::FindRefSpans(text, origin, res, r1c1))
    out.push_back({sp.begin, sp.end, sp.ref.sheet, sp.ref.rect, kRefColors[static_cast<size_t>(sp.group) % std::size(kRefColors)]});
  return out;
}

namespace {

std::vector<RefBox> FormulaRefBoxes(const engine::Snapshot& snap, EditState& edit, uint32_t sheet_id) {
  std::vector<RefBox> out;
  // "=", or "+" / "-" (keypad users start formulas so)
  if (!edit.active || edit.text.empty() || !(edit.text[0] == '=' || edit.text[0] == '+' || edit.text[0] == '-')) {
    if (!edit.active) edit.ref_spans.clear();
    return out;
  }
  engine::WorkbookResolver res(snap.wb);
  const core::CellPos origin{edit.r, edit.c};
  const std::vector<FormulaRefSpan> spans = FormulaRefSpans(edit.text, &res, origin, edit.r1c1);
  if (sheet_id == edit.sheet) {  // the edit box colors the text of each reference
    edit.ref_spans = spans;
    edit.ref_spans_text = edit.text;
  }
  for (const FormulaRefSpan& sp : spans) {
    const uint32_t sid = sp.sheet < 0 ? edit.sheet : static_cast<uint32_t>(sp.sheet);
    if (sid != sheet_id) continue;
    // one box per different reference
    bool dup = false;
    for (RefBox& o : out) {
      if (o.rect == sp.rect && o.color == sp.color) {
        dup = true;
        if (edit.ref_begin >= 0 && sp.begin == edit.ref_begin) o.pointing = true, o.begin = sp.begin, o.end = sp.end;
      }
    }
    if (dup) continue;
    RefBox b{sp.rect, sp.color};
    b.begin = sp.begin;
    b.end = sp.end;
    b.pointing = edit.ref_begin >= 0 && sp.begin == edit.ref_begin;
    out.push_back(b);
  }
  return out;
}


}  // namespace

// the sheet tabs, the add-sheet button and the splitter of the bottom row; returns where the horizontal scroll bar starts
static float DrawSheetTabs(TabBarIO* tabs, const ImRect& bottom, GridActions& act) {
  ImDrawList* dl = ImGui::GetWindowDrawList();
  ImGuiIO& io = ImGui::GetIO();
  const Theme& t = T();
  ImGui::PushFont(F().ui, F().ui_size);
  const float ratio = tabs->split_ratio ? *tabs->split_ratio : 0.55f;
  const float tabs_w = std::clamp(bottom.GetWidth() * ratio, S(140), std::max(S(140), bottom.GetWidth() - S(120)));
  tabs->bar_rect = ImRect(bottom.Min, ImVec2(bottom.Min.x + tabs_w, bottom.Max.y));
  float x = bottom.Min.x + S(8);
  // left/right scroll arrows: scroll the tabs (index of the first tab shown)
  float* first = tabs->first_tab_scroll;
  for (int k = 0; k < 2; ++k) {
    const ImRect ar(ImVec2(x + S(16) * static_cast<float>(k), bottom.Min.y + S(4)), ImVec2(x + S(16) * static_cast<float>(k + 1), bottom.Max.y - S(4)));
    ImGui::SetCursorScreenPos(ar.Min);
    ImGui::PushID(1000 + k);
    if (ImGui::InvisibleButton("##tabscroll", ar.GetSize(), ImGuiButtonFlags_MouseButtonLeft | ImGuiButtonFlags_MouseButtonRight) && first &&
        !ImGui::IsMouseReleased(ImGuiMouseButton_Right)) {
      // Ctrl+click: to the first / last sheet (Excel)
      const float last = static_cast<float>(std::max<size_t>(1, tabs->tabs.size()) - 1);
      *first = io.KeyCtrl ? (k == 0 ? 0.0f : last) : std::clamp(*first + (k == 0 ? -1.0f : 1.0f), 0.0f, last);
    }
    // right-click on the arrows: the Activate list of every sheet (Excel)
    if (ImGui::IsItemClicked(ImGuiMouseButton_Right)) tabs->activate_list = true;
    ui::NoteUiItem(k == 0 ? "##tabscroll_left" : "##tabscroll_right", ar);
    if (ImGui::IsItemHovered()) dl->AddRectFilled(ar.Min, ar.Max, IM_COL32(0xE0, 0xE0, 0xE0, 255));
    ImGui::PopID();
    DrawArrow(dl, ar.GetCenter(), k == 0 ? 2 : 3, S(3.5f), t.scroll_arrow);
  }
  x += S(36);
  dl->PushClipRect(ImVec2(x, bottom.Min.y), ImVec2(bottom.Min.x + tabs_w - S(8), bottom.Max.y), true);
  int docked = 0;
  for (const auto& tb : tabs->tabs) docked += tb.floating ? 0 : 1;
  const size_t first_idx = first ? static_cast<size_t>(std::clamp(*first, 0.0f, static_cast<float>(tabs->tabs.size() ? tabs->tabs.size() - 1 : 0))) : 0;
  static int64_t drag_tab = -1;
  std::vector<ImRect> tab_rects(tabs->tabs.size());
  for (size_t i = first_idx; i < tabs->tabs.size(); ++i) {
    const SheetTab& tb = tabs->tabs[i];
    const std::string label = tb.floating ? tb.name + " ↗" : tb.name;
    const bool renaming = tabs->renaming == static_cast<int64_t>(tb.id) && tabs->rename_buf;
    const float tw = renaming ? std::max(ImGui::CalcTextSize(tabs->rename_buf).x + S(16), S(80)) : ImGui::CalcTextSize(label.c_str()).x;
    const ImRect tr(ImVec2(x, bottom.Min.y + 1), ImVec2(x + tw + S(24), bottom.Max.y - S(2)));
    tab_rects[i] = tr;
    if (renaming) {
      // the name is edited on the tab, as in Excel
      tabs->rename_drawn = true;
      dl->AddRectFilled(tr.Min, tr.Max, t.sheettab_active_bg);
      ImGui::SetCursorScreenPos(ImVec2(tr.Min.x + S(6), tr.GetCenter().y - ImGui::GetFrameHeight() * 0.5f));
      if (tabs->rename_focus) {
        ImGui::SetKeyboardFocusHere();
        tabs->rename_focus = false;
      }
      ImGui::SetNextItemWidth(tr.GetWidth() - S(12));
      ImGui::PushID(static_cast<int>(tb.id));
      const bool enter = ImGui::InputText("##tabname", tabs->rename_buf, tabs->rename_cap, ImGuiInputTextFlags_EnterReturnsTrue | ImGuiInputTextFlags_AutoSelectAll);
      ImGui::PopID();
      if (enter) tabs->rename_commit = true;
      else if (ImGui::IsItemDeactivated() && ImGui::IsKeyPressed(ImGuiKey_Escape)) tabs->rename_cancel = true;
      else if (ImGui::IsItemDeactivated()) tabs->rename_commit = true;  // a click elsewhere keeps the new name
      x = tr.Max.x + 1;
      continue;
    }
    ImGui::SetCursorScreenPos(tr.Min);
    ImGui::PushID(static_cast<int>(tb.id));
    ImGui::InvisibleButton("##sheettab", tr.GetSize(), ImGuiButtonFlags_MouseButtonLeft | ImGuiButtonFlags_MouseButtonRight);
    // tests find a tab by its sheet's name (ui.items), only when a person can see it
    if (tr.Max.x <= bottom.Min.x + tabs_w - S(8)) ui::NoteUiItem((tb.name + "##sheettab").c_str(), tr);
    const bool hovered = ImGui::IsItemHovered();
    const bool active = !tb.floating && tabs->active == tb.id;
    const bool grouped = std::find(tabs->selected.begin(), tabs->selected.end(), tb.id) != tabs->selected.end();
    if (ImGui::IsItemActivated() && ImGui::IsMouseClicked(ImGuiMouseButton_Left)) {
      if (tb.floating) tabs->activate_floating = tb.id;
      else if (io.KeyCtrl && !io.KeyShift) tabs->group_toggle = tb.id;  // Ctrl+click: group / ungroup this sheet (Excel)
      else if (io.KeyShift && !io.KeyCtrl) tabs->group_extend = tb.id;  // Shift+click: the sheets from the active one to here
      else tabs->activate = tb.id;
      act.clicked = true;
      // Ctrl held from the press is Excel's way to copy a sheet (hold Ctrl, drag the tab); a Ctrl+click that doesn't move
      // only groups it
      if (!io.KeyShift) drag_tab = tb.id;
    }
    if (ImGui::IsItemClicked(ImGuiMouseButton_Right)) {
      // a grouped tab keeps the group (its menu offers Ungroup Sheets)
      if (!tb.floating && !grouped) tabs->activate = tb.id;
      tabs->context = tb.id;
    }
    if (hovered && ImGui::IsMouseDoubleClicked(ImGuiMouseButton_Left)) {
      if (tb.floating) tabs->redock = tb.id;
      else tabs->rename = tb.id;
    }
    if (ImGui::IsItemActive() && !tb.floating && docked > 1 && io.MousePos.y < tabs->bar_rect.Min.y - S(16)) tabs->tear_off = tb.id;
    if (ImGui::IsItemActive() && !tb.floating) {
      const bool out = io.MousePos.y < tabs->bar_rect.Min.y - S(4);
      ImGui::SetMouseCursor(out && docked > 1 ? ImGuiMouseCursor_ResizeAll : ImGuiMouseCursor_Arrow);
    }
    ImGui::PopID();
    // like Excel: an inactive tab with a color is filled with it (its name in black or white, whichever reads), the
    // active one shows the color as an underline
    ImU32 tab_text = 0;
    if (grouped && !active) {
      dl->AddRectFilled(tr.Min, tr.Max, t.sheettab_active_bg);  // a grouped sheet's tab is white too (Excel)
      tab_text = t.sheettab_active_text;
      if (tb.color) dl->AddRectFilled(ImVec2(tr.Min.x + S(8), tr.Max.y - S(3)), ImVec2(tr.Max.x - S(8), tr.Max.y), ToCol(tb.color), S(1.5f));
    } else if (tb.color && !active) {
      const ImU32 fill = ToCol(tb.color);
      dl->AddRectFilled(tr.Min, tr.Max, fill);
      const float lum = 0.299f * static_cast<float>(fill & 0xFF) + 0.587f * static_cast<float>((fill >> 8) & 0xFF) + 0.114f * static_cast<float>((fill >> 16) & 0xFF);
      tab_text = lum < 140.0f ? IM_COL32_WHITE : IM_COL32_BLACK;
    }
    if (active) {
      dl->AddRectFilled(tr.Min, tr.Max, t.sheettab_active_bg);
      dl->AddRectFilled(ImVec2(tr.Min.x + S(8), tr.Max.y - S(3)), ImVec2(tr.Max.x - S(8), tr.Max.y), tb.color ? ToCol(tb.color) : t.accent, S(1.5f));
    } else if (hovered && !tb.color && !grouped) {
      dl->AddRectFilled(tr.Min, tr.Max, IM_COL32(0xE6, 0xE6, 0xE6, 255));
    }
    ImFont* f = active ? F().ui_bold : F().ui;
    dl->AddText(f, ImGui::GetFontSize(), ImVec2(tr.Min.x + S(12), tr.GetCenter().y - ImGui::GetFontSize() * 0.5f),
                active ? t.sheettab_active_text : tab_text ? tab_text : (tb.floating ? IM_COL32(0x80, 0x80, 0x80, 255) : t.sheettab_text), label.c_str());
    dl->AddRectFilled(ImVec2(tr.Max.x, tr.Min.y + S(5)), ImVec2(tr.Max.x + 1, tr.Max.y - S(5)), t.sheettab_border);
    x = tr.Max.x + 1;
  }
  // the active sheet's tab is kept in view (Excel): a sheet activated by a command, Python or Ctrl+PgDn scrolls the tabs
  if (first && drag_tab < 0) {
    static uint32_t shown_active = 0;
    if (tabs->active != shown_active) {
      for (size_t i = 0; i < tabs->tabs.size(); ++i) {
        if (tabs->tabs[i].id != tabs->active) continue;
        if (i < first_idx) {
          *first = static_cast<float>(i);
        } else if (tab_rects[i].Max.x > bottom.Min.x + tabs_w - S(8) && i > first_idx) {
          *first += 1.0f;  // one tab a frame until it fits
          RequestRedrawIn(0.0);
          break;
        }
        shown_active = tabs->active;
      }
    }
  }
  // drag to reorder: which tab it is dropped on
  if (drag_tab >= 0) {
    if (ImGui::IsMouseDown(ImGuiMouseButton_Left)) {
      if (io.MousePos.y >= tabs->bar_rect.Min.y - S(4) && io.MouseDragMaxDistanceSqr[0] > S(6) * S(6)) {
        for (size_t i = first_idx; i < tab_rects.size(); ++i) {
          if (io.MousePos.x >= tab_rects[i].Min.x && io.MousePos.x < tab_rects[i].Max.x) {
            dl->AddTriangleFilled(ImVec2(tab_rects[i].Min.x - S(4), bottom.Min.y), ImVec2(tab_rects[i].Min.x + S(4), bottom.Min.y),
                                  ImVec2(tab_rects[i].Min.x, bottom.Min.y + S(6)), IM_COL32(0x30, 0x30, 0x30, 255));
          }
        }
        if (!tab_rects.empty() && io.MousePos.x >= tab_rects.back().Max.x && io.MousePos.x < tabs->bar_rect.Max.x) {
          const float ex = tab_rects.back().Max.x;
          dl->AddTriangleFilled(ImVec2(ex - S(4), bottom.Min.y), ImVec2(ex + S(4), bottom.Min.y), ImVec2(ex, bottom.Min.y + S(6)), IM_COL32(0x30, 0x30, 0x30, 255));
        }
        // Ctrl: a copy (Excel's page with a +)
        if (io.KeyCtrl) {
          const ImVec2 m = io.MousePos + ImVec2(S(12), S(10));
          dl->AddRectFilled(m, m + ImVec2(S(12), S(14)), IM_COL32_WHITE);
          dl->AddRect(m, m + ImVec2(S(12), S(14)), IM_COL32(0x30, 0x30, 0x30, 255));
          dl->AddText(m + ImVec2(S(2), 0), IM_COL32(0x30, 0x30, 0x30, 255), "+");
        }
      }
    } else {
      if (io.MousePos.y >= tabs->bar_rect.Min.y - S(4) && io.MouseDragMaxDistanceSqr[0] > S(6) * S(6)) {
        for (size_t i = first_idx; i < tab_rects.size(); ++i) {
          if (io.MousePos.x >= tab_rects[i].Min.x && io.MousePos.x < tab_rects[i].Max.x && (tabs->tabs[i].id != drag_tab || io.KeyCtrl)) {
            tabs->move_from = drag_tab;
            tabs->move_to = static_cast<int64_t>(i);
          }
        }
        // dropped past the last tab: it goes to the end
        if (tabs->move_from < 0 && !tab_rects.empty() && io.MousePos.x >= tab_rects.back().Max.x && io.MousePos.x < tabs->bar_rect.Max.x) {
          tabs->move_from = drag_tab;
          tabs->move_to = static_cast<int64_t>(tab_rects.size());
        }
        tabs->move_copy = tabs->move_from >= 0 && io.KeyCtrl;
      }
      drag_tab = -1;
    }
  }
  {
    const ImRect ar(ImVec2(x + S(4), bottom.Min.y + S(3)), ImVec2(x + S(26), bottom.Max.y - S(3)));
    ImGui::SetCursorScreenPos(ar.Min);
    if (ImGui::InvisibleButton("##addsheet", ar.GetSize())) tabs->add_sheet = true;
    if (ImGui::IsItemHovered()) {
      dl->AddRectFilled(ar.Min, ar.Max, IM_COL32(0xE0, 0xE0, 0xE0, 255), S(11));
      ImGui::SetTooltip(TR("New Sheet (Shift+F11)"));
    }
    dl->AddCircle(ar.GetCenter(), S(8), t.scroll_arrow, 0, 1.2f);
    dl->AddRectFilled(ImVec2(ar.GetCenter().x - S(4), ar.GetCenter().y - S(0.6f)), ImVec2(ar.GetCenter().x + S(4), ar.GetCenter().y + S(0.6f)), t.scroll_arrow);
    dl->AddRectFilled(ImVec2(ar.GetCenter().x - S(0.6f), ar.GetCenter().y - S(4)), ImVec2(ar.GetCenter().x + S(0.6f), ar.GetCenter().y + S(4)), t.scroll_arrow);
  }
  dl->PopClipRect();
  const ImRect sp(ImVec2(bottom.Min.x + tabs_w - S(6), bottom.Min.y), ImVec2(bottom.Min.x + tabs_w + S(2), bottom.Max.y));
  ImGui::SetCursorScreenPos(sp.Min);
  ImGui::InvisibleButton("##splitter", sp.GetSize());
  if (ImGui::IsItemHovered() || ImGui::IsItemActive()) ImGui::SetMouseCursor(ImGuiMouseCursor_ResizeEW);
  if (ImGui::IsItemActive() && tabs->split_ratio) *tabs->split_ratio = std::clamp(*tabs->split_ratio + io.MouseDelta.x / std::max(1.0f, bottom.GetWidth()), 0.15f, 0.85f);
  for (int i = 0; i < 3; ++i) dl->AddCircleFilled(ImVec2(sp.GetCenter().x, bottom.GetCenter().y + S(4) * static_cast<float>(i - 1)), S(1.1f), t.scroll_arrow);
  ImGui::PopFont();
  return sp.Max.x + S(2);
}

GridResult DrawGrid(const engine::Snapshot& snap, const model::Sheet& sheet, GridView& view, EditState& edit, const ImRect& outer,
                    const GridOptions& opt, TabBarIO* tabs) {
  // outline (grouped rows / columns): bars and buttons in a gutter left of the row numbers and above the column letters
  const int row_levels = opt.show_headings && opt.show_outline ? sheet.rows->MaxLevel() : 0, col_levels = opt.show_headings && opt.show_outline ? sheet.cols->MaxLevel() : 0;
  const float lvl_w = std::floor(S(16));
  const float gutter_w = row_levels ? lvl_w * static_cast<float>(row_levels + 1) + S(2) : 0.0f;
  const float gutter_h = col_levels ? lvl_w * static_cast<float>(col_levels + 1) + S(2) : 0.0f;
  const ImRect rect(ImVec2(outer.Min.x + gutter_w, outer.Min.y + gutter_h), outer.Max);
  GridResult result;
  GridActions& act = result.act;
  ImDrawList* dl = ImGui::GetWindowDrawList();
  ImGuiIO& io = ImGui::GetIO();
  const Theme& t = T();
  const double sc = static_cast<double>(Dpi()) * view.zoom;
  const float zoomf = view.zoom;
  const model::StyleTable& styles = *snap.wb.styles;
  const int64_t row_limit = sheet.row_limit, col_limit = sheet.col_limit;

  ImGui::PushID(static_cast<int>(sheet.id));

  // ---- Layout ----
  const float sb = opt.show_vscroll ? S(kScrollW) : 0.0f;
  const float bottom_h = tabs || opt.show_hscroll ? S(kBottomH) : 0.0f;  // the sheet tabs and the horizontal scroll bar's row
  const float header_h = opt.show_headings ? std::floor(S(kHeaderH) * zoomf) : 0.0f;
  ImGui::PushFont(F().grid, F().grid_size * zoomf);
  int digits = 1;
  for (int64_t v = view.last_bottom_row + 1; v >= 10; v /= 10) ++digits;
  digits = std::max(digits, 3);
  const float digit_w = ImGui::CalcTextSize("0").x * 0.82f;
  const float row_hdr_w = opt.show_headings ? std::floor(digit_w * static_cast<float>(digits) + S(14) * zoomf) : 0.0f;
  const ImRect cells(ImVec2(rect.Min.x + row_hdr_w, rect.Min.y + header_h), ImVec2(rect.Max.x - sb, rect.Max.y - bottom_h));
  view.cells_rect = cells;
  view.grid_rect = rect;
  view.px_scale = sc;
  if (opt.chart_sheet) {
    // a chart sheet: no cells; the overlay draws its chart over the whole area, then the tab row
    ImGui::PopFont();
    const ImRect area(outer.Min, ImVec2(outer.Max.x, outer.Max.y - bottom_h));
    dl->AddRectFilled(area.Min, area.Max, t.sheettab_bg);
    if (opt.overlay) {
      OverlayGeom g;
      g.cells = area;
      g.sc = sc;
      g.to_screen = [=](double x, double y) { return ImVec2(area.Min.x + static_cast<float>(x * sc), area.Min.y + static_cast<float>(y * sc)); };
      g.to_sheet = [=](ImVec2 p) { return ImVec2(static_cast<float>((p.x - area.Min.x) / sc), static_cast<float>((p.y - area.Min.y) / sc)); };
      ImGui::PushClipRect(area.Min, area.Max, true);
      opt.overlay(g);
      ImGui::PopClipRect();
    }
    const ImRect bottom(ImVec2(outer.Min.x, outer.Max.y - bottom_h), outer.Max);
    dl->AddRectFilled(bottom.Min, bottom.Max, t.sheettab_bg);
    dl->AddRectFilled(bottom.Min, ImVec2(bottom.Max.x, bottom.Min.y + 1), t.sheettab_border);
    if (tabs) DrawSheetTabs(tabs, bottom, act);
    ImGui::PopID();
    return result;
  }
  if (cells.GetWidth() < 4 || cells.GetHeight() < 4) {
    ImGui::PopFont();
    ImGui::PopID();
    return result;
  }

  // ---- Panes (up to 4 with frozen panes) ----
  const uint32_t fr_end = view.FrozenRowEnd(), fc_end = view.FrozenColEnd();
  // frozen panes: the main pane starts after them; split panes scroll on their own
  view.v.first = std::max<int64_t>(view.v.first, view.split ? 0 : fr_end);
  view.h.first = std::max<int64_t>(view.h.first, view.split ? 0 : fc_end);
  view.v.first = std::min<int64_t>(view.v.first, row_limit - 1);
  view.h.first = std::min<int64_t>(view.h.first, col_limit - 1);
  const float top_h = view.freeze_rows ? std::min(cells.GetHeight() - 4, static_cast<float>((sheet.rows->Offset(fr_end) - sheet.rows->Offset(view.frozen_top)) * sc)) : 0.0f;
  const float left_w = view.freeze_cols ? std::min(cells.GetWidth() - 4, static_cast<float>((sheet.cols->Offset(fc_end) - sheet.cols->Offset(view.frozen_left)) * sc)) : 0.0f;
  // T layout: a left pane for the columns before the frozen ones, as wide as they need up to half of what the frozen
  // columns leave (more when the right side needs less); its last column is the one next to the frozen columns,
  // moved outward as the main pane scrolls (one scroll bar for both sides)
  const bool tee = view.TLayout();
  float mir_w = 0.0f;
  int64_t mir_last = -1;
  if (tee) {
    const float avail = std::max(0.0f, cells.GetWidth() - std::floor(left_w) - 4);
    const float need_l = static_cast<float>(sheet.cols->Offset(view.frozen_left) * sc);
    const int64_t used_end = sheet.has_used ? std::max<int64_t>(fc_end, int64_t{sheet.used.c1} + 1) : fc_end;
    const float need_r = static_cast<float>((sheet.cols->Offset(used_end) - sheet.cols->Offset(fc_end)) * sc);
    mir_w = need_l + need_r <= avail ? need_l : std::clamp(avail * 0.5f, std::max(0.0f, avail - need_r), need_l);
    mir_w = std::floor(std::max(0.0f, mir_w));
    mir_last = int64_t{view.frozen_left} - 1 - (view.h.first - fc_end);
  }
  view.mirror_w = mir_w;
  std::vector<Pane> panes;
  Pane blank;  // the main pane when every row or every column in it is hidden: no cell to draw
  // region: 0 the T layout's left pane, 1 the frozen columns, 2 the main pane
  auto make_pane = [&](bool frozen_r, int region) {
    Pane p;
    const float xm = cells.Min.x + mir_w, xf = xm + std::floor(left_w);
    p.rect.Min.x = region == 0 ? cells.Min.x : region == 1 ? xm : xf;
    p.rect.Max.x = region == 0 ? xm : region == 1 ? xf : cells.Max.x;
    p.rect.Min.y = frozen_r ? cells.Min.y : cells.Min.y + std::floor(top_h);
    p.rect.Max.y = frozen_r ? cells.Min.y + std::floor(top_h) : cells.Max.y;
    p.first_row = frozen_r ? view.frozen_top : view.v.first;
    p.row_end = frozen_r ? fr_end : row_limit;
    p.scroll_rows = !frozen_r;
    Collect(*sheet.rows, p.first_row, p.row_end, p.rect.Min.y, p.rect.Max.y, sc, p.rows);
    if (region == 0) {
      // right-aligned against the frozen columns, whole columns only (a number cut at the window's left edge reads as
      // another number): the outermost column that doesn't fit is left out and its space stays empty
      int64_t first = mir_last;
      double acc = 0;
      while (first >= 0) {
        acc += sheet.cols->Size(first);
        if (acc * sc > mir_w + 0.5) {
          ++first;
          break;
        }
        if (first == 0) break;
        --first;
      }
      if (mir_last >= 0) {
        first = std::max<int64_t>(0, first);
        const double total = static_cast<double>(sheet.cols->Offset(mir_last + 1) - sheet.cols->Offset(first)) * sc;
        p.first_col = first;
        p.col_end = mir_last + 1;
        p.col_x = static_cast<float>(p.rect.Max.x - total);
        Collect(*sheet.cols, p.first_col, p.col_end, p.col_x, p.rect.Max.x, sc, p.cols);
      }
      p.scroll_cols = false;
    } else {
      p.first_col = region == 1 ? view.frozen_left : view.h.first;
      p.col_end = region == 1 ? fc_end : col_limit;
      p.scroll_cols = region == 2;
      p.col_x = p.rect.Min.x;
      Collect(*sheet.cols, p.first_col, p.col_end, p.rect.Min.x, p.rect.Max.x, sc, p.cols);
    }
    if (p.Valid()) panes.push_back(std::move(p));
    else if (region == 2 && !frozen_r) blank = std::move(p);
  };
  if (view.freeze_rows) {
    if (tee) make_pane(true, 0);
    if (view.freeze_cols) make_pane(true, 1);
    make_pane(true, 2);
  }
  if (tee) make_pane(false, 0);
  if (view.freeze_cols) make_pane(false, 1);
  make_pane(false, 2);
  // every row or every column hidden: no cell is drawn, but the keys still reach the active cell (Excel 16, measured:
  // typing, F2, Delete and Undo act on the hidden cell), and the headers, scroll bars and sheet tabs stay. The grid
  // returned here before, and no key reached the sheet
  const bool no_cells = panes.empty() || !panes.back().scroll_rows || !panes.back().scroll_cols;
  const Pane& main = no_cells ? blank : panes.back();
  // what the headers and the edit box go through: the panes drawn, and the blank main pane
  std::vector<const Pane*> all_panes;
  for (const Pane& p : panes) all_panes.push_back(&p);
  if (no_cells) {
    all_panes.push_back(&blank);
    dl->AddRectFilled(blank.rect.Min, blank.rect.Max, t.cell_bg);
  }
  // no shown row (column) at all: the keys that move the active cell have nowhere to go (Excel 16, measured)
  const bool no_rows = sheet.rows->Offset(row_limit) == 0;
  view.last_bottom_row = main.rows.empty() ? main.first_row : main.rows.back().index;
  view.last_right_col = main.cols.empty() ? main.first_col : main.cols.back().index;
  view.vis_rows = static_cast<int64_t>(main.rows.size());
  view.vis_cols = static_cast<int64_t>(main.cols.size());

  Ctx ctx{snap, sheet, styles, view, opt, dl, sc, zoomf, std::max(1.0f, S(3) * zoomf), result.stats, {}};
  ctx.cf = opt.preview_rule && !opt.preview_rule->ranges.empty() ? CfPreviewFor(snap, sheet, *opt.preview_rule) : CfFor(snap, sheet);
  // merged areas intersecting the visible area of any pane
  for (const Rect& m : *sheet.merges) {
    for (const Pane& p : panes) {
      const Rect vis{static_cast<uint32_t>(p.rows.front().index), static_cast<uint32_t>(p.cols.front().index), static_cast<uint32_t>(p.rows.back().index),
                     static_cast<uint32_t>(p.cols.back().index)};
      if (m.Intersects(vis)) {
        ctx.merges.push_back(m);
        break;
      }
    }
  }

  // ---- Selection (expanded to fully contain intersecting merged areas) ----
  const Rect merges_bounds = sheet.merges->empty() ? Rect{UINT32_MAX, UINT32_MAX, 0, 0} : MergesBounds(sheet);
  auto expand_merges = [&](Rect s) {
    if (sheet.merges->empty() || !s.Intersects(merges_bounds)) return s;
    for (bool changed = true; changed;) {
      changed = false;
      for (const Rect& m : *sheet.merges) {
        if (s.Intersects(m) && !s.Contains(m)) {
          s = s.Union(m);
          changed = true;
        }
      }
    }
    return s;
  };
  Selection& selst = view.sel;
  std::vector<Rect> sel_areas;
  GrowSelectionOverMerges(selst, sheet);
  if (!selst.as_is.empty()) {
    std::erase_if(selst.as_is, [&](const Rect& a) { return std::find(selst.areas.begin(), selst.areas.end(), a) == selst.areas.end(); });
  }
  // the order Excel lists the areas in follows the active area while keys change it: read only when it mattered, it was
  // lost once Enter had moved on from a changed area (Shift+Home, then Enter)
  if (!selst.excel_order.empty() && selst.areas.size() <= 256) selst.excel_order = AreasInExcelOrder(selst);
  if (!sheet.merges->empty() && !edit.active) {
    // whole columns (rows) that cut the merged cell the active cell is in leave it for the cell under it (to its right):
    // Shift+click on column D from F2 of F2:G3 makes F4 active, on row 2 H2, and so does deleting a column that brings
    // a merged cell into the selected one (Excel 16, measured by keys 2026-12-07, key_diff seed 7936). This goes first,
    // or the merged cell's first cell below takes the active cell out of the lines (AutoSum over row 4 from A4 left B4
    // of a merged B3:C4 active, then B3, where Excel's is D4; key_diff seed 7947)
    // Among areas of cells only the active area asks it, when it is whole columns (rows): Shift+click on column B with
    // B3 of B3:C4 active in D4,7:7,B3:C4 makes B5 active (key_diff seed 7958), while Ctrl+click on F2 of F2:G3 after
    // column F leaves F2 active in F:F,F2:G3, its area the merged cell (measured by keys 2026-12-09, case 6368)
    if (selst.mode != SelectMode::All) {
      const bool all_cols = selst.mode == SelectMode::Cols, all_rows = selst.mode == SelectMode::Rows;
      auto is_cols = [&](const Rect& a) { return all_cols || (!all_rows && a.r0 == 0 && a.r1 + 1 >= static_cast<uint32_t>(row_limit) && !(a.c0 == 0 && a.c1 + 1 >= static_cast<uint32_t>(col_limit))); };
      auto is_rows = [&](const Rect& a) { return all_rows || (!all_cols && a.c0 == 0 && a.c1 + 1 >= static_cast<uint32_t>(col_limit) && !(a.r0 == 0 && a.r1 + 1 >= static_cast<uint32_t>(row_limit))); };
      for (int guard = 0; guard < 64; ++guard) {
        const Rect* cut = nullptr;
        bool cols = false;
        for (const Rect& m : *sheet.merges) {
          if (!m.Contains(selst.act_r, selst.act_c)) continue;
          const bool lines = all_cols || all_rows;
          for (size_t k = lines ? 0 : (selst.areas.empty() ? 0 : selst.areas.size() - 1); k < selst.areas.size(); ++k) {
            const Rect& a = selst.areas[k];
            if (is_cols(a) && a.c0 <= selst.act_c && selst.act_c <= a.c1 && !(a.c0 <= m.c0 && m.c1 <= a.c1)) cut = &m, cols = true;
            else if (is_rows(a) && a.r0 <= selst.act_r && selst.act_r <= a.r1 && !(a.r0 <= m.r0 && m.r1 <= a.r1)) cut = &m, cols = false;
          }
          break;
        }
        if (!cut) break;
        if (cols ? cut->r1 + 1 >= static_cast<uint32_t>(row_limit) : cut->c1 + 1 >= static_cast<uint32_t>(col_limit)) break;
        if (cols) selst.act_r = cut->r1 + 1;
        else selst.act_c = cut->c1 + 1;
      }
    }
    // an active cell inside a merged cell is the merged cell's first one (Excel 16, measured 2026-11-28: selecting C4
    // of B3:C4, or C4:D5, makes B3 active, and the keys go on from there); C4 stayed active and the arrows, Home and
    // Shift+arrows went from row 4
    const bool corner_kept = selst.corner_r == selst.act_r && selst.corner_c == selst.act_c && selst.corner_areas == selst.areas;
    if (!corner_kept) selst.corner_r = selst.corner_c = UINT32_MAX;
    for (const Rect& m : *sheet.merges) {
      if (corner_kept) break;
      if (m.Contains(selst.act_r, selst.act_c) && (selst.act_r != m.r0 || selst.act_c != m.c0)) {
        selst.act_r = m.r0, selst.act_c = m.c0;
        // the anchor in it too: Shift+arrows from C4 grow B3:C4 to B3:D4, from its far edge (measured)
        if (m.Contains(selst.anc_r, selst.anc_c)) selst.anc_r = m.r0, selst.anc_c = m.c0;
        break;
      }
    }
  }
  // the place an entry pointed into a merged cell (Selection::pt_r) lasts while the keys move the active cell within the
  // selection (Enter, Tab) or extend it (Shift+arrows): any other change of the selection this frame ends it, checked
  // when the frame's input is done
  struct PointKeep {
    Selection& sel;
    std::vector<Rect> areas;
    uint32_t r = 0, c = 0;
    bool keep = false;
    ~PointKeep() {
      if (sel.pt_r != UINT32_MAX && !keep && (!(sel.areas == areas) || sel.act_r != r || sel.act_c != c)) sel.pt_r = sel.pt_c = UINT32_MAX;
    }
  } point_keep{selst, selst.pt_r != UINT32_MAX ? selst.areas : std::vector<Rect>{}, selst.act_r, selst.act_c};
  sel_areas.reserve(selst.areas.size());
  for (Rect a : selst.areas) {
    if (selst.mode == SelectMode::Rows || selst.mode == SelectMode::All) {
      a.c0 = 0;
      a.c1 = static_cast<uint32_t>(col_limit - 1);
    }
    if (selst.mode == SelectMode::Cols || selst.mode == SelectMode::All) {
      a.r0 = 0;
      a.r1 = static_cast<uint32_t>(row_limit - 1);
    }
    const bool lines = (a.r0 == 0 && a.r1 >= row_limit - 1) || (a.c0 == 0 && a.c1 >= col_limit - 1);
    sel_areas.push_back(selst.mode == SelectMode::Cells && !lines && !selst.AsIs(a) ? expand_merges(a) : a);
  }
  Rect act_cell = Rect::Cell(selst.act_r, selst.act_c);
  for (const Rect& mm : *sheet.merges) {
    if (mm.Contains(selst.act_r, selst.act_c)) act_cell = mm;
  }

  // ---- Drawing the panes ----
  for (const Pane& p : panes) DrawPane(ctx, p);

  // ---- Overlay: reference boxes, copy marquee, selection, fill preview ----
  const std::vector<RefBox> refboxes = FormulaRefBoxes(snap, edit, sheet.id);
  const bool editing_here = edit.active && edit.sheet == sheet.id && edit.view_id == opt.view_id;
  for (const Pane& p : panes) {
    const Rect vis{static_cast<uint32_t>(p.rows.front().index), static_cast<uint32_t>(p.cols.front().index), static_cast<uint32_t>(p.rows.back().index),
                   static_cast<uint32_t>(p.cols.back().index)};
    dl->PushClipRect(p.rect.Min, p.rect.Max, true);
    auto screen_rect = [&](const Rect& s) {
      const ImVec2 s0(s.c0 < vis.c0 ? p.rect.Min.x - S(4) : ColX(ctx, p, s.c0), s.r0 < vis.r0 ? p.rect.Min.y - S(4) : RowY(ctx, p, s.r0));
      const ImVec2 s1(s.c1 > vis.c1 ? p.rect.Max.x + S(4) : ColX(ctx, p, static_cast<int64_t>(s.c1) + 1), s.r1 > vis.r1 ? p.rect.Max.y + S(4) : RowY(ctx, p, static_cast<int64_t>(s.r1) + 1));
      return ImRect(s0, s1);
    };
    for (const RefBox& rb : refboxes) {
      if (!rb.rect.Intersects(vis)) continue;
      const ImRect sr = screen_rect(rb.rect);
      dl->AddRectFilled(sr.Min, sr.Max, (rb.color & 0x00FFFFFF) | 0x20000000);
      if (!rb.pointing) {
        dl->AddRect(ImVec2(sr.Min.x - 1, sr.Min.y - 1), sr.Max, rb.color, 0.0f, std::max(1.5f, S(1.5f)));
        // Excel's handles at the corners: drag one to resize the reference, drag the border to move it
        if (editing_here && rb.begin >= 0) {
          const float hs = std::max(2.0f, S(2.5f));
          for (const ImVec2 cp : {sr.Min, ImVec2(sr.Max.x, sr.Min.y), ImVec2(sr.Min.x, sr.Max.y), sr.Max})
            dl->AddRectFilled(ImVec2(cp.x - hs, cp.y - hs), ImVec2(cp.x + hs, cp.y + hs), rb.color);
        }
        continue;
      }
      // pointing: marching dashed box (like Excel's point mode)
      const float th = std::max(2.0f, std::floor(S(2.0f)));
      const float dash = S(4), off = std::fmod(static_cast<float>(ImGui::GetTime()) * S(16), dash * 2);
      auto ants = [&](ImVec2 a, ImVec2 b) {
        const bool hz = a.y == b.y;
        const float len = hz ? b.x - a.x : b.y - a.y;
        dl->AddRectFilled(hz ? ImVec2(a.x, a.y - th * 0.5f) : ImVec2(a.x - th * 0.5f, a.y), hz ? ImVec2(b.x, a.y + th * 0.5f) : ImVec2(a.x + th * 0.5f, b.y),
                          IM_COL32_WHITE);
        const float end = DashesEnd(dl, hz, a, len);
        for (float d = DashesStart(dl, hz, a, -off, dash * 2); d < end; d += dash * 2) {
          const float d0 = std::max(0.0f, d), d1 = std::min(len, d + dash);
          if (d1 <= d0) continue;
          if (hz) dl->AddRectFilled(ImVec2(a.x + d0, a.y - th * 0.5f), ImVec2(a.x + d1, a.y + th * 0.5f), rb.color);
          else dl->AddRectFilled(ImVec2(a.x - th * 0.5f, a.y + d0), ImVec2(a.x + th * 0.5f, a.y + d1), rb.color);
        }
      };
      const ImVec2 p0(sr.Min.x - 0.5f, sr.Min.y - 0.5f), p1(sr.Max.x - 0.5f, sr.Max.y - 0.5f);
      ants(p0, ImVec2(p1.x, p0.y));
      ants(ImVec2(p0.x, p1.y), p1);
      ants(p0, ImVec2(p0.x, p1.y));
      ants(ImVec2(p1.x, p0.y), p1);
      RequestRedrawIn(0.08);
    }
    if (opt.copy_marquee && opt.copy_sheet == sheet.id && opt.copy_marquee->Intersects(vis)) {
      const ImRect sr = screen_rect(*opt.copy_marquee);
      // marching ants (Excel's copy marquee)
      const float dash = S(4), off = std::fmod(static_cast<float>(ImGui::GetTime()) * S(16), dash * 2);
      const ImU32 c1 = t.selection_border, c2 = IM_COL32_WHITE;
      auto ants = [&](ImVec2 a, ImVec2 b) {
        const bool hz = a.y == b.y;
        const float len = hz ? b.x - a.x : b.y - a.y;
        const float end = DashesEnd(dl, hz, a, len);
        for (float s = DashesStart(dl, hz, a, -off, dash * 2); s < end; s += dash * 2) {
          const float s0 = std::max(0.0f, s), s1 = std::min(len, s + dash);
          if (s1 <= s0) continue;
          if (hz) {
            dl->AddRectFilled(ImVec2(a.x + s0, a.y - 1), ImVec2(a.x + s1, a.y + 1), c1);
          } else {
            dl->AddRectFilled(ImVec2(a.x - 1, a.y + s0), ImVec2(a.x + 1, a.y + s1), c1);
          }
        }
        (void)c2;
      };
      ants(ImVec2(sr.Min.x, sr.Min.y), ImVec2(sr.Max.x, sr.Min.y));
      ants(ImVec2(sr.Min.x, sr.Max.y - 1), ImVec2(sr.Max.x, sr.Max.y - 1));
      ants(ImVec2(sr.Min.x, sr.Min.y), ImVec2(sr.Min.x, sr.Max.y));
      ants(ImVec2(sr.Max.x - 1, sr.Min.y), ImVec2(sr.Max.x - 1, sr.Max.y));
      RequestRedrawIn(0.08);
    }
    // dynamic array: a thin blue border around the spill range of the active cell (like Excel)
    if (const model::SpillRange* sp = sheet.spills->empty() ? nullptr : sheet.SpillAt(selst.act_r, selst.act_c); sp && !sp->cse && sp->rect.Intersects(vis)) {
      const ImRect sr = screen_rect(sp->rect);
      dl->AddRect(ImVec2(sr.Min.x - 1, sr.Min.y - 1), sr.Max, t.spill_border, 0.0f, std::max(1.0f, S(1)));
    }
    // a #SPILL! formula selected: a dashed border around the range it wants to spill into (Excel)
    for (const auto& [k, want] : snap.spill_blocked) {
      if (engine::KeySheet(k) != sheet.id || engine::KeyRow(k) != selst.act_r || engine::KeyCol(k) != selst.act_c || !want.Intersects(vis)) continue;
      const ImRect sr = screen_rect(want);
      const float dash = S(4), th = std::max(1.0f, S(1));
      auto dashes = [&](ImVec2 a, ImVec2 b) {
        const bool hz = a.y == b.y;
        const float len = hz ? b.x - a.x : b.y - a.y;
        const float end = DashesEnd(dl, hz, a, len);
        for (float d = DashesStart(dl, hz, a, 0.0f, dash * 2); d < end; d += dash * 2) {
          const float d1 = std::min(len, d + dash);
          if (hz) dl->AddRectFilled(ImVec2(a.x + d, a.y - th * 0.5f), ImVec2(a.x + d1, a.y + th * 0.5f), t.spill_border);
          else dl->AddRectFilled(ImVec2(a.x - th * 0.5f, a.y + d), ImVec2(a.x + th * 0.5f, a.y + d1), t.spill_border);
        }
      };
      const ImVec2 p0(sr.Min.x - 0.5f, sr.Min.y - 0.5f), p1(sr.Max.x - 0.5f, sr.Max.y - 0.5f);
      dashes(p0, ImVec2(p1.x, p0.y));
      dashes(ImVec2(p0.x, p1.y), p1);
      dashes(p0, ImVec2(p0.x, p1.y));
      dashes(ImVec2(p1.x, p0.y), p1);
    }
    // selection: every area of a multiple selection gets the tint, only the active area gets the thick border and the fill handle
    for (size_t ai = 0; ai < sel_areas.size(); ++ai) {
      const Rect& s = sel_areas[ai];
      if (!s.Intersects(vis)) continue;
      const ImRect sr = screen_rect(s);
      const bool is_active = ai + 1 == sel_areas.size();
      const bool single = s == act_cell && sel_areas.size() == 1;
      if (!single) {
        if (is_active && act_cell.Intersects(vis)) {
          const ImRect ar = screen_rect(act_cell);
          dl->AddRectFilled(sr.Min, ImVec2(sr.Max.x, ar.Min.y), t.selection_fill);
          dl->AddRectFilled(ImVec2(sr.Min.x, ar.Max.y), sr.Max, t.selection_fill);
          dl->AddRectFilled(ImVec2(sr.Min.x, ar.Min.y), ImVec2(ar.Min.x, ar.Max.y), t.selection_fill);
          dl->AddRectFilled(ImVec2(ar.Max.x, ar.Min.y), ImVec2(sr.Max.x, ar.Max.y), t.selection_fill);
        } else {
          dl->AddRectFilled(sr.Min, sr.Max, t.selection_fill);
        }
      }
      if (is_active) {
        const float bw = std::max(2.0f, S(2));
        dl->AddRect(ImVec2(sr.Min.x - 1, sr.Min.y - 1), ImVec2(sr.Max.x, sr.Max.y), t.selection_border, 0.0f, bw);
        if (opt.cell_drag_drop && sel_areas.size() == 1 && !editing_here && s.r1 <= vis.r1 && s.c1 <= vis.c1) {
          const float fh = std::max(5.0f, S(6));
          dl->AddRectFilled(ImVec2(sr.Max.x - fh * 0.5f - 1, sr.Max.y - fh * 0.5f - 1), ImVec2(sr.Max.x + fh * 0.5f, sr.Max.y + fh * 0.5f), t.fill_handle_border);
          dl->AddRectFilled(ImVec2(sr.Max.x - fh * 0.5f, sr.Max.y - fh * 0.5f), ImVec2(sr.Max.x + fh * 0.5f - 1, sr.Max.y + fh * 0.5f - 1), t.selection_border);
        }
      } else if (!is_active) {
        dl->AddRect(ImVec2(sr.Min.x - 1, sr.Min.y - 1), sr.Max, t.selection_border, 0.0f, 1.0f);
      }
    }
    if (view.move_dragging && view.move_insert) {
      // Shift: Excel's gray insertion bar on the boundary the cells go in at
      const Rect& ms = view.move_src;
      const Rect bar = view.move_insert == 1 ? Rect{view.ins_r, view.ins_c, view.ins_r, view.ins_c + (ms.c1 - ms.c0)}
                                             : Rect{view.ins_r, view.ins_c, view.ins_r + (ms.r1 - ms.r0), view.ins_c};
      if (Rect{bar.r0 > 0 ? bar.r0 - 1 : 0, bar.c0 > 0 ? bar.c0 - 1 : 0, bar.r1, bar.c1}.Intersects(vis)) {
        const ImRect br = screen_rect(bar);
        const float th = std::max(3.0f, S(3));
        if (view.move_insert == 1) dl->AddRectFilled(ImVec2(br.Min.x, br.Min.y - th * 0.5f), ImVec2(br.Max.x, br.Min.y + th * 0.5f), IM_COL32(0x70, 0x70, 0x70, 255));
        else dl->AddRectFilled(ImVec2(br.Min.x - th * 0.5f, br.Min.y), ImVec2(br.Min.x + th * 0.5f, br.Max.y), IM_COL32(0x70, 0x70, 0x70, 255));
      }
    } else if (view.move_dragging && view.move_target.Intersects(vis) && !(view.move_target == view.move_src)) {
      // drag and drop: a thick gray box where the cells will go (like Excel)
      const ImRect mr = screen_rect(view.move_target);
      dl->AddRect(ImVec2(mr.Min.x - 1, mr.Min.y - 1), mr.Max, IM_COL32(0x70, 0x70, 0x70, 255), 0.0f, std::max(2.0f, S(2.5f)));
    }
    if (view.pen_dragging && opt.pen && view.pen_rect.Intersects(vis)) {
      // the lines the pen will draw: the outline (Draw Border), every line (Draw Border Grid), or a dashed box over the
      // lines Erase Border takes away
      const ImRect pr = screen_rect(view.pen_rect);
      const ImU32 ink = IM_COL32(0x40, 0x40, 0x40, 255);
      const float th = std::max(1.0f, S(1));
      if (opt.pen == 2) {
        for (const auto& row : p.rows) {
          if (row.index < static_cast<int64_t>(view.pen_rect.r0) || row.index > static_cast<int64_t>(view.pen_rect.r1)) continue;
          const float y = RowY(ctx, p, row.index + 1);
          dl->AddLine(ImVec2(pr.Min.x, y), ImVec2(pr.Max.x, y), ink, th);
        }
        for (const auto& col : p.cols) {
          if (col.index < static_cast<int64_t>(view.pen_rect.c0) || col.index > static_cast<int64_t>(view.pen_rect.c1)) continue;
          const float x = ColX(ctx, p, col.index + 1);
          dl->AddLine(ImVec2(x, pr.Min.y), ImVec2(x, pr.Max.y), ink, th);
        }
      }
      if (opt.pen == 3) {
        const float dash = S(3);
        for (float x = pr.Min.x; x < pr.Max.x; x += dash * 2) {
          dl->AddLine(ImVec2(x, pr.Min.y), ImVec2(std::min(pr.Max.x, x + dash), pr.Min.y), ink, th);
          dl->AddLine(ImVec2(x, pr.Max.y), ImVec2(std::min(pr.Max.x, x + dash), pr.Max.y), ink, th);
        }
        for (float y = pr.Min.y; y < pr.Max.y; y += dash * 2) {
          dl->AddLine(ImVec2(pr.Min.x, y), ImVec2(pr.Min.x, std::min(pr.Max.y, y + dash)), ink, th);
          dl->AddLine(ImVec2(pr.Max.x, y), ImVec2(pr.Max.x, std::min(pr.Max.y, y + dash)), ink, th);
        }
      } else {
        dl->AddRect(pr.Min, pr.Max, ink, 0.0f, th);
      }
    }
    if (view.fill_dragging && view.fill_target.Intersects(vis)) {
      const ImRect fr = screen_rect(view.fill_target);
      // gray dashed box (AutoFill preview)
      const float dash = S(3);
      for (float x = fr.Min.x; x < fr.Max.x; x += dash * 2) {
        dl->AddRectFilled(ImVec2(x, fr.Min.y - 1), ImVec2(std::min(fr.Max.x, x + dash), fr.Min.y + 1), IM_COL32(0x60, 0x60, 0x60, 255));
        dl->AddRectFilled(ImVec2(x, fr.Max.y - 1), ImVec2(std::min(fr.Max.x, x + dash), fr.Max.y + 1), IM_COL32(0x60, 0x60, 0x60, 255));
      }
      for (float y = fr.Min.y; y < fr.Max.y; y += dash * 2) {
        dl->AddRectFilled(ImVec2(fr.Min.x - 1, y), ImVec2(fr.Min.x + 1, std::min(fr.Max.y, y + dash)), IM_COL32(0x60, 0x60, 0x60, 255));
        dl->AddRectFilled(ImVec2(fr.Max.x - 1, y), ImVec2(fr.Max.x + 1, std::min(fr.Max.y, y + dash)), IM_COL32(0x60, 0x60, 0x60, 255));
      }
    }
    dl->PopClipRect();
  }
  // freeze lines; split bars are wider and can be dragged (to the edge: no split)
  if (view.split) {
    const float bw = std::max(2.0f, S(4));
    const ImU32 bar = IM_COL32(0xB8, 0xB8, 0xB8, 255);
    if (view.freeze_rows) dl->AddRectFilled(ImVec2(cells.Min.x, cells.Min.y + std::floor(top_h) - bw * 0.5f), ImVec2(cells.Max.x, cells.Min.y + std::floor(top_h) + bw * 0.5f), bar);
    if (view.freeze_cols) dl->AddRectFilled(ImVec2(cells.Min.x + std::floor(left_w) - bw * 0.5f, cells.Min.y), ImVec2(cells.Min.x + std::floor(left_w) + bw * 0.5f, cells.Max.y), bar);
    const ImVec2 m = io.MousePos;
    const bool on_h = view.freeze_rows && std::fabs(m.y - (cells.Min.y + std::floor(top_h))) <= bw && m.x >= cells.Min.x && m.x <= cells.Max.x;
    const bool on_v = view.freeze_cols && std::fabs(m.x - (cells.Min.x + std::floor(left_w))) <= bw && m.y >= cells.Min.y && m.y <= cells.Max.y;
    if ((on_h || on_v) && ImGui::IsWindowHovered(ImGuiHoveredFlags_ChildWindows | ImGuiHoveredFlags_NoPopupHierarchy) && ImGui::IsMouseClicked(0)) view.split_drag = on_v ? 2 : 1;
    if (on_h || view.split_drag == 1) ImGui::SetMouseCursor(ImGuiMouseCursor_ResizeNS);
    if (on_v || view.split_drag == 2) ImGui::SetMouseCursor(ImGuiMouseCursor_ResizeEW);
    if (view.split_drag && ImGui::IsMouseDown(0)) {
      // snap to row / column boundaries from the top / left pane's first row / column
      if (view.split_drag == 1) {
        const double want = (m.y - cells.Min.y) / sc;
        uint32_t n = 0;
        double acc = 0;
        while (view.frozen_top + n < row_limit - 1 && acc + sheet.rows->Size(view.frozen_top + n) * 0.5 < want) acc += sheet.rows->Size(view.frozen_top + n++);
        view.freeze_rows = n;
      } else {
        const double want = (m.x - cells.Min.x) / sc;
        uint32_t n = 0;
        double acc = 0;
        while (view.frozen_left + n < col_limit - 1 && acc + sheet.cols->Size(view.frozen_left + n) * 0.5 < want) acc += sheet.cols->Size(view.frozen_left + n++);
        view.freeze_cols = n;
      }
    } else if (view.split_drag) {
      view.split_drag = 0;
      if (!view.freeze_rows && !view.freeze_cols) view.split = false;  // both bars dragged away
    }
  } else {
    if (view.freeze_rows) dl->AddRectFilled(ImVec2(cells.Min.x, cells.Min.y + std::floor(top_h) - 1), ImVec2(cells.Max.x, cells.Min.y + std::floor(top_h)), IM_COL32(0x80, 0x80, 0x80, 255));
    const float fx = cells.Min.x + mir_w + std::floor(left_w);
    if (view.freeze_cols) dl->AddRectFilled(ImVec2(fx - 1, cells.Min.y), ImVec2(fx, cells.Max.y), IM_COL32(0x80, 0x80, 0x80, 255));
    if (tee) dl->AddRectFilled(ImVec2(cells.Min.x + mir_w - 1, cells.Min.y), ImVec2(cells.Min.x + mir_w, cells.Max.y), IM_COL32(0x80, 0x80, 0x80, 255));
  }

  // ---- Headers ----
  // the areas that reach the rows and the columns on screen, found once a frame: asked of every area for each line's
  // header, the 120,000 areas of the cells a filter shows (Alt+;) took the frame's time
  using Span = std::pair<int64_t, int64_t>;
  std::vector<Span> rows_taken, cols_taken, rows_shown, cols_shown;
  for (const Pane& p : panes) {
    const Span pr{p.rows.front().index, p.rows.back().index}, pc{p.cols.front().index, p.cols.back().index};
    if (std::find(rows_shown.begin(), rows_shown.end(), pr) == rows_shown.end()) rows_shown.push_back(pr);  // lesson-ok: find-push one entry a pane, six at most
    if (std::find(cols_shown.begin(), cols_shown.end(), pc) == cols_shown.end()) cols_shown.push_back(pc);  // lesson-ok: find-push one entry a pane, six at most
  }
  auto reaches = [](const std::vector<Span>& spans, int64_t lo, int64_t hi) {
    for (const auto& [a, b] : spans) {
      if (lo <= b && hi >= a) return true;
    }
    return false;
  };
  for (const Rect& a : sel_areas) {
    const Span ar{a.r0, a.r1}, ac{a.c0, a.c1};
    if ((rows_taken.empty() || rows_taken.back() != ar) && reaches(rows_shown, ar.first, ar.second)) rows_taken.push_back(ar);
    if ((cols_taken.empty() || cols_taken.back() != ac) && reaches(cols_shown, ac.first, ac.second)) cols_taken.push_back(ac);
  }
  auto row_selected = [&](int64_t r) {
    if (reaches(rows_shown, r, r)) return reaches(rows_taken, r, r);
    return std::any_of(sel_areas.begin(), sel_areas.end(), [&](const Rect& a) { return r >= a.r0 && r <= a.r1; });  // (a line off the screen)
  };
  auto col_selected = [&](int64_t c) {
    if (reaches(cols_shown, c, c)) return reaches(cols_taken, c, c);
    return std::any_of(sel_areas.begin(), sel_areas.end(), [&](const Rect& a) { return c >= a.c0 && c <= a.c1; });
  };
  if (opt.show_headings) {
    ImGui::PushFont(F().grid, (F().grid_size - 2.0f) * zoomf);
    const float hfont = ImGui::GetFontSize();
    char num[24];
    for (const Pane* pp : all_panes) {
      const Pane& p = *pp;
      if (p.rect.Min.y == cells.Min.y) {  // top pane: draw the column names
        dl->PushClipRect(ImVec2(p.rect.Min.x, rect.Min.y), ImVec2(p.rect.Max.x, cells.Min.y), true);
        dl->AddRectFilled(ImVec2(p.rect.Min.x, rect.Min.y), ImVec2(p.rect.Max.x, cells.Min.y), t.header_bg);
        // the active cell in a table whose header row is above the rows shown: the headings over its columns show its
        // column names instead of the letters (Excel's, as Microsoft documents it), so the names stay in sight
        const model::Table* head_tb = nullptr;
        if (!opt.r1c1 && !sheet.tables->empty() && !p.rows.empty()) {
          for (const model::Table& tb : *sheet.tables) {
            if (tb.header && tb.range.Contains(selst.act_r, selst.act_c) && selst.act_r > tb.range.r0 &&
                p.rows.front().index > static_cast<int64_t>(tb.range.r0) && p.rows.front().index <= static_cast<int64_t>(tb.range.r1)) {
              head_tb = &tb;
              break;
            }
          }
        }
        if (p.rect.Min.y == cells.Min.y || head_tb) view.table_headings = head_tb ? head_tb->id : 0;
        for (const Line& l : p.cols) {
          const bool on = col_selected(l.index);
          const ImVec2 h0(l.pos, rect.Min.y), h1(l.pos + l.size, cells.Min.y);
          if (on) {
            dl->AddRectFilled(h0, h1, t.header_sel_bg);
            dl->AddRectFilled(ImVec2(h0.x, h1.y - std::max(2.0f, S(2))), h1, t.header_sel_bar);
          }
          dl->AddRectFilled(ImVec2(h1.x - 1, h0.y + S(3)), ImVec2(h1.x, h1.y), t.header_border);
          if (l.index > 0 && sheet.cols->IsHidden(l.index - 1)) {  // hidden columns before it: Excel's double line
            dl->AddRectFilled(ImVec2(h0.x - 1, h0.y), ImVec2(h0.x, h1.y), t.header_text);
            dl->AddRectFilled(ImVec2(h0.x + 1, h0.y), ImVec2(h0.x + 2, h1.y), t.header_text);
          }
          std::string name = opt.r1c1 ? std::to_string(l.index + 1) : ColName(l.index);
          bool table_name = false;
          if (head_tb && l.index >= head_tb->range.c0 && l.index <= head_tb->range.c1) {
            const uint32_t j = static_cast<uint32_t>(l.index) - head_tb->range.c0;
            if (j < head_tb->columns.size() && !head_tb->columns[j].name.empty()) name = head_tb->columns[j].name, table_name = true;
          }
          const float tw = ImGui::CalcTextSize(name.c_str()).x;
          // a column name starts at the left and is cut at the column's edge, as a cell's text
          const float tx = table_name ? h0.x + S(4) : IM_ROUND(h0.x + (l.size - tw) * 0.5f);
          if (table_name) dl->PushClipRect(h0, ImVec2(h1.x - 1, h1.y), true);
          dl->AddText(ImVec2(IM_ROUND(tx), IM_ROUND(h0.y + (header_h - hfont) * 0.5f)), on ? t.header_sel_text : t.header_text, name.c_str());
          if (table_name) dl->PopClipRect();
        }
        dl->AddRectFilled(ImVec2(p.rect.Min.x, cells.Min.y - 1), ImVec2(p.rect.Max.x, cells.Min.y), t.header_border);
        dl->PopClipRect();
      }
      if (p.rect.Min.x == cells.Min.x) {  // leftmost pane: draw the row numbers
        dl->PushClipRect(ImVec2(rect.Min.x, p.rect.Min.y), ImVec2(cells.Min.x, p.rect.Max.y), true);
        dl->AddRectFilled(ImVec2(rect.Min.x, p.rect.Min.y), ImVec2(cells.Min.x, p.rect.Max.y), t.header_bg);
        for (const Line& l : p.rows) {
          const bool on = row_selected(l.index);
          const ImVec2 h0(rect.Min.x, l.pos), h1(cells.Min.x, l.pos + l.size);
          if (on) {
            dl->AddRectFilled(h0, h1, t.header_sel_bg);
            dl->AddRectFilled(ImVec2(h1.x - std::max(2.0f, S(2)), h0.y), h1, t.header_sel_bar);
          }
          dl->AddRectFilled(ImVec2(h0.x + S(3), h1.y - 1), ImVec2(h1.x, h1.y), t.header_border);
          if (l.index > 0 && sheet.rows->IsHidden(l.index - 1)) {  // hidden rows above it: a double line
            dl->AddRectFilled(ImVec2(h0.x, h0.y - 1), ImVec2(h1.x, h0.y), t.header_text);
            dl->AddRectFilled(ImVec2(h0.x, h0.y + 1), ImVec2(h1.x, h0.y + 2), t.header_text);
          }
          std::snprintf(num, sizeof(num), "%lld", static_cast<long long>(l.index + 1));
          const float tw = ImGui::CalcTextSize(num).x;
          // when AutoFilter hides rows, the row numbers inside the filter range are blue (like Excel)
          const auto& af = *sheet.autofilter;
          const bool filtered_row = af.on && !af.hidden.empty() && l.index > af.range.r0 && l.index <= af.range.r1;
          dl->AddText(ImVec2(IM_ROUND(h0.x + (row_hdr_w - tw) * 0.5f), IM_ROUND(h0.y + (l.size - hfont) * 0.5f)),
                      filtered_row ? IM_COL32(0x00, 0x70, 0xC0, 255) : (on ? t.header_sel_text : t.header_text), num);
        }
        dl->AddRectFilled(ImVec2(cells.Min.x - 1, p.rect.Min.y), ImVec2(cells.Min.x, p.rect.Max.y), t.header_border);
        dl->PopClipRect();
      }
    }
    const ImRect corner(rect.Min, ImVec2(cells.Min.x, cells.Min.y));
    dl->AddRectFilled(corner.Min, corner.Max, t.header_bg);
    dl->AddTriangleFilled(ImVec2(corner.Max.x - S(4), corner.Min.y + S(6)), ImVec2(corner.Max.x - S(4), corner.Max.y - S(4)),
                          ImVec2(corner.Min.x + S(6), corner.Max.y - S(4)), IM_COL32(0xB4, 0xB4, 0xB4, 255));
    ImGui::PopFont();
  }

  // ---- Outline gutters: level buttons, group bars, +/- buttons ----
  if (row_levels || col_levels) {
    const ImU32 line = IM_COL32(0x60, 0x60, 0x60, 255), btn_bg = IM_COL32_WHITE, btn_border = IM_COL32(0x90, 0x90, 0x90, 255);
    const float bs = std::floor(S(12));
    const bool click = ImGui::IsMouseClicked(ImGuiMouseButton_Left) && ImGui::IsWindowHovered(ImGuiHoveredFlags_AllowWhenBlockedByActiveItem) &&
                       !ImGui::IsPopupOpen(nullptr, ImGuiPopupFlags_AnyPopupId);
    ImGui::PushFont(F().grid, std::max(9.0f, (F().grid_size - 3.0f)));
    // ui.items lists each by an id a test finds it by, as a person finds it by its place: ##outline_rows_2 (the rows'
    // level 2 button), ##outline_row_5 (the +/- on row 5); drawn only, they weren't listed
    auto button = [&](ImVec2 center, const char* label, const std::string& id) {
      const ImRect b(ImVec2(std::floor(center.x - bs * 0.5f), std::floor(center.y - bs * 0.5f)), ImVec2(std::floor(center.x + bs * 0.5f), std::floor(center.y + bs * 0.5f)));
      ui::NoteUiItem(id.c_str(), b);
      const bool hot = b.Contains(io.MousePos);
      dl->AddRectFilled(b.Min, b.Max, hot ? t.btn_hover : btn_bg);
      dl->AddRect(b.Min, b.Max, btn_border);
      const ImVec2 ts = ImGui::CalcTextSize(label);
      dl->AddText(ImVec2(IM_ROUND(b.GetCenter().x - ts.x * 0.5f), IM_ROUND(b.GetCenter().y - ts.y * 0.5f)), t.header_text, label);
      return hot && click;
    };
    auto sign = [&](ImVec2 center, bool plus, const std::string& id) {
      const ImRect b(ImVec2(std::floor(center.x - bs * 0.5f), std::floor(center.y - bs * 0.5f)), ImVec2(std::floor(center.x + bs * 0.5f), std::floor(center.y + bs * 0.5f)));
      ui::NoteUiItem(id.c_str(), b);
      const bool hot = b.Contains(io.MousePos);
      dl->AddRectFilled(b.Min, b.Max, hot ? t.btn_hover : btn_bg);
      dl->AddRect(b.Min, b.Max, btn_border);
      const ImVec2 c = b.GetCenter();
      dl->AddRectFilled(ImVec2(b.Min.x + S(3), c.y - 0.5f), ImVec2(b.Max.x - S(3), c.y + 0.5f), line);
      if (plus) dl->AddRectFilled(ImVec2(c.x - 0.5f, b.Min.y + S(3)), ImVec2(c.x + 0.5f, b.Max.y - S(3)), line);
      return hot && click;
    };
    char lbl[4];
    if (row_levels) {
      const ImRect g(ImVec2(outer.Min.x, rect.Min.y), ImVec2(rect.Min.x, cells.Max.y));
      dl->AddRectFilled(g.Min, g.Max, t.header_bg);
      for (int k = 1; k <= row_levels + 1; ++k) {
        std::snprintf(lbl, sizeof(lbl), "%d", k);
        if (button(ImVec2(outer.Min.x + lvl_w * (static_cast<float>(k) - 0.5f), rect.Min.y + header_h * 0.5f), lbl, std::string("##outline_rows_") + lbl)) {
          act.outline_level = k;
          act.outline_level_rows = true;
        }
      }
      const auto& d = *sheet.rows;
      for (const Pane& p : panes) {
        if (p.rect.Min.x != cells.Min.x) continue;
        dl->PushClipRect(ImVec2(outer.Min.x, p.rect.Min.y), ImVec2(rect.Min.x, p.rect.Max.y), true);
        for (const Line& l : p.rows) {
          const int lv = d.Level(l.index), prev = l.index > 0 ? d.Level(l.index - 1) : 0, next = d.Level(l.index + 1);
          for (int k = 1; k <= row_levels; ++k) {
            const float x = outer.Min.x + lvl_w * (static_cast<float>(k) - 0.5f);
            if (lv >= k) dl->AddRectFilled(ImVec2(x - 0.5f, l.pos), ImVec2(x + 0.5f, l.pos + l.size), line);
            // the summary row after a group (before it when Outline Settings say summary rows are above): its +/- button
            if (lv < k && (sheet.outline_below ? prev >= k : next >= k)) {
              const auto gi = sheet.outline_below ? l.index - 1 : l.index + 1;
              const bool collapsed = d.IsHidden(gi);
              if (sign(ImVec2(x, l.pos + l.size * 0.5f), collapsed, "##outline_row_" + std::to_string(l.index + 1))) {
                act.outline_toggle = true;
                act.outline_rows = true;
                act.outline_index = static_cast<uint32_t>(gi);
                act.outline_toggle_level = k;
                act.outline_collapse = !collapsed;
              }
            }
          }
        }
        dl->PopClipRect();
      }
    }
    if (col_levels) {
      const ImRect g(ImVec2(rect.Min.x, outer.Min.y), ImVec2(cells.Max.x, rect.Min.y));
      dl->AddRectFilled(g.Min, g.Max, t.header_bg);
      for (int k = 1; k <= col_levels + 1; ++k) {
        std::snprintf(lbl, sizeof(lbl), "%d", k);
        if (button(ImVec2(rect.Min.x + row_hdr_w * 0.5f, outer.Min.y + lvl_w * (static_cast<float>(k) - 0.5f)), lbl, std::string("##outline_cols_") + lbl)) {
          act.outline_level = k;
          act.outline_level_rows = false;
        }
      }
      const auto& d = *sheet.cols;
      for (const Pane& p : panes) {
        if (p.rect.Min.y != cells.Min.y) continue;
        dl->PushClipRect(ImVec2(p.rect.Min.x, outer.Min.y), ImVec2(p.rect.Max.x, rect.Min.y), true);
        for (const Line& l : p.cols) {
          const int lv = d.Level(l.index), prev = l.index > 0 ? d.Level(l.index - 1) : 0, next = d.Level(l.index + 1);
          for (int k = 1; k <= col_levels; ++k) {
            const float y = outer.Min.y + lvl_w * (static_cast<float>(k) - 0.5f);
            if (lv >= k) dl->AddRectFilled(ImVec2(l.pos, y - 0.5f), ImVec2(l.pos + l.size, y + 0.5f), line);
            if (lv < k && (sheet.outline_right ? prev >= k : next >= k)) {
              const auto gi = sheet.outline_right ? l.index - 1 : l.index + 1;
              const bool collapsed = d.IsHidden(gi);
              if (sign(ImVec2(l.pos + l.size * 0.5f, y), collapsed, "##outline_col_" + core::ColumnName(static_cast<uint32_t>(l.index)))) {
                act.outline_toggle = true;
                act.outline_rows = false;
                act.outline_index = static_cast<uint32_t>(gi);
                act.outline_toggle_level = k;
                act.outline_collapse = !collapsed;
              }
            }
          }
        }
        dl->PopClipRect();
      }
    }
    if (row_levels && col_levels) dl->AddRectFilled(outer.Min, ImVec2(rect.Min.x, rect.Min.y), t.header_bg);
    ImGui::PopFont();
  }

  // ---- Hit testing ----
  auto pane_at = [&](ImVec2 m) -> const Pane* {
    for (const Pane& p : panes) {
      if (m.x >= p.rect.Min.x && m.x < p.rect.Max.x && m.y >= p.rect.Min.y && m.y < p.rect.Max.y) return &p;
    }
    // outside the grid: the nearest pane by coordinates (while drag-selecting)
    const Pane* best = &main;
    for (const Pane& p : panes) {
      const bool in_x = m.x >= p.rect.Min.x && m.x < p.rect.Max.x, in_y = m.y >= p.rect.Min.y && m.y < p.rect.Max.y;
      if (in_x || in_y) {
        if ((in_x && ((m.y < cells.Min.y && p.rect.Min.y == cells.Min.y) || (m.y >= cells.Max.y && p.rect.Max.y == cells.Max.y))) ||
            (in_y && ((m.x < cells.Min.x && p.rect.Min.x == cells.Min.x) || (m.x >= cells.Max.x && p.rect.Max.x == cells.Max.x))))
          best = &p;
      }
    }
    return best;
  };
  auto hit_row = [&](const Pane& p, float y) -> int64_t {
    if (p.rows.empty()) return std::clamp<int64_t>(p.first_row, 0, row_limit - 1);  // the blank main pane
    if (y < p.rect.Min.y) return p.scroll_rows ? std::max<int64_t>(fr_end, p.rows.front().index - 1) : p.rows.front().index;
    for (const Line& l : p.rows) {
      if (y < l.pos + l.size) return l.index;
    }
    return p.scroll_rows ? std::min(row_limit - 1, p.rows.back().index + 1) : p.rows.back().index;
  };
  auto hit_col = [&](const Pane& p, float x) -> int64_t {
    if (p.cols.empty()) return std::clamp<int64_t>(p.first_col, 0, col_limit - 1);
    if (x < p.rect.Min.x) return p.scroll_cols ? std::max<int64_t>(fc_end, p.cols.front().index - 1) : p.cols.front().index;
    for (const Line& l : p.cols) {
      if (x < l.pos + l.size) return l.index;
    }
    return p.scroll_cols ? std::min(col_limit - 1, p.cols.back().index + 1) : p.cols.back().index;
  };
  // cell under the mouse (across panes)
  auto cell_at = [&](ImVec2 m, uint32_t* r, uint32_t* c) {
    const Pane* p = pane_at(m);
    *r = static_cast<uint32_t>(hit_row(*p, m.y));
    *c = static_cast<uint32_t>(hit_col(*p, m.x));
  };

  auto merge_at = [&](uint32_t r, uint32_t c) {
    for (const Rect& m : *sheet.merges) {
      if (m.Contains(r, c)) return m;
    }
    return Rect::Cell(r, c);
  };

  // point mode: clicking a cell while typing a formula inserts a reference
  const bool pointing = edit.active && CanInsertRef(edit);
  // whole: 1 whole columns (B:D), 2 whole rows (3:5), as a header click inserts them
  auto insert_ref = [&](uint32_t r0, uint32_t c0, uint32_t r1, uint32_t c1, int whole = 0) {
    std::string ref;
    Rect rr{std::min(r0, r1), std::min(c0, c1), std::max(r0, r1), std::max(c0, c1)};
    // whole columns (rows) pointed at take in the merged cells they cross (Excel 16, measured by clicks 2026-12-01: =SUM(
    // and column B beside B3:C4 merged is =SUM(B:C))
    for (bool grew = whole != 0; grew;) {
      grew = false;
      for (const Rect& m : *sheet.merges) {
        uint32_t &lo = whole == 1 ? rr.c0 : rr.r0, &hi = whole == 1 ? rr.c1 : rr.r1;
        const uint32_t m0 = whole == 1 ? m.c0 : m.r0, m1 = whole == 1 ? m.c1 : m.r1;
        if (m1 < lo || m0 > hi || (m0 >= lo && m1 <= hi)) continue;
        lo = std::min(lo, m0), hi = std::max(hi, m1);
        grew = true;
      }
    }
    const core::CellPos from{edit.r, edit.c};
    auto rc = [](char k, int64_t off) { return off == 0 ? std::string(1, k) : std::string(1, k) + "[" + std::to_string(off) + "]"; };
    if (whole == 1) {
      ref = edit.r1c1 ? rc('C', int64_t{rr.c0} - from.col) + (rr.c0 == rr.c1 ? std::string() : ":" + rc('C', int64_t{rr.c1} - from.col))
                      : core::ColumnName(rr.c0) + ":" + core::ColumnName(rr.c1);
    } else if (whole == 2) {
      ref = edit.r1c1 ? rc('R', int64_t{rr.r0} - from.row) + (rr.r0 == rr.r1 ? std::string() : ":" + rc('R', int64_t{rr.r1} - from.row))
                      : std::to_string(rr.r0 + 1) + ":" + std::to_string(rr.r1 + 1);
    } else if (edit.r1c1) {
      ref = formula::RangeR1C1(rr, &from);  // relative to the edited cell, like Excel's R1C1 point mode
    } else {
      // a colored box dragged to a new place keeps the $ signs of its reference
      bool ca0 = false, ra0 = false, ca1 = false, ra1 = false;
      if (edit.box_drag && !edit.box_orig.empty()) {
        std::string_view o = edit.box_orig;
        if (const size_t bang = o.rfind('!'); bang != std::string_view::npos) o = o.substr(bang + 1);
        const size_t colon = o.find(':');
        auto flags = [](std::string_view part, bool* ca, bool* ra) {
          *ca = !part.empty() && part[0] == '$';
          *ra = part.size() > 1 && part.find('$', 1) != std::string_view::npos;
        };
        flags(o.substr(0, colon), &ca0, &ra0);
        if (colon != std::string_view::npos) flags(o.substr(colon + 1), &ca1, &ra1);
        else ca1 = ca0, ra1 = ra0;
      }
      ref = rr.IsCell() ? core::CellA1(rr.r0, rr.c0, ra0, ca0) : core::CellA1(rr.r0, rr.c0, ra0, ca0) + ":" + core::CellA1(rr.r1, rr.c1, ra1, ca1);
    }
    // a dynamic array's whole spill range pointed at is its spill reference: =SUM( Up Ctrl+Shift+Up over F1:F3 of
    // =SEQUENCE(3) is =SUM(F1#) (Excel 16, measured by keys 2026-12-08, key_diff seed 7948)
    if (whole == 0 && !edit.box_drag && !rr.IsCell() && !sheet.spills->empty()) {
      uint32_t ar = 0, ac = 0;
      if (const model::SpillRange* sp = sheet.SpillAt(rr.r0, rr.c0, &ar, &ac); sp && !sp->cse && sp->rect == rr) {
        ref = (edit.r1c1 ? formula::RangeR1C1(Rect::Cell(ar, ac), &from) : core::CellA1(ar, ac)) + "#";
      }
    }
    if (sheet.id != edit.sheet) ref = core::QuoteSheetName(sheet.name) + "!" + ref;
    // a PivotTable's value (GETPIVOTDATA), a table's part (Table1[Px]): the app's text for what is pointed at; a box
    // dragged keeps its kind of reference
    // (one added by Ctrl+click is plain A1, in a table too: Excel 16, measured by clicks 2026-12-01)
    if (whole == 0 && !edit.box_drag && edit.comma_at < 0 && opt.point_text) {
      if (std::string t = opt.point_text(sheet.id, rr); !t.empty()) {
        if (t.find('[') != std::string::npos) edit.point_plain = ref, edit.point_struct = t;
        ref = std::move(t);
      }
    }
    // Ctrl+click's comma: the edit box writes back its own text the frame the click takes its focus, dropping the
    // comma (and the reference) put in that frame; the drag goes on from the text with the comma again
    if (edit.comma_at >= 0 && edit.comma_at <= static_cast<int>(edit.text.size())) {
      // the table's cell pointed at before the Ctrl+click is plain A1 too: =SUM( B3, Ctrl+click D5 from F3 beside a
      // table is =SUM(B3,D5), where B3 alone is =SUM(Table1[@Qty]) (Excel 16, measured by keys and clicks 2026-12-15,
      // key_diff seed 13501, 25 cases)
      // (comma_at stays where the comma was put in the box's own text, which the box may write back in the click's frame:
      // the plain text is put in again whenever the table's text is found there, and the comma goes after either)
      int pos = edit.comma_at;
      if (!edit.point_struct.empty()) {
        const int ps = edit.comma_at - static_cast<int>(edit.point_struct.size());
        const int moved = static_cast<int>(edit.point_plain.size()) - static_cast<int>(edit.point_struct.size());
        if (ps >= 0 && edit.text.compare(static_cast<size_t>(ps), edit.point_struct.size(), edit.point_struct) == 0) {
          edit.text.replace(static_cast<size_t>(ps), edit.point_struct.size(), edit.point_plain);
          pos += moved;
        } else if (ps >= 0 && pos + moved <= static_cast<int>(edit.text.size()) &&
                   edit.text.compare(static_cast<size_t>(ps), edit.point_plain.size(), edit.point_plain) == 0) {
          pos += moved;
        }
        pos = std::clamp(pos, 0, static_cast<int>(edit.text.size()));
      }
      if (pos == static_cast<int>(edit.text.size()) || edit.text[static_cast<size_t>(pos)] != ',') {
        edit.text.insert(static_cast<size_t>(pos), ",");
      }
      edit.ref_begin = std::max(edit.ref_begin, pos + 1);
      edit.ref_end = std::max(edit.ref_end, edit.ref_begin);
    }
    if (edit.ref_begin < 0) {
      edit.ref_begin = core::Utf8Caret(edit.text, edit.caret);
      edit.ref_end = edit.ref_begin;
    }
    // the text may have changed under the span (an edit committed or replaced meanwhile): stay inside it
    edit.ref_begin = core::Utf8Caret(edit.text, edit.ref_begin);
    edit.ref_end = std::max(core::Utf8Caret(edit.text, edit.ref_end), edit.ref_begin);
    std::string next = edit.text;
    next.replace(static_cast<size_t>(edit.ref_begin), static_cast<size_t>(std::min<int>(edit.ref_end, static_cast<int>(next.size())) - edit.ref_begin), ref);
    edit.ref_end = edit.ref_begin + static_cast<int>(ref.size());
    SetEditText(edit, std::move(next), edit.ref_end);
    edit.focus_request = true;
  };

  // Ctrl+click while pointing: one more reference after a comma (=SUM(A1,B3)), as a multiple selection adds an area.
  // The comma goes into the text the reference is then written into (one change for the edit box), after the
  // reference pointed at (its span) or, when the span was let go, at the caret
  auto ctrl_comma = [&]() {
    if (!io.KeyCtrl || io.KeyShift) return;
    const int n = static_cast<int>(edit.text.size());
    const int at = edit.ref_begin >= 0 && edit.ref_end >= edit.ref_begin && edit.ref_end <= n ? edit.ref_end : std::clamp(edit.caret, 0, n);
    if (at > 0 && !std::strchr("=+-*/^&(,;:<> ", edit.text[static_cast<size_t>(at - 1)])) {
      edit.text.insert(static_cast<size_t>(at), ",");
      edit.ref_begin = edit.ref_end = at + 1;
      edit.comma_at = at;  // kept while the mouse is down (insert_ref)
    }
  };

  // ---- Mouse: cells ----
  // point mode: while typing a formula the edit box stays the active item, so the grid button gets no clicks -> read the mouse state directly
  bool pointed_now = false;
  const bool mouse_on_cells = ImGui::IsMouseClicked(ImGuiMouseButton_Left) && cells.Contains(io.MousePos) && !panes.empty() &&
                              ImGui::IsWindowHovered(ImGuiHoveredFlags_AllowWhenBlockedByActiveItem) &&
                              !(editing_here && edit.field_rect.Contains(io.MousePos));
  // Excel: a colored reference box has handles at its corners (drag: resize the reference) and a border (drag: move it)
  if (edit.active && !refboxes.empty() && mouse_on_cells) {
    const Pane* p = pane_at(io.MousePos);
    const float m = S(4), mx = io.MousePos.x, my = io.MousePos.y;
    for (auto it = refboxes.rbegin(); it != refboxes.rend() && p && p->Valid(); ++it) {
      const RefBox& rb = *it;
      if (rb.begin < 0 || rb.end > static_cast<int>(edit.text.size())) continue;
      const Rect vis{static_cast<uint32_t>(p->rows.front().index), static_cast<uint32_t>(p->cols.front().index), static_cast<uint32_t>(p->rows.back().index),
                     static_cast<uint32_t>(p->cols.back().index)};
      if (!rb.rect.Intersects(vis)) continue;
      const float x0 = rb.rect.c0 < vis.c0 ? -1e9f : ColX(ctx, *p, rb.rect.c0), x1 = rb.rect.c1 > vis.c1 ? 1e9f : ColX(ctx, *p, static_cast<int64_t>(rb.rect.c1) + 1);
      const float y0 = rb.rect.r0 < vis.r0 ? -1e9f : RowY(ctx, *p, rb.rect.r0), y1 = rb.rect.r1 > vis.r1 ? 1e9f : RowY(ctx, *p, static_cast<int64_t>(rb.rect.r1) + 1);
      const bool near_l = std::fabs(mx - x0) <= m, near_r = std::fabs(mx - x1) <= m, near_t = std::fabs(my - y0) <= m, near_b = std::fabs(my - y1) <= m;
      const bool in_x = mx >= x0 - m && mx <= x1 + m, in_y = my >= y0 - m && my <= y1 + m;
      const bool corner = (near_l || near_r) && (near_t || near_b);
      const bool border = !corner && ((in_y && (near_l || near_r)) || (in_x && (near_t || near_b)));
      if (!corner && !border) continue;
      uint32_t r, c;
      cell_at(io.MousePos, &r, &c);
      edit.ref_begin = rb.begin;
      edit.ref_end = rb.end;
      edit.box_orig = edit.text.substr(static_cast<size_t>(rb.begin), static_cast<size_t>(rb.end - rb.begin));
      edit.ref_whole = 0;
      if (corner) {  // the opposite corner stays
        edit.box_drag = 1;
        edit.ref_r0 = near_t ? rb.rect.r1 : rb.rect.r0;
        edit.ref_c0 = near_l ? rb.rect.c1 : rb.rect.c0;
      } else {
        edit.box_drag = 2;
        edit.box_grab_r = std::clamp(r, rb.rect.r0, rb.rect.r1) - rb.rect.r0;
        edit.box_grab_c = std::clamp(c, rb.rect.c0, rb.rect.c1) - rb.rect.c0;
        edit.box_h = rb.rect.r1 - rb.rect.r0;
        edit.box_w = rb.rect.c1 - rb.rect.c0;
      }
      edit.ref_dragging = true;
      edit.kpoint = false;
      edit.kp_from_set = false;  // a click points as from the active cell (not measured into merged cells)
      edit.focus_request = true;
      pointed_now = true;
      act.clicked = true;
      break;
    }
  }
  if (pointing && !pointed_now && mouse_on_cells) {
    uint32_t r, c;
    cell_at(io.MousePos, &r, &c);
    if (edit.sheet != sheet.id || !(r == edit.r && c == edit.c)) {
      edit.ref_whole = 0;
      edit.box_drag = 0;
      // the place the keys came into the edited merged cell by is used up by the entry's first pointing, a click's as an
      // arrow's: the move after the entry starts from the merged cell's first cell (Excel 16, measured by clicks: C2,
      // Enter into B3:C4, = click E5, Enter is B5; key_diff seed 16861)
      if (selst.act_r == edit.r && selst.act_c == edit.c) selst.in_r = selst.in_c = UINT32_MAX;
      if (io.KeyShift && edit.kpoint && edit.ref_begin >= 0) {
        // Shift+click: the reference pointed at grows from its anchor to the clicked cell (A1 -> A1:A5)
        edit.ref_dragging = true;
        edit.ref_r0 = edit.kp_ar;
        edit.ref_c0 = edit.kp_ac;
        edit.kp_r = r;
        edit.kp_c = c;
        insert_ref(edit.kp_ar, edit.kp_ac, r, c);
      } else if (io.KeyCtrl && !io.KeyShift && edit.kpoint && edit.ref_begin >= 0 && !(selst.areas.size() == 1 && selst.areas[0].IsCell()) &&
                 std::any_of(sel_areas.begin(), sel_areas.end(), [&](const Rect& a) { return a.Contains(r, c); })) {
        // Ctrl+click on a cell of the selection after a cell was pointed at takes it out of the selection and points at
        // nothing: =sum( B3, Ctrl+click on D5 of D:F leaves D6:F1048576,E5:F5,D1:F4 and enters =SUM(B3) (Excel 16,
        // measured by clicks 2026-12-09, key_diff seed 7964); outside the selection it adds ,D5. The entry goes to the
        // selection's new active cell: =sum( C3, Ctrl+click on C4 of B:D edited in B3 enters =SUM(C3) in B1, and with
        // nothing pointed at yet (or only the edited cell clicked) the Ctrl+click points, =SUM(C4) in B3 (measured
        // 2026-12-10, key_diff seed 7969)
        std::vector<Rect> order = AreasInExcelOrder(selst);
        const Rect whole = merge_at(r, c);
        ReplaceAreas(selst, CutAreas(order, whole, &whole), row_limit, col_limit);
        edit.r = selst.act_r;
        edit.c = selst.act_c;
        act.selection_changed = true;
        edit.focus_request = true;
      } else {
        const Rect whole = merge_at(r, c);  // a merged cell is pointed at by its first cell (measured by clicks)
        r = whole.r0, c = whole.c0;
        ctrl_comma();
        edit.ref_dragging = true;
        edit.ref_r0 = r;
        edit.ref_c0 = c;
        edit.kpoint = true;
        edit.kp_r = edit.kp_ar = r;
        edit.kp_c = edit.kp_ac = c;
        insert_ref(r, c, r, c);
      }
      pointed_now = true;
      act.clicked = true;
    }
  }
  if (edit.ref_dragging && !edit.active) edit.ref_dragging = false;
  if (!edit.active || !ImGui::IsMouseDown(ImGuiMouseButton_Left)) {
    if (!pointed_now && edit.comma_at >= 0) edit.comma_at = -1, edit.point_struct.clear();  // the Ctrl+click is over
  }
  if (edit.ref_dragging && !pointed_now && ImGui::IsMouseDown(ImGuiMouseButton_Left)) {
    uint32_t r, c;
    cell_at(io.MousePos, &r, &c);
    if (edit.ref_whole == 1) {
      const Pane* hp = pane_at(ImVec2(io.MousePos.x, cells.Min.y + 1));
      insert_ref(0, edit.ref_c0, 0, static_cast<uint32_t>(hit_col(*hp, io.MousePos.x)), 1);
    } else if (edit.ref_whole == 2) {
      const Pane* hp = pane_at(ImVec2(cells.Min.x + 1, io.MousePos.y));
      insert_ref(edit.ref_r0, 0, static_cast<uint32_t>(hit_row(*hp, io.MousePos.y)), 0, 2);
    } else if (edit.box_drag == 2) {
      // a box taller or wider than the sheet's cells (A:A on a sheet with fewer rows) stays where it starts: a negative
      // upper bound made std::clamp fail in a debug build (chaos seed 5099)
      const uint32_t nr = static_cast<uint32_t>(std::clamp<int64_t>(int64_t{r} - edit.box_grab_r, 0, std::max<int64_t>(0, row_limit - 1 - edit.box_h)));
      const uint32_t nc = static_cast<uint32_t>(std::clamp<int64_t>(int64_t{c} - edit.box_grab_c, 0, std::max<int64_t>(0, col_limit - 1 - edit.box_w)));
      insert_ref(nr, nc, nr + edit.box_h, nc + edit.box_w);
    } else if (const Rect from = merge_at(edit.ref_r0, edit.ref_c0); from.Contains(r, c) && !from.IsCell()) {
      insert_ref(edit.ref_r0, edit.ref_c0, edit.ref_r0, edit.ref_c0);  // still on the merged cell the drag began on
    } else {
      edit.kp_r = r;
      edit.kp_c = c;
      insert_ref(edit.ref_r0, edit.ref_c0, r, c);
    }
    // dragged outside the grid: autoscroll
    const float ddy = io.MousePos.y < cells.Min.y ? io.MousePos.y - cells.Min.y : (io.MousePos.y > cells.Max.y ? io.MousePos.y - cells.Max.y : 0.0f);
    const float ddx = io.MousePos.x < cells.Min.x ? io.MousePos.x - cells.Min.x : (io.MousePos.x > cells.Max.x ? io.MousePos.x - cells.Max.x : 0.0f);
    if (ddy != 0.0f) ScrollBy(view.v, *sheet.rows, view.split ? 0 : fr_end, row_limit, static_cast<int64_t>(ddy / S(20)) + (ddy > 0 ? 1 : -1));
    if (ddx != 0.0f) ScrollBy(view.h, *sheet.cols, view.split ? 0 : fc_end, col_limit, static_cast<int64_t>(ddx / S(60)) + (ddx > 0 ? 1 : -1));
    if (ddx != 0.0f || ddy != 0.0f) RequestRedrawIn(0.03);
  }

  ImGui::SetCursorScreenPos(cells.Min);
  if (opt.overlay) ImGui::SetNextItemAllowOverlap();
  // no cell drawn at all: nothing under the mouse to click, select or drag
  if (panes.empty()) ImGui::BeginDisabled();
  ImGui::InvisibleButton("##cells", cells.GetSize(), ImGuiButtonFlags_MouseButtonLeft | ImGuiButtonFlags_MouseButtonRight);
  if (panes.empty()) ImGui::EndDisabled();
  const bool cells_hovered = ImGui::IsItemHovered() && !view.split_drag;  // dragging a split bar doesn't select cells
  // fill handle hit (bottom-right corner of the selection)
  bool over_fill_handle = false;
  if (opt.cell_drag_drop && cells_hovered && selst.areas.size() == 1 && !edit.active) {
    const Rect& s = sel_areas.back();
    for (const Pane& p : panes) {
      const Rect vis{static_cast<uint32_t>(p.rows.front().index), static_cast<uint32_t>(p.cols.front().index), static_cast<uint32_t>(p.rows.back().index),
                     static_cast<uint32_t>(p.cols.back().index)};
      if (s.r1 > vis.r1 || s.c1 > vis.c1 || s.r1 < vis.r0 || s.c1 < vis.c0) continue;
      const ImVec2 hp(ColX(ctx, p, static_cast<int64_t>(s.c1) + 1), RowY(ctx, p, static_cast<int64_t>(s.r1) + 1));
      if (std::fabs(io.MousePos.x - hp.x) <= S(4) && std::fabs(io.MousePos.y - hp.y) <= S(4)) over_fill_handle = true;
    }
  }
  // the border of the selection: drag it to move the cells (Ctrl: copy)
  bool over_border = false;
  int border_edge = 0;  // the edge under the mouse: 1 top, 2 bottom, 3 left, 4 right (a double-click jumps that way)
  if (opt.cell_drag_drop && cells_hovered && !over_fill_handle && selst.areas.size() == 1 && !edit.active && !pointing && selst.mode != SelectMode::All) {
    const Rect& s = sel_areas.back();
    for (const Pane& p : panes) {
      const Rect vis{static_cast<uint32_t>(p.rows.front().index), static_cast<uint32_t>(p.cols.front().index), static_cast<uint32_t>(p.rows.back().index),
                     static_cast<uint32_t>(p.cols.back().index)};
      if (!s.Intersects(vis) || !p.rect.Contains(io.MousePos)) continue;
      const float x0 = s.c0 < vis.c0 ? -1e9f : ColX(ctx, p, s.c0), x1 = s.c1 > vis.c1 ? 1e9f : ColX(ctx, p, static_cast<int64_t>(s.c1) + 1);
      const float y0 = s.r0 < vis.r0 ? -1e9f : RowY(ctx, p, s.r0), y1 = s.r1 > vis.r1 ? 1e9f : RowY(ctx, p, static_cast<int64_t>(s.r1) + 1);
      const float m = S(3), mx = io.MousePos.x, my = io.MousePos.y;
      const bool in_x = mx >= x0 - m && mx <= x1 + m, in_y = my >= y0 - m && my <= y1 + m;
      if ((in_y && (std::fabs(mx - x0) <= m || std::fabs(mx - x1) <= m)) || (in_x && (std::fabs(my - y0) <= m || std::fabs(my - y1) <= m))) {
        over_border = true;
        if (in_x && std::fabs(my - y0) <= m) border_edge = 1;
        else if (in_x && std::fabs(my - y1) <= m) border_edge = 2;
        else if (std::fabs(mx - x0) <= m) border_edge = 3;
        else border_edge = 4;
      }
    }
  }
  // Excel's cursors: the white cross over cells (selecting or pointing), the thin black cross on the fill handle, the
  // four-headed arrow on the selection's border
  if (cells_hovered || (ImGui::IsItemActive() && view.dragging)) ImGui::SetMouseCursor(kCursorCell);
  if (over_fill_handle || view.fill_dragging) ImGui::SetMouseCursor(kCursorFill);
  if (over_border || view.move_dragging) ImGui::SetMouseCursor(ImGuiMouseCursor_ResizeAll);
  // Draw Borders: the pencil (the eraser for Erase Border) over the cells, the fill handle and the border included
  if (opt.pen && (cells_hovered || view.pen_dragging)) ImGui::SetMouseCursor(opt.pen == 3 ? kCursorEraser : kCursorPencil);
  // Escape during a drag of the border or the fill handle cancels it: nothing happens when the button goes up (Excel)
  if ((view.move_dragging || view.fill_dragging) && ImGui::IsKeyPressed(ImGuiKey_Escape, false)) {
    view.move_dragging = view.fill_dragging = false;
    view.move_insert = 0;
    view.right_drag = false;
  }
  // Ctrl while dragging: a copy (the border) or the other kind of fill (the fill handle); Excel's cursor gets a small "+"
  if ((view.move_dragging || view.fill_dragging) && io.KeyCtrl && !view.move_insert) {
    const ImVec2 m = io.MousePos + ImVec2(S(9), -S(12));
    ImDrawList* fg = ImGui::GetForegroundDrawList();
    fg->AddRectFilled(m - ImVec2(S(1), S(1)), m + ImVec2(S(8), S(8)), IM_COL32_WHITE);
    fg->AddRectFilled(m + ImVec2(S(3), 0), m + ImVec2(S(4.5f), S(7)), IM_COL32_BLACK);
    fg->AddRectFilled(m + ImVec2(0, S(3)), m + ImVec2(S(7), S(4.5f)), IM_COL32_BLACK);
  }
  if (ImGui::IsItemActivated() && ImGui::IsMouseClicked(ImGuiMouseButton_Left)) {
    uint32_t r, c;
    cell_at(io.MousePos, &r, &c);
    act.clicked = true;
    if (opt.pen && !pointing) {
      // the border pen: the press draws, the selection stays (Excel 16, measured)
      if (edit.active) act.commit_edit = true;
      view.pen_dragging = true;
      view.pen_r0 = r;
      view.pen_c0 = c;
      view.pen_rect = Rect::Cell(r, c);
      act.pen_started = true;
    } else if (over_fill_handle && ImGui::IsMouseDoubleClicked(ImGuiMouseButton_Left)) {
      // a double-click on the fill handle (Excel 16, measured by clicks posted to its sheet window 2026-12-01 over 275
      // cases): cells under every selected column fill as far as those go on, over what is there (the shortest column
      // ends it); none under any fill to the last row of the region, up to a cell that holds something; some but not
      // all, or nothing selected to fill with, do nothing. It went as far as the column beside went and never over cells
      const Rect s = sel_areas.back();
      bool any = false;
      uint64_t under = 0;
      for (uint32_t cc = s.c0; cc <= s.c1; ++cc) {
        for (uint32_t rr = s.r0; rr <= s.r1 && !any; ++rr) any = !sheet.IsEmptyCell(rr, cc);
        if (int64_t{s.r1} + 1 < row_limit && !sheet.IsEmptyCell(s.r1 + 1, cc)) ++under;
      }
      int64_t end = -1;
      if (any && under == s.Cols()) {
        end = row_limit;
        for (uint32_t cc = s.c0; cc <= s.c1; ++cc) {
          int64_t rr = int64_t{s.r1} + 1;
          while (rr + 1 <= end && rr + 1 < row_limit && !sheet.IsEmptyCell(static_cast<uint32_t>(rr + 1), cc)) ++rr;
          end = std::min(end, rr);
        }
      } else if (any && under == 0) {
        end = engine::CurrentRegion(sheet, s.r1, s.c0).r1;
        for (int64_t rr = int64_t{s.r1} + 1; rr <= end; ++rr) {
          bool filled = false;
          for (uint32_t cc = s.c0; cc <= s.c1 && !filled; ++cc) filled = !sheet.IsEmptyCell(static_cast<uint32_t>(rr), cc);
          if (filled) end = rr - 1;
        }
      }
      // in a table its totals row ends it: the fill stops at the last data row (Excel 16, measured by clicks 2026-12-12;
      // finder f17-22 wrote over the total)
      for (const model::Table& tb : *sheet.tables) {
        if (tb.totals && tb.range.Contains(s) && s.r1 < tb.range.r1) end = std::min<int64_t>(end, int64_t{tb.range.r1} - 1);
      }
      view.fill_dragging = false;
      if (end > static_cast<int64_t>(s.r1)) {
        const Rect dest{s.r0, s.c0, static_cast<uint32_t>(end), s.c1};
        act.autofill = true;
        act.autofill_src = s;
        act.autofill_dest = dest;
        selst.areas.back() = dest;
        act.selection_changed = true;
      }
    } else if (over_fill_handle) {
      view.fill_dragging = true;
      view.fill_target = sel_areas.back();
    } else if (over_border && border_edge && ImGui::IsMouseDoubleClicked(ImGuiMouseButton_Left)) {
      // Excel: a double-click on the selection's edge jumps like Ctrl+arrow that way (Shift: and selects up to there)
      view.move_dragging = false;
      const bool rows = border_edge <= 2;
      const int dir = (border_edge == 2 || border_edge == 4) ? +1 : -1;
      const uint32_t fr = selst.act_r, fc = selst.act_c;
      const int64_t to = engine::CtrlJump(sheet, fr, fc, rows, dir);
      const uint32_t nr = rows ? static_cast<uint32_t>(std::clamp<int64_t>(to, 0, row_limit - 1)) : fr;
      const uint32_t nc = rows ? fc : static_cast<uint32_t>(std::clamp<int64_t>(to, 0, col_limit - 1));
      if (io.KeyShift) {
        const Rect a = selst.areas.back();
        selst.areas.back() = Rect{std::min(a.r0, nr), std::min(a.c0, nc), std::max(a.r1, nr), std::max(a.c1, nc)};
      } else {
        SelectCell(view, nr, nc, false);
      }
      EnsureVisible(sheet, view, nr, nc);
      act.selection_changed = true;
    } else if (over_border) {
      const Rect s = sel_areas.back();
      view.move_dragging = true;
      view.move_src = view.move_target = s;
      view.move_grab_r = std::clamp(r, s.r0, s.r1) - s.r0;
      view.move_grab_c = std::clamp(c, s.c0, s.c1) - s.c0;
    } else if (pointed_now) {
      // already handled above
    } else if (pointing && (edit.sheet != sheet.id || !(r == edit.r && c == edit.c))) {
      const Rect whole = merge_at(r, c);
      r = whole.r0, c = whole.c0;
      edit.ref_dragging = true;
      edit.ref_r0 = r;
      edit.ref_c0 = c;
      ctrl_comma();
      insert_ref(r, c, r, c);
    } else {
      if (edit.active) {
        act.commit_edit = true;
        act.click_commit = true;
        act.sel_before_click = selst;
      }
      if (opt.selectable && !opt.selectable(r, c)) {
        // a protected sheet that doesn't let this cell be selected: the click does nothing (Excel)
      } else if ((io.KeyCtrl || view.add_mode) && !io.KeyShift) {
        // add a selection area (Ctrl+click, or Shift+F8's Add to Selection); a Ctrl+click on selected cells takes
        // them out of the selection when the button goes up (Excel)
        bool on_selected = false;
        for (const Rect& sa : sel_areas) on_selected = on_selected || sa.Contains(merge_at(r, c));  // (a merged cell: all of it)
        view.deselecting = on_selected && io.KeyCtrl && !view.add_mode;
        // the areas are listed in the order they were picked, whichever is the active one (Excel 16, measured by clicks)
        std::vector<Rect> order = AreasInExcelOrder(selst);
        order.push_back(Rect::Cell(r, c));
        selst.areas = order;  // (the new one is last; Enter walks them on from it in that order, measured by keys 2026-12-01)
        selst.excel_order = std::move(order);
        selst.anc_r = r;
        selst.anc_c = c;
        selst.act_r = r;
        selst.act_c = c;
        selst.mode = SelectMode::Cells;
      } else {
        // Shift+click extends from the active cell (Excel), also one Tab or Enter moved inside the selection
        if (io.KeyShift || view.extend_mode) selst.anc_r = selst.act_r, selst.anc_c = selst.act_c;
        SelectCell(view, r, c, io.KeyShift || view.extend_mode);
        if (io.KeyShift && !view.extend_mode && !sheet.merges->empty()) {
          // to the merged cell clicked, whole, without growing over the merged cells it cuts (Excel 16, measured by clicks)
          selst.areas.back() = Rect::Cell(selst.anc_r, selst.anc_c).Union(merge_at(r, c));
          selst.as_is.push_back(selst.areas.back());
        }
      }
      if (!opt.selectable || opt.selectable(r, c)) {
        view.dragging = true;
        act.selection_changed = true;
      }
    }
  }
  // (a double-click on the selection's edge jumps, above; it doesn't also edit the cell it lands on)
  if (ImGui::IsItemHovered() && ImGui::IsMouseDoubleClicked(ImGuiMouseButton_Left) && !over_fill_handle && !over_border && !pointing && !opt.pen &&
      [&] {
        uint32_t r, c;
        cell_at(io.MousePos, &r, &c);
        return !opt.selectable || opt.selectable(r, c);
      }()) {
    act.double_click_cell = true;
    act.click_x = io.MousePos.x;
  }
  if (ImGui::IsItemClicked(ImGuiMouseButton_Right) && (over_fill_handle || over_border) && !view.move_dragging && !view.fill_dragging) {
    uint32_t r, c;
    cell_at(io.MousePos, &r, &c);
    const Rect s = sel_areas.back();
    view.right_drag = true;
    act.clicked = true;
    if (over_fill_handle) {
      view.fill_dragging = true;
      view.fill_target = s;
    } else {
      view.move_dragging = true;
      view.move_src = view.move_target = s;
      view.move_grab_r = std::clamp(r, s.r0, s.r1) - s.r0;
      view.move_grab_c = std::clamp(c, s.c0, s.c1) - s.c0;
    }
  } else if (ImGui::IsItemClicked(ImGuiMouseButton_Right)) {
    uint32_t r, c;
    cell_at(io.MousePos, &r, &c);
    bool inside = false;
    for (const Rect& a : sel_areas) inside = inside || a.Contains(r, c);
    if (!inside && (!opt.selectable || opt.selectable(r, c))) {
      SelectCell(view, r, c, false);
      act.selection_changed = true;
    }
    act.context_cells = true;
    act.clicked = true;
  }
  const ImGuiMouseButton drag_btn = view.right_drag ? ImGuiMouseButton_Right : ImGuiMouseButton_Left;
  const bool cells_active = ImGui::IsItemActive() && ImGui::IsMouseDown(drag_btn);
  if (cells_active) {
    uint32_t r, c;
    cell_at(io.MousePos, &r, &c);
    if (view.move_dragging) {
      const Rect s = view.move_src;
      const uint32_t nr = static_cast<uint32_t>(std::clamp<int64_t>(int64_t{r} - view.move_grab_r, 0, std::max<int64_t>(0, row_limit - static_cast<int64_t>(s.Rows()))));
      const uint32_t nc = static_cast<uint32_t>(std::clamp<int64_t>(int64_t{c} - view.move_grab_c, 0, std::max<int64_t>(0, col_limit - static_cast<int64_t>(s.Cols()))));
      view.move_target = Rect{nr, nc, nr + s.r1 - s.r0, nc + s.c1 - s.c0};
      // Shift: insert between rows or columns, at the cell boundary nearest the mouse (Excel); whole rows / columns
      // always go between rows / columns
      view.move_insert = 0;
      if (io.KeyShift && !view.right_drag) {
        const Pane* mp = pane_at(io.MousePos);
        const float x0 = ColX(ctx, *mp, c), x1 = ColX(ctx, *mp, int64_t{c} + 1), y0 = RowY(ctx, *mp, r), y1 = RowY(ctx, *mp, int64_t{r} + 1);
        const float dt = io.MousePos.y - y0, db = y1 - io.MousePos.y, dlf = io.MousePos.x - x0, drt = x1 - io.MousePos.x;
        const bool full_rows = s.c0 == 0 && s.c1 >= col_limit - 1, full_cols = s.r0 == 0 && s.r1 >= row_limit - 1;
        const bool between_rows = full_rows ? true : full_cols ? false : std::min(dt, db) <= std::min(dlf, drt);
        if (between_rows) {
          view.move_insert = 1;
          view.ins_r = static_cast<uint32_t>(std::min<int64_t>(dt <= db ? r : int64_t{r} + 1, row_limit - 1));
          view.ins_c = nc;
        } else {
          view.move_insert = 2;
          view.ins_c = static_cast<uint32_t>(std::min<int64_t>(dlf <= drt ? c : int64_t{c} + 1, col_limit - 1));
          view.ins_r = nr;
        }
        // at the cells' own place it changes nothing: no bar
        const bool own = between_rows ? (view.ins_r >= s.r0 && view.ins_r <= s.r1 + 1 && view.ins_c == s.c0)
                                      : (view.ins_c >= s.c0 && view.ins_c <= s.c1 + 1 && view.ins_r == s.r0);
        if (own) view.move_insert = 0, view.move_target = s;
      }
      // Excel's tip: where the cells go (the address of the drop)
      if (!(view.move_target == s) || view.move_insert) {
        Rect at = view.move_target;
        if (view.move_insert == 1) at = Rect{view.ins_r, view.ins_c, view.ins_r + s.r1 - s.r0, view.ins_c + s.c1 - s.c0};
        if (view.move_insert == 2) at = Rect{view.ins_r, view.ins_c, view.ins_r + s.r1 - s.r0, view.ins_c + s.c1 - s.c0};
        const bool full_rows = at.c0 == 0 && at.c1 >= col_limit - 1, full_cols = at.r0 == 0 && at.r1 >= row_limit - 1;
        std::string addr;
        if (full_rows) addr = std::to_string(at.r0 + 1) + ":" + std::to_string(at.r1 + 1);
        else if (full_cols) {
          const std::string a0 = core::CellA1(0, at.c0), a1 = core::CellA1(0, at.c1);
          addr = a0.substr(0, a0.size() - 1) + ":" + a1.substr(0, a1.size() - 1);
        } else addr = core::CellA1(at.r0, at.c0) + (at.IsCell() ? std::string() : ":" + core::CellA1(at.r1, at.c1));
        ImGui::SetTooltip("%s", addr.c_str());
      }
    } else if (view.fill_dragging) {
      // extends in one direction only (the one farther from the selection)
      const Rect s = sel_areas.back();
      Rect tgt = s;
      const int64_t dr = r > s.r1 ? int64_t{r} - s.r1 : (r < s.r0 ? int64_t{r} - s.r0 : 0);
      const int64_t dc = c > s.c1 ? int64_t{c} - s.c1 : (c < s.c0 ? int64_t{c} - s.c0 : 0);
      if (dr == 0 && dc == 0) {
        // back inside the selection (Excel): the cells after the mouse are cleared on release
        if (int64_t{s.r1} - r >= int64_t{s.c1} - c) tgt.r1 = r;
        else tgt.c1 = c;
      } else if (std::llabs(dr) >= std::llabs(dc)) {
        if (dr > 0) tgt.r1 = r;
        else if (dr < 0) tgt.r0 = r;
      } else {
        if (dc > 0) tgt.c1 = c;
        else if (dc < 0) tgt.c0 = c;
      }
      view.fill_target = tgt;
      if (opt.fill_tip && tgt.Contains(s) && !(tgt == s) && !io.KeyShift) {
        if (!(view.fill_tip_for == tgt) || view.fill_tip_ctrl != io.KeyCtrl) {
          view.fill_tip_for = tgt;
          view.fill_tip_ctrl = io.KeyCtrl;
          view.fill_tip = opt.fill_tip(s, tgt, io.KeyCtrl);
        }
        if (!view.fill_tip.empty()) ImGui::SetTooltip("%s", view.fill_tip.c_str());
      }
    } else if (edit.ref_dragging) {
      insert_ref(edit.ref_r0, edit.ref_c0, r, c);
    } else if (view.pen_dragging) {
      view.pen_rect = Rect{std::min(view.pen_r0, r), std::min(view.pen_c0, c), std::max(view.pen_r0, r), std::max(view.pen_c0, c)};
    } else if (view.dragging && io.MouseDragMaxDistanceSqr[drag_btn] < 4.0f) {
      // the mouse hasn't moved since the press: no drag, though the cell under it changed (an entry the click ended
      // shrank its row under the mouse, and B3 clicked selected B3:B4; finder f5-7, Excel 16 selects B3 alone); the
      // active cell stays at the anchor, as while dragging (a Shift+click's area keeps it where it was)
      selst.act_r = selst.anc_r;
      selst.act_c = selst.anc_c;
    } else if (view.dragging) {
      selst.act_r = r;
      selst.act_c = c;
      // (a Shift+click's area stays as it made it while the mouse is still on the cell clicked)
      const bool held = selst.AsIs(selst.areas.back()) && Rect::Cell(selst.anc_r, selst.anc_c).Union(merge_at(r, c)) == selst.areas.back();
      if (!held) selst.areas.back() = Rect{std::min(selst.anc_r, r), std::min(selst.anc_c, c), std::max(selst.anc_r, r), std::max(selst.anc_c, c)};
      // the active cell stays at the anchor while dragging (Excel behavior)
      selst.act_r = selst.anc_r;
      selst.act_c = selst.anc_c;
      act.selection_changed = true;
    }
    const float dy = io.MousePos.y < cells.Min.y ? io.MousePos.y - cells.Min.y : (io.MousePos.y > cells.Max.y ? io.MousePos.y - cells.Max.y : 0.0f);
    const float dx = io.MousePos.x < cells.Min.x ? io.MousePos.x - cells.Min.x : (io.MousePos.x > cells.Max.x ? io.MousePos.x - cells.Max.x : 0.0f);
    if (dy != 0.0f) ScrollBy(view.v, *sheet.rows, fr_end, row_limit, static_cast<int64_t>(dy / S(20)) + (dy > 0 ? 1 : -1));
    if (dx != 0.0f) ScrollBy(view.h, *sheet.cols, fc_end, col_limit, static_cast<int64_t>(dx / S(60)) + (dx > 0 ? 1 : -1));
    if (dx != 0.0f || dy != 0.0f) RequestRedrawIn(0.03);
  }
  if (!ImGui::IsMouseDown(drag_btn)) {
    const bool right = view.right_drag;
    view.right_drag = false;
    if (view.pen_dragging) {
      view.pen_dragging = false;
      act.pen_done = true;
      act.pen_rect = view.pen_rect;
    }
    if (view.move_dragging) {
      view.move_dragging = false;
      const int ins = view.move_insert;
      view.move_insert = 0;
      if (ins) {
        // Shift: inserted there (the app works out where they end up and selects them)
        act.move_cells = true;
        act.move_copy = io.KeyCtrl;
        act.move_insert = ins;
        act.move_src = view.move_src;
        act.move_r = view.ins_r;
        act.move_c = view.ins_c;
      } else if (!(view.move_target == view.move_src)) {
        act.move_cells = !right;
        act.move_menu = right;  // the right button: a menu of drop choices (the app selects after the choice)
        act.move_copy = io.KeyCtrl;
        act.move_src = view.move_src;
        act.move_r = view.move_target.r0;
        act.move_c = view.move_target.c0;
        if (!right) {
          selst.areas.back() = view.move_target;
          selst.anc_r = selst.act_r = view.move_target.r0;
          selst.anc_c = selst.act_c = view.move_target.c0;
          act.selection_changed = true;
        }
      } else if (right) {
        act.context_cells = true;  // a right-click on the border without a drag: the cell menu (Excel)
      }
    }
    if (view.fill_dragging) {
      view.fill_dragging = false;
      const Rect src = sel_areas.back(), tgt = view.fill_target;
      if (!(tgt == src) && right) {
        act.fill_menu = true;  // the right button: Copy Cells, Fill Series, Fill Days... (Excel)
        act.autofill_src = src;
        act.autofill_dest = tgt;
      } else if (!(tgt == src) && io.KeyShift) {
        // Shift: the dragged band of cells is inserted (dragging out) or deleted (dragging back in), as in Excel
        const bool vertical = tgt.r0 != src.r0 || tgt.r1 != src.r1;
        act.fill_shift_down = vertical;
        if (tgt.Contains(src)) {
          act.fill_shift = 1;
          if (vertical) act.fill_shift_rect = tgt.r1 > src.r1 ? Rect{src.r1 + 1, src.c0, tgt.r1, src.c1} : Rect{tgt.r0, src.c0, src.r0 - 1, src.c1};
          else act.fill_shift_rect = tgt.c1 > src.c1 ? Rect{src.r0, src.c1 + 1, src.r1, tgt.c1} : Rect{src.r0, tgt.c0, src.r1, src.c0 - 1};
        } else {
          act.fill_shift = 2;
          if (vertical) act.fill_shift_rect = Rect{tgt.r1 + 1, src.c0, src.r1, src.c1};
          else act.fill_shift_rect = Rect{src.r0, tgt.c1 + 1, src.r1, src.c1};
        }
      } else if (!(tgt == src)) {
        act.autofill = true;
        act.autofill_ctrl = io.KeyCtrl;
        act.autofill_src = src;
        act.autofill_dest = tgt;
        selst.areas.back() = tgt;
        act.selection_changed = true;
      } else if (right) {
        act.context_cells = true;
      }
      view.fill_tip_for = Rect{};
      view.fill_tip.clear();
    }
    if (view.dragging && view.deselecting && selst.areas.size() > 1) {
      // Ctrl+click / Ctrl+drag over selected cells: the dragged rectangle is cut out of every area
      const Rect cut = selst.areas.back();
      std::vector<Rect> order = AreasInExcelOrder(selst);
      const auto at = std::find(order.rbegin(), order.rend(), cut);  // (the rectangle dragged is the last one picked)
      if (at != order.rend()) order.erase(at.base() - 1);
      const Rect first = merge_at(cut.r0, cut.c0);
      ReplaceAreas(selst, CutAreas(order, cut, &first), row_limit, col_limit);
      act.selection_changed = true;
    }
    view.deselecting = false;
    view.dragging = false;
    edit.ref_dragging = false;
    edit.comma_at = -1;
    edit.box_drag = 0;
    edit.ref_whole = 0;
  }

  // ---- Headers: select entire columns / rows, resize column widths / row heights ----
  if (opt.show_headings) {
    // point mode: a click (or a drag) on column / row headers inserts whole columns / rows (=SUM(B:B)), as in Excel;
    // the selection stays. The edit box is the active item, so the mouse is read directly (as for the cells).
    if (pointing && ImGui::IsMouseClicked(ImGuiMouseButton_Left) && ImGui::IsWindowHovered(ImGuiHoveredFlags_AllowWhenBlockedByActiveItem)) {
      const ImRect colhdr_r(ImVec2(cells.Min.x, rect.Min.y), ImVec2(cells.Max.x, rect.Min.y + header_h));
      const ImRect rowhdr_r(ImVec2(rect.Min.x, cells.Min.y), ImVec2(rect.Min.x + row_hdr_w, cells.Max.y));
      if (colhdr_r.Contains(io.MousePos) || rowhdr_r.Contains(io.MousePos)) {
        const bool cols = colhdr_r.Contains(io.MousePos);
        edit.ref_whole = cols ? 1 : 2;
        edit.box_drag = 0;
        edit.kpoint = false;
        edit.kp_from_set = false;
        edit.ref_dragging = true;
        // (Shift+click: the columns (rows) from the one clicked before on, =SUM(B:D))
        const bool grow = io.KeyShift && edit.ref_begin >= 0 && edit.ref_header == edit.ref_whole && edit.ref_header_end == edit.ref_end;
        if (cols) {
          const uint32_t c = static_cast<uint32_t>(hit_col(*pane_at(ImVec2(io.MousePos.x, cells.Min.y + 1)), io.MousePos.x));
          if (!grow) edit.ref_c0 = c;
          insert_ref(0, edit.ref_c0, 0, c, 1);
        } else {
          const uint32_t r = static_cast<uint32_t>(hit_row(*pane_at(ImVec2(cells.Min.x + 1, io.MousePos.y)), io.MousePos.y));
          if (!grow) edit.ref_r0 = r;
          insert_ref(edit.ref_r0, 0, r, 0, 2);
        }
        edit.ref_header = edit.ref_whole;
        edit.ref_header_end = edit.ref_end;
        act.clicked = true;
      }
    }
    // column header row
    ImGui::SetCursorScreenPos(ImVec2(cells.Min.x, rect.Min.y));
    ImGui::InvisibleButton("##colhdr", ImVec2(cells.GetWidth(), std::max(1.0f, header_h)), ImGuiButtonFlags_MouseButtonLeft | ImGuiButtonFlags_MouseButtonRight);
    const bool colhdr_hover = ImGui::IsItemHovered();
    // boundary: mouse within +-3 px of a column boundary
    int64_t edge_col = -1;
    bool edge_col_hidden = false;  // just right of hidden columns' double line: the last hidden one (unhide)
    if (opt.resize_cols && (colhdr_hover || view.resize_kind == 1)) {
      for (const Pane& p : panes) {
        if (p.rect.Min.y != cells.Min.y) continue;
        for (const Line& l : p.cols) {
          if (std::fabs(io.MousePos.x - (l.pos + l.size)) <= S(3)) edge_col = l.index, edge_col_hidden = false;
          if (l.index > 0 && sheet.cols->IsHidden(l.index - 1) && io.MousePos.x >= l.pos + 1.0f && io.MousePos.x <= l.pos + S(5))
            edge_col = l.index - 1, edge_col_hidden = true;
        }
      }
    }
    if (colhdr_hover && edge_col < 0 && view.resize_kind == 0) ImGui::SetMouseCursor(kCursorColHeader);
    if ((edge_col >= 0 && colhdr_hover) || view.resize_kind == 1)
      ImGui::SetMouseCursor((view.resize_kind == 1 ? view.resize_hidden : edge_col_hidden) ? kCursorColUnhide : ImGuiMouseCursor_ResizeEW);
    if (ImGui::IsItemActivated() && ImGui::IsMouseClicked(ImGuiMouseButton_Left) && !pointing) {
      act.clicked = true;
      // a click on a header ends an entry, as one on a cell does, and one the entry refuses leaves the cell edited and
      // selected (7 typed into part of an array, then column D's header: D5:E5 stays, Excel 16, measured by keys
      // 2026-12-08, key_diff seed 7955)
      if (edit.active && edge_col < 0) act.commit_edit = act.click_commit = true, act.sel_before_click = selst;
      if (edge_col >= 0) {
        view.resize_kind = 1;
        view.resize_hidden = edge_col_hidden;
        view.resize_index = static_cast<uint32_t>(edge_col);
        view.resize_start_mouse = io.MousePos.x;
        view.resize_start_size = sheet.cols->Size(edge_col);
        view.resize_preview = view.resize_start_size;
        if (ImGui::IsMouseDoubleClicked(ImGuiMouseButton_Left)) {
          act.autofit = true;
          act.resize_kind = 1;
          act.resize_index = view.resize_index;
          act.resize_hidden = view.resize_hidden;
          view.resize_kind = 0;
        }
      } else {
        const Pane* p = pane_at(ImVec2(io.MousePos.x, cells.Min.y + 1));
        const uint32_t c = static_cast<uint32_t>(hit_col(*p, io.MousePos.x));
        // Shift+click takes the columns from the active cell's on, the active cell staying; a plain click selects the
        // column alone, also after a Ctrl+click selected others (Excel 16, measured by clicks 2026-12-01)
        if (io.KeyShift) {
          selst.anc_c = selst.act_c;
          selst.anc_r = selst.act_r;
        } else {
          selst.anc_c = selst.act_c = c;
          selst.anc_r = selst.act_r = static_cast<uint32_t>(view.freeze_rows && !view.split ? view.frozen_top : view.v.first);  // (frozen: its first row, finder f17-4)
        }
        selst.in_r = selst.in_c = UINT32_MAX;
        // Ctrl+click on a selected one takes it out of the selection; with nothing left its first cell stays (measured)
        const Rect line = Rect{0, c, static_cast<uint32_t>(row_limit - 1), c};
        const bool off = io.KeyCtrl && !io.KeyShift && std::any_of(selst.areas.begin(), selst.areas.end(), [&](const Rect& x) { return x.Contains(line); });
        if (off) {
          ReplaceAreas(selst, CutAreas(AreasInExcelOrder(selst), line), row_limit, col_limit);
        } else if (io.KeyCtrl) {
          std::vector<Rect> order = AreasInExcelOrder(selst);
          order.push_back(line);
          selst.areas = order;
          selst.excel_order = std::move(order);
        } else if (!io.KeyShift) {
          selst.areas.assign(1, line);
        }
        if (!off) {
          const Rect old = selst.areas.back();
          selst.areas.back() = Rect{0, std::min(selst.anc_c, c), static_cast<uint32_t>(row_limit - 1), std::max(selst.anc_c, c)};
          // (a Shift+click's area keeps its place in the list, whichever it is: the active one is the grid's last)
          if (selst.excel_order.size() == selst.areas.size()) {
            for (Rect& x : selst.excel_order) {
              if (x == old) x = selst.areas.back();
            }
          }
          selst.mode = ModeOfAreas(selst.areas, row_limit, col_limit);
          view.dragging = true;
        }
        act.selection_changed = true;
      }
    }
    if (ImGui::IsItemActive() && view.resize_kind == 1) {
      view.resize_preview = std::max(0, view.resize_start_size + static_cast<int32_t>((io.MousePos.x - view.resize_start_mouse) / sc));
      char tip[64];
      std::snprintf(tip, sizeof(tip), TR("Width: %.2f (%d pixels)"), ColPxToChars(view.resize_preview), view.resize_preview);
      ImGui::SetTooltip("%s", tip);
      const float x = view.resize_start_mouse + static_cast<float>((view.resize_preview - view.resize_start_size) * sc);
      dl->AddRectFilled(ImVec2(x - 1, cells.Min.y), ImVec2(x, cells.Max.y), IM_COL32(0x40, 0x40, 0x40, 255));
    } else if (ImGui::IsItemActive() && view.dragging) {
      const Pane* p = pane_at(ImVec2(io.MousePos.x, cells.Min.y + 1));
      const uint32_t c = static_cast<uint32_t>(hit_col(*p, io.MousePos.x));
      selst.areas.back() = Rect{0, std::min(selst.anc_c, c), static_cast<uint32_t>(row_limit - 1), std::max(selst.anc_c, c)};
      act.selection_changed = true;
    }
    if (ImGui::IsItemDeactivated() && view.resize_kind == 1) {
      act.resize_kind = 1;
      act.resize_index = view.resize_index;
      act.resize_px = view.resize_preview;
      act.resize_hidden = view.resize_hidden;
      view.resize_kind = 0;
    }
    if (ImGui::IsItemClicked(ImGuiMouseButton_Right)) {
      const Pane* p = pane_at(ImVec2(io.MousePos.x, cells.Min.y + 1));
      const uint32_t c = static_cast<uint32_t>(hit_col(*p, io.MousePos.x));
      if (!col_selected(c) || selst.mode != SelectMode::Cols) {
        selst.areas.assign(1, Rect{0, c, static_cast<uint32_t>(row_limit - 1), c});
        selst.anc_c = selst.act_c = c;
        selst.mode = SelectMode::Cols;
        act.selection_changed = true;
      }
      act.context_col_header = true;
      act.clicked = true;
    }

    // row header column
    ImGui::SetCursorScreenPos(ImVec2(rect.Min.x, cells.Min.y));
    ImGui::InvisibleButton("##rowhdr", ImVec2(std::max(1.0f, row_hdr_w), cells.GetHeight()), ImGuiButtonFlags_MouseButtonLeft | ImGuiButtonFlags_MouseButtonRight);
    const bool rowhdr_hover = ImGui::IsItemHovered();
    int64_t edge_row = -1;
    bool edge_row_hidden = false;  // just below hidden rows' double line: the last hidden one (unhide)
    if (opt.resize_rows && (rowhdr_hover || view.resize_kind == 2)) {
      for (const Pane& p : panes) {
        if (p.rect.Min.x != cells.Min.x) continue;
        for (const Line& l : p.rows) {
          if (std::fabs(io.MousePos.y - (l.pos + l.size)) <= S(2.5f)) edge_row = l.index, edge_row_hidden = false;
          if (l.index > 0 && sheet.rows->IsHidden(l.index - 1) && io.MousePos.y >= l.pos + 1.0f && io.MousePos.y <= l.pos + S(4))
            edge_row = l.index - 1, edge_row_hidden = true;
        }
      }
    }
    if (rowhdr_hover && edge_row < 0 && view.resize_kind == 0) ImGui::SetMouseCursor(kCursorRowHeader);
    if ((edge_row >= 0 && rowhdr_hover) || view.resize_kind == 2)
      ImGui::SetMouseCursor((view.resize_kind == 2 ? view.resize_hidden : edge_row_hidden) ? kCursorRowUnhide : ImGuiMouseCursor_ResizeNS);
    if (ImGui::IsItemActivated() && ImGui::IsMouseClicked(ImGuiMouseButton_Left) && !pointing) {
      act.clicked = true;
      if (edit.active && edge_row < 0) act.commit_edit = act.click_commit = true, act.sel_before_click = selst;
      if (edge_row >= 0) {
        view.resize_kind = 2;
        view.resize_hidden = edge_row_hidden;
        view.resize_index = static_cast<uint32_t>(edge_row);
        view.resize_start_mouse = io.MousePos.y;
        view.resize_start_size = sheet.rows->Size(edge_row);
        view.resize_preview = view.resize_start_size;
        if (ImGui::IsMouseDoubleClicked(ImGuiMouseButton_Left)) {
          act.autofit = true;
          act.resize_kind = 2;
          act.resize_index = view.resize_index;
          act.resize_hidden = view.resize_hidden;
          view.resize_kind = 0;
        }
      } else {
        const Pane* p = pane_at(ImVec2(cells.Min.x + 1, io.MousePos.y));
        const uint32_t r = static_cast<uint32_t>(hit_row(*p, io.MousePos.y));
        if (io.KeyShift) {
          selst.anc_r = selst.act_r;
          selst.anc_c = selst.act_c;
        } else {
          selst.anc_r = selst.act_r = r;
          selst.anc_c = selst.act_c = static_cast<uint32_t>(view.freeze_cols && !view.split ? view.frozen_left : view.h.first);  // (frozen: its first column, finder f17-4)
        }
        selst.in_r = selst.in_c = UINT32_MAX;
        // Ctrl+click on a selected one takes it out of the selection; with nothing left its first cell stays (measured)
        const Rect line = Rect{r, 0, r, static_cast<uint32_t>(col_limit - 1)};
        const bool off = io.KeyCtrl && !io.KeyShift && std::any_of(selst.areas.begin(), selst.areas.end(), [&](const Rect& x) { return x.Contains(line); });
        if (off) {
          ReplaceAreas(selst, CutAreas(AreasInExcelOrder(selst), line), row_limit, col_limit);
        } else if (io.KeyCtrl) {
          std::vector<Rect> order = AreasInExcelOrder(selst);
          order.push_back(line);
          selst.areas = order;
          selst.excel_order = std::move(order);
        } else if (!io.KeyShift) {
          selst.areas.assign(1, line);
        }
        if (!off) {
          const Rect old = selst.areas.back();
          selst.areas.back() = Rect{std::min(selst.anc_r, r), 0, std::max(selst.anc_r, r), static_cast<uint32_t>(col_limit - 1)};
          // (a Shift+click's area keeps its place in the list, whichever it is: the active one is the grid's last)
          if (selst.excel_order.size() == selst.areas.size()) {
            for (Rect& x : selst.excel_order) {
              if (x == old) x = selst.areas.back();
            }
          }
          selst.mode = ModeOfAreas(selst.areas, row_limit, col_limit);
          view.dragging = true;
        }
        act.selection_changed = true;
      }
    }
    if (ImGui::IsItemActive() && view.resize_kind == 2) {
      view.resize_preview = std::max(0, view.resize_start_size + static_cast<int32_t>((io.MousePos.y - view.resize_start_mouse) / sc));
      ImGui::SetTooltip(TR("Height: %.2f (%d pixels)"), view.resize_preview * 0.75, view.resize_preview);
      const float y = view.resize_start_mouse + static_cast<float>((view.resize_preview - view.resize_start_size) * sc);
      dl->AddRectFilled(ImVec2(cells.Min.x, y - 1), ImVec2(cells.Max.x, y), IM_COL32(0x40, 0x40, 0x40, 255));
    } else if (ImGui::IsItemActive() && view.dragging) {
      const Pane* p = pane_at(ImVec2(cells.Min.x + 1, io.MousePos.y));
      const uint32_t r = static_cast<uint32_t>(hit_row(*p, io.MousePos.y));
      selst.areas.back() = Rect{std::min(selst.anc_r, r), 0, std::max(selst.anc_r, r), static_cast<uint32_t>(col_limit - 1)};
      act.selection_changed = true;
    }
    if (ImGui::IsItemDeactivated() && view.resize_kind == 2) {
      act.resize_kind = 2;
      act.resize_index = view.resize_index;
      act.resize_px = view.resize_preview;
      act.resize_hidden = view.resize_hidden;
      view.resize_kind = 0;
    }
    if (ImGui::IsItemClicked(ImGuiMouseButton_Right)) {
      const Pane* p = pane_at(ImVec2(cells.Min.x + 1, io.MousePos.y));
      const uint32_t r = static_cast<uint32_t>(hit_row(*p, io.MousePos.y));
      if (!row_selected(r) || selst.mode != SelectMode::Rows) {
        selst.areas.assign(1, Rect{r, 0, r, static_cast<uint32_t>(col_limit - 1)});
        selst.anc_r = selst.act_r = r;
        selst.mode = SelectMode::Rows;
        act.selection_changed = true;
      }
      act.context_row_header = true;
      act.clicked = true;
    }
    ImGui::SetCursorScreenPos(rect.Min);
    if (ImGui::InvisibleButton("##all", ImVec2(std::max(1.0f, row_hdr_w), std::max(1.0f, header_h)))) {
      selst.areas.assign(1, Rect{0, 0, static_cast<uint32_t>(row_limit - 1), static_cast<uint32_t>(col_limit - 1)});
      selst.anc_r = selst.act_r = static_cast<uint32_t>(view.freeze_rows && !view.split ? view.frozen_top : view.v.first);  // (frozen: its first row, finder f17-4)
      selst.anc_c = selst.act_c = static_cast<uint32_t>(view.freeze_cols && !view.split ? view.frozen_left : view.h.first);  // (frozen: its first column, finder f17-4)
      // no row shown (column): the search for the first one ends on the last (Excel 16, measured by clicks 2026-12-16,
      // key_diff seed 13501: every row hidden makes A1048576 active, every column XFD1)
      if (no_rows) selst.anc_r = selst.act_r = static_cast<uint32_t>(row_limit - 1);
      if (sheet.cols->Offset(col_limit) == 0) selst.anc_c = selst.act_c = static_cast<uint32_t>(col_limit - 1);
      selst.mode = SelectMode::All;
      act.clicked = true;
      act.selection_changed = true;
    }
  }

  // ---- Mouse wheel ----
  // (a popup opened from the sheet, a chart's flyout, counts as its child for ImGui: the wheel over it is the popup's)
  // It scrolls while a drag selects cells and while an entry is typed, as Excel's (the drag's or the editor's active
  // item blocked it: a long range couldn't be selected by a drag and the wheel)
  if (ImGui::IsMouseHoveringRect(rect.Min, ImVec2(rect.Max.x - sb, rect.Max.y - bottom_h)) &&
      ImGui::IsWindowHovered(ImGuiHoveredFlags_ChildWindows | ImGuiHoveredFlags_NoPopupHierarchy | ImGuiHoveredFlags_AllowWhenBlockedByActiveItem)) {
    if (io.MouseWheel != 0.0f) {
      if (io.KeyCtrl) {
        // 10% a notch, every notch: a quick spin sends several in one frame, and they counted as one
        static float zoom_accum = 0.0f;
        zoom_accum += io.MouseWheel;
        const float notches = std::trunc(zoom_accum);
        zoom_accum -= notches;
        if (notches != 0.0f) view.zoom = std::clamp(std::round((view.zoom + 0.1f * notches) * 10.0f) / 10.0f, 0.1f, 4.0f);
      } else {
        ScrollAxis& ax = io.KeyShift ? view.h : view.v;
        ax.wheel_accum -= io.MouseWheel * static_cast<float>(WheelLines());
        const int64_t whole = static_cast<int64_t>(ax.wheel_accum);
        if (whole != 0) {
          ax.wheel_accum -= static_cast<float>(whole);
          // split: the top / left pane under the mouse scrolls by itself
          const bool in_top = view.split && view.freeze_rows && io.MousePos.y < cells.Min.y + top_h;
          const bool in_left = view.split && view.freeze_cols && io.MousePos.x < cells.Min.x + left_w;
          if (io.KeyShift && in_left) {
            ScrollAxis pane_ax;
            pane_ax.first = view.frozen_left;
            ScrollBy(pane_ax, *sheet.cols, 0, col_limit - view.freeze_cols, whole);
            view.frozen_left = static_cast<uint32_t>(pane_ax.first);
          } else if (!io.KeyShift && in_top) {
            ScrollAxis pane_ax;
            pane_ax.first = view.frozen_top;
            ScrollBy(pane_ax, *sheet.rows, 0, row_limit - view.freeze_rows, whole);
            view.frozen_top = static_cast<uint32_t>(pane_ax.first);
          } else if (io.KeyShift) {
            ScrollBy(view.h, *sheet.cols, view.split ? 0 : fc_end, col_limit, whole);
          } else {
            ScrollBy(view.v, *sheet.rows, view.split ? 0 : fr_end, row_limit, whole);
          }
        }
      }
    }
    if (io.MouseWheelH != 0.0f) {
      view.h.wheel_accum -= io.MouseWheelH * 3.0f;
      const int64_t whole = static_cast<int64_t>(view.h.wheel_accum);
      if (whole != 0) {
        view.h.wheel_accum -= static_cast<float>(whole);
        ScrollBy(view.h, *sheet.cols, fc_end, col_limit, whole);
      }
    }
  }

  // ---- Keyboard (Ready mode) ----
  const bool kb = opt.keyboard && !io.WantTextInput && !edit.active;
  if (kb) {
    const uint32_t r = selst.act_r, c = selst.act_c;
    // a navigation key that ended an entry in Enter mode acts now, with the Ctrl / Shift it was pressed with
    GridView::NavReplay nav = view.nav_replay;
    view.nav_replay = {};
    if (ImGui::GetFrameCount() - nav.frame > 4) nav = {};
    // an entry ended by a Shift+arrow ends Tab's way back to its first column (Excel 16, measured by keys 2026-12-12 in
    // a fresh Excel a case, finder f17-3: D1, F2, Tab, 7, Shift+Right, Shift+Left, Enter goes to E2); a Shift+arrow
    // alone keeps it (measured the same day: B2, Tab, Shift+Right, Shift+Left, Enter is B3)
    if (nav.key != ImGuiKey_None && nav.shift) selst.tab_from = UINT32_MAX;
    auto key_pressed = [&](ImGuiKey k, bool repeat = true) { return ImGui::IsKeyPressed(k, repeat) || nav.key == k; };
    const bool key_shift = nav.key != ImGuiKey_None ? nav.shift : io.KeyShift;
    const bool alt_gr = AltGrTyped();  // (its Ctrl is no Ctrl: AltGr+A types a letter, it doesn't select all)
    const bool key_ctrl = nav.key != ImGuiKey_None ? nav.ctrl : (io.KeyCtrl && !alt_gr);
    auto move_to = [&](int64_t nr, int64_t nc) {
      nr = std::clamp<int64_t>(nr, 0, row_limit - 1);
      nc = std::clamp<int64_t>(nc, 0, col_limit - 1);
      const core::CellPos land{static_cast<uint32_t>(nr), static_cast<uint32_t>(nc)};
      // Shift+F8's Add to Selection: the areas from before stay, the active cell is an area of its own (B2:B4,D2)
      std::vector<Rect> keep;
      if (view.add_mode) keep.assign(selst.areas.begin(), selst.areas.begin() + std::min(view.add_keep, selst.areas.size()));
      SelectLanding(sheet, view, land.row, land.col);
      if (!keep.empty()) selst.areas.insert(selst.areas.begin(), keep.begin(), keep.end());
      EnsureVisible(sheet, view, static_cast<uint32_t>(nr), static_cast<uint32_t>(nc));
      act.selection_changed = true;
    };
    // when extending with Shift, the moving end is the corner of the area farthest from the anchor
    const bool extending = key_shift || view.extend_mode;  // F8: the arrows extend as with Shift
    auto next = [&](const model::DimIndex& dim, int64_t i, int dir, int64_t limit) {
      const int64_t n = dim.NextVisible(i + dir, dir, limit);
      return n < 0 ? i : n;
    };
    // Shift moves one edge of the area in the key's direction, the other stays: the edge across from the active cell,
    // or, the active cell strictly between the two (Tab or Enter moved it there), the edge in the key's direction (Excel
    // 16, measured by keys 2026-12-01 over C3:E6 with each of its 12 cells active and 11 keys: Shift+Right at E3 gives
    // D3:E6, Shift+Left at D3 B3:E6). It was the edge across from the area's first cell whatever cell was active, and
    // left the active cell outside the selection. In Shift+F8's Add to Selection that is the area added, and the mode
    // ends with it (Excel 16, measured by keys: Shift+F8, Right, Right, Shift+Down over B2:B4 gives B2:B4,D2:D3, and the
    // next Right selects E2 alone)
    auto moving_edge = [](uint32_t lo, uint32_t hi, uint32_t act0, uint32_t act1, int dir) {
      if (act0 <= lo && act1 < hi) return hi;
      if (act1 >= hi && act0 > lo) return lo;
      return dir >= 0 ? hi : lo;
    };
    // the mode the areas make: whole rows or columns only when every area is (one area of whole rows beside cells is
    // cells, so commands on rows don't take the other areas' rows)
    auto mode_of_areas = [&] { return ModeOfAreas(selst.areas, row_limit, col_limit); };
    const bool jump = key_ctrl || view.end_mode;  // End, then an arrow: as Ctrl+arrow
    // target: where the moving edge (the argument) goes; the area's columns (rows) stay
    auto extend = [&](bool rows_dim, int dir, const std::function<int64_t(uint32_t)>& target) {
      view.add_mode = false;
      point_keep.keep = true;
      Rect& g = selst.areas.back();
      // whole lines that cut a merged cell take it in before the key moves an edge: column B over B3:C4 merged is B:C,
      // so Shift+Right gives B:D and Shift+Up from B2 B:C (Excel 16, measured by keys 2026-12-09, key_diff seed 7962;
      // moved from B:B they gave B:C and B:B). The new area is built from the lines as they were, then grown over what
      // it touches: Ctrl+Shift+Up from F1 of F:F over F2:G3 is F1 (measured case 6523), not F1:G1
      const Rect orig = g;
      // (a block of cells too, left cutting a merged cell by a Shift+click: A1:G3 from A1 Shift+clicked to F2 over F2:G3
      // and B3:C4 is A1:G4 before Shift+Down makes it A1:G5, Excel 16, measured by keys 2026-12-15, key_diff seed 11001)
      if (!sheet.merges->empty()) g = expand_merges(g);
      const uint32_t lo = rows_dim ? g.r0 : g.c0, hi = rows_dim ? g.r1 : g.c1;
      // the active cell's row (column), with the rows (columns) of the merged cells of the selection that cross it (Excel
      // 16, measured by keys 2026-12-01: A3:C6 over B3:C4 merged, A4 active, Ctrl+Shift+Up is A1:C4)
      // Only those that cross the active row itself, not those that cross them in turn: B2:J4 with B2 active, F2:G3 and
      // B3:C4 merged is rows 2:3 for the keys, so Ctrl+Shift+Up moves the bottom edge and leaves B2:J4 (Excel 16, measured
      // by keys 2026-12-19, key_diff seed 15801); chained, the band was 2:4 and the top edge went to row 1
      const uint32_t at = rows_dim ? r : c;
      uint32_t b0 = at, b1 = b0;
      for (const Rect& mm : *sheet.merges) {
        if (!mm.Intersects(g)) continue;
        const uint32_t m0 = rows_dim ? mm.r0 : mm.c0, m1 = rows_dim ? mm.r1 : mm.c1;
        if (m0 > at || m1 < at) continue;
        b0 = std::min(b0, m0), b1 = std::max(b1, m1);
      }
      uint32_t mv = moving_edge(lo, hi, b0, b1, dir);
      const bool at_edge = b0 <= lo || b1 >= hi;  // else the active cell lies between: the far edge stays
      uint32_t fix0 = at_edge ? std::max(lo, b0) : mv == hi ? lo : hi, fix1 = at_edge ? std::min(hi, b1) : fix0;
      // on a sheet that has merged cells, wherever they are, an active cell between the edges moves the near one, and the
      // active cell stays inside: A1:D6, A3 active, Shift+Down is A2:D6 (Excel 16, 200 cases measured by keys 2026-12-01)
      if (!at_edge && !sheet.merges->empty()) {
        if (rows_dim && dir < 0) {
          if (lo == 0) return;
          mv = hi, fix0 = lo, fix1 = b1;
        } else {
          mv = lo, fix0 = b0, fix1 = hi;
        }
      }
      const int64_t lim = rows_dim ? row_limit : col_limit;
      int64_t t = mv;
      for (int guard = 0; guard < 64; ++guard) {
        const int64_t was = t;
        t = std::clamp<int64_t>(target(static_cast<uint32_t>(t)), 0, lim - 1);
        Rect n = orig;
        (rows_dim ? n.r0 : n.c0) = std::min(fix0, static_cast<uint32_t>(t));
        (rows_dim ? n.r1 : n.c1) = std::max(fix1, static_cast<uint32_t>(t));
        n = expand_merges(n);  // the merged cells it touches, whole (Excel's Selection is A1:C3, not A1:B2)
        // a merged cell that grew it back to what it was: the key goes on past it (a jump stays)
        if (!(n == g) || t == was || jump) {
          g = n;
          break;
        }
      }
      selst.anc_r = selst.act_r;
      selst.anc_c = selst.act_c;
      selst.mode = mode_of_areas();
      if (rows_dim) EnsureVisible(sheet, view, static_cast<uint32_t>(t), static_cast<uint32_t>(std::clamp<int64_t>(view.h.first, 0, col_limit - 1)));
      else EnsureVisible(sheet, view, static_cast<uint32_t>(std::clamp<int64_t>(view.v.first, 0, row_limit - 1)), static_cast<uint32_t>(t));
      act.selection_changed = true;
    };
    const bool ctrl = key_ctrl;
    const bool shift = extending;
    // F8 / Shift+F8 / End: Excel's modes (the status bar shows them); Escape ends them
    if (ImGui::IsKeyPressed(ImGuiKey_F8, false) && !ctrl && !io.KeyAlt) {
      if (io.KeyShift) {
        view.add_mode = !view.add_mode;
        view.add_keep = selst.areas.size();
        view.extend_mode = false;
      } else {
        view.extend_mode = !view.extend_mode;
        view.add_mode = false;
      }
    }
    // Escape ends Extend and Add to Selection but not End mode: End, Escape, Down still jumps (Excel 16, measured)
    if (ImGui::IsKeyPressed(ImGuiKey_Escape, false)) view.extend_mode = view.add_mode = false;
    // a protected sheet whose locked cells can't be selected: what the keys below do is taken back and replaced by
    // Excel's walk over the cells that can be (after the Tab handling)
    // (kept where the walk below takes the keys back, not in every frame: the cells a filter shows, selected with
    // Alt+;, are 100,000 areas)
    const Selection sel_before_keys = opt.selectable ? selst : Selection{};
    const bool end_before_keys = view.end_mode;
    bool arrow = false;
    // a merged cell is one cell for the keys: a step starts from its far edge, and lands on a merge's top-left cell
    const Rect am = merge_at(r, c);
    const core::CellPos came = CameIn(sheet, selst);  // out of a merged cell along the row or column the keys came in by
    // the merged cell a step leaves is the one at the place it starts from: the active cell's row in the column the keys
    // came in by (Up, Down), its column in that row (Left, Right). The same as `am` but after an entry that pointed into a
    // merged cell (Selection::pt_r): D4:D5 with D4 active and B3:C4 merged, Up from B4 leaves B3:C4 for B2 (Excel 16,
    // measured by keys 2026-12-14, key_diff seed 8601)
    const Rect am_v = merge_at(r, came.col), am_h = merge_at(came.row, c);
    auto step_to = [&](int64_t nr, int64_t nc) {
      if (opt.selectable) {
        // a protected sheet: the step goes on past the cells that can't be selected (none: it doesn't move)
        const int64_t dr = nr > r ? 1 : nr < r ? -1 : 0, dc = nc > c ? 1 : nc < c ? -1 : 0;
        int guard = 0;
        while (nr >= 0 && nc >= 0 && nr < row_limit && nc < col_limit && !opt.selectable(static_cast<uint32_t>(nr), static_cast<uint32_t>(nc)) &&
               (dr || dc) && ++guard < 20000) {
          nr += dr;
          nc += dc;
        }
        if (nr < 0 || nc < 0 || nr >= row_limit || nc >= col_limit || !opt.selectable(static_cast<uint32_t>(nr), static_cast<uint32_t>(nc))) return;
      }
      move_to(nr, nc);
    };
    // Scroll Lock: the arrows scroll the window by a row / column and the active cell stays where it is (Excel)
    const bool lock_scroll = opt.scroll_lock && !ctrl && !shift && !io.KeyAlt;
    // Alt + arrows are commands (Alt+Down opens a cell's list, Shift+Alt+Right groups), not moves, as in Excel
    if (lock_scroll) {
      if (key_pressed(ImGuiKey_DownArrow)) ScrollBy(view.v, *sheet.rows, view.split ? 0 : fr_end, row_limit, 1);
      if (key_pressed(ImGuiKey_UpArrow)) ScrollBy(view.v, *sheet.rows, view.split ? 0 : fr_end, row_limit, -1);
      if (key_pressed(ImGuiKey_RightArrow)) ScrollBy(view.h, *sheet.cols, view.split ? 0 : fc_end, col_limit, 1);
      if (key_pressed(ImGuiKey_LeftArrow)) ScrollBy(view.h, *sheet.cols, view.split ? 0 : fc_end, col_limit, -1);
    } else if (no_rows) {
      // every row hidden: Right and Left go to the next shown column, Up and Down find none, and with Ctrl no
      // arrow moves (Excel 16, measured by keys 2026-12-07, key_diff seed 7937: C3, Ctrl+A, Ctrl+9, Right is D3); as
      // with every column hidden, where Down and Up still go to the next shown row (below)
      if (!ctrl && !shift && !io.KeyAlt) {
        if (key_pressed(ImGuiKey_RightArrow)) {
          arrow = true;
          step_to(came.row, next(*sheet.cols, am_h.c1, +1, col_limit));
        }
        if (key_pressed(ImGuiKey_LeftArrow)) {
          arrow = true;
          step_to(came.row, next(*sheet.cols, am_h.c0, -1, col_limit));
        }
        // Down and Up leave the active cell where it is, alone selected (Excel 16, measured by keys 2026-12-16, key_diff
        // seed 13501: Ctrl+A, then Down with every row hidden selects F1)
        if (key_pressed(ImGuiKey_DownArrow) || key_pressed(ImGuiKey_UpArrow)) {
          arrow = true;
          step_to(selst.act_r, selst.act_c);
        }
      }
      // Shift+Right and Shift+Left grow the selection to the next shown column all the same: D1, Shift+Right is D1:E1,
      // after an entry too (Excel 16, measured by keys 2026-12-18, key_diff seed 15101, 36 cases; "no arrow moves with
      // Shift" came from Ctrl+A, where the selection had no column left to take)
      if (shift && !ctrl && !io.KeyAlt) {
        for (const int dir : {+1, -1}) {
          if (!key_pressed(dir > 0 ? ImGuiKey_RightArrow : ImGuiKey_LeftArrow)) continue;
          arrow = true;
          extend(false, dir, [&](uint32_t at) -> int64_t { return next(*sheet.cols, at, dir, col_limit); });
        }
      }
    } else if (!io.KeyAlt) {
      // Ctrl+Shift+arrows from a range jump along the active cell's row (Left / Right) or column (Up / Down), starting at
      // the moving edge (Excel 16, measured: A1, Ctrl+Shift+Down to A4, then Ctrl+Shift+Right follows row 1, not row 4)
      auto go = [&](bool rows_dim, int dir) {
        arrow = true;
        const model::DimIndex& dim = rows_dim ? *sheet.rows : *sheet.cols;
        const int64_t lim = rows_dim ? row_limit : col_limit;
        if (shift) {
          extend(rows_dim, dir, [&](uint32_t at) -> int64_t {
            return jump ? engine::CtrlJump(sheet, rows_dim ? at : r, rows_dim ? c : at, rows_dim, dir) : next(dim, at, dir, lim);
          });
        } else if (rows_dim) {
          // (Ctrl and End jump from the merged cell's first row and column whatever the keys came in by: D4, Left into B3:C4,
          // Ctrl+Left is A3, End Right D3, Ctrl+Down B5; measured by keys 2026-12-01)
          step_to(jump ? engine::CtrlJump(sheet, r, c, true, dir) : next(dim, dir > 0 ? am_v.r1 : am_v.r0, dir, lim), jump ? c : came.col);
        } else {
          step_to(jump ? r : came.row, jump ? engine::CtrlJump(sheet, r, c, false, dir, view.end_mode && !key_ctrl) : next(dim, dir > 0 ? am_h.c1 : am_h.c0, dir, lim));
        }
        // a Ctrl jump into a merged cell notes no place it came in by: after Ctrl+. the keys leave from the corner it went
        // to, where a plain arrow's place stays (Ctrl+Right from A3 into B3:C4, Ctrl+., Down is C5; Right, Ctrl+., Down is
        // B5: Excel 16, measured by keys 2026-12-17, key_diff seed 14801, 193 sequences)
        if (jump && key_ctrl && !shift) selst.in_r = selst.in_c = UINT32_MAX;
        // End, then an arrow, into a merged cell comes in at its top-right corner: Down leaves it by its last column,
        // Right by its first row (Excel 16, measured by keys 2026-12-15, key_diff seed 11501: End Down from B2 or End
        // Right from A3 into B3:C4, then Down, is C5; Ctrl+Down and Down are B5)
        if (jump && view.end_mode && !key_ctrl && !shift && dir > 0) {  // (End Left and End Up keep the top-left: key case 7511)
          const Rect lm = merge_at(selst.act_r, selst.act_c);
          if (!lm.IsCell()) selst.in_r = lm.r0, selst.in_c = lm.c1;
        }
      };
      if (key_pressed(ImGuiKey_DownArrow)) go(true, +1);
      if (key_pressed(ImGuiKey_UpArrow)) go(true, -1);
      if (key_pressed(ImGuiKey_RightArrow)) go(false, +1);
      if (key_pressed(ImGuiKey_LeftArrow)) go(false, -1);
    }
    if (arrow) view.end_mode = false;
    const int64_t page = std::max<int64_t>(1, view.vis_rows - 1);
    // A page is a screen of shown lines, and the active cell keeps its place on the screen: in a list filtered to every
    // third row Page Down from A1 goes 17 shown rows on (A51), Alt+Page Down from C4 to P4 (C the third column shown),
    // and from a frozen header row to the top of the scrolling pane's next screen (Excel 16, measured 2026-12-12; finder
    // f20-1 counted sheet rows, f20-2 took the screen's first column, f20-3 counted the frozen rows into the step)
    auto page_key = [&](int dir) {
      const bool horiz = io.KeyAlt;
      const model::DimIndex& dim = horiz ? *sheet.cols : *sheet.rows;
      ScrollAxis& ax = horiz ? view.h : view.v;
      const int64_t lo = horiz ? fc_end : fr_end, lim = horiz ? col_limit : row_limit;
      const int64_t n = horiz ? std::max<int64_t>(1, view.vis_cols - 1) : page;
      const int64_t at = horiz ? c : r;
      const bool frozen_part = (horiz ? view.freeze_cols : view.freeze_rows) && at < lo;
      const int64_t place = frozen_part ? 0 : ShownOffset(dim, ax.first, at, lim, n);
      const int64_t first = ShownStep(dim, ax.first, n, dir, lo, lim);
      if (first >= lo) ax.first = first;
      if (shift) {
        if (horiz) extend(false, dir, [&](uint32_t) { return view.h.first; });
        else extend(true, dir, [&](uint32_t from) { return ShownStep(dim, from, n, dir, 0, lim); });
        return;
      }
      // the cell off the screen: a page of shown lines on from it
      const int64_t to = place >= 0 && place <= n ? ShownStep(dim, ax.first, place, +1, lo, lim) : ShownStep(dim, at, n, dir, 0, lim);
      if (horiz) move_to(r, to);
      else move_to(to, c);
    };
    // Ctrl+PgDn / Ctrl+PgUp switch sheets (main.cpp) and don't also page the sheet they leave: its active cell went a
    // screen down at every switch
    if (key_pressed(ImGuiKey_PageDown) && !no_rows && !io.KeyCtrl) {  // (every row hidden: Page Down / Up stay, measured)
      page_key(+1);
    }
    if (key_pressed(ImGuiKey_PageUp) && !no_rows && !io.KeyCtrl) page_key(-1);
    // Ctrl+Shift+Home grows the selection to take in the first cell: the box around both, the active cell staying (Excel
    // 16, measured: C3:D3 is A1:D3, not A1:C3; whole lines stay whole, 3:4 is 1:4). Ctrl+Shift+End ends it at the last
    // cell: the box around the selection's first cell, the active cell and the last cell (measured by keys 2026-12-01,
    // last cell E6: C3:G9 is C3:E6, G2:H3 is E2:G6, 3:4 is A3:E6, C:D is C1:E6; it was the box around the selection)
    auto grow_to = [&](int64_t tr, int64_t tc, bool to_last) {
      tr = std::clamp<int64_t>(tr, 0, row_limit - 1);
      tc = std::clamp<int64_t>(tc, 0, col_limit - 1);
      Rect& g = selst.areas.back();
      const uint32_t ur = static_cast<uint32_t>(tr), uc = static_cast<uint32_t>(tc);
      Rect n{std::min(g.r0, ur), std::min(g.c0, uc), std::max(g.r1, ur), std::max(g.c1, uc)};
      if (to_last) n = Rect{std::min({g.r0, ur, r}), std::min({g.c0, uc, c}), std::max({g.r0, ur, r}), std::max({g.c0, uc, c})};
      g = expand_merges(n);
      selst.mode = mode_of_areas();
      EnsureVisible(sheet, view, static_cast<uint32_t>(tr), static_cast<uint32_t>(tc));
      act.selection_changed = true;
    };
    // Alt+Home and Alt+Enter do nothing on the sheet (Excel 16, measured by keys posted to its sheet window)
    if (key_pressed(ImGuiKey_Home) && view.end_mode && !io.KeyAlt) {
      // End, then Home: the last cell of the used area, as Ctrl+End (Excel)
      const core::CellPos lc = shift ? engine::LastCell(sheet) : engine::LastShownCell(sheet);
      if (shift) grow_to(lc.row, lc.col, true);
      else move_to(lc.row, lc.col);
      view.end_mode = false;
    } else if (key_pressed(ImGuiKey_Home) && !io.KeyAlt) {
      // the first cell shown: row 1 or column A hidden is passed over (Excel 16, measured by keys 2026-12-01)
      auto first_shown = [](const model::DimIndex& d, int64_t from, int64_t limit) {
        const int64_t n = d.NextVisible(from, +1, limit);
        return n < 0 ? from : n;
      };
      const int64_t hr = ctrl ? first_shown(*sheet.rows, view.freeze_rows ? fr_end : 0, row_limit) : r;
      const int64_t hc = first_shown(*sheet.cols, view.freeze_cols && !tee ? fc_end : 0, col_limit);
      if (ctrl && shift) grow_to(view.freeze_rows ? fr_end : 0, view.freeze_cols && !tee ? fc_end : 0, false);  // (hidden lines too)
      else if (shift) extend(false, -1, [&](uint32_t) { return hc; });
      else move_to(hr, hc);
    }
    if (key_pressed(ImGuiKey_End) && ctrl) {
      // with Shift to the used range's last cell, hidden or not (Excel 16, measured by keys 2026-12-04: D6 with E:F hidden
      // grows to D6:F6, key_diff seed 7903), as Ctrl+Shift+Home grows over hidden lines; without, to the last one shown
      const core::CellPos lc = shift ? engine::LastCell(sheet) : engine::LastShownCell(sheet);
      if (shift) grow_to(lc.row, lc.col, true);
      else move_to(lc.row, lc.col);
    } else if (key_pressed(ImGuiKey_End, false) && !io.KeyAlt) {
      view.end_mode = !view.end_mode;
    }
    // Ctrl+A (and Ctrl+Shift+*): the data around the active cell first, then (pressed again, or in an empty spot) the whole sheet
    const bool star = ctrl && ((io.KeyShift && ImGui::IsKeyPressed(ImGuiKey_8)) || ImGui::IsKeyPressed(ImGuiKey_KeypadMultiply));
    // Ctrl+Shift+Space works as Ctrl+A (the data around the active cell first)
    const bool sel_all = ctrl && ((!io.KeyShift && ImGui::IsKeyPressed(ImGuiKey_A)) || (io.KeyShift && ImGui::IsKeyPressed(ImGuiKey_Space)));
    // In a table, Ctrl+A, Ctrl+Shift+Space, Ctrl+Space and Shift+Space take the table's part first: Ctrl+A its data,
    // then all of it; Ctrl+Space its column's data, then the column with its header and totals; Shift+Space its row;
    // pressed again they go on as outside (Excel 16, measured by keys posted to its sheet window). Among several areas
    // the active one takes its table's part and the others stay (F2,B3 with B3 active: Shift+Space is F2,A3:D3, Ctrl+Space
    // F2,B2:B6, Ctrl+A F2,A2:D6; measured by keys 2026-12-14, key_diff seed 8301)
    const model::Table* in_table = nullptr;
    const Rect act_area = selst.areas.empty() ? Rect{} : selst.areas.back();
    const bool act_lines = (act_area.r0 == 0 && act_area.r1 >= static_cast<uint32_t>(row_limit - 1)) ||
                           (act_area.c0 == 0 && act_area.c1 >= static_cast<uint32_t>(col_limit - 1));
    if (!selst.areas.empty() && (selst.areas.size() == 1 ? selst.mode == SelectMode::Cells : !act_lines) && !sheet.tables->empty()) {
      for (const model::Table& tb : *sheet.tables) {
        if (tb.range.Contains(act_area.r0, act_area.c0) && tb.range.Contains(act_area.r1, act_area.c1) &&
            tb.range.Contains(selst.act_r, selst.act_c)) {
          in_table = &tb;
          break;
        }
      }
    }
    // the table part the keys take next from the area (nothing when the area is already all of it)
    auto table_step = [&](const Rect& tpart, const Rect& twhole) -> std::optional<Rect> {
      const Rect sa = selst.areas.back();
      const bool within_part = tpart.Contains(sa.r0, sa.c0) && tpart.Contains(sa.r1, sa.c1);
      if (within_part && !(sa == tpart)) return tpart;
      if (!(sa == twhole)) return twhole;
      return std::nullopt;
    };
    auto take_table_part = [&](const Rect& tp) {
      selst.areas.back() = tp;
      selst.anc_r = tp.r0, selst.anc_c = tp.c0;
      selst.mode = selst.areas.size() == 1 ? SelectMode::Cells : mode_of_areas();
      act.selection_changed = true;
    };
    bool table_took = false;
    if ((sel_all || (ctrl && !io.KeyShift && !io.KeyAlt && ImGui::IsKeyPressed(ImGuiKey_Space)) ||
         (io.KeyShift && !ctrl && !io.KeyAlt && ImGui::IsKeyPressed(ImGuiKey_Space))) &&
        in_table) {
      const Rect ta = selst.areas.back(), tall = in_table->range, tdata = in_table->Data();
      std::optional<Rect> tnext;
      if (sel_all) tnext = table_step(tdata, tall);
      else if (ctrl) tnext = table_step(Rect{tdata.r0, ta.c0, tdata.r1, ta.c1}, Rect{tall.r0, ta.c0, tall.r1, ta.c1});
      else tnext = table_step(Rect{ta.r0, tall.c0, ta.r1, tall.c1}, Rect{ta.r0, tall.c0, ta.r1, tall.c1});
      if (tnext && tdata.r0 <= tdata.r1) {
        take_table_part(*tnext);
        table_took = true;
      } else if (sel_all && selst.areas.size() == 1) {
        // all of the table already: the whole sheet (among several areas the active one, below)
        selst.areas.assign(1, Rect{0, 0, static_cast<uint32_t>(row_limit - 1), static_cast<uint32_t>(col_limit - 1)});
        selst.mode = SelectMode::All;
        act.selection_changed = true;
        table_took = true;
      }
    }
    const bool several = selst.areas.size() > 1 && !table_took;
    if (several && sel_all && !star) {
      // several areas: Ctrl+A makes the active one the whole sheet, the others stay (Excel 16, measured by keys
      // 2026-11-29: A1:B2,D4:E5 with A1 active is 1:1048576,D4:E5)
      selst.areas.back() = Rect{0, 0, static_cast<uint32_t>(row_limit - 1), static_cast<uint32_t>(col_limit - 1)};
      selst.mode = mode_of_areas();
      act.selection_changed = true;
    } else if ((sel_all || star) && !table_took) {
      const Rect reg = engine::CurrentRegion(sheet, selst.act_r, selst.act_c);
      const bool lone = reg.IsCell() && sheet.IsEmptyCell(reg.r0, reg.c0);
      const bool already = selst.mode == SelectMode::Cells && selst.areas.size() == 1 && selst.areas[0] == reg;
      // the selection reaching a blank last row or last column of its region (the active cell right of or under the data,
      // or B6:B7 whose row 7 is blank): Ctrl+A takes the whole sheet (Excel 16, measured 2026-11-28 and 2026-12-01 by
      // keys: F1 beside A1:E6, A7 under it, D12 beside C12; a blank cell inside the data's bounds, its corners too,
      // takes the region, as do B11 inside A10:C12, C11 over C12 and G2 left of H1:H3)
      // (a region one column wide has no last column apart from its first: C11 over C12 takes C11:C12; nor one row high)
      // the active cell with a fill or a border is no blank there, as for the list around it (engine::ListRegion): F3
      // with Outside Borders beside =$D$2 in E2 takes E2:F3, where without them or bold it goes on to the whole sheet
      // (Excel 16, measured by keys 2026-12-20, key_diff seed 17001)
      auto shown_blank = [&](uint32_t rr, uint32_t cc) {
        if (!sheet.IsEmptyCell(rr, cc)) return false;
        if (rr != selst.act_r || cc != selst.act_c) return true;
        const uint32_t id = sheet.GetStyle(rr, cc);
        if (id == 0) return true;
        const model::Style& st = styles.Get(id);
        if (st.HasFill()) return false;
        for (int e = model::kLeft; e <= model::kBottom; ++e) {
          if (st.border[e].style != model::LineStyle::None) return false;
        }
        return true;
      };
      auto blank_line = [&](bool rows_dim, uint32_t at) {
        const uint32_t lo = rows_dim ? reg.c0 : reg.r0, hi = rows_dim ? reg.c1 : reg.r1;
        for (uint32_t k = lo; k <= hi; ++k) {
          if (!(rows_dim ? shown_blank(at, k) : shown_blank(k, at))) return false;
        }
        return true;
      };
      const Rect sa = selst.areas.back();
      const bool edge_blank = sel_all && !lone &&
                              (sa.r1 > reg.r1 || sa.c1 > reg.c1 || (sa.r1 == reg.r1 && reg.r1 > reg.r0 && blank_line(true, reg.r1)) ||
                               (sa.c1 == reg.c1 && reg.c1 > reg.c0 && blank_line(false, reg.c1)));
      // and one on a blank first row or column of its region keeps the region when pressed again (measured: C11, G2, A9
      // stay; B11 inside A10:C12 and a blank corner of the data go on to the whole sheet)
      const bool sticky = sel_all && already && selst.ctrl_a_region == reg && sheet.IsEmptyCell(selst.act_r, selst.act_c) &&
                          ((selst.act_r == reg.r0 && blank_line(true, reg.r0)) || (selst.act_c == reg.c0 && blank_line(false, reg.c0)));
      // whole rows or columns go on to the whole sheet (Excel 16, measured by keys 2026-12-01: C:C or 3:4 over a list,
      // Ctrl+A); the region was taken. Ctrl+Shift+8 takes the region always, the active cell alone in an empty spot
      const bool region = star || (!lone && selst.mode == SelectMode::Cells && (sticky || (!edge_blank && !already)));
      if (region) {
        selst.areas.assign(1, reg);
        selst.anc_r = reg.r0;
        selst.anc_c = reg.c0;
        if (sel_all) selst.ctrl_a_region = reg;
        // Ctrl+Shift+8 makes the region's first cell the active one; Ctrl+A keeps it (Excel 16, measured)
        if (star) selst.act_r = reg.r0, selst.act_c = reg.c0;
        selst.mode = SelectMode::Cells;
      } else if (!star) {
        selst.areas.assign(1, Rect{0, 0, static_cast<uint32_t>(row_limit - 1), static_cast<uint32_t>(col_limit - 1)});
        selst.mode = SelectMode::All;
      }
      act.selection_changed = true;
    }
    // Ctrl+Space / Shift+Space: the whole columns / rows of every area, stored as a header click stores them (so
    // Shift+arrows after them grow whole columns / rows)
    // whole lines take in the merged cells they cross, anywhere along them (Excel 16, measured 2026-11-28: Shift+Space
    // on A4 or E3 beside B3:C4 merged selects rows 3:4, Ctrl+Space on B6 or C1 columns B:C; E2 keeps row 2)
    auto lines_over_merges = [&](Rect l, bool rows) {
      for (bool grew = true; grew;) {
        grew = false;
        for (const Rect& m : *sheet.merges) {
          if (rows ? (m.r1 < l.r0 || m.r0 > l.r1 || (m.r0 >= l.r0 && m.r1 <= l.r1)) : (m.c1 < l.c0 || m.c0 > l.c1 || (m.c0 >= l.c0 && m.c1 <= l.c1))) continue;
          if (rows) l.r0 = std::min(l.r0, m.r0), l.r1 = std::max(l.r1, m.r1);
          else l.c0 = std::min(l.c0, m.c0), l.c1 = std::max(l.c1, m.c1);
          grew = true;
        }
      }
      return l;
    };
    // several areas: only the active one takes its whole columns / rows (Excel 16, measured by keys 2026-11-29:
    // Shift+Space on A1:B2,D4:E5 with A1 active is 1:2,D4:E5); every area did
    if (table_took) {
    } else if (several && ((ctrl && !io.KeyShift && !io.KeyAlt) || (io.KeyShift && !ctrl && !io.KeyAlt)) && ImGui::IsKeyPressed(ImGuiKey_Space)) {
      Rect& wa = selst.areas.back();
      const bool cols = ctrl;
      wa = cols ? Rect{0, wa.c0, static_cast<uint32_t>(row_limit - 1), wa.c1} : Rect{wa.r0, 0, wa.r1, static_cast<uint32_t>(col_limit - 1)};
      wa = lines_over_merges(wa, !cols);
      selst.mode = mode_of_areas();
      act.selection_changed = true;
    } else if (ctrl && !io.KeyShift && !io.KeyAlt && ImGui::IsKeyPressed(ImGuiKey_Space)) {
      for (Rect& wa : selst.areas) {
        if (selst.mode == SelectMode::Cells) wa = expand_merges(wa);  // a merged cell's columns, all of them
        wa = Rect{0, wa.c0, static_cast<uint32_t>(row_limit - 1), wa.c1};
        wa = lines_over_merges(wa, false);
      }
      selst.mode = selst.mode == SelectMode::Rows || selst.mode == SelectMode::All ? SelectMode::All : SelectMode::Cols;
      act.selection_changed = true;
    } else if (io.KeyShift && !ctrl && !io.KeyAlt && ImGui::IsKeyPressed(ImGuiKey_Space)) {
      for (Rect& wa : selst.areas) {
        if (selst.mode == SelectMode::Cells) wa = expand_merges(wa);  // a merged cell's rows, all of them
        wa = Rect{wa.r0, 0, wa.r1, static_cast<uint32_t>(col_limit - 1)};
        wa = lines_over_merges(wa, true);
      }
      selst.mode = selst.mode == SelectMode::Cols || selst.mode == SelectMode::All ? SelectMode::All : SelectMode::Rows;
      act.selection_changed = true;
    }
    if (ctrl && !io.KeyShift && !io.KeyAlt && ImGui::IsKeyPressed(ImGuiKey_Period, false)) {
      // the corners clockwise, each once (one column or row has two: Excel 16, measured by keys 2026-12-01, C:C goes
      // between C1 and C1048576, A9:G9 from G9 to A9); not at a corner: the top-left one
      Rect s = sel_areas.back();
      if (sel_areas.size() == 1 && s.IsCell()) {
        // one cell of a table: the table's corners (measured: C4 goes to A1, then D1, D6, A6)
        for (const model::Table& tb : *sheet.tables) {
          if (tb.range.Contains(r, c)) {
            s = tb.range;
            selst.areas.assign(1, Rect::Cell(r, c));
          }
        }
      }
      const core::CellPos corners[4] = {{s.r0, s.c0}, {s.r0, s.c1}, {s.r1, s.c1}, {s.r1, s.c0}};
      int at = -1;
      for (int k = 0; k < 4 && at < 0; ++k) {
        if (corners[k].row == r && corners[k].col == c) at = k;
      }
      uint32_t nr = at >= 0 ? r : s.r0, nc = at >= 0 ? c : s.c0;  // (every other corner hidden: it stays)
      // (a corner in a hidden row or column is passed over: D6 of a table in A1:D6 with A:C hidden goes to D1, Excel 16,
      // measured by keys 2026-12-04, key_diff seed 7905)
      for (int k = 1; at >= 0 && k <= 4; ++k) {
        const core::CellPos& q = corners[(at + k) % 4];
        if (q.row == r && q.col == c) continue;
        if (sheet.rows->IsHidden(q.row) || sheet.cols->IsHidden(q.col)) continue;
        nr = q.row, nc = q.col;
        break;
      }
      if (nr == r && nc == c) {
        // one cell alone: nothing moves, and a Tab chain goes on (G9, 7 Tab, Ctrl+., =1+2 Enter is G10: Excel 16,
        // key_diff seed 7500); selecting the cell again ended it and Enter went down from H9
      } else if (selst.areas.size() == 1 && selst.areas[0].IsCell()) {
        SelectCell(view, nr, nc, false);
      } else {
        selst.act_r = nr;
        selst.act_c = nc;
        selst.corner_r = nr, selst.corner_c = nc;
        selst.corner_areas = selst.areas;
      }
      EnsureVisible(sheet, view, nr, nc);
      act.selection_changed = true;
    }
    // Enter / Tab: move the active cell within the selection (a multi-cell selection is kept)
    auto move_in_selection = [&](int dir, bool tab) {
      StepInSelection(sheet, view, dir, tab, tab ? opt.unlocked : std::function<bool(uint32_t, uint32_t)>{});
      point_keep.keep = true;
      act.selection_changed = true;
    };
    // Enter with Ctrl or Alt moves nothing outside an entry (Excel 16, measured: Ctrl+Enter, Alt+Enter, Ctrl+Shift+Enter)
    if ((ImGui::IsKeyPressed(ImGuiKey_Enter) || ImGui::IsKeyPressed(ImGuiKey_KeypadEnter)) && !ctrl && !io.KeyAlt) {
      if (view.end_mode) {
        // End, then Enter: the used area's last column in the active cell's row, also in an empty row; with Shift the
        // selection grows to it (Excel 16, measured by keys)
        const core::CellPos lc = engine::LastShownCell(sheet);
        if (io.KeyShift && selst.mode == SelectMode::Cells) grow_to(selst.act_r, lc.col, false);
        else move_to(selst.act_r, lc.col);
        view.end_mode = false;
      } else if (opt.copy_marquee && !opt.marquee_no_paste && !io.KeyShift && !ctrl && !io.KeyAlt) act.paste_enter = true;
      else if (opt.enter_dir > 0) {
        // File > Options: the way Enter moves (Shift+Enter: the other way)
        static const int kBack[5] = {0, 2, 1, 4, 3};
        move_in_selection(io.KeyShift ? kBack[std::clamp(opt.enter_dir, 1, 4)] : std::clamp(opt.enter_dir, 1, 4), false);
      }
    }
    const bool single = sel_areas.size() == 1 && (sel_areas.back().IsCell() || sel_areas.back() == am);
    // (Ctrl+Tab switches windows: the active cell stays.) One cell: a protected sheet's next unlocked cell, a table's
    // next row, else one cell over (TabTarget, also after an entry); a selection: within it
    if (ImGui::IsKeyPressed(ImGuiKey_Tab) && !io.KeyCtrl) {
      uint32_t tr = r, tc = c;
      int64_t add_row = -1;
      if (single && TabTarget(sheet, r, c, io.KeyShift, opt.unlocked, opt.selectable, &tr, &tc, &add_row)) {
        // (a protected sheet's jump to the next unlocked cell too: Enter after it goes under it in the column the Tab
        // started from, Excel 16, measured by keys 2026-12-12; finder f17-18 went down the landing cell's column)
        selst.NoteTab(!io.KeyShift);
        move_to(tr, tc);
        selst.NoteTabDone();
        act.table_add_row = add_row;
      } else if (!single || !opt.unlocked) {
        move_in_selection(io.KeyShift ? 4 : 3, true);
      }
    }
    // a protected sheet whose locked cells can't be selected (Protect Sheet without "Select locked cells"): the keys
    // walk the cells that can be selected, all the way round (Excel 16, measured 2026-11-28 by keys posted to its sheet
    // window): Right / Left the next / previous in reading order, Down / Up in column order, Enter / Shift+Enter the
    // way Enter moves, Home the first in reading order; every other move (Ctrl or End with an arrow, Ctrl+Home,
    // Ctrl+End, Page Up / Down, Shift with an arrow, Ctrl+A, Shift+Space, Ctrl+Space) leaves the active cell. The keys
    // above went to locked cells (Home to column A, Page Down a screen down, Shift+Right over C2)
    // (Alt+Page Down / Up only scroll there: the active cell stays, measured 2026-12-12; finder f20-9 selected N3)
    const bool alt_page = io.KeyAlt && !io.KeyCtrl && (key_pressed(ImGuiKey_PageDown) || key_pressed(ImGuiKey_PageUp));
    if (opt.selectable && (!io.KeyAlt || alt_page) && !lock_scroll && !act.paste_enter) {
      const bool k_right = key_pressed(ImGuiKey_RightArrow), k_left = key_pressed(ImGuiKey_LeftArrow);
      const bool k_down = key_pressed(ImGuiKey_DownArrow), k_up = key_pressed(ImGuiKey_UpArrow);
      const bool k_enter = (ImGui::IsKeyPressed(ImGuiKey_Enter) || ImGui::IsKeyPressed(ImGuiKey_KeypadEnter)) && !ctrl;
      const bool k_home = key_pressed(ImGuiKey_Home), k_end = key_pressed(ImGuiKey_End, false);
      const bool k_page = (key_pressed(ImGuiKey_PageDown) || key_pressed(ImGuiKey_PageUp)) && !io.KeyCtrl;
      const bool k_space = ImGui::IsKeyPressed(ImGuiKey_Space) && (ctrl || io.KeyShift);
      if (k_right || k_left || k_down || k_up || k_enter || k_home || k_end || k_page || k_space || sel_all || star) {
        selst = sel_before_keys;
        // End alone turns End mode on or off as anywhere (End, then an arrow, then moves nothing: Ctrl's move)
        const bool end_alone = k_end && !ctrl && !(k_right || k_left || k_down || k_up || k_enter || k_home || k_page || k_space || sel_all || star);
        if (!end_alone) view.end_mode = false;
        const bool plain = !ctrl && !shift && !end_before_keys;
        int dir = 0;  // 1 down, 2 up, 3 right, 4 left (Enter's numbering)
        if (plain && k_right) dir = 3;
        else if (plain && k_left) dir = 4;
        else if (plain && k_down) dir = 1;
        else if (plain && k_up) dir = 2;
        else if (k_enter && !end_before_keys && opt.enter_dir > 0) {
          static const int kBack[5] = {0, 2, 1, 4, 3};
          dir = io.KeyShift ? kBack[std::clamp(opt.enter_dir, 1, 4)] : std::clamp(opt.enter_dir, 1, 4);
        }
        const bool home = plain && k_home && !io.KeyShift;
        if (dir || home) {
          WalkSelectable(sheet, view, dir, home, opt.selectable);
        }
        act.selection_changed = !(selst.areas == sel_before_keys.areas) || selst.act_r != sel_before_keys.act_r || selst.act_c != sel_before_keys.act_c;
      }
    }
    if (ImGui::IsKeyPressed(ImGuiKey_Delete)) act.clear_contents = true;
    // F2 edits; Shift+F2 (a note) and Ctrl+F2 (print preview) are commands
    // (Alt+F2 is Save As, Alt+Shift+F2 Save: they don't start editing)
    if (ImGui::IsKeyPressed(ImGuiKey_F2) && !io.KeyShift && !ImGui::GetIO().KeyCtrl && !io.KeyAlt) act.start_edit_f2 = true;
    if (ImGui::IsKeyPressed(ImGuiKey_Backspace) && ctrl) {
      // Ctrl+Backspace: scroll the active cell into view, in the middle of the screen when it was off it (Excel 16,
      // measured 2026-12-12: N18 off the screen of 17 rows makes row 10 the first; finder f20-4 made it the top row)
      const int64_t whole = std::max<int64_t>(1, view.vis_rows - 1);
      const int64_t ar = selst.act_r;
      const bool frozen_part = view.freeze_rows && ar < fr_end;
      const int64_t place = frozen_part ? 0 : ShownOffset(*sheet.rows, view.v.first, ar, row_limit, whole);
      if (place < 0 || place >= whole) {
        const int64_t first = ShownStep(*sheet.rows, ar, whole / 2, -1, fr_end, row_limit);
        if (first >= fr_end) view.v.first = first;
      }
      EnsureVisible(sheet, view, selst.act_r, selst.act_c);
    } else if (ImGui::IsKeyPressed(ImGuiKey_Backspace) && io.KeyShift) {
      // Shift+Backspace: the selection shrinks to the active cell (Excel), nothing is cleared
      selst.areas.assign(1, Rect::Cell(selst.act_r, selst.act_c));
      selst.anc_r = selst.act_r;
      selst.anc_c = selst.act_c;
      selst.mode = SelectMode::Cells;
      act.selection_changed = true;
    } else if (ImGui::IsKeyPressed(ImGuiKey_Backspace)) {
      act.start_edit_typing = true;
      act.start_edit_text.clear();
    }
    // typing starts editing (replacing the contents)
    if (((!ctrl && !io.KeyAlt) || alt_gr) && io.InputQueueCharacters.Size > 0) {
      std::string s;
      for (ImWchar ch : io.InputQueueCharacters) {
        if (ch < 32 || ch == 127) continue;
        if (ch == ' ' && io.KeyShift) continue;  // Shift+Space selects the row (above); Windows also sends it as a space
        char buf[8];
        const int n = ImTextCharToUtf8(buf, static_cast<unsigned int>(ch));
        s.append(buf, static_cast<size_t>(n));
      }
      if (!s.empty()) {
        act.start_edit_typing = true;
        act.start_edit_text = s;
      }
    }
  }

  // ---- Overlay objects (controls, charts) ----
  if (opt.overlay) {
    const model::DimIndex& rows = *sheet.rows;
    const model::DimIndex& cols = *sheet.cols;
    const double main_y0 = static_cast<double>(rows.Offset(main.first_row)), main_x0 = static_cast<double>(cols.Offset(main.first_col));
    const double frz_y0 = static_cast<double>(rows.Offset(view.frozen_top)), frz_x0 = static_cast<double>(cols.Offset(view.frozen_left));
    const double frz_y1 = static_cast<double>(rows.Offset(fr_end)), frz_x1 = static_cast<double>(cols.Offset(fc_end));
    const float my = main.rect.Min.y, mx = main.rect.Min.x;
    OverlayGeom g;
    g.cells = cells;
    g.sc = sc;
    // T layout: sheet x before the frozen columns maps into the left pane, right-aligned at its last column
    const double mir_x1 = tee && mir_last >= 0 ? static_cast<double>(cols.Offset(mir_last + 1)) : 0.0;
    const float mir_r = cells.Min.x + mir_w, frz_sx = cells.Min.x + mir_w;
    // (the two flags, not the view: a lambda that takes all it names by value holds a copy of the view, and of every
    // area of its selection)
    const bool frozen_cols = view.freeze_cols, frozen_rows = view.freeze_rows;
    g.to_screen = [=](double x, double y) {
      const float sx = (tee && x < frz_x0) ? mir_r + static_cast<float>((x - mir_x1) * sc)
                       : (frozen_cols && x < frz_x1) ? frz_sx + static_cast<float>((x - frz_x0) * sc) : mx + static_cast<float>((x - main_x0) * sc);
      const float sy = (frozen_rows && y < frz_y1) ? cells.Min.y + static_cast<float>((y - frz_y0) * sc) : my + static_cast<float>((y - main_y0) * sc);
      return ImVec2(sx, sy);
    };
    g.to_sheet = [=](ImVec2 p) {
      const double x = (tee && p.x < mir_r) ? mir_x1 + (p.x - mir_r) / sc
                       : (frozen_cols && p.x < mx) ? frz_x0 + (p.x - frz_sx) / sc : main_x0 + (p.x - mx) / sc;
      const double y = (frozen_rows && p.y < my) ? frz_y0 + (p.y - cells.Min.y) / sc : main_y0 + (p.y - my) / sc;
      return ImVec2(static_cast<float>(x), static_cast<float>(y));
    };
    ImGui::PushClipRect(cells.Min, cells.Max, true);
    opt.overlay(g);
    ImGui::PopClipRect();
  }

  // ---- In-cell edit box ----
  // a formula being typed on another sheet, pointing at this one (its tab was clicked): the entry stays live in an
  // invisible box here, so Enter, Escape, the arrows and typing still reach it (it was drawn by its own sheet's grid
  // only, and every key went nowhere)
  const bool editing_away = edit.active && edit.sheet != sheet.id && edit.view_id == opt.view_id && opt.host_away_edit;
  if (editing_here || editing_away) {
    // AutoComplete's words: the entries in the column above and below the cell, up to the first empty cell (as in
    // Excel): text and a formula's text. TRUE / FALSE complete nothing and stop nothing: tr under Trade over TRUE stays tr
    // because Trade is the list's header, and t under TRUE in A1 over A2:A6 completes TSMC (measured by keys 2026-12-19,
    // key_diff seed 16201; a rule "TRUE makes t ambiguous", fitted to the first case, blocked the second). Without the
    // list's header row (Item over Apple, 10 completes no i), measured in Excel 16
    const uint64_t key = (static_cast<uint64_t>(edit.sheet) << 52) ^ (static_cast<uint64_t>(edit.r) << 20) ^ edit.c;
    if (editing_here && edit.column_words_for != key + 1) {
      edit.column_words_for = key + 1;
      edit.column_words.clear();
      edit.column_multi.clear();
      // begun by typing (the text isn't the cell's own): the first character typed may already complete, as in Excel
      const core::Value cur = sheet.GetValue(edit.r, edit.c);
      // (typing over a formula completes too: Excel 16, measured by keys 2026-12-02; its F2 text starts with =)
      edit.ac_first = !edit.text.empty() && !(cur.IsString() && cur.str() == edit.text) && !(sheet.GetFormula(edit.r, edit.c) != 0 && edit.text[0] == '=');
      edit.ac_prev_len = edit.ac_first ? 0 : static_cast<int>(edit.text.size());
      uint32_t top = edit.r;  // the list's first row
      int top_word = -1;      // its word, if it gave one
      bool seen_text = false;  // the nearest value above was met
      std::string nearest;
      // in a table its data rows only: its header and totals row are no entries of the column (Excel 16, measured by keys
      // 2026-12-12: t completes to TSMC beside a totals row's Total, and to stays to; finder f17-27)
      const model::Table* in_table = nullptr;
      for (const model::Table& tb : *sheet.tables) {
        if (tb.range.Contains(edit.r, edit.c)) in_table = &tb;
      }
      auto take = [&](uint32_t r) {
        if (in_table) {
          if (r < in_table->range.r0 || r > in_table->range.r1) return false;
          if ((in_table->header && r == in_table->range.r0) || (in_table->totals && r == in_table->range.r1)) return true;
        } else {
          // outside a table, its totals row ends the column: t typed under a totals row (a formula typed under the table)
          // stays t, where under its last data row it completes TSMC (Excel 16, measured by keys 2026-12-16, key_diff
          // seed 14001)
          for (const model::Table& tb : *sheet.tables) {
            if (tb.totals && r == tb.range.r1 && tb.range.c0 <= edit.c && edit.c <= tb.range.c1) return false;
          }
        }
        const core::Value v = sheet.GetValue(r, edit.c);
        // a blank in the column ends it unless the row holds something beside it (Excel 16, measured by keys 2026-12-01:
        // t under a blank A7 with B7 filled completes TSMC of A4)
        if (v.IsEmpty()) return (edit.c > 0 && !sheet.IsEmptyCell(r, edit.c - 1)) || (edit.c + 1 < sheet.col_limit && !sheet.IsEmptyCell(r, edit.c + 1));
        if (r < edit.r && !seen_text) seen_text = true, nearest = v.IsString() ? v.str() : std::string();  // the nearest value above
        if (v.IsString() && v.str().find(static_cast<char>(10)) == std::string::npos) edit.column_words.emplace_back(v.str());
        return true;
      };
      for (uint32_t r = edit.r; r > 0 && edit.column_words.size() < 2000; --r) {
        const size_t before = edit.column_words.size();
        if (!take(r - 1)) break;
        top = r - 1;
        top_word = edit.column_words.size() > before ? static_cast<int>(before) : -1;
      }
      if (top == edit.r) {  // nothing above: the list starts below the cell
        top = edit.r + 1;
        top_word = -1;
      }
      for (uint32_t r = edit.r + 1; r < sheet.row_limit && edit.column_words.size() < 4000; ++r) {
        const size_t before = edit.column_words.size();
        if (!take(r)) break;
        if (r == top && edit.column_words.size() > before) top_word = static_cast<int>(before);
      }
      if (top_word >= 0 && ListHeaderRow(sheet, ctx.styles, top, edit.c, edit.r)) edit.column_words.erase(edit.column_words.begin() + top_word);
      if (cur.IsEmpty() && !sheet.GetFormula(edit.r, edit.c) && nearest.find(static_cast<char>(10)) != std::string::npos) edit.column_multi = nearest;
    }
    for (const Pane* pp : all_panes) {
      const Pane& p = *pp;
      // the blank main pane (every row or column hidden) shows no cell: the entry lives in its invisible box
      const Rect vis = p.Valid() ? Rect{static_cast<uint32_t>(p.rows.front().index), static_cast<uint32_t>(p.cols.front().index),
                                        static_cast<uint32_t>(p.rows.back().index), static_cast<uint32_t>(p.cols.back().index)}
                                 : Rect{1, 1, 0, 0};
      Rect er = Rect::Cell(edit.r, edit.c);
      for (const Rect& mm : *sheet.merges) {
        if (mm.Contains(edit.r, edit.c)) er = mm;
      }
      // the cell scrolled out of view (pointing far away, the wheel): the entry stays live in an invisible box, so
      // Enter, Escape, the arrows and typing still work (Excel); the formula bar shows the text meanwhile
      // Page Layout view (page_view 2) draws the text on its page: the box stays invisible here
      const bool shown = editing_here && vis.Contains(er.r0, er.c0) && view.page_view != 2;
      if (!shown && pp != all_panes.back()) continue;
      const model::Style& st = styles.Get(sheet.GetStyle(edit.r, edit.c));
      ImFont* font = FontFor(ctx, st);
      const float px = FontPxFor(ctx, st);
      const float x0 = shown ? ColX(ctx, p, er.c0) : p.rect.Min.x, y0 = shown ? RowY(ctx, p, er.r0) : p.rect.Min.y;
      const float w0 = ColX(ctx, p, static_cast<int64_t>(er.c1) + 1) - x0, h0 = RowY(ctx, p, static_cast<int64_t>(er.r1) + 1) - y0;
      // width grows with the text (up to the pane's right edge), height with the number of lines
      const ImVec2 ts = font->CalcTextSizeA(px, FLT_MAX, 0.0f, edit.text.c_str());
      // width: text + one character (the longest line for multiple lines); padding aligns the text to the cell bottom and keeps the content within the box (no scroll bar)
      const float line_h = font->CalcTextSizeA(px, FLT_MAX, 0.0f, "Ag").y;
      // the cell's alignment anchors the box (Excel): right-aligned text grows to the left, centered both ways; with
      // Wrap Text the box keeps the cell's width and grows down
      const model::HAlign ha = shown ? st.halign : model::HAlign::General;
      const float room = ha == model::HAlign::Right ? x0 + w0 - p.rect.Min.x - 2
                         : (ha == model::HAlign::Center || ha == model::HAlign::CenterAcross) ? p.rect.GetWidth() - 4
                                                                                               : p.rect.Max.x - x0 - 2;
      const float max_w = st.wrap ? w0 - 1 : std::max(w0 - 1, room);
      const float w = std::clamp(ts.x + ctx.pad * 2 + px, w0 - 1, max_w);
      float bx = x0;
      if (ha == model::HAlign::Right) bx = x0 + w0 - 1 - w;
      else if (ha == model::HAlign::Center || ha == model::HAlign::CenterAcross) bx = x0 + (w0 - 1 - w) * 0.5f;
      if (bx != x0) bx = std::clamp(bx, p.rect.Min.x + 1, std::max(p.rect.Min.x + 1, p.rect.Max.x - w - 1));
      // doesn't fit to the right: wrap and grow downwards (like Excel)
      const bool wrap = ts.x + ctx.pad * 2 + px > max_w;
      const float text_h = wrap ? font->CalcTextSizeA(px, FLT_MAX, w - ctx.pad * 2 - px * 0.5f, edit.text.c_str()).y : ts.y;
      const float pad_y = std::max(0.0f, std::floor((h0 - 1 - line_h) * 0.5f));
      const float h = std::max(h0 - 1, text_h + pad_y * 2 + 1);
      if (shown && edit.click_x >= 0.0f) {
        // opened by a double-click on its text: the caret goes between the characters under the mouse (Excel), measured
        // where the cell shows the text (its alignment); a formula or a number, whose entry isn't the text shown, is
        // measured where the editor shows the entry (Excel: the caret lands in the formula where it was clicked)
        const core::Value& cv = sheet.GetValue(edit.r, edit.c);
        const bool shown_text = cv.IsString() && !sheet.GetFormula(edit.r, edit.c) && cv.str() == edit.text;
        if (!edit.text.empty() && !wrap) {
          const float tw = ts.x;
          // a number typed shows as it is edited, on the right (Excel 16, measured by clicks: 5 after a double-click in the
          // middle of a cell with 50 is 550)
          const bool number = cv.IsNumeric() && !sheet.GetFormula(edit.r, edit.c);
          float tx = shown_text ? x0 + ctx.pad : bx + ctx.pad;
          if (number && st.halign == model::HAlign::General && x0 + w0 - ctx.pad - tw > x0) tx = x0 + w0 - ctx.pad - tw;
          if (shown_text && st.halign == model::HAlign::Right) tx = x0 + w0 - ctx.pad - tw;
          else if (shown_text && (st.halign == model::HAlign::Center || st.halign == model::HAlign::CenterAcross)) tx = x0 + (w0 - tw) * 0.5f;
          int best = static_cast<int>(edit.text.size());
          for (size_t i = 0; i <= edit.text.size(); ++i) {
            if (i < edit.text.size() && (static_cast<unsigned char>(edit.text[i]) & 0xC0) == 0x80) continue;  // inside a character
            const float cx = tx + font->CalcTextSizeA(px, FLT_MAX, 0.0f, edit.text.c_str(), edit.text.c_str() + i).x;
            if (cx >= edit.click_x) {
              // nearer to this boundary or to the one before
              size_t prev = i;
              while (prev > 0 && (static_cast<unsigned char>(edit.text[--prev]) & 0xC0) == 0x80) {
              }
              const float px_prev = tx + font->CalcTextSizeA(px, FLT_MAX, 0.0f, edit.text.c_str(), edit.text.c_str() + prev).x;
              best = static_cast<int>(i > 0 && edit.click_x - px_prev < cx - edit.click_x ? prev : i);
              break;
            }
          }
          if (edit.click_x < tx) best = 0;
          edit.pending_caret = best;
          edit.cursor_to_end = false;
        }
        edit.click_x = -1.0f;
      }
      ImGui::SetCursorScreenPos(ImVec2(bx, y0));
      if (!shown) ImGui::PushStyleVar(ImGuiStyleVar_Alpha, 0.0f);
      // PushFont takes the size before DPI scaling (px already includes DPI)
      ImGui::PushFont(font, px / std::max(0.01f, ImGui::GetStyle().FontScaleDpi * ImGui::GetStyle().FontScaleMain));
      ImGui::PushStyleColor(ImGuiCol_FrameBg, st.fill_color ? ToCol(st.fill_color) : t.cell_bg);
      ImGui::PushStyleColor(ImGuiCol_Text, st.font_color ? ToCol(st.font_color) : t.cell_text);
      ImGui::PushStyleVar(ImGuiStyleVar_FramePadding, ImVec2(ctx.pad, pad_y));
      ImGui::PushStyleVar(ImGuiStyleVar_FrameBorderSize, 0.0f);
      ImGui::PushStyleVar(ImGuiStyleVar_FrameRounding, 0.0f);
      ImGui::PushStyleVar(ImGuiStyleVar_ScrollbarSize, 0.0f);
      // always in wrap mode: no horizontal scrolling (so the frame where text is inserted before the box widens never sticks scrolled)
      EditField(edit, "##celledit", shown ? ImVec2(w, h) : ImVec2(1, 1), act, false, true);
      (void)wrap;
      ImGui::PopStyleVar(shown ? 4 : 5);
      ImGui::PopStyleColor(2);
      ImGui::PopFont();
      if (shown) {
        edit.field_rect = ImRect(ImVec2(bx, y0), ImVec2(bx + w, y0 + h));
        dl->AddRect(ImVec2(bx - 1, y0 - 1), ImVec2(bx + w + 1, y0 + h + 1), t.selection_border, 0.0f, std::max(2.0f, S(2)));
      } else {
        edit.field_rect = ImRect();  // clicks on the sheet point (or commit) as usual
      }
      // keyboard pointing: arrow keys move the reference (Shift extends)
      if (act.point_move) {
        // the first arrow of an entry in a cell that is no longer merged, though the keys came into it as a merged cell: it
        // leaves the cell along the row or column they came in by (Excel 16, measured by keys 2026-12-20, key_diff seed
        // 17001: Up from C5 into B3:C4 merged, Ctrl+Space, Ctrl+Shift+=, then = Left in B3 points at A4, = Up at C2)
        std::optional<Rect> place_from;
        if (!edit.kpoint) {
          edit.kpoint = true;
          uint32_t start_r = edit.kp_from_set ? edit.kp_from_r : edit.r, start_c = edit.kp_from_set ? edit.kp_from_c : edit.c;
          // the first pointing of an entry in a merged cell starts from the cell the keys came into it by, and that place
          // is used up: the pointing after a comma, and Enter after the entry, go from the merged cell's first cell
          // (Excel 16, measured by keys 2026-12-19, key_diff seed 16561: Left from D4 into B3:C4, then = Up points at C2
          // and = Left at A4, =sum( Up , Left ) is =SUM(C2,A3), and Enter goes to B5)
          auto& vs = view.sel;
          if (!edit.kp_from_set && vs.in_r != UINT32_MAX && vs.act_r == edit.r && vs.act_c == edit.c) {
            bool in_merge = false;
            for (const Rect& mm : *sheet.merges) {
              if (!mm.Contains(edit.r, edit.c)) continue;
              in_merge = true;
              if (mm.Contains(vs.in_r, vs.in_c)) start_r = vs.in_r, start_c = vs.in_c;
            }
            if (!in_merge && !act.point_extend && !act.point_ctrl && act.point_move <= 4) {
              place_from = Rect::Cell(edit.r, edit.c);
              start_r = vs.in_r, start_c = vs.in_c;
            }
            vs.in_r = vs.in_c = UINT32_MAX;
          }
          edit.kp_r = edit.kp_ar = edit.kp_in_r = start_r;
          edit.kp_c = edit.kp_ac = edit.kp_in_c = start_c;
        }
        const int dirn = act.point_move;
        // an arrow without Shift moves on from the reference's anchor, as the active cell moves on the sheet; Shift
        // moves its other end (Excel 16, measured: AutoSum's B2:B5 in B6, then Down points at B3)
        if (!act.point_extend) {
          edit.kp_r = edit.kp_ar;
          edit.kp_c = edit.kp_ac;
        }
        int64_t nr = edit.kp_r, nc = edit.kp_c;
        // a merged cell pointed at is left along the row or column the arrow came in by, as the active cell is (Excel 16,
        // measured by keys 2026-12-06: = Left Left in D4 beside B3:C4 points at A4)
        if (!act.point_extend && !(dirn <= 4 && act.point_ctrl)) {
          for (const Rect& mm : *sheet.merges) {
            if (mm.Contains(edit.kp_r, edit.kp_c) && mm.Contains(edit.kp_in_r, edit.kp_in_c)) nr = edit.kp_in_r, nc = edit.kp_in_c;
          }
        }
        // NextVisible finds the first visible index starting at (and including) its start: step one first; stay put when none
        auto step = [](const model::DimIndex& d, int64_t i, int dir, int64_t limit) {
          const int64_t n = d.NextVisible(i + dir, dir, limit);
          return n < 0 ? i : n;
        };
        const uint32_t kr = edit.kp_r, kc = edit.kp_c;
        int64_t landed_r = -1, landed_c = -1;
        bool landed_merge = false;
        if (dirn <= 4 && act.point_ctrl) {
          // Ctrl+arrow: to the edge of the data, as the active cell moves (Ctrl+Shift+Down: =SUM(A1:A500)); with Shift
          // along the anchor's column / row, as on the sheet
          if (dirn <= 2) nr = engine::CtrlJump(sheet, kr, act.point_extend ? edit.kp_ac : kc, true, dirn == 1 ? +1 : -1);
          else nc = engine::CtrlJump(sheet, act.point_extend ? edit.kp_ar : kr, kc, false, dirn == 3 ? +1 : -1);
        } else {
          // a merged cell is one cell: left from its far edge and pointed at by its first cell (Excel 16, measured by
          // keys 2026-12-01: = then Left in D3 beside B3:C4 points at B3)
          auto merged = [&](int64_t mr, int64_t mc) {
            for (const Rect& mm : *sheet.merges) {
              if (mm.Contains(static_cast<uint32_t>(mr), static_cast<uint32_t>(mc))) return mm;
            }
            return Rect::Cell(static_cast<uint32_t>(mr), static_cast<uint32_t>(mc));
          };
          const Rect from = place_from ? *place_from : act.point_extend ? Rect::Cell(kr, kc) : merged(nr, nc);
          auto move = [&](const Rect& f) {
            if (dirn == 1) nr = step(*sheet.rows, f.r1, +1, row_limit);
            if (dirn == 2) nr = step(*sheet.rows, f.r0, -1, row_limit);
            if (dirn == 3) nc = step(*sheet.cols, f.c1, +1, col_limit);
            if (dirn == 4) nc = step(*sheet.cols, f.c0, -1, col_limit);
          };
          move(from);
          if (dirn <= 4 && act.point_extend && !sheet.merges->empty()) {
            // the reference grows over the merged cells it touches, and the key goes on past them (measured by keys:
            // =SUM( B2, Shift+Down twice beside B3:C4 merged is SUM(B2:C5))
            auto grown = [&](int64_t er, int64_t ec) {
              return expand_merges(Rect::Cell(edit.kp_ar, edit.kp_ac).Union(Rect::Cell(static_cast<uint32_t>(er), static_cast<uint32_t>(ec))));
            };
            const Rect before = grown(kr, kc);
            for (int64_t pr = -1, pc = -1; grown(nr, nc) == before && (pr != nr || pc != nc);) {
              pr = nr, pc = nc;
              move(Rect::Cell(static_cast<uint32_t>(nr), static_cast<uint32_t>(nc)));
            }
          }
          landed_r = nr, landed_c = nc;
          if (dirn <= 4 && !act.point_extend) {
            const Rect to = merged(nr, nc);
            landed_merge = !to.IsCell();
            nr = to.r0, nc = to.c0;
          }
        }
        const int64_t page = std::max<int64_t>(1, view.vis_rows - 1);
        if (dirn == 5) nr = std::min<int64_t>(row_limit - 1, nr + page);
        if (dirn == 6) nr = std::max<int64_t>(0, nr - page);
        if (dirn == 7) nr = 0, nc = 0;
        if (dirn == 10) nc = 0;  // Home: column A of the row pointed at (Shift: the reference grows to it)
        if (dirn == 11) {        // Ctrl+End: the last cell of the used area
          const core::CellPos lc = engine::LastShownCell(sheet);
          nr = lc.row;
          nc = lc.col;
        }
        nr = std::clamp<int64_t>(nr, 0, row_limit - 1);
        nc = std::clamp<int64_t>(nc, 0, col_limit - 1);
        edit.kp_r = static_cast<uint32_t>(nr);
        edit.kp_c = static_cast<uint32_t>(nc);
        if (!act.point_extend) {
          edit.kp_ar = edit.kp_r;
          edit.kp_ac = edit.kp_c;
          const bool landed = landed_merge && landed_r >= 0 && landed_c >= 0;
          edit.kp_in_r = landed ? static_cast<uint32_t>(landed_r) : edit.kp_r;
          edit.kp_in_c = landed ? static_cast<uint32_t>(landed_c) : edit.kp_c;
          edit.kp_from_set = landed;
          edit.kp_from_r = edit.kp_in_r;
          edit.kp_from_c = edit.kp_in_c;
        } else {
          edit.kp_from_set = false;  // a range pointed at (not measured): the entry ends as usual
        }
        // Ctrl+Space / Shift+Space: the columns / rows of the reference pointed at (A:A, 1:1)
        // Ctrl+Space while pointing in a table takes the column's data, Shift+Space the table's row, as on the sheet
        // (Excel 16, measured by keys 2026-12-01: =SUM( Left Ctrl+Space in E5 beside the table is =SUM([Total]))
        const model::Table* point_table = nullptr;
        if (dirn == 8 || dirn == 9) {
          for (const model::Table& tb : *sheet.tables) {
            const Rect td = tb.Data();
            if (td.r0 <= td.r1 && td.Contains(edit.kp_ar, edit.kp_ac) && td.Contains(edit.kp_r, edit.kp_c)) point_table = &tb;
          }
        }
        if (point_table) {
          const Rect td = point_table->Data();
          if (dirn == 8) insert_ref(td.r0, edit.kp_ac, td.r1, edit.kp_c);
          else insert_ref(edit.kp_ar, td.c0, edit.kp_r, td.c1);
        } else if (const Rect g = expand_merges(Rect::Cell(edit.kp_ar, edit.kp_ac).Union(Rect::Cell(edit.kp_r, edit.kp_c)));
                   dirn <= 4 && act.point_extend && !sheet.merges->empty() && !(g == merge_at(edit.kp_ar, edit.kp_ac))) {
          insert_ref(g.r0, g.c0, g.r1, g.c1);
        } else {
          insert_ref(edit.kp_ar, edit.kp_ac, edit.kp_r, edit.kp_c, dirn == 8 ? 1 : dirn == 9 ? 2 : 0);
        }
        EnsureVisible(sheet, view, edit.kp_r, edit.kp_c);
        act.point_move = 0;
      }
      break;
    }
  }

  ImGui::PopFont();

  // ---- Vertical scroll bar ----
  if (opt.show_vscroll) {
    const ImRect vr(ImVec2(rect.Max.x - sb, outer.Min.y), ImVec2(rect.Max.x, rect.Max.y - bottom_h));
    const int64_t used_r = sheet.has_used ? sheet.used.r1 + 1 : 1;
    Scrollbar("##vscroll", true, vr, view.v, *sheet.rows, view.split ? 0 : fr_end, row_limit, used_r, view.last_bottom_row, selst.act_r, main.rect.GetHeight(), sc,
              std::max<int64_t>(1, view.vis_rows - 1));
  }

  // ---- Bottom row: sheet tabs + splitter + horizontal scroll bar ----
  const ImRect bottom(ImVec2(outer.Min.x, rect.Max.y - bottom_h), rect.Max);
  if (bottom_h <= 0.0f) {
    (void)cells_hovered;
    ImGui::PopID();
    return result;
  }
  dl->AddRectFilled(bottom.Min, bottom.Max, t.sheettab_bg);
  dl->AddRectFilled(bottom.Min, ImVec2(bottom.Max.x, bottom.Min.y + 1), t.sheettab_border);
  float hs_x0 = bottom.Min.x;
  if (tabs) hs_x0 = DrawSheetTabs(tabs, bottom, act);
  {
    const ImRect hr(ImVec2(hs_x0, bottom.Min.y + S(4)), ImVec2(bottom.Max.x - sb, bottom.Max.y - S(4)));
    if (opt.show_hscroll && hr.GetWidth() > S(40)) {
      const int64_t used_c = sheet.has_used ? sheet.used.c1 + 1 : 1;
      Scrollbar("##hscroll", false, hr, view.h, *sheet.cols, view.split ? 0 : fc_end, col_limit, used_c, view.last_right_col, selst.act_c, main.rect.GetWidth(), sc,
                std::max<int64_t>(1, view.vis_cols - 1));
    }
  }

  (void)cells_hovered;
  ImGui::PopID();
  return result;
}

void SetEditText(EditState& e, std::string text, int caret) {
  e.text = text;
  e.pending_text = std::move(text);
  e.pending_replace = true;
  e.pending_caret = caret;
  e.pending_sel_from = -1;  // (a selection the box was to open with belonged to the old text)
  // the caret is where it will be at once: a key the next frame (F4, an arrow, a typed operator) reads it before the box
  // has taken the new text
  if (caret >= 0) e.caret = e.sel_start = e.sel_end = std::min(caret, static_cast<int>(e.text.size()));
}

void DrawRuleIcon(ImDrawList* dl, const ImRect& b, int style, int index) { DrawCfIcon(dl, b, style, index); }

}  // namespace yc::render
