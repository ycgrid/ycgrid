// SPDX-License-Identifier: Apache-2.0
// table_style.cpp - Excel's built-in table styles, the workbook's own, and how a style looks on a cell
#include "model/table_style.h"

#include "model/table.h"
#include "model/theme.h"

#include <algorithm>
#include <cctype>
#include <cstdio>
#include <cstdlib>
#include <sstream>

namespace yc::model {

bool TableStyleElement::Empty() const {
  const BorderSide none{};
  return !fill && !font_color && bold < 0 && italic < 0 && top == none && bottom == none && left == none && right == none && inner_h == none &&
         inner_v == none;
}

bool operator==(const TableStyleElement& a, const TableStyleElement& b) {
  return a.fill == b.fill && a.font_color == b.font_color && a.bold == b.bold && a.italic == b.italic && a.top == b.top && a.bottom == b.bottom &&
         a.left == b.left && a.right == b.right && a.inner_h == b.inner_h && a.inner_v == b.inner_v;
}

namespace {

BorderSide Line(uint32_t color, LineStyle ls = LineStyle::Thin) { return BorderSide{ls, color}; }

TableStyleDef Make(const char* family, int n, int group) {
  TableStyleDef d;
  d.name = std::string("TableStyle") + family + std::to_string(n);
  d.builtin = true;
  d.group = group;
  return d;
}

// Excel 16's own definitions (table_style_builtin.inc): a theme color with its tint, -1: not set
struct ThemeRef {
  int theme = -1;
  double tint = 0;
  uint32_t Color() const { return theme < 0 ? 0 : MakeThemeColor(theme, tint); }
};
struct LineRef {
  LineStyle style = LineStyle::None;
  ThemeRef color;
  BorderSide Side() const { return style == LineStyle::None ? BorderSide{} : BorderSide{style, color.Color()}; }
};
struct BuiltinElement {
  int style;  // in the order Light 1-21, Medium 1-28, Dark 1-11
  int element;
  ThemeRef fill, font;
  int bold;
  LineRef lines[6];  // top, bottom, left, right, inside horizontal, inside vertical
};
const BuiltinElement kBuiltinElements[] = {
#include "model/table_style_builtin.inc"
};
const BuiltinElement kPivotElements[] = {
#include "model/pivot_style_builtin.inc"
};

void Set(const BuiltinElement& e, TableStyleElement* x) {
  x->fill = e.fill.Color();
  x->font_color = e.font.Color();
  x->bold = static_cast<int8_t>(e.bold);
  x->top = e.lines[0].Side();
  x->bottom = e.lines[1].Side();
  x->left = e.lines[2].Side();
  x->right = e.lines[3].Side();
  x->inner_h = e.lines[4].Side();
  x->inner_v = e.lines[5].Side();
}

std::vector<TableStyleDef> BuildBuiltins() {
  std::vector<TableStyleDef> v;
  for (int n = 1; n <= 21; ++n) v.push_back(Make("Light", n, 1));
  for (int n = 1; n <= 28; ++n) v.push_back(Make("Medium", n, 2));
  for (int n = 1; n <= 11; ++n) v.push_back(Make("Dark", n, 3));
  for (const BuiltinElement& e : kBuiltinElements) Set(e, &v[static_cast<size_t>(e.style)].el[e.element]);
  // [YC] the black trading look (Taiwanese trading terminals): black rows, light text, a dark header
  {
    TableStyleDef d;
    d.name = "TableStyleTrading";
    d.builtin = true;
    d.group = 4;
    auto rgb = [](uint32_t x) { return 0xFF000000u | x; };
    auto& W = d.el[kTeWholeTable];
    W.fill = rgb(0x000000);
    W.font_color = rgb(0xE6E6E6);
    W.inner_h = Line(rgb(0x333333));
    auto& H = d.el[kTeHeaderRow];
    H.fill = rgb(0x262626);
    H.font_color = rgb(0xC8C8C8);
    H.bold = 1;
    d.el[kTeFirstRowStripe].fill = rgb(0x0B0B0B);
    d.el[kTeTotalRow].bold = 1;
    d.el[kTeTotalRow].top = Line(rgb(0x262626), LineStyle::Double);
    v.push_back(d);
  }
  return v;
}

// ---- the store value: a msgpack string holding one line per style ----
std::string Hex(uint32_t x) {
  char b[16];
  std::snprintf(b, sizeof b, "%x", x);
  return b;
}

std::string Side(const BorderSide& s) { return Hex(static_cast<uint32_t>(s.style)) + "." + Hex(s.color); }

BorderSide ReadSide(const std::string& t) {
  const size_t dot = t.find('.');
  if (dot == std::string::npos) return {};
  const unsigned long st = std::strtoul(t.substr(0, dot).c_str(), nullptr, 16);
  return BorderSide{static_cast<LineStyle>(std::min<unsigned long>(st, 13)), static_cast<uint32_t>(std::strtoul(t.substr(dot + 1).c_str(), nullptr, 16))};
}

std::vector<std::string> Split(const std::string& s, char sep) {
  std::vector<std::string> out;
  size_t a = 0;
  while (true) {
    const size_t b = s.find(sep, a);
    out.push_back(s.substr(a, b == std::string::npos ? std::string::npos : b - a));
    if (b == std::string::npos) break;
    a = b + 1;
  }
  return out;
}

}  // namespace

std::string EncodeStoreString(const std::string& s) {
  std::string out;
  out.push_back(static_cast<char>(0xDB));
  const uint32_t n = static_cast<uint32_t>(s.size());
  for (int sh = 24; sh >= 0; sh -= 8) out.push_back(static_cast<char>((n >> sh) & 0xFF));
  return out + s;
}

std::string DefaultTableStyle(const std::map<std::string, std::string>& store) {
  auto it = store.find(kDefaultTableStyleKey);
  if (it == store.end() || it->second.empty()) return "TableStyleMedium2";
  const std::string_view v = it->second;
  const unsigned char h = static_cast<unsigned char>(v[0]);
  size_t skip = (h & 0xE0) == 0xA0 ? 1 : h == 0xD9 ? 2 : h == 0xDA ? 3 : h == 0xDB ? 5 : 0;
  if (!skip || v.size() < skip) return "TableStyleMedium2";
  std::string name(v.substr(skip));
  return name.empty() ? std::string("TableStyleMedium2") : name;
}

const std::vector<TableStyleDef>& BuiltinTableStyles() {
  static const std::vector<TableStyleDef> v = BuildBuiltins();
  return v;
}

const TableStyleDef* BuiltinTableStyle(std::string_view name) {
  for (const auto& d : BuiltinTableStyles()) {
    if (d.name == name) return &d;
  }
  return nullptr;
}

std::string EncodeTableStyles(const std::vector<TableStyleDef>& defs) {
  std::string text;
  for (const auto& d : defs) {
    std::string name = d.name;
    for (char& ch : name) {
      if (ch == '|' || ch == '\n' || ch == ';') ch = ' ';
    }
    text += name + "|" + std::to_string(d.row_stripe) + "|" + std::to_string(d.col_stripe);
    for (const auto& e : d.el) {
      text += "|" + Hex(e.fill) + ";" + Hex(e.font_color) + ";" + std::to_string(e.bold) + ";" + std::to_string(e.italic) + ";" + Side(e.top) + ";" +
              Side(e.bottom) + ";" + Side(e.left) + ";" + Side(e.right) + ";" + Side(e.inner_h) + ";" + Side(e.inner_v);
    }
    text += "\n";
  }
  // a msgpack str (str32), so the value reads like any other store value
  std::string out;
  out.push_back(static_cast<char>(0xDB));
  const uint32_t n = static_cast<uint32_t>(text.size());
  for (int sh = 24; sh >= 0; sh -= 8) out.push_back(static_cast<char>((n >> sh) & 0xFF));
  return out + text;
}

std::vector<TableStyleDef> DecodeTableStyles(std::string_view stored) {
  std::vector<TableStyleDef> out;
  if (stored.empty()) return out;
  // the msgpack str header (fixstr, str8, str16 or str32)
  const unsigned char h = static_cast<unsigned char>(stored[0]);
  size_t skip = 0;
  if ((h & 0xE0) == 0xA0) skip = 1;
  else if (h == 0xD9) skip = 2;
  else if (h == 0xDA) skip = 3;
  else if (h == 0xDB) skip = 5;
  else return out;
  if (stored.size() < skip) return out;
  const std::string text(stored.substr(skip));
  for (const std::string& line : Split(text, '\n')) {
    if (line.empty()) continue;
    const auto parts = Split(line, '|');
    if (parts.size() < 3 + kTeCount) continue;
    TableStyleDef d;
    d.name = parts[0];
    d.row_stripe = std::clamp(std::atoi(parts[1].c_str()), 1, 9);
    d.col_stripe = std::clamp(std::atoi(parts[2].c_str()), 1, 9);
    for (int e = 0; e < kTeCount; ++e) {
      const auto f = Split(parts[3 + static_cast<size_t>(e)], ';');
      if (f.size() < 10) continue;
      TableStyleElement& x = d.el[e];
      x.fill = static_cast<uint32_t>(std::strtoul(f[0].c_str(), nullptr, 16));
      x.font_color = static_cast<uint32_t>(std::strtoul(f[1].c_str(), nullptr, 16));
      x.bold = static_cast<int8_t>(std::clamp(std::atoi(f[2].c_str()), -1, 1));
      x.italic = static_cast<int8_t>(std::clamp(std::atoi(f[3].c_str()), -1, 1));
      x.top = ReadSide(f[4]);
      x.bottom = ReadSide(f[5]);
      x.left = ReadSide(f[6]);
      x.right = ReadSide(f[7]);
      x.inner_h = ReadSide(f[8]);
      x.inner_v = ReadSide(f[9]);
    }
    out.push_back(std::move(d));
  }
  return out;
}

const PivotStyleDef* BuiltinPivotStyle(std::string_view name) {
  static const std::vector<PivotStyleDef> kAll = [] {
    std::vector<PivotStyleDef> v(84);
    for (const BuiltinElement& e : kPivotElements) Set(e, &v[static_cast<size_t>(e.style)].el[e.element]);
    return v;
  }();
  std::string n;
  for (char ch : name) n += static_cast<char>(std::tolower(static_cast<unsigned char>(ch)));
  if (n.rfind("pivotstyle", 0) == 0) n = n.substr(10);
  int base = -1;
  for (const auto& [family, at] : {std::pair<const char*, int>{"light", 0}, {"medium", 28}, {"dark", 56}}) {
    const size_t len = std::char_traits<char>::length(family);
    if (n.compare(0, len, family) == 0) base = at, n = n.substr(len);
  }
  if (base < 0 || n.empty() || n.size() > 2 || !std::all_of(n.begin(), n.end(), [](char c) { return c >= '0' && c <= '9'; })) return nullptr;
  const int k = std::atoi(n.c_str());
  return k >= 1 && k <= 28 ? &kAll[static_cast<size_t>(base + k - 1)] : nullptr;
}

const TableStyleDef* FindTableStyle(const std::map<std::string, std::string>& store, std::string_view name) {
  if (name.empty() || name == "TableStyleNone") return nullptr;
  auto it = store.find(kTableStylesKey);
  if (it != store.end()) {
    // decoded once per value (per thread: the renderer and the engine each keep their own)
    thread_local std::string seen;
    thread_local std::vector<TableStyleDef> defs;
    if (seen != it->second) {
      seen = it->second;
      defs = DecodeTableStyles(seen);
    }
    for (const auto& d : defs) {
      if (d.name == name) return &d;
    }
  }
  if (const TableStyleDef* d = BuiltinTableStyle(name)) return d;
  return BuiltinTableStyle("TableStyleMedium2");  // an unknown name looks like the default
}

std::string TableStyleLabel(const TableStyleDef& d) {
  if (!d.builtin) return d.name;
  if (d.name == "TableStyleTrading") return "Trading (black)";
  static const char* const kColors[7] = {"Black", "Blue", "Orange", "Gray", "Gold", "Light Blue", "Green"};
  std::string family = d.group == 1 ? "Light" : d.group == 2 ? "Medium" : "Dark";
  const int n = std::atoi(d.name.c_str() + 10 + family.size());
  int k = (n - 1) % 7;
  if (d.group == 3) k = n <= 7 ? n - 1 : (n == 8 ? 0 : 2 * (n - 8) - 1);
  return std::string(kColors[k]) + ", Table Style " + family + " " + std::to_string(n);
}

void ApplyTableStyle(const Table& t, const TableStyleDef& d, uint32_t r, uint32_t c, Style* s) {
  const core::Rect all = t.range, data = t.Data();
  const bool in_header = t.header && r == all.r0, in_total = t.totals && r == all.r1, in_data = r >= data.r0 && r <= data.r1;
  Style look;  // what the elements set, in Excel's order (later ones win)
  bool has_fill = false, has_font = false;
  int bold = -1, italic = -1;
  BorderSide edge[4];  // left, top, right, bottom
  auto apply = [&](const TableStyleElement& e, const core::Rect& area) {
    if (e.fill) look.fill_color = e.fill, has_fill = true;
    if (e.font_color) look.font_color = e.font_color, has_font = true;
    if (e.bold >= 0) bold = e.bold;
    if (e.italic >= 0) italic = e.italic;
    auto put = [&](int side, const BorderSide& b) {
      if (b.style != LineStyle::None) edge[side] = b;
    };
    put(1, r == area.r0 ? e.top : e.inner_h);
    put(3, r == area.r1 ? e.bottom : e.inner_h);
    put(0, c == area.c0 ? e.left : e.inner_v);
    put(2, c == area.c1 ? e.right : e.inner_v);
  };
  apply(d.el[kTeWholeTable], all);
  if (in_data && t.banded_cols) {
    const uint32_t k = (c - all.c0) / static_cast<uint32_t>(std::max(1, d.col_stripe));
    apply(d.el[k % 2 == 0 ? kTeFirstColumnStripe : kTeSecondColumnStripe], core::Rect{data.r0, c, data.r1, c});
  }
  if (in_data && t.banded_rows) {
    const uint32_t k = (r - data.r0) / static_cast<uint32_t>(std::max(1, d.row_stripe));
    apply(d.el[k % 2 == 0 ? kTeFirstRowStripe : kTeSecondRowStripe], core::Rect{r, all.c0, r, all.c1});
  }
  if (t.last_col && c == all.c1) apply(d.el[kTeLastColumn], core::Rect{all.r0, c, all.r1, c});
  if (t.first_col && c == all.c0) apply(d.el[kTeFirstColumn], core::Rect{all.r0, c, all.r1, c});
  if (in_header) apply(d.el[kTeHeaderRow], core::Rect{r, all.c0, r, all.c1});
  if (in_total) apply(d.el[kTeTotalRow], core::Rect{r, all.c0, r, all.c1});
  // the cell's own formats win
  if (has_fill && !s->HasFill()) s->fill_color = look.fill_color;
  if (has_font && !(s->font_color >> 24)) s->font_color = look.font_color;
  if (bold == 1) s->bold = true;
  if (italic == 1) s->italic = true;
  static const int kEdge[4] = {kLeft, kTop, kRight, kBottom};
  for (int k = 0; k < 4; ++k) {
    if (edge[k].style != LineStyle::None && s->border[kEdge[k]].style == LineStyle::None) s->border[kEdge[k]] = edge[k];
  }
}

}  // namespace yc::model
