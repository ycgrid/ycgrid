// SPDX-License-Identifier: Apache-2.0
#include "io/xlsx.h"

#include "core/utf8.h"
#include "core/i18n.h"
#include "core/parallel.h"
#include "engine/document.h"
#include "engine/navigate.h"
#include "engine/snapshot.h"
#include "formula/functions.h"
#include "formula/numfmt.h"
#include "formula/parser.h"
#include "io/ycg.h"
#include "model/table.h"

#include <pugixml.hpp>
#include <zlib.h>

#include <algorithm>
#include <atomic>
#include <charconv>
#include <functional>
#include <cmath>
#include <cstring>
#include <cwctype>
#include <filesystem>
#include <map>
#include <set>
#include <unordered_map>

namespace yc::io {

namespace {

// ---------------------------------------------------------------------------
// ZIP
// ---------------------------------------------------------------------------
uint16_t U16(std::string_view s, size_t at) { return static_cast<uint16_t>(static_cast<uint8_t>(s[at]) | (static_cast<uint8_t>(s[at + 1]) << 8)); }
uint32_t U32(std::string_view s, size_t at) { return static_cast<uint32_t>(U16(s, at)) | (static_cast<uint32_t>(U16(s, at + 2)) << 16); }
void P16(std::string* s, uint32_t v) {
  s->push_back(static_cast<char>(v & 0xFF));
  s->push_back(static_cast<char>((v >> 8) & 0xFF));
}
void P32(std::string* s, uint32_t v) {
  P16(s, v & 0xFFFF);
  P16(s, v >> 16);
}

bool Inflate(std::string_view in, size_t size, std::string* out) {
  z_stream zs{};
  if (inflateInit2(&zs, -MAX_WBITS) != Z_OK) return false;
  out->resize(size);
  zs.next_in = reinterpret_cast<Bytef*>(const_cast<char*>(in.data()));
  zs.avail_in = static_cast<uInt>(in.size());
  zs.next_out = reinterpret_cast<Bytef*>(out->data());
  zs.avail_out = static_cast<uInt>(out->size());
  const int rc = inflate(&zs, Z_FINISH);
  inflateEnd(&zs);
  return rc == Z_STREAM_END && zs.total_out == size;
}

// A long part is deflated in pieces side by side, on the calculation's threads: each piece but the last ends on a byte
// with a full flush and the last one ends the stream, so one after the other they are one deflate stream (as pigz
// writes one). The 277 MB of a 300,000-row sheet took 2.8 s of a 7.6 s Save As on one thread.
std::string Deflate(std::string_view in) {
  constexpr size_t kPiece = size_t{4} << 20;
  const size_t n = std::max<size_t>(1, (in.size() + kPiece - 1) / kPiece);
  std::vector<std::string> pieces(n);
  std::atomic<bool> ok{true};
  const auto one = [&](size_t i) {
    const std::string_view piece = in.substr(i * kPiece, kPiece);
    z_stream zs{};
    if (deflateInit2(&zs, 6, Z_DEFLATED, -MAX_WBITS, 8, Z_DEFAULT_STRATEGY) != Z_OK) {
      ok = false;
      return;
    }
    std::string& out = pieces[i];
    out.resize(deflateBound(&zs, static_cast<uLong>(piece.size())) + 16);  // (and the flush's empty block)
    zs.next_in = reinterpret_cast<Bytef*>(const_cast<char*>(piece.data()));
    zs.avail_in = static_cast<uInt>(piece.size());
    zs.next_out = reinterpret_cast<Bytef*>(out.data());
    zs.avail_out = static_cast<uInt>(out.size());
    const bool last = i + 1 == n;
    const int rc = deflate(&zs, last ? Z_FINISH : Z_FULL_FLUSH);
    if (last ? rc != Z_STREAM_END : (rc != Z_OK || zs.avail_in != 0)) ok = false;
    out.resize(zs.total_out);
    deflateEnd(&zs);
  };
  if (n == 1) {
    one(0);
  } else {
    core::ParallelFor(n, 1, [&](size_t b, size_t e) {
      for (size_t i = b; i < e; ++i) one(i);
    });
  }
  if (!ok) return {};
  if (n == 1) return std::move(pieces[0]);
  size_t total = 0;
  for (const std::string& p : pieces) total += p.size();
  std::string out;
  out.reserve(total);
  for (const std::string& p : pieces) out += p;
  return out;
}

// ---------------------------------------------------------------------------
// shared helpers
// ---------------------------------------------------------------------------
std::string Esc(std::string_view s) {
  std::string o;
  o.reserve(s.size());
  for (char ch : s) {
    switch (ch) {
      case '&': o += "&amp;"; break;
      case '<': o += "&lt;"; break;
      case '>': o += "&gt;"; break;
      case '"': o += "&quot;"; break;
      default:
        // XML 1.0 can't hold most control characters
        if (static_cast<unsigned char>(ch) < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') break;
        o.push_back(ch);
    }
  }
  // ... nor U+FFFE and U+FFFF (Excel refuses the workbook for one)
  for (const char* gone : {"\xEF\xBF\xBE", "\xEF\xBF\xBF"}) {
    for (size_t at = o.find(gone); at != std::string::npos; at = o.find(gone, at)) o.erase(at, 3);
  }
  return o;
}

// A cell's text as the file holds it (ST_Xstring), as Excel writes it: a carriage return and the other control
// characters, which XML turns into line feeds or can't carry, are _x000D_, and a text that already reads like one of
// those (_x0041_) has its underscore written _x005F_. They were written as they are: a CR came back as a line feed or
// not at all.
std::string EscText(std::string_view s) {
  const auto hex = [](char c) { return std::isxdigit(static_cast<unsigned char>(c)) != 0; };
  std::string o;
  o.reserve(s.size());
  for (size_t i = 0; i < s.size(); ++i) {
    const char ch = s[i];
    const unsigned char u = static_cast<unsigned char>(ch);
    if (u < 0x20 && ch != '\t' && ch != '\n') {
      static const char kHex[] = "0123456789ABCDEF";
      o += "_x00";
      o += kHex[u >> 4];
      o += kHex[u & 15];
      o += '_';
      continue;
    }
    if (ch == '_' && i + 6 < s.size() && s[i + 1] == 'x' && hex(s[i + 2]) && hex(s[i + 3]) && hex(s[i + 4]) && hex(s[i + 5]) && s[i + 6] == '_') {
      o += "_x005F_";  // (the underscore; what follows it is text)
      continue;
    }
    if (u == 0xEF && i + 2 < s.size() && static_cast<unsigned char>(s[i + 1]) == 0xBF && (static_cast<unsigned char>(s[i + 2]) | 1) == 0xBF) {
      // U+FFFE and U+FFFF, which XML can't hold either (Excel refuses the workbook for one)
      o += static_cast<unsigned char>(s[i + 2]) == 0xBE ? "_xFFFE_" : "_xFFFF_";
      i += 2;
      continue;
    }
    switch (ch) {
      case '&': o += "&amp;"; break;
      case '<': o += "&lt;"; break;
      case '>': o += "&gt;"; break;
      case '"': o += "&quot;"; break;
      default: o.push_back(ch);
    }
  }
  return o;
}

// ... and as it reads: _xHHHH_ is the UTF-16 unit HHHH (two of them a character past U+FFFF), _x005F_ an underscore.
// Excel writes a CR that way, so a text with Windows line ends showed line1_x000D_ in its cell
std::string TextOf(const char* raw) {
  std::string_view s = raw;
  if (s.find("_x") == std::string_view::npos) return std::string(s);
  const auto unit = [&](size_t i, uint32_t* v) {
    if (i + 6 >= s.size() || s[i] != '_' || s[i + 1] != 'x' || s[i + 6] != '_') return false;
    *v = 0;
    for (size_t k = i + 2; k < i + 6; ++k) {
      const char c = s[k];
      if (!std::isxdigit(static_cast<unsigned char>(c))) return false;
      *v = *v * 16 + static_cast<uint32_t>(c <= '9' ? c - '0' : (c | 0x20) - 'a' + 10);
    }
    return true;
  };
  std::string o;
  o.reserve(s.size());
  for (size_t i = 0; i < s.size();) {
    uint32_t cp, low;
    if (!unit(i, &cp)) {
      o.push_back(s[i++]);
      continue;
    }
    i += 7;
    if (cp >= 0xD800 && cp <= 0xDBFF && unit(i, &low) && low >= 0xDC00 && low <= 0xDFFF) {
      cp = 0x10000 + ((cp - 0xD800) << 10) + (low - 0xDC00);
      i += 7;
    } else if (cp >= 0xD800 && cp <= 0xDFFF) {
      cp = 0xFFFD;  // half of a pair
    }
    if (cp < 0x80) {
      o.push_back(static_cast<char>(cp));
    } else if (cp < 0x800) {
      o.push_back(static_cast<char>(0xC0 | (cp >> 6)));
      o.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    } else if (cp < 0x10000) {
      o.push_back(static_cast<char>(0xE0 | (cp >> 12)));
      o.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
      o.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    } else {
      o.push_back(static_cast<char>(0xF0 | (cp >> 18)));
      o.push_back(static_cast<char>(0x80 | ((cp >> 12) & 0x3F)));
      o.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
      o.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    }
  }
  return o;
}

// Element names without their prefix, and the relationships' attributes as r:..., which is how the reader asks for
// them. The Open XML SDK and what is built on it (ClosedXML) write <x:worksheet xmlns:x="...main"> and <x:c>: such a
// workbook "had no sheets". The usual file has neither and is left as it is.
void WithoutPrefixes(pugi::xml_document& doc) {
  const pugi::xml_node root = doc.document_element();
  if (!root) return;
  const char* colon = std::strchr(root.name(), ':');
  std::string main_prefix = colon ? std::string(root.name(), static_cast<size_t>(colon - root.name()) + 1) : std::string();
  if (!main_prefix.empty()) {
    // (only the workbook's own namespace: a theme is <a:theme> in every file, and is read by those names)
    const std::string_view uri = root.attribute(("xmlns:" + main_prefix.substr(0, main_prefix.size() - 1)).c_str()).value();
    if (uri.find("spreadsheetml") == std::string_view::npos || uri.find("/main") == std::string_view::npos) main_prefix.clear();
  }
  std::string rel_prefix;  // of the relationships namespace, when it isn't r
  for (const auto& a : root.attributes()) {
    const std::string_view name = a.name(), uri = a.value();
    if (name.rfind("xmlns:", 0) == 0 && name != "xmlns:r" && uri.size() > 14 && uri.find("/relationships") == uri.size() - 14 &&
        uri.find("officeDocument") != std::string_view::npos) {
      rel_prefix = std::string(name.substr(6)) + ":";
    }
  }
  if (main_prefix.empty() && rel_prefix.empty()) return;
  std::vector<pugi::xml_node> todo{root};
  while (!todo.empty()) {
    pugi::xml_node n = todo.back();
    todo.pop_back();
    if (!main_prefix.empty() && std::strncmp(n.name(), main_prefix.c_str(), main_prefix.size()) == 0) {
      const std::string bare = n.name() + main_prefix.size();
      n.set_name(bare.c_str());
    }
    if (!rel_prefix.empty()) {
      for (pugi::xml_attribute a : n.attributes()) {
        if (std::strncmp(a.name(), rel_prefix.c_str(), rel_prefix.size()) == 0) {
          const std::string as_r = std::string("r:") + (a.name() + rel_prefix.size());
          a.set_name(as_r.c_str());
        }
      }
    }
    for (const pugi::xml_node c : n.children()) {
      if (c.type() == pugi::node_element) todo.push_back(c);
    }
  }
}

std::string Num(double v) {
  char b[32];
  const auto r = std::to_chars(b, b + sizeof b, v);
  return std::string(b, r.ptr);
}

std::string ColName(uint32_t c) {
  std::string s;
  ++c;
  while (c) {
    s.insert(s.begin(), static_cast<char>('A' + (c - 1) % 26));
    c = (c - 1) / 26;
  }
  return s;
}
std::string CellRef(uint32_t r, uint32_t c) { return ColName(c) + std::to_string(r + 1); }

bool ParseRef(std::string_view s, uint32_t* r, uint32_t* c) {
  uint32_t col = 0, row = 0;
  size_t i = 0;
  while (i < s.size() && s[i] == '$') ++i;
  const size_t c0 = i;
  while (i < s.size() && std::isalpha(static_cast<unsigned char>(s[i]))) col = col * 26 + static_cast<uint32_t>(std::toupper(static_cast<unsigned char>(s[i++])) - 'A' + 1);
  if (i == c0 || col == 0) return false;
  while (i < s.size() && s[i] == '$') ++i;
  const size_t r0 = i;
  while (i < s.size() && std::isdigit(static_cast<unsigned char>(s[i]))) row = row * 10 + static_cast<uint32_t>(s[i++] - '0');
  if (i == r0 || row == 0 || i != s.size()) return false;
  *r = row - 1;
  *c = col - 1;
  return true;
}

bool ParseRange(std::string_view s, core::Rect* out) {
  const size_t colon = s.find(':');
  uint32_t r0, c0, r1, c1;
  if (colon == std::string_view::npos) {
    if (!ParseRef(s, &r0, &c0)) return false;
    *out = core::Rect{r0, c0, r0, c0};
    return true;
  }
  if (!ParseRef(s.substr(0, colon), &r0, &c0) || !ParseRef(s.substr(colon + 1), &r1, &c1)) return false;
  *out = core::Rect{std::min(r0, r1), std::min(c0, c1), std::max(r0, r1), std::max(c0, c1)};
  return true;
}

// Excel's built-in number formats
const std::map<int, std::string>& BuiltinFormats() {
  static const std::map<int, std::string> m = {
      {0, "General"},       {1, "0"},           {2, "0.00"},           {3, "#,##0"},        {4, "#,##0.00"},
      {9, "0%"},            {10, "0.00%"},      {11, "0.00E+00"},      {12, "# ?/?"},        {13, "# ??/??"},
      {14, "m/d/yyyy"},     {15, "d-mmm-yy"},   {16, "d-mmm"},         {17, "mmm-yy"},       {18, "h:mm AM/PM"},
      // 37-40 as Excel reports them (with _) before the second section)
      {19, "h:mm:ss AM/PM"}, {20, "h:mm"},       {21, "h:mm:ss"},       {22, "m/d/yyyy h:mm"}, {37, "#,##0_);(#,##0)"},
      {38, "#,##0_);[Red](#,##0)"}, {39, "#,##0.00_);(#,##0.00)"}, {40, "#,##0.00_);[Red](#,##0.00)"}, {45, "mm:ss"}, {46, "[h]:mm:ss"},
      {47, "mmss.0"},       {48, "##0.0E+0"},   {49, "@"}};
  return m;
}

// the legacy indexed palette
constexpr uint32_t kIndexed[] = {
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF,
    0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366,
    0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080,
    0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00,
    0xFF9900, 0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333};

// a <color> element: false = automatic
bool ParseColor(const pugi::xml_node& n, uint32_t* out) {
  if (!n) return false;
  uint32_t rgb = 0;
  if (const auto a = n.attribute("rgb")) {
    const std::string v = a.value();
    rgb = static_cast<uint32_t>(std::strtoul(v.size() > 6 ? v.substr(v.size() - 6).c_str() : v.c_str(), nullptr, 16));
  } else if (const auto t = n.attribute("theme")) {
    // a theme color stays one (it follows Page Layout > Themes); .xlsx swaps the first two pairs
    static const int kOrder[] = {model::kLight1, model::kDark1, model::kLight2, model::kDark2, model::kAccent1, model::kAccent2,
                                 model::kAccent3, model::kAccent4, model::kAccent5, model::kAccent6, model::kHyperlink, model::kFollowed};
    const int i = t.as_int();
    if (i < 0 || i >= static_cast<int>(std::size(kOrder))) return false;
    *out = model::MakeThemeColor(kOrder[i], n.attribute("tint").as_double(0));
    return true;
  } else if (const auto x = n.attribute("indexed")) {
    const int i = x.as_int();
    if (i < 0 || i >= static_cast<int>(std::size(kIndexed))) return false;  // 64 = system foreground (automatic)
    rgb = kIndexed[i];
  } else {
    return false;
  }
  if (const double tint = n.attribute("tint").as_double(0); tint != 0) {
    auto ch = [&](int sh) {
      double c = static_cast<double>((rgb >> sh) & 0xFF);
      c = tint < 0 ? c * (1 + tint) : c + (255 - c) * tint;
      return static_cast<uint32_t>(std::clamp(std::lround(c), 0L, 255L)) << sh;
    };
    rgb = ch(16) | ch(8) | ch(0);
  }
  *out = 0xFF000000u | rgb;
  return true;
}

const model::Theme* g_export_theme = nullptr;  // the workbook being exported (theme colors are written as RGB)

std::string ColorAttr(uint32_t argb) {
  if (model::IsThemeColor(argb)) argb = model::ResolveColor(argb, g_export_theme ? *g_export_theme : model::CurrentTheme());
  char b[16];
  std::snprintf(b, sizeof b, "FF%06X", argb & 0xFFFFFF);
  return b;
}

const char* const kPatterns[] = {"solid",           "darkGray",      "mediumGray",     "lightGray",    "gray125",     "gray0625",
                                 "darkHorizontal",  "darkVertical",  "darkDown",       "darkUp",       "darkGrid",    "darkTrellis",
                                 "lightHorizontal", "lightVertical", "lightDown",      "lightUp",      "lightGrid",   "lightTrellis"};
const char* const kBorders[] = {"none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot",
                                "dashDotDot", "mediumDashDotDot", "slantDashDot"};
const char* const kHAlign[] = {"general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"};
const char* const kVAlign[] = {"bottom", "center", "top", "justify", "distributed"};
const char* const kUnderline[] = {"none", "single", "double", "singleAccounting", "doubleAccounting"};

template <size_t N>
int IndexOf(const char* const (&names)[N], std::string_view v, int def) {
  for (size_t i = 0; i < N; ++i) {
    if (v == names[i]) return static_cast<int>(i);
  }
  return def;
}

// functions Excel writes with the _xlfn. prefix (added in Excel 2010 and later)
const std::set<std::string>& FutureFunctions() {
  static const std::set<std::string> s = {
      "ACOT", "ACOTH", "AGGREGATE", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV", "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV",
      "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "BYCOL", "BYROW", "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT",
      "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COT",
      "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "DROP", "ERF.PRECISE", "ERFC.PRECISE", "EXPAND", "EXPON.DIST",
      "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "FILTER", "FILTERXML", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS",
      "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FORMULATEXT", "GAMMA", "GAMMA.DIST",
      "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS", "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE", "IMCOSH", "IMCOT", "IMCSC",
      "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISOMITTED", "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST", "LOGNORM.INV",
      "MAKEARRAY", "MAP", "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "MUNIT", "NEGBINOM.DIST", "NETWORKDAYS.INTL", "NORM.DIST",
      "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTOF", "PERCENTRANK.EXC",
      "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "PIVOTBY", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG",
      "RANK.EQ", "REDUCE", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH", "SEQUENCE", "SHEET", "SHEETS",
      "SKEW.P", "SORT", "SORTBY", "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAKE",
      "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "TRIMRANGE", "UNICHAR", "UNICODE", "UNIQUE", "VALUETOTEXT",
      "VAR.P", "VAR.S", "VSTACK", "WEBSERVICE", "WEIBULL.DIST", "WORKDAY.INTL", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "XOR",
      "Z.TEST", "ENCODEURL", "DETECTLANGUAGE", "TRANSLATE"};
  return s;
}

// FILTER, SORT, SORTBY, UNIQUE... are also in the worksheet namespace (_xlfn._xlws.)
bool XlwsFunction(const std::string& n) { return n == "FILTER" || n == "SORT"; }

// LET's and LAMBDA's parameter names in a formula (Excel writes them with the _xlpm. prefix, wherever they are used)
std::set<std::string> LambdaParams(const std::string& f) {
  std::set<std::string> out;
  auto upper = [](std::string s) {
    for (char& ch : s) ch = static_cast<char>(std::toupper(static_cast<unsigned char>(ch)));
    return s;
  };
  for (size_t i = 0; i < f.size(); ++i) {
    if (f[i] == '"') {
      const size_t e = f.find('"', i + 1);
      if (e == std::string::npos) break;
      i = e;
      continue;
    }
    if (!(std::isalpha(static_cast<unsigned char>(f[i])) || f[i] == '_') || (i > 0 && (std::isalnum(static_cast<unsigned char>(f[i - 1])) || f[i - 1] == '.' || f[i - 1] == '_'))) continue;
    size_t j = i;
    while (j < f.size() && (std::isalnum(static_cast<unsigned char>(f[j])) || f[j] == '_' || f[j] == '.')) ++j;
    const std::string name = upper(f.substr(i, j - i));
    if (j >= f.size() || f[j] != '(' || (name != "LET" && name != "LAMBDA")) {
      i = j - 1;
      continue;
    }
    // the call's top-level arguments
    std::vector<std::string> args;
    std::string cur;
    int depth = 0;
    size_t k = j + 1;
    for (; k < f.size(); ++k) {
      const char ch = f[k];
      if (ch == '"') {
        const size_t e = f.find('"', k + 1);
        cur.append(f, k, (e == std::string::npos ? f.size() : e + 1) - k);
        k = e == std::string::npos ? f.size() : e;
        continue;
      }
      if (ch == '(' || ch == '{') ++depth;
      if ((ch == ')' || ch == '}') && depth-- == 0) break;
      if (ch == ',' && depth == 0) {
        args.push_back(cur);
        cur.clear();
        continue;
      }
      cur += ch;
    }
    args.push_back(cur);
    auto add = [&](std::string a) {
      while (!a.empty() && a.front() == ' ') a.erase(a.begin());
      while (!a.empty() && a.back() == ' ') a.pop_back();
      if (!a.empty() && a.front() == '[' && a.back() == ']') a = a.substr(1, a.size() - 2);  // an optional parameter
      if (a.empty() || !(std::isalpha(static_cast<unsigned char>(a[0])) || a[0] == '_')) return;
      for (char ch : a) {
        if (!(std::isalnum(static_cast<unsigned char>(ch)) || ch == '_' || ch == '.')) return;
      }
      out.insert(upper(a));
    };
    if (name == "LET") {
      for (size_t a = 0; a + 1 < args.size(); a += 2) add(args[a]);
    } else {
      for (size_t a = 0; a + 1 < args.size(); ++a) add(args[a]);
    }
    i = j;
  }
  return out;
}

// add / remove Excel's function prefixes outside string literals; LET / LAMBDA parameters get _xlpm., a spill
// reference A1# is written _xlfn.ANCHORARRAY(A1), and a reference to a deleted sheet (#REF!A1) is #REF! (Excel
// refused to open files written otherwise)
std::string AddPrefixes(const std::string& f) {
  const std::set<std::string> params = LambdaParams(f);
  std::string out;
  size_t i = 0;
  while (i < f.size()) {
    if (f[i] == '#' && f.compare(i, 5, "#REF!") == 0) {
      // the cells after it (#REF!A1, #REF!$A$1:$B$2) go, a range operator after a bare #REF! stays: #REF!:#REF! lost
      // its colon and the file held SUM(#REF!#REF!), which doesn't read back (doc_fuzz --xlsx --more seed 24007573843)
      out += "#REF!";
      i += 5;
      auto cell_part = [&](size_t k) {
        while (k < f.size() && (std::isalnum(static_cast<unsigned char>(f[k])) || f[k] == '$')) ++k;
        return k;
      };
      if (const size_t e = cell_part(i); e > i) {
        i = e;
        if (i < f.size() && f[i] == ':' && cell_part(i + 1) > i + 1) i = cell_part(i + 1);
      }
      continue;
    }
    if (f[i] == '#' && !out.empty() && (std::isalnum(static_cast<unsigned char>(out.back())) || out.back() == '$')) {
      // A1# / Sheet1!A1# / 'My Sheet'!A1#: the reference before the # goes inside ANCHORARRAY
      size_t b = out.size();
      while (b > 0 && (std::isalnum(static_cast<unsigned char>(out[b - 1])) || out[b - 1] == '$')) --b;
      if (b > 0 && out[b - 1] == '!') {
        --b;
        if (b > 0 && out[b - 1] == '\'') {
          size_t q = b - 1;
          while (q > 0) {
            --q;
            if (out[q] == '\'' && (q == 0 || out[q - 1] != '\'')) break;
          }
          b = q;
        } else {
          while (b > 0 && (std::isalnum(static_cast<unsigned char>(out[b - 1])) || out[b - 1] == '_' || out[b - 1] == '.')) --b;
        }
      }
      const std::string ref = out.substr(b);
      out.resize(b);
      out += "_xlfn.ANCHORARRAY(" + ref + ")";
      ++i;
      continue;
    }
    if (f[i] == '"') {
      const size_t e = f.find('"', i + 1);
      const size_t end = e == std::string::npos ? f.size() : e + 1;
      out.append(f, i, end - i);
      i = end;
      continue;
    }
    if (std::isalpha(static_cast<unsigned char>(f[i])) || f[i] == '_') {
      size_t j = i;
      while (j < f.size() && (std::isalnum(static_cast<unsigned char>(f[j])) || f[j] == '_' || f[j] == '.')) ++j;
      std::string name = f.substr(i, j - i);
      const bool call = j < f.size() && f[j] == '(';
      const bool qualified = i > 0 && (f[i - 1] == '!' || f[i - 1] == '.');
      std::string up = name;
      for (char& ch : up) ch = static_cast<char>(std::toupper(static_cast<unsigned char>(ch)));
      const bool sheet_name = j < f.size() && f[j] == '!';
      if (!qualified && !sheet_name && params.count(up)) {
        name = "_xlpm." + name;
      } else if (call && !qualified) {
        if (FutureFunctions().count(up)) name = (XlwsFunction(up) ? "_xlfn._xlws." : "_xlfn.") + name;
      }
      out += name;
      i = j;
      continue;
    }
    out.push_back(f[i++]);
  }
  return out;
}

// A formula as an Excel workbook holds it; "" when Excel has no form for it, and the cell's value goes alone. Excel's
// reader calls the whole workbook damaged for one formula past its limits (measured in Excel 16, one formula a
// workbook): a text of more than 255 characters (a script in =PY("..."), a long address in HYPERLINK), which is
// written ("..."&"..."); a function more than 64 deep; a name of more than 255 characters; an error value the file
// format doesn't have (#SPILL!, #CALC!, #BLOCKED!, #CONNECT!, #PYTHON!), which is #VALUE! as such a cell's value is;
// and a link to a workbook by its number ([1]Sheet1!A1, as an Excel file writes them: a copy has no list of them).
std::string ExcelFormula(const std::string& f) {
  const auto units_of = [](unsigned char lead) { return lead >= 0xF0 ? 2 : 1; };  // UTF-16 units: what Excel counts
  const auto bytes_of = [](unsigned char lead) -> size_t { return lead >= 0xF0 ? 4 : lead >= 0xE0 ? 3 : lead >= 0xC0 ? 2 : 1; };
  const auto name_char = [](char c) { return std::isalnum(static_cast<unsigned char>(c)) || c == '_' || c == '.' || static_cast<unsigned char>(c) >= 0x80; };
  const auto by_number = [&](size_t at, size_t end) {  // [12] at `at`
    size_t d = at + 1;
    while (d < end && std::isdigit(static_cast<unsigned char>(f[d]))) ++d;
    return at < end && f[at] == '[' && d > at + 1 && d < end && f[d] == ']';
  };
  std::string out;
  out.reserve(f.size() + 16);
  std::vector<char> parens;  // 1: a function's
  int depth = 0, braces = 0;
  size_t i = 0;
  while (i < f.size()) {
    const char ch = f[i];
    if (ch == '"') {
      size_t e = i + 1;  // the closing quote ("" inside is one quote)
      while (e < f.size() && !(f[e] == '"' && (e + 1 >= f.size() || f[e + 1] != '"'))) e += f[e] == '"' ? 2 : 1;
      e = std::min(e, f.size());
      const std::string_view body(f.data() + i + 1, e - i - 1);
      i = std::min(e + 1, f.size());
      int units = 0;
      for (size_t k = 0; k < body.size();) {
        const size_t len = body[k] == '"' ? 2 : bytes_of(static_cast<unsigned char>(body[k]));
        units += body[k] == '"' ? 1 : units_of(static_cast<unsigned char>(body[k]));
        k += len;
      }
      if (units <= 255) {
        out += '"';
        out += body;
        out += '"';
        continue;
      }
      if (braces > 0) return {};  // (an array constant holds no expression)
      out += '(';
      for (size_t k = 0; k < body.size();) {
        size_t n = 0;
        for (int piece = 0; k + n < body.size();) {
          const unsigned char lead = static_cast<unsigned char>(body[k + n]);
          const int u = lead == '"' ? 1 : units_of(lead);
          if (piece + u > 250) break;
          n += lead == '"' ? 2 : bytes_of(lead);
          piece += u;
        }
        n = std::min(n, body.size() - k);
        if (n == 0) return {};
        if (k > 0) out += '&';
        out += '"';
        out += body.substr(k, n);
        out += '"';
        k += n;
      }
      out += ')';
      continue;
    }
    if (ch == '\'') {  // a sheet's name between quotes, as it is
      size_t e = i + 1;
      while (e < f.size() && !(f[e] == '\'' && (e + 1 >= f.size() || f[e + 1] != '\''))) e += f[e] == '\'' ? 2 : 1;
      const size_t end = std::min(e + 1, f.size());
      if (by_number(i + 1, end)) return {};
      out.append(f, i, end - i);
      i = end;
      continue;
    }
    if (ch == '[' && (out.empty() || !name_char(out.back())) && by_number(i, f.size())) return {};  // (not a table's column 1)
    if (ch == '#') {
      bool newer = false;
      for (const char* e : {"#SPILL!", "#CALC!", "#BLOCKED!", "#CONNECT!", "#PYTHON!"}) {
        const size_t len = std::strlen(e);
        if (f.compare(i, len, e) == 0) {
          out += "#VALUE!";
          i += len;
          newer = true;
          break;
        }
      }
      if (newer) continue;
    }
    if (std::isalpha(static_cast<unsigned char>(ch)) || ch == '_' || ch == '\\' || static_cast<unsigned char>(ch) >= 0x80) {
      size_t j = i + 1;
      while (j < f.size() && name_char(f[j])) ++j;
      if (j - i > 255) {
        int units = 0;
        for (size_t k = i; k < j; k += bytes_of(static_cast<unsigned char>(f[k]))) units += units_of(static_cast<unsigned char>(f[k]));
        if (units > 255) return {};
      }
      out.append(f, i, j - i);
      i = j;
      if (i < f.size() && f[i] == '(') {
        if (++depth > 64) return {};
        parens.push_back(1);
        out += '(';
        ++i;
      }
      continue;
    }
    if (ch == '(') parens.push_back(0);
    if (ch == ')' && !parens.empty()) {
      depth -= parens.back();
      parens.pop_back();
    }
    if (ch == '{') ++braces;
    if (ch == '}' && braces > 0) --braces;
    out += ch;
    ++i;
  }
  return AddPrefixes(out);
}

// A formula of an .xlsx file that isn't written as an array formula means one value. Where a single value is expected
// and a reference of several cells stands, Excel takes the cell in the formula's own row or column (implicit
// intersection: it shows an @ there), and the first value of an array. The parser here reads the same text as an array
// formula: =VLOOKUP(A:A,...), =A:A&B:B and =Qty*Price with names of columns, which older workbooks are full of,
// spilled or were #VALUE!. This puts the @ where Excel does (measured in Excel 16 over 88 kinds of formula, written
// plain): before a reference, a name or an array of several cells that is an operand or an argument that takes one
// value; and before a function that may give several cells (INDEX with a 0, OFFSET with a size, INDIRECT, the array
// functions, IF or CHOOSE with a range to give), and in an expression given to a function of numbers (SUM, MAX, AND).
// What stands in an argument that takes a range or an array is as it was: SUMPRODUCT(A1:A3*B1:B3), INDEX((A:A=1)*(B:B=2),0).
class OneValue {
 public:
  OneValue(const engine::Document& doc, uint32_t sheet) : doc_(doc), sheet_(sheet) {}

  // the formula with its @; "" when it needs none
  std::string Of(const std::string& text, core::CellPos at) {
    formula::ParseResult pr = formula::Parse(text, at, &doc_);
    if (!pr.ok) return {};
    changed_ = false;
    Walk(&pr.root, kValue);
    return changed_ ? formula::ToA1(pr.root, at, &doc_) : std::string();
  }
  // the same of a tree, for a formula many cells share
  bool In(formula::Node* root) {
    changed_ = false;
    Walk(root, kValue);
    return changed_;
  }

 private:
  using Node = formula::Node;
  using NK = formula::NK;
  enum Where { kValue, kPassed, kArray };  // one value is expected / what a function hands on / as it is

  bool NameOfMany(const std::string& name) {
    auto it = names_.find(name);
    if (it != names_.end()) return it->second;
    bool many = false;
    if (const model::NameDef* def = doc_.FindName(name, sheet_)) {
      std::string_view refers = def->refers_to;
      if (!refers.empty() && refers[0] == '=') refers.remove_prefix(1);
      const formula::ParseResult pr = formula::Parse(refers, core::CellPos{0, 0}, &doc_);
      const Node* n = &pr.root;
      while (pr.ok && n->kind == NK::Paren && n->kids.size() == 1) n = &n->kids[0];
      many = pr.ok && !(n->kind == NK::Num || n->kind == NK::Str || n->kind == NK::Bool || n->kind == NK::Err ||
                        (n->kind == NK::Func && n->str == "LAMBDA") || (n->kind == NK::Ref && !n->ref.is_range && !n->ref.spill));
    }
    names_.emplace(name, many);
    return many;
  }

  void At(Node* n, bool paren) {
    Node inner = std::move(*n);
    Node at;
    at.kind = NK::Unary;
    at.op = '@';
    if (paren) {
      Node p;
      p.kind = NK::Paren;
      p.kids.push_back(std::move(inner));
      at.kids.push_back(std::move(p));
    } else {
      at.kids.push_back(std::move(inner));
    }
    *n = std::move(at);
    changed_ = true;
  }

  static bool ManyCells(const Node& n) {
    return n.kind == NK::Ref && (n.ref.is_range || n.ref.spill) && !n.ref.bad && n.ref.sheet2 == -1;
  }
  static bool Zero(const Node& n) { return n.kind == NK::Missing || (n.kind == NK::Num && n.num == 0); }

  // a function that may give several cells, whatever its arguments hold
  bool GivesMany(const Node& n) {
    static const std::set<std::string> kAlways = {"INDIRECT", "TRANSPOSE", "MMULT", "MINVERSE", "MUNIT", "FREQUENCY", "LINEST", "LOGEST", "TREND", "GROWTH",
                                                  "MODE.MULT", "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "RANDARRAY", "TEXTSPLIT", "VSTACK", "HSTACK",
                                                  "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "EXPAND"};
    if (kAlways.count(n.str)) return true;
    if (n.str == "INDEX") return (n.kids.size() >= 2 && Zero(n.kids[1])) || (n.kids.size() >= 3 && Zero(n.kids[2]));
    if (n.str == "OFFSET") return n.kids.size() >= 4 || (!n.kids.empty() && ManyCells(n.kids[0]));
    if (n.str == "ROW" || n.str == "COLUMN") return !n.kids.empty() && (ManyCells(n.kids[0]) || (n.kids[0].kind == NK::Name && NameOfMany(n.kids[0].str)));
    return false;
  }

  // whether the node may give several cells to what holds it
  bool Walk(Node* n, Where where) {
    switch (n->kind) {
      case NK::Ref:
      case NK::Name:
      case NK::Array: {
        const bool many = n->kind == NK::Ref ? ManyCells(*n) : n->kind == NK::Name ? NameOfMany(n->str) : n->rows * n->cols > 1;
        if (many && where == kValue && !(n->kind == NK::Array && in_numbers_ > 0)) {
          At(n, false);
          return false;
        }
        return many;
      }
      case NK::Paren: return !n->kids.empty() && Walk(&n->kids[0], where);
      case NK::Unary:
      case NK::Percent:
        if (n->kind == NK::Unary && n->op == '@') return false;
        if (where != kArray && !n->kids.empty()) Walk(&n->kids[0], kValue);
        return false;
      case NK::Binary:
        if (n->kids.size() != 2) return false;
        if (n->op == ':' || n->op == ',' || n->op == ' ') {  // a reference made of references
          if (where == kValue) At(n, true);
          return where != kValue;
        }
        if (where != kArray) {
          Walk(&n->kids[0], kValue);
          Walk(&n->kids[1], kValue);
        }
        return false;
      case NK::Func: {
        if (where == kArray || n->func_id < 0) return false;
        const formula::FuncInfo& fi = formula::GetFunction(n->func_id);
        // the functions of numbers (number1, number2...), and SMALL, LARGE and MATCH for their lists: a reference
        // given to one is the reference, and in an expression each reference is read for one value (SUM(A1:A3*B1:B3)
        // is SUM(@A1:A3*@B1:B3)); an array constant there stays an array (SUM({1,2,3}*A1:A3) is SUM({1,2,3}*@A1:A3))
        static const std::set<std::string> kNumbers = {"SUM", "AVERAGE", "AVERAGEA", "COUNT", "COUNTA", "MAX", "MAXA", "MIN", "MINA", "PRODUCT", "STDEV", "STDEV.S",
                                                       "STDEV.P", "STDEVP", "STDEVA", "STDEVPA", "VAR", "VAR.S", "VAR.P", "VARP", "VARA", "VARPA", "AND", "OR", "XOR",
                                                       "SUMSQ", "AVEDEV", "DEVSQ", "GEOMEAN", "HARMEAN", "KURT", "SKEW", "MEDIAN", "GCD", "LCM", "MULTINOMIAL"};
        const bool numbers = kNumbers.count(n->str) != 0;
        bool many = false;
        for (size_t i = 0; i < n->kids.size(); ++i) {
          if (((fi.lift >> std::min<size_t>(i, 31)) & 1) || n->str == "TRANSPOSE") {
            Walk(&n->kids[i], kValue);
          } else if (fi.lift_rest) {
            many = Walk(&n->kids[i], kPassed) || many;
          } else if (numbers || (i == 0 && (n->str == "SMALL" || n->str == "LARGE")) || (i == 1 && n->str == "MATCH")) {
            ++in_numbers_;
            Walk(&n->kids[i], kPassed);
            --in_numbers_;
          }
          // (any other argument takes a range or an array)
        }
        many = many || GivesMany(*n);
        if (many && where == kValue) {
          At(n, false);
          return false;
        }
        return many;
      }
      default: return false;
    }
  }

  const engine::Document& doc_;
  uint32_t sheet_;
  std::map<std::string, bool> names_;
  bool changed_ = false;
  int in_numbers_ = 0;  // inside an argument of a function of numbers
};

// The serial of an ISO 8601 date, time or both, which a cell of type "d" holds (2026-12-25T09:30:00.000: Excel writes
// every date of a Strict Open XML workbook that way, and so do programs that write dates as text): the days since
// 1899-12-30 and the time as a part of a day. Read as a number, such a cell was its year: 2026.
bool IsoSerial(std::string_view s, double* serial) {
  const auto number = [&](size_t at, size_t n, int* out) {
    if (at + n > s.size()) return false;
    int v = 0;
    for (size_t k = at; k < at + n; ++k) {
      if (s[k] < '0' || s[k] > '9') return false;
      v = v * 10 + (s[k] - '0');
    }
    *out = v;
    return true;
  };
  const auto days = [](int y, int m, int d) {  // from 1970-01-01, in the calendar ISO 8601 uses
    y -= m <= 2;
    const int era = (y >= 0 ? y : y - 399) / 400;
    const int yoe = y - era * 400;
    const int doy = (153 * (m + (m > 2 ? -3 : 9)) + 2) / 5 + d - 1;
    return int64_t{era} * 146097 + (yoe * 365 + yoe / 4 - yoe / 100 + doy) - 719468;
  };
  size_t i = 0;
  double day = 0, part = 0;
  bool any = false;
  int y = 0, m = 0, d = 0;
  if (s.size() >= 10 && s[4] == '-' && s[7] == '-' && number(0, 4, &y) && number(5, 2, &m) && number(8, 2, &d)) {
    if (m < 1 || m > 12 || d < 1 || d > 31) return false;
    day = static_cast<double>(days(y, m, d) - days(1899, 12, 30));
    any = true;
    i = 10;
    if (i < s.size() && (s[i] == 'T' || s[i] == 't' || s[i] == ' ')) ++i;
  }
  int hh = 0, mm = 0, ss = 0;
  if (i + 5 <= s.size() && s[i + 2] == ':' && number(i, 2, &hh) && number(i + 3, 2, &mm)) {
    i += 5;
    double seconds = 0;
    if (i + 3 <= s.size() && s[i] == ':' && number(i + 1, 2, &ss)) {
      i += 3;
      seconds = ss;
      if (i < s.size() && s[i] == '.') {
        double place = 0.1;
        for (++i; i < s.size() && s[i] >= '0' && s[i] <= '9'; ++i, place /= 10) seconds += (s[i] - '0') * place;
      }
    }
    if (hh > 24 || mm > 59 || seconds >= 61) return false;
    part = (hh * 3600.0 + mm * 60.0 + seconds) / 86400.0;
    any = true;
  }
  // (a zone after it, Z or +08:00, is left as it is: the time is the one written)
  if (i < s.size() && s[i] != 'Z' && s[i] != 'z' && s[i] != '+' && s[i] != '-') return false;
  if (any) *serial = day + part;
  return any;
}

// A formula that reads another workbook: [1]Sheet1!A1 (as Excel writes a link: by its number in the file's list of
// them), [1]!Name, '[Book2.xlsx]Sheet 1'!A1, 'C:\dir\[Book2.xlsx]Sheet1'!A1, or one of `names` (the names that do).
// What the other workbook held isn't read from an .xlsx file, so such a formula calculated as if its cells were
// empty: =[1]Sheet1!A1+4 showed 4 where the file, and Excel, had 5.
bool ReadsOtherWorkbook(std::string_view f, const std::set<std::string>& names) {
  const auto name_char = [](char c) {
    return std::isalnum(static_cast<unsigned char>(c)) || c == '_' || c == '.' || c == '\\' || static_cast<unsigned char>(c) >= 0x80;
  };
  for (size_t i = 0; i < f.size();) {
    const char ch = f[i];
    if (ch == '"' || ch == '\'') {  // a text, or a sheet's name between quotes: to its closing quote (doubled inside)
      size_t e = i + 1;
      while (e < f.size() && !(f[e] == ch && (e + 1 >= f.size() || f[e + 1] != ch))) e += f[e] == ch ? 2 : 1;
      if (ch == '\'' && e + 1 < f.size() && f[e + 1] == '!' && f.substr(i, e - i).find('[') != std::string_view::npos) return true;
      i = e + 1;
      continue;
    }
    if (ch == '[') {
      const size_t close = f.find(']', i);
      if (close == std::string_view::npos) return false;
      size_t e = close + 1;
      while (e < f.size() && name_char(f[e])) ++e;
      // (a table's column, Table1[Qty] or [@Qty], has no sheet after it)
      if ((i == 0 || !(name_char(f[i - 1]) || f[i - 1] == ']')) && e < f.size() && f[e] == '!') return true;
      i = close + 1;
      continue;
    }
    if (std::isalpha(static_cast<unsigned char>(ch)) || ch == '_' || ch == '\\' || static_cast<unsigned char>(ch) >= 0x80) {
      size_t j = i + 1;
      while (j < f.size() && name_char(f[j])) ++j;
      if (!names.empty() && (j >= f.size() || (f[j] != '(' && f[j] != '!'))) {
        std::string up(f.substr(i, j - i));
        for (char& c : up) c = static_cast<char>(std::toupper(static_cast<unsigned char>(c)));
        if (names.count(up)) return true;
      }
      i = j;
      continue;
    }
    ++i;
  }
  return false;
}

std::string StripPrefixes(std::string f) {
  // Excel's _xlfn.ANCHORARRAY(A1) is the spill reference A1#, and _xlfn.SINGLE(x) the implicit intersection @x
  for (const char* fn : {"_xlfn.ANCHORARRAY(", "_xlfn.SINGLE("}) {
    const size_t len = std::strlen(fn);
    for (size_t at = f.find(fn); at != std::string::npos; at = f.find(fn, at)) {
      int depth = 0;
      size_t e = at + len;
      for (; e < f.size(); ++e) {
        if (f[e] == '"') {
          const size_t q = f.find('"', e + 1);
          e = q == std::string::npos ? f.size() - 1 : q;
          continue;
        }
        if (f[e] == '(') ++depth;
        if (f[e] == ')' && depth-- == 0) break;
      }
      if (e >= f.size()) break;
      const std::string inner = f.substr(at + len, e - at - len);
      const std::string repl = fn[6] == 'A' ? inner + "#" : "@" + inner;
      f.replace(at, e + 1 - at, repl);
      at += repl.size();
    }
  }
  for (const char* p : {"_xlfn._xlws.", "_xlfn.", "_xlws.", "_xlpm."}) {
    for (size_t at = f.find(p); at != std::string::npos; at = f.find(p, at)) f.erase(at, std::strlen(p));
  }
  return f;
}

std::string Join(const std::string& dir, const std::string& target) {
  if (!target.empty() && target[0] == '/') return target.substr(1);
  std::filesystem::path p = std::filesystem::path(dir) / target;
  return p.lexically_normal().generic_string();
}

// ---------------------------------------------------------------------------
// tables
// ---------------------------------------------------------------------------

// a column's name as its header shows it: a line break in one is _x000a_ in the table's part
std::string ColumnName(std::string_view v) {
  std::string o;
  for (size_t i = 0; i < v.size(); ++i) {
    unsigned code = 0;
    if (v[i] == '_' && i + 6 < v.size() && v[i + 1] == 'x' && v[i + 6] == '_' &&
        std::from_chars(v.data() + i + 2, v.data() + i + 6, code, 16).ptr == v.data() + i + 6 && code > 0 && code < 0x80) {
      o += static_cast<char>(code);
      i += 6;
    } else {
      o += v[i];
    }
  }
  return o;
}

bool ReadTable(const pugi::xml_node& n, model::Table* t) {
  t->name = n.attribute("displayName").value();
  if (t->name.empty() || !ParseRange(n.attribute("ref").value(), &t->range)) return false;
  t->header = n.attribute("headerRowCount").as_int(1) != 0;
  t->totals = n.attribute("totalsRowCount").as_int(0) != 0;
  for (const auto& c : n.child("tableColumns").children("tableColumn")) {
    model::TableColumn col;
    col.name = ColumnName(c.attribute("name").value());
    col.totals_label = c.attribute("totalsRowLabel").value();
    static const std::map<std::string, int> kTotals = {{"average", 101}, {"countNums", 102}, {"count", 103}, {"max", 104},
                                                       {"min", 105},     {"stdDev", 107},    {"sum", 109},   {"var", 110}};
    if (auto it = kTotals.find(c.attribute("totalsRowFunction").value()); it != kTotals.end()) col.totals_func = it->second;
    if (col.name.empty()) return false;
    t->columns.push_back(std::move(col));
  }
  const auto look = n.child("tableStyleInfo");
  t->style = look.attribute("name").value();
  t->banded_rows = look.attribute("showRowStripes").as_bool();
  t->banded_cols = look.attribute("showColumnStripes").as_bool();
  t->first_col = look.attribute("showFirstColumn").as_bool();
  t->last_col = look.attribute("showLastColumn").as_bool();
  t->filter_button = t->header && n.child("autoFilter");
  return t->columns.size() == t->range.Cols();
}

// A copy holds no tables: what names one is written as the cells it names, as Convert to Range does. Named still, the
// formulas were #REF! when the copy was opened. sheet: the formula's own (UINT32_MAX for a defined name)
void TablesToRanges(const model::Workbook& wb, uint32_t sheet, core::CellPos at, formula::Node* n) {
  const bool bare = n->kind == formula::NK::Name && model::FindTable(wb, n->str) &&
                    std::none_of(wb.names->begin(), wb.names->end(), [&](const model::NameDef& d) { return d.name == n->str; });
  if (n->kind != formula::NK::StructRef && !bare) {
    for (auto& k : n->kids) TablesToRanges(wb, sheet, at, &k);
    return;
  }
  const uint8_t items = bare ? uint8_t{0} : static_cast<uint8_t>(n->op);
  auto column = [&](size_t i) { return !bare && i < n->kids.size() ? n->kids[i].str : std::string(); };
  uint32_t ts = sheet;
  core::Rect r;
  formula::Node ref;
  if (model::ResolveTableRef(wb, sheet, n->str, items, column(0), column(1), at.row, at.col, &ts, &r) != 0) {
    ref.kind = formula::NK::Err;
    ref.err = core::Err::Ref;
  } else {
    const bool this_row = (items & model::kItemThisRow) != 0;
    ref.kind = formula::NK::Ref;
    ref.ref.sheet = ts == sheet ? -1 : static_cast<int32_t>(ts);
    ref.ref.r0 = this_row ? formula::RefCoord{0, false} : formula::RefCoord{r.r0, true};
    ref.ref.r1 = this_row ? formula::RefCoord{0, false} : formula::RefCoord{r.r1, true};
    ref.ref.c0 = formula::RefCoord{r.c0, true};
    ref.ref.c1 = formula::RefCoord{r.c1, true};
    ref.ref.is_range = !r.IsCell();
  }
  *n = std::move(ref);
}

std::string WithoutTables(const model::Workbook& wb, uint32_t sheet, core::CellPos at, const std::string& text) {
  engine::WorkbookResolver res(wb);
  auto p = formula::Parse(text, at, &res);
  if (!p.ok) return text;
  TablesToRanges(wb, sheet, at, &p.root);
  return formula::ToA1(p.root, at, &res);
}

// ---------------------------------------------------------------------------
// import
// ---------------------------------------------------------------------------
struct ImportStyles {
  std::map<int, std::string> numfmts;
  std::vector<model::Style> fonts, fills, borders;  // partial styles (only their part is set)
  std::vector<model::Style> xfs;
};

void ReadStyles(const pugi::xml_document& doc, model::StyleTable& tbl, ImportStyles* st) {
  const auto ss = doc.child("styleSheet");
  for (const auto& n : ss.child("numFmts").children("numFmt")) st->numfmts[n.attribute("numFmtId").as_int()] = n.attribute("formatCode").value();
  for (const auto& f : ss.child("fonts").children("font")) {
    model::Style s;
    if (const auto n = f.child("name")) s.font_name = tbl.InternString(n.attribute("val").value());
    if (const auto z = f.child("sz")) s.font_size = static_cast<float>(z.attribute("val").as_double(11));
    auto flag = [&](const char* tag) {
      const auto n = f.child(tag);
      return n && n.attribute("val").as_bool(true);
    };
    s.bold = flag("b");
    s.italic = flag("i");
    s.strike = flag("strike");
    if (const auto u = f.child("u")) s.underline = static_cast<model::Underline>(IndexOf(kUnderline, u.attribute("val").as_string("single"), 1));
    if (const auto va = f.child("vertAlign")) {
      const std::string v = va.attribute("val").as_string();
      s.script = v == "superscript" ? 1 : v == "subscript" ? 2 : 0;
    }
    uint32_t c;
    if (ParseColor(f.child("color"), &c)) s.font_color = c;
    st->fonts.push_back(s);
  }
  for (const auto& f : ss.child("fills").children("fill")) {
    model::Style s;
    if (const auto p = f.child("patternFill")) {
      const std::string type = p.attribute("patternType").as_string("none");
      uint32_t fg = 0, bg = 0;
      const bool has_fg = ParseColor(p.child("fgColor"), &fg), has_bg = ParseColor(p.child("bgColor"), &bg);
      if (type == "solid") {
        if (has_fg) s.fill_color = fg;
      } else if (type != "none") {
        s.pattern = static_cast<model::FillPattern>(IndexOf(kPatterns, type, 0));
        s.pattern_color = has_fg ? fg : model::kColorAuto;
        s.fill_color = has_bg ? bg : model::Rgb(255, 255, 255);
      }
    } else if (const auto g = f.child("gradientFill")) {
      std::vector<uint32_t> stops;
      for (const auto& stop : g.children("stop")) {
        uint32_t c;
        if (ParseColor(stop.child("color"), &c)) stops.push_back(c);
      }
      if (stops.size() >= 2) {
        s.gradient = std::string(g.attribute("type").as_string("linear")) == "path" ? model::FillGradient::FromCenter : model::FillGradient::Linear;
        s.gradient_angle = static_cast<int16_t>(g.attribute("degree").as_int(0));
        if (s.gradient == model::FillGradient::FromCenter) {
          // a corner: left = right and top = bottom, each 0 or 1
          const double l = g.attribute("left").as_double(0), t = g.attribute("top").as_double(0);
          if ((l == 0 || l == 1) && (t == 0 || t == 1) && l == g.attribute("right").as_double(0) && t == g.attribute("bottom").as_double(0)) {
            s.gradient = model::FillGradient::FromCorner;
            s.gradient_angle = static_cast<int16_t>((l == 1 ? 1 : 0) + (t == 1 ? 2 : 0));
          }
        }
        s.fill_color = stops.front();
        s.gradient_color2 = stops.back();
      }
    }
    st->fills.push_back(s);
  }
  for (const auto& b : ss.child("borders").children("border")) {
    model::Style s;
    auto side = [&](const char* tag, int edge) {
      const auto n = b.child(tag);
      if (!n) return;
      const int ls = IndexOf(kBorders, n.attribute("style").as_string("none"), 0);
      if (ls == 0) return;
      s.border[edge].style = static_cast<model::LineStyle>(ls);
      uint32_t c;
      if (ParseColor(n.child("color"), &c)) s.border[edge].color = c;
    };
    side("left", model::kLeft);
    side("start", model::kLeft);
    side("top", model::kTop);
    side("right", model::kRight);
    side("end", model::kRight);
    side("bottom", model::kBottom);
    if (b.attribute("diagonalDown").as_bool()) side("diagonal", model::kDiagDown);
    if (b.attribute("diagonalUp").as_bool()) side("diagonal", model::kDiagUp);
    st->borders.push_back(s);
  }
  for (const auto& x : ss.child("cellXfs").children("xf")) {
    model::Style s;
    const size_t fi = x.attribute("fontId").as_uint(), fl = x.attribute("fillId").as_uint(), bi = x.attribute("borderId").as_uint();
    if (fi < st->fonts.size()) {
      const auto& f = st->fonts[fi];
      s.font_name = f.font_name, s.font_size = f.font_size, s.font_color = f.font_color, s.bold = f.bold, s.italic = f.italic, s.strike = f.strike, s.script = f.script,
      s.underline = f.underline;
    }
    if (fl < st->fills.size()) {
      const auto& f = st->fills[fl];
      s.fill_color = f.fill_color, s.pattern = f.pattern, s.pattern_color = f.pattern_color, s.gradient = f.gradient, s.gradient_angle = f.gradient_angle,
      s.gradient_color2 = f.gradient_color2;
    }
    if (bi < st->borders.size()) {
      for (int e = 0; e < model::kEdgeCount; ++e) s.border[e] = st->borders[bi].border[e];
    }
    const int nf = x.attribute("numFmtId").as_int();
    if (nf != 0) {
      auto it = st->numfmts.find(nf);
      const auto& bi2 = BuiltinFormats();
      auto bt = bi2.find(nf);
      const std::string code = it != st->numfmts.end() ? it->second : (bt != bi2.end() ? bt->second : std::string("General"));
      if (code != "General") s.numfmt = tbl.InternString(code);
    }
    if (const auto a = x.child("alignment")) {
      s.halign = static_cast<model::HAlign>(IndexOf(kHAlign, a.attribute("horizontal").as_string("general"), 0));
      s.valign = static_cast<model::VAlign>(IndexOf(kVAlign, a.attribute("vertical").as_string("bottom"), 0));
      s.wrap = a.attribute("wrapText").as_bool();
      s.shrink = a.attribute("shrinkToFit").as_bool();
      s.indent = static_cast<uint8_t>(std::clamp(a.attribute("indent").as_int(), 0, 250));
      const int rot = a.attribute("textRotation").as_int();
      s.rotation = static_cast<int16_t>(rot <= 90 ? rot : (rot <= 180 ? -(rot - 90) : 255));
    }
    if (const auto p = x.child("protection")) {
      s.locked = p.attribute("locked").as_bool(true);
      s.hidden = p.attribute("hidden").as_bool(false);
    }
    st->xfs.push_back(s);
  }
}

// the runs of a rich string (<r><rPr>...</rPr><t>...</t></r>); empty when it has none
model::RichText CellRich(const pugi::xml_node& n) {
  model::RichText rt;
  if (n.child("t")) return rt;
  uint32_t at = 0;
  for (const auto& r : n.children("r")) {
    const std::string t = TextOf(r.child("t").text().get());
    model::RichRun run;
    run.start = at;
    if (const auto pr = r.child("rPr")) {
      auto flag = [&](const char* tag) -> int8_t {
        const auto x = pr.child(tag);
        return x && x.attribute("val").as_bool(true) ? 1 : 0;
      };
      if (const auto f = pr.child("rFont")) run.font = f.attribute("val").value();
      if (const auto z = pr.child("sz")) run.size = static_cast<float>(z.attribute("val").as_double(0));
      run.bold = flag("b");
      run.italic = flag("i");
      run.strike = flag("strike");
      const auto u = pr.child("u");
      run.underline = static_cast<int8_t>(u ? IndexOf(kUnderline, u.attribute("val").as_string("single"), 1) : 0);
      const std::string va = pr.child("vertAlign").attribute("val").as_string();
      run.script = static_cast<int8_t>(va == "superscript" ? 1 : va == "subscript" ? 2 : 0);
      uint32_t c;
      if (ParseColor(pr.child("color"), &c)) run.color = c;
    }
    rt.text += t;
    rt.runs.push_back(std::move(run));
    at += static_cast<uint32_t>(model::CharCount(t));
  }
  if (!model::Normalize(&rt)) rt.runs.clear();
  return rt;
}

std::string CellText(const pugi::xml_node& n) {
  // <t> or rich text runs <r><t>, without phonetic runs
  if (const auto t = n.child("t")) return TextOf(t.text().get());
  std::string s;
  for (const auto& r : n.children("r")) s += TextOf(r.child("t").text().get());
  return s;
}

}  // namespace

// ---------------------------------------------------------------------------
// ZIP (public)
// ---------------------------------------------------------------------------
constexpr uint64_t kMaxZipEntry = uint64_t{1} << 30;  // the largest part of a workbook read (1 GiB)

bool ReadZip(std::string_view b, std::vector<ZipEntry>* out, std::string* error) {
  out->clear();
  if (b.size() < 22) {
    *error = TR("Not a ZIP file");
    return false;
  }
  size_t eocd = std::string_view::npos;
  for (size_t i = b.size() - 22 + 1; i-- > 0 && b.size() - i <= 65557;) {
    if (U32(b, i) == 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd == std::string_view::npos) {
    *error = TR("Not a ZIP file");
    return false;
  }
  const uint32_t count = U16(b, eocd + 10), cd = U32(b, eocd + 16);
  size_t p = cd;
  for (uint32_t k = 0; k < count; ++k) {
    if (p + 46 > b.size() || U32(b, p) != 0x02014b50) {
      *error = TR("The ZIP directory is damaged");
      return false;
    }
    const uint16_t method = U16(b, p + 10);
    const uint64_t csize = U32(b, p + 20), usize = U32(b, p + 24);
    const uint16_t nlen = U16(b, p + 28), xlen = U16(b, p + 30), clen = U16(b, p + 32);
    const uint64_t loff = U32(b, p + 42);
    ZipEntry e;
    e.name = std::string(b.substr(p + 46, nlen));
    p += 46 + nlen + xlen + clen;
    if (loff + 30 > b.size() || U32(b, loff) != 0x04034b50) {
      *error = TR("The ZIP file is damaged");
      return false;
    }
    const size_t data = loff + 30 + U16(b, loff + 26) + U16(b, loff + 28);
    if (data + csize > b.size()) {
      *error = TR("The ZIP file is damaged");
      return false;
    }
    if (usize > kMaxZipEntry) {  // a crafted directory: never allocate what the file claims
      *error = TR("An entry of the ZIP file is too large: ") + e.name;
      return false;
    }
    const std::string_view raw = b.substr(data, static_cast<size_t>(csize));
    if (method == 0) {
      e.data = std::string(raw);
    } else if (method == 8) {
      if (!Inflate(raw, static_cast<size_t>(usize), &e.data)) {
        *error = TR("Couldn't decompress ") + e.name;
        return false;
      }
    } else {
      continue;  // unsupported compression: skip the entry
    }
    out->push_back(std::move(e));
  }
  return true;
}

std::string WriteZip(const std::vector<ZipEntry>& entries, uint64_t most) {
  std::string out, dir;
  for (const auto& e : entries) {
    // a length and a place in the file are 32 bits each (no zip64, which Excel's own files don't use either): a part or
    // a file past them would be written with what is left of its numbers, and nothing could open it
    if (e.data.size() >= most) return {};
    const uint32_t crc = static_cast<uint32_t>(crc32(0, reinterpret_cast<const Bytef*>(e.data.data()), static_cast<uInt>(e.data.size())));
    std::string comp = Deflate(e.data);
    const bool stored = comp.empty() || comp.size() >= e.data.size();
    const std::string& body = stored ? e.data : comp;
    if (uint64_t{out.size()} + body.size() + e.name.size() + 30 >= most) return {};
    const uint32_t off = static_cast<uint32_t>(out.size());
    // local header (UTF-8 names, 1980-01-01 00:00)
    P32(&out, 0x04034b50);
    P16(&out, 20);
    P16(&out, 0x0800);
    P16(&out, stored ? 0 : 8);
    P16(&out, 0);
    P16(&out, 0x21);
    P32(&out, crc);
    P32(&out, static_cast<uint32_t>(body.size()));
    P32(&out, static_cast<uint32_t>(e.data.size()));
    P16(&out, static_cast<uint32_t>(e.name.size()));
    P16(&out, 0);
    out += e.name;
    out += body;
    P32(&dir, 0x02014b50);
    P16(&dir, 20);
    P16(&dir, 20);
    P16(&dir, 0x0800);
    P16(&dir, stored ? 0 : 8);
    P16(&dir, 0);
    P16(&dir, 0x21);
    P32(&dir, crc);
    P32(&dir, static_cast<uint32_t>(body.size()));
    P32(&dir, static_cast<uint32_t>(e.data.size()));
    P16(&dir, static_cast<uint32_t>(e.name.size()));
    P16(&dir, 0);
    P16(&dir, 0);
    P16(&dir, 0);
    P16(&dir, 0);
    P32(&dir, 0);
    P32(&dir, off);
    dir += e.name;
  }
  if (uint64_t{out.size()} + dir.size() + 22 >= most || entries.size() > 0xFFFF) return {};
  const uint32_t cd = static_cast<uint32_t>(out.size());
  out += dir;
  P32(&out, 0x06054b50);
  P16(&out, 0);
  P16(&out, 0);
  P16(&out, static_cast<uint32_t>(entries.size()));
  P16(&out, static_cast<uint32_t>(entries.size()));
  P32(&out, static_cast<uint32_t>(dir.size()));
  P32(&out, cd);
  P16(&out, 0);
  return out;
}

bool IsXlsxPath(const std::wstring& path) {
  std::wstring ext = std::filesystem::path(path).extension().wstring();
  for (auto& ch : ext) ch = static_cast<wchar_t>(std::towlower(ch));
  return ext == L".xlsx" || ext == L".xlsm";
}

// ---------------------------------------------------------------------------
// import
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// What an Excel workbook holds that isn't carried over (XlsxSkipped), counted so the person is told
// ---------------------------------------------------------------------------
namespace {

// a formula read from the file keeps the cell's saved format (none inferred from its references)
constexpr uint8_t kFromFile = engine::kSrcFile;

std::string_view LocalName(const char* name) {
  const std::string_view n(name);
  const size_t colon = n.find(':');
  return colon == std::string_view::npos ? n : n.substr(colon + 1);
}

bool StartsWith(std::string_view s, std::string_view prefix) { return s.substr(0, prefix.size()) == prefix; }
bool EndsWith(std::string_view s, std::string_view suffix) { return s.size() >= suffix.size() && s.substr(s.size() - suffix.size()) == suffix; }

// every element under n in document order, by its local name (without the namespace prefix); mc:Fallback, the copy
// of a Choice kept for older programs, is left out so nothing is counted twice
template <class Fn>
void ForEachElement(const pugi::xml_node& n, const Fn& fn) {
  for (const auto& c : n.children()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view name = LocalName(c.name());
    if (name == "Fallback") continue;
    fn(name, c);
    ForEachElement(c, fn);
  }
}

bool HasElement(const pugi::xml_node& n, std::string_view local) {
  bool found = false;
  ForEachElement(n, [&](std::string_view name, const pugi::xml_node&) { found = found || name == local; });
  return found;
}

int CountElements(const pugi::xml_node& n, std::string_view local) {
  int count = 0;
  ForEachElement(n, [&](std::string_view name, const pugi::xml_node&) { count += name == local; });
  return count;
}

// the workbook's parts YCGrid doesn't read: drawings (charts, pictures, shapes), PivotTables, slicers and timelines,
// comments, controls, macros, links to other workbooks and data connections
void CountSkippedParts(const std::unordered_map<std::string, const std::string*>& files, XlsxSkipped* sk) {
  int legacy_comments = 0, threaded = 0;
  for (const auto& [name, data] : files) {
    const bool xml = EndsWith(name, ".xml");
    pugi::xml_document d;
    auto parsed = [&] {
      if (!d.load_buffer(data->data(), data->size())) return false;
      WithoutPrefixes(d);
      return true;
    };
    if (xml && StartsWith(name, "xl/pivotTables/pivotTable")) {
      ++sk->pivot_tables;
    } else if (xml && StartsWith(name, "xl/tables/table")) {
      ++sk->tables;  // the ones read are taken off
    } else if (xml && (StartsWith(name, "xl/ctrlProps/") || StartsWith(name, "xl/activeX/activeX"))) {
      ++sk->controls;
    } else if (xml && StartsWith(name, "xl/externalLinks/externalLink")) {
      ++sk->external_links;
    } else if (name == "xl/vbaProject.bin") {
      sk->macros = true;
    } else if (xml && StartsWith(name, "xl/slicers/") && parsed()) {
      sk->slicers += CountElements(d, "slicer");
    } else if (xml && StartsWith(name, "xl/timelines/") && parsed()) {
      sk->slicers += CountElements(d, "timeline");
    } else if (xml && StartsWith(name, "xl/comments") && parsed()) {
      legacy_comments += CountElements(d, "comment");
    } else if (xml && StartsWith(name, "xl/threadedComments/") && parsed()) {
      ForEachElement(d, [&](std::string_view n, const pugi::xml_node& e) { threaded += n == "threadedComment" && !e.attribute("parentId"); });
    } else if (name == "xl/connections.xml" && parsed()) {
      sk->queries += CountElements(d, "connection");
    } else if (xml && StartsWith(name, "xl/drawings/drawing") && parsed()) {
      ForEachElement(d, [&](std::string_view n, const pugi::xml_node& e) {
        if (n == "graphicFrame") {
          // a chart, or SmartArt and the like; slicers and timelines are counted from their own parts
          if (HasElement(e, "chart")) ++sk->charts;
          else if (!HasElement(e, "slicer") && !HasElement(e, "timeline")) ++sk->shapes;
        } else if (n == "pic") {
          ++sk->pictures;
        } else if (n == "sp") {
          if (!e.attribute("macro")) ++sk->shapes;  // with a macro attribute it is a form control (counted from its ctrlProps part)
        } else if (n == "cxnSp") {
          ++sk->shapes;
        }
      });
    }
  }
  sk->comments = std::max(legacy_comments, threaded);  // Excel writes a legacy comment beside every threaded one
}

// a worksheet's own parts YCGrid doesn't read: conditional formatting, data validation, hyperlinks, sparklines,
// frozen panes and protection (the cells are read, so sheetData is skipped)
void CountSkippedSheet(const pugi::xml_node& ws, XlsxSkipped* sk) {
  for (const auto& part : ws.children()) {
    if (part.type() != pugi::node_element) continue;
    const std::string_view pn = LocalName(part.name());
    if (pn == "sheetData") continue;
    if (pn == "sheetProtection") ++sk->protected_sheets;
    ForEachElement(part, [&](std::string_view n, const pugi::xml_node& e) {
      if (n == "cfRule") {
        // a rule in the x14 extension is a rule of its own, except a data bar, which Excel also writes as a plain rule
        const bool ext = std::string_view(e.name()).find(':') != std::string_view::npos;
        if (!ext || std::string_view(e.attribute("type").value()) != "dataBar") ++sk->cond_formats;
      } else if (n == "dataValidation") {
        ++sk->validations;
      } else if (n == "hyperlink" && LocalName(e.parent().name()) == "hyperlinks") {
        ++sk->hyperlinks;
      } else if (n == "sparklineGroup") {
        ++sk->sparklines;
      } else if (n == "pane" && StartsWith(e.attribute("state").value(), "frozen")) {
        ++sk->frozen_sheets;
      }
    });
  }
}

}  // namespace

bool XlsxSkipped::Any() const {
  return charts || pictures || shapes || controls || pivot_tables || slicers || tables || cond_formats || validations || comments ||
         hyperlinks || sparklines || frozen_sheets || protected_sheets || external_links || queries || panels || own_formats || macros;
}

std::vector<std::string> XlsxSkipped::Lines() const {
  std::vector<std::string> out;
  auto add = [&](int n, const char* label) {
    if (n > 0) out.push_back(std::string(label) + ": " + std::to_string(n));
  };
  add(charts, TR("Charts"));
  add(pictures, TR("Pictures"));
  add(shapes, TR("Shapes and text boxes"));
  add(controls, TR("Form controls"));
  add(pivot_tables, TR("PivotTables"));
  add(slicers, TR("Slicers and timelines"));
  add(tables, TR("Tables"));
  add(cond_formats, TR("Conditional formatting rules"));
  add(validations, TR("Data validation rules"));
  add(comments, TR("Comments and notes"));
  add(hyperlinks, TR("Hyperlinks"));
  add(sparklines, TR("Sparkline groups"));
  add(frozen_sheets, TR("Sheets with frozen panes"));
  add(protected_sheets, TR("Protected sheets"));
  add(external_links, TR("Links to other workbooks"));
  add(queries, TR("Data connections and queries"));
  add(panels, TR("YCGrid panels"));
  add(own_formats, TR("Number formats Excel has no form for (timestamps, multipliers)"));
  if (macros) out.push_back(TR("Excel macros (YCGrid runs Python instead)"));
  return out;
}

XlsxSkipped XlsxExportSkipped(const model::Workbook& wb) {
  XlsxSkipped k;
  auto n = [](size_t v) { return static_cast<int>(v); };
  for (const auto& sh : wb.sheets) {
    k.charts += n(sh->charts->size());
    for (const model::ShapeObj& s : *sh->shapes) ++(s.kind == model::ShapeKind::Picture ? k.pictures : k.shapes);
    k.controls += n(sh->controls->size());
    k.pivot_tables += n(sh->pivots->size());
    k.slicers += n(sh->slicers->size());
    k.tables += n(sh->tables->size());
    k.cond_formats += n(sh->cond_formats->size());
    k.validations += n(sh->validations->size());
    k.comments += n(sh->notes->size());
    k.hyperlinks += n(sh->links->size());
    k.sparklines += n(sh->sparklines->size());
    if (sh->view.freeze_row || sh->view.freeze_col) ++k.frozen_sheets;
    if (sh->protection->on) ++k.protected_sheets;
  }
  k.external_links = n(wb.external_links->size());
  k.panels = n(wb.panels->size());
  // (the codes of the styles the workbook holds: a cell's format is one of them)
  std::set<std::string> own;
  for (uint32_t i = 0; i < wb.styles->size(); ++i) {
    const std::string& code = wb.styles->NumberFormat(wb.styles->Get(i));
    if (formula::ExcelFormatCode(code).less) own.insert(code);
  }
  k.own_formats = n(own.size());
  return k;
}

bool ImportXlsxBytes(std::string_view bytes, model::Workbook* wb, std::string* error, std::vector<std::string>* warnings,
                     XlsxSkipped* skipped) {
  std::vector<ZipEntry> entries;
  if (!ReadZip(bytes, &entries, error)) return false;
  std::unordered_map<std::string, const std::string*> files;
  for (const auto& e : entries) files[e.name] = &e.data;
  auto load = [&](const std::string& name, pugi::xml_document* doc) {
    auto it = files.find(name);
    if (it == files.end() || !doc->load_buffer(it->second->data(), it->second->size(), pugi::parse_default | pugi::parse_ws_pcdata_single)) return false;
    WithoutPrefixes(*doc);
    return true;
  };
  XlsxSkipped sk;
  CountSkippedParts(files, &sk);
  pugi::xml_document wbx, rels;
  if (!load("xl/workbook.xml", &wbx)) {
    *error = TR("This isn't an Excel workbook (xl/workbook.xml is missing).");
    return false;
  }
  std::map<std::string, std::string> rel_target;
  std::string sst_path = "xl/sharedStrings.xml", styles_path = "xl/styles.xml", theme_path = "xl/theme/theme1.xml";
  if (load("xl/_rels/workbook.xml.rels", &rels)) {
    for (const auto& r : rels.child("Relationships").children("Relationship")) {
      const std::string target = Join("xl", r.attribute("Target").value()), type = r.attribute("Type").value();
      rel_target[r.attribute("Id").value()] = target;
      if (type.find("/sharedStrings") != std::string::npos) sst_path = target;
      if (type.find("/styles") != std::string::npos) styles_path = target;
      if (type.find("/theme") != std::string::npos) theme_path = target;
    }
  }
  // the workbook's theme: its 12 colors and heading / body fonts
  model::Theme theme = model::DefaultTheme();
  bool has_theme = false;
  if (pugi::xml_document d; load(theme_path, &d)) {
    const auto elems = d.child("a:theme").child("a:themeElements");
    const auto scheme = elems.child("a:clrScheme");
    const char* tags[] = {"a:dk1", "a:lt1", "a:dk2", "a:lt2", "a:accent1", "a:accent2", "a:accent3", "a:accent4", "a:accent5", "a:accent6", "a:hlink", "a:folHlink"};
    for (int i = 0; i < model::kThemeColors; ++i) {
      const auto c = scheme.child(tags[i]);
      const char* v = c.child("a:srgbClr") ? c.child("a:srgbClr").attribute("val").value() : c.child("a:sysClr").attribute("lastClr").value();
      if (v && *v) {
        theme.colors[static_cast<size_t>(i)] = static_cast<uint32_t>(std::strtoul(v, nullptr, 16)) & 0xFFFFFF;
        has_theme = true;
      }
    }
    if (const char* nm = scheme.attribute("name").value(); *nm) theme.colors_name = nm;
    const auto fonts = elems.child("a:fontScheme");
    if (const char* f = fonts.child("a:majorFont").child("a:latin").attribute("typeface").value(); *f) theme.major_font = f;
    if (const char* f = fonts.child("a:minorFont").child("a:latin").attribute("typeface").value(); *f) theme.minor_font = f;
    if (const char* nm = fonts.attribute("name").value(); *nm) theme.fonts_name = nm;
    if (const char* nm = d.child("a:theme").attribute("name").value(); *nm) theme.name = nm;
  }
  // shared strings
  std::vector<std::string> sst;
  std::vector<model::RichText> sst_rich;
  if (pugi::xml_document d; load(sst_path, &d)) {
    for (const auto& si : d.child("sst").children("si")) {
      sst.push_back(CellText(si));
      sst_rich.push_back(CellRich(si));
    }
  }
  engine::Document doc(model::Workbook::NewDefault(TR("Sheet")));
  if (has_theme) doc.wb_mut().theme.reset(theme);
  ImportStyles st;
  if (pugi::xml_document d; load(styles_path, &d)) ReadStyles(d, doc.wb_mut().styles.mut(), &st);
  // sheets
  struct SheetRef {
    std::string name, path;
    bool hidden;
    uint32_t id;
  };
  std::vector<SheetRef> sheets;
  // the workbook's date system and calculation options (Excel keeps them in workbook.xml)
  doc.wb_mut().date1904 = wbx.child("workbook").child("workbookPr").attribute("date1904").as_bool(false);
  doc.wb_mut().precision_as_displayed = !wbx.child("workbook").child("calcPr").attribute("fullPrecision").as_bool(true);
  doc.wb_mut().force_full_calc = wbx.child("workbook").child("calcPr").attribute("forceFullCalc").as_bool(false);
  // the calculation mode (calcMode: manual, autoNoTable, auto): a workbook saved in Manual opens in Manual, as Excel
  // opens it (Excel 16, measured 2026-12-12; finder f25-8 opened it in Automatic and recalculated)
  if (const auto cm = wbx.child("workbook").child("calcPr").attribute("calcMode"); cm) {
    const std::string mode = cm.as_string();
    doc.wb_mut().calc_mode = static_cast<int8_t>(mode == "manual" ? 1 : mode == "autoNoTable" ? 2 : 0);
  }
  for (const auto& s : wbx.child("workbook").child("sheets").children("sheet")) {
    const std::string rid = s.attribute("r:id").value();
    auto it = rel_target.find(rid);
    const std::string state = s.attribute("state").as_string("visible");
    sheets.push_back(SheetRef{s.attribute("name").value(), it != rel_target.end() ? it->second : std::string(), state != "visible", 0});
  }
  if (sheets.empty()) {
    *error = TR("The workbook has no sheets.");
    return false;
  }
  for (size_t i = 0; i < sheets.size(); ++i) {
    if (i == 0) {
      sheets[0].id = doc.wb().sheets[0]->id;
      doc.RenameSheet(sheets[0].id, sheets[0].name);
    } else {
      sheets[i].id = doc.AddSheet(sheets[i].name);
    }
  }
  // the tables, before anything that names them: =SUM(Trades[Qty]) of a workbook whose tables were left out was #REF!
  for (const auto& sr : sheets) {
    const size_t slash = sr.path.rfind('/');
    pugi::xml_document rd;
    if (slash == std::string::npos || !load(sr.path.substr(0, slash) + "/_rels" + sr.path.substr(slash) + ".rels", &rd)) continue;
    for (const auto& rel : rd.child("Relationships").children("Relationship")) {
      pugi::xml_document td;
      if (!EndsWith(rel.attribute("Type").value(), "/table") || !load(Join(sr.path.substr(0, slash), rel.attribute("Target").value()), &td)) continue;
      model::Table t;
      if (ReadTable(td.child("table"), &t) && !model::FindTable(doc.wb(), t.name)) {
        model::Sheet* ms = doc.wb_mut().MutSheetById(sr.id);
        const bool free = std::none_of(ms->tables->begin(), ms->tables->end(), [&](const model::Table& o) { return o.range.Intersects(t.range); });
        if (free && t.range.r1 < ms->row_limit && t.range.c1 < ms->col_limit) {
          t.id = doc.wb_mut().next_object_id++;
          ms->tables.mut().push_back(std::move(t));
          --sk.tables;
        }
      }
    }
  }
  // the names that read another workbook, and the names that read those (ReadsOtherWorkbook)
  std::set<std::string> linked_names;
  for (bool more = true; more;) {
    more = false;
    for (const auto& n : wbx.child("workbook").child("definedNames").children("definedName")) {
      std::string up = n.attribute("name").value();
      for (char& c : up) c = static_cast<char>(std::toupper(static_cast<unsigned char>(c)));
      if (!linked_names.count(up) && ReadsOtherWorkbook(StripPrefixes(n.text().get()), linked_names)) {
        linked_names.insert(up);
        more = true;
      }
    }
  }
  // defined names come first, before any cell: each definition calculates the workbook again, and defined after
  // the cells a workbook name over three cells spilled =Rate*2 over the cell a sheet-level Rate (defined next)
  // reads, which then read its own spill (doc_fuzz --more --xlsx seed 22032116)
  // defined names (Excel's own _xlnm names, except the print area, are not names in YCGrid)
  for (const auto& n : wbx.child("workbook").child("definedNames").children("definedName")) {
    std::string name = n.attribute("name").value();
    std::string refers = StripPrefixes(n.text().get());
    const int local = n.attribute("localSheetId").as_int(-1);
    if (name.rfind("_xlnm.", 0) == 0) {
      if (name == "_xlnm.Print_Area" && local >= 0 && static_cast<size_t>(local) < sheets.size()) {
        const size_t bang = refers.rfind('!');
        core::Rect r;
        std::string a = refers.substr(bang == std::string::npos ? 0 : bang + 1);
        a.erase(std::remove(a.begin(), a.end(), '$'), a.end());
        if (a.find(',') == std::string::npos && ParseRange(a, &r)) {
          doc.UpdatePageSetup(sheets[static_cast<size_t>(local)].id, [&](model::PageSetup& ps) {
            ps.has_area = true;
            ps.area = r;
          });
        }
      }
      continue;
    }
    model::NameDef def;
    def.name = name;
    def.refers_to = refers;
    def.sheet_scope = local >= 0 && static_cast<size_t>(local) < sheets.size() ? static_cast<int32_t>(sheets[static_cast<size_t>(local)].id) : -1;
    def.hidden = n.attribute("hidden").as_bool();
    std::string err;
    if (!doc.DefineName(def, &err) && warnings) warnings->push_back(TR("Skipped the name ") + name + ": " + err);
  }
  // (an .xlsx file holds 1,048,576 rows: a cell a damaged one puts past them is left out, as a column past XFD is)
  const uint32_t kMaxRow = core::kDefaultRows - 1, kMaxCol = core::kMaxCols - 1;
  size_t formula_errors = 0, past_last_row = 0, linked = 0;
  for (const auto& sr : sheets) {
    pugi::xml_document sx;
    if (sr.path.empty() || !load(sr.path, &sx)) {
      if (warnings) warnings->push_back(TR("Skipped a sheet that isn't a worksheet: ") + sr.name);
      continue;
    }
    const auto ws = sx.child("worksheet");
    CountSkippedSheet(ws, &sk);
    model::Sheet* msh = doc.wb_mut().MutSheetById(sr.id);
    if (sr.hidden) msh->visible = false;
    // column widths: characters -> pixels (Calibri 11: 7 px per character + 5 px of padding)
    auto char_px = [](double w) { return static_cast<int32_t>(std::lround(w * 7.0 + 5.0)); };
    if (const auto fmt = ws.child("sheetFormatPr")) {
      if (const auto dw = fmt.attribute("defaultColWidth")) msh->cols.mut().set_default_size(char_px(dw.as_double()));
      if (const auto dh = fmt.attribute("defaultRowHeight")) msh->rows.mut().set_default_size(static_cast<int32_t>(std::lround(dh.as_double() * 96.0 / 72.0)));
    }
    // the formats of whole columns and rows, which their cells without one of their own show: a column colored in Excel
    // came in plain past its data (Excel's workbooks swapped with it, 2026-12-22)
    auto line_style = [&](const pugi::xml_attribute& at) -> uint32_t {
      const size_t si = at.as_uint(0);
      return si > 0 && si < st.xfs.size() ? doc.wb_mut().styles.mut().Intern(st.xfs[si]) : 0;
    };
    for (const auto& c : ws.child("cols").children("col")) {
      const uint32_t style = line_style(c.attribute("style"));
      const uint32_t a = c.attribute("min").as_uint(1) - 1, b = std::min(c.attribute("max").as_uint(1) - 1, kMaxCol);
      for (uint32_t k = a; k <= b && k - a < 16384; ++k) {
        if (c.attribute("width")) msh->cols.mut().Set(k, char_px(c.attribute("width").as_double()));
        if (c.attribute("hidden").as_bool()) msh->cols.mut().Hide(k, true);
        if (style) msh->col_styles.mut()[k] = style;
      }
    }
    // cells
    struct Shared {
      std::string text;
      uint32_t r, c;
      std::shared_ptr<formula::ParseResult> parsed;  // of text at (r, c), once a cell that shares it is met
    };
    std::map<int, Shared> shared;
    OneValue one_value(doc, sr.id);
    const bool any_names = !doc.wb().names->empty();
    // dynamic arrays (cm="1" on an array formula): their other cells are the spilled values, not typed ones (typed
    // values would block the array: #SPILL!)
    std::vector<core::Rect> dynamic;
    struct Member {
      uint32_t r, c;
      core::Value v;
    };
    std::vector<Member> members;  // the values the file gives a dynamic array's other cells
    // a formula keeps the value the file gives it, and so does every cell of an array entered with Ctrl+Shift+Enter: what
    // a circular reference leaves uncalculated on open shows them, as in the workbook saved, where it showed 0 as a
    // formula just typed (doc_fuzz --xlsx --more seed 24037013292: {=A4:B5*2} reading a cycle's reader, copied there by
    // AutoFill, showed 2 in D14 and 0 once reopened)
    std::vector<Member> formula_values;
    std::vector<core::Rect> cse;
    std::vector<Member> cse_members;
    auto in_cse = [&](uint32_t r, uint32_t c) {
      for (const core::Rect& a : cse) {
        if (a.Contains(r, c)) return true;
      }
      return false;
    };
    auto spilled = [&](uint32_t r, uint32_t c) {
      for (const core::Rect& d : dynamic) {
        if (d.Contains(r, c) && !(d.r0 == r && d.c0 == c)) return true;
      }
      return false;
    };
    uint32_t after = 1;  // the row a <row> without its number is: the one after the last (the format lets it be left out)
    for (const auto& row : ws.child("sheetData").children("row")) {
      const auto number = row.attribute("r");
      const uint32_t rr = number ? number.as_uint(0) : after;
      if (rr != 0) after = rr + 1;
      if (rr != 0 && rr - 1 > kMaxRow) {
        for (const auto& c : row.children("c")) (void)c, ++past_last_row;
        continue;
      }
      if (rr == 0) continue;
      const uint32_t r = rr - 1;
      if (row.attribute("customHeight").as_bool() || row.attribute("ht")) {
        if (row.attribute("ht")) msh->rows.mut().Set(r, static_cast<int32_t>(std::lround(row.attribute("ht").as_double() * 96.0 / 72.0)));
      }
      if (row.attribute("hidden").as_bool()) msh->rows.mut().Hide(r, true);
      if (row.attribute("customFormat").as_bool()) {
        if (const uint32_t style = line_style(row.attribute("s"))) msh->row_styles.mut()[r] = style;
        else if (!msh->col_styles->empty()) msh->row_styles.mut()[r] = model::kStyleOwnNormal;  // plain over the columns' formats
      }
      uint32_t next_c = 0;
      for (const auto& cell : row.children("c")) {
        uint32_t cr = r, cc = next_c;
        if (const auto ref = cell.attribute("r")) {
          if (!ParseRef(ref.value(), &cr, &cc)) continue;
        }
        next_c = cc + 1;
        if (cc <= kMaxCol && cr > kMaxRow) ++past_last_row;
        if (cc > kMaxCol || cr > kMaxRow) continue;
        const std::string t = cell.attribute("t").as_string("n");
        const size_t si = cell.attribute("s").as_uint(0);
        if (si > 0 && si < st.xfs.size()) {
          const uint32_t sid = doc.wb_mut().styles.mut().Intern(st.xfs[si]);
          doc.wb_mut().MutSheetById(sr.id)->ShowStyle(cr, cc, sid);
        } else if (si == 0 && !st.xfs.empty() && !(st.xfs[0] == model::Style{})) {
          const uint32_t sid = doc.wb_mut().styles.mut().Intern(st.xfs[0]);
          doc.wb_mut().MutSheetById(sr.id)->ShowStyle(cr, cc, sid);
        } else if (si == 0) {
          doc.wb_mut().MutSheetById(sr.id)->ShowStyle(cr, cc, 0);  // a plain cell in a formatted row or column
        }
        // formula
        bool loaded = false;
        if (const auto f = cell.child("f")) {
          const std::string ftype = f.attribute("t").as_string("normal");
          std::string text = StripPrefixes(f.text().get());
          bool plain = true;
          if (ftype == "shared") {
            const int id = f.attribute("si").as_int(-1);
            if (!text.empty()) {
              shared[id] = Shared{text, cr, cc};
            } else if (auto it = shared.find(id); it != shared.end()) {
              // the master's formula moved to this cell (read once: a column Excel filled down is one master and
              // 300,000 cells that share it)
              Shared& m = it->second;
              if (ReadsOtherWorkbook(m.text, linked_names)) {
                text = m.text;  // (not read: the value the file has, as below)
              } else {
                if (!m.parsed) {
                  m.parsed = std::make_shared<formula::ParseResult>(formula::Parse(m.text, core::CellPos{m.r, m.c}, &doc));
                  if (m.parsed->ok) one_value.In(&m.parsed->root);
                }
                text = m.parsed->ok ? formula::ToA1(m.parsed->root, core::CellPos{cr, cc}, &doc) : std::string();
                plain = false;  // (its @ are in the tree the cells share)
              }
            }
          }
          if (!text.empty() && ReadsOtherWorkbook(text, linked_names)) {
            // the value the file has: the formula would calculate as if the other workbook were empty
            ++linked;
            text.clear();
          }
          // a formula that isn't an array formula means one value (OneValue): only one that holds what may be
          // several cells is read for it
          if (plain && ftype != "array" && !text.empty() && (text.find_first_of(":{") != std::string::npos || any_names || text.find("INDIRECT(") != std::string::npos ||
                                                             text.find("SEQUENCE(") != std::string::npos || text.find("RANDARRAY(") != std::string::npos ||
                                                             text.find("OFFSET(") != std::string::npos || text.find("MUNIT(") != std::string::npos)) {
            if (std::string with = one_value.Of(text, core::CellPos{cr, cc}); !with.empty()) text = std::move(with);
          }
          if (!text.empty()) {
            std::string err;
            bool ok;
            if (ftype == "array" && f.attribute("ref") && !cell.attribute("cm")) {
              core::Rect ar;
              // an array formula without cm is a legacy one (Ctrl+Shift+Enter), of one cell too: read as a plain formula
              // it spilled (=A1:B3*2 in F1 filled F1:G3 where Excel shows the array's first value)
              const bool many = ParseRange(f.attribute("ref").value(), &ar);
              ok = many ? doc.SetArrayFormula(sr.id, ar, text, &err, kFromFile) : doc.SetFormula(sr.id, cr, cc, text, &err, kFromFile);
              if (ok && many) cse.push_back(ar);
            } else {
              core::Rect ar;
              if (ftype == "array" && cell.attribute("cm") && ParseRange(f.attribute("ref").value(), &ar) && !ar.IsCell()) dynamic.push_back(ar);
              ok = doc.SetFormula(sr.id, cr, cc, text, &err, kFromFile);
            }
            if (ok) loaded = true;
            else ++formula_errors;
          }
        }
        // value
        const auto v = cell.child("v");
        core::Value val;
        model::RichText rich;
        if (t == "s") {
          const size_t k = v.text().as_uint(0);
          if (k < sst.size()) {
            val = core::Value::String(sst[k]);
            rich = sst_rich[k];
          }
        } else if (t == "inlineStr") {
          val = core::Value::String(CellText(cell.child("is")));
          rich = CellRich(cell.child("is"));
        } else if (t == "str") {
          val = core::Value::String(TextOf(v.text().get()));
        } else if (t == "d") {
          double serial = 0;
          const std::string iso = v.text().get();
          if (IsoSerial(iso, &serial)) {
            // (of a workbook in the 1904 date system, a date's serial counts from 1904-01-01)
            val = core::Value::Number(serial - (doc.wb().date1904 && iso.find('-') != std::string::npos && iso.find('-') < 5 ? 1462 : 0));
          } else if (v) {
            val = core::Value::String(TextOf(iso.c_str()));
          }
        } else if (t == "b") {
          val = core::Value::Bool(v.text().as_int() != 0);
        } else if (t == "e") {
          core::Err e;
          val = core::ParseErrorText(v.text().get(), &e) ? core::Value::Error(e) : core::Value::Error(core::Err::Value);
        } else if (v) {
          val = core::Value::Number(v.text().as_double());
        }
        if (loaded) {
          if (!val.IsEmpty()) formula_values.push_back({cr, cc, val});
          continue;
        }
        if (!val.IsEmpty() && !cse.empty() && in_cse(cr, cc)) cse_members.push_back({cr, cc, val});
        else if (!val.IsEmpty() && !dynamic.empty() && spilled(cr, cc)) members.push_back({cr, cc, val});
        else if (!val.IsEmpty()) doc.SetValue(sr.id, cr, cc, val, kFromFile);
        if (!rich.runs.empty()) doc.SetRichText(sr.id, cr, cc, std::move(rich));
      }
    }
    for (const auto& m : ws.child("mergeCells").children("mergeCell")) {
      core::Rect r;
      if (ParseRange(m.attribute("ref").value(), &r) && !r.IsCell()) doc.AddMergedArea(sr.id, r);
    }
    // a dynamic array keeps the range the file says it spilled over: the arrays are calculated again on open, and of
    // two arrays that meet, the one that held the cells keeps them (read in reading order, =SEQUENCE(3) in C2 spilled
    // and =TRANSPOSE(A1:B2) in B3, which had held C3:C4, showed #SPILL!; doc_fuzz --more seed 110480)
    if (model::Sheet* ms = doc.wb_mut().MutSheetById(sr.id)) {
      for (const core::Rect& d : dynamic) {
        if (!ms->GetFormula(d.r0, d.c0) || d.r1 >= ms->row_limit || d.c1 >= core::kMaxCols) continue;
        bool clash = false;
        for (const auto& [k, sp] : *ms->spills) clash = clash || sp.rect.Intersects(d);
        if (!clash) ms->spills.mut()[(uint64_t{d.r0} << 16) | d.c0] = model::SpillRange{d, false};
      }
      // its other cells hold the values the file gives them, as a .ycg's spilled values: the array's own, which it
      // calculates again (without them, an array of the cells it had held was woken first and took them)
      for (const Member& m : members) {
        for (const auto& [k, sp] : *ms->spills) {
          if (!sp.cse && sp.rect.Contains(m.r, m.c)) {
            ms->SetValue(m.r, m.c, m.v);
            break;
          }
        }
      }
      for (const Member& m : formula_values) {
        if (ms->GetFormula(m.r, m.c)) ms->SetValue(m.r, m.c, m.v);
      }
      for (const Member& m : cse_members) {
        for (const auto& [k, sp] : *ms->spills) {
          if (sp.cse && sp.rect.Contains(m.r, m.c)) {
            ms->SetValue(m.r, m.c, m.v);
            break;
          }
        }
      }
    }
  }
  if (formula_errors && warnings) warnings->push_back(std::to_string(formula_errors) + TR(" formulas couldn't be read and were kept as values"));
  if (linked && warnings) warnings->push_back(std::to_string(linked) + TR(" formulas that read another workbook were kept as the values the file has"));
  if (past_last_row && warnings) warnings->push_back(std::to_string(past_last_row) + TR(" cells past row 1,048,576, where an .xlsx file ends, were left out"));
  doc.LoadedNotEntered();  // (the formulas read from the file aren't typed: a cycle leaves them as the file has them)
  doc.Recalc();
  doc.ClearUndo();
  *wb = doc.wb();
  wb->dirty = false;
  wb->path.clear();
  if (skipped) *skipped = sk;
  return true;
}

bool ImportXlsx(const std::wstring& path, model::Workbook* wb, std::string* error, std::vector<std::string>* warnings,
                XlsxSkipped* skipped) {
  std::string bytes;
  if (!ReadFileBytes(path, &bytes)) {
    *error = TR("Couldn't read the file.");
    return false;
  }
  return ImportXlsxBytes(bytes, wb, error, warnings, skipped);
}

// ---------------------------------------------------------------------------
// export
// ---------------------------------------------------------------------------
namespace {

struct StyleHash {
  size_t operator()(const model::Style& s) const { return s.Hash(); }
};

struct ExportStyles {
  const model::StyleTable& tbl;
  std::vector<std::string> fonts, fills, borders, xfs;
  std::map<std::string, int> font_ix, fill_ix, border_ix, xf_ix;
  std::map<std::string, int> numfmt_ix;  // custom codes -> 164...
  std::unordered_map<model::Style, int, StyleHash> style_ix;

  explicit ExportStyles(const model::StyleTable& t) : tbl(t) {
    // Excel needs the default font, the two default fills and an empty border first
    Index(model::Style{});
  }

  static int Intern(std::vector<std::string>& v, std::map<std::string, int>& ix, const std::string& x) {
    auto it = ix.find(x);
    if (it != ix.end()) return it->second;
    ix[x] = static_cast<int>(v.size());
    v.push_back(x);
    return ix[x];
  }

  int Index(const model::Style& s) {
    auto it = style_ix.find(s);
    if (it != style_ix.end()) return it->second;
    // font
    std::string f = "<font>";
    if (s.bold) f += "<b/>";
    if (s.italic) f += "<i/>";
    if (s.strike) f += "<strike/>";
    if (s.underline != model::Underline::None) {
      f += "<u";
      if (s.underline != model::Underline::Single) f += std::string(" val=\"") + kUnderline[static_cast<int>(s.underline)] + "\"";
      f += "/>";
    }
    if (s.script) f += s.script == 1 ? "<vertAlign val=\"superscript\"/>" : "<vertAlign val=\"subscript\"/>";
    f += "<sz val=\"" + Num(tbl.FontSize(s)) + "\"/>";
    // an automatic color is written as none (OOXML's automatic): <color theme="1"/> opened as the theme's Text 1,
    // a color of its own (doc_fuzz --xlsx seed 76000)
    if (s.font_color >> 24) f += "<color rgb=\"" + ColorAttr(s.font_color) + "\"/>";
    f += "<name val=\"" + Esc(tbl.FontName(s)) + "\"/><family val=\"2\"/></font>";
    const int fi = Intern(fonts, font_ix, f);
    // fill (0 none and 1 gray125 are reserved by Excel)
    if (fills.empty()) {
      Intern(fills, fill_ix, "<fill><patternFill patternType=\"none\"/></fill>");
      Intern(fills, fill_ix, "<fill><patternFill patternType=\"gray125\"/></fill>");
    }
    int fl = 0;
    if (s.gradient != model::FillGradient::None) {
      std::string g = s.gradient == model::FillGradient::FromCenter ? "<fill><gradientFill type=\"path\" left=\"0.5\" right=\"0.5\" top=\"0.5\" bottom=\"0.5\">"
                                                                    : "<fill><gradientFill degree=\"" + std::to_string(s.gradient_angle) + "\">";
      if (s.gradient == model::FillGradient::FromCorner) {
        const char* x = (s.gradient_angle == 1 || s.gradient_angle == 3) ? "1" : "0";
        const char* y = s.gradient_angle >= 2 ? "1" : "0";
        g = std::string("<fill><gradientFill type=\"path\" left=\"") + x + "\" right=\"" + x + "\" top=\"" + y + "\" bottom=\"" + y + "\">";
      }
      const uint32_t c1 = (s.fill_color >> 24) ? s.fill_color : model::Rgb(255, 255, 255), c2 = (s.gradient_color2 >> 24) ? s.gradient_color2 : model::Rgb(255, 255, 255);
      g += "<stop position=\"0\"><color rgb=\"" + ColorAttr(c1) + "\"/></stop><stop position=\"1\"><color rgb=\"" + ColorAttr(c2) + "\"/></stop></gradientFill></fill>";
      fl = Intern(fills, fill_ix, g);
    } else if (s.pattern != model::FillPattern::Solid) {
      std::string p = std::string("<fill><patternFill patternType=\"") + kPatterns[static_cast<int>(s.pattern)] + "\">";
      p += (s.pattern_color >> 24) ? "<fgColor rgb=\"" + ColorAttr(s.pattern_color) + "\"/>" : std::string("<fgColor indexed=\"64\"/>");
      if (s.fill_color >> 24) p += "<bgColor rgb=\"" + ColorAttr(s.fill_color) + "\"/>";
      p += "</patternFill></fill>";
      fl = Intern(fills, fill_ix, p);
    } else if (s.fill_color >> 24) {
      fl = Intern(fills, fill_ix, "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"" + ColorAttr(s.fill_color) + "\"/><bgColor indexed=\"64\"/></patternFill></fill>");
    }
    // border
    auto side = [&](const char* tag, const model::BorderSide& b) {
      if (b.style == model::LineStyle::None) return "<" + std::string(tag) + "/>";
      std::string x = "<" + std::string(tag) + " style=\"" + kBorders[static_cast<int>(b.style)] + "\">";
      x += (b.color >> 24) ? "<color rgb=\"" + ColorAttr(b.color) + "\"/>" : std::string("<color indexed=\"64\"/>");
      return x + "</" + tag + ">";
    };
    const bool dd = s.border[model::kDiagDown].style != model::LineStyle::None, du = s.border[model::kDiagUp].style != model::LineStyle::None;
    std::string b = "<border";
    if (dd) b += " diagonalDown=\"1\"";
    if (du) b += " diagonalUp=\"1\"";
    b += ">" + side("left", s.border[model::kLeft]) + side("right", s.border[model::kRight]) + side("top", s.border[model::kTop]) +
         side("bottom", s.border[model::kBottom]) + side("diagonal", dd ? s.border[model::kDiagDown] : s.border[model::kDiagUp]) + "</border>";
    const int bi = Intern(borders, border_ix, b);
    // number format
    int nf = 0;
    // (as Excel's reader takes it: Excel calls the whole workbook damaged for one code it doesn't)
    const std::string code = formula::ExcelFormatCode(tbl.NumberFormat(s)).code;
    if (code != "General") {
      nf = -1;
      for (const auto& [id, c] : BuiltinFormats()) {
        if (c == code) nf = id;
      }
      if (nf < 0) {
        auto it2 = numfmt_ix.find(code);
        if (it2 == numfmt_ix.end()) it2 = numfmt_ix.emplace(code, 164 + static_cast<int>(numfmt_ix.size())).first;
        nf = it2->second;
      }
    }
    std::string x = "<xf numFmtId=\"" + std::to_string(nf) + "\" fontId=\"" + std::to_string(fi) + "\" fillId=\"" + std::to_string(fl) + "\" borderId=\"" +
                    std::to_string(bi) + "\" xfId=\"0\"";
    if (nf) x += " applyNumberFormat=\"1\"";
    if (fi) x += " applyFont=\"1\"";
    if (fl) x += " applyFill=\"1\"";
    if (bi) x += " applyBorder=\"1\"";
    const bool align = s.halign != model::HAlign::General || s.valign != model::VAlign::Bottom || s.wrap || s.shrink || s.indent || s.rotation;
    const bool prot = !s.locked || s.hidden;
    if (align) x += " applyAlignment=\"1\"";
    if (prot) x += " applyProtection=\"1\"";
    if (!align && !prot) {
      x += "/>";
    } else {
      x += ">";
      if (align) {
        x += "<alignment";
        if (s.halign != model::HAlign::General) x += std::string(" horizontal=\"") + kHAlign[static_cast<int>(s.halign)] + "\"";
        if (s.valign != model::VAlign::Bottom) x += std::string(" vertical=\"") + kVAlign[static_cast<int>(s.valign)] + "\"";
        if (s.wrap) x += " wrapText=\"1\"";
        if (s.shrink) x += " shrinkToFit=\"1\"";
        if (s.indent) x += " indent=\"" + std::to_string(s.indent) + "\"";
        if (s.rotation) x += " textRotation=\"" + std::to_string(s.rotation == 255 ? 255 : (s.rotation > 0 ? s.rotation : 90 - s.rotation)) + "\"";
        x += "/>";
      }
      if (prot) x += std::string("<protection") + (!s.locked ? " locked=\"0\"" : "") + (s.hidden ? " hidden=\"1\"" : "") + "/>";
      x += "</xf>";
    }
    const int idx = Intern(xfs, xf_ix, x);
    style_ix[s] = idx;
    return idx;
  }

  std::string Xml() const {
    std::string o = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";
    if (!numfmt_ix.empty()) {
      o += "<numFmts count=\"" + std::to_string(numfmt_ix.size()) + "\">";
      for (const auto& [code, id] : numfmt_ix) o += "<numFmt numFmtId=\"" + std::to_string(id) + "\" formatCode=\"" + Esc(code) + "\"/>";
      o += "</numFmts>";
    }
    auto list = [&](const char* tag, const std::vector<std::string>& v) {
      o += std::string("<") + tag + " count=\"" + std::to_string(v.size()) + "\">";
      for (const auto& x : v) o += x;
      o += std::string("</") + tag + ">";
    };
    list("fonts", fonts);
    list("fills", fills);
    list("borders", borders);
    o += "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>";
    list("cellXfs", xfs);
    o += "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>";
    return o;
  }
};

std::string QuoteSheet(const std::string& name) {
  bool plain = !name.empty() && !std::isdigit(static_cast<unsigned char>(name[0]));
  for (char ch : name) plain = plain && (std::isalnum(static_cast<unsigned char>(ch)) || ch == '_' || static_cast<unsigned char>(ch) >= 0x80);
  if (plain) return name;
  std::string q = "'";
  for (char ch : name) {
    q += ch;
    if (ch == '\'') q += '\'';
  }
  return q + "'";
}

}  // namespace

std::string ExportXlsxBytes(const model::Workbook& wb) {
  g_export_theme = &*wb.theme;
  ExportStyles styles(*wb.styles);
  std::vector<std::string> sst;  // the inside of each <si>
  std::unordered_map<std::string, int> sst_ix;
  size_t sst_refs = 0;
  const bool has_tables = std::any_of(wb.sheets.begin(), wb.sheets.end(), [](const auto& s) { return !s->tables->empty(); });
  auto t_elem = [](const std::string& s) {
    const bool keep = !s.empty() && (s.front() == ' ' || s.back() == ' ' || s.find('\n') != std::string::npos);
    return std::string("<t") + (keep ? " xml:space=\"preserve\"" : "") + ">" + EscText(s) + "</t>";
  };
  auto shared_xml = [&](const std::string& key, const std::function<std::string()>& xml) {
    ++sst_refs;
    auto it = sst_ix.find(key);
    if (it != sst_ix.end()) return it->second;
    sst_ix[key] = static_cast<int>(sst.size());
    sst.push_back(xml());
    return static_cast<int>(sst.size()) - 1;
  };
  auto shared = [&](const std::string& s) { return shared_xml(s, [&] { return t_elem(s); }); };
  // a string with fonts inside: runs with their full font (<rPr>), like Excel writes them
  auto shared_rich = [&](const model::RichText& rt, const model::Style& cell) {
    std::string xml;
    for (size_t i = 0; i < rt.runs.size(); ++i) {
      const size_t a = model::ByteOfChar(rt.text, rt.runs[i].start);
      const size_t b = i + 1 < rt.runs.size() ? model::ByteOfChar(rt.text, rt.runs[i + 1].start) : rt.text.size();
      if (b <= a) continue;
      const model::RunFont f = model::ResolveRunFont(*wb.styles, cell, &rt.runs[i]);
      xml += "<r><rPr>";
      if (f.bold) xml += "<b/>";
      if (f.italic) xml += "<i/>";
      if (f.strike) xml += "<strike/>";
      if (f.underline != model::Underline::None) {
        xml += "<u";
        if (f.underline != model::Underline::Single) xml += std::string(" val=\"") + kUnderline[static_cast<int>(f.underline)] + "\"";
        xml += "/>";
      }
      if (f.script) xml += f.script == 1 ? "<vertAlign val=\"superscript\"/>" : "<vertAlign val=\"subscript\"/>";
      xml += "<sz val=\"" + Num(f.size) + "\"/>";
      if (f.color >> 24) xml += "<color rgb=\"" + ColorAttr(f.color) + "\"/>";
      xml += "<rFont val=\"" + Esc(f.name) + "\"/><family val=\"2\"/></rPr>" + t_elem(rt.text.substr(a, b - a)) + "</r>";
    }
    return shared_xml("\x01" + xml, [&] { return xml; });
  };
  std::vector<ZipEntry> files;
  bool dynamic_arrays = false;  // a cell with cm="1": metadata.xml says what it means
  std::string sheets_xml, rels_xml, types_xml, names_xml;
  int idx = 0;
  for (const auto& shp : wb.sheets) {
    const model::Sheet& sh = *shp;
    ++idx;
    std::string x = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">";
    // the used range as Excel's (the cells that hold something), not the grow-only estimate: a fill over whole columns
    // left the estimate at a million rows, and the writer walked them all (finder f19-18: 95 s for five rows of data)
    core::Rect used{0, 0, 0, 0};
    if (sh.has_used && !engine::UsedArea(sh, &used)) used = core::Rect{0, 0, 0, 0};
    x += "<dimension ref=\"" + CellRef(used.r0, used.c0) + (used.IsCell() ? "" : ":" + CellRef(used.r1, used.c1)) + "\"/>";
    // a sheetView, even an empty one: without <sheetViews> Excel 16 opens every custom row height at two thirds of
    // what ht says (30 pt reads 20; measured 2026-12-10, feature walk f11-15)
    x += "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>";
    x += "<sheetFormatPr defaultRowHeight=\"" + Num(sh.rows->default_size() * 72.0 / 96.0) + "\"";
    if (sh.cols->default_size() != 64) x += " defaultColWidth=\"" + Num((sh.cols->default_size() - 5) / 7.0) + "\"";
    x += "/>";
    // columns
    std::map<int64_t, std::string> cols;  // a column's attributes: its size and the format of the whole column
    for (const auto& e : sh.cols->Entries()) {
      if (e.index > 16383) continue;
      const int32_t px = e.size > 0 ? e.size : (e.saved > 0 ? e.saved : sh.cols->default_size());
      cols[e.index] = " width=\"" + Num(std::max(0.0, (px - 5) / 7.0)) + "\" customWidth=\"1\"" + (e.size == 0 ? " hidden=\"1\"" : "");
    }
    for (const auto& [c, style] : *sh.col_styles) {
      std::string& a = cols[c];
      if (a.empty()) a = " width=\"" + Num((sh.cols->default_size() - 5) / 7.0) + "\"";
      if (const int xf = styles.Index(wb.styles->Get(style))) a += " style=\"" + std::to_string(xf) + "\"";
    }
    if (!cols.empty()) {
      x += "<cols>";
      for (auto it = cols.begin(); it != cols.end();) {
        int64_t last = it->first;
        auto next = std::next(it);
        for (; next != cols.end() && next->first == last + 1 && next->second == it->second; ++next) ++last;
        x += "<col min=\"" + std::to_string(it->first + 1) + "\" max=\"" + std::to_string(last + 1) + "\"" + it->second + "/>";
        it = next;
      }
      x += "</cols>";
    }
    // rows and cells
    std::map<int64_t, model::DimIndex::Entry> row_sizes;
    for (const auto& e : sh.rows->Entries()) row_sizes[e.index] = e;
    x += "<sheetData>";
    std::string rows;
    uint32_t last_row = std::max<uint32_t>(sh.has_used ? used.r1 : 0, row_sizes.empty() ? 0 : static_cast<uint32_t>(std::min<int64_t>(row_sizes.rbegin()->first, core::kMaxRows - 1)));
    if (!sh.row_styles->empty()) last_row = std::max(last_row, std::min(sh.row_styles->rbegin()->first, core::kMaxRows - 1));
    // an .xlsx file ends at row 1,048,576 (ExportXlsx refuses a sheet with cells past it): a height or a format of a
    // row further down stays in the .ycg, and the rows up to it aren't walked (two thousand million of them)
    last_row = std::min(last_row, core::kDefaultRows - 1);
    // the tiles of columns that hold anything, by band of rows: a row's cells are looked for only there. Every cell
    // between a value in XFD1 and one in the sheet's last row was asked for, a minute of questions for two cells
    std::vector<uint32_t> held;
    uint32_t band = UINT32_MAX;
    const auto tiles_of = [&](uint32_t rt) {
      held.clear();
      if (!sh.has_used) return;
      const uint32_t ct0 = used.c0 / model::kTileCols, ct1 = std::min<uint32_t>(used.c1 / model::kTileCols, model::kPageTiles - 1);
      sh.values.ForEachInBand(rt, ct0, ct1, [&](uint32_t ct, const model::ValueTile&) { held.push_back(ct); });
      sh.meta.ForEachInBand(rt, ct0, ct1, [&](uint32_t ct, const model::MetaTile&) { held.push_back(ct); });
      std::sort(held.begin(), held.end());
      held.erase(std::unique(held.begin(), held.end()), held.end());
    };
    for (uint32_t r = 0; r <= last_row && (sh.has_used || !row_sizes.empty() || !sh.row_styles->empty()); ++r) {
      std::string cells;
      if (r / model::kTileRows != band) tiles_of(band = r / model::kTileRows);
      if (sh.has_used && r >= used.r0 && r <= used.r1) {
        size_t at = 0;  // of held: the tile the column is in, or the next one
        for (uint32_t c = used.c0; c <= used.c1; ++c) {
          const uint32_t ct = c / model::kTileCols;
          while (at < held.size() && held[at] < ct) ++at;
          if (at == held.size()) break;
          if (held[at] != ct) {
            c = held[at] * model::kTileCols - 1;  // (the loop goes on at that tile's first column)
            continue;
          }
          const core::Value v = sh.GetValue(r, c);
          const uint32_t fid = sh.GetFormula(r, c);
          const uint32_t style_id = sh.GetStyle(r, c);
          if (v.IsEmpty() && fid == 0 && style_id == 0) continue;
          const model::Style& st = engine::StyleOf(wb, sh, r, c);
          const int xf = styles.Index(st);
          std::string cell = "<c r=\"" + CellRef(r, c) + "\"";
          if (xf) cell += " s=\"" + std::to_string(xf) + "\"";
          std::string f;
          uint32_t ar = r, ac = c;
          const model::SpillRange* spill = sh.SpillAt(r, c, &ar, &ac);
          const bool member = spill && (ar != r || ac != c);
          if (fid && !member) {
            std::string text = engine::FormulaTextOf(wb, sh.id, r, c);
            if (!text.empty() && text[0] == '=') text.erase(0, 1);
            if (!text.empty() && engine::DataTableText(sh, r, c).empty()) {
              if (has_tables) text = WithoutTables(wb, sh.id, core::CellPos{r, c}, text);
              f = ExcelFormula(text);
              if (f.empty()) {
                // (no form Excel takes: the value alone)
              } else if (spill && spill->cse) {
                const auto& sr = spill->rect;
                f = "<f t=\"array\" ref=\"" + CellRef(sr.r0, sr.c0) + ":" + CellRef(sr.r1, sr.c1) + "\">" + Esc(f) + "</f>";
              } else if (spill) {
                // a dynamic array, as Excel writes it: an array formula over the spilled range, marked dynamic by the
                // cell metadata (cm="1" -> metadata.xml); the members carry only their values
                const auto& sr = spill->rect;
                f = "<f t=\"array\" ref=\"" + CellRef(sr.r0, sr.c0) + ":" + CellRef(sr.r1, sr.c1) + "\">" + Esc(f) + "</f>";
                cell += " cm=\"1\"";
                dynamic_arrays = true;
              } else {
                // every other formula too is a dynamic-array formula of its one cell, as Excel 365 writes those that
                // can take arrays: written plain, Excel reads it the legacy way with implicit intersection and
                // =SUM(C1:C3*C1:C3) silently became =SUM(@C1:C3*@C1:C3) (1 instead of 14)
                f = "<f t=\"array\" ref=\"" + CellRef(r, c) + "\">" + Esc(f) + "</f>";
                cell += " cm=\"1\"";
                dynamic_arrays = true;
              }
            }
          }
          if (v.IsString()) {
            // a cell of an Excel workbook holds 32,767 characters; YCGrid's holds more (Excel cuts a longer text a script
            // writes there, measured, and repairs a file that has one)
            const std::string_view text = core::Utf16First(v.str(), 32767);
            if (!f.empty()) cell += " t=\"str\">" + f + "<v>" + EscText(text) + "</v></c>";
            else if (auto ri = sh.rich->find((uint64_t{r} << 16) | c); ri != sh.rich->end() && ri->second.text == text)
              cell += " t=\"s\"><v>" + std::to_string(shared_rich(ri->second, st)) + "</v></c>";
            else cell += " t=\"s\"><v>" + std::to_string(shared(std::string(text))) + "</v></c>";
          } else if (v.IsBool()) {
            cell += " t=\"b\">" + f + "<v>" + (v.boolean() ? "1" : "0") + "</v></c>";
          } else if (v.IsError()) {
            // the file format holds the classic error values only: #SPILL!, #CALC! and the newer ones are written
            // #VALUE! (Excel recalculates on load and shows its own); Excel refused to open the file otherwise
            std::string et = core::ErrorText(v.error());
            static const std::set<std::string> kFileErrors = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"};
            if (!kFileErrors.count(et)) et = "#VALUE!";
            cell += " t=\"e\">" + f + "<v>" + Esc(et) + "</v></c>";
          } else if (v.IsNumeric()) {
            cell += ">" + f + "<v>" + Num(v.AsDouble()) + "</v></c>";
          } else {
            cell += f.empty() ? "/>" : ">" + f + "</c>";
          }
          cells += cell;
        }
      }
      auto rs = row_sizes.find(r);
      int row_xf = -1;  // (0 is a plain row over formatted columns)
      if (auto it = sh.row_styles->find(r); it != sh.row_styles->end()) row_xf = styles.Index(wb.styles->Get(it->second));
      if (cells.empty() && rs == row_sizes.end() && row_xf < 0) continue;
      std::string row = "<row r=\"" + std::to_string(r + 1) + "\"";
      if (rs != row_sizes.end()) {
        const int32_t px = rs->second.size > 0 ? rs->second.size : (rs->second.saved > 0 ? rs->second.saved : sh.rows->default_size());
        row += " ht=\"" + Num(px * 72.0 / 96.0) + "\" customHeight=\"1\"";
        if (rs->second.size == 0) row += " hidden=\"1\"";
      }
      if (row_xf >= 0) row += " s=\"" + std::to_string(row_xf) + "\" customFormat=\"1\"";
      rows += cells.empty() ? row + "/>" : row + ">" + cells + "</row>";
    }
    x += rows + "</sheetData>";
    if (!sh.merges->empty()) {
      x += "<mergeCells count=\"" + std::to_string(sh.merges->size()) + "\">";
      for (const auto& m : *sh.merges) x += "<mergeCell ref=\"" + CellRef(m.r0, m.c0) + ":" + CellRef(m.r1, m.c1) + "\"/>";
      x += "</mergeCells>";
    }
    x += "</worksheet>";
    files.push_back({"xl/worksheets/sheet" + std::to_string(idx) + ".xml", std::move(x)});
    sheets_xml += "<sheet name=\"" + Esc(sh.name) + "\" sheetId=\"" + std::to_string(idx) + "\"" + (sh.visible ? "" : " state=\"hidden\"") + " r:id=\"rId" +
                  std::to_string(idx) + "\"/>";
    rels_xml += "<Relationship Id=\"rId" + std::to_string(idx) +
                "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet" + std::to_string(idx) + ".xml\"/>";
    types_xml += "<Override PartName=\"/xl/worksheets/sheet" + std::to_string(idx) + ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>";
    // print area
    if (sh.page_setup->has_area) {
      const auto& a = sh.page_setup->area;
      names_xml += "<definedName name=\"_xlnm.Print_Area\" localSheetId=\"" + std::to_string(idx - 1) + "\">" + Esc(QuoteSheet(sh.name)) + "!$" + ColName(a.c0) + "$" +
                   std::to_string(a.r0 + 1) + ":$" + ColName(a.c1) + "$" + std::to_string(a.r1 + 1) + "</definedName>";
    }
  }
  for (const auto& n : *wb.names) {
    std::string local;
    if (n.sheet_scope >= 0) {
      const int32_t si = wb.IndexOfId(static_cast<uint32_t>(n.sheet_scope));
      if (si < 0) continue;
      local = " localSheetId=\"" + std::to_string(si) + "\"";
    }
    std::string refers = n.refers_to;
    if (!refers.empty() && refers[0] == '=') refers.erase(0, 1);
    if (has_tables) refers = WithoutTables(wb, UINT32_MAX, core::CellPos{0, 0}, refers);
    const std::string written = ExcelFormula(refers);
    if (written.empty()) continue;  // (no form Excel takes: a formula that uses the name is #NAME? there)
    names_xml += "<definedName name=\"" + Esc(n.name) + "\"" + local + (n.hidden ? " hidden=\"1\"" : "") + ">" + Esc(written) + "</definedName>";
  }
  const int n = idx;
  // shared strings
  std::string sx = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"" +
                   std::to_string(sst_refs) + "\" uniqueCount=\"" + std::to_string(sst.size()) + "\">";
  for (const auto& si : sst) sx += "<si>" + si + "</si>";
  sx += "</sst>";
  files.push_back({"xl/sharedStrings.xml", std::move(sx)});
  files.push_back({"xl/styles.xml", styles.Xml()});
  std::string wx = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                   "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" + std::string(wb.date1904 ? "<workbookPr date1904=\"1\"/>" : "") +
                   "<bookViews><workbookView activeTab=\"" +
                   std::to_string(std::clamp<int32_t>(wb.active_sheet, 0, std::max(0, n - 1))) + "\"/></bookViews><sheets>" + sheets_xml + "</sheets>";
  if (!names_xml.empty()) wx += "<definedNames>" + names_xml + "</definedNames>";
  wx += std::string("<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\"") + (wb.precision_as_displayed ? " fullPrecision=\"0\"" : "") +
        (wb.calc_mode == 1 ? " calcMode=\"manual\"" : wb.calc_mode == 2 ? " calcMode=\"autoNoTable\"" : "") +
        (wb.force_full_calc ? " forceFullCalc=\"1\"" : "") + "/></workbook>";
  files.push_back({"xl/workbook.xml", std::move(wx)});
  rels_xml += "<Relationship Id=\"rId" + std::to_string(n + 1) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>";
  rels_xml += "<Relationship Id=\"rId" + std::to_string(n + 2) +
              "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>";
  if (dynamic_arrays) {  // Excel's dynamic-array cell metadata (XLDAPR): without it Excel shows them as {array formulas}
    files.push_back({"xl/metadata.xml",
                     "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                     "xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\"><metadataTypes count=\"1\"><metadataType name=\"XLDAPR\" "
                     "minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" "
                     "clearComments=\"1\" assign=\"1\" coerce=\"1\" cellMeta=\"1\"/></metadataTypes><futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst><ext "
                     "uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\"><xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/></ext></extLst></bk>"
                     "</futureMetadata><cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata></metadata>"});
    rels_xml += "<Relationship Id=\"rId" + std::to_string(n + 3) +
                "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata\" Target=\"metadata.xml\"/>";
  }
  files.push_back({"xl/_rels/workbook.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships "
                                                  "xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                                                      rels_xml + "</Relationships>"});
  files.push_back({"_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                                  "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
                                  "</Relationships>"});
  files.push_back({"[Content_Types].xml",
                   "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                   "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                   "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                   "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                       types_xml +
                       "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>"
                       "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>" +
                       std::string(dynamic_arrays ? "<Override PartName=\"/xl/metadata.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml\"/>" : "") +
                       "</Types>"});
  // [Content_Types].xml first, like Excel
  std::rotate(files.rbegin(), files.rbegin() + 1, files.rend());
  return WriteZip(files);
}

bool ExportXlsx(const model::Workbook& wb, const std::wstring& path, std::string* error) {
  // a workbook encrypted with a password isn't written to .xlsx, which YCGrid doesn't encrypt: refused, never a plain
  // file of what the person asked to protect (finder f19-20: SaveAs .xlsx with Password and an .xlsx copy of an encrypted
  // workbook were unencrypted zip files, without a word)
  if (!wb.open_password.empty()) {
    if (error) *error = TR("An encrypted workbook isn't saved as .xlsx (YCGrid encrypts .ycg files only): save it as .ycg, or remove the password first.");
    return false;
  }
  // nor a sheet whose cells reach past row 1,048,576 (rows inserted above data at the end grow the sheet): Excel can't
  // open such a file (finder f19-19: it failed to open, and a 13 MB copy didn't open again in YCGrid in time)
  for (const auto& sc : wb.sheets) {
    if (sc->has_used && sc->used.r1 >= core::kDefaultRows) {
      if (error) *error = TR("The sheet") + std::string(" ") + sc->name + TR(" has cells past row 1,048,576, which an .xlsx file can't hold: delete those rows first, or save as .ycg.");
      return false;
    }
  }
  const std::string bytes = ExportXlsxBytes(wb);
  if (bytes.empty()) {  // (WriteZip: past 4 GB)
    if (error) *error = TR("The workbook is too large for an .xlsx file, which holds 4 GB: save it as .ycg, or copy fewer sheets.");
    return false;
  }
  return WriteFileAtomic(path, bytes, error);
}

}  // namespace yc::io
