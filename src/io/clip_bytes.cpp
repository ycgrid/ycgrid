// SPDX-License-Identifier: Apache-2.0
#include "io/clip_bytes.h"

#include "formula/parser.h"
#include "io/msgpack.h"
#include "io/ycg.h"

#include <algorithm>
#include <cctype>
#include <unordered_map>

namespace yc::io {

namespace {

using core::Rect;
using engine::ClipCell;
using engine::ClipData;
using engine::ClipLines;

// Keys are only added. A YCGrid that reads kReadable or later reads these bytes; one written for a later reader than
// this one is refused, and its text is pasted. The keys up to kFlags come first (ClipDimsFromBytes reads no further), and
// the formats before whatever names them.
constexpr int64_t kWritten = 1;
constexpr int64_t kReadable = 1;

enum Key : int {
  kVersion = 1,
  kNeeds = 2,
  kRows = 3,
  kCols = 4,
  kSrc = 5,
  kArea = 6,
  kFlags = 7,  // 1 cut down to the used range, 2 the clipboard's copy (notes and validation come with All), 4 cut
  kStyles = 8,
  kCells = 9,  // rows x cols of nil (nothing) or [value, formula in R1C1 or nil, format or -1]
  kLook = 10,
  kMerges = 11,
  kColWidths = 12,
  kLineRows = 13,
  kLineCols = 14,
  kCrossRows = 15,
  kCrossCols = 16,
  kRich = 17,
  kLinks = 18,
  kRules = 19,
  kNotes = 20,
  kValidations = 21,
  kArrays = 22,
};

// A formula that goes across reads only its own sheet, so its text names no sheet
class NoSheets : public formula::SheetResolver {
 public:
  int32_t FindSheet(std::string_view) const override { return -1; }
  std::string SheetName(int32_t) const override { return {}; }
};

std::string Lower(std::string_view s) {
  std::string out(s);
  for (char& ch : out) ch = static_cast<char>(std::tolower(static_cast<unsigned char>(ch)));
  return out;
}

// every reference is to the formula's own sheet, and no name is one the source workbook defines
bool Portable(const formula::Node& n, const std::vector<std::string>& names) {
  if (n.kind == formula::NK::StructRef) return false;
  if (n.kind == formula::NK::Ref && (n.ref.sheet != -1 || n.ref.sheet2 != -1 || n.ref.lost_sheet)) return false;
  if (n.kind == formula::NK::Name) {
    const std::string lo = Lower(n.str);
    if (n.ref.sheet != -1 || lo.find('!') != std::string::npos || std::binary_search(names.begin(), names.end(), lo)) return false;
  }
  for (const formula::Node& k : n.kids) {
    if (!Portable(k, names)) return false;
  }
  return true;
}

struct StyleHash {
  size_t operator()(const model::Style& s) const { return s.Hash(); }
};

class Writer {
 public:
  Writer(const ClipData& clip, const ClipSource& from) : clip_(clip), from_(from) {}

  std::string Bytes() {
    // the cells first: they say which formats there are
    MsgWriter cells;
    cells.Array(static_cast<uint32_t>(clip_.cells.size()));
    for (size_t i = 0; i < clip_.cells.size(); ++i) {
      const ClipCell& cc = clip_.cells[i];
      const std::string* f = cc.formula ? FormulaText(cc.formula, i) : nullptr;
      if (cc.value.IsEmpty() && !f && !cc.has_style) {
        cells.Nil();
        continue;
      }
      cells.Array(3);
      WriteCellValue(cells, cc.value);
      if (f) cells.Str(*f);
      else cells.Nil();
      cells.Int(cc.has_style ? static_cast<int64_t>(StyleIndex(cc.style)) : -1);
    }
    MsgWriter look;
    look.Array(static_cast<uint32_t>(clip_.look.size()));
    for (const model::Style& s : clip_.look) look.Int(StyleIndex(s));
    MsgWriter lines[2], cross[2];
    WriteLines(lines[0], clip_.line_rows);
    WriteLines(lines[1], clip_.line_cols);
    WriteCross(cross[0], clip_.cross_rows);
    WriteCross(cross[1], clip_.cross_cols);
    std::vector<std::pair<Rect, const std::string*>> arrays;
    for (const ClipData::ArrayPart& a : clip_.arrays) {
      const size_t at = static_cast<size_t>(a.rect.r0) * clip_.cols + a.rect.c0;
      if (const std::string* f = a.formula ? FormulaText(a.formula, at) : nullptr) arrays.emplace_back(a.rect, f);
    }

    MsgWriter w;
    w.Map(22);
    w.KInt(kVersion, kWritten);
    w.KInt(kNeeds, kReadable);
    w.KInt(kRows, clip_.rows);
    w.KInt(kCols, clip_.cols);
    w.Int(kSrc), WriteRect(w, clip_.src);
    w.Int(kArea), WriteRect(w, clip_.area);
    w.KInt(kFlags, (clip_.cut_down ? 1 : 0) | (clip_.carry_notes ? 2 : 0) | (clip_.cut ? 4 : 0));
    w.Int(kStyles);
    w.Array(static_cast<uint32_t>(styles_.size()));
    for (const model::Style& s : styles_) WriteCellStyle(w, s, *from_.styles);
    w.Int(kCells), w.Raw(cells.buf());
    w.Int(kLook), w.Raw(look.buf());
    w.Int(kMerges);
    w.Array(static_cast<uint32_t>(clip_.merges.size()));
    for (const Rect& m : clip_.merges) WriteRect(w, m);
    w.Int(kColWidths);
    w.Array(static_cast<uint32_t>(clip_.col_widths.size()));
    for (const int32_t x : clip_.col_widths) w.Int(x);
    w.Int(kLineRows), w.Raw(lines[0].buf());
    w.Int(kLineCols), w.Raw(lines[1].buf());
    w.Int(kCrossRows), w.Raw(cross[0].buf());
    w.Int(kCrossCols), w.Raw(cross[1].buf());
    w.Int(kRich);
    w.Array(static_cast<uint32_t>(clip_.rich.size()));
    for (const auto& [at, rt] : clip_.rich) {
      w.Array(3);
      w.UInt(at);
      w.Str(rt.text);
      w.Array(static_cast<uint32_t>(rt.runs.size()));
      for (const model::RichRun& run : rt.runs) {
        w.Array(9);
        w.Int(run.start);
        w.Str(run.font);
        w.Double(run.size);
        w.Int(run.color);
        w.Int(run.bold);
        w.Int(run.italic);
        w.Int(run.strike);
        w.Int(run.underline);
        w.Int(run.script);
      }
    }
    w.Int(kLinks);
    w.Array(static_cast<uint32_t>(clip_.links.size()));
    for (const auto& [at, l] : clip_.links) {
      w.Array(4);
      w.UInt(at);
      w.Str(l.address);
      w.Str(l.sub_address);
      w.Str(l.tip);
    }
    w.Int(kRules);
    w.Array(static_cast<uint32_t>(clip_.rules.size()));
    for (const ClipData::Rule& r : clip_.rules) {
      w.Array(3);
      WriteCfRule(w, r.rule);
      w.Int(r.base.row);
      w.Int(r.base.col);
    }
    w.Int(kNotes);
    w.Array(static_cast<uint32_t>(clip_.notes.size()));
    for (const auto& [at, n] : clip_.notes) {
      w.Array(9);
      w.UInt(at);
      w.Str(n.author);
      w.Str(n.text);
      w.Bool(n.threaded);
      w.Double(n.date);
      w.Bool(n.resolved);
      w.Array(static_cast<uint32_t>(n.replies.size()));
      for (const model::NoteReply& rp : n.replies) {
        w.Array(3);
        w.Str(rp.author);
        w.Str(rp.text);
        w.Double(rp.date);
      }
      w.Bool(n.visible);
      const model::CellNote::Look& lk = n.look;
      w.Array(13);
      w.Double(lk.w);
      w.Double(lk.h);
      w.Double(lk.dx);
      w.Double(lk.dy);
      w.Str(lk.font_name);
      w.Double(lk.font_size);
      w.Bool(lk.bold);
      w.Bool(lk.italic);
      w.Int(lk.font_color);
      w.Int(lk.fill_color);
      w.Int(lk.line_color);
      w.Int(lk.halign);
      w.Int(lk.valign);
    }
    w.Int(kValidations);
    w.Array(static_cast<uint32_t>(clip_.validations.size()));
    for (const ClipData::Validation& v : clip_.validations) {
      w.Array(3);
      WriteDvRule(w, v.rule);
      w.Int(v.base.row);
      w.Int(v.base.col);
    }
    w.Int(kArrays);
    w.Array(static_cast<uint32_t>(arrays.size()));
    for (const auto& [rect, f] : arrays) {
      w.Array(2);
      WriteRect(w, rect);
      w.Str(*f);
    }
    return std::move(w.buf());
  }

 private:
  static void WriteRect(MsgWriter& w, const Rect& r) {
    w.Array(4);
    w.Int(r.r0);
    w.Int(r.c0);
    w.Int(r.r1);
    w.Int(r.c1);
  }

  uint32_t StyleIndex(const model::Style& s) {
    const auto [it, added] = index_.emplace(s, static_cast<uint32_t>(styles_.size()));
    if (added) styles_.push_back(s);
    return it->second;
  }

  void WriteLines(MsgWriter& w, const ClipLines& l) {
    w.Array(2);
    w.Int(l.count);
    w.Array(static_cast<uint32_t>(l.lines.size()));
    for (const ClipLines::Line& x : l.lines) {
      w.Array(6);
      w.Int(x.off);
      w.Bool(x.sized);
      w.Int(x.size);
      w.Int(x.saved);
      w.Int(x.level);
      w.Int(x.style ? static_cast<int64_t>(StyleIndex(from_.styles->Get(x.style))) : -1);
    }
  }

  void WriteCross(MsgWriter& w, const std::vector<std::pair<uint32_t, uint32_t>>& v) {
    w.Array(static_cast<uint32_t>(v.size()));
    for (const auto& [at, id] : v) {
      w.Array(2);
      w.Int(at);
      w.Int(StyleIndex(from_.styles->Get(id)));
    }
  }

  // the formula as R1C1 text, which says the same wherever it lands; nullptr for one that reads what only its own
  // workbook has, which goes across as the value the cell shows
  const std::string* FormulaText(const std::shared_ptr<const model::FormulaDef>& def, size_t at) {
    auto it = texts_.find(def.get());
    if (it == texts_.end()) {
      const formula::Node& root = static_cast<const formula::CompiledFormula*>(def.get())->root;
      std::string text;
      if (from_.sheets || Portable(root, from_.names)) {
        const core::CellPos origin{clip_.src.r0 + static_cast<uint32_t>(clip_.cols ? at / clip_.cols : 0),
                                   clip_.src.c0 + static_cast<uint32_t>(clip_.cols ? at % clip_.cols : 0)};
        text = formula::ToR1C1(root, origin, from_.sheets ? from_.sheets : &no_sheets_);
      }
      it = texts_.emplace(def.get(), std::move(text)).first;
    }
    return it->second.empty() ? nullptr : &it->second;
  }

  const ClipData& clip_;
  const ClipSource& from_;
  NoSheets no_sheets_;
  std::vector<model::Style> styles_;
  std::unordered_map<model::Style, uint32_t, StyleHash> index_;
  std::unordered_map<const model::FormulaDef*, std::string> texts_;
};

class Reader {
 public:
  Reader(std::string_view bytes, model::StyleTable& styles, const formula::SheetResolver* sheets)
      : r_(bytes), size_(bytes.size()), table_(styles), sheets_(sheets ? sheets : &no_sheets_) {}

  bool Read(ClipData* out) {
    ClipData& c = *out;
    c = ClipData{};
    uint32_t n = 0;
    if (!r_.Map(&n)) return false;
    bool have_styles = false, have_cells = false;
    int64_t needs = 0;
    for (uint32_t i = 0; i < n; ++i) {
      int64_t key = 0, v = 0;
      if (!r_.Int(&key)) return false;
      switch (key) {
        case kVersion:
          if (!r_.Int(&v)) return false;
          break;
        case kNeeds:
          if (!r_.Int(&needs) || needs > kWritten) return false;
          break;
        case kRows:
          if (!r_.IntAs(&c.rows)) return false;
          break;
        case kCols:
          if (!r_.IntAs(&c.cols)) return false;
          break;
        case kSrc:
          if (!ReadRect(&c.src)) return false;
          break;
        case kArea:
          if (!ReadRect(&c.area)) return false;
          break;
        case kFlags:
          if (!r_.Int(&v)) return false;
          c.cut_down = (v & 1) != 0;
          c.carry_notes = (v & 2) != 0;
          c.cut = (v & 4) != 0;
          break;
        case kStyles: {
          uint32_t k = 0;
          if (!Count(&k)) return false;
          styles_.resize(k);
          for (model::Style& s : styles_) {
            if (!ReadCellStyle(r_, &s, table_)) return false;
          }
          have_styles = true;
          break;
        }
        case kCells:
          if (!have_styles || !ReadCells(&c)) return false;
          have_cells = true;
          break;
        case kLook: {
          uint32_t k = 0;
          if (!have_styles || !Count(&k)) return false;
          c.look.resize(k);
          for (model::Style& s : c.look) {
            int64_t at = 0;
            if (!r_.Int(&at) || at < 0 || static_cast<uint64_t>(at) >= styles_.size()) return false;
            s = styles_[static_cast<size_t>(at)];
          }
          break;
        }
        case kMerges: {
          uint32_t k = 0;
          if (!Count(&k)) return false;
          c.merges.resize(k);
          for (Rect& m : c.merges) {
            if (!ReadRect(&m)) return false;
          }
          break;
        }
        case kColWidths: {
          uint32_t k = 0;
          if (!Count(&k)) return false;
          c.col_widths.resize(k);
          for (int32_t& x : c.col_widths) {
            if (!r_.IntAs(&x)) return false;
          }
          break;
        }
        case kLineRows:
          if (!have_styles || !ReadLines(&c.line_rows)) return false;
          break;
        case kLineCols:
          if (!have_styles || !ReadLines(&c.line_cols)) return false;
          break;
        case kCrossRows:
          if (!have_styles || !ReadCross(&c.cross_rows)) return false;
          break;
        case kCrossCols:
          if (!have_styles || !ReadCross(&c.cross_cols)) return false;
          break;
        case kRich:
          if (!ReadRich(&c)) return false;
          break;
        case kLinks: {
          uint32_t k = 0;
          if (!Count(&k)) return false;
          c.links.resize(k);
          for (auto& [at, l] : c.links) {
            uint32_t m = 0;
            uint64_t idx = 0;
            if (!r_.Array(&m) || m != 4 || !r_.UInt(&idx) || !r_.Str(&l.address) || !r_.Str(&l.sub_address) || !r_.Str(&l.tip)) return false;
            at = static_cast<size_t>(idx);
          }
          break;
        }
        case kRules: {
          uint32_t k = 0;
          if (!Count(&k)) return false;
          c.rules.resize(k);
          for (ClipData::Rule& x : c.rules) {
            uint32_t m = 0;
            if (!r_.Array(&m) || m != 3 || !ReadCfRule(r_, &x.rule) || !r_.IntAs(&x.base.row) || !r_.IntAs(&x.base.col)) return false;
          }
          break;
        }
        case kNotes:
          if (!ReadNotes(&c)) return false;
          break;
        case kValidations: {
          uint32_t k = 0;
          if (!Count(&k)) return false;
          c.validations.resize(k);
          for (ClipData::Validation& x : c.validations) {
            uint32_t m = 0;
            if (!r_.Array(&m) || m != 3 || !ReadDvRule(r_, &x.rule) || !r_.IntAs(&x.base.row) || !r_.IntAs(&x.base.col)) return false;
          }
          break;
        }
        case kArrays: {
          uint32_t k = 0;
          if (!Count(&k)) return false;
          for (uint32_t a = 0; a < k; ++a) {
            uint32_t m = 0;
            Rect rect;
            std::string text;
            if (!r_.Array(&m) || m != 2 || !ReadRect(&rect) || !r_.Str(&text)) return false;
            if (auto f = Formula(text)) c.arrays.push_back(ClipData::ArrayPart{rect, std::move(f)});
          }
          break;
        }
        default:
          if (!r_.Skip()) return false;
          break;
      }
    }
    return have_cells && Sound(c);
  }

 private:
  // a count the bytes left can hold: a damaged length takes no memory
  bool Count(uint32_t* n) { return r_.Array(n) && *n <= size_ - std::min(size_, r_.pos()); }

  bool ReadRect(Rect* out) {
    uint32_t n = 0;
    return r_.Array(&n) && n == 4 && r_.IntAs(&out->r0) && r_.IntAs(&out->c0) && r_.IntAs(&out->r1) && r_.IntAs(&out->c1);
  }

  std::shared_ptr<const model::FormulaDef> Formula(const std::string& text) {
    auto it = formulas_.find(text);
    if (it == formulas_.end()) {
      std::shared_ptr<formula::CompiledFormula> def;
      formula::ParseResult pr = formula::Parse(text, core::CellPos{0, 0}, sheets_, /*r1c1=*/true, /*keep_order=*/true, /*stored=*/true);
      if (pr.ok) {
        def = std::make_shared<formula::CompiledFormula>();
        def->flags = formula::ComputeFlags(pr.root);
        def->key = formula::SerializeKey(pr.root);
        def->root = std::move(pr.root);
      }
      it = formulas_.emplace(text, std::move(def)).first;
    }
    return it->second;
  }

  bool ReadCells(ClipData* c) {
    uint32_t n = 0;
    if (!Count(&n) || uint64_t{c->rows} * c->cols != n || n > engine::kMaxCopyCells) return false;
    c->cells.resize(n);
    std::string text;
    for (ClipCell& cc : c->cells) {
      if (r_.Peek() == MsgType::Nil) {
        r_.Nil();
        continue;
      }
      uint32_t m = 0;
      int64_t style = -1;
      if (!r_.Array(&m) || m != 3 || !ReadCellValue(r_, &cc.value)) return false;
      if (r_.Peek() == MsgType::Nil) {
        r_.Nil();
      } else {
        if (!r_.Str(&text)) return false;
        cc.formula = Formula(text);
      }
      if (!r_.Int(&style) || style >= static_cast<int64_t>(styles_.size())) return false;
      if (style >= 0) {
        cc.style = styles_[static_cast<size_t>(style)];
        cc.has_style = true;
      }
    }
    return true;
  }

  bool ReadLines(ClipLines* l) {
    uint32_t n = 0, k = 0;
    if (!r_.Array(&n) || n != 2 || !r_.IntAs(&l->count) || !Count(&k)) return false;
    l->lines.resize(k);
    for (ClipLines::Line& x : l->lines) {
      uint32_t m = 0;
      int64_t style = -1;
      if (!r_.Array(&m) || m != 6 || !r_.IntAs(&x.off) || !r_.Bool(&x.sized) || !r_.IntAs(&x.size) || !r_.IntAs(&x.saved) || !r_.IntAs(&x.level) ||
          !r_.Int(&style) || style >= static_cast<int64_t>(styles_.size())) {
        return false;
      }
      x.style = style < 0 ? 0 : table_.Intern(styles_[static_cast<size_t>(style)]);
    }
    return true;
  }

  bool ReadCross(std::vector<std::pair<uint32_t, uint32_t>>* v) {
    uint32_t k = 0;
    if (!Count(&k)) return false;
    v->resize(k);
    for (auto& [at, id] : *v) {
      uint32_t m = 0;
      int64_t style = 0;
      if (!r_.Array(&m) || m != 2 || !r_.IntAs(&at) || !r_.Int(&style) || style < 0 || style >= static_cast<int64_t>(styles_.size())) return false;
      id = table_.Intern(styles_[static_cast<size_t>(style)]);
    }
    return true;
  }

  bool ReadRich(ClipData* c) {
    uint32_t k = 0;
    if (!Count(&k)) return false;
    c->rich.resize(k);
    for (auto& [at, rt] : c->rich) {
      uint32_t m = 0, runs = 0;
      uint64_t idx = 0;
      if (!r_.Array(&m) || m != 3 || !r_.UInt(&idx) || !r_.Str(&rt.text) || !Count(&runs)) return false;
      at = static_cast<size_t>(idx);
      rt.runs.resize(runs);
      for (model::RichRun& run : rt.runs) {
        if (!r_.Array(&m) || m != 9 || !r_.IntAs(&run.start) || !r_.Str(&run.font)) return false;
        double size = 0;
        if (!r_.Double(&size) || !r_.IntAs(&run.color) || !r_.IntAs(&run.bold) || !r_.IntAs(&run.italic) || !r_.IntAs(&run.strike) ||
            !r_.IntAs(&run.underline) || !r_.IntAs(&run.script)) {
          return false;
        }
        run.size = static_cast<float>(size);
      }
    }
    return true;
  }

  bool ReadNotes(ClipData* c) {
    uint32_t k = 0;
    if (!Count(&k)) return false;
    c->notes.resize(k);
    for (auto& [at, n] : c->notes) {
      uint32_t m = 0, replies = 0;
      if (!r_.Array(&m) || m != 9 || !r_.UInt(&at) || !r_.Str(&n.author) || !r_.Str(&n.text) || !r_.Bool(&n.threaded) || !r_.Double(&n.date) ||
          !r_.Bool(&n.resolved) || !Count(&replies)) {
        return false;
      }
      n.replies.resize(replies);
      for (model::NoteReply& rp : n.replies) {
        if (!r_.Array(&m) || m != 3 || !r_.Str(&rp.author) || !r_.Str(&rp.text) || !r_.Double(&rp.date)) return false;
      }
      model::CellNote::Look& lk = n.look;
      double size = 0;
      if (!r_.Bool(&n.visible) || !r_.Array(&m) || m != 13 || !r_.Double(&lk.w) || !r_.Double(&lk.h) || !r_.Double(&lk.dx) || !r_.Double(&lk.dy) ||
          !r_.Str(&lk.font_name) || !r_.Double(&size) || !r_.Bool(&lk.bold) || !r_.Bool(&lk.italic) || !r_.IntAs(&lk.font_color) ||
          !r_.IntAs(&lk.fill_color) || !r_.IntAs(&lk.line_color) || !r_.IntAs(&lk.halign) || !r_.IntAs(&lk.valign)) {
        return false;
      }
      lk.font_size = static_cast<float>(size);
    }
    return true;
  }

  // everything lies inside the block the cells make, as a copy's does: what a paste does with it reads no cell past it
  bool Sound(const ClipData& c) const {
    if (c.rows == 0 || c.cols == 0 || c.cols > core::kMaxCols) return c.rows == 0 && c.cols == 0 && c.cells.empty();
    const size_t n = c.cells.size();
    auto inside = [&](const Rect& x) { return x.r0 <= x.r1 && x.c0 <= x.c1 && x.r1 < c.rows && x.c1 < c.cols; };
    auto on_sheet = [](const Rect& x) { return x.r0 <= x.r1 && x.c0 <= x.c1 && x.r1 < core::kMaxRows && x.c1 < core::kMaxCols; };
    if (!on_sheet(c.src) || (!(c.area == Rect{}) && !on_sheet(c.area))) return false;
    if (!c.look.empty() && c.look.size() != n) return false;
    if (c.col_widths.size() > core::kMaxCols) return false;
    for (const Rect& m : c.merges) {
      if (!inside(m)) return false;
    }
    for (const auto& [at, rt] : c.rich) {
      if (at >= n) return false;
    }
    for (const auto& [at, l] : c.links) {
      if (at >= n) return false;
    }
    for (const auto& [at, note] : c.notes) {
      if ((at >> 16) >= c.rows || (at & 0xFFFF) >= c.cols) return false;
    }
    for (const ClipData::Rule& x : c.rules) {
      if (x.rule.ranges.empty() || x.base.row >= core::kMaxRows || x.base.col >= core::kMaxCols) return false;
      for (const Rect& a : x.rule.ranges) {
        if (!inside(a)) return false;
      }
    }
    for (const ClipData::Validation& x : c.validations) {
      if (x.rule.ranges.empty() || x.base.row >= core::kMaxRows || x.base.col >= core::kMaxCols) return false;
      for (const Rect& a : x.rule.ranges) {
        if (!inside(a)) return false;
      }
    }
    for (const ClipData::ArrayPart& a : c.arrays) {
      if (!inside(a.rect)) return false;
    }
    for (const ClipLines* l : {&c.line_rows, &c.line_cols}) {
      for (const ClipLines::Line& x : l->lines) {
        if (x.off >= l->count) return false;
      }
    }
    return true;
  }

  MsgReader r_;
  size_t size_;
  model::StyleTable& table_;
  NoSheets no_sheets_;
  const formula::SheetResolver* sheets_;
  std::vector<model::Style> styles_;
  std::unordered_map<std::string, std::shared_ptr<const model::FormulaDef>> formulas_;
};

}  // namespace

ClipSource ClipSourceOf(const model::Workbook& wb) {
  ClipSource src;
  src.styles = wb.styles.share();
  for (const model::NameDef& n : *wb.names) src.names.push_back(Lower(n.name));
  for (const auto& sh : wb.sheets) {
    for (const model::Table& t : *sh->tables) src.names.push_back(Lower(t.name));
  }
  std::sort(src.names.begin(), src.names.end());
  return src;
}

std::string ClipToBytes(const engine::ClipData& clip, const ClipSource& from) { return Writer(clip, from).Bytes(); }

bool ClipFromBytes(std::string_view bytes, model::StyleTable& styles, engine::ClipData* out, const formula::SheetResolver* sheets) {
  if (Reader(bytes, styles, sheets).Read(out)) return true;
  *out = engine::ClipData{};
  return false;
}

bool ClipDimsFromBytes(std::string_view bytes, engine::ClipData* out) {
  ClipData c;
  MsgReader r(bytes);
  uint32_t n = 0;
  if (!r.Map(&n)) return false;
  for (uint32_t i = 0; i < n; ++i) {
    int64_t key = 0, v = 0;
    uint32_t four = 0;
    if (!r.Int(&key) || key > kFlags) break;
    Rect* rect = key == kSrc ? &c.src : key == kArea ? &c.area : nullptr;
    if (rect) {
      if (!r.Array(&four) || four != 4 || !r.IntAs(&rect->r0) || !r.IntAs(&rect->c0) || !r.IntAs(&rect->r1) || !r.IntAs(&rect->c1)) return false;
      continue;
    }
    if (!r.Int(&v)) return false;
    if (key == kNeeds && v > kWritten) return false;
    if (key == kRows) c.rows = static_cast<uint32_t>(v);
    if (key == kCols) c.cols = static_cast<uint32_t>(v);
    if (key == kFlags) c.cut_down = (v & 1) != 0, c.carry_notes = (v & 2) != 0, c.cut = (v & 4) != 0;
  }
  auto on_sheet = [](const Rect& x) { return x.r0 <= x.r1 && x.c0 <= x.c1 && x.r1 < core::kMaxRows && x.c1 < core::kMaxCols; };
  if (c.rows == 0 || c.cols == 0 || c.cols > core::kMaxCols || uint64_t{c.rows} * c.cols > engine::kMaxCopyCells) return false;
  if (!on_sheet(c.src) || (!(c.area == Rect{}) && !on_sheet(c.area))) return false;
  *out = std::move(c);
  return true;
}

}  // namespace yc::io
