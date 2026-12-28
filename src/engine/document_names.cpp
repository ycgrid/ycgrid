// SPDX-License-Identifier: Apache-2.0
// document_names.cpp - defined names (named ranges): define, modify (renaming updates formulas), resolve to ranges, create from selection
#include "engine/document.h"
#include "core/i18n.h"
#include "engine/tile_iter.h"
#include "formula/numfmt.h"

#include <algorithm>
#include <tuple>
#include <functional>
#include <unordered_map>
#include <unordered_set>
#include <cctype>

namespace yc::engine {

using model::NameDef;
using model::Sheet;

bool ValidateName(std::string_view typed, std::string* error) {
  auto fail = [&](const char* m) {
    if (error) *error = m;
    return false;
  };
  if (typed.empty()) return fail(TR("The name can't be blank."));
  if (typed.size() > 255) return fail(TR("Names can be up to 255 characters."));
  // full-width letters, digits and marks are read as their half-width forms for the rules (Excel 16, measured
  // 2026-12-12, finder f27-17: full-width 1A, A1, rc, R1C1 and a name with full-width parentheses or ! were taken)
  std::string folded;
  folded.reserve(typed.size());
  for (size_t i = 0; i < typed.size(); ++i) {
    const unsigned char b0 = static_cast<unsigned char>(typed[i]);
    if (b0 == 0xEF && i + 2 < typed.size()) {
      const uint32_t cp = ((b0 & 0x0Fu) << 12) | ((static_cast<unsigned char>(typed[i + 1]) & 0x3Fu) << 6) | (static_cast<unsigned char>(typed[i + 2]) & 0x3Fu);
      if (cp >= 0xFF01 && cp <= 0xFF5E) {
        folded += static_cast<char>(cp - 0xFEE0);
        i += 2;
        continue;
      }
    }
    folded += typed[i];
  }
  const std::string_view name = folded;
  const unsigned char c0 = static_cast<unsigned char>(name[0]);
  if (!(std::isalpha(c0) || c0 == '_' || c0 == '\\' || c0 >= 0x80)) return fail(TR("A name must start with a letter, a CJK character, an underscore or a backslash."));
  core::CellPos p;
  // a cell past row 1,048,576 too (Z9999999): Excel takes it as a name, YCGrid's rows go on (docs/excel-parity-backlog.md)
  if (core::ParseCellA1(name, &p)) return fail(TR("A name can't be the same as a cell reference (e.g. A1, XFD100)."));
  std::string up(name);
  for (char& ch : up) ch = static_cast<char>(std::toupper(static_cast<unsigned char>(ch)));
  if (up == "R" || up == "C") return fail(TR("A name can't be R or C."));
  // and, as Excel refuses them: the logical values, Excel's future-function prefix, a backslash and one character
  if (up == "TRUE" || up == "FALSE" || up == "_XLFN" || up.rfind("_XLFN.", 0) == 0 || (up.size() == 2 && up[0] == '\\')) {
    return fail(TR("That name isn't valid."));
  }
  // R1C1 forms are not allowed either, nor what starts like one (R2, C3, R2C3, R2D2, C3PO: Excel's Names.Add refuses
  // them, measured), or formulas couldn't use the name
  if (formula::IsR1C1LikeName(name)) return fail(TR("A name can't be the same as an R1C1 reference."));
  // nor a space of any width: the ideographic space (U+3000) a Chinese IME types is refused as the ASCII one is
  // (Excel 16, measured 2026-11-28)
  if (name.find("\xE3\x80\x80") != std::string_view::npos) {
    return fail(TR("Names can only contain letters, digits, CJK characters, underscores, periods and backslashes (no spaces or operators)."));
  }
  for (char ch : name) {
    const unsigned char u = static_cast<unsigned char>(ch);
    if (u < 0x80 && !(std::isalnum(u) || ch == '_' || ch == '.' || ch == '\\' || ch == '?')) return fail(TR("Names can only contain letters, digits, CJK characters, underscores, periods and backslashes (no spaces or operators)."));
  }
  return true;
}

namespace {

std::string LowerStr(std::string_view s) {
  std::string out(s);
  for (char& ch : out) ch = static_cast<char>(std::tolower(static_cast<unsigned char>(ch)));
  return out;
}

// a union written without parentheses (=Data!$A$1,Data!$A$3), which Excel takes as a name's Refers To: the formula
// language reads a union only inside parentheses, so the name keeps it as ((Data!$A$1,Data!$A$3)), every place that
// reads names reading it as the union, and Refers To shows it without the two pairs again (a name typed with one pair
// keeps that pair, as in Excel). Only references can be joined (=Data!$A$1,5 is refused, as in Excel)
bool UnionRef(const formula::Node& n) {
  using formula::NK;
  if (n.kind == NK::Binary && n.op == ',') return n.kids.size() == 2 && UnionRef(n.kids[0]) && UnionRef(n.kids[1]);
  if (n.kind == NK::Paren) return n.kids.size() == 1 && UnionRef(n.kids[0]);
  return n.kind == NK::Ref || n.kind == NK::Name || n.kind == NK::Func || n.kind == NK::StructRef ||
         (n.kind == NK::Binary && (n.op == ':' || n.op == ' '));
}

bool WrapTopUnion(std::string_view body, const formula::SheetResolver* sheets, std::string* out) {
  const std::string inner = "(" + std::string(body) + ")";
  formula::ParseResult pr = formula::Parse(inner, core::CellPos{0, 0}, sheets);
  if (!pr.ok || pr.root.kind != formula::NK::Paren || pr.root.kids.size() != 1) return false;
  const formula::Node& u = pr.root.kids[0];
  if (u.kind != formula::NK::Binary || u.op != ',' || !UnionRef(u)) return false;
  *out = "(" + formula::ToA1(pr.root, core::CellPos{0, 0}, sheets) + ")";  // written as Excel writes it ('T3'!$A$1)
  return true;
}

bool IsIdentChar(unsigned char ch) { return std::isalnum(ch) || ch == '_' || ch == '.' || ch == '\\' || ch >= 0x80; }

// replace the name old with now where it appears as an identifier in formula text (strings, sheet names, function calls and Sheet!refs untouched)
std::string ReplaceNameToken(const std::string& f, const std::string& old, const std::string& now, bool* changed) {
  std::string out;
  out.reserve(f.size());
  const std::string lo = LowerStr(old);
  size_t i = 0;
  while (i < f.size()) {
    const char ch = f[i];
    if (ch == '"' || ch == '\'') {
      const char q = ch;
      size_t j = i + 1;
      while (j < f.size()) {
        if (f[j] == q) {
          if (j + 1 < f.size() && f[j + 1] == q) {
            j += 2;
            continue;
          }
          break;
        }
        ++j;
      }
      out.append(f, i, std::min(j + 1, f.size()) - i);
      i = j + 1;
      continue;
    }
    if (IsIdentChar(static_cast<unsigned char>(ch))) {
      size_t j = i;
      while (j < f.size() && IsIdentChar(static_cast<unsigned char>(f[j]))) ++j;
      const std::string tok = f.substr(i, j - i);
      const bool after_bang = i > 0 && f[i - 1] == '!';
      const bool sheet_prefix = j < f.size() && f[j] == '!';
      const bool call = j < f.size() && f[j] == '(';
      if (!after_bang && !sheet_prefix && !call && LowerStr(tok) == lo) {
        out += now;
        *changed = true;
      } else {
        out += tok;
      }
      i = j;
      continue;
    }
    out += ch;
    ++i;
  }
  return out;
}

}  // namespace

std::string ShownNameUnion(const std::string& refers_to, const formula::SheetResolver* sheets) {
  const size_t eq = !refers_to.empty() && refers_to[0] == '=' ? 1 : 0;
  std::string_view body = std::string_view(refers_to).substr(eq);
  if (body.size() < 5 || body.compare(0, 2, "((") != 0 || body.compare(body.size() - 2, 2, "))") != 0) return refers_to;
  formula::ParseResult pr = formula::Parse(body, core::CellPos{0, 0}, sheets);
  using formula::NK;
  if (!pr.ok || pr.root.kind != NK::Paren || pr.root.kids.size() != 1 || pr.root.kids[0].kind != NK::Paren ||
      pr.root.kids[0].kids.size() != 1)
    return refers_to;
  const formula::Node& u = pr.root.kids[0].kids[0];
  if (u.kind != NK::Binary || u.op != ',' || !UnionRef(u)) return refers_to;
  return refers_to.substr(0, eq) + std::string(body.substr(2, body.size() - 4));
}

// What decides the cells a name stands for: the names, the tables (a table's name alone is its data rows, and a
// name may read one) and the sheets. Asked at every calculation while a formula is steady, so everything that changes
// one of them is followed whatever path made the change (a name defined or deleted, rows inserted through its range,
// a table grown, Undo, a sheet deleted).
std::pair<uint64_t, uint64_t> Document::NamesState() const {
  struct Hash {
    uint64_t h = 1469598103934665603ull;
    void bytes(const void* p, size_t n) {
      const auto* b = static_cast<const unsigned char*>(p);
      for (size_t i = 0; i < n; ++i) h = (h ^ b[i]) * 1099511628211ull;
    }
    void text(std::string_view s) {
      bytes(s.data(), s.size());
      bytes("", 1);
    }
    void number(uint64_t v) { bytes(&v, sizeof v); }
  } names, tables;
  for (const NameDef& d : *wb_.names) {
    names.text(d.name);
    names.number(static_cast<uint64_t>(static_cast<int64_t>(d.sheet_scope)));
    names.text(d.refers_to);
  }
  for (const auto& sc : wb_.sheets) {
    names.number(sc->id);
    names.text(sc->name);
    for (const model::Table& t : *sc->tables) {
      tables.number(sc->id);
      tables.text(t.name);
      tables.number((uint64_t{t.range.r0} << 32) | t.range.r1);
      tables.number((uint64_t{t.range.c0} << 32) | t.range.c1);
      tables.number((t.header ? 1u : 0u) | (t.totals ? 2u : 0u));
      for (const auto& col : t.columns) tables.text(col.name);
    }
  }
  return {names.h, tables.h};
}

void Document::FollowNames() {
  if (!name_formulas_ && unresolved_tables_.empty()) {
    names_state_known_ = false;
    return;
  }
  const auto [names, tables] = NamesState();
  if (names_state_known_ && names == names_state_ && tables == tables_state_) return;
  // a table changed and nothing else: the formulas whose names follow no table keep what they wait for
  const bool all = !names_state_known_ || names != names_state_;
  // (and the formulas whose structured reference named no cells are asked again, whatever changed the tables)
  if (!names_state_known_ || tables != tables_state_) ReadTablesAgain();
  names_state_ = names;
  tables_state_ = tables;
  names_state_known_ = true;
  name_info_.clear();
  // the formulas that read through names wait, and wait at every calculation again until they are calculated
  for (auto it = steady_.begin(); it != steady_.end();) {
    if (!all && !it->second) {
      ++it;
      continue;
    }
    volatile_.insert(it->first);
    AddPending(it->first);
    it = steady_.erase(it);
  }
}

const Document::NameInfo& Document::NameInfoOf(std::string_view name, uint32_t scope, int depth) {
  std::string key = std::to_string(scope) + '!' + LowerStr(name);
  if (const auto it = name_info_.find(key); it != name_info_.end()) return it->second;
  NameInfo info;
  // the name as a formula on that sheet finds it (CalcHost::ResolveName): the sheet's own before the workbook's
  const std::string lo = LowerStr(name);
  const NameDef* found = nullptr;
  for (const NameDef& d : *wb_.names) {
    if (LowerStr(d.name) != lo) continue;
    if (d.sheet_scope == static_cast<int32_t>(scope)) {
      found = &d;
      break;
    }
    if (d.sheet_scope < 0 && !found) found = &d;
  }
  if (!found) {
    uint32_t ts = 0;
    if (lo == "print_area") {
      info.steady = false;  // (a sheet's print area: Page Setup isn't part of NamesState)
    } else if (const model::Table* t = model::FindTable(wb_, name, &ts)) {
      Rect r = t->Data();
      if (r.r0 > r.r1) r.r1 = r.r0;
      info.steady = info.by_table = true;
      info.refs.emplace_back(ts, r);
    } else {
      info.steady = info.by_table = true;  // no such name: #NAME? until a name or a table of that name comes
    }
  } else if (depth < 32) {
    std::string_view body = found->refers_to;
    if (!body.empty() && body[0] == '=') body.remove_prefix(1);
    const formula::ParseResult pr = formula::Parse(body, core::CellPos{0, 0}, this);
    if (!pr.ok) {
      info.steady = true;  // an error whatever the cells hold
    } else {
      // relative references reach other cells from each formula, and what a volatile function, OFFSET, INDIRECT or
      // a function of the user's gives is another matter: such a name's formulas wait at every calculation
      constexpr uint32_t kAlways = model::FormulaDef::kVolatile | model::FormulaDef::kUdf | model::FormulaDef::kStream;
      info.steady = !(formula::ComputeFlags(pr.root) & kAlways) && !formula::HasRelativeRef(pr.root);
      if (info.steady) {
        std::vector<formula::RefSpec> specs;
        formula::CollectRefSpecs(pr.root, &specs);
        for (const formula::RefSpec& spec : specs) {
          formula::ResolvedRef ref;
          if (!spec.lost_sheet && formula::ResolveRef(spec, core::CellPos{0, 0}, &ref)) {
            info.refs.emplace_back(ref.sheet < 0 ? scope : static_cast<uint32_t>(ref.sheet), ref.rect);
          }
        }
        // the names its text reads, asked on the same sheet
        std::vector<std::pair<std::string, int32_t>> inner;
        const std::function<void(const formula::Node&)> walk = [&](const formula::Node& x) {
          if (x.kind == formula::NK::Name) inner.emplace_back(x.str, x.ref.sheet);
          if (x.kind == formula::NK::StructRef) info.by_table = true;
          for (const formula::Node& k : x.kids) walk(k);
        };
        walk(pr.root);
        for (size_t i = 0; info.steady && i < inner.size(); ++i) {
          const NameInfo& sub = NameInfoOf(inner[i].first, inner[i].second >= 0 ? static_cast<uint32_t>(inner[i].second) : scope, depth + 1);
          info.steady = sub.steady;
          info.by_table = info.by_table || sub.by_table;
          info.refs.insert(info.refs.end(), sub.refs.begin(), sub.refs.end());
        }
        if (!info.steady) info.refs.clear();
      }
    }
  }
  return name_info_.emplace(std::move(key), std::move(info)).first->second;
}

// the formulas that use one of these names, or a name that reads one of them (at any depth, a LAMBDA's name as a
// function too), wait to be calculated with the volatile ones. Defining a name calculated every formula of the
// workbook: seconds a name on a workbook of hundreds of sheets (test_excel_macros' one instance, 5.5 s at 900 sheets)
void Document::MarkNameUsers(const std::vector<std::string>& changed) {
  // a formula with a name in it is a dynamic one and waits with the volatile ones; what is left to find is a LAMBDA's
  // name used as a function. Asked of the formulas first, not of every cell: beside sheets of 600,000 formulas each
  // name defined took 45 ms, and a script's 5,000 names minutes (feature walk f37-44)
  MarkAllVolatileDirty();
  std::vector<uint32_t> calls;
  for (uint32_t id = 1, n = wb_.formulas->size(); id <= n; ++id) {
    const formula::CompiledFormula* f = Formula(id);
    if (f && (f->flags & model::FormulaDef::kUdf)) calls.push_back(id);
  }
  if (calls.empty()) return;
  std::unordered_set<std::string> hit;
  auto base = [](std::string_view n) {  // Sheet1!qty is qty
    const size_t bang = n.rfind('!');
    return LowerStr(bang == std::string_view::npos ? n : n.substr(bang + 1));
  };
  for (const std::string& n : changed) hit.insert(base(n));
  std::function<bool(const formula::Node&)> uses = [&](const formula::Node& n) {
    if ((n.kind == formula::NK::Name || n.kind == formula::NK::Func) && hit.count(base(n.str))) return true;
    return std::any_of(n.kids.begin(), n.kids.end(), [&](const formula::Node& k) { return uses(k); });
  };
  for (bool grew = true; grew;) {
    grew = false;
    for (const auto& n : *wb_.names) {
      if (hit.count(base(n.name))) continue;
      const formula::ParseResult pr = formula::Parse(n.refers_to, core::CellPos{0, 0}, this);
      if (pr.ok && uses(pr.root)) hit.insert(base(n.name)), grew = true;
    }
  }
  std::unordered_set<uint32_t> users;  // a formula is shared by many cells: asked once
  for (const uint32_t id : calls) {
    if (uses(Formula(id)->root)) users.insert(id);
  }
  if (users.empty()) return;
  for (const auto& sp : wb_.sheets) {
    const Sheet& s = *sp;
    if (!s.has_used) continue;
    ForEachCellInTiles(s.meta, s.used, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
      const uint32_t id = t.formula[idx];
      if (id && users.count(id)) AddPending(Key(s.id, r, c));
    });
  }
}

namespace {

// a name's Refers To as it is kept: without its '=', a union of areas in parentheses (WrapTopUnion)
bool KeptNameDef(model::NameDef& def, const formula::SheetResolver* sheets, std::string* error) {
  if (!ValidateName(def.name, error)) return false;
  std::string_view body = def.refers_to;
  if (!body.empty() && body[0] == '=') body.remove_prefix(1);
  formula::ParseResult pr = formula::Parse(body, core::CellPos{0, 0}, sheets);
  std::string united;
  if (!pr.ok && WrapTopUnion(body, sheets, &united)) {
    def.refers_to = united;
  } else if (!pr.ok) {
    if (error) *error = TR("The formula in Refers To has an error: ") + pr.error;
    return false;
  } else {
    def.refers_to = std::string(body);
  }
  return true;
}

}  // namespace

int64_t Document::DefineNames(std::vector<model::NameDef> defs, std::vector<std::string>* errors) {
  // many names at once (Create from Selection over whole rows makes one a column, 16,384): the names are looked up
  // through one index and the formulas using them marked and calculated once; a name at a time walked every name for
  // each and took 42 s (macro_diff seed 706)
  if (defs.empty() || RefuseReadOnly()) return 0;
  std::unordered_map<std::string, size_t> at;
  auto key = [](int32_t scope, std::string_view name) { return std::to_string(scope) + '|' + LowerStr(name); };
  bool noted = false;
  std::vector<std::string> defined;
  for (model::NameDef& def : defs) {
    std::string err;
    if (!KeptNameDef(def, this, &err)) {
      if (errors) errors->push_back(def.name + TR(": ") + err);
      continue;
    }
    if (!noted) {
      NoteStructural();
      const auto& names = *wb_.names;
      for (size_t i = 0; i < names.size(); ++i) at.emplace(key(names[i].sheet_scope, names[i].name), i);
      noted = true;
    }
    auto& names = wb_.names.mut();
    defined.push_back(def.name);
    const auto [it, added] = at.emplace(key(def.sheet_scope, def.name), names.size());
    if (added) names.push_back(std::move(def));
    else names[it->second] = std::move(def);
  }
  if (defined.empty()) return 0;
  MarkNameUsers(defined);
  Recalc();
  wb_.dirty = true;
  return static_cast<int64_t>(defined.size());
}

bool Document::DefineName(model::NameDef def, std::string* error) {
  if (RefuseReadOnly()) return false;  // read-only mode: names stay as they are (the UI says why)
  if (!KeptNameDef(def, this, error)) return false;
  NoteStructural();
  auto& names = wb_.names.mut();
  bool found = false;
  for (auto& n : names) {
    if (n.sheet_scope == def.sheet_scope && LowerStr(n.name) == LowerStr(def.name)) {
      n = def;
      found = true;
    }
  }
  const std::string defined = def.name;
  if (!found) names.push_back(std::move(def));
  MarkNameUsers({defined});
  Recalc();
  wb_.dirty = true;
  return true;
}

bool Document::UpdateName(const std::string& old_name, int32_t old_scope, model::NameDef def, std::string* error) {
  if (RefuseReadOnly()) return false;
  auto& names = wb_.names.mut();
  auto it = std::find_if(names.begin(), names.end(), [&](const NameDef& n) { return n.sheet_scope == old_scope && LowerStr(n.name) == LowerStr(old_name); });
  if (it == names.end()) {
    if (error) *error = TR("Name not found: \"") + old_name + TR("\".");
    return false;
  }
  if (!ValidateName(def.name, error)) return false;
  std::string_view body = def.refers_to;
  if (!body.empty() && body[0] == '=') body.remove_prefix(1);
  formula::ParseResult pr = formula::Parse(body, core::CellPos{0, 0}, this);
  std::string united;
  if (!pr.ok && WrapTopUnion(body, this, &united)) {
    def.refers_to = united;
  } else if (!pr.ok) {
    if (error) *error = TR("The formula in Refers To has an error: ") + pr.error;
    return false;
  } else {
    def.refers_to = std::string(body);
  }
  const bool renamed = LowerStr(old_name) != LowerStr(def.name) || old_scope != def.sheet_scope;
  if (renamed) {
    for (const auto& n : names) {
      if (&n != &*it && n.sheet_scope == def.sheet_scope && LowerStr(n.name) == LowerStr(def.name)) {
        if (error) *error = TR("There's already a name \"") + def.name + TR("\".");
        return false;
      }
    }
  }
  NoteStructural();
  const std::string from = it->name;
  *it = def;
  // rename: update the formulas that use the name (like Excel). Workbook-level names skip sheets that have a sheet-level name of the same name
  if (LowerStr(from) != LowerStr(def.name)) {
    std::vector<uint32_t> sheets;
    for (const auto& sc : wb_.sheets) {
      const uint32_t sid = sc->id;
      if (old_scope >= 0 && static_cast<uint32_t>(old_scope) != sid) continue;
      if (old_scope < 0) {
        bool shadow = false;
        for (const auto& n : names) shadow = shadow || (n.sheet_scope == static_cast<int32_t>(sid) && LowerStr(n.name) == LowerStr(from));
        if (shadow) continue;
      }
      sheets.push_back(sid);
    }
    for (uint32_t sid : sheets) {
      const Sheet* s = S(sid);
      if (!s || !s->has_used) continue;
      std::vector<std::pair<core::CellPos, std::string>> edits;
      ForEachTileInRect(s->meta, s->used, [&](uint32_t rt, uint32_t ct, const model::MetaTile& t) {
        if (t.formula_count == 0) return;
        const uint32_t br = rt * model::kTileRows, bc = ct * model::kTileCols;
        for (uint32_t c = bc; c < bc + model::kTileCols; ++c) {
          for (uint32_t r = br; r < br + model::kTileRows; ++r) {
            if (!t.formula[model::TileIndex(r, c)]) continue;
            const std::string f = GetFormulaA1(sid, r, c);
            bool changed = false;
            std::string nf = ReplaceNameToken(f, from, def.name, &changed);
            if (changed) edits.push_back({core::CellPos{r, c}, nf.substr(1)});
          }
        }
      });
      for (const auto& [p, f] : edits) SetFormula(sid, p.row, p.col, f, nullptr, kSrcCalc | kSrcNoEvents);
    }
  }
  MarkNameUsers({from, def.name});
  Recalc();
  wb_.dirty = true;
  return true;
}

const model::NameDef* Document::FindName(std::string_view name, uint32_t current_sheet) const {
  const NameDef* wb_level = nullptr;
  const std::string lo = LowerStr(name);
  for (const auto& n : *wb_.names) {
    if (LowerStr(n.name) != lo) continue;
    if (n.sheet_scope == static_cast<int32_t>(current_sheet)) return &n;
    if (n.sheet_scope < 0) wb_level = &n;
  }
  return wb_level;
}

bool Document::ResolveNameRef(std::string_view name, uint32_t current_sheet, uint32_t* sheet, Rect* rect, std::string* error,
                              core::CellPos anchor) {
  // "Sheet!Name": the sheet-level name of that sheet
  std::string sname;
  std::string_view nm = name;
  uint32_t cur = current_sheet;
  std::string_view rest;
  if (core::SplitSheetRef(name, &sname, &rest) && !sname.empty()) {
    const int32_t id = FindSheet(sname);
    if (id < 0) {
      if (error) *error = TR("Sheet not found: \"") + sname + TR("\".");
      return false;
    }
    cur = static_cast<uint32_t>(id);
    nm = rest;
  }
  const NameDef* n = FindName(nm, cur);
  if (!n) {
    // the sheet's print area is its name Print_Area (Excel; finder f28-1: Range("Print_Area") raised)
    if (const Sheet* ps = S(cur); ps && Lower(std::string(nm)) == "print_area" && ps->page_setup->has_area) {
      *sheet = cur;
      *rect = ps->page_setup->area;
      return true;
    }
    if (error) *error = TR("Name not found: \"") + std::string(nm) + TR("\".");
    return false;
  }
  const uint32_t base = n->sheet_scope >= 0 ? static_cast<uint32_t>(n->sheet_scope) : cur;
  return EvaluateRef(base, formula::MoveRelativeText(n->refers_to, core::CellPos{0, 0}, anchor, this), sheet, rect, error);
}

std::vector<model::NameDef> Document::NamesFromSelection(uint32_t sheet, const Rect& r_in, bool top, bool left, bool bottom, bool right) const {
  std::vector<model::NameDef> out;
  const Sheet* s = S(sheet);
  if (!s) return out;
  // whole columns and rows end at the sheet's edge (a column's end marker named no cell, and B:B made no name; Excel 16 names
  // $B$2:$B$1048576, measured 2026-12-02)
  const Rect r{r_in.r0, r_in.c0, std::min(r_in.r1, s->row_limit - 1), std::min(r_in.c1, core::kMaxCols - 1)};
  const std::string q = core::QuoteSheetName(s->name) + "!";
  auto clean = [](const std::string& t) {
    // a character a name can't hold is dropped at the label's start and end and becomes an underscore inside it
    // (Price ($) -> Price, a(b) -> a_b, Qty (lots) -> Qty__lots, $A$1 -> A_1); ? stays, and a full-width or no-break
    // space is a space (Excel 16, measured 2026-12-10; feature walk f3-11 kept every one as an underscore)
    std::vector<std::pair<std::string, bool>> chars;  // each character, and whether a name holds it
    for (size_t i = 0; i < t.size();) {
      const unsigned char u = static_cast<unsigned char>(t[i]);
      const size_t n = std::min<size_t>(u < 0xC0 ? 1 : u < 0xE0 ? 2 : u < 0xF0 ? 3 : 4, t.size() - i);
      std::string ch = t.substr(i, n);
      i += n;
      const bool ok = n == 1 ? (std::isalnum(u) || u == '_' || u == '.' || u == '?') : (ch != "\xE3\x80\x80" && ch != "\xC2\xA0");
      chars.emplace_back(std::move(ch), ok);
    }
    size_t b = 0, e = chars.size();
    while (b < e && !chars[b].second) ++b;
    while (e > b && !chars[e - 1].second) --e;
    std::string o;
    for (size_t i = b; i < e; ++i) o += chars[i].second ? chars[i].first : std::string("_");
    if (o.empty() || o == "_") return std::string();  // a label of an underscore alone makes no name either (measured)
    const unsigned char f = static_cast<unsigned char>(o[0]);
    if (std::isdigit(f) || f == '.' || f == '?') return "_" + o;  // 1st -> _1st, ?x -> _?x
    // a label that starts as an R1C1 row or column with its number gets an underscore before it (R1, C1, C2R, R1C1C ->
    // _R1, _C1, _C2R, _R1C1C); one that reads as a cell or as R, C, RC one after it (Row1_, C_, RC_; measured)
    if ((f == 'R' || f == 'r' || f == 'C' || f == 'c') && o.size() > 1 && std::isdigit(static_cast<unsigned char>(o[1]))) return "_" + o;
    core::CellPos p;
    if (core::ParseCellA1(o, &p) || formula::IsR1C1LikeName(o)) o += "_";
    return o;
  };
  auto text = [&](uint32_t row, uint32_t col) {
    return DisplayTextOf(s->GetValue(row, col), wb_.styles->NumberFormat(wb_.styles->Get(s->GetStyle(row, col))));
  };
  auto a1 = [&](uint32_t r0, uint32_t c0, uint32_t r1, uint32_t c1) {
    return q + core::CellA1(r0, c0, true, true) + (r0 == r1 && c0 == c1 ? "" : ":" + core::CellA1(r1, c1, true, true));
  };
  const uint32_t dr0 = r.r0 + (top ? 1 : 0), dr1 = r.r1 - (bottom ? 1 : 0), dc0 = r.c0 + (left ? 1 : 0), dc1 = r.c1 - (right ? 1 : 0);
  if (dr0 > dr1 || dc0 > dc1) return out;
  // a number is no label: Excel makes no name for it (measured: 12 beside a row gives none), nor for an error value; a
  // date is named from the text it shows (2026/1/5 -> _2026_1_5), a percent or a time isn't (Excel 16, measured
  // 2026-12-10, f3-11)
  auto add = [&](uint32_t row, uint32_t col, std::string ref) {
    const auto v = s->GetValue(row, col);
    if (v.IsError()) return;
    if (v.IsNumeric() && !formula::FormatShowsDate(wb_.styles->NumberFormat(wb_.styles->Get(s->GetStyle(row, col))))) return;
    std::string label = clean(text(row, col));
    if (label.empty()) return;
    out.push_back(NameDef{label, ref, -1});
  };
  if (top) for (uint32_t c = dc0; c <= dc1; ++c) add(r.r0, c, a1(dr0, c, dr1, c));
  if (left) for (uint32_t row = dr0; row <= dr1; ++row) add(row, r.c0, a1(row, dc0, row, dc1));
  if (bottom) for (uint32_t c = dc0; c <= dc1; ++c) add(r.r1, c, a1(dr0, c, dr1, c));
  if (right) for (uint32_t row = dr0; row <= dr1; ++row) add(row, r.c1, a1(row, dc0, row, dc1));
  // a label in a corner names all the cells between (Excel 16, measured); the last definition of a name is the one kept
  for (const auto& [on, row, col] : {std::tuple{top && left, r.r0, r.c0}, {top && right, r.r0, r.c1}, {bottom && left, r.r1, r.c0}, {bottom && right, r.r1, r.c1}}) {
    if (on) add(row, col, a1(dr0, dc0, dr1, dc1));
  }
  return out;
}

int Document::ApplyNames(uint32_t sheet, const Rect& area, const std::vector<std::string>& names, const ApplyNamesOptions& o) {
  if (RefuseReadOnly(sheet)) return 0;
  const bool ignore_relative = o.ignore_relative;
  const Sheet* s = S(sheet);
  if (!s) return 0;
  // each name that is a plain reference: where it points (sheet, cells) and whether its address is absolute
  struct Target {
    std::string name;
    uint32_t sheet;
    Rect rect;
  };
  std::vector<Target> targets;
  for (const std::string& n : names) {
    // only names that are one reference (=Sheet1!$A$1:$B$3), as Excel's Apply Names
    const model::NameDef* def = FindName(n, sheet);
    if (!def) continue;
    std::string_view text = def->refers_to;
    while (!text.empty() && (text.front() == '=' || text.front() == ' ')) text.remove_prefix(1);
    std::string sname;
    std::string_view addr = text;
    uint32_t target_sheet = def->sheet_scope >= 0 ? static_cast<uint32_t>(def->sheet_scope) : sheet;
    if (core::SplitSheetRef(text, &sname, &addr) && !sname.empty()) {
      const int32_t id = FindSheet(sname);
      if (id < 0) continue;
      target_sheet = static_cast<uint32_t>(id);
    }
    Rect r{};
    if (!core::ParseRectA1(addr, &r)) continue;
    targets.push_back({def->name, target_sheet, r});
  }
  if (targets.empty()) return 0;
  // the formulas of the area (the used part of it)
  Rect a = area;
  if (s->has_used) {
    a.r1 = std::min(a.r1, s->used.r1);
    a.c1 = std::min(a.c1, s->used.c1);
  }
  std::vector<std::pair<core::CellPos, std::string>> out;
  std::vector<core::CellPos> cells;
  ForEachCellInTiles(s->meta, a, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t i) {
    if (t.formula[i]) cells.push_back(core::CellPos{r, c});
  });
  std::sort(cells.begin(), cells.end(), [](const core::CellPos& x, const core::CellPos& y) { return x.row != y.row ? x.row < y.row : x.col < y.col; });
  for (const auto& [r, c] : cells) {
    const formula::CompiledFormula* f = Formula(s->GetFormula(r, c));
    if (!f) continue;
    formula::Node root = f->root;
    bool changed = false;
    const core::CellPos origin{r, c};
    std::function<void(formula::Node&)> walk = [&](formula::Node& n) {
      if (n.kind == formula::NK::Ref && !n.ref.bad && !n.ref.spill && n.ref.sheet2 < 0) {
        formula::ResolvedRef rr;
        if (formula::ResolveRef(n.ref, origin, &rr)) {
          const uint32_t rs = rr.sheet < 0 ? sheet : static_cast<uint32_t>(rr.sheet);
          const bool absolute = n.ref.r0.abs && n.ref.c0.abs && (!n.ref.is_range || (n.ref.r1.abs && n.ref.c1.abs));
          for (const Target& t : targets) {
            if (t.sheet != rs || !(t.rect == rr.rect) || (!ignore_relative && !absolute)) continue;
            formula::Node name;
            name.kind = formula::NK::Name;
            name.str = t.name;
            n = std::move(name);
            changed = true;
            return;
          }
          // a range whose first or last cell has a name of its own: that end is named (Excel 16, measured:
          // =SUM(B2:C3) with Rate =$B$2 becomes =SUM(Rate:C3)), each end by its own $ when relative ones are kept
          if (n.ref.is_range && !n.ref.whole_rows && !n.ref.whole_cols) {
            const bool abs0 = n.ref.r0.abs && n.ref.c0.abs, abs1 = n.ref.r1.abs && n.ref.c1.abs;
            const Target* first = nullptr;
            const Target* last = nullptr;
            for (const Target& t : targets) {
              if (t.sheet != rs || !t.rect.IsCell()) continue;
              if (!first && t.rect.r0 == rr.rect.r0 && t.rect.c0 == rr.rect.c0 && (ignore_relative || abs0)) first = &t;
              if (!last && t.rect.r0 == rr.rect.r1 && t.rect.c0 == rr.rect.c1 && (ignore_relative || abs1)) last = &t;
            }
            if (first || last) {
              auto end_node = [&](const Target* t, bool second) {
                formula::Node x;
                if (t) {
                  x.kind = formula::NK::Name;
                  x.str = t->name;
                  return x;
                }
                x = n;
                x.ref.is_range = false;
                if (second) {
                  x.ref.r0 = n.ref.r1;
                  x.ref.c0 = n.ref.c1;
                }
                x.ref.r1 = x.ref.r0;
                x.ref.c1 = x.ref.c0;
                return x;
              };
              formula::Node repl;
              repl.kind = formula::NK::Binary;
              repl.op = ':';
              repl.kids.push_back(end_node(first, false));
              repl.kids.push_back(end_node(last, true));
              n = std::move(repl);
              changed = true;
              return;
            }
          }
          // Use row and column names: one cell no name covers exactly, where a name of a row of cells crosses a
          // name of a column of cells: "RowName ColumnName" (Excel's intersection operator); the name of the
          // formula's own column (or row) is left out with Omit column (row) name, and the other one is then read
          // in the formula's column (row) by implicit intersection (@)
          if (o.use_row_column && rr.rect.IsCell() && (ignore_relative || absolute)) {
            const Target* row_name = nullptr;
            const Target* col_name = nullptr;
            const uint32_t cr = rr.rect.r0, cc = rr.rect.c0;
            for (const Target& t : targets) {
              if (t.sheet != rs || t.rect.IsCell() || !t.rect.Contains(cr, cc)) continue;
              if (!row_name && t.rect.r0 == t.rect.r1) row_name = &t;
              if (!col_name && t.rect.c0 == t.rect.c1) col_name = &t;
            }
            if (row_name && col_name && row_name != col_name) {
              const bool same_sheet = rs == sheet;
              const bool omit_col = o.omit_column && same_sheet && origin.col == cc;
              const bool omit_row = o.omit_row && same_sheet && origin.row == cr;
              auto name_node = [](const std::string& nm) {
                formula::Node x;
                x.kind = formula::NK::Name;
                x.str = nm;
                return x;
              };
              formula::Node repl;
              if (omit_col && omit_row) {
                // the formula's own cell: nothing to name
              } else if (omit_col || omit_row) {
                repl.kind = formula::NK::Unary;
                repl.op = '@';
                repl.kids.push_back(name_node(omit_col ? row_name->name : col_name->name));
              } else {
                repl.kind = formula::NK::Binary;
                repl.op = ' ';
                repl.kids.push_back(name_node(o.row_first ? row_name->name : col_name->name));
                repl.kids.push_back(name_node(o.row_first ? col_name->name : row_name->name));
              }
              if (!(omit_col && omit_row)) {
                n = std::move(repl);
                changed = true;
                return;
              }
            }
          }
        }
      }
      for (formula::Node& k : n.kids) walk(k);
    };
    walk(root);
    if (changed) out.emplace_back(origin, formula::ToA1(root, origin, this));  // SetFormula takes it without "="
  }
  int done = 0;
  for (const auto& [p, text] : out) done += SetFormula(sheet, p.row, p.col, text) ? 1 : 0;
  return done;
}

}  // namespace yc::engine
