// SPDX-License-Identifier: Apache-2.0
// document_table.cpp - tables (ListObjects): create, resize, rename, convert to range, totals row, auto-expansion,
// calculated columns, header names and the formulas that refer to them
#include "engine/document.h"
#include "core/i18n.h"

#include "engine/tile_iter.h"
#include "model/ref_texts.h"

#include <algorithm>
#include <unordered_set>

namespace yc::engine {

using model::Sheet;
using model::Table;

namespace {

std::string UpperAscii(std::string_view a) {  // IEq's key
  std::string u(a);
  for (char& x : u) {
    if (x >= 'a' && x <= 'z') x = static_cast<char>(x - 32);
  }
  return u;
}

bool IEq(std::string_view a, std::string_view b) {
  if (a.size() != b.size()) return false;
  for (size_t i = 0; i < a.size(); ++i) {
    char x = a[i], y = b[i];
    if (x >= 'a' && x <= 'z') x = static_cast<char>(x - 32);
    if (y >= 'a' && y <= 'z') y = static_cast<char>(y - 32);
    if (x != y) return false;
  }
  return true;
}

// visit every structured reference of a formula
void ForEachStructRef(formula::Node& n, const std::function<void(formula::Node&)>& fn) {
  if (n.kind == formula::NK::StructRef) fn(n);
  for (auto& k : n.kids) ForEachStructRef(k, fn);
}
void ForEachStructRef(const formula::Node& n, const std::function<void(const formula::Node&)>& fn) {
  if (n.kind == formula::NK::StructRef) fn(n);
  for (const auto& k : n.kids) ForEachStructRef(k, fn);
}

// #REF!, what a reference to a deleted table or column becomes (=SUM(#REF!), as Excel writes it)
formula::Node RefError() {
  formula::Node n;
  n.kind = formula::NK::Err;
  n.err = core::Err::Ref;
  return n;
}

// the formula every data cell of a table column holds (a calculated column; skip: a row left out), or 0
uint32_t CalculatedFormula(const Sheet& s, uint32_t c, uint32_t r0, uint32_t r1, uint32_t skip = UINT32_MAX) {
  uint32_t id = 0;
  for (uint32_t r = r0; r <= r1; ++r) {
    if (r == skip) continue;
    const uint32_t f = s.GetFormula(r, c);
    if (!f || (id && f != id)) return 0;
    id = f;
  }
  return id;
}

// the row whose formula a calculated column goes on with: the formula more than half of the column's data cells hold
// (cells typed over are Excel's exceptions, the column stays calculated), or -1
int64_t CalculatedRow(const Sheet& s, uint32_t c, uint32_t r0, uint32_t r1) {
  std::unordered_map<uint32_t, std::pair<uint64_t, uint32_t>> held;  // formula -> cells, its last row
  for (uint32_t r = r0; r <= r1; ++r) {
    if (const uint32_t f = s.GetFormula(r, c)) {
      auto& h = held[f];
      ++h.first;
      h.second = r;
    }
  }
  for (const auto& [f, h] : held) {
    if (h.first * 2 > uint64_t{r1} - r0 + 1) return h.second;
  }
  return -1;
}

// a formula that may name a table: a structured reference, or a name alone (=ROWS(Table1))
bool MayNameTable(const formula::CompiledFormula* f, bool bare_names) {
  return f && (f->key.find("T'") != std::string::npos || (bare_names && f->key.find("N'") != std::string::npos));
}

}  // namespace

const Table* Document::TableAt(uint32_t sheet, uint32_t r, uint32_t c) const { return model::TableAt(wb_, sheet, r, c); }

const Table* Document::TableById(uint32_t sheet, uint32_t id) const {
  const Sheet* s = S(sheet);
  if (!s) return nullptr;
  for (const Table& t : *s->tables) {
    if (t.id == id) return &t;
  }
  return nullptr;
}

Table* Document::MutTable(uint32_t sheet, uint32_t id) {
  Sheet* s = M(sheet);
  if (!s) return nullptr;
  for (Table& t : s->tables.mut()) {
    if (t.id == id) return &t;
  }
  return nullptr;
}

int Document::ResolveStructRef(uint32_t sheet, const formula::Node& n, core::CellPos origin, uint32_t* out_sheet, Rect* out) const {
  return model::ResolveTableRef(wb_, sheet, n.str, static_cast<uint8_t>(n.op), n.kids.size() > 0 ? n.kids[0].str : std::string(),
                                n.kids.size() > 1 ? n.kids[1].str : std::string(), origin.row, origin.col, out_sheet, out);
}

void Document::AddTableDeps(uint64_t key, uint32_t sheet, core::CellPos origin, const formula::Node& root) {
  bool unresolved = false;
  ForEachStructRef(root, [&](const formula::Node& n) {
    uint32_t ts = sheet;
    Rect r;
    if (ResolveStructRef(sheet, n, origin, &ts, &r) == 0) deps_.Add(key, ts, r);
    else unresolved = true;
  });
  if (unresolved) unresolved_tables_.insert(key);
  else if (!unresolved_tables_.empty()) unresolved_tables_.erase(key);
}

void Document::ReadTablesAgain() {
  if (unresolved_tables_.empty()) return;
  const std::vector<uint64_t> cells(unresolved_tables_.begin(), unresolved_tables_.end());
  for (const uint64_t k : cells) {
    const Sheet* rs = S(KeySheet(k));
    const uint32_t fid = rs ? rs->GetFormula(KeyRow(k), KeyCol(k)) : 0;
    deps_.Remove(k);
    ForgetDynamic(k);
    if (!fid) continue;
    RegisterFormulaCell(KeySheet(k), KeyRow(k), KeyCol(k), fid, true);
    AddPending(k);
  }
}

void Document::ReadGrownTable(uint32_t sheet, const Rect& old) {
  // Those are the formulas that read the table's last row through a structured reference (a column of the table, the
  // table itself: the dependency index knows them on every sheet), and the formulas whose reference named no cells
  // (their own row of the table, under it until now: ReadTablesAgain). The others keep their registrations and their
  // values: every formula of the sheet was registered and calculated again for each row typed under a table, a third
  // of a second under 300,000 rows and seconds with formulas beside it
  MarkLate();  // (what waits to be marked is marked through the registrations it was noted with)
  RebuildSpillIndex();
  std::vector<uint64_t> cells;
  deps_.QueryRect(sheet, Rect{old.r1, old.c0, old.r1, old.c1}, [&](uint64_t k) { cells.push_back(k); });
  std::sort(cells.begin(), cells.end());
  cells.erase(std::unique(cells.begin(), cells.end()), cells.end());
  for (const uint64_t k : cells) {
    const Sheet* rs = S(KeySheet(k));
    const uint32_t fid = rs ? rs->GetFormula(KeyRow(k), KeyCol(k)) : 0;
    const formula::CompiledFormula* f = fid ? Formula(fid) : nullptr;
    if (!f || !RefInfoOf(fid, f).table) continue;  // (what reads the table through a name: FollowNames)
    deps_.Remove(k);
    ForgetDynamic(k);
    RegisterFormulaCell(KeySheet(k), KeyRow(k), KeyCol(k), fid, true);  // (it waits: register_pending_)
  }
  ReadTablesAgain();
}

bool Document::ValidTableName(std::string_view name, uint32_t except_id, std::string* error) const {
  std::string err;
  if (!ValidateName(name, &err)) {
    if (error) *error = err;
    return false;
  }
  for (const auto& sc : wb_.sheets) {
    for (const Table& t : *sc->tables) {
      if (t.id != except_id && IEq(t.name, name)) {
        if (error) *error = TR("A table with that name already exists.");
        return false;
      }
    }
  }
  for (const auto& n : *wb_.names) {
    if (IEq(n.name, name)) {
      if (error) *error = TR("A defined name with that name already exists.");
      return false;
    }
  }
  return true;
}

std::string Document::TableCantHold(uint32_t sheet, const Rect& rect, uint32_t table_id, bool merges) const {
  const Sheet* s = S(sheet);
  if (!s) return {};
  for (const Table& o : *s->tables) {
    if (o.id != table_id && o.range.Intersects(rect)) return TR("A table can't overlap another table.");
  }
  for (const Rect& m : *s->merges) {
    if (merges && m.Intersects(rect)) return TR("A table can't contain merged cells.");
  }
  // nor any of an array entered over several cells with Ctrl+Shift+Enter (Excel 16, measured: refused with this
  // message, part or all of it; a one-cell array is taken in): its header held the array's value as text, and the
  // array calculated it back to a number on open (doc_fuzz seed 10090004). SetArrayFormula refuses the other way round.
  for (const auto& [k, sp] : *s->spills) {
    if (sp.cse && !sp.rect.IsCell() && sp.rect.Intersects(rect)) return TR("Multi-cell array formulas aren't allowed in tables.");
  }
  return {};
}

std::string Document::NextTableName() const {
  // a workbook-wide count that never gives a number again, after an Unlist or a rename too (Excel 16, measured
  // 2026-12-10: Table1, Unlist, Table2, rename to Px, Table3; the 7th table made is Table7 though four remain; feature
  // walk f8-23 took the lowest free number). Not saved: a workbook opened again starts from the lowest free number
  for (int n = table_number_ + 1;; ++n) {
    const std::string name = TR("Table") + std::to_string(n);  // in the UI's language, as Excel's
    if (ValidTableName(name, 0, nullptr)) {
      table_number_ = n;
      return name;
    }
  }
}

void Document::SyncTableHeaders(uint32_t sheet) {
  if (syncing_tables_) return;
  Sheet* s = M(sheet);
  if (!s || s->tables->empty()) return;
  syncing_tables_ = true;
  const auto& tbl = *wb_.styles;
  std::vector<std::tuple<std::string, std::string, std::string>> renames;  // table, old column, new column
  std::vector<std::tuple<uint32_t, uint32_t, std::string>> writes;          // header cells to fill in
  bool renamed = false;
  for (Table& t : s->tables.mut()) {
    const uint32_t n = static_cast<uint32_t>(t.range.Cols());
    std::vector<model::TableColumn> cols(n);
    for (uint32_t j = 0; j < n && j < t.columns.size(); ++j) cols[j] = t.columns[j];
    std::vector<std::string> given(n);  // the names the headers hold
    std::vector<bool> not_text(n, false);  // a number, TRUE, an error or a formula: Excel makes the header that text
    for (uint32_t j = 0; j < n; ++j) {
      if (t.header) {
        const uint32_t hr = t.range.r0, hc = t.range.c0 + j;
        const Value& v = s->GetValue(hr, hc);
        const bool has_formula = s->GetFormula(hr, hc) != 0;
        // a formula written into a header becomes its value before it is calculated: =1+1 is "0", "0.00" in a 0.00 cell (Excel)
        given[j] = DisplayTextOf(has_formula && IsPending(Key(sheet, hr, hc)) ? Value::Number(0) : v, tbl.NumberFormat(tbl.Get(s->GetStyle(hr, hc))));
        not_text[j] = has_formula || (!v.IsEmpty() && !v.IsString());
        // the space a format leaves for a closing parenthesis isn't part of the name ($5 in $#,##0_) is "$5", measured)
        while (not_text[j] && !given[j].empty() && given[j].back() == ' ') given[j].pop_back();
      } else {
        given[j] = cols[j].name;
      }
    }
    std::vector<std::string> used;
    // Excel numbers blank headers (ColumnN) and repeated ones (a3) with one counter, each number tried once, skipping
    // the names any header of the table holds: a, a, , A, a2 are a, a3, Column4, A5, a2. The names are kept in sets
    // (a scan of every header for each try was quadratic over a table of 16,384 columns)
    int counter = 1;
    bool series = false;  // the column before was added and named by its series
    // a header that holds text keeps it, the first of each name; the others are named after them, in column order:
    // numbers, logicals and formulas (made text, keeping it when no text header holds it), blanks and repeated texts
    // (Excel 16, measured 2026-12-03, data_diff seed 905: 20, 202, '20 are 202, 2023, 20; 20, a, a, '20 are 202, a, a3,
    // 20). A header that isn't text doesn't keep its name from the others
    std::unordered_set<std::string> given_set, used_set;
    std::vector<bool> keeps(n, false);
    for (uint32_t j = 0; j < n; ++j) {
      if (!not_text[j] && !given[j].empty()) keeps[j] = given_set.insert(UpperAscii(given[j])).second;
    }
    auto taken = [&](const std::string& c) {
      const std::string u = UpperAscii(c);
      return given_set.count(u) != 0 || used_set.count(u) != 0;
    };
    for (uint32_t j = 0; j < n; ++j) {
      std::string name = given[j];
      bool generated = false;
      // a column added to the table, right of one that has a name, goes on with its series: Q1 is followed by Q2, 2021 by
      // 2022, Jan by Feb; a name the table has already gives the left one's with a number after it (h1, h2: h12 between)
      // (Excel 16, measured 2026-12-02: 350 tables, columns typed beside, pasted, resized and inserted; a header emptied and
      // those of a new table are ColumnN)
      const bool added = name.empty() && j > 0 && (j >= t.columns.size() || t.columns[j].name.empty()) &&
                         (series || (j - 1 < t.columns.size() && !t.columns[j - 1].name.empty()));
      series = false;
      if (added) {
        const std::string& left = used.back();
        name = NextFillText(left);
        if (!name.empty()) {
          series = generated = true;
          if (taken(name)) {
            counter = std::max(counter, 2);
            do name = left + std::to_string(counter++);
            while (taken(name));
          }
        }
      }
      if (name.empty()) {
        // the first ColumnN no header has (a column added to Name, Qty, Price is Column1)
        do name = TR("Column") + std::to_string(counter++);  // in the UI's language, as Excel's
        while (taken(name));
        generated = true;
      } else if (!generated && !keeps[j] && taken(name)) {
        // unique within the table
        const std::string base = name;
        counter = std::max(counter, 2);
        do name = base + std::to_string(counter++);
        while (taken(name));
        generated = true;
      }
      used.push_back(name);
      used_set.insert(UpperAscii(name));
      if (t.header && (generated || not_text[j])) writes.emplace_back(t.range.r0, t.range.c0 + j, name);
      if (j < t.columns.size() && !t.columns[j].name.empty() && t.columns[j].name != name) renames.emplace_back(t.name, t.columns[j].name, name);
      cols[j].name = name;
    }
    renamed = renamed || !(t.columns == cols);
    t.columns = std::move(cols);
  }
  for (const auto& [r, c, name] : writes) {
    if (S(sheet)->GetFormula(r, c)) {
      UnregisterFormulaCell(sheet, r, c);
      M(sheet)->SetFormula(r, c, 0);
    }
    M(sheet)->SetValue(r, c, Value::String(name));
    changes_.push_back(CellChange{sheet, Rect::Cell(r, c), kSrcCalc});
    // what reads the header reads the text now: =B1:C5*2 kept 0 from the header's formula until a reopen gave 4
    // from its text "02" (doc_fuzz seed 11051768)
    MarkDependentsOf(sheet, Rect::Cell(r, c));
  }
  // the style of headers a table grew over, now that they are text (AutoExpandTable)
  if (!grown_header_styles_.empty()) {
    std::vector<std::array<uint32_t, 4>> rest;
    for (const auto& g : grown_header_styles_) {
      if (g[0] != sheet) rest.push_back(g);
      else ApplyGrownHeaderStyle(g);
    }
    grown_header_styles_.swap(rest);
  }
  syncing_tables_ = false;
  // the edit that made the header text (a paste, a cut, a fill) undoes this too, with the whole version: the
  // columns' names and the cells written here aren't the cells it noted (doc_fuzz seeds 10280369, 10290940)
  if (renamed || !writes.empty()) NoteTouched();
  RenameTableColumns(renames);
}

void Document::RenameTableColumns(const std::vector<std::tuple<std::string, std::string, std::string>>& renames) {
  if (renames.empty()) return;
  if (renames.size() == 1) {
    const auto& [table, from, to] = renames[0];
    RewriteTableRefs(table, table, from, to);
    return;
  }
  // the renames together, at each reference, in one walk (a column inserted into a table of 16,384
  // columns renamed thousands of headers, each walking every formula and rebuilding the engine's index: minutes)
  std::function<bool(formula::Node&, const Table*)> fix = [&](formula::Node& n, const Table* here) {
    bool changed = false;
    if (n.kind == formula::NK::StructRef) {
      // each name a reference holds is renamed once, by the rename of the column it named: all the columns' names change
      // at once. Applied one after another, Qty -> Px then Px -> Px2 (the other column, given a number) took a reference
      // to Qty on to Px2, and =SUM(Tq[Qty]) summed the other column (feature walk f8-41; Excel 16 follows column B)
      for (size_t k = 0; k < 2 && k < n.kids.size(); ++k) {
        for (const auto& [table, from, to] : renames) {
          const bool mine = n.str.empty() ? (here && IEq(here->name, table)) : IEq(n.str, table);
          if (!mine || !IEq(n.kids[k].str, from)) continue;
          n.kids[k].str = to;
          changed = true;
          break;
        }
      }
      return changed;
    }
    for (auto& k : n.kids) changed = fix(k, here) || changed;
    return changed;
  };
  struct Fix {
    uint32_t sheet, r, c, id;
  };
  std::vector<Fix> fixes;
  for (const auto& sc : wb_.sheets) {
    const Sheet& sh = sc.get();
    sh.meta.ForEach([&](uint32_t rt, uint32_t ct, const model::MetaTile& tile) {
      if (tile.formula_count == 0) return;
      for (uint32_t idx = 0; idx < model::kTileCells; ++idx) {
        const uint32_t id = tile.formula[idx];
        if (!id) continue;
        const formula::CompiledFormula* f = Formula(id);
        if (!MayNameTable(f, false)) continue;
        const uint32_t r = rt * model::kTileRows + idx % model::kTileRows, c = ct * model::kTileCols + idx / model::kTileRows;
        formula::Node copy = f->root;
        if (fix(copy, model::TableAt(wb_, sh.id, r, c))) fixes.push_back(Fix{sh.id, r, c, InternFormula(std::move(copy))});
      }
    });
  }
  for (const Fix& fx : fixes) M(fx.sheet)->SetFormula(fx.r, fx.c, fx.id);
  if (!fixes.empty()) RebuildAll();
}

void Document::RewriteTableRefs(const std::string& old_table, const std::string& new_table, const std::string& old_col, const std::string& new_col) {
  // every formula that names the table (or, without a name, sits inside it) gets the new table / column name. An
  // empty new name means the table (old_col empty) or the column is gone: what points at it becomes #REF!, as in
  // Excel (=SUM(#REF!)). A change of the table itself also reaches its name alone (=ROWS(Table1)) and the reference
  // texts of defined names, rules and charts.
  const bool whole = old_col.empty();
  const bool gone = whole ? new_table.empty() : new_col.empty();
  // a name alone is the table's only while no defined name has that name
  const bool bare = whole && std::none_of(wb_.names->begin(), wb_.names->end(), [&](const model::NameDef& d) { return IEq(d.name, old_table); });
  std::function<bool(formula::Node&, const Table*)> fix = [&](formula::Node& n, const Table* here) {
    if (n.kind == formula::NK::StructRef) {
      const bool mine = n.str.empty() ? (here && IEq(here->name, old_table)) : IEq(n.str, old_table);
      if (!mine) return false;
      if (whole) {
        if (gone) {
          n = RefError();
          return true;
        }
        if (n.str.empty() || n.str == new_table) return false;
        n.str = new_table;
        return true;
      }
      bool changed = false;
      for (size_t k = 0; k < 2 && k < n.kids.size(); ++k) {
        if (!IEq(n.kids[k].str, old_col)) continue;
        if (gone) {
          n = RefError();
          return true;
        }
        n.kids[k].str = new_col;
        changed = true;
      }
      return changed;
    }
    if (bare && n.kind == formula::NK::Name && IEq(n.str, old_table)) {
      if (gone) n = RefError();
      else n.str = new_table;
      return true;
    }
    bool changed = false;
    for (auto& k : n.kids) changed = fix(k, here) || changed;
    return changed;
  };
  struct Fix {
    uint32_t sheet, r, c, id;
  };
  std::vector<Fix> fixes;
  for (const auto& sc : wb_.sheets) {
    const Sheet& sh = sc.get();
    sh.meta.ForEach([&](uint32_t rt, uint32_t ct, const model::MetaTile& tile) {
      if (tile.formula_count == 0) return;
      for (uint32_t idx = 0; idx < model::kTileCells; ++idx) {
        const uint32_t id = tile.formula[idx];
        if (!id) continue;
        const formula::CompiledFormula* f = Formula(id);
        if (!MayNameTable(f, bare)) continue;
        const uint32_t r = rt * model::kTileRows + idx % model::kTileRows, c = ct * model::kTileCols + idx / model::kTileRows;
        formula::Node copy = f->root;
        if (fix(copy, model::TableAt(wb_, sh.id, r, c))) fixes.push_back(Fix{sh.id, r, c, InternFormula(std::move(copy))});
      }
    });
  }
  for (const Fix& fx : fixes) M(fx.sheet)->SetFormula(fx.r, fx.c, fx.id);
  // names, rules and charts name the table in their texts (read at A1 and written back there). A column renamed by
  // its header is left to the cells: inserting or deleting columns renames them for a moment while they shift.
  bool texts = false;
  if (whole || gone) {
    const std::string low = Lower(old_table);
    ForEachReferenceText([&](std::string& text) {
      if (text.empty() || Lower(text).find(low) == std::string::npos) return;
      std::string_view t = text;
      const bool eq = t[0] == '=';
      if (eq) t.remove_prefix(1);
      formula::ParseResult pr = formula::Parse(t, core::CellPos{0, 0}, this);
      if (!pr.ok || !fix(pr.root, nullptr)) return;
      text = (eq ? "=" : "") + formula::ToA1(pr.root, core::CellPos{0, 0}, this);
      texts = true;
    });
  }
  if (!fixes.empty() || texts) RebuildAll();
}

uint32_t Document::AddTable(uint32_t sheet, const Rect& rect_in, bool has_headers, const std::string& style, std::string* error) {
  if (Refuse(sheet, nullptr, Allow::Never)) return 0;
  const Sheet* s = S(sheet);
  if (!s) return 0;
  Rect rect = rect_in;
  // the sheet's own rows and columns: whole columns given to the hard row limit (or the end marker) made a table of two
  // billion rows, whose calculated column a typed formula filled a row at a time (doc_fuzz --wide: 49 GB)
  rect.r1 = std::min(rect.r1, s->row_limit - 1);
  rect.c1 = std::min(rect.c1, s->col_limit - 1);
  if (rect.r0 > rect.r1 || rect.c0 > rect.c1) return 0;
  // merged cells it holds or cuts are unmerged, the table grown over all of them (Excel 16, measured 2026-12-02: B2:C3 or
  // A1:B1 merged in the list, A7:C7 below A1:C6 in A1:D8); they were refused
  bool merged = false;
  for (bool grew = true; grew;) {
    grew = false;
    for (const Rect& m : *s->merges) {
      if (!m.Intersects(rect)) continue;
      merged = true;
      if (rect.Contains(m)) continue;
      rect = rect.Union(m);
      grew = true;
    }
  }
  if (const std::string why = TableCantHold(sheet, Rect{rect.r0, rect.c0, std::max(rect.r1, rect.r0 + 1), rect.c1}, 0, false); !why.empty()) {
    if (error) *error = why;
    return 0;
  }
  // the sheet's AutoFilter (when no table holds it): a table over part of its list is refused, one over all of its
  // header row and columns takes it over, its criteria kept only when the table is exactly the filtered list, otherwise
  // dropped with the rows they hid shown (Excel 16, measured 2026-11-16 through ListObjects.Add)
  const model::AutoFilter& af = *s->autofilter;
  const bool af_free = af.on && std::none_of(s->tables->begin(), s->tables->end(), [&](const Table& t) { return TableOwnsSheetFilter(*s, t); });
  bool drop_filter = false;
  if (af_free && af.range.Intersects(rect)) {
    // it starts on the filter's header row and holds all of the list, with headers or without: A1:D7 over a list on A2:D7
    // is refused, and so is A2:E6 over A2:E7 (Excel 16, 32 layouts measured 2026-12-22, macro_diff seed 809; f1-26). The
    // rows the list was given: those its data grew it by may be left out (A1:E6 over A1:E6 grown to row 7, measured)
    if (rect.r0 != af.range.r0 || rect.r1 < std::min(af.range.r1, af.base_end) || rect.c0 > af.range.c0 || rect.c1 < af.range.c1) {
      if (error) *error = TR("This will change a filtered range on your worksheet. To complete this task, please remove AutoFilters.");
      return 0;
    }
    drop_filter = !has_headers || !(rect == af.range);
  }
  const Rect header_row{rect.r0, rect.c0, rect.r0, rect.c1};
  // the header row's insertion is asked before anything changes: refused after the rest, it left half a table
  if (!has_headers && RefuseInsertCells(sheet, header_row, true, drop_filter)) return 0;
  // when the row under the list holds something, everything under it moves down, and a merged cell the shift crosses
  // part of refuses the table (Excel 16, measured 2026-12-15, macro_diff seed 614: A6:D8 or B7:E7 merged under a list in
  // A1:C4 with A5:C5 filled; A6:C8 moves whole, and an empty row 5 leaves them where they are, f1-38)
  if (!has_headers && rect.r1 + 1 < S(sheet)->row_limit) {
    const Rect below{rect.r1 + 1, rect.c0, rect.r1 + 1, rect.c1};
    bool holds = false;
    ForEachCellInTiles(S(sheet)->values, below, [&](uint32_t, uint32_t, const model::ValueTile& vt, uint32_t i) { holds = holds || vt.Occupied(i); });
    ForEachCellInTiles(S(sheet)->meta, below, [&](uint32_t, uint32_t, const model::MetaTile& mt, uint32_t i) { holds = holds || mt.formula[i] != 0; });
    for (const Rect& m : *S(sheet)->merges) holds = holds || m.Intersects(below);
    if (holds) {
      for (const Rect& m : *S(sheet)->merges) {
        if (m.r0 > rect.r1 && m.c0 <= rect.c1 && m.c1 >= rect.c0 && (m.c0 < rect.c0 || m.c1 > rect.c1)) {
          if (error) *error = TR("We can't do that to a merged cell.");
          return 0;
        }
      }
    }
  }
  if (drop_filter) ClearAutoFilter(sheet);
  if (merged) Unmerge(sheet, rect);
  if (!has_headers) {
    // a header row is inserted above the data (Column1, Column2...), shifting the cells down; when the row under the
    // list is empty the list takes it and what lies further down stays (Excel 16, measured 2026-12-03: B8 under A1:D6
    // stayed in B8, B7 went to B8)
    bool below_empty = rect.r1 + 1 < S(sheet)->row_limit && rect.r1 + 1 < core::kMaxRows;
    if (below_empty) {
      const Rect below{rect.r1 + 1, rect.c0, rect.r1 + 1, rect.c1};
      ForEachCellInTiles(S(sheet)->values, below, [&](uint32_t, uint32_t, const model::ValueTile& vt, uint32_t i) { below_empty = below_empty && !vt.Occupied(i); });
      ForEachCellInTiles(S(sheet)->meta, below, [&](uint32_t, uint32_t, const model::MetaTile& mt, uint32_t i) { below_empty = below_empty && mt.formula[i] == 0; });
      for (const Rect& m : *S(sheet)->merges) below_empty = below_empty && !m.Intersects(below);
    }
    // what lies under the empty row doesn't move, merged cells there included: they are set aside while the insertion
    // and the deletion of the empty row pass under them (Excel 16, measured 2026-12-10: A6:D8 merged under a list in
    // A1:C4 stays merged; feature walk f1-38 unmerged it, the shift crossing part of it)
    std::vector<Rect> set_aside;
    if (below_empty) {
      for (const Rect& m : *S(sheet)->merges) {
        if (m.r0 > rect.r1 + 1 && m.c0 <= rect.c1 && m.c1 >= rect.c0) set_aside.push_back(m);
      }
      if (!set_aside.empty()) {
        NoteTouched();
        std::erase_if(M(sheet)->merges.mut(), [&](const Rect& m) { return std::find(set_aside.begin(), set_aside.end(), m) != set_aside.end(); });
      }
    }
    // the header row takes the formats of the list's first row under it, its conditional formats as rules of their own
    // and no validation, not what stands above it (Excel 16, measured 2026-12-19, macro_diff seed 717: a rule on A1 is
    // $A$1 and $A$2 after ListObjects.Add over A1:C4 without headers; bold and 0.00 on A2:C2 stay off a header in A3)
    if (!InsertCells(sheet, header_row, true, 2)) return 0;
    {
      ClipData first = Copy(sheet, Rect{header_row.r0 + 1, header_row.c0, header_row.r0 + 1, header_row.c1});
      first.carry_notes = true;     // a copy, whose rules are rules of their own...
      first.src_sheet = UINT32_MAX;  // ... never joined to the rule they came from, though they make one line with it
      Paste(sheet, header_row.r0, header_row.c0, first, PasteMode::Formats);
    }
    if (below_empty) {
      const Rect moved_down{rect.r1 + 2, rect.c0, rect.r1 + 2, rect.c1};  // the empty row, a row down now
      if (!RefuseDeleteCells(sheet, moved_down, true)) DeleteCells(sheet, moved_down, true);
      if (!set_aside.empty()) {
        auto& mm = M(sheet)->merges.mut();
        mm.insert(mm.end(), set_aside.begin(), set_aside.end());
      }
    }
    rect.r1 = std::min(rect.r1 + 1, S(sheet)->row_limit - 1);  // (whole columns stay the sheet's rows, as Excel's)
  }
  if (rect.r1 == rect.r0) {
    // a header only: one empty data row, the cells under it moved down when they hold something (Excel 16, measured
    // 2026-12-02: the row under it became its data)
    const Rect next{rect.r0 + 1, rect.c0, rect.r0 + 1, rect.c1};
    bool holds = false;
    ForEachCellInTiles(S(sheet)->values, next, [&](uint32_t, uint32_t, const model::ValueTile& vt, uint32_t i) { holds = holds || vt.Occupied(i); });
    ForEachCellInTiles(S(sheet)->meta, next, [&](uint32_t, uint32_t, const model::MetaTile& mt, uint32_t i) { holds = holds || mt.formula[i] != 0; });
    if (holds && !InsertCells(sheet, next, true)) return 0;
    rect.r1 += 1;
  }
  TakeSpillsUnder(sheet, rect);
  Table t;
  t.id = wb_.next_object_id++;
  t.name = NextTableName();
  t.range = rect;
  t.style = style.empty() ? "TableStyleMedium2" : style;
  t.columns.resize(rect.Cols());
  M(sheet)->tables.mut().push_back(t);
  NoteStructural();
  SyncTableHeaders(sheet);
  // the table gets the sheet's AutoFilter when the sheet has none
  if (!S(sheet)->autofilter->on) SetAutoFilter(sheet, rect);
  RebuildForSheet(sheet);
  changes_.push_back(CellChange{sheet, rect, kSrcUser});
  wb_.dirty = true;
  return t.id;
}

namespace {

// `own` with the formats every cell of column c in rows [r0, r1] shares: all of a style they share, else what each of
// them has of it (the number format, the font's parts, the fill, the alignment; not the borders)
uint32_t SharedColumnStyle(const model::Sheet& s, model::StyleTable& table, uint32_t c, uint32_t r0, uint32_t r1, uint32_t own) {
  const uint32_t first = s.GetStyle(r0, c);
  bool same = true;
  for (uint32_t r = r0 + 1; r <= r1 && same; ++r) same = s.GetStyle(r, c) == first;
  if (same) return first == 0 || first == model::kStyleOwnNormal ? own : first;
  const model::Style a = table.Get(first), plain;
  bool font = true, size = true, color = true, bold = true, italic = true, fill = true, align = true, number = true, lock = true;
  auto fills = [](const model::Style& x, const model::Style& y) {
    return x.fill_color == y.fill_color && x.pattern == y.pattern && x.pattern_color == y.pattern_color && x.gradient == y.gradient &&
           x.gradient_angle == y.gradient_angle && x.gradient_color2 == y.gradient_color2;
  };
  auto aligns = [](const model::Style& x, const model::Style& y) {
    return x.halign == y.halign && x.valign == y.valign && x.indent == y.indent && x.wrap == y.wrap && x.shrink == y.shrink && x.rotation == y.rotation;
  };
  uint32_t seen = first;
  for (uint32_t r = r0 + 1; r <= r1; ++r) {
    const uint32_t id = s.GetStyle(r, c);
    if (id == seen) continue;
    seen = id;
    const model::Style& x = table.Get(id);
    font = font && x.font_name == a.font_name;
    size = size && x.font_size == a.font_size;
    color = color && x.font_color == a.font_color;
    bold = bold && x.bold == a.bold;
    italic = italic && x.italic == a.italic;
    fill = fill && fills(x, a);
    align = align && aligns(x, a);
    number = number && x.numfmt == a.numfmt;
    lock = lock && x.locked == a.locked && x.hidden == a.hidden;
  }
  model::Style out = table.Get(own);
  if (font && a.font_name) out.font_name = a.font_name;
  if (size && a.font_size > 0) out.font_size = a.font_size;
  if (color && a.font_color != plain.font_color) out.font_color = a.font_color;
  if (bold && a.bold) out.bold = true;
  if (italic && a.italic) out.italic = true;
  if (fill && !fills(a, plain)) {
    out.fill_color = a.fill_color;
    out.pattern = a.pattern;
    out.pattern_color = a.pattern_color;
    out.gradient = a.gradient;
    out.gradient_angle = a.gradient_angle;
    out.gradient_color2 = a.gradient_color2;
  }
  if (align && !aligns(a, plain)) {
    out.halign = a.halign;
    out.valign = a.valign;
    out.indent = a.indent;
    out.wrap = a.wrap;
    out.shrink = a.shrink;
    out.rotation = a.rotation;
  }
  if (number && a.numfmt) out.numfmt = a.numfmt;
  if (lock && (a.locked != plain.locked || a.hidden != plain.hidden)) out.locked = a.locked, out.hidden = a.hidden;
  return out == table.Get(own) ? own : table.Intern(out);
}

}  // namespace

bool Document::ResizeTable(uint32_t sheet, uint32_t id, const Rect& asked, std::string* error, bool above_totals) {
  if (Refuse(sheet, nullptr, Allow::Never)) return false;
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  if (asked.r0 != t->range.r0 || asked.r1 <= asked.r0) {
    if (error) *error = TR("The headers must remain in the same row, and the table needs at least one data row.");
    return false;
  }
  // a range that ends above the totals row is the headers and the data: the totals row goes under it, and the rows it
  // leaves out move down a row, over the old totals row (Excel 16, measured 2026-12-10: A1:B4 of A1:B6 with its totals
  // in row 6 is A1:B5, the totals in row 5 and the last data row in row 6, what is under the table stays; a range that
  // ends on or past the totals row takes them as its last row). The totals were written over the last data row asked
  // for (feature walk f8-7)
  Rect rect = asked;
  if (above_totals && t->totals && asked.r1 < t->range.r1) rect.r1 = asked.r1 + 1;
  if (const std::string why = TableCantHold(sheet, rect, id); !why.empty()) {
    if (error) *error = why;
    return false;
  }
  const std::vector<ChartTableTie> chart_ties = ChartTableTies(sheet);  // (finder f23-5: a smaller table kept the chart's rows)
  const Rect old = t->range;
  const Table before = *t;
  NoteStructural();
  TakeSpillsUnder(sheet, rect);
  // columns left out of the table: what points at them is #REF! (Excel)
  for (uint32_t j = 0; j < before.columns.size(); ++j) {
    const uint32_t c = old.c0 + j;
    if ((c < rect.c0 || c > rect.c1) && !before.columns[j].name.empty()) RewriteTableRefs(before.name, before.name, before.columns[j].name, std::string());
  }
  // the totals row moves to the new last row with what it holds; the row it leaves is a data row now
  const uint32_t keep_c0 = std::max(old.c0, rect.c0), keep_c1 = std::min(old.c1, rect.c1);
  // formulas it leaves name it: [@Qty] under the table is Trades[@Qty] (Excel 16, measured 2026-12-02)
  std::vector<std::pair<core::CellPos, std::string>> named;
  ForEachCellInTiles(S(sheet)->meta, old, [&](uint32_t r, uint32_t c, const model::MetaTile& t, uint32_t idx) {
    if (!t.formula[idx] || rect.Contains(r, c)) return;
    if (before.totals && r == old.r1 && rect.r1 != old.r1 && c >= keep_c0 && c <= keep_c1) return;  // (the totals row moves with the table)
    const formula::CompiledFormula* f = Formula(t.formula[idx]);
    if (!f) return;
    formula::Node root = f->root;
    bool own = false;
    ForEachStructRef(root, [&](formula::Node& n) {
      if (n.str.empty()) n.str = before.name, own = true;
    });
    if (own) named.emplace_back(core::CellPos{r, c}, formula::ToA1(root, core::CellPos{r, c}, this));
  });
  for (const auto& [at, text] : named) SetFormula(sheet, at.row, at.col, text);
  // a header name the table made (Column1, Column2) leaves with its column: Excel empties the cell (Excel 16, measured
  // 2026-12-10: Resize from A1:E4 back to A1:C4 leaves D1:E1 empty; feature walk f8-24 left the names as text). A name
  // a person typed wasn't measured and stays
  if (before.header) {
    const std::string made = TR("Column");
    for (uint32_t c = old.c0; c <= old.c1; ++c) {
      if (c >= rect.c0 && c <= rect.c1) continue;
      const Value& v = S(sheet)->GetValue(old.r0, c);
      if (!v.IsString() || S(sheet)->GetFormula(old.r0, c)) continue;
      const std::string_view s = v.str();
      if (s.size() <= made.size() || s.substr(0, made.size()) != made) continue;
      if (s.substr(made.size()).find_first_not_of("0123456789") != std::string_view::npos) continue;
      ClearContents(sheet, Rect::Cell(old.r0, c), kSrcCalc);
    }
  }
  const bool move_totals = before.totals && rect.r1 != old.r1 && keep_c0 <= keep_c1;
  ClipData totals;
  if (move_totals) {
    totals = Copy(sheet, Rect{old.r1, keep_c0, old.r1, keep_c1});
    ClearContents(sheet, Rect{old.r1, keep_c0, old.r1, keep_c1}, kSrcCalc);
    if (above_totals && rect.r1 < old.r1) MoveCells(sheet, Rect{rect.r1, old.c0, old.r1 - 1, old.c1}, sheet, rect.r1 + 1, old.c0);
  }
  Table* m = MutTable(sheet, id);
  m->range = rect;
  // each column keeps its name and totals where it stays (the left edge may move)
  std::vector<model::TableColumn> cols(rect.Cols());
  for (uint32_t j = 0; j < cols.size(); ++j) {
    const int64_t from = int64_t{rect.c0} + j - old.c0;
    if (from >= 0 && from < static_cast<int64_t>(before.columns.size())) cols[j] = before.columns[static_cast<size_t>(from)];
  }
  m->columns = std::move(cols);
  SyncTableHeaders(sheet);
  FollowTableFilter(sheet, id, old);
  if (move_totals) Paste(sheet, rect.r1, keep_c0, totals);
  // calculated columns continue into the new data rows (Excel's Resize fills them), and so do the formats a column's
  // rows share (Excel 16, measured 2026-12-02)
  if (const Table* nt = TableById(sheet, id)) {
    const Rect od = before.Data(), nd = nt->Data();
    if (od.r0 <= od.r1 && nd.r1 > od.r1) {
      const Rect fresh{od.r1 + 1, std::max(nd.c0, od.c0), nd.r1, std::min(nd.c1, od.c1)};
      if (fresh.c0 <= fresh.c1 && fresh.Count() <= 1'000'000) {
        NoteFormat(sheet, fresh);
        Sheet* ms = M(sheet);
        for (uint32_t c = fresh.c0; c <= fresh.c1; ++c) {
          uint32_t was = UINT32_MAX, with = 0;  // (worked out once for the cells that look the same)
          for (uint32_t r = fresh.r0; r <= fresh.r1; ++r) {
            const uint32_t own = ms->GetStyle(r, c);
            if (own != was) with = SharedColumnStyle(*ms, wb_.styles.mut(), c, od.r0, od.r1, was = own);
            if (with != own) ms->ShowStyle(r, c, with);
          }
        }
      }
      for (uint32_t c = std::max(nd.c0, od.c0); c <= std::min(nd.c1, od.c1); ++c) {
        // (a column with empty data cells isn't a calculated column: finder / feature walk f1-23, as TableInsertRow)
        bool gaps = false;
        for (uint32_t r = od.r0; r <= od.r1 && !gaps; ++r) gaps = S(sheet)->IsEmptyCell(r, c);
        const int64_t from = gaps ? -1 : CalculatedRow(*S(sheet), c, od.r0, od.r1);
        if (from < 0) continue;
        const ClipData one = Copy(sheet, Rect::Cell(static_cast<uint32_t>(from), c));
        for (uint32_t r = od.r1 + 1; r <= nd.r1; ++r) {
          if (S(sheet)->IsEmptyCell(r, c)) Paste(sheet, r, c, one, PasteMode::Formulas);
        }
      }
    }
  }
  // a range over a column's data rows grows with them, as when the table grows by a write under it (Excel 16, measured
  // 2026-12-10: =SUM(B2:B4) beside the table is =SUM(B2:B6) after Resize to A1:B6; feature walk f8-10)
  {
    const uint32_t old_last = old.r1 - (before.totals ? 1 : 0), new_last = rect.r1 - (before.totals ? 1 : 0);
    if (new_last > old_last && rect.r0 == old.r0) {
      GrowRangesWithTable(sheet, old.r0, old_last, new_last, std::max(old.c0, rect.c0), std::min(old.c1, rect.c1), old.r0 + (before.header ? 1 : 0));
    }
  }
  FollowChartTableTies(chart_ties);
  const bool rows_under = rect.r0 == old.r0 && rect.c0 == old.c0 && rect.c1 == old.c1 && rect.r1 > old.r1 && !before.totals;
  if (rows_under && before.Data().r0 <= before.Data().r1) ReadGrownTable(sheet, old);
  else RebuildForSheet(sheet);
  changes_.push_back(CellChange{sheet, old.Union(rect), kSrcUser});
  wb_.dirty = true;
  return true;
}

bool Document::RenameTable(uint32_t sheet, uint32_t id, const std::string& name, std::string* error) {
  if (RefuseReadOnly(sheet)) return false;  // read-only mode: nothing of the table changes (it changed half)
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  if (IEq(t->name, name) && t->name == name) return true;
  if (!ValidTableName(name, id, error)) return false;
  const std::string old = t->name;
  MutTable(sheet, id)->name = name;
  NoteStructural();
  RewriteTableRefs(old, name, std::string(), std::string());
  // its slicers and the PivotTables made from it follow the new name
  for (auto& sc : wb_.sheets) {
    if (std::any_of(sc->slicers->begin(), sc->slicers->end(), [&](const model::Slicer& x) { return x.table == old; })) {
      for (auto& x : sc.mut().slicers.mut()) {
        if (x.table == old) x.table = name;
      }
    }
    if (std::any_of(sc->pivots->begin(), sc->pivots->end(), [&](const auto& p) { return IEq(p.src_table, old); })) {
      for (auto& p : sc.mut().pivots.mut()) {
        if (IEq(p.src_table, old)) p.src_table = name;
      }
    }
  }
  wb_.dirty = true;
  return true;
}

bool Document::DeleteTable(uint32_t sheet, uint32_t id, bool keep_look) {
  if (Refuse(sheet, nullptr, Allow::Never)) return false;
  if (!TableById(sheet, id)) return false;
  ClearTableFilter(sheet, id);  // the rows its own filter hid are shown
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  const Table copy = *t;
  NoteStructural();
  // Convert to Range shows the rows hidden inside the table's data, those hidden by hand too (Excel 16, measured
  // 2026-12-10: Rows(4) hidden, ListObjects.Add, Unlist shows row 4; feature walk f1-30 left it hidden)
  if (keep_look && copy.range.r1 > copy.range.r0) {
    const uint32_t r0 = copy.range.r0 + (copy.header ? 1 : 0), r1 = copy.range.r1;
    // (shown together: what reads hidden rows (SUBTOTAL) is asked once, HideLineRuns. A call for each run of them asked
    // every time: a table of 300,000 rows whose filter hid 120,000 runs took 5 s to convert)
    std::vector<std::pair<int64_t, bool>> show;
    for (const auto& e : S(sheet)->rows->Entries()) {
      if (e.size == 0 && e.index >= int64_t{r0} && e.index <= int64_t{r1}) show.emplace_back(e.index, false);
    }
    HideLineRuns(sheet, true, show);
  }
  if (!keep_look) {
    // ListObject.Delete (the cells go too): what pointed at the table is #REF!, as in Excel (=SUM(#REF!))
    RewriteTableRefs(copy.name, std::string(), std::string(), std::string());
  } else {
    // Convert to Range / Unlist: formulas that use the table's names become ordinary references
    const bool bare = std::none_of(wb_.names->begin(), wb_.names->end(), [&](const model::NameDef& d) { return IEq(d.name, copy.name); });
    struct Fix {
      uint32_t sheet, r, c, id;
    };
    std::vector<Fix> fixes;
    for (const auto& sc : wb_.sheets) {
      const Sheet& sh = sc.get();
      sh.meta.ForEach([&](uint32_t rt, uint32_t ct, const model::MetaTile& tile) {
        if (tile.formula_count == 0) return;
        for (uint32_t idx = 0; idx < model::kTileCells; ++idx) {
          const uint32_t fid = tile.formula[idx];
          const formula::CompiledFormula* f = fid ? Formula(fid) : nullptr;
          if (!MayNameTable(f, bare)) continue;
          const uint32_t r = rt * model::kTileRows + idx % model::kTileRows, c = ct * model::kTileCols + idx / model::kTileRows;
          formula::Node root = f->root;
          bool changed = false;
          auto absolute = [&](uint32_t ts, const Rect& rr, bool this_row) {
            formula::Node ref;
            ref.kind = formula::NK::Ref;
            // named with its sheet, its own too, as Excel 16 writes it (measured: [@Qty] becomes Sheet1!$C3)
            ref.ref.sheet = static_cast<int32_t>(ts);
            ref.ref.r0 = this_row ? formula::RefCoord{0, false} : formula::RefCoord{rr.r0, true};
            ref.ref.r1 = this_row ? formula::RefCoord{0, false} : formula::RefCoord{rr.r1, true};
            ref.ref.c0 = formula::RefCoord{rr.c0, true};
            ref.ref.c1 = formula::RefCoord{rr.c1, true};
            ref.ref.is_range = !rr.IsCell();
            return ref;
          };
          std::function<void(formula::Node&)> walk = [&](formula::Node& n) {
            if (n.kind == formula::NK::StructRef) {
              uint32_t ts = sh.id;
              Rect rr;
              const bool mine = n.str.empty() ? copy.range.Contains(r, c) && sh.id == sheet : IEq(n.str, copy.name);
              if (mine && ResolveStructRef(sh.id, n, core::CellPos{r, c}, &ts, &rr) == 0) {
                n = absolute(ts, rr, (static_cast<uint8_t>(n.op) & model::kItemThisRow) != 0);
                changed = true;
              } else if (mine && !copy.totals && (static_cast<uint8_t>(n.op) & model::kItemTotals) != 0) {
                // [#Totals] of a table without a totals row is the whole table's range (Excel 16, measured 2026-12-10;
                // feature walk f9-10 left tbl[#Totals] naming a table that no longer exists)
                n = absolute(sheet, copy.range, false);
                changed = true;
              }
              return;
            }
            if (bare && n.kind == formula::NK::Name && IEq(n.str, copy.name)) {
              // =ROWS(Table1): the data body
              Rect rr = copy.Data();
              if (rr.r0 > rr.r1) rr.r1 = rr.r0;
              n = absolute(sheet, rr, false);
              changed = true;
              return;
            }
            for (auto& k : n.kids) walk(k);
          };
          walk(root);
          if (changed) fixes.push_back(Fix{sh.id, r, c, InternFormula(std::move(root))});
        }
      });
    }
    for (const Fix& fx : fixes) M(fx.sheet)->SetFormula(fx.r, fx.c, fx.id);
  }
  // the look stays as cell formats
  if (keep_look) {
    // every cell takes the style's fill, font and lines (Excel keeps the whole look)
    if (const model::TableStyleDef* def = model::FindTableStyle(*wb_.store, copy.style)) {
      const model::TableStyleDef d = *def;
      // a cell's look depends on its row's place (header, totals, first or last data row, its stripe) and its column's:
      // cells alike take it in one rectangle. A cell at a time, a table over the whole sheet asked 17 billion cells
      const Rect all = copy.range, data = copy.Data();
      // a table across every column is one row's style a stripe; past 100,000 stripes (a table over the whole sheet,
      // a million rows' styles at 2 ms each) its inside data rows take one stripe's look at once
      const model::Sheet* ts = S(sheet);
      const bool all_width = ts && all.c0 == 0 && all.c1 >= ts->col_limit - 1;
      const bool stripes = copy.banded_rows && !(all_width && data.Rows() / static_cast<uint32_t>(std::max(1, d.row_stripe)) > 100000);
      auto row_key = [&](uint32_t r) {
        const uint32_t band = stripes && r >= data.r0 && r <= data.r1 ? 1 + ((r - data.r0) / static_cast<uint32_t>(std::max(1, d.row_stripe))) % 2 : 0;
        return (r == all.r0 ? 1u : 0u) | (r == all.r1 ? 2u : 0u) | (r == data.r0 ? 4u : 0u) | (r == data.r1 ? 8u : 0u) |
               (r >= data.r0 && r <= data.r1 ? 16u : 0u) | (band << 5);
      };
      auto col_key = [&](uint32_t c) {
        const uint32_t band = copy.banded_cols ? 1 + ((c - all.c0) / static_cast<uint32_t>(std::max(1, d.col_stripe))) % 2 : 0;
        return (c == all.c0 ? 1u : 0u) | (c == all.c1 ? 2u : 0u) | (band << 2);
      };
      auto runs = [](uint32_t lo, uint32_t hi, auto key) {
        std::vector<std::pair<uint32_t, uint32_t>> out;  // [first, last] of lines alike
        for (uint32_t i = lo; i <= hi; ++i) {
          if (out.empty() || key(i) != key(out.back().second)) out.emplace_back(i, i);
          else out.back().second = i;
        }
        return out;
      };
      const auto rows = runs(all.r0, all.r1, row_key);
      auto cols = runs(all.c0, all.c1, col_key);
      // columns whose look is the same in every kind of row are one rectangle (no first or last column emphasis, no
      // column stripes: the whole width at once)
      std::vector<uint32_t> kinds;  // a row of each kind
      for (const auto& rr : rows) {
        if (std::none_of(kinds.begin(), kinds.end(), [&](uint32_t k) { return row_key(k) == row_key(rr.first); })) kinds.push_back(rr.first);
      }
      auto looks = [&](uint32_t c) {
        std::vector<model::Style> v;
        for (const uint32_t r : kinds) {
          model::Style x;
          model::ApplyTableStyle(copy, d, r, c, &x);
          v.push_back(x);
        }
        return v;
      };
      std::vector<std::pair<uint32_t, uint32_t>> merged;
      std::vector<model::Style> last;
      for (const auto& cr : cols) {
        std::vector<model::Style> lk = looks(cr.first);
        if (!merged.empty() && lk == last) merged.back().second = cr.second;
        else merged.push_back(cr), last = std::move(lk);
      }
      for (const auto& rr : rows) {
        for (const auto& cr : merged) {
          const uint32_t r = rr.first, c = cr.first;  // (without the stripes, the run's first row gives its look)
          ModifyStyle(sheet, Rect{rr.first, cr.first, rr.second, cr.second}, [&](model::Style& x) { model::ApplyTableStyle(copy, d, r, c, &x); });
        }
      }
    } else if (copy.header) {
      ModifyStyle(sheet, Rect{copy.range.r0, copy.range.c0, copy.range.r0, copy.range.c1}, [](model::Style& x) { x.bold = true; });
    }
  }
  // its filter buttons go with it, the sheet's AutoFilter when the table had it (Excel 16, measured 2026-11-20:
  // AutoFilterMode is False after Unlist); left on, a table made there later over part of it was refused
  if (const Sheet* s = S(sheet); s && TableOwnsSheetFilter(*s, copy)) ClearAutoFilter(sheet);
  auto& tables = M(sheet)->tables.mut();
  tables.erase(std::remove_if(tables.begin(), tables.end(), [&](const Table& x) { return x.id == id; }), tables.end());
  RebuildForSheet(sheet);
  changes_.push_back(CellChange{sheet, copy.range, kSrcUser});
  wb_.dirty = true;
  return true;
}

void Document::ClearFilterIn(uint32_t sheet, const Rect& rect) {
  const Sheet* s = S(sheet);
  if (!s || !s->autofilter->on) return;
  const Rect f = s->autofilter->range;
  for (const Table& t : *s->tables) {
    if (TableOwnsSheetFilter(*s, t)) return;  // a table keeps its header, and its buttons
  }
  if (rect.Contains(Rect{f.r0, f.c0, f.r0, f.c1})) ClearAutoFilter(sheet);
}

void Document::ClearTablesIn(uint32_t sheet, const Rect& rect) {
  const Sheet* s = S(sheet);
  if (!s || s->tables->empty()) return;
  std::vector<uint32_t> whole;
  for (const Table& t : *s->tables) {
    if (rect.Contains(t.range)) whole.push_back(t.id);
  }
  for (const uint32_t id : whole) DeleteTable(sheet, id, false);
}

bool Document::UpdateTable(uint32_t sheet, uint32_t id, const std::function<void(Table&)>& fn) {
  if (RefuseReadOnly(sheet)) return false;  // read-only mode: nothing of the table changes (it changed half)
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  const Table before = *t;
  Table after = before;
  fn(after);
  after.id = before.id;
  after.name = before.name;
  after.range = before.range;
  // the row above taken by the header row is free, or cells are inserted; the row under the data taken by the totals
  // row, the same: both insertions are asked before anything changes, or a refused one let the headers or totals be
  // written over the cells in the way
  const auto room_above = [&](const Rect& r) {
    bool room = r.r0 > 0;
    if (room) {
      const Rect above{r.r0 - 1, r.c0, r.r0 - 1, r.c1};
      for (uint32_t c = r.c0; c <= r.c1 && room; ++c) room = S(sheet)->IsEmptyCell(above.r0, c);
      for (const Table& o : *S(sheet)->tables) room = room && (o.id == id || !o.range.Intersects(above));
    }
    return room;
  };
  const auto busy_below = [&](const Rect& r) {
    bool busy = false;
    for (uint32_t c = r.c0; c <= r.c1; ++c) busy = busy || !S(sheet)->IsEmptyCell(r.r1 + 1, c);
    return busy;
  };
  // whether the cells under the table can move a row: nothing that owns cells reaches into them from beside
  const auto shift_below = [&](const Rect& r) {
    const Sheet* sh = S(sheet);
    if (!sh->has_used || sh->used.r1 <= r.r1) return false;
    const Rect under{r.r1 + 1, r.c0, sh->row_limit - 1, r.c1};
    bool any = false;
    ForEachCellInTiles(sh->values, Rect{under.r0, under.c0, sh->used.r1, under.c1}, [&](uint32_t, uint32_t, const model::ValueTile& t, uint32_t i) { any = any || t.Occupied(i); });
    if (!any) return false;
    const auto part = [&](const Rect& o) { return o.Intersects(under) && !under.Contains(o); };
    for (const Table& t : *sh->tables) {
      if (t.id != id && part(t.range)) return false;
    }
    for (const Rect& m : *sh->merges) {
      if (part(m)) return false;
    }
    for (const auto& [k, sp] : *sh->spills) {
      if (part(sp.rect)) return false;
    }
    for (const auto& p : *sh->pivots) {
      if (p.has_output && p.output.Intersects(under)) return false;
    }
    if (sh->autofilter->on && !(sh->autofilter->range == before.range) && part(sh->autofilter->range)) return false;
    return true;
  };
  bool close_up = false;
  {
    const Rect& r = before.range;
    if (after.header && !before.header && !room_above(r) && RefuseInsertCells(sheet, Rect{r.r0, r.c0, r.r0, r.c1}, true)) return false;
    if (after.totals && !before.totals && busy_below(r) && RefuseInsertCells(sheet, Rect{r.r1 + 1, r.c0, r.r1 + 1, r.c1}, true)) return false;
  }
  NoteStructural();
  bool write_headers = false;
  // the header row (Excel's ShowHeaders): hidden, the table starts at its first data row and the header cells are
  // cleared (the column names stay); shown again, it takes the row above, made free when it isn't, and the names
  // come back
  if (after.header != before.header) {
    Rect r = before.range;
    if (!after.header) {
      ClearTableFilter(sheet, id);
      if (const Table* now = TableById(sheet, id)) after.filter = now->filter;
      if (S(sheet)->autofilter->on && S(sheet)->autofilter->range == before.range) ClearAutoFilter(sheet);
      ClearContents(sheet, Rect{r.r0, r.c0, r.r0, r.c1}, kSrcCalc);
      r.r0 += 1;
      if (r.r1 < r.r0) r.r1 = r.r0;
    } else {
      if (!room_above(r)) {
        if (!InsertCells(sheet, Rect{r.r0, r.c0, r.r0, r.c1}, true)) return false;  // the table moves down a row
        if (const Table* moved = TableById(sheet, id)) r = moved->range;
      }
      r.r0 -= 1;
      write_headers = true;
    }
    after.range = r;
  }
  // the totals row comes and goes with the row below the data
  if (after.totals != before.totals) {
    Rect r = after.range;
    if (after.totals) {
      // Excel's default: Total under the first column, and the last column summed when it holds numbers and nothing
      // else, counted otherwise: a text among its numbers, or no number at all (Excel 16, measured 2026-12-10; feature
      // walks f8-9, f1-36 summed a column of 1, x, 3)
      bool numbers = false, other = false;
      if (const Sheet* s = S(sheet)) {
        for (uint32_t rr = r.r0 + (after.header ? 1 : 0); rr <= r.r1 && !other; ++rr) {
          const Value& v = s->GetValue(rr, r.c1);
          if (v.IsNumeric()) numbers = true;
          else if (!v.IsEmpty()) other = true;
        }
      }
      // what is under the table moves down a row, also when the row right under it is empty (Excel 16, measured
      // 2026-12-01), and up again when the totals row goes
      if ((busy_below(r) || shift_below(r)) && !InsertCells(sheet, Rect{r.r1 + 1, r.c0, r.r1 + 1, r.c1}, true)) return false;
      r.r1 += 1;
      after.range = r;
      if (after.columns.size() == r.Cols() && !after.columns.empty()) {
        bool any = false;
        for (const auto& c : after.columns) any = any || c.totals_func || !c.totals_label.empty();
        if (!any) {
          after.columns.front().totals_label = "Total";
          after.columns.back().totals_func = numbers && !other ? 109 : 103;  // SUM or COUNTA
        }
      }
    } else {
      ClearContents(sheet, Rect{r.r1, r.c0, r.r1, r.c1});
      r.r1 -= 1;
      after.range = r;
      close_up = shift_below(before.range);
    }
  }
  *MutTable(sheet, id) = after;
  if (close_up) DeleteCells(sheet, Rect{after.range.r1 + 1, after.range.c0, after.range.r1 + 1, after.range.c1}, true);
  if (write_headers) {
    for (uint32_t j = 0; j < after.columns.size() && j < after.range.Cols(); ++j) {
      SetValue(sheet, after.range.r0, after.range.c0 + j, Value::String(after.columns[j].name), kSrcCalc);
    }
    SyncTableHeaders(sheet);
    if (after.filter_button && !S(sheet)->autofilter->on) SetAutoFilter(sheet, after.range);
  }
  // the totals row's cells are written when it comes, not at every change of the table: a formula typed into it
  // (=MAX(C3:C6)) was cleared by Banded Rows
  if (after.totals && !before.totals) WriteTotalsRow(sheet, id);
  RebuildForSheet(sheet);
  changes_.push_back(CellChange{sheet, before.range.Union(after.range), kSrcUser});
  wb_.dirty = true;
  return true;
}

void Document::WriteTotalsRow(uint32_t sheet, uint32_t id) {
  const Table* t = TableById(sheet, id);
  if (!t || !t->totals) return;
  const Table copy = *t;
  const uint32_t r = copy.range.r1;
  for (uint32_t j = 0; j < copy.columns.size(); ++j) {
    const auto& col = copy.columns[j];
    const uint32_t c = copy.range.c0 + j;
    if (col.totals_func) {
      std::string name = col.name;
      std::string esc;
      for (char ch : name) {
        if (ch == '[' || ch == ']' || ch == '#' || ch == '\'') esc += '\'';
        esc += ch;
      }
      // the table's own column, without its name, as Excel writes it: =SUBTOTAL(109,[Price])
      SetFormula(sheet, r, c, "SUBTOTAL(" + std::to_string(col.totals_func) + ",[" + esc + "])", nullptr, kSrcCalc);
      // shown in the column's number format, the one its data rows share (Excel 16, measured: under 0.00, $#,##0.00 or
      // 0% the totals cell takes it; a SUBTOTAL typed there infers none, so it is the totals row's own)
      const Rect d = copy.Data();
      const Sheet* ss = S(sheet);
      if (d.r0 <= d.r1 && ss && !wb_.styles->Get(ss->GetStyle(r, c)).numfmt) {
        const uint32_t fmt = wb_.styles->Get(ss->GetStyle(d.r0, c)).numfmt;
        bool shared = fmt != 0;
        for (uint32_t rr = d.r0 + 1; rr <= d.r1 && shared; ++rr) shared = wb_.styles->Get(ss->GetStyle(rr, c)).numfmt == fmt;
        if (shared) ModifyStyle(sheet, Rect::Cell(r, c), [fmt](model::Style& st) { st.numfmt = fmt; });
      }
    } else if (!col.totals_label.empty()) {
      SetValue(sheet, r, c, Value::String(col.totals_label), kSrcCalc);
    } else {
      ClearContents(sheet, Rect::Cell(r, c), kSrcCalc);
    }
  }
}

bool Document::SetTableTotal(uint32_t sheet, uint32_t id, uint32_t column, int func, const std::string& label) {
  if (RefuseReadOnly(sheet)) return false;  // read-only mode: nothing of the table changes (it changed half)
  Table* t = MutTable(sheet, id);
  if (!t || column >= t->columns.size()) return false;
  t->columns[column].totals_func = func;
  t->columns[column].totals_label = label;
  WriteTotalsRow(sheet, id);
  return true;
}

// a header a table grew over takes what its header row's shared style sets, over its own (AutoExpandTable)
void Document::ApplyGrownHeaderStyle(const std::array<uint32_t, 4>& g) {
  Sheet* ms = M(g[0]);
  if (!ms) return;
  const model::Style& sh = wb_.styles->Get(g[3]);
  model::Style st = wb_.styles->Get(ms->GetStyle(g[1], g[2]));
  const model::Style def{};
  if (sh.font_name != def.font_name) st.font_name = sh.font_name;
  if (sh.font_size != def.font_size) st.font_size = sh.font_size;
  if (sh.font_color != def.font_color) st.font_color = sh.font_color;
  if (sh.bold != def.bold) st.bold = sh.bold;
  if (sh.italic != def.italic) st.italic = sh.italic;
  if (sh.strike != def.strike) st.strike = sh.strike;
  if (sh.underline != def.underline) st.underline = sh.underline;
  if (sh.script != def.script) st.script = sh.script;
  if (sh.fill_color != def.fill_color || sh.pattern != def.pattern || sh.gradient != def.gradient) {
    st.fill_color = sh.fill_color, st.pattern = sh.pattern, st.pattern_color = sh.pattern_color;
    st.gradient = sh.gradient, st.gradient_angle = sh.gradient_angle, st.gradient_color2 = sh.gradient_color2;
  }
  for (int e = 0; e < model::kEdgeCount; ++e) {
    if (!(sh.border[e] == def.border[e])) st.border[e] = sh.border[e];
  }
  if (sh.halign != def.halign) st.halign = sh.halign;
  if (sh.valign != def.valign) st.valign = sh.valign;
  if (sh.indent != def.indent) st.indent = sh.indent;
  if (sh.wrap != def.wrap) st.wrap = sh.wrap;
  if (sh.shrink != def.shrink) st.shrink = sh.shrink;
  if (sh.rotation != def.rotation) st.rotation = sh.rotation;
  if (sh.numfmt != def.numfmt) st.numfmt = sh.numfmt;
  if (sh.locked != def.locked) st.locked = sh.locked;
  if (sh.hidden != def.hidden) st.hidden = sh.hidden;
  ms->ShowStyle(g[1], g[2], wb_.styles.mut().Intern(st));
}

// typing next to a table makes it bigger (Excel's AutoCorrect "include new rows and columns in table"); a block
// written below or right of it (a paste, Python's Range.Value) grows it once to take the whole block
void Document::ExtendList(uint32_t sheet, uint32_t r, uint32_t c) {
  const Sheet* s = S(sheet);
  if (!s || r < 2 || s->IsEmptyCell(r, c) || TableAt(sheet, r, c)) return;  // a table has rules of its own
  // the list: the columns the row above and the new row fill around the typed cell, and the rows above up to a blank
  // one, five at most. Only these rows are read: a CurrentRegion under a million-row list walked all of it per Enter
  auto filled = [&](uint32_t rr, uint32_t cc) { return !s->IsEmptyCell(rr, cc); };
  uint32_t c0 = c, c1 = c;
  while (c0 > 0 && c - c0 < 255 && (filled(r - 1, c0 - 1) || filled(r, c0 - 1))) --c0;
  while (c1 + 1 < core::kMaxCols && c1 - c < 255 && (filled(r - 1, c1 + 1) || filled(r, c1 + 1))) ++c1;
  auto row_empty = [&](uint32_t rr) {
    for (uint32_t cc = c0; cc <= c1; ++cc) {
      if (filled(rr, cc)) return false;
    }
    return true;
  };
  // nothing right above the typed cell: not the row under a list, whatever the row above holds beside it (B7 under
  // an empty B6 next to D2:D6 =B2*2, and A7 under an empty column A, extend nothing: Excel 16, measured by keys
  // 2026-12-08, key_diff seed 7956)
  if (!filled(r - 1, c) || row_empty(r - 1)) return;
  if (r + 1 < s->row_limit && !row_empty(r + 1)) return;  // typed inside a list: nothing extends
  uint32_t top = r - 1;
  while (top > 0 && r - top < 5 && !row_empty(top - 1)) --top;  // the five rows above, up to a blank one
  const Rect reg{top, c0, r, c1};
  // the typed cell's format: a run of three or more rows above that share one (A2:A4 bold over A5, A6: bold), the
  // nearest one; rows that differ in between break a run (A2, A4, A6 bold: none)
  // (a cell that shows a format already, its row's or column's too, keeps it: typed in bold column A under a plain list)
  if (s->GetStyle(r, c) == 0) {
    int64_t run = 0, run_end = -1;
    uint32_t style = 0;
    for (int64_t rr = int64_t{r} - 1; rr >= int64_t{top}; --rr) {
      const uint32_t st = s->GetStyle(static_cast<uint32_t>(rr), c);
      if (run > 0 && st == style) {
        ++run;
      } else {
        if (run >= 3) break;
        run = 1, style = st, run_end = rr;
      }
    }
    // and only to a value of the kind the run holds: a number or TRUE under bold names, a text under percents stays plain
    // (Excel 16, measured by keys 2026-12-12, finder f30-3: 8 of 20 such entries took the format)
    auto value_kind = [&](uint32_t rr) {
      const core::Value& v = s->GetValue(rr, c);
      return v.IsNumeric() ? 1 : v.IsString() ? 2 : v.IsBool() ? 3 : v.IsError() ? 4 : 0;
    };
    if (run >= 3 && style != 0 && value_kind(r) == value_kind(static_cast<uint32_t>(run_end))) {
      Paste(sheet, r, c, Copy(sheet, Rect::Cell(static_cast<uint32_t>(run_end), c)), PasteMode::Formats);
    }
  }
  // the formulas of the row above, into the row's empty cells, also in columns past empty ones (D2:D6, E2:E6 or
  // H2:H6 =B2*2 beside B2:B6 take B7's formula: measured as above); `used` bounds the walk
  uint32_t f0 = reg.c0, f1 = reg.c1;
  if (s->has_used) {
    f0 = std::max<uint32_t>(s->used.c0, c > 255 ? c - 255 : 0);
    f1 = std::min<uint32_t>(s->used.c1, std::min<uint32_t>(core::kMaxCols - 1, c + 255));
  }
  // under a table the row's formulas are the growth's to fill: filled here first, they were cells of the row besides the
  // typed one, and the table didn't grow (a trade typed under a table that looks its symbol up)
  const Table* above = TableAt(sheet, r - 1, c);
  if (above && (above->totals || r != above->range.r1 + 1)) above = nullptr;
  const uint32_t grow0 = above ? above->range.c0 : 1, grow1 = above ? above->range.c1 : 0;
  for (uint32_t k = std::min(f0, reg.c0); k <= std::max(f1, reg.c1); ++k) {
    s = S(sheet);
    if (k == c || (k >= grow0 && k <= grow1) || !s->IsEmptyCell(r, k)) continue;
    const uint32_t fid = s->GetFormula(r - 1, k);
    if (!fid) continue;
    uint32_t same = 0;
    for (uint32_t rr = top; rr < r; ++rr) same += s->GetFormula(rr, k) == fid ? 1 : 0;
    if (same < 4) continue;
    const formula::CompiledFormula* f = Formula(fid);
    if (!f) continue;
    // every cell of the new row it reads holds something (=B6*C6 waits for C6; $F$1 and other rows don't count), of the
    // kind the cell above holds: a text, TRUE or #N/A in B7 under numbers stops =B7*C7, a number under texts stops
    // =A7&"x", whatever the cells it doesn't read hold (Excel 16, measured by keys 2026-12-10, key_diff seed 7972)
    auto kind = [&](uint32_t rr, uint32_t cc) {
      const core::Value& v = s->GetValue(rr, cc);
      return v.IsNumeric() ? 1 : v.IsString() ? 2 : v.IsBool() ? 3 : v.IsError() ? 4 : 0;
    };
    bool ready = true, reads_row = false;
    formula::Node probe = f->root;
    formula::ForEachRef(probe, [&](formula::RefSpec& ref) {
      // a relative reference to another row (a running total =E6+B7, a previous price =C6) isn't extended (Excel 16,
      // measured by keys 2026-12-12; finder f17-17 wrote =E6+B7 under the list)
      if (ready && ref.HasCells() && ref.sheet < 0 && !ref.whole_cols &&
          ((!ref.r0.abs && ref.r0.v != 0) || (ref.is_range && !ref.r1.abs && ref.r1.v != 0))) {
        ready = false;
        return;
      }
      if (!ready || !ref.HasCells() || ref.sheet >= 0 || ref.whole_cols || ref.whole_rows || ref.r0.abs || ref.r0.v != 0) return;
      if (ref.is_range && (ref.r1.abs || ref.r1.v != 0)) return;
      const int64_t a = ref.c0.Resolve(k), b = ref.is_range ? ref.c1.Resolve(k) : a;
      reads_row = true;
      for (int64_t cc = std::min(a, b); cc <= std::max(a, b) && ready; ++cc) {
        // (and a formula there under a value stops it too: =+C3 in B7 under B6's 20 leaves D7 empty, Excel 16, measured by
        // keys 2026-12-15, key_diff seed 10101, filtered or not)
        if (cc < 0 || cc >= static_cast<int64_t>(core::kMaxCols) || s->IsEmptyCell(r, static_cast<uint32_t>(cc)) ||
            kind(r, static_cast<uint32_t>(cc)) != kind(r - 1, static_cast<uint32_t>(cc)) ||
            (s->GetFormula(r, static_cast<uint32_t>(cc)) != 0 && s->GetFormula(r - 1, static_cast<uint32_t>(cc)) == 0)) {
          ready = false;
        }
      }
    });
    // (and a formula that reads none of the new row isn't extended: =ROW() down D2:D6 leaves D7 empty when 5 is typed in
    // C7, Excel 16, measured by keys 2026-12-15, key_diff seed 11801)
    if (ready && reads_row) Paste(sheet, r, k, Copy(sheet, Rect::Cell(r - 1, k)), PasteMode::Formulas);
  }
}

void Document::NoteDeferredWrite(uint32_t sheet, const std::vector<Rect>& areas) {
  if (!S(sheet) || S(sheet)->tables->empty()) return;
  for (const Rect& a : areas) {
    if (deferred_growth_.size() < 4096) deferred_growth_.emplace_back(sheet, a);
    // (an area through a table's last row grows it by the rows under it: AutoExpandTable)
  }
}

void Document::DropDeferredGrowth() { deferred_growth_.clear(); }  // (a totals row a formula makes still comes)

void Document::NoteCalculatedColumns(uint32_t sheet, const std::vector<Rect>& areas, uint32_t skip_r, uint32_t skip_c) {
  const Sheet* s = S(sheet);
  if (!s || s->tables->empty() || !defer_table_growth) return;
  std::vector<core::CellPos> whole;
  for (const Table& t : *s->tables) {
    const Rect d = t.Data();
    if (d.r0 > d.r1) continue;
    // the table's columns and the few a growth beside it may add (the cells written right of it)
    const uint32_t c_last = std::min<uint32_t>(core::kMaxCols - 1, t.range.c1 + 64);
    for (uint32_t c = t.range.c0; c <= c_last; ++c) {
      uint64_t n = 0;
      uint32_t at = 0;
      for (const Rect& a : areas) {
        if (c < a.c0 || c > a.c1) continue;
        const uint32_t r0 = std::max(a.r0, d.r0), r1 = std::min(a.r1, d.r1);
        if (r0 > r1) continue;
        n += r1 - r0 + 1;
        at = r0;
      }
      if (n >= 2 && n == uint64_t{d.r1} - d.r0 + 1 && c <= t.range.c1 && s->GetFormula(d.r0, c)) {
        if (whole.size() < 4096) whole.push_back(core::CellPos{d.r0, c});
        continue;
      }
      if (n != 1 || (at == skip_r && c == skip_c) || !s->GetFormula(at, c)) continue;
      if (deferred_calc_.size() < 4096) deferred_calc_.emplace_back(sheet, core::CellPos{at, c});
    }
  }
  // one column is a Calculated Column step of its own, several are filled in the entry's step (Excel 16, measured by
  // keys 2026-12-14: =A1*2 Ctrl+Entered over C2:D6 from D4 is =#REF!*2 in both columns, and one Ctrl+Z gives back all)
  if (whole.size() == 1) {
    deferred_calc_whole_.emplace_back(sheet, whole[0]);
  } else {
    for (const core::CellPos& p : whole) FillCalculatedColumn(sheet, p.row, p.col, true, true);
  }
}

void Document::GrowDeferredTables() {
  defer_table_growth = false;
  const std::vector<std::pair<uint32_t, core::CellPos>> calc = std::move(deferred_calc_);
  deferred_calc_.clear();
  const std::vector<std::pair<uint32_t, core::CellPos>> whole = std::move(deferred_calc_whole_);
  deferred_calc_whole_.clear();
  std::vector<std::pair<uint32_t, Rect>> list = std::move(deferred_growth_);
  deferred_growth_.clear();
  std::vector<std::pair<uint32_t, Rect>> totals = std::move(deferred_totals_);
  deferred_totals_.clear();
  // the formulas one action wrote along a row under a table (AutoSum over C7:D7) make the totals row together: taken one
  // by one, each saw the other in its row and none made it
  for (size_t i = 0; i < totals.size(); ++i) {
    for (size_t j = i + 1; j < totals.size();) {
      if (totals[j].first == totals[i].first && totals[j].second.r0 == totals[i].second.r0 && totals[j].second.r1 == totals[i].second.r1) {
        totals[i].second = totals[i].second.Union(totals[j].second);
        totals.erase(totals.begin() + static_cast<std::ptrdiff_t>(j));
      } else {
        ++j;
      }
    }
  }
  // a formula Ctrl+Entered into the one cell under a table makes its totals row, as Enter does: the fill over that
  // cell noted the same write as data, which grew the table by a data row first and filled its calculated columns
  // there (Excel 16, measured by keys: =A1*2 Ctrl+Entered in A7 under A1:D6 leaves D7 empty, key case 5608)
  std::erase_if(list, [&](const auto& g) {
    return std::any_of(totals.begin(), totals.end(), [&](const auto& tt) { return tt.first == g.first && tt.second.Contains(g.second); });
  });
  if (!list.empty()) GrowTables(list);
  if (!totals.empty()) {
    Begin(TR("Table AutoExpansion"));
    for (const auto& [sheet, w] : totals) AutoExpandTable(sheet, w, /*formula=*/true);
    Commit();
  }
  if (calc.empty() && whole.empty()) return;
  // the entry is calculated before the column is filled, as Excel's own step comes after it: Undo of the fill gives
  // back the typed cell as it showed, a circular reference's 0, not the value it held before the entry (Excel 16,
  // measured by keys 2026-12-14, key_diff seed 8801)
  SettleForRead();
  Begin(TR("Calculated Column"));
  // (each copy an entry of its own: one that reads a circular reference shows 0, as typed. Excel 16, measured by keys
  // 2026-12-15, key_diff seed 10401: =A1&B1 typed in D2 of a table whose B2 =SUM(B2:B4) reads itself shows 0 in D3, not
  // D2's NameQty; the typed cell, calculated before the fill, was no longer one just entered)
  fill_as_typed_ = true;
  for (const auto& [sheet, p] : calc) FillCalculatedColumn(sheet, p.row, p.col);
  for (const auto& [sheet, p] : whole) FillCalculatedColumn(sheet, p.row, p.col, true, true);
  fill_as_typed_ = false;
  Commit();
}

void Document::GrowTables(const std::vector<std::pair<uint32_t, Rect>>& list_in) {
  // the cells one action wrote side by side grow the table once: AutoSum over E5:XFD5 under a table noted 16,380
  // totals, each grew the table on its own with a rebuild of the dependency index, and the step took half a minute
  // (key case 12761)
  std::vector<std::pair<uint32_t, Rect>> list = list_in;
  std::sort(list.begin(), list.end(), [](const auto& a, const auto& b) {
    return std::tie(a.first, a.second.r0, a.second.r1, a.second.c0, a.second.c1) < std::tie(b.first, b.second.r0, b.second.r1, b.second.c0, b.second.c1);
  });
  std::vector<std::pair<uint32_t, Rect>> merged;
  for (const auto& [sheet, w] : list) {
    if (!merged.empty() && merged.back().first == sheet && merged.back().second.r0 == w.r0 && merged.back().second.r1 == w.r1 &&
        w.c0 <= merged.back().second.c1 + 1) {
      merged.back().second.c1 = std::max(merged.back().second.c1, w.c1);
    } else {
      merged.emplace_back(sheet, w);
    }
  }
  list = std::move(merged);
  Begin(TR("Table AutoExpansion"));
  // the cells the write wrote are its own, whichever of its parts noted them (Ctrl+Enter: the active cell, then the
  // fill over the others): listed once a sheet (the list is sorted by sheet), not once for each of them
  std::vector<Rect> written;
  std::vector<std::pair<uint32_t, bool>> split;
  growth_split_ = &split;
  for (size_t i = 0; i < list.size(); ++i) {
    const uint32_t sheet = list[i].first;
    if (i == 0 || list[i - 1].first != sheet) {
      written.clear();
      split.clear();
      for (size_t k = i; k < list.size() && list[k].first == sheet; ++k) written.push_back(list[k].second);
    }
    growth_written_ = &written;
    AutoExpandTable(sheet, list[i].second);
    growth_written_ = nullptr;
  }
  growth_split_ = nullptr;
  Commit();
}

void Document::GrowTablesOver(uint32_t sheet, const Rect& w) {
  const Sheet* s = S(sheet);
  if (!s || s->tables->empty()) return;
  for (const Table& t : *s->tables) {
    const Rect& r = t.range;
    Rect band;
    if (!t.totals && w.c0 >= r.c0 && (w.c1 <= r.c1 || (w.r0 <= r.r1 && w.c0 <= r.c1)) && w.r0 >= r.r0 && w.r0 <= r.r1 + 1 && w.r1 > r.r1) {
      band = Rect{r.r1 + 1, w.c0, std::min(w.r1, s->row_limit - 1), std::min(w.c1, r.c1)};
    } else if (w.r0 >= r.r0 && w.r1 <= r.r1 && w.c0 >= r.c0 && w.c0 <= r.c1 + 1 && w.c1 > r.c1) {
      band = Rect{w.r0, r.c1 + 1, w.r1, std::min(w.c1, core::kMaxCols - 1)};
    } else {
      continue;
    }
    // blank cells grow nothing; a row of nothing but formulas under it is its totals row (measured)
    bool any = false, plain = false;
    ForEachCellInTiles(s->values, band, [&](uint32_t rr, uint32_t cc, const model::ValueTile& vt, uint32_t idx) {
      if (!vt.Occupied(idx)) return;
      any = true;
      if (!s->GetFormula(rr, cc)) plain = true;
    });
    ForEachCellInTiles(s->meta, band, [&](uint32_t, uint32_t, const model::MetaTile& mt, uint32_t idx) {
      if (mt.formula[idx]) any = true;
    });
    if (!any) continue;
    AutoExpandTable(sheet, band, !plain && band.r0 > r.r1 && band.r0 == band.r1, /*keep_formats=*/true);
    return;
  }
}

void Document::FollowTableFilter(uint32_t sheet, uint32_t id, const Rect& was) {
  const Sheet* s = S(sheet);
  const Table* t = TableById(sheet, id);
  if (!s || !t || !s->autofilter->on) return;
  Table then = *t;
  then.range = was;
  if (!TableOwnsSheetFilter(*s, then)) return;
  // lesson-ok: table-filter the one place that asks, once the table's ownership is known
  const Rect now = s->autofilter->range == was ? t->range : TableFilterRange(*t);
  if (!(s->autofilter->range == now)) M(sheet)->autofilter.mut().range = now;
}

void Document::AutoExpandTable(uint32_t sheet, const Rect& w, bool formula, bool keep_formats) {
  const Sheet* s = S(sheet);
  if (!s || s->tables->empty() || ProtectionApplies(sheet)) return;
  // a formula in the row under a table (typed, Alt+= or Range.Formula) makes that row the table's totals row, with
  // nothing else written in it; a value grows the data (Excel 16, measured: =SUM(C3:C6) in C7 under B2:D6 is a
  // totals row, 5 a data row). Grown as data, the SUM's range followed to C3:C7, a circular reference
  if (formula && w.r0 == w.r1) {
    for (const Table& t : *s->tables) {
      if (t.totals || w.r0 != t.range.r1 + 1 || w.c0 < t.range.c0 || w.c1 > t.range.c1) continue;
      // a table of one row keeps it as data: one without headers, and one whose data rows were all deleted (its header
      // row alone), where the row under it is the empty row Excel left and a formula typed there is its first data row,
      // a calculated column a row added under it takes (Excel 16, measured by keys: key_diff seed 18101; it was the
      // totals row and the table never grew again)
      if (t.range.r0 == t.range.r1) continue;
      // never over what a table can't hold: another table's header in that row made two tables overlap
      // (doc_fuzz --xlsx seed 24004181633), as the growth as data asks too
      if (!TableCantHold(sheet, Rect{t.range.r0, t.range.c0, w.r0, t.range.c1}, t.id).empty()) return;
      // a step of its own after the entry's, as a growth: the first Ctrl+Z takes the totals row back and keeps the formula
      // as a plain cell (Excel 16, measured by keys 2026-12-10; feature walk f5-14: one Ctrl+Z took the typing too).
      // Noted before the row is asked about: the action's other writes along it (AutoSum over C7:D7) are its own, and
      // they join this one when the growth is made
      if (defer_table_growth) {
        if (deferred_totals_.size() < 4096) deferred_totals_.emplace_back(sheet, w);
        return;
      }
      // nor over a row that holds something besides the formula, as a growth as data doesn't (measured for data)
      bool other = false;
      for (uint32_t cc = t.range.c0; cc <= t.range.c1 && !other; ++cc) other = !w.Contains(w.r0, cc) && !s->IsEmptyCell(w.r0, cc);
      if (other) break;
      const Rect old = t.range;
      NoteStructural();
      Table* mt = MutTable(sheet, t.id);
      mt->range.r1 = w.r0;
      mt->totals = true;
      // the row takes what each column's data rows share, as a data row grown under the table does (Excel 16, measured
      // 2026-12-06, key_diff seed 7928: =SUM(D2:D6) in D7 under bold D2:D6 is bold, a red B column makes B7 red)
      if (const uint32_t d0 = old.r0 + (mt->header ? 1 : 0); d0 <= old.r1) {
        NoteFormat(sheet, Rect{w.r0, old.c0, w.r0, old.c1});
        Sheet* ms = M(sheet);
        for (uint32_t c = old.c0; c <= old.c1; ++c) {
          const uint32_t own = ms->GetStyle(w.r0, c);
          const uint32_t with = SharedColumnStyle(*ms, wb_.styles.mut(), c, d0, old.r1, own);
          if (with != own) ms->ShowStyle(w.r0, c, with);
        }
      }
      // in its own totals row a formula names the table's columns without the table (=SUBTOTAL(109,[Qty])), as Excel
      // writes it; written while the row waited outside the table it named the table (finder f17-33)
      const std::string own_name = mt->name;
      for (uint32_t c = w.c0; c <= w.c1; ++c) {
        const uint32_t fid = S(sheet)->GetFormula(w.r0, c);
        const formula::CompiledFormula* f = fid ? Formula(fid) : nullptr;
        if (!f || f->key.find("T'") == std::string::npos) continue;
        formula::Node root = f->root;
        bool changed = false;
        ForEachStructRef(root, [&](formula::Node& n) {
          const uint8_t items = static_cast<uint8_t>(n.op);
          const bool one_column = n.kids.size() >= 2 && !n.kids[0].str.empty() && n.kids[1].str.empty() && (items == 0 || items == 16);
          if (one_column && !n.str.empty() && IEq(n.str, own_name)) {
            n.str.clear();
            changed = true;
          }
        });
        if (changed) {
          const uint32_t nid = InternFormula(std::move(root));
          M(sheet)->SetFormula(w.r0, c, nid);
          RegisterFormulaCell(sheet, w.r0, c, nid);
        }
      }
      RebuildForSheet(sheet);
      changes_.push_back(CellChange{sheet, Rect{old.r0, old.c0, w.r0, old.c1}, kSrcUser});
      wb_.dirty = true;
      return;
    }
  }
  if (defer_table_growth) {
    if (deferred_growth_.size() < 4096) deferred_growth_.emplace_back(sheet, w);
    return;
  }
  for (const Table& t : *s->tables) {
    // what is written under it lies within its columns, what is written beside it within its rows (Excel 16, measured
    // 2026-12-02: E3:E12 beside a table in B2:D7, or B8:E8 under it, grows nothing)
    const bool below = !t.totals && w.r0 == t.range.r1 + 1 && w.c0 >= t.range.c0 && w.c1 <= t.range.c1;
    const bool right = w.c0 == t.range.c1 + 1 && w.r0 >= t.range.r0 && w.r1 <= t.range.r1;
    // a block that begins inside the table grows it by the rows it goes on under it, else by the columns beside it (D7:E8
    // makes it B2:D8, D3:E7 B2:E7), whole rows never by columns
    const bool whole_rows = w.c0 == 0 && w.c1 >= core::kMaxCols - 1;
    if (!formula && !below && !right && t.range.Contains(w.r0, whole_rows ? t.range.c0 : w.c0) && (w.r1 > t.range.r1 || (w.c1 > t.range.c1 && !whole_rows))) {
      if (w.r1 > t.range.r1 && t.totals) return;
      if (w.r1 > t.range.r1) AutoExpandTable(sheet, Rect{t.range.r1 + 1, std::max(w.c0, t.range.c0), std::min(w.r1, s->row_limit - 1), std::min(w.c1, t.range.c1)}, false, keep_formats);
      else AutoExpandTable(sheet, Rect{w.r0, t.range.c1 + 1, w.r1, w.c1}, false, keep_formats);
      return;
    }
    if (!below && !right) continue;
    // and the whole of what the action wrote beside it: Ctrl+Enter notes its active cell apart, and E2 of E2:E7 beside a
    // table in A1:D6 grew it, where Excel 16 grows nothing for an entry that goes on past the table's rows (E2:E7,
    // E1:E7, E2:E1048576, E:E; E2:E6 and E2:F6 grow it: measured by keys 2026-12-21, key_diff seed 17801)
    if (right && growth_written_ &&
        std::any_of(growth_written_->begin(), growth_written_->end(), [&](const Rect& x) {
          return x.c1 > t.range.c1 && x.c0 <= w.c1 && (x.r0 < t.range.r0 || x.r1 > t.range.r1);
        })) {
      continue;
    }
    // nor for several runs of rows written beside it at once: the areas of a selection, the rows a filter leaves of an
    // entry (Excel 16, measured through Range.Value 2026-12-27: D2:D9 = 5 beside A1:C9 grows it, also where its filter
    // shows one run of rows; D2,D5 and D2:D3,D6:D7 don't, nor D2:D4 where the filter hides row 3). Each run was asked
    // on its own with every other run's cells looked for among what was written: Ctrl+Enter over a column beside a
    // filtered table of 300,000 rows took 27 s
    if (right && growth_written_ && growth_split_) {
      auto known = std::find_if(growth_split_->begin(), growth_split_->end(), [&](const auto& x) { return x.first == t.id; });
      if (known == growth_split_->end()) {
        std::vector<std::pair<uint32_t, uint32_t>> rows;
        for (const Rect& x : *growth_written_) {
          if (x.c1 > t.range.c1 && x.r1 >= t.range.r0 && x.r0 <= t.range.r1) rows.emplace_back(x.r0, x.r1);
        }
        std::sort(rows.begin(), rows.end());
        bool several = false;
        uint32_t last = rows.empty() ? 0 : rows.front().second;
        for (size_t k = 1; k < rows.size() && !several; ++k) {
          several = rows[k].first > uint64_t{last} + 1;
          last = std::max(last, rows[k].second);
        }
        growth_split_->emplace_back(t.id, several);
        known = growth_split_->end() - 1;
      }
      if (known->second) continue;
    }
    Rect nr = t.range;
    if (below) nr.r1 = w.r1;
    else nr.c1 = std::min(w.c1, core::kMaxCols - 1);
    // only over a line that holds nothing besides what is written (Excel 16, measured): 9 typed in C7 under a table
    // doesn't grow it while B7 holds =SUM(B2:B6), 5 or any text, nor in D2 beside it while D4 does. Grown, the table
    // took the SUM in and its range followed to =SUM(B2:B7), a circular reference (basics seq470822). A spill's
    // values are TakeSpillsUnder's
    {
      const Rect band = below ? Rect{t.range.r1 + 1, t.range.c0, nr.r1, t.range.c1} : Rect{t.range.r0, t.range.c1 + 1, t.range.r1, nr.c1};
      bool other = false;
      auto counts = [&](uint32_t rr, uint32_t cc) {
        if (other || w.Contains(rr, cc)) return;
        if (growth_written_ && std::any_of(growth_written_->begin(), growth_written_->end(), [&](const Rect& x) { return x.Contains(rr, cc); })) return;
        uint32_t ar = 0, ac = 0;
        if (!s->spills->empty() && s->SpillAt(rr, cc, &ar, &ac) && (ar != rr || ac != cc)) return;
        other = true;
      };
      ForEachCellInTiles(s->values, band, [&](uint32_t rr, uint32_t cc, const model::ValueTile& vt, uint32_t idx) {
        if (vt.Occupied(idx)) counts(rr, cc);
      });
      ForEachCellInTiles(s->meta, band, [&](uint32_t rr, uint32_t cc, const model::MetaTile& mt, uint32_t idx) {
        if (mt.formula[idx]) counts(rr, cc);
      });
      if (other) continue;
    }
    // it doesn't grow over what a table can't hold: a typed formula beside it took in part of an array, whose value
    // became a header (doc_fuzz seed 10312766)
    if (!TableCantHold(sheet, nr, t.id).empty()) return;
    const uint32_t id = t.id;
    const Rect old = t.range;
    const bool had_header = t.header;  // read before the table is copied for writing
    const uint32_t body0 = old.r0 + (had_header ? 1 : 0);
    NoteStructural();
    TakeSpillsUnder(sheet, nr);
    Table* m = MutTable(sheet, id);
    m->range = nr;
    m->columns.resize(nr.Cols());
    const bool has_totals = m->totals;
    FollowTableFilter(sheet, id, old);
    SyncTableHeaders(sheet);
    // a value written beside its totals row is the totals row's now: the text it shows, as one typed there (Excel 16,
    // measured by keys 2026-12-10, feature walk f5-15: 7 typed in E7 beside the totals row is "7"); a formula stays one
    if (!below && has_totals) {
      for (uint32_t c = old.c1 + 1; c <= nr.c1; ++c) {
        const Sheet* rs = S(sheet);
        const Value v = rs->GetValue(nr.r1, c);
        if (v.IsEmpty() || v.IsString() || rs->GetFormula(nr.r1, c)) continue;
        const std::string text = DisplayTextOf(v, wb_.styles->NumberFormat(wb_.styles->Get(rs->GetStyle(nr.r1, c))));
        M(sheet)->SetValue(nr.r1, c, Value::String(text));
        changes_.push_back(CellChange{sheet, Rect::Cell(nr.r1, c), kSrcCalc});
        MarkDependentsOf(sheet, Rect::Cell(nr.r1, c));
      }
    }
    // a row it grows under takes the formats of the row above, over a format of their own; cells it grows over to the
    // right keep theirs (Excel 16, measured: 7 under it in a 0% cell shows 0.00; 12.5 typed beside a 0.00 header in a
    // 0% cell is the header "1250%" in 0%, measured again 2026-12-08 by keys and through Range.Value; Fill Right of one
    // row leaves the 0.00% of the column's other cells). A growth of more than a million cells is a fill's, which
    // writes its own formats
    const Rect grown = below ? Rect{old.r1 + 1, nr.c0, nr.r1, nr.c1} : Rect{nr.r0, old.c1 + 1, nr.r1, nr.c1};
    Rect add{std::max(grown.r0, w.r0), std::max(grown.c0, w.c0), std::min(grown.r1, w.r1), std::min(grown.c1, w.c1)};
    // under it, the whole new row takes what each column's data rows share, not only the cells written (Excel 16,
    // measured 2026-12-06: 5 typed in D7 under a table whose B2:B6 are red and C2:C6 0.00 makes B7 red and C7 0.00)
    if (below) add.c0 = grown.c0, add.c1 = grown.c1;
    if (!keep_formats && grown.Intersects(w) && add.Count() <= 1'000'000) {
      NoteFormat(sheet, add);
      Sheet* ms = M(sheet);
      // the style every header cell shares, which a header it grows over to the right takes (0: they differ)
      uint32_t shared = 0;
      if (!below && had_header) {
        shared = ms->GetStyle(nr.r0, old.c0);
        for (uint32_t c = old.c0 + 1; c <= old.c1 && shared; ++c) {
          if (ms->GetStyle(nr.r0, c) != shared) shared = 0;
        }
        if (shared == model::kStyleOwnNormal) shared = 0;
      }
      for (uint32_t r = add.r0; r <= add.r1; ++r) {
        for (uint32_t c = add.c0; c <= add.c1; ++c) {
          // grown to the right only the header takes a style, and only the one its row shares: what that style sets
          // (a format, bold, italic) goes over the cell's own once the header is text; header cells of different
          // styles give nothing, and the cell keeps what the write made (Excel 16, measured through Range.Value and by
          // keys 2026-12-08, key_diff seed 7957: 12.5 in a 0% E1 beside a one-column table whose header is 0.00, or a
          // two-column one whose headers both are, is "1250%" in 0.00; beside headers General and 0.00 it stays 0%;
          // beside two bold headers it is bold and keeps 0%; 12.5% typed beside a bold 0.00 D1 of four is 0.00%);
          // a row grown under the table takes the row above's
          if (!below) {
            if (shared && had_header && r == nr.r0) grown_header_styles_.push_back({sheet, r, c, shared});
            continue;
          }
          const uint32_t st = below ? ms->GetStyle(old.r1, c) : ms->GetStyle(r, old.c1);
          if (ms->GetStyle(r, c) == st) continue;
          // a column without a format gives none: a 0% cell under it keeps its 0% (Excel 16, measured by keys 2026-12-01)
          if (below && (st == 0 || st == model::kStyleOwnNormal)) continue;
          // under it, only the formats every data row of the column shares: 0.00 in C2:C4 makes the new C5 0.00, in C3:C4
          // only it leaves C5 as it was, its own 0% or General (Excel 16, measured through Range.Formula and by keys); a
          // bold cell among the red ones leaves the red shared
          if (below) {
            const uint32_t own = ms->GetStyle(r, c);
            const uint32_t with = SharedColumnStyle(*ms, wb_.styles.mut(), c, body0, old.r1, own);
            if (with != own) ms->ShowStyle(r, c, with);
            continue;
          }
          ms->ShowStyle(r, c, st);
        }
      }
      // a calculated column made by a formula typed into the table gives the new row its number format, over what the
      // entry carried: 12.5% or 1 1/2 typed under =D$3's column is General (Excel 16, measured by keys 2026-12-19,
      // key_diff seed 16401; Ctrl+Z of the growth gives the 0.00% back)
      if (below) {
        if (const Table* gt = TableById(sheet, id)) {
          for (uint32_t c = std::max(add.c0, gt->range.c0); c <= add.c1 && c - gt->range.c0 < gt->columns.size(); ++c) {
            const std::string code = gt->columns[c - gt->range.c0].data_format;
            if (code.empty()) continue;
            const uint32_t nf = code == "General" ? 0 : wb_.styles.mut().InternString(code);
            ModifyStyle(sheet, Rect{add.r0, c, add.r1, c}, [nf](model::Style& x) { x.numfmt = nf; });
          }
        }
      }
    }
    if (below) GrowRangesWithTable(sheet, old.r0, old.r1, nr.r1, old.c0, old.c1);
    if (below) {
      // calculated columns: their formula continues in the new rows the write leaves empty. A formula in the last row
      // of a column that holds others (values, other formulas) isn't one: Excel 16 leaves the new row empty there
      // (measured, rand3_054: =A2&B2 in F9 only of E6:G9 was copied into F10 under a write in E10)
      for (uint32_t cc = nr.c0; cc <= nr.c1; ++cc) {
        if (cc >= w.c0 && cc <= w.c1) continue;
        // (a cell of the column typed over is an exception: Tab in the last cell after 7 over its =B6*C6 still fills the
        // new row, Excel 16, measured by keys 2026-12-01)
        const int64_t from = body0 <= old.r1 ? CalculatedRow(*S(sheet), cc, body0, old.r1) : -1;
        if (from < 0) continue;
        const ClipData one = Copy(sheet, Rect::Cell(static_cast<uint32_t>(from), cc));
        // a run of empty cells at a time: a fill down a whole column grew the table by a million rows
        for (uint32_t rr = w.r0; rr <= w.r1;) {
          if (!S(sheet)->IsEmptyCell(rr, cc)) {
            ++rr;
            continue;
          }
          uint32_t end = rr;
          while (end < w.r1 && S(sheet)->IsEmptyCell(end + 1, cc)) ++end;
          PasteRepeated(sheet, rr, cc, end - rr + 1, 1, one, PasteMode::Formulas);
          rr = end + 1;
        }
      }
    }
    // (grown to the right, a column's name is new: a reference to it that named nothing is found by no index)
    if (below && body0 <= old.r1) ReadGrownTable(sheet, old);
    else RebuildForSheet(sheet);
    changes_.push_back(CellChange{sheet, nr, kSrcUser});
    return;
  }
}

void Document::GrowRangesWithTable(uint32_t sheet, uint32_t first, uint32_t old_last, uint32_t new_last, uint32_t c0, uint32_t c1,
                                   int64_t from_data) {
  // Excel 16 (measured, tblgrow_refs_ cases): a range of two rows or more inside the table's columns, from its first
  // row on, ending at its last row grows to the new last row, $ or not, from any sheet and through a name (=SUM(B2:C3)
  // under B1:C3 is =SUM(B2:C4) once C4 is typed); one row (C3:C3), one cell (=C3), a range wider than the table
  // (B2:D3) stay, and so does everything when the table grows to the right
  if (new_last <= old_last) return;
  auto grow = [&](formula::RefSpec& ref, core::CellPos origin, int32_t own) {
    if (!ref.HasCells() || ref.bad || !ref.is_range || ref.whole_rows || ref.whole_cols || ref.spill || ref.sheet2 >= 0) return false;
    if (ref.TargetSheet(own) != static_cast<int32_t>(sheet)) return false;
    int64_t ra = ref.r0.Resolve(origin.row), rb = ref.r1.Resolve(origin.row);
    formula::RefCoord* hi = &ref.r1;
    if (ra > rb) std::swap(ra, rb), hi = &ref.r0;
    const int64_t ca = std::min(ref.c0.Resolve(origin.col), ref.c1.Resolve(origin.col));
    const int64_t cb = std::max(ref.c0.Resolve(origin.col), ref.c1.Resolve(origin.col));
    if (rb != int64_t{old_last} || ra >= rb || ra < int64_t{first} || ca < int64_t{c0} || cb > int64_t{c1}) return false;
    // ListRows.Add and Resize grow only a range over the whole column's data: =SUM(B3:B4) of B2:B4 stays (Excel 16,
    // measured 2026-12-10; feature walk f8-10), where a write under the table grows it
    if (from_data >= 0 && ra != from_data) return false;
    hi->v = hi->abs ? int64_t{new_last} : int64_t{new_last} - origin.row;
    return true;
  };
  bool any = false;
  // cell formulas: those reading the table's last row (the dependency index knows them, on every sheet)
  std::vector<uint64_t> readers;
  deps_.QueryRect(sheet, Rect{old_last, c0, old_last, c1}, [&](uint64_t k) { readers.push_back(k); });
  std::sort(readers.begin(), readers.end());
  readers.erase(std::unique(readers.begin(), readers.end()), readers.end());
  for (uint64_t k : readers) {
    const uint32_t ks = KeySheet(k), r = KeyRow(k), c = KeyCol(k);
    const Sheet* rs = S(ks);
    const formula::CompiledFormula* f = rs ? Formula(rs->GetFormula(r, c)) : nullptr;
    if (!f) continue;
    formula::Node root = f->root;
    bool changed = false;
    formula::ForEachRef(root, [&](formula::RefSpec& ref) { changed = grow(ref, core::CellPos{r, c}, static_cast<int32_t>(ks)) || changed; });
    if (!changed) continue;
    const uint32_t nid = InternFormula(std::move(root));
    UnregisterFormulaCell(ks, r, c);
    M(ks)->SetFormula(r, c, nid);
    RegisterFormulaCell(ks, r, c, nid);
    AddPending(k);
    changes_.push_back(CellChange{ks, Rect::Cell(r, c), kSrcUser});
    any = true;
  }
  // texts: names (relative to A1, as kept), rules (at their first cell, on their own sheet), objects
  auto text = [&](std::string& t, core::CellPos origin, int32_t own) {
    if (t.empty()) return;
    std::string_view v = t;
    const bool eq = v[0] == '=';
    if (eq) v.remove_prefix(1);
    formula::ParseResult pr = formula::Parse(v, origin, this);
    if (!pr.ok) return;
    bool changed = false;
    formula::ForEachRef(pr.root, [&](formula::RefSpec& ref) { changed = grow(ref, origin, own) || changed; });
    if (changed) t = (eq ? "=" : "") + formula::ToA1(pr.root, origin, this), any = true;
  };
  {
    std::vector<model::NameDef> names = *wb_.names;
    bool named = false;
    for (auto& n : names) {
      const std::string before = n.refers_to;
      text(n.refers_to, core::CellPos{0, 0}, n.sheet_scope >= 0 ? n.sheet_scope : -5);
      named = named || n.refers_to != before;
    }
    if (named) wb_.names.mut() = std::move(names);
  }
  for (auto& sc : wb_.sheets) {
    const int32_t own = static_cast<int32_t>(sc->id);
    model::EditRuleRefTexts(sc, [&](std::string& t, core::CellPos origin, bool constants_ok) {
      if (!(constants_ok && !t.empty() && t[0] != '=')) text(t, origin, own);
    });
    model::EditObjectRefTexts(sc, [&](std::string& t) { text(t, core::CellPos{0, 0}, own); });
  }
  // the ranges conditional formats and validation apply to grow too when they end at its last row inside its columns
  // (Excel 16, measured by keys: a rule on C3:C6 under a growth to row 7 applies to C3:C7, one on C3:C5 stays)
  if (Sheet* ms = M(sheet)) {
    auto grow_rects = [&](std::vector<Rect>& v) {
      bool ch = false;
      for (Rect& x : v) {
        if (x.r1 == old_last && x.r0 >= first && x.c0 >= c0 && x.c1 <= c1) x.r1 = new_last, ch = true;
      }
      return ch;
    };
    if (!ms->cond_formats->empty()) {
      auto rules = *ms->cond_formats;
      bool ch = false;
      for (auto& rule : rules) ch = grow_rects(rule.ranges) || ch;
      if (ch) ms->cond_formats.mut() = std::move(rules), any = true;
    }
    if (!ms->validations->empty()) {
      auto rules = *ms->validations;
      bool ch = false;
      for (auto& rule : rules) ch = grow_rects(rule.ranges) || ch;
      if (ch) ms->validations.mut() = std::move(rules), any = true;
    }
  }
  // the step's Undo takes back what read the old range too, with the whole version (AutoExpandTable rebuilds the index
  // and calculates again after it)
  if (any) NoteTouched();
}

// a formula typed into a table names one of that table's columns without its name, as Excel writes it
// (=Table1[@Qty] there is =[@Qty], Table1[Qty] is [Qty]); the other forms keep it: Table1[@[Sym]:[Qty]],
// Table1[[Qty]:[Px]], Table1[[#Headers],[Qty]] (Excel 16, measured by keys); typed into an empty table column it fills the whole column (a calculated column), and typed over a
// calculated column it replaces the column's formula in every row (Excel's default)
void Document::FillCalculatedColumn(uint32_t sheet, uint32_t r, uint32_t c, bool fill, bool whole) {
  if (no_column_fill_) fill = false;
  const Table* t = TableAt(sheet, r, c);
  if (!t) return;
  const uint32_t fid = S(sheet)->GetFormula(r, c);
  if (const formula::CompiledFormula* f = fid ? Formula(fid) : nullptr; f && f->key.find("T'") != std::string::npos) {
    const std::string own = t->name;
    formula::Node root = f->root;
    bool changed = false;
    ForEachStructRef(root, [&](formula::Node& n) {
      const uint8_t items = static_cast<uint8_t>(n.op);
      const bool one_column = n.kids.size() >= 2 && !n.kids[0].str.empty() && n.kids[1].str.empty() && (items == 0 || items == 16);
      if (one_column && !n.str.empty() && IEq(n.str, own)) {
        n.str.clear();
        changed = true;
      }
    });
    if (changed) {
      const uint32_t nid = InternFormula(std::move(root));
      M(sheet)->SetFormula(r, c, nid);
      RegisterFormulaCell(sheet, r, c, nid);
    }
    t = TableAt(sheet, r, c);
    if (!t) return;
  }
  if (!fill || no_calculated_fill) return;
  const Sheet* s = S(sheet);
  // a cell that holds no formula (any more) makes no calculated column: Ctrl+Enter from a hidden active cell puts its
  // old value back after the fill, and the column was filled with that value (finder f17-30: Excel 16 writes the formula
  // into the shown rows and leaves the hidden one)
  if (!s->GetFormula(r, c)) return;
  Rect d = t->Data();
  d.r1 = std::min(d.r1, s->row_limit - 1);  // a table kept to the end marker: the sheet's rows
  if (r < d.r0 || r > d.r1 || d.Rows() < 2) return;
  bool empty = true;
  for (uint32_t rr = d.r0; rr <= d.r1 && empty; ++rr) empty = rr == r || s->IsEmptyCell(rr, c);
  if (!empty && !whole && !CalculatedFormula(*s, c, d.r0, d.r1, r)) return;
  // a column whose formula lost a reference (#REF! after its column was deleted) is no calculated column any more: a
  // formula typed into one of its cells stays there (Excel 16, measured by keys 2026-12-12, finder f30-11 filled it down)
  if (!empty && !whole) {
    const uint32_t other = r == d.r0 ? d.r0 + 1 : d.r0;
    if (const formula::CompiledFormula* of = Formula(s->GetFormula(other, c)); of && formula::ToA1(of->root, core::CellPos{other, c}, this).find("#REF!") != std::string::npos) return;
  }
  // a formula whose references fall off the sheet in some row of the column doesn't fill it (Excel 16, measured
  // 2026-11-28: =C1 written in D6 or D3, =SUM(C2:C4) in D4 leave the column; =C3+C2 in D3 fills it): filled, the first
  // rows showed #REF!
  if (const formula::CompiledFormula* f = whole ? nullptr : Formula(s->GetFormula(r, c))) {
    if (formula::ToA1(f->root, core::CellPos{r, c}, this).find("#REF!") == std::string::npos) {
      for (const uint32_t rr : {d.r0, d.r1}) {
        if (formula::ToA1(f->root, core::CellPos{rr, c}, this).find("#REF!") != std::string::npos) return;
      }
    }
  }
  // one paste of the column, the cell's formula in every row (a formula is kept relative to its cell, so the copies are
  // the same formula moved): a paste a row over a table on whole columns made a change record each, and the fuzzer's
  // table of a million rows reached 49 GB (doc_fuzz --wide)
  // every row holds the formula already (Ctrl+Enter wrote it over the whole column): nothing to fill, and no empty
  // Calculated Column step after the entry's (Excel 16, measured by keys 2026-12-12, finder f30-7)
  if (const uint32_t fid0 = s->GetFormula(r, c)) {
    bool all = true;
    for (uint32_t rr = d.r0; rr <= d.r1 && all; ++rr) all = s->GetFormula(rr, c) == fid0;
    if (all) return;
  }
  const ClipData one = Copy(sheet, Rect::Cell(r, c));
  if (one.cells.size() != 1) return;
  ClipData col;
  col.rows = static_cast<uint32_t>(d.Rows());
  col.cols = 1;
  col.src_sheet = sheet;
  col.src = Rect{d.r0, c, d.r1, c};
  col.cells.assign(col.rows, one.cells[0]);
  // the column is filled from a formula just typed, before it was calculated: its copies are entries too, and a
  // circular reference shows 0 in each, not the value the typed cell held before (Excel 16, measured by keys
  // 2026-12-14, key_diff seed 8801: =SUM(2:2) typed over a 7 showed 7 in every row)
  const bool typed = fill_as_typed_ || fresh_formulas_.count(Key(sheet, r, c)) != 0;
  Paste(sheet, d.r0, c, col, PasteMode::Formulas);
  if (typed) {
    const Sheet* ps = S(sheet);
    for (uint32_t rr = d.r0; rr <= d.r1; ++rr) {
      if (ps->GetFormula(rr, c) && IsPending(Key(sheet, rr, c))) fresh_formulas_.insert(Key(sheet, rr, c));
    }
  }
  // the column takes the edited cell's number format with its formula (Excel 16, measured by keys 2026-12-12, finder
  // f17-31: =C3 typed into a 0% D4 left D2, D3, D5, D6 in General), General too: =1+2 typed into a General E5 beside
  // the table takes the 0% off E2 and leaves its italic (measured by keys 2026-12-17, key_diff seed 14501)
  const uint32_t table_id = t->id;
  if (const Sheet* fs = S(sheet); fs && !ProtectionApplies(sheet)) {
    const uint32_t nf = wb_.styles->Get(fs->GetStyle(r, c)).numfmt;
    bool differs = false;
    for (uint32_t rr = d.r0; rr <= d.r1 && !differs; ++rr) differs = wb_.styles->Get(fs->GetStyle(rr, c)).numfmt != nf;
    if (differs) ModifyStyle(sheet, Rect{d.r0, c, d.r1, c}, [nf](model::Style& x) { x.numfmt = nf; });
    // and keeps it for the rows the table grows by (TableColumn::data_format)
    model::Style probe;
    probe.numfmt = nf;
    const std::string code = wb_.styles->NumberFormat(probe);
    if (Table* mt = MutTable(sheet, table_id); mt && c >= mt->range.c0 && c - mt->range.c0 < mt->columns.size()) {
      mt->columns[c - mt->range.c0].data_format = code;
    }
  }
}

}  // namespace yc::engine

namespace yc::engine {

// ListRows.Add / ListRow.Delete / ListColumns.Add / ListColumn.Delete: cells inside the table move, the rest of the sheet doesn't
bool Document::TableInsertRow(uint32_t sheet, uint32_t id, int64_t pos, bool as_grown) {
  if (RefuseReadOnly(sheet)) return false;  // read-only mode: nothing of the table changes (it changed half)
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  const Rect d = t->Data();
  const uint32_t rows = d.r0 <= d.r1 ? d.r1 - d.r0 + 1 : 0;
  const uint32_t at = pos < 0 || pos >= static_cast<int64_t>(rows) ? (d.r0 <= d.r1 ? d.r1 + 1 : d.r0) : d.r0 + static_cast<uint32_t>(pos);
  const Rect band{at, t->range.c0, at, t->range.c1};
  const bool inside = at <= t->range.r1;
  const Rect was = t->range;
  if (!InsertCells(sheet, band, true)) return false;  // refused: the formulas below went into the row it didn't make
  // a row added after the last data row (above the totals row) grows the ranges over the column's data rows, as a
  // write under the table does (Excel 16, measured 2026-12-10: =SUM(B2:B4) is =SUM(B2:B5) after ListRows.Add; feature
  // walk f8-10); outside the table ResizeTable does it
  if (inside && d.r0 <= d.r1 && at == d.r1 + 1) GrowRangesWithTable(sheet, was.r0, d.r1, at, was.c0, was.c1, d.r0);
  if (!inside) {
    const Table* t2 = TableById(sheet, id);
    if (t2) {
      Rect nr = t2->range;
      nr.r1 = at;
      ResizeTable(sheet, id, nr);
    }
  }
  // calculated columns continue into the new row
  const Table* t3 = TableById(sheet, id);
  if (t3 && at > t3->Data().r0) {
    for (uint32_t c = t3->range.c0; c <= t3->range.c1; ++c) {
      const Rect body = t3->Data();  // (the new row, empty, counted among them)
      // a column with empty data cells isn't a calculated column (Excel 16, measured 2026-12-10, feature walk f1-23: a
      // formula in D2:D4 of a table A1:D6 leaves the new row's D empty; with every row holding it the row gets it)
      bool gaps = false;
      for (uint32_t r = body.r0; r < at && !gaps; ++r) gaps = S(sheet)->IsEmptyCell(r, c);
      const int64_t from = gaps ? -1 : S(sheet)->GetFormula(at - 1, c) && body.Rows() <= 2 ? at - 1 : CalculatedRow(*S(sheet), c, body.r0, at - 1);
      if (from >= 0) Paste(sheet, at, c, Copy(sheet, Rect::Cell(static_cast<uint32_t>(from), c)), PasteMode::Formulas);
    }
  } else if (t3 && at == t3->Data().r0) {
    FillCalculatedColumns(sheet, at, 1);  // at the first data row: the column's formula from the rows under it (Excel)
  }
  // the row Tab adds in the last cell takes what each column's data rows share, and a calculated column's typed number
  // format, as a row the table grows by; ListRows.Add's takes the row above's (Excel 16, measured by keys and through
  // the object model 2026-12-19, key_diff seed 16501: 50% typed over D6's =B6*C6, then Tab, leaves D7 in General)
  if (const Table* t4 = as_grown ? TableById(sheet, id) : nullptr; t4 && !ProtectionApplies(sheet) && at > t4->Data().r0) {
    const uint32_t body0 = t4->Data().r0;
    const Rect row{at, t4->range.c0, at, t4->range.c1};
    NoteFormat(sheet, row);
    Sheet* ms = M(sheet);
    for (uint32_t c = row.c0; c <= row.c1; ++c) {
      const uint32_t with = SharedColumnStyle(*ms, wb_.styles.mut(), c, body0, at - 1, 0);
      if (ms->GetStyle(at, c) != with) ms->ShowStyle(at, c, with);
    }
    if (const Table* t5 = TableById(sheet, id)) {
      for (uint32_t c = row.c0; c <= row.c1 && c - t5->range.c0 < t5->columns.size(); ++c) {
        const std::string code = t5->columns[c - t5->range.c0].data_format;
        if (code.empty()) continue;
        const uint32_t nf = code == "General" ? 0 : wb_.styles.mut().InternString(code);
        ModifyStyle(sheet, Rect::Cell(at, c), [nf](model::Style& x) { x.numfmt = nf; });
      }
    }
  }
  return true;
}

bool Document::TableDeleteRow(uint32_t sheet, uint32_t id, uint32_t index) {
  if (RefuseReadOnly(sheet)) return false;  // read-only mode: nothing of the table changes (it changed half)
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  const Rect d = t->Data();
  if (d.r0 > d.r1 || index >= d.Rows()) return false;
  const uint32_t r = d.r0 + index;
  if (d.Rows() == 1) {
    if (!t->header) return false;  // a table without headers keeps a row
    if (!t->totals) {
      // the last row: Excel keeps the table with no data rows, and its empty row stays on the sheet (nothing below
      // moves up). The table is its header row then; typing below it adds a row again.
      if (Refuse(sheet, nullptr, Allow::Never)) return false;
      const Rect row{r, t->range.c0, r, t->range.c1}, old = t->range;
      ClearContents(sheet, row);
      NoteStructural();
      Rect nr = old;
      nr.r1 = nr.r0;
      MutTable(sheet, id)->range = nr;
      FollowTableFilter(sheet, id, old);
      RebuildForSheet(sheet);
      changes_.push_back(CellChange{sheet, old, kSrcUser});
      wb_.dirty = true;
      return true;
    }
  }
  DeleteCells(sheet, Rect{r, t->range.c0, r, t->range.c1}, true);
  return true;
}

bool Document::TableInsertRows(uint32_t sheet, uint32_t id, int64_t pos, uint32_t count) {
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  const Rect d = t->Data();
  const uint32_t rows = d.r0 <= d.r1 ? d.r1 - d.r0 + 1 : 0;
  if (count <= 1 || pos < 0 || pos >= static_cast<int64_t>(rows)) {  // (under the last row: each grows what reads the table)
    for (uint32_t k = 0; k < count; ++k) {
      if (!TableInsertRow(sheet, id, pos)) return false;
    }
    return true;
  }
  if (RefuseReadOnly(sheet)) return false;
  const uint32_t at = d.r0 + static_cast<uint32_t>(pos);
  if (!InsertCells(sheet, Rect{at, t->range.c0, at + count - 1, t->range.c1}, true)) return false;
  const Table* t3 = TableById(sheet, id);
  if (!t3) return true;
  if (at == t3->Data().r0) {
    FillCalculatedColumns(sheet, at, count);  // above the first data row: each column's formula from the rows under them
    return true;
  }
  // calculated columns go on in the new rows, each from the row one new row takes it from (TableInsertRow)
  const Rect body = t3->Data();
  for (uint32_t c = t3->range.c0; c <= t3->range.c1; ++c) {
    bool gaps = false;
    for (uint32_t r = body.r0; r < at && !gaps; ++r) gaps = S(sheet)->IsEmptyCell(r, c);
    const int64_t from = gaps ? -1 : CalculatedRow(*S(sheet), c, body.r0, at - 1);
    if (from < 0) continue;
    const ClipData one = Copy(sheet, Rect::Cell(static_cast<uint32_t>(from), c));
    if (one.cells.size() != 1) continue;
    ClipData col;  // (a formula is kept relative to its cell: the copies are the same formula moved)
    col.rows = count;
    col.cols = 1;
    col.src_sheet = sheet;
    col.src = Rect{at, c, at + count - 1, c};
    col.cells.assign(count, one.cells[0]);
    Paste(sheet, at, c, col, PasteMode::Formulas);
  }
  return true;
}

bool Document::TableDeleteRows(uint32_t sheet, uint32_t id, uint32_t index, uint32_t count) {
  if (count <= 1) return count == 0 || TableDeleteRow(sheet, id, index);
  if (RefuseReadOnly(sheet)) return false;
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  const Rect d = t->Data();
  if (d.r0 > d.r1 || index >= d.Rows()) return false;
  count = static_cast<uint32_t>(std::min<uint64_t>(count, d.Rows() - index));
  // every data row: the first of them is the table's last row then, and goes as that one does (TableDeleteRow: it
  // stays, empty, in a table with headers and no totals)
  const bool all = count == d.Rows();
  const uint32_t first = d.r0 + index + (all ? 1 : 0), n = count - (all ? 1 : 0);
  if (n > 0) DeleteCells(sheet, Rect{first, t->range.c0, first + n - 1, t->range.c1}, true);
  return !all || TableDeleteRow(sheet, id, index);
}

bool Document::TableInsertColumn(uint32_t sheet, uint32_t id, int64_t pos) {
  if (RefuseReadOnly(sheet)) return false;  // read-only mode: nothing of the table changes (it changed half)
  const Table* t = TableById(sheet, id);
  if (!t) return false;
  const Rect old = t->range;
  const uint32_t cols = static_cast<uint32_t>(old.Cols());
  const uint32_t at = pos < 0 || pos >= static_cast<int64_t>(cols) ? old.c1 + 1 : old.c0 + static_cast<uint32_t>(pos);
  const bool inside = at <= old.c1;
  const uint32_t index = at - old.c0;
  table_column_insert_ = true;
  InsertCells(sheet, Rect{old.r0, at, old.r1, at}, false);
  table_column_insert_ = false;
  const Table* t2 = TableById(sheet, id);
  if (!t2) return false;
  if (inside && index > 0) {
    if (t2->range == old) return false;  // refused (protection, data pushed off the sheet)
  } else if (inside) {
    // at the left edge the cells' shift moved the whole table right: the column made at its left is its first one,
    // as Excel's ListColumns.Add(1) makes it
    Rect moved = old;
    moved.c0 += 1;
    moved.c1 += 1;
    if (!(t2->range == moved)) return false;
    NoteStructural();
    Table* m = MutTable(sheet, id);
    Rect nr = moved;
    nr.c0 = at;
    m->range = nr;
    m->columns.resize(moved.Cols());
    m->columns.insert(m->columns.begin(), model::TableColumn{});
    FollowTableFilter(sheet, id, moved);
    RebuildForSheet(sheet);
    changes_.push_back(CellChange{sheet, nr, kSrcUser});
    wb_.dirty = true;
  } else {
    Rect nr = t2->range;
    nr.c1 = at;
    ResizeTable(sheet, id, nr);
  }
  SyncTableHeaders(sheet);
  return true;
}

bool Document::TableInsertColumns(uint32_t sheet, uint32_t id, int64_t pos, uint32_t count) {
  // One move of the cells for all the columns: a column at a time each moved the cells to its right and wrote every
  // formula of the sheet for its new place (seven columns of a 300,000-row table took 3 s, one 0.5 s)
  const Table* t = TableById(sheet, id);
  if (count <= 1 || !t || uint64_t{t->range.c1} + count >= core::kMaxCols) {  // (off the sheet: refused a column at a time)
    for (uint32_t k = 0; k < count; ++k) {
      if (!TableInsertColumn(sheet, id, pos < 0 ? pos : pos + static_cast<int64_t>(k))) return false;
    }
    return true;
  }
  if (RefuseReadOnly(sheet)) return false;
  const Rect old = t->range;
  const uint32_t cols = static_cast<uint32_t>(old.Cols());
  const uint32_t at = pos < 0 || pos >= static_cast<int64_t>(cols) ? old.c1 + 1 : old.c0 + static_cast<uint32_t>(pos);
  const bool inside = at <= old.c1;
  const uint32_t index = at - old.c0;
  table_column_insert_ = true;
  InsertCells(sheet, Rect{old.r0, at, old.r1, at + count - 1}, false);
  table_column_insert_ = false;
  const Table* t2 = TableById(sheet, id);
  if (!t2) return false;
  if (inside && index > 0) {
    if (t2->range == old) return false;  // refused (protection, data pushed off the sheet)
  } else if (inside) {
    // at the left edge the cells' shift moved the whole table right: the columns made at its left are its first ones
    Rect moved = old;
    moved.c0 += count;
    moved.c1 += count;
    if (!(t2->range == moved)) return false;
    NoteStructural();
    Table* m = MutTable(sheet, id);
    Rect nr = moved;
    nr.c0 = at;
    m->range = nr;
    m->columns.resize(moved.Cols());
    m->columns.insert(m->columns.begin(), count, model::TableColumn{});
    FollowTableFilter(sheet, id, moved);
    RebuildForSheet(sheet);
    changes_.push_back(CellChange{sheet, nr, kSrcUser});
    wb_.dirty = true;
  } else {
    Rect nr = t2->range;
    nr.c1 = at + count - 1;
    ResizeTable(sheet, id, nr);
  }
  SyncTableHeaders(sheet);
  return true;
}

bool Document::TableDeleteColumn(uint32_t sheet, uint32_t id, uint32_t index) {
  const Table* t = TableById(sheet, id);
  if (!t || index >= t->range.Cols()) return false;
  if (Refuse(sheet, nullptr, Allow::Never)) return false;
  if (t->range.Cols() == 1) {
    // the table's only column: its cells go, the cells beside it move left, and the table goes with them (Excel 16,
    // measured 2026-12-15, macro_diff seed 620: ListColumns(1).Delete() on a one-column table); YCGrid refused it
    const Rect r = t->range;
    NoteStructural();
    DeleteTable(sheet, id, false);
    DeleteCells(sheet, r, false);
    return true;
  }
  const Table before = *t;
  const uint32_t c = before.range.c0 + index;
  // the shift takes its entry out, so the other columns keep their names and totals, and makes what points at it
  // #REF!, as every deletion of a table column does (ShiftSheet)
  NoteStructural();
  {
    auto& v = MutTable(sheet, id)->columns;
    if (v.size() < before.range.Cols()) v.resize(before.range.Cols());
  }
  DeleteCells(sheet, Rect{before.range.r0, c, before.range.r1, c}, false);
  SyncTableHeaders(sheet);
  return true;
}

}  // namespace yc::engine
