// SPDX-License-Identifier: Apache-2.0
// Round 8 (tables, measured against Excel 16 itself): a renamed table's name alone, INDIRECT of structured
// references, ListColumns.Add at the left edge, calculated columns overwritten, ShowHeaders, the totals row's default
// for text, header texts and repeated names, references to deleted columns and tables, Resize with a totals row and
// calculated columns, a table without data rows, escaped and spaced column names, Sheet!Table1[...] and the text
// Excel writes for structured references
#include <array>
#include <map>
#include <tuple>
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "engine/navigate.h"
#include "io/content_dump.h"
#include "io/ycg.h"

#include <algorithm>
#include <string>
#include <vector>

using yc::core::Rect;

namespace {
// Table1: Name, Qty, Price in A1:C4 (a 1 10, b 2 20, c 3 30)
uint32_t SalesTable(yctest::Doc& t) {
  t.Set("A1", "Name");
  t.Set("B1", "Qty");
  t.Set("C1", "Price");
  const char* names[] = {"a", "b", "c"};
  for (int i = 0; i < 3; ++i) {
    const std::string row = std::to_string(i + 2);
    t.Set(("A" + row).c_str(), names[i]);
    t.Set(("B" + row).c_str(), std::to_string(i + 1));
    t.Set(("C" + row).c_str(), std::to_string((i + 1) * 10));
  }
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 3, 2}, true, "TableStyleMedium2", &err);
  t.d.Recalc();
  return id;
}

const yc::model::Table& TableOf(yctest::Doc& t, uint32_t id) { return *t.d.TableById(t.sheet(), id); }

std::string RefersTo(yctest::Doc& t, const std::string& name) {
  for (const auto& n : *t.d.wb().names) {
    if (n.name == name) return n.refers_to;
  }
  return "<none>";
}
}  // namespace

TEST_CASE("Round8 tables: renaming a table renames its name alone in formulas, names and rules") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  REQUIRE(id != 0);
  t.Set("E1", "=ROWS(Table1)");
  t.Set("E2", "=SUM(Table1)");
  t.Set("E3", "=SUM(Table1[Qty])");
  std::string err;
  REQUIRE(t.d.DefineName(yc::model::NameDef{"Tot", "=SUM(Table1[Price])", -1}, &err));
  yc::model::CfRule rule;
  rule.type = yc::model::CfType::Expression;
  rule.formula1 = "ROWS(Table1)>2";
  rule.ranges = {Rect::Cell(5, 0)};
  rule.fmt.bold = 1;
  t.d.AddCondFormat(t.sheet(), rule);
  REQUIRE(t.d.RenameTable(t.sheet(), id, "Sales", &err));
  t.d.Recalc();
  CHECK(t.F("E1") == "=ROWS(Sales)");  // stayed =ROWS(Table1), 1
  CHECK(t.N("E1") == 3);
  CHECK(t.F("E2") == "=SUM(Sales)");  // #NAME?
  CHECK(t.N("E2") == 66);
  CHECK(t.F("E3") == "=SUM(Sales[Qty])");
  CHECK(RefersTo(t, "Tot") == "SUM(Sales[Price])");
  CHECK((*t.d.S(t.sheet())->cond_formats)[0].formula1 == "ROWS(Sales)>2");
}

TEST_CASE("Round8 tables: INDIRECT reads structured references") {
  yctest::Doc t;
  SalesTable(t);
  CHECK(t.Eval("SUM(INDIRECT(\"Table1[Qty]\"))") == "6");  // #REF!
  CHECK(t.Eval("ROWS(INDIRECT(\"Table1[#All]\"))") == "4");
  CHECK(t.Eval("SUM(INDIRECT(\"Table1\"))") == "66");
  CHECK(t.Eval("SUM(INDIRECT(\"Table1[[#Headers],[Qty]]\"))") == "0");
  CHECK(t.Eval("INDIRECT(\"Table1[Nope]\")") == "#REF!");
}

TEST_CASE("Round8 tables: ListColumns.Add(1) adds the table's first column instead of moving the table") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
  t.d.Recalc();
  REQUIRE(t.d.TableInsertColumn(t.sheet(), id, 0));
  t.d.Recalc();
  CHECK(TableOf(t, id).range == Rect{0, 0, 4, 3});  // B1:D5: the table only moved right
  REQUIRE(TableOf(t, id).columns.size() == 4);
  CHECK(t.T("A1") == "Column1");
  CHECK(TableOf(t, id).columns[1].name == "Name");
  CHECK(t.T("B2") == "a");
  CHECK(t.V("A2").IsEmpty());
  CHECK(t.T("B5") == "Total");  // the totals row follows its columns
  CHECK(t.F("D5") == "=SUBTOTAL(109,[Price])");
  CHECK(t.N("D5") == 60);
  CHECK(t.Eval("SUM(Table1[Qty])") == "6");
  // inside the table the totals stay with their columns too
  REQUIRE(t.d.TableInsertColumn(t.sheet(), id, 2));
  CHECK(TableOf(t, id).columns[3].name == "Qty");
  CHECK(TableOf(t, id).columns[4].totals_func == 109);
  CHECK(t.F("E5") == "=SUBTOTAL(109,[Price])");
}

TEST_CASE("Round8 tables: a sheet column inserted inside a table keeps the totals with their columns") {
  // the list of columns was sized from its end: every column after the new one had its neighbor's totals function
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
  t.d.Recalc();
  t.d.InsertCols(t.sheet(), 2, 2);
  REQUIRE(TableOf(t, id).columns.size() == 5);
  CHECK(TableOf(t, id).columns[4].name == "Price");
  CHECK(TableOf(t, id).columns[4].totals_func == 109);
  CHECK(TableOf(t, id).columns[2].totals_func == 0);
}

TEST_CASE("Round8 tables: Fill Down over whole rows through a table's last row grows it by those rows") {
  // the growth it asked for went across the whole rows and was refused as wider than the table
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  const Rect before = TableOf(t, id).range;
  t.d.FillDown(t.sheet(), Rect{1, 0, before.r1 + 1, yc::core::kMaxCols - 1}, false);
  CHECK(TableOf(t, id).range == Rect{before.r0, before.c0, before.r1 + 1, before.c1});
}

TEST_CASE("Round8 tables: a filter on a table leaves the rows under it alone") {
  // Excel 16, measured 2026-12-02: values right under the table were filtered with it
  yctest::Doc t;
  for (int r = 1; r <= 7; ++r) t.Set(("A" + std::to_string(r)).c_str(), r == 1 ? "v" : std::to_string(r));
  REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 0, 4, 0}, true, "", nullptr));
  yc::model::FilterColumn f;
  f.kind = 2;
  f.crit1 = ">100";
  t.d.SetFilterColumn(t.sheet(), f);
  CHECK(t.d.S(t.sheet())->rows->IsHidden(4));
  CHECK_FALSE(t.d.S(t.sheet())->rows->IsHidden(5));
  CHECK_FALSE(t.d.S(t.sheet())->rows->IsHidden(6));
}

TEST_CASE("Round8 tables: a formula typed over a calculated column replaces it in every row") {
  yctest::Doc t;
  SalesTable(t);
  t.Set("D1", "Twice");
  t.Set("D2", "=[@Qty]*2");
  CHECK(t.F("D4") == "=[@Qty]*2");
  t.Set("D3", "=[@Qty]*3");
  CHECK(t.F("D2") == "=[@Qty]*3");  // only D3 changed
  CHECK(t.F("D4") == "=[@Qty]*3");
  CHECK(t.N("D4") == 9);
  // a column whose cells differ isn't one formula: typing keeps the others
  t.Set("D4", "7");
  t.Set("D2", "=[@Qty]*4");
  CHECK(t.F("D3") == "=[@Qty]*3");
  CHECK(t.N("D4") == 7);
}

TEST_CASE("Round8 tables: ShowHeaders off starts the table at its data, on brings the names back") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  t.Set("E1", "=Table1[[#Headers],[Qty]]");
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.header = false; }));
  t.d.Recalc();
  CHECK(TableOf(t, id).range == Rect{1, 0, 3, 2});  // A2:C4 (it stayed A1:C4 with the header row as data)
  CHECK(TableOf(t, id).Data() == Rect{1, 0, 3, 2});
  CHECK(t.V("A1").IsEmpty());
  CHECK(t.V("B1").IsEmpty());
  CHECK(TableOf(t, id).columns[1].name == "Qty");
  CHECK(t.T("E1") == "#REF!");
  CHECK(t.Eval("SUM(Table1[Qty])") == "6");
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.header = true; }));
  t.d.Recalc();
  CHECK(TableOf(t, id).range == Rect{0, 0, 3, 2});
  CHECK(t.T("A1") == "Name");
  CHECK(t.T("C1") == "Price");
  CHECK(t.T("A2") == "a");
  CHECK(t.T("E1") == "Qty");
}

TEST_CASE("Round8 tables: ShowHeaders on at the top of the sheet makes a row for the headers") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.header = false; }));
  t.Set("A1", "busy");
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.header = true; }));
  CHECK(TableOf(t, id).range == Rect{1, 0, 4, 2});
  CHECK(t.T("A1") == "busy");
  CHECK(t.T("A2") == "Name");
  CHECK(t.T("A3") == "a");
}

TEST_CASE("Round8 tables: the totals row counts a last column of text") {
  yctest::Doc t;
  t.Set("A1", "Qty");
  t.Set("B1", "Name");
  t.Set("A2", "1");
  t.Set("B2", "a");
  t.Set("A3", "2");
  t.Set("B3", "b");
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 2, 1}, true, "", &err);
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
  t.d.Recalc();
  CHECK(t.F("B4") == "=SUBTOTAL(103,[Name])");  // 109: a sum of text, 0
  CHECK(t.N("B4") == 2);
  CHECK(t.T("A4") == "Total");
}

TEST_CASE("Round8 tables: headers become text, and repeated ones skip the names other headers hold") {
  yctest::Doc t;
  t.Set("A1", "2024");
  t.Set("B1", "TRUE");
  t.Set("C1", "=1+1");
  t.Set("A2", "1");
  t.Set("B2", "1");
  t.Set("C2", "1");
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 1, 2}, true, "", &err);
  REQUIRE(id != 0);
  CHECK(t.V("A1").IsString());  // kept the number
  CHECK(t.T("A1") == "2024");
  CHECK(t.V("B1").IsString());
  CHECK(t.T("B1") == "TRUE");
  CHECK(t.V("C1").IsString());
  CHECK(t.T("C1") == "2");
  CHECK(t.d.S(t.sheet())->GetFormula(0, 2) == 0);  // stayed a live formula
  CHECK(t.Eval("SUM(Table1[2024])") == "1");
  // a formula written into a header later is its value before it is calculated, as in Excel
  t.Set("C1", "=5*5");
  CHECK(t.V("C1").IsString());
  CHECK(t.T("C1") == "0");
  CHECK(t.d.S(t.sheet())->GetFormula(0, 2) == 0);
  CHECK(TableOf(t, id).columns[2].name == "0");
  // a, a, (blank), A, a2: Excel's a, a3, Column4, A5, a2 (it renamed the user's own a2)
  yctest::Doc u;
  const char* heads[] = {"a", "a", "", "A", "a2"};
  for (int j = 0; j < 5; ++j) {
    const std::string col(1, static_cast<char>('A' + j));
    if (heads[j][0]) u.Set((col + "1").c_str(), heads[j]);
    u.Set((col + "2").c_str(), "1");
  }
  REQUIRE(u.d.AddTable(u.sheet(), Rect{0, 0, 1, 4}, true, "", &err) != 0);
  CHECK(u.T("A1") == "a");
  CHECK(u.T("B1") == "a3");
  CHECK(u.T("C1") == "Column4");
  CHECK(u.T("D1") == "A5");
  CHECK(u.T("E1") == "a2");
  // the text headers keep their names first, the others are named after them in column order (Excel 16, measured
  // 2026-12-03, data_diff seed 905)
  const std::vector<std::pair<std::vector<std::string>, std::vector<std::string>>> cases = {
      {{"20", "'20", "x"}, {"202", "20", "x"}},
      {{"20", "202", "'20"}, {"202", "2023", "20"}},
      {{"TRUE", "'TRUE", "x"}, {"TRUE2", "TRUE", "x"}},
      {{"20", "", "'20", "x"}, {"202", "Column3", "20", "x"}},
      {{"20", "", "'202", "'20"}, {"203", "Column4", "202", "20"}},
      {{"20", "a", "a", "'20"}, {"202", "a", "a3", "20"}},
      {{"20", "20", "x"}, {"20", "202", "x"}},
  };
  for (const auto& [in, want] : cases) {
    yctest::Doc v;
    for (size_t j = 0; j < in.size(); ++j) {
      const std::string col(1, static_cast<char>('A' + j));
      if (!in[j].empty()) v.Set((col + "1").c_str(), in[j]);
      v.Set((col + "2").c_str(), "1");
    }
    REQUIRE(v.d.AddTable(v.sheet(), Rect{0, 0, 1, static_cast<uint32_t>(in.size() - 1)}, true, "", &err) != 0);
    for (size_t j = 0; j < in.size(); ++j) {
      INFO(in[0] << " " << j);
      CHECK(v.T((std::string(1, static_cast<char>('A' + j)) + "1").c_str()) == want[j]);
    }
  }
}

TEST_CASE("Round8 tables: references to a deleted column or table are #REF!") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  t.Set("E1", "=SUM(Table1[Qty])");
  t.Set("E2", "=SUM(Table1[Price])");
  t.Set("E3", "=SUM(Table1[[Name]:[Price]])");
  std::string err;
  REQUIRE(t.d.DefineName(yc::model::NameDef{"QtyCol", "=Table1[Qty]", -1}, &err));
  REQUIRE(t.d.TableDeleteColumn(t.sheet(), id, 1));
  t.d.Recalc();
  CHECK(t.F("D1") == "=SUM(#REF!)");  // kept Table1[Qty], and came back with a column named Qty
  CHECK(t.F("D2") == "=SUM(Table1[Price])");
  CHECK(t.N("D2") == 60);
  CHECK(t.F("D3") == "=SUM(Table1[[Name]:[Price]])");
  CHECK(RefersTo(t, "QtyCol") == "#REF!");
  REQUIRE(TableOf(t, id).columns.size() == 2);
  CHECK(TableOf(t, id).columns[1].name == "Price");
  t.Set("B1", "Qty");
  CHECK(t.F("D1") == "=SUM(#REF!)");
  // Resize that leaves a column out
  yctest::Doc r;
  const uint32_t rid = SalesTable(r);
  r.Set("E1", "=SUM(Table1[Price])");
  r.Set("E2", "=SUM(Table1[Qty])");
  REQUIRE(r.d.ResizeTable(r.sheet(), rid, Rect{0, 0, 3, 1}, &err));
  r.d.Recalc();
  CHECK(r.F("E1") == "=SUM(#REF!)");
  CHECK(r.F("E2") == "=SUM(Table1[Qty])");
  // ListObject.Delete: the table's references are #REF! (they pointed at the emptied cells)
  yctest::Doc d;
  const uint32_t did = SalesTable(d);
  d.Set("E1", "=SUM(Table1[Qty])");
  d.Set("E2", "=ROWS(Table1)");
  REQUIRE(d.d.DeleteTable(d.sheet(), did, false));
  d.d.Recalc();
  CHECK(d.F("E1") == "=SUM(#REF!)");
  CHECK(d.F("E2") == "=ROWS(#REF!)");
  // Convert to Range keeps them as cells, the name alone too
  yctest::Doc c;
  const uint32_t cid = SalesTable(c);
  c.Set("E1", "=SUM(Table1[Qty])");
  c.Set("E2", "=ROWS(Table1)");
  REQUIRE(c.d.DeleteTable(c.sheet(), cid, true));
  c.d.Recalc();
  // named with their sheet, as Excel 16 writes them (measured: Trades[Qty] is Sheet1!$C$3:$C$6, [@Qty] Sheet1!$C3)
  const std::string sn = c.d.S(c.sheet())->name;
  CHECK(c.F("E1") == "=SUM(" + sn + "!$B$2:$B$4)");
  CHECK(c.F("E2") == "=ROWS(" + sn + "!$A$2:$C$4)");  // #NAME?
  CHECK(c.N("E2") == 3);
  yctest::Doc a;
  const uint32_t aid = SalesTable(a);
  a.Set("C2", "=[@Qty]*2");
  REQUIRE(a.d.DeleteTable(a.sheet(), aid, true));
  a.d.Recalc();
  CHECK(a.F("C2") == "=" + a.d.S(a.sheet())->name + "!$B2*2");
  CHECK(a.N("C2") == 2);
}

TEST_CASE("Round8 tables: Resize moves the totals row and continues calculated columns") {
  yctest::Doc t;
  t.Set("A1", "Name");
  t.Set("B1", "Qty");
  t.Set("A2", "a");
  t.Set("B2", "1");
  t.Set("A3", "b");
  t.Set("B3", "2");
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 2, 1}, true, "", &err);
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
  t.d.Recalc();
  REQUIRE(t.F("B4") == "=SUBTOTAL(109,[Qty])");
  REQUIRE(t.d.ResizeTable(t.sheet(), id, Rect{0, 0, 4, 1}, &err));
  t.d.Recalc();
  CHECK(TableOf(t, id).range == Rect{0, 0, 4, 1});
  CHECK(t.T("A5") == "Total");  // stayed in row 4, row 5 blank
  CHECK(t.F("B5") == "=SUBTOTAL(109,[Qty])");
  CHECK(t.N("B5") == 3);
  CHECK(t.V("A4").IsEmpty());
  CHECK(t.V("B4").IsEmpty());
  // a calculated column continues into the new rows
  yctest::Doc u;
  const uint32_t uid = SalesTable(u);
  u.Set("D1", "Twice");
  u.Set("D2", "=[@Qty]*2");
  REQUIRE(u.d.ResizeTable(u.sheet(), uid, Rect{0, 0, 5, 3}, &err));
  u.d.Recalc();
  CHECK(u.F("D5") == "=[@Qty]*2");  // blank
  CHECK(u.F("D6") == "=[@Qty]*2");
  CHECK(u.V("C5").IsEmpty());
}

TEST_CASE("Round8 tables: the last data row can be deleted, the table keeps its header") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  t.Set("A6", "x");
  REQUIRE(t.d.TableDeleteRow(t.sheet(), id, 0));
  REQUIRE(t.d.TableDeleteRow(t.sheet(), id, 0));
  CHECK(t.T("A4") == "x");  // the rows below the table's cells move up with them
  REQUIRE(t.d.TableDeleteRow(t.sheet(), id, 0));  // refused: the table row can't be changed
  t.d.Recalc();
  CHECK(TableOf(t, id).range == Rect{0, 0, 0, 2});
  CHECK_FALSE(TableOf(t, id).HasData());
  CHECK(t.V("A2").IsEmpty());
  CHECK(t.V("C2").IsEmpty());
  CHECK(t.T("A4") == "x");  // the emptied row stays
  CHECK(t.Eval("SUM(Table1[Qty])") == "0");
  // typing under the header gives it a row again
  t.Set("A2", "d");
  CHECK(TableOf(t, id).range == Rect{0, 0, 1, 2});
}

TEST_CASE("Round8 tables: column names with escaped brackets or leading spaces") {
  yctest::Doc t;
  t.Set("A1", "[x]");
  t.d.SetValue(t.sheet(), 0, 1, yc::core::Value::String("  lead"));  // as typed, with its spaces
  t.Set("C1", "Unit Price");
  t.Set("A2", "4");
  t.Set("B2", "8");
  t.Set("C2", "1");
  std::string err;
  REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 0, 1, 2}, true, "", &err) != 0);
  t.Set("E1", "=SUM(Table1['[x']])");
  CHECK(t.F("E1") == "=SUM(Table1['[x']])");  // Table1[[x']]], #REF!
  CHECK(t.N("E1") == 4);
  t.Set("E2", "=SUM(Table1[[  lead]])");
  CHECK(t.F("E2") == "=SUM(Table1[[  lead]])");  // Table1[lead], #REF!
  CHECK(t.N("E2") == 8);
  // one column without inner brackets, as Excel writes it
  t.Set("E3", "=SUM(Table1[[Unit Price]])");
  CHECK(t.F("E3") == "=SUM(Table1[Unit Price])");
  CHECK(t.N("E3") == 1);
  t.Set("E4", "=SUM(Table1[[#Headers],['[x']]])");
  CHECK(t.F("E4") == "=SUM(Table1[[#Headers],['[x']]])");
}

TEST_CASE("Round8 tables: Sheet!Table1[...] is taken and written without the sheet") {
  yctest::Doc t;
  SalesTable(t);
  const std::string sheet = t.d.wb().sheets[0]->name;
  REQUIRE(t.Set("E1", "=SUM(" + sheet + "!Table1[Qty])"));  // a formula error
  CHECK(t.F("E1") == "=SUM(Table1[Qty])");
  CHECK(t.N("E1") == 6);
}

TEST_CASE("Round8 tables: structured references read back as Excel writes them") {
  yctest::Doc t;
  SalesTable(t);
  t.Set("E1", "=ROWS(Table1[#Data])");
  CHECK(t.F("E1") == "=ROWS(Table1[#Data])");  // =ROWS(Table1)
  CHECK(t.N("E1") == 3);
  t.Set("E2", "=SUM(Table1[[#Data],[Qty]:[Price]])");
  CHECK(t.F("E2") == "=SUM(Table1[[#Data],[Qty]:[Price]])");
  t.Set("E3", "=SUM(Table1[[#Headers],[#Data],[Qty]])");
  CHECK(t.F("E3") == "=SUM(Table1[[#Headers],[#Data],[Qty]])");  // #Data first
  t.Set("E4", "=SUM(Table1[@])");
  CHECK(t.F("E4") == "=SUM(Table1[@])");  // Table1[#This Row]
  // inside its own table a formula leaves the table's name out
  t.Set("D1", "Next");
  t.Set("D2", "=Table1[[#This Row],[Qty]]+1");
  CHECK(t.F("D2") == "=[@Qty]+1");  // =Table1[@Qty]+1
  CHECK(t.F("D4") == "=[@Qty]+1");
  CHECK(t.N("D4") == 4);
  t.Set("D3", "=Table1[@Qty]+SUM(Table1[Qty])");
  CHECK(t.F("D3") == "=[@Qty]+SUM([Qty])");
  CHECK(t.N("D2") == 7);
  t.Set("F2", "=Table1[@Qty]");  // outside it keeps it
  CHECK(t.F("F2") == "=Table1[@Qty]");
}

TEST_CASE("Table columns inserted together are the columns inserted one by one", "[table]") {
  // a column at a time each moved the cells to its right and wrote every formula of the sheet for its new place: seven
  // columns of a 300,000-row table took 3 s
  for (const int64_t pos : {int64_t{0}, int64_t{1}, int64_t{2}, int64_t{-1}}) {
    for (const uint32_t count : {2u, 3u, 5u}) {
      for (const bool totals : {false, true}) {
        const auto make = [&](yctest::Doc& t) {
          const uint32_t id = SalesTable(t);
          t.Set("D2", "=[@Qty]*[@Price]");                       // a calculated column
          t.Set("G1", "=SUM(Table1[Price])");                     // formulas beside it that read it
          t.Set("G2", "=C3*2");
          t.Set("H5", "beside");
          t.Set("A7", "under");
          yc::model::CfRule rule;
          rule.type = yc::model::CfType::Expression;
          rule.ranges = {Rect{1, 0, 3, 3}};
          rule.formula1 = "$B2>1";
          t.d.SetCondFormats(t.sheet(), {rule});
          yc::model::DvRule list;
          list.type = yc::model::DvType::List;
          list.formula1 = "1,2,3";
          t.d.SetValidation(t.sheet(), Rect{1, 1, 3, 1}, list);
          if (totals) t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; });
          t.d.Recalc();
          return id;
        };
        yctest::Doc one, all;
        const uint32_t id1 = make(one), id2 = make(all);
        one.d.Begin("columns");
        for (uint32_t k = 0; k < count; ++k) REQUIRE(one.d.TableInsertColumn(one.sheet(), id1, pos < 0 ? pos : pos + static_cast<int64_t>(k)));
        one.d.Commit();
        one.d.Recalc();
        all.d.Begin("columns");
        const Rect was = TableOf(all, id2).range;
        const bool made = all.d.TableInsertColumns(all.sheet(), id2, pos, count);
        const Rect now = TableOf(all, id2).range;
        INFO("the table was " << was.r0 << "," << was.c0 << ":" << was.r1 << "," << was.c1 << " and is " << now.r0 << "," << now.c0 << ":" << now.r1 << "," << now.c1);
        REQUIRE(made);
        all.d.Commit();
        all.d.Recalc();
        INFO("position " << pos << ", " << count << " columns" << (totals ? ", a totals row" : ""));
        CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(one.d.wb()));
        REQUIRE(all.d.Undo());
        yctest::Doc fresh;
        make(fresh);
        CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(fresh.d.wb()));
      }
    }
  }
}

TEST_CASE("A name with nothing in its brackets is the name alone, as it is written back", "[table][formula]") {
  // Table1[] is written back as Table1 (Excel 16, measured 2026-12-27), so it is read as Table1: whatever the name is
  // (a table, a defined name, a cell, nothing at all), the workbook calculates what its file gives back
  yctest::Doc t;
  SalesTable(t);
  const std::string sheet = t.d.wb().sheets[0]->name;
  std::string err;
  REQUIRE(t.d.DefineName(yc::model::NameDef{"rate", "=5", -1}, &err));
  const struct {
    const char* cell;
    std::string typed, kept, shown;
  } cases[] = {
      {"E1", "=ROWS(Table1[])", "=ROWS(Table1)", "3"},
      {"E2", "=SUM(Table1[ ])", "=SUM(Table1[[ ]])", "#REF!"},  // (a column named with a space)
      {"E3", "=SUM(" + sheet + "!Table1[])", "=SUM(" + sheet + "!Table1)", "66"},
      {"E4", "=rate[]+1", "=rate+1", "6"},
      {"E5", "=B2[]", "=B2", "1"},
      {"E6", "=+Nothing[]", "=+Nothing", "#NAME?"},
      {"E7", "=ROWS(Nothing[Qty])", "=ROWS(Nothing[Qty])", "#REF!"},  // (a reference into a table, as it was)
      {"E8", "=ROWS(INDIRECT(\"Table1[]\"))", "=ROWS(INDIRECT(\"Table1[]\"))", "3"},
  };
  // inner brackets with no column in them are refused, as Excel 16 refuses them (they were written back as Table1)
  for (const char* typed : {"=SUM(Table1[[]])", "=SUM(Table1[[]:[Qty]])", "=SUM(Table1[[Qty]:[]])", "=SUM(Table1[[#Data],[]])"}) {
    INFO(typed);
    CHECK_FALSE(t.Set("F1", typed));
  }
  for (const auto& c : cases) {
    INFO(c.typed);
    t.Set(c.cell, c.typed);
    CHECK(t.F(c.cell) == c.kept);
    CHECK(t.T(c.cell) == c.shown);
  }
  auto r = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(r.ok);
  yc::engine::Document again(std::move(r.wb));
  again.RecalcAll();
  for (const auto& c : cases) {
    INFO(c.typed);
    const auto p = yctest::Doc::P(c.cell);
    CHECK(again.GetInputText(again.wb().sheets[0]->id, p.row, p.col) == c.kept);
    CHECK(yc::engine::DisplayTextOf(again.GetValue(again.wb().sheets[0]->id, p.row, p.col), "General") == c.shown);
  }
}

TEST_CASE("A table column deleted any way leaves #REF! where formulas pointed at it (Excel 16, measured)") {
  for (int how = 0; how < 3; ++how) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* cells[3][3] = {{"k", "v", "w"}, {"a", "1", "10"}, {"b", "2", "20"}};
    for (uint32_t r = 0; r < 3; ++r) {
      for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, r, c, cells[r][c]);
    }
    const uint32_t id = t.d.AddTable(sh, yc::core::Rect{0, 0, 2, 2}, true, "TableStyleMedium2");
    REQUIRE(id);
    const std::string tn = t.d.S(sh)->tables->front().name;
    t.d.SetInput(sh, 0, 7, ("=SUM(" + tn + "[v])").c_str());  // H1
    t.d.SetInput(sh, 1, 7, ("=SUM(" + tn + "[w])").c_str());  // H2
    if (how == 0) t.d.DeleteCols(sh, 1, 1);                                     // column B, the middle one
    if (how == 1) t.d.DeleteCells(sh, yc::core::Rect{0, 1, 2, 1}, false);       // B1:B3 shifted left
    if (how == 2) REQUIRE(t.d.TableDeleteColumn(sh, id, 1));                     // Table Design: Delete Table Columns
    t.d.Recalc();
    const uint32_t col = 6;  // H moves to G: with the whole column, or with the table's rows
    CAPTURE(how);
    const auto* tb = t.d.S(sh)->tables->empty() ? nullptr : &t.d.S(sh)->tables->front();
    REQUIRE(tb);
    REQUIRE(tb->columns.size() == 2);
    CHECK(tb->columns[0].name == "k");
    CHECK(tb->columns[1].name == "w");
    // H1 moved to G1 with its row (row 1 is one of the table's rows); H2 too
    CHECK(t.d.GetFormulaA1(sh, 0, col) == "=SUM(#REF!)");
    CHECK(t.d.GetFormulaA1(sh, 1, col) == "=SUM(" + tn + "[w])");
    CHECK(t.d.S(sh)->GetValue(1, col).AsDouble() == 30);
    // a column named v again (typed beside the table, which grows) doesn't take the formula over
    t.d.SetInput(sh, 0, 2, "v");
    t.d.Recalc();
    CHECK(t.d.GetFormulaA1(sh, 0, col) == "=SUM(#REF!)");
  }
}

TEST_CASE("A table deleted with its rows, columns or cells leaves #REF! where formulas named it (Excel 16, measured)") {
  for (int how = 0; how < 3; ++how) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* cells[3][2] = {{"k", "v"}, {"a", "1"}, {"b", "2"}};
    for (uint32_t r = 0; r < 3; ++r) {
      for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r + 2, c, cells[r][c]);  // A3:B5
    }
    REQUIRE(t.d.AddTable(sh, yc::core::Rect{2, 0, 4, 1}, true, "TableStyleMedium2"));
    const std::string tn = t.d.S(sh)->tables->front().name;
    t.d.SetInput(sh, 0, 7, ("=SUM(" + tn + "[v])").c_str());  // H1
    t.d.SetInput(sh, 1, 7, ("=ROWS(" + tn + ")").c_str());     // H2
    if (how == 0) t.d.DeleteRows(sh, 2, 3);
    if (how == 1) t.d.DeleteCols(sh, 0, 2);
    if (how == 2) t.d.DeleteCells(sh, yc::core::Rect{2, 0, 4, 1}, true);
    t.d.Recalc();
    CAPTURE(how);
    CHECK(t.d.S(sh)->tables->empty());
    const uint32_t col = how == 1 ? 5 : 7;
    CHECK(t.d.GetFormulaA1(sh, 0, col) == "=SUM(#REF!)");
    CHECK(t.d.GetFormulaA1(sh, 1, col) == "=ROWS(#REF!)");
    // a table made again under that name doesn't take them over
    t.d.SetInput(sh, 2, 0, "k");
    t.d.SetInput(sh, 2, 1, "v");
    t.d.SetInput(sh, 3, 0, "a");
    REQUIRE(t.d.AddTable(sh, yc::core::Rect{2, 0, 3, 1}, true, "TableStyleMedium2"));
    t.d.RenameTable(sh, t.d.S(sh)->tables->front().id, tn);
    CHECK(t.d.GetFormulaA1(sh, 0, col) == "=SUM(#REF!)");
  }
}

TEST_CASE("Clearing a whole table deletes it; clearing its body or header keeps it (Excel 16, measured)") {
  for (int how = 0; how < 4; ++how) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* cells[3][2] = {{"k", "v"}, {"a", "1"}, {"b", "2"}};
    for (uint32_t r = 0; r < 3; ++r) {
      for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r + 2, c, cells[r][c]);  // A3:B5
    }
    REQUIRE(t.d.AddTable(sh, yc::core::Rect{2, 0, 4, 1}, true, "TableStyleMedium2"));
    const std::string tn = t.d.S(sh)->tables->front().name;
    t.d.SetInput(sh, 0, 7, ("=SUM(" + tn + "[v])").c_str());  // H1
    const Rect whole{2, 0, 4, 1}, bigger{0, 0, 8, 3}, body{3, 0, 4, 1};
    const Rect r = how == 0 ? whole : how == 1 ? bigger : body;
    t.d.ClearTablesIn(sh, r);
    if (how == 3) t.d.ClearAll(sh, r, yc::engine::kSrcUser, true);
    else t.d.ClearContents(sh, r);
    t.d.Recalc();
    CAPTURE(how);
    if (how < 2) {
      CHECK(t.d.S(sh)->tables->empty());
      CHECK(t.d.GetFormulaA1(sh, 0, 7) == "=SUM(#REF!)");
    } else {
      REQUIRE(t.d.S(sh)->tables->size() == 1);
      CHECK(t.d.GetFormulaA1(sh, 0, 7) == "=SUM(" + tn + "[v])");
      CHECK(t.d.S(sh)->GetValue(0, 7).AsDouble() == 0);
    }
  }
}

TEST_CASE("A whole table cut and pasted goes with its cells; part of one leaves it (Excel 16, measured)") {
  for (int how = 0; how < 4; ++how) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const uint32_t other = t.d.AddSheet("Other");
    const char* cells[3][2] = {{"k", "v"}, {"a", "1"}, {"b", "2"}};
    for (uint32_t r = 0; r < 3; ++r) {
      for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r + 2, c, cells[r][c]);  // A3:B5
    }
    REQUIRE(t.d.AddTable(sh, Rect{2, 0, 4, 1}, true, "TableStyleMedium2"));
    const std::string tn = t.d.S(sh)->tables->front().name;
    t.d.SetInput(sh, 0, 7, ("=SUM(" + tn + "[v])").c_str());  // H1
    t.d.Recalc();
    const std::string before = yc::io::ContentDump(t.d.wb());
    t.d.Begin("move");
    if (how == 0) REQUIRE(t.d.MoveCells(sh, Rect{2, 0, 4, 1}, sh, 9, 3));   // A3:B5 -> D10
    if (how == 1) REQUIRE(t.d.MoveCells(sh, Rect{1, 0, 5, 2}, sh, 9, 3));   // A2:C6 -> D10 (the table at D11)
    if (how == 2) REQUIRE(t.d.MoveCells(sh, Rect{3, 0, 3, 1}, sh, 9, 3));   // A4:B4, a data row
    if (how == 3) REQUIRE(t.d.MoveCells(sh, Rect{2, 0, 4, 1}, other, 9, 3));
    t.d.Commit();
    t.d.Recalc();
    CAPTURE(how);
    CHECK(t.d.GetFormulaA1(sh, 0, 7) == "=SUM(" + tn + "[v])");
    if (how == 2) {
      REQUIRE(t.d.S(sh)->tables->size() == 1);
      CHECK(t.d.S(sh)->tables->front().range == Rect{2, 0, 4, 1});
      CHECK(t.d.S(sh)->GetValue(0, 7).AsDouble() == 2);
    } else {
      const uint32_t at = how == 3 ? other : sh;
      CHECK(t.d.S(how == 3 ? sh : other)->tables->empty());
      REQUIRE(t.d.S(at)->tables->size() == 1);
      const yc::model::Table& tb = t.d.S(at)->tables->front();
      CHECK(tb.name == tn);
      CHECK(tb.range == (how == 1 ? Rect{10, 3, 12, 4} : Rect{9, 3, 11, 4}));
      CHECK(tb.columns[1].name == "v");
      CHECK(t.d.S(sh)->GetValue(0, 7).AsDouble() == 3);
    }
    REQUIRE(t.d.Undo());
    t.d.Recalc();
    CHECK(yc::io::ContentDump(t.d.wb()) == before);
    REQUIRE(t.d.S(sh)->tables->size() == 1);
    CHECK(t.d.S(sh)->tables->front().range == Rect{2, 0, 4, 1});
  }
}

TEST_CASE("Round8 tables: the cells a table grows over take its formats, and only a calculated column continues") {
  // Excel 16 (measured, tblgrow_ cases and rand3_054)
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  auto numfmt = [&](const char* a1, const char* code) {
    const auto p = t.P(a1);
    t.d.ModifyStyle(t.sheet(), Rect::Cell(p.row, p.col), [&](yc::model::Style& s) { s.numfmt = t.d.wb_mut().styles.mut().InternString(code); });
  };
  numfmt("C4", "0.00");
  numfmt("C5", "0%");  // a format of its own, under the table
  t.Set("C3", "=B3*7");
  t.Set("C4", "=B4*7");  // C2 holds a value: not a calculated column
  // a formula under the table makes its row the totals row, the cell keeping its own 0% (Excel 16, measured
  // 2026-11-28 with these steps through Range.Formula: A1:C5, ShowTotals, C5 shows 600%); then A6 under the totals row
  // grows nothing
  t.Set("C5", "=B4*2");  // 6
  t.d.Recalc();
  REQUIRE(TableOf(t, id).range == Rect{0, 0, 4, 2});
  CHECK(TableOf(t, id).totals);
  CHECK(t.T("C5") == "600%");
  t.Set("A6", "d");
  t.d.Recalc();
  REQUIRE(TableOf(t, id).range == Rect{0, 0, 4, 2});
  CHECK(t.V("C6").IsEmpty());
  // beside it: the header is the text of what was typed in the cell's own format, which it keeps (Excel 16, measured
  // again 2026-12-08 by keys and through Range.Value, key_diff seed 7957: "1250%" in 0%, not the 0.00 beside it)
  numfmt("C1", "0.00");
  numfmt("D1", "0%");
  t.Set("D1", "12.5");
  t.d.Recalc();
  REQUIRE(TableOf(t, id).range == Rect{0, 0, 4, 3});
  CHECK(t.V("D1").IsString());
  CHECK(t.T("D1") == "1250%");
  const auto& st = t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(0, 3));
  CHECK(t.d.wb().styles->NumberFormat(st) == "0%");
}

TEST_CASE("A header a table grows over to the right keeps the typed entry's format, not the header's beside it") {
  // Excel 16, measured by keys 2026-12-08 (key_diff seed 7957): 12.5% typed in E1 beside a table whose D1 is bold in 0.00
  // is the header "12.50%" in 0.00%, not bold; 1 1/2 is "1 1/2" in # ?/?; 7 stays General
  for (const auto& [typed, text, code] : std::vector<std::tuple<const char*, const char*, const char*>>{
           {"12.5%", "12.50%", "0.00%"}, {"1 1/2", "1 1/2", "# ?/?"}, {"7", "7", "General"}}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "Name");
    t.Set("B1", "Qty");
    t.Set("A2", "AAPL");
    t.Set("B2", "10");
    const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("A1:B2"), true, "TableStyleMedium2");
    REQUIRE(id != 0);
    t.d.ModifyStyle(sh, yctest::Doc::Range("B1"), [&](yc::model::Style& x) {
      x.bold = true;
      x.numfmt = t.d.wb_mut().styles.mut().InternString("0.00");
    });
    INFO(typed);
    t.d.Begin("type");
    REQUIRE(t.d.SetInput(sh, 0, 2, typed));
    t.d.Commit();
    t.d.Recalc();
    REQUIRE(TableOf(t, id).range == Rect{0, 0, 1, 2});
    CHECK(t.T("C1") == text);
    const auto& st = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, 2));
    CHECK(std::string(t.d.wb().styles->NumberFormat(st)) == code);
    CHECK_FALSE(st.bold);
  }
}

TEST_CASE("A header a table grows over to the right takes what its header row's shared style sets") {
  // Excel 16, measured through Range.Value 2026-12-08 (key_diff seed 7957): 12.5 written in a 0% E1 beside C1:D2 whose
  // headers are both 0.00 is "1250%" in 0.00; both bold, it is "1250%" bold in 0%; headers 0.00 and General leave 0%
  struct Case {
    bool c_num, d_num, c_bold, d_bold;
    const char* code;
    bool bold;
  };
  for (const Case& k : std::vector<Case>{{true, true, false, false, "0.00", false}, {false, false, true, true, "0%", true},
                                         {false, true, false, false, "0%", false}, {true, true, true, false, "0%", false}}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("C1", "H1");
    t.Set("D1", "Hdr");
    t.Set("C2", "a");
    t.Set("D2", "5");
    auto fmt = [&](const char* a, bool num, bool bold) {
      t.d.ModifyStyle(sh, yctest::Doc::Range(a), [&](yc::model::Style& x) {
        if (num) x.numfmt = t.d.wb_mut().styles.mut().InternString("0.00");
        if (bold) x.bold = true;
      });
    };
    fmt("C1", k.c_num, k.c_bold);
    fmt("D1", k.d_num, k.d_bold);
    const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("C1:D2"), true, "TableStyleMedium2");
    REQUIRE(id != 0);
    t.d.ModifyStyle(sh, yctest::Doc::Range("E1"), [&](yc::model::Style& x) { x.numfmt = t.d.wb_mut().styles.mut().InternString("0%"); });
    INFO(k.c_num << k.d_num << k.c_bold << k.d_bold);
    t.d.Begin("write");
    REQUIRE(t.d.SetInput(sh, 0, 4, "12.5"));
    t.d.Commit();
    t.d.Recalc();
    REQUIRE(TableOf(t, id).range == Rect{0, 2, 1, 4});
    CHECK(t.T("E1") == "1250%");
    const auto& st = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, 4));
    CHECK(std::string(t.d.wb().styles->NumberFormat(st)) == k.code);
    CHECK(st.bold == k.bold);
  }
}

TEST_CASE("Round8 tables: a table growing down takes in the ranges that end at its last row") {
  // Excel 16 (measured, tblgrow_refs_ cases): under B1:C3, C4 typed makes =SUM(B2:C3) =SUM(B2:C4), and so the
  // header's C1:C3, $C$2:$C$3 and a name's; one row, one cell and a range wider than the table stay
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.RenameSheet(sh, "Sheet1");
  t.Set("B1", "K");
  t.Set("C1", "V");
  for (int r = 2; r <= 3; ++r) {
    t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r).c_str());
    t.Set(("C" + std::to_string(r)).c_str(), std::to_string(r * 10).c_str());
  }
  REQUIRE(t.d.AddTable(sh, Rect{0, 1, 2, 2}, true, "") != 0);
  t.Set("G1", "=SUM(B2:C3)");
  t.Set("G2", "=SUM($C$2:$C$3)");
  t.Set("G3", "=ROWS(C1:C3)");
  t.Set("G4", "=SUM(C3:C3)");
  t.Set("G5", "=C3");
  t.Set("G6", "=SUM(B2:D3)");
  REQUIRE(t.d.AddName("Rng", "=Sheet1!$C$2:$C$3"));
  t.Set("G7", "=ROWS(Rng)");
  t.d.Recalc();
  t.d.Begin("Typing");
  t.Set("C4", "7");
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.d.S(sh)->tables->front().range == Rect{0, 1, 3, 2});
  CHECK(t.F("G1") == "=SUM(B2:C4)");
  CHECK(t.N("G1") == 62);
  CHECK(t.F("G2") == "=SUM($C$2:$C$4)");
  CHECK(t.F("G3") == "=ROWS(C1:C4)");
  CHECK(t.F("G4") == "=SUM(C3:C3)");
  CHECK(t.F("G5") == "=C3");
  CHECK(t.F("G6") == "=SUM(B2:D3)");
  CHECK(t.N("G7") == 3);
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.F("G1") == "=SUM(B2:C3)");
  CHECK(t.N("G7") == 2);
}

TEST_CASE("Round8: a formula refused under a table changes nothing, the table's size and the formula's range included") {
  // F2, 9, Enter on =SUM(B2:B4) right under a table: the entry is refused (extra content after the formula), and the
  // table grew over it first, its range followed to =SUM(B2:B5), a circular reference, with an Undo step (basics
  // seq470822). Excel leaves everything as it was
  yctest::Doc t;
  t.Set("A1", "Item");
  t.Set("B1", "Qty");
  for (int i = 2; i <= 4; ++i) {
    t.Set(("A" + std::to_string(i)).c_str(), "x");
    t.Set(("B" + std::to_string(i)).c_str(), std::to_string(i));
  }
  t.Set("B5", "=SUM(B2:B4)");  // before the table: typed under it, it would grow the table
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 3, 1}, true, "", &err);
  REQUIRE(id);
  t.d.Recalc();
  t.d.ClearUndo();
  const size_t depth = t.d.UndoDepth();
  t.d.Begin("typing");
  std::string why;
  CHECK_FALSE(t.d.SetInput(t.sheet(), 4, 1, "=SUM(B2:B4)9", &why));
  t.d.Commit();
  t.d.Recalc();
  CHECK_FALSE(why.empty());
  CHECK(t.F("B5") == "=SUM(B2:B4)");
  CHECK(t.d.TableById(t.sheet(), id)->range.r1 == 3);
  CHECK(t.d.circular_cells.empty());
  CHECK(t.d.UndoDepth() == depth);
}

TEST_CASE("Round8: typing beside a table grows it only over a line that holds nothing else") {
  // Excel 16, measured (keys posted to its sheet window): 9 typed in C7 under A1:C6 grows the table while row 7 is
  // empty, and doesn't while B7 holds =SUM(B2:B6), 5 or text; the same for D2 beside it with D4 holding something
  auto make = [](yctest::Doc& t, const char* other, const char* text) {
    t.Set("A1", "Item");
    t.Set("B1", "Qty");
    t.Set("C1", "Price");
    for (int i = 2; i <= 6; ++i) {
      const std::string row = std::to_string(i);
      t.Set(("A" + row).c_str(), "x");
      t.Set(("B" + row).c_str(), std::to_string(i));
      t.Set(("C" + row).c_str(), std::to_string(i * 10));
    }
    if (other) t.Set(other, text);
    std::string err;
    const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 5, 2}, true, "", &err);
    REQUIRE(id);
    return id;
  };
  {
    yctest::Doc t;
    const uint32_t id = make(t, nullptr, nullptr);
    t.Set("C7", "9");
    CHECK(t.d.TableById(t.sheet(), id)->range.r1 == 6);
  }
  for (const char* text : {"=SUM(B2:B6)", "5", "note"}) {
    yctest::Doc t;
    const uint32_t id = make(t, "B7", text);
    t.Set("C7", "9");
    CHECK(t.d.TableById(t.sheet(), id)->range.r1 == 5);
    CHECK(t.F("B7") == text);
    CHECK(t.d.circular_cells.empty());
  }
  {
    yctest::Doc t;
    const uint32_t id = make(t, nullptr, nullptr);
    t.Set("D2", "9");
    CHECK(t.d.TableById(t.sheet(), id)->range.c1 == 3);
  }
  {
    yctest::Doc t;
    const uint32_t id = make(t, "D4", "5");
    t.Set("D2", "9");
    CHECK(t.d.TableById(t.sheet(), id)->range.c1 == 2);
  }
}

TEST_CASE("A formula in a table drops its own name only from one-column references", "[table][round8]") {
  // Excel 16, measured by keys posted to its sheet window: in a table, Table1[@Qty] reads [@Qty] and Table1[Qty]
  // reads [Qty]; Table1[@[Name]:[Qty]], Table1[[Qty]:[Price]] and Table1[[#Headers],[Qty]] keep the name
  yctest::Doc t;
  SalesTable(t);
  t.Set("C2", "=Table1[@Qty]*2");
  CHECK(t.F("C2") == "=[@Qty]*2");
  t.Set("C3", "=SUM(Table1[Qty])");
  CHECK(t.F("C3") == "=SUM([Qty])");
  t.Set("C2", "=Table1[[#Headers],[Qty]]");
  CHECK(t.F("C2") == "=Table1[[#Headers],[Qty]]");
  t.Set("C3", "=COUNTA(Table1[@[Name]:[Qty]])");
  CHECK(t.F("C3") == "=COUNTA(Table1[@[Name]:[Qty]])");
  t.Set("C4", "=SUM(Table1[[Name]:[Qty]])");
  CHECK(t.F("C4") == "=SUM(Table1[[Name]:[Qty]])");
}

TEST_CASE("A table's growth after typing beside it is an Undo step of its own", "[table][round8]") {
  // Excel 16, measured by keys: x typed under a table grows it, and the first Ctrl+Z takes back the growth only (x
  // stays), the second the typing; a formula grows it at once (its structured references read the grown table)
  yctest::Doc t;
  const uint32_t id = SalesTable(t);  // A1:C4
  t.d.ClearUndo();
  t.d.defer_table_growth = true;
  t.d.Begin("typing");
  REQUIRE(t.d.SetInput(t.sheet(), 4, 0, "d"));
  t.d.Commit();
  CHECK(TableOf(t, id).range.r1 == 3);  // not yet
  t.d.GrowDeferredTables();
  CHECK_FALSE(t.d.defer_table_growth);
  CHECK(TableOf(t, id).range.r1 == 4);
  CHECK(t.d.UndoDepth() == 2);
  REQUIRE(t.d.Undo());
  CHECK(TableOf(t, id).range.r1 == 3);
  CHECK(t.V("A5").str() == "d");
  REQUIRE(t.d.Undo());
  CHECK(t.V("A5").IsEmpty());
  // a formula beside it: the growth waits too, a step of its own
  t.d.ClearUndo();
  t.d.defer_table_growth = true;
  t.d.Begin("typing");
  REQUIRE(t.d.SetInput(t.sheet(), 0, 3, "=1+1"));
  t.d.Commit();
  CHECK(TableOf(t, id).range.c1 == 2);
  t.d.GrowDeferredTables();
  CHECK(TableOf(t, id).range.c1 == 3);
  CHECK(t.d.UndoDepth() == 2);
  // a formula under it that makes its totals row: a step of its own too, Ctrl+Z keeps the formula as a plain cell (Excel
  // 16, measured by keys 2026-12-10; feature walk f5-14)
  yctest::Doc u;
  const uint32_t uid = SalesTable(u);  // A1:C4
  u.d.ClearUndo();
  u.d.defer_table_growth = true;
  u.d.Begin("typing");
  REQUIRE(u.d.SetInput(u.sheet(), 4, 1, "=SUM(B2:B4)"));
  u.d.Commit();
  CHECK_FALSE(TableOf(u, uid).totals);
  u.d.GrowDeferredTables();
  CHECK(TableOf(u, uid).totals);
  CHECK(TableOf(u, uid).range.r1 == 4);
  CHECK(u.d.UndoDepth() == 2);
  REQUIRE(u.d.Undo());
  CHECK_FALSE(TableOf(u, uid).totals);
  CHECK(TableOf(u, uid).range.r1 == 3);
  CHECK(u.F("B5") == "=SUM(B2:B4)");
}

TEST_CASE("A calculated column's fill is an Undo step of its own after the typing", "[table][round8]") {
  // Excel 16, measured by keys: =C3*D3 typed into an empty table column fills it; the first Ctrl+Z takes back the
  // fill (the typed cell keeps its formula), the second the typing. Beside the table: fill, growth, typing
  yctest::Doc t;
  t.Set("A1", "Name");
  t.Set("B1", "Qty");
  t.Set("C1", "Price");
  t.Set("D1", "Amt");
  for (int i = 2; i <= 4; ++i) {
    t.Set(("A" + std::to_string(i)).c_str(), "x");
    t.Set(("B" + std::to_string(i)).c_str(), std::to_string(i));
    t.Set(("C" + std::to_string(i)).c_str(), "10");
  }
  std::string err;
  REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 0, 3, 3}, true, "TableStyleMedium2", &err));
  t.d.Recalc();
  t.d.ClearUndo();
  t.d.defer_table_growth = true;
  t.d.Begin("typing");
  REQUIRE(t.d.SetInput(t.sheet(), 1, 3, "=B2*C2"));
  t.d.Commit();
  CHECK(t.F("D3").empty());  // not yet
  t.d.GrowDeferredTables();
  CHECK(t.F("D3") == "=B3*C3");
  CHECK(t.d.UndoDepth() == 2);
  REQUIRE(t.d.Undo());
  CHECK(t.F("D2") == "=B2*C2");
  CHECK(t.F("D3").empty());
  REQUIRE(t.d.Undo());
  CHECK(t.F("D2").empty());
}

TEST_CASE("Create Table guesses a header row as Excel does", "[table][round8]") {
  // Excel 16, measured on each layout through its Create Table dialog (the check box read through UI Automation) and
  // ListObjects.Add(xlGuess), which agree: B2:D6, the first row B2:D2
  struct Layout {
    const char* what;
    std::vector<std::vector<const char*>> rows;  // B..D, rows 2..6; "" blank, "=..." a formula, "#bold" the row bold
    bool header;
  };
  const std::vector<Layout> layouts = {
      {"text over numbers", {{"Sym", "Qty", "Px"}, {"S3", "3", "6"}, {"S4", "4", "8"}, {"S5", "5", "10"}, {"S6", "6", "12"}}, true},
      {"all numbers", {{"4", "6", "8"}, {"6", "9", "12"}, {"8", "12", "16"}, {"10", "15", "20"}, {"12", "18", "24"}}, false},
      {"all text", {{"a", "b", "c"}, {"d", "e", "f"}, {"g", "h", "i"}, {"j", "k", "l"}, {"m", "n", "o"}}, false},
      {"a year among the headers", {{"Sym", "2024", "Px"}, {"S3", "3", "6"}, {"S4", "4", "8"}, {"S5", "5", "10"}, {"S6", "6", "12"}}, true},
      {"one number under text", {{"a", "b", "c"}, {"d", "5", "f"}, {"g", "h", "i"}, {"j", "k", "l"}, {"m", "n", "o"}}, true},
      {"a number three rows down", {{"a", "b", "c"}, {"d", "e", "f"}, {"g", "5", "i"}, {"j", "k", "l"}, {"m", "n", "o"}}, true},
      {"a number over text", {{"a", "5", "c"}, {"d", "e", "f"}, {"g", "h", "i"}, {"j", "k", "l"}, {"m", "n", "o"}}, true},
      {"text over dates", {{"Sym", "Day", "Px"}, {"S3", "=DATE(2026,1,3)", "p"}, {"S4", "=DATE(2026,1,4)", "p"}, {"S5", "=DATE(2026,1,5)", "p"}, {"S6", "=DATE(2026,1,6)", "p"}}, true},
      {"a blank header", {{"Sym", "", "Px"}, {"S3", "3", "6"}, {"S4", "4", "8"}, {"S5", "5", "10"}, {"S6", "6", "12"}}, false},
      {"blanks in the second row", {{"Sym", "Qty", "Px"}, {"x", "", ""}, {"4", "4", "8"}, {"5", "5", "10"}, {"6", "6", "12"}}, false},
  };
  for (const Layout& l : layouts) {
    yctest::Doc t;
    for (size_t i = 0; i < l.rows.size(); ++i) {
      for (size_t j = 0; j < l.rows[i].size(); ++j) {
        if (!*l.rows[i][j]) continue;
        const std::string a = std::string(1, static_cast<char>('B' + j)) + std::to_string(i + 2);
        t.Set(a.c_str(), l.rows[i][j]);
      }
    }
    t.d.Recalc();
    INFO(l.what);
    CHECK(yc::engine::GuessHeaderRow(*t.d.wb().styles, *t.d.S(t.sheet()), Rect{1, 1, 5, 3}) == l.header);
  }
  // all text, the first row bold: a header
  yctest::Doc t;
  for (int r = 2; r <= 6; ++r) {
    for (char c = 'B'; c <= 'D'; ++c) t.Set((std::string(1, c) + std::to_string(r)).c_str(), std::string(1, c) + std::to_string(r));
  }
  t.d.ModifyStyle(t.sheet(), Rect{1, 1, 1, 3}, [](yc::model::Style& x) { x.bold = true; });
  CHECK(yc::engine::GuessHeaderRow(*t.d.wb().styles, *t.d.S(t.sheet()), Rect{1, 1, 5, 3}));
}

TEST_CASE("a header row is guessed as Excel guesses it: 3,422 measured blocks", "[table]") {
  struct Block {
    const char* rows;
    bool header;
  };
  static const Block blocks[] = {
#include "excel_measured_headers.inc"
  };
  static const std::map<char, std::array<const char*, 2>> kTyped = {
      {'n', {"10", "20"}}, {'t', {"ab", "cd"}}, {'d', {"1/5/2026", "2/6/2026"}}, {'p', {"12%", "5%"}}, {'c', {"$5", "$7"}}, {'h', {"8:30", "9:15"}}, {'b', {"TRUE", "FALSE"}},
      {'e', {"=1/0", "=NA()"}}, {'T', {"=\"a\"&\"b\"", "=\"c\""}}, {'N', {"=1+9", "=2*3"}}, {'m', {"1,234", "5,678"}}, {'D', {"1/5/2026 8:30", "2/6/2026 9:00"}}};
  int bad = 0;
  yctest::Doc t;
  for (const Block& b : blocks) {
    t.d.ClearContents(t.sheet(), Rect{0, 0, 9, 9});
    t.d.ModifyStyle(t.sheet(), Rect{0, 0, 9, 9}, [](yc::model::Style& x) { x = yc::model::Style{}; });
    uint32_t r = 2, c = 2, c1 = 2;
    for (const char* p = b.rows; *p; ++p) {
      if (*p == '/') {
        ++r, c = 2;
        continue;
      }
      if (*p != '_') t.d.SetInput(t.sheet(), r, c, kTyped.at(*p)[(r + c) % 2]);
      c1 = std::max(c1, c++);
    }
    t.d.Recalc();
    if (yc::engine::GuessHeaderRow(*t.d.wb().styles, *t.d.S(t.sheet()), Rect{2, 2, r, c1}) == b.header) continue;
    if (++bad < 10) FAIL_CHECK(b.rows << (b.header ? " is a header" : " is no header"));
  }
  CHECK(bad == 0);
  // capitals over other text (measured)
  for (const auto& [a, b, header] : {std::tuple{"AAPL", "Aapl", true}, {"A-B", "10a", true}, {"AAPL", "X", false}, {"Aapl", "AAPL", false}, {"iPhone", "x", false},
                                         {"AAPL", "'10", false}}) {  // a text without letters (data_diff seed 902)
    yctest::Doc d;
    d.Set("A1", a);
    d.Set("A2", b);
    CHECK(yc::engine::GuessHeaderRow(*d.d.wb().styles, *d.d.S(d.sheet()), Rect{0, 0, 1, 0}) == header);
  }
}

TEST_CASE("AutoFormat As You Type knows a typed address as Excel does", "[hyperlink][round8]") {
  // Excel 16, measured by keys: each typed text and the link it got (Hyperlinks(1).Address), or none
  using yc::engine::AutoLinkAddress;
  CHECK(AutoLinkAddress("http://example.com") == "http://example.com/");
  CHECK(AutoLinkAddress("https://example.com") == "https://example.com/");
  CHECK(AutoLinkAddress("ftp://example.com") == "ftp://example.com/");
  CHECK(AutoLinkAddress("http://example.com/a/b") == "http://example.com/a/b");
  CHECK(AutoLinkAddress("http://example.com.tw:8080") == "http://example.com.tw:8080/");
  CHECK(AutoLinkAddress("www.example.com") == "http://www.example.com/");
  CHECK(AutoLinkAddress("www.example.com/x") == "http://www.example.com/x");
  CHECK(AutoLinkAddress("mailto:a@b.com") == "mailto:a@b.com");
  CHECK(AutoLinkAddress("a@b.com") == "mailto:a@b.com");
  CHECK(AutoLinkAddress("a@b") == "mailto:a@b");
  CHECK(AutoLinkAddress("example.com").empty());
  CHECK(AutoLinkAddress("http:/x").empty());
  CHECK(AutoLinkAddress("buy 2 @ 150").empty());  // a space: not an address
  CHECK(AutoLinkAddress("=[@Qty]").empty());  // a formula (pointed at in a table: key_diff seed 7910)
  CHECK(AutoLinkAddress("=SUM(1,[@Name])").empty());
  CHECK(AutoLinkAddress("").empty());
}

TEST_CASE("A row typed under a list takes its formats and formulas as Excel's", "[extendlist][round8]") {
  // Excel 16, measured by keys (Extend data range formats and formulas, its default): a header in row 1, the list in
  // rows 2..last, then a value typed in the next row
  auto list = [](yctest::Doc& t, int last, const char* formula, std::initializer_list<int> without) {
    t.Set("A1", "Sym");
    t.Set("B1", "Qty");
    t.Set("C1", "Px");
    t.Set("D1", "Amt");
    for (int r = 2; r <= last; ++r) {
      const std::string n = std::to_string(r);
      t.Set(("A" + n).c_str(), "s" + n);
      t.Set(("B" + n).c_str(), n);
      t.Set(("C" + n).c_str(), std::to_string(r * 10));
      if (std::find(without.begin(), without.end(), r) == without.end()) t.Set(("D" + n).c_str(), std::string(formula) + n + (formula[1] == 'L' ? ")" : ""));
    }
    t.d.Recalc();
  };
  auto type = [](yctest::Doc& t, const char* a, const char* text) {
    const yc::core::CellPos p = yctest::Doc::P(a);
    REQUIRE(t.d.SetInput(t.sheet(), p.row, p.col, text));
    t.d.ExtendList(t.sheet(), p.row, p.col);
  };
  {
    yctest::Doc t;  // =LEN(A) in 5 of 5 rows: A7 typed fills D7
    list(t, 6, "=LEN(A", {});
    type(t, "A7", "x");
    CHECK(t.F("D7") == "=LEN(A7)");
  }
  {
    yctest::Doc t;  // 4 of 5, the row above among them: filled
    list(t, 6, "=LEN(A", {3});
    type(t, "A7", "x");
    CHECK(t.F("D7") == "=LEN(A7)");
  }
  {
    yctest::Doc t;  // 4 of 5 but not the row above: no
    list(t, 6, "=LEN(A", {6});
    type(t, "A7", "x");
    CHECK(t.F("D7").empty());
  }
  {
    yctest::Doc t;  // 3 of 5: no
    list(t, 6, "=LEN(A", {3, 5});
    type(t, "A7", "x");
    CHECK(t.F("D7").empty());
  }
  {
    yctest::Doc t;  // three rows only: no; four rows: yes
    list(t, 4, "=LEN(A", {});
    type(t, "A5", "x");
    CHECK(t.F("D5").empty());
    yctest::Doc u;
    list(u, 5, "=LEN(A", {});
    type(u, "A6", "x");
    CHECK(u.F("D6") == "=LEN(A6)");
  }
  {
    yctest::Doc t;  // =B*C waits for both B and C of the new row
    list(t, 5, "=B", {});
    for (int r = 2; r <= 5; ++r) t.Set(("D" + std::to_string(r)).c_str(), "=B" + std::to_string(r) + "*C" + std::to_string(r));
    type(t, "B6", "7");
    CHECK(t.F("D6").empty());
    type(t, "C6", "3");
    CHECK(t.F("D6") == "=B6*C6");
  }
  {
    yctest::Doc t;  // a gap row under the list: no
    list(t, 6, "=LEN(A", {});
    type(t, "A8", "x");
    CHECK(t.F("D8").empty());
  }
  // formats: a run of three or more rows above that share one
  auto bold = [](yctest::Doc& t, std::initializer_list<int> rows) {
    for (int r : rows) t.d.ModifyStyle(t.sheet(), Rect{static_cast<uint32_t>(r - 1), 0, static_cast<uint32_t>(r - 1), 0}, [](yc::model::Style& x) { x.bold = true; });
  };
  auto is_bold = [](yctest::Doc& t, const char* a) {
    const yc::core::CellPos p = yctest::Doc::P(a);
    return t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(p.row, p.col)).bold;
  };
  for (const auto& [rows, want] : std::vector<std::pair<std::vector<int>, bool>>{
           {{2, 3, 4, 5, 6}, true}, {{2, 3, 4, 5}, true}, {{4, 5, 6}, true}, {{2, 4, 6}, false}, {{4, 6}, false}}) {
    yctest::Doc t;
    list(t, 6, "=LEN(A", {});
    for (int r : rows) bold(t, {r});
    type(t, "A7", "x");
    INFO(rows.size());
    CHECK(is_bold(t, "A7") == want);
  }
}

TEST_CASE("A row typed under a list extends formulas past empty columns, and only under a filled cell", "[extendlist]") {
  // Excel 16, measured by keys 2026-12-08 (key_diff seed 7956): 1..5 in B2:B6, formulas in rows 2..6 of one column,
  // then 7 typed in B7 or A7
  struct Case {
    const char* col;
    const char* formula;  // %: the row
    const char* blank;    // a cell of B2:B6 left empty
    const char* typed;
    const char* want;     // the formula the column's row 7 gets, or ""
  };
  for (const Case& k : std::vector<Case>{{"C", "=B%*2", "", "B7", "=B7*2"},
                                         {"D", "=B%*2", "", "B7", "=B7*2"},   // C empty between
                                         {"E", "=B%*2", "", "B7", "=B7*2"},
                                         {"H", "=B%*2", "", "B7", "=B7*2"},   // five empty columns between
                                         {"D", "=B%*2", "B6", "B7", ""},      // nothing above B7
                                         {"C", "=A%*2", "", "A7", ""},        // nothing in column A above A7
                                         {"C", "=B%*2", "", "A7", ""}}) {
    yctest::Doc t;
    for (int r = 2; r <= 6; ++r) {
      const std::string n = std::to_string(r);
      if ("B" + n != k.blank) t.Set(("B" + n).c_str(), std::to_string(r - 1));
      std::string f = k.formula;
      f.replace(f.find('%'), 1, n);
      t.Set((std::string(k.col) + n).c_str(), f);
    }
    t.d.Recalc();
    const yc::core::CellPos p = yctest::Doc::P(k.typed);
    REQUIRE(t.d.SetInput(t.sheet(), p.row, p.col, "7"));
    t.d.ExtendList(t.sheet(), p.row, p.col);
    INFO(k.col << " " << k.formula << " " << k.blank << " " << k.typed);
    CHECK(t.F((std::string(k.col) + "7").c_str()) == k.want);
  }
}

TEST_CASE("A row a table grows over takes a column's format only when all its data shares it", "[table][round8]") {
  // Excel 16, measured through Range.Formula: Name / Qty / Price in A1:C4, 0.00 on some of C2:C4, C5 with or without
  // its own 0%, then 6 written in C5: 0.00 only when C2:C4 all have it, else C5 keeps what it had
  struct Case {
    std::vector<const char*> fmt;
    bool own;
    const char* shown;
  };
  for (const Case& k : std::vector<Case>{{{"C2", "C3", "C4"}, true, "6.00"}, {{"C3", "C4"}, true, "600%"}, {{"C2", "C4"}, true, "600%"},
                                         {{"C4"}, true, "600%"}, {{"C4"}, false, "6"}, {{"C3", "C4"}, false, "6"}, {{"C2", "C3", "C4"}, false, "6.00"}}) {
    yctest::Doc t;
    const uint32_t id = SalesTable(t);
    auto numfmt = [&](const char* a1, const char* code) {
      const auto p = t.P(a1);
      t.d.ModifyStyle(t.sheet(), Rect::Cell(p.row, p.col), [&](yc::model::Style& s) { s.numfmt = t.d.wb_mut().styles.mut().InternString(code); });
    };
    for (const char* a : k.fmt) numfmt(a, "0.00");
    if (k.own) numfmt("C5", "0%");
    t.Set("C5", "6");
    t.d.Recalc();
    INFO(k.fmt.size() << (k.own ? " own" : ""));
    REQUIRE(TableOf(t, id).range == Rect{0, 0, 4, 2});
    CHECK(t.T("C5") == k.shown);
  }
}

TEST_CASE("A rule's formula with a structured reference is known for Excel's refusal", "[table][round8]") {
  // Excel 16 refuses Validation.Add(xlValidateList, ..., "=Trades[Sym]") and FormatConditions.Add(..., "=[@Qty]>3"),
  // takes INDIRECT("Trades[Sym]") and a name on Trades[Qty] (measured through COM)
  using yc::engine::HasStructuredRef;
  CHECK(HasStructuredRef("=Trades[Sym]"));
  CHECK(HasStructuredRef("=[@Qty]>3"));
  CHECK(HasStructuredRef("C3>SUM(Trades[Qty])"));
  CHECK_FALSE(HasStructuredRef("=INDIRECT(\"Trades[Sym]\")"));
  CHECK_FALSE(HasStructuredRef("=$A$1:$A$5"));
  CHECK_FALSE(HasStructuredRef("Buy,Sell"));
}

TEST_CASE("Round8 tables: what is under a table moves down for its totals row and up again (Excel 16, measured)") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  t.Set("B7", "x");
  t.Set("E7", "y");
  t.Set("F1", "=B7");
  auto totals = [&](bool on) { return t.d.UpdateTable(t.sheet(), id, [on](yc::model::Table& x) { x.totals = on; }); };
  t.d.Begin("on");
  REQUIRE(totals(true));
  t.d.Commit();
  CHECK(t.F("B7").empty());
  CHECK(t.F("B8") == "x");
  CHECK(t.F("E7") == "y");
  CHECK(t.F("F1") == "=B8");
  REQUIRE(totals(false));
  CHECK(t.F("B7") == "x");
  CHECK(t.F("B8").empty());
  CHECK(t.F("A5").empty());
  // a merged cell that reaches in from beside stays, and so does the rest
  t.d.Merge(t.sheet(), Rect{8, 2, 9, 3});
  REQUIRE(totals(true));
  CHECK(t.F("B7") == "x");
}

TEST_CASE("Round8: a table without headers takes the empty row under it, and adds a column through its filter (Excel 16, measured 2026-12-03)") {
  for (const bool gap : {true, false}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* names[] = {"h1", "b", "a", "c", "a", "d"};
    for (int r = 0; r < 6; ++r) t.Set((std::string("A") + std::to_string(r + 1)).c_str(), names[r]);
    t.Set(gap ? "B8" : "B7", "under");
    std::string err;
    REQUIRE(t.d.AddTable(sh, Rect{0, 0, 5, 1}, false, "", &err));
    INFO(gap);
    CHECK(t.T("A2") == "h1");  // the header row went in above
    // B8, a row under an empty one, stays; B7 right under the list goes down with it
    CHECK(t.T("B8") == "under");
    CHECK(t.d.wb().sheets[0]->tables->front().range == Rect{0, 0, 6, 1});
  }
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* names[] = {"Name", "b", "a", "c", "a", "d"};
  for (int r = 0; r < 6; ++r) t.Set((std::string("A") + std::to_string(r + 1)).c_str(), names[r]);
  std::string err;
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, 5, 1}, true, "", &err);
  REQUIRE(id);
  yc::model::FilterColumn fc;
  fc.field = 0;
  fc.kind = 1;
  fc.values = {"a"};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);  // the first table's buttons are the sheet's
  REQUIRE(t.d.S(sh)->rows->IsHidden(1));
  CHECK(t.d.TableInsertColumn(sh, id, -1));
  CHECK(t.d.wb().sheets[0]->tables->front().range == Rect{0, 0, 5, 2});
}

TEST_CASE("a formula typed with + beside a table grows it by a calculated column, under it nothing (Excel 16, measured by keys)") {
  // key_diff seed 7923 (2026-12-06): F2, +, a click on C3, Enter in E4 beside A1:D6 makes E a calculated column; +A7
  // under a table grows nothing (measured 2026-12-02)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Name"));
  REQUIRE(t.Set("B1", "Qty"));
  REQUIRE(t.Set("C1", "Price"));
  REQUIRE(t.Set("A2", "a"));
  REQUIRE(t.Set("B2", "2"));
  REQUIRE(t.Set("C2", "1.5"));
  REQUIRE(t.Set("A3", "b"));
  REQUIRE(t.Set("B3", "3"));
  REQUIRE(t.Set("C3", "2.5"));
  REQUIRE(t.d.AddTable(sh, Rect{0, 0, 2, 2}, true, "", nullptr));
  REQUIRE(t.Set("D3", "+C2"));
  REQUIRE(t.d.S(sh)->tables->size() == 1);
  CHECK(t.d.S(sh)->tables->front().range == Rect{0, 0, 2, 3});
  CHECK(t.F("D2") == "=+C1");
  CHECK(t.F("D3") == "=+C2");
  REQUIRE(t.Set("A4", "+B3"));
  CHECK(t.d.S(sh)->tables->front().range == Rect{0, 0, 2, 3});
}

TEST_CASE("Round8 tables: the whole row a table grows by takes what its columns' data rows share (Excel 16, key_diff seed 7928)") {
  // B2:B4 bold: a value typed in A5 grows the data and B5 is bold too; a formula in C5 makes the totals row, whose B5
  // is bold too (measured 2026-12-06 through Range.Formula and Range.Value, and by keys for the totals row)
  for (const bool formula : {false, true}) {
    INFO((formula ? "totals row" : "data row"));
    yctest::Doc t;
    const uint32_t id = SalesTable(t);
    t.d.ModifyStyle(t.sheet(), Rect{1, 1, 3, 1}, [](yc::model::Style& s) { s.bold = true; });
    if (formula) t.Set("C5", "=SUM(C2:C4)");
    else t.Set("A5", "d");
    t.d.Recalc();
    REQUIRE(TableOf(t, id).range == Rect{0, 0, 4, 2});
    CHECK(TableOf(t, id).totals == formula);
    CHECK(t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(4, 1)).bold);
    CHECK_FALSE(t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(4, 2)).bold);
  }
}

TEST_CASE("Extend list: a formula extends only over cells of the kind the row above holds") {
  // Excel 16, measured by keys 2026-12-10 (key_diff seed 7972): D2:D6 =B*C over numbers; in row 7 a text, TRUE or #N/A
  // in B7 or C7 stops it, a text or TRUE in A7 (not read) doesn't; E2:E6 =A&"x" over names extends under a typed name
  // and not under a number or TRUE
  auto list = [](yctest::Doc& t) {
    const char* names[] = {"AAPL", "MSFT", "TSMC", "NVDA", "AMZN"};
    for (int r = 2; r <= 6; ++r) {
      const std::string n = std::to_string(r);
      t.Set(("A" + n).c_str(), names[r - 2]);
      t.Set(("B" + n).c_str(), std::to_string(r * 10));
      t.Set(("C" + n).c_str(), "2");
      t.Set(("D" + n).c_str(), "=B" + n + "*C" + n);
      t.Set(("E" + n).c_str(), "=A" + n + "&\"x\"");
    }
    t.d.Recalc();
  };
  auto row7 = [&](std::vector<std::pair<const char*, const char*>> cells) {
    yctest::Doc t;
    list(t);
    for (const auto& [a, text] : cells) {
      const yc::core::CellPos p = yctest::Doc::P(a);
      REQUIRE(t.d.SetInput(t.sheet(), p.row, p.col, text));
      t.d.ExtendList(t.sheet(), p.row, p.col);
    }
    return std::make_pair(t.F("D7"), t.F("E7"));
  };
  CHECK(row7({{"A7", "z"}, {"B7", "5"}, {"C7", "7"}}).first == "=B7*C7");
  CHECK(row7({{"A7", "TRUE"}, {"B7", "5"}, {"C7", "7"}}).first == "=B7*C7");
  CHECK(row7({{"A7", "z"}, {"B7", "x"}, {"C7", "7"}}).first.empty());
  CHECK(row7({{"A7", "z"}, {"B7", "5"}, {"C7", "TRUE"}}).first.empty());
  CHECK(row7({{"A7", "z"}, {"B7", "#N/A"}, {"C7", "7"}}).first.empty());
  CHECK(row7({{"A7", "zzz"}}).second == "=A7&\"x\"");
  CHECK(row7({{"A7", "5"}}).second.empty());
  CHECK(row7({{"A7", "TRUE"}}).second.empty());
}

TEST_CASE("feature walk f8-7: Resize to fewer rows on a table with totals keeps every data row") {
  // Excel 16, measured 2026-12-10: A1:B5 with totals in row 6 resized to A1:B4 is A1:B5, c 3 in row 4, the totals in
  // row 5 and d 4 moved down to row 6 over the old totals row; to A1:B5 nothing changes; to A1:B7
  // the totals go to row 7. YCGrid wrote the totals over c 3
  auto make = [](yctest::Doc& t) {
    const char* rows[][2] = {{"Sym", "Qty"}, {"a", "1"}, {"b", "2"}, {"c", "3"}, {"d", "4"}};
    for (int i = 0; i < 5; ++i) {
      t.Set(("A" + std::to_string(i + 1)).c_str(), rows[i][0]);
      t.Set(("B" + std::to_string(i + 1)).c_str(), rows[i][1]);
    }
    t.Set("C5", "z");
    t.Set("A8", "below");
    std::string err;
    const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 4, 1}, true, "", &err);
    REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
    t.d.Recalc();
    return id;
  };
  std::string err;
  yctest::Doc t;
  const uint32_t id = make(t);
  REQUIRE(t.d.ResizeTable(t.sheet(), id, Rect{0, 0, 3, 1}, &err, true));
  t.d.Recalc();
  CHECK(TableOf(t, id).range == Rect{0, 0, 4, 1});
  CHECK(t.T("A4") == "c");
  CHECK(t.N("B4") == 3);
  CHECK(t.T("A5") == "Total");
  CHECK(t.F("B5") == "=SUBTOTAL(109,[Qty])");
  CHECK(t.N("B5") == 6);
  CHECK(t.T("A6") == "d");
  CHECK(t.N("B6") == 4);
  CHECK(t.V("A7").IsEmpty());
  CHECK(t.T("A9") == "below");  // the totals pushed it from A8; the resize leaves what is under the table (Excel 16)
  CHECK(t.T("C5") == "z");  // beside the table: stays
  yctest::Doc u;
  const uint32_t uid = make(u);
  REQUIRE(u.d.ResizeTable(u.sheet(), uid, Rect{0, 0, 4, 1}, &err, true));
  u.d.Recalc();
  CHECK(TableOf(u, uid).range == Rect{0, 0, 5, 1});
  CHECK(u.T("A5") == "d");
  CHECK(u.T("A6") == "Total");
}

TEST_CASE("feature walk f8-41: a header typed with another column's name keeps the formulas on their own column") {
  // Excel 16, measured 2026-12-10: Px typed over Qty in B1 makes C1 Px2 and =SUM(Tq[Qty]) reads =SUM(Tq[Px]) = 3; it went
  // on to =SUM(Tq[Px2]) = 30, the other column
  yctest::Doc t;
  const char* rows[][3] = {{"Sym", "Qty", "Px"}, {"a", "1", "10"}, {"b", "2", "20"}};
  for (int i = 0; i < 3; ++i) {
    for (int j = 0; j < 3; ++j) t.Set((std::string(1, static_cast<char>('A' + j)) + std::to_string(i + 1)).c_str(), rows[i][j]);
  }
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 2, 2}, true, "", &err);
  REQUIRE(id);
  REQUIRE(t.d.RenameTable(t.sheet(), id, "Tq", &err));
  t.Set("E1", "=SUM(Tq[Qty])");
  t.Set("E2", "=SUM(Tq[Px])");
  t.Set("B1", "Px");
  t.d.Recalc();
  CHECK(t.T("C1") == "Px2");
  CHECK(t.F("E1") == "=SUM(Tq[Px])");
  CHECK(t.N("E1") == 3);
  CHECK(t.F("E2") == "=SUM(Tq[Px2])");
  CHECK(t.N("E2") == 30);
}

TEST_CASE("feature walks f8-9, f1-36: a totals row sums a last column of numbers only and counts one with text or no number (Excel 16, measured 2026-12-10)") {
  auto func = [](std::vector<const char*> px) {
    yctest::Doc t;
    t.Set("A1", "Sym");
    t.Set("B1", "Px");
    for (size_t i = 0; i < px.size(); ++i) {
      t.Set(("A" + std::to_string(i + 2)).c_str(), "s");
      if (*px[i]) t.Set(("B" + std::to_string(i + 2)).c_str(), px[i]);
    }
    std::string err;
    const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, static_cast<uint32_t>(px.size()), 1}, true, "TableStyleMedium2", &err);
    REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
    return TableOf(t, id).columns[1].totals_func;
  };
  CHECK(func({"1", "x", "3"}) == 103);  // a text among the numbers: Count
  CHECK(func({"1", "", "3"}) == 109);   // a blank among them: Sum
  CHECK(func({"x", "1", "2"}) == 103);
  CHECK(func({"", "", ""}) == 103);     // no number: Count
  CHECK(func({"1", "2", "3"}) == 109);
}

TEST_CASE("feature walks f2-11, f5-12: a row inserted at a table's totals row takes its calculated columns (Excel 16, measured 2026-12-10)") {
  for (const bool table_row : {false, true}) {
    yctest::Doc t;
    const uint32_t id = SalesTable(t);  // A1:C4: Name, Qty, Price
    REQUIRE(t.d.TableInsertColumn(t.sheet(), id, 3));
    t.Set("D1", "Total");
    t.Set("D2", "=[@Qty]*[@Price]");  // a calculated column down D2:D4
    t.d.Recalc();
    REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));  // totals in row 5
    t.d.Recalc();
    CAPTURE(table_row);
    if (table_row) REQUIRE(t.d.TableInsertRow(t.sheet(), id, 3));  // a data row at the end, above the totals
    else t.d.InsertRows(t.sheet(), 4, 1);                          // Rows(5).Insert at the totals row
    t.d.Recalc();
    CHECK(TableOf(t, id).range.r1 == 5);  // A1:D6, totals in row 6
    CHECK(!t.F("D5").empty());
    CHECK(t.F("D5") == t.F("D4"));
  }
}

TEST_CASE("feature walk f8-10: ListRows.Add and Resize grow a range over a column's data rows, as a write under the table does (Excel 16, measured 2026-12-10)") {
  for (const int how : {0, 1, 2}) {  // ListRows.Add, ListRows.Add with a totals row, Resize
    yctest::Doc t;
    t.Set("A1", "Sym");
    t.Set("B1", "Qty");
    const char* sym[] = {"a", "b", "c"};
    for (int i = 0; i < 3; ++i) {
      t.Set(("A" + std::to_string(i + 2)).c_str(), sym[i]);
      t.Set(("B" + std::to_string(i + 2)).c_str(), std::to_string(i + 1));
    }
    std::string err;
    const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 3, 1}, true, "TableStyleMedium2", &err);
    t.Set("D1", "=SUM(B2:B4)");
    t.Set("D2", "=SUM(B3:B4)");
    t.Set("D3", "=B4");
    CAPTURE(how);
    if (how == 1) REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
    if (how < 2) REQUIRE(t.d.TableInsertRow(t.sheet(), id, -1));
    else REQUIRE(t.d.ResizeTable(t.sheet(), id, Rect{0, 0, 5, 1}));
    CHECK(t.F("D1") == (how == 2 ? "=SUM(B2:B6)" : "=SUM(B2:B5)"));
    CHECK(t.F("D2") == "=SUM(B3:B4)");
    CHECK(t.F("D3") == "=B4");
  }
}

TEST_CASE("feature walk f8-22: Range.Sort over a table and empty cells past it is refused; the table with its totals row sorts (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);  // A1:C4, Qty 1..3
  yc::engine::SortKey k;
  k.col = 1;
  k.descending = true;
  t.d.Sort(t.sheet(), Rect{0, 0, 3, 3}, {k}, true);  // A1:D4: one empty column past the table
  CHECK(t.N("B2") == 1);  // nothing sorted
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
  t.d.Sort(t.sheet(), Rect{0, 0, 5, 2}, {k}, true);  // A1:C6: the table, its totals row and a row under it
  CHECK(t.N("B2") == 1);
  t.d.Sort(t.sheet(), Rect{0, 0, 4, 2}, {k}, true);  // A1:C5: exactly the table with its totals row
  CHECK(t.N("B2") == 3);
}

TEST_CASE("feature walk f9-49: deleting a table's totals row turns its totals off, and turning them on brings the row back (Excel 16, measured 2026-12-10)") {
  for (const bool cells : {false, true}) {
    yctest::Doc t;
    const uint32_t id = SalesTable(t);  // A1:C4
    REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));  // totals in row 5
    CAPTURE(cells);
    if (cells) t.d.DeleteCells(t.sheet(), Rect{4, 0, 4, 2}, true);  // A5:C5 deleted up
    else t.d.DeleteRows(t.sheet(), 4, 1);
    CHECK_FALSE(TableOf(t, id).totals);
    CHECK(TableOf(t, id).range == Rect{0, 0, 3, 2});
    REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));
    t.d.Recalc();
    CHECK(TableOf(t, id).range == Rect{0, 0, 4, 2});
    CHECK(!t.F("C5").empty());
  }
}

TEST_CASE("feature walk f9-23: cells inserted down among a table's data rows and past its sides are refused (Excel 16, measured 2026-12-10)") {
  auto table = [](yctest::Doc& t) {
    t.Set("A1", "k");
    t.Set("B1", "v");
    for (const char* a : {"A2", "B2", "A3", "B3", "A4", "B4"}) t.Set(a, "1");
    std::string err;
    return t.d.AddTable(t.sheet(), Rect{0, 0, 3, 1}, true, "TableStyleMedium2", &err);  // A1:B4
  };
  {
    yctest::Doc t;
    const uint32_t id = table(t);
    CHECK_FALSE(t.d.InsertCells(t.sheet(), Rect{1, 0, 1, 2}, true));  // A2:C2
    CHECK(TableOf(t, id).range == Rect{0, 0, 3, 1});
  }
  {
    yctest::Doc t;
    const uint32_t id = table(t);
    CHECK(t.d.InsertCells(t.sheet(), Rect{1, 0, 1, 1}, true));  // A2:B2: a table row
    CHECK(TableOf(t, id).range == Rect{0, 0, 4, 1});
  }
  {
    yctest::Doc t;
    const uint32_t id = table(t);
    CHECK(t.d.InsertCells(t.sheet(), Rect{0, 0, 0, 2}, true));  // A1:C1 over the header: the table moves down
    CHECK(TableOf(t, id).range == Rect{1, 0, 4, 1});
  }
}

TEST_CASE("feature walk f1-38: a table made without headers leaves a merged cell under the list's empty row merged (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const char* rows[4][4] = {{"h1", "h2", "h3", "h4"}, {"b", "3", "1.5", "x"}, {"a", "1", "2.5", ""}, {"c", "2", "", "y"}};
  for (int r = 0; r < 4; ++r) {
    for (int c = 0; c < 4; ++c) {
      if (*rows[r][c]) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), rows[r][c]);
    }
  }
  REQUIRE(t.d.Merge(t.sheet(), Rect{5, 0, 7, 3}, false, false));  // A6:D8
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), Rect{0, 0, 3, 2}, false, "TableStyleMedium2", &err);  // A1:C4, xlNo
  REQUIRE(id);
  CHECK(TableOf(t, id).range == Rect{0, 0, 4, 2});  // A1:C5: the data took the empty row
  const auto& mg = *t.d.S(t.sheet())->merges;
  CHECK(std::find(mg.begin(), mg.end(), Rect{5, 0, 7, 3}) != mg.end());
}

TEST_CASE("A formula Ctrl+Entered into the one cell under a table makes its totals row, as Enter does (Excel 16, measured by keys, key case 5608)") {
  // the grid's Ctrl+Enter: the entry, then the fill over the selection, then the deferred growth
  yctest::Doc t;
  const uint32_t id = SalesTable(t);  // A1:C4
  t.Set("D1", "Total");
  REQUIRE(t.d.ResizeTable(t.sheet(), id, Rect{0, 0, 3, 3}, nullptr));
  t.Set("D2", "=B2*C2");
  t.d.GrowDeferredTables();
  REQUIRE(t.F("D4") == "=B4*C4");  // a calculated column
  t.d.defer_table_growth = true;
  t.d.Begin("Enter");
  REQUIRE(t.d.SetInput(t.sheet(), 4, 0, "=A1*2"));
  t.d.FillFrom(t.sheet(), 4, 0, {Rect::Cell(4, 0)});
  t.d.Commit();
  t.d.GrowDeferredTables();
  CHECK(TableOf(t, id).range.r1 == 4);
  CHECK(TableOf(t, id).totals);
  CHECK(t.F("A5") == "=A1*2");
  CHECK(t.F("D5").empty());
}

TEST_CASE("feature walk f2-10: a totals cell, part of the table's width, deleted up is refused (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const uint32_t id = SalesTable(t);  // A1:C4
  REQUIRE(t.d.UpdateTable(t.sheet(), id, [](yc::model::Table& x) { x.totals = true; }));  // totals in row 5
  for (const Rect r : {Rect{4, 0, 4, 0}, Rect{4, 1, 4, 1}, Rect{4, 0, 4, 1}}) {
    CHECK(t.d.RefuseDeleteCells(t.sheet(), r, true));
    t.d.DeleteCells(t.sheet(), r, true);
    CHECK(TableOf(t, id).totals);
    CHECK(TableOf(t, id).range == Rect{0, 0, 4, 2});
  }
  CHECK_FALSE(t.d.RefuseDeleteCells(t.sheet(), Rect{4, 0, 4, 2}, true));  // the whole totals row goes (f9-49)
  CHECK_FALSE(t.d.RefuseDeleteCells(t.sheet(), Rect{2, 1, 2, 1}, true));  // a data cell takes its row (measured)
}

TEST_CASE("feature walk f8-23: default table names count on and never give a number again (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "k");
  t.Set("B1", "v");
  t.Set("A2", "1");
  t.Set("B2", "2");
  t.Set("D1", "k");
  t.Set("E1", "v");
  t.Set("D2", "1");
  t.Set("E2", "2");
  std::string err;
  const uint32_t a = t.d.AddTable(sh, Rect{0, 0, 1, 1}, true, "TableStyleMedium2", &err);
  CHECK(TableOf(t, a).name == "Table1");
  REQUIRE(t.d.DeleteTable(sh, a, true));  // Unlist
  const uint32_t b = t.d.AddTable(sh, Rect{0, 0, 1, 1}, true, "TableStyleMedium2", &err);
  CHECK(TableOf(t, b).name == "Table2");
  REQUIRE(t.d.RenameTable(sh, b, "Px", &err));
  const uint32_t c = t.d.AddTable(sh, Rect{0, 3, 1, 4}, true, "TableStyleMedium2", &err);
  CHECK(TableOf(t, c).name == "Table3");
}

TEST_CASE("A formula Ctrl+Entered over a table column's every data row makes the column its first row's formula", "[table][round8]") {
  // Excel 16, measured by keys 2026-12-14 (key_diff seed 8701): =A1*2 Ctrl+Entered over D2:D6 of a table from D4 is
  // =#REF!*2 in every row, the first row's, in a Calculated Column step of its own (Ctrl+Z gives back =A1*2 in D4); over
  // part of the column (D3:D5) each cell keeps its own
  yctest::Doc t;
  SalesTable(t);  // A1:C4, data in rows 2:4
  const uint32_t sh = t.sheet();
  auto ctrl_enter = [&](uint32_t r, uint32_t c, const char* text, const Rect& area) {
    t.d.defer_table_growth = true;
    t.d.Begin("typing");
    REQUIRE(t.d.SetInput(sh, r, c, text));
    t.d.FillFrom(sh, r, c, {area});
    t.d.NoteCalculatedColumns(sh, {area}, r, c);
    t.d.Commit();
    t.d.GrowDeferredTables();
  };
  t.d.ClearUndo();
  ctrl_enter(2, 2, "=A1*2", Rect{1, 2, 3, 2});  // C2:C4 from C3
  CHECK(t.F("C2") == "=#REF!*2");
  CHECK(t.F("C3") == "=#REF!*2");
  CHECK(t.F("C4") == "=#REF!*2");
  CHECK(t.d.UndoDepth() == 2);
  REQUIRE(t.d.Undo());
  CHECK(t.F("C2") == "=#REF!*2");
  CHECK(t.F("C3") == "=A1*2");
  CHECK(t.F("C4") == "=A2*2");
  REQUIRE(t.d.Undo());
  CHECK(t.V("C3").AsDouble() == 20);
  // part of the column: no Calculated Column step
  t.d.ClearUndo();
  ctrl_enter(3, 2, "=A1*2", Rect{2, 2, 3, 2});  // C3:C4 from C4
  CHECK(t.F("C3") == "=#REF!*2");
  CHECK(t.F("C4") == "=A1*2");
  CHECK(t.V("C2").AsDouble() == 10);
  CHECK(t.d.UndoDepth() == 1);
  // several columns: each takes its first row's formula, in the entry's step (Excel 16, measured: C2:D6 from D4)
  REQUIRE(t.d.Undo());
  t.d.ClearUndo();
  ctrl_enter(2, 2, "=A1*2", Rect{1, 1, 3, 2});  // B2:C4 from C3
  CHECK(t.F("B3") == "=#REF!*2");
  CHECK(t.F("C3") == "=#REF!*2");
  CHECK(t.F("C4") == "=#REF!*2");
  CHECK(t.d.UndoDepth() == 1);
  REQUIRE(t.d.Undo());
  CHECK(t.V("C3").AsDouble() == 20);
  CHECK(t.V("B3").AsDouble() == 2);
}

TEST_CASE("A circular formula typed into a table's empty column shows 0 in every row it fills", "[table][round8]") {
  // Excel 16, measured by keys 2026-12-14 (key_diff seed 8801): =SUM(2:2) typed over a 7 in E2 of a table's empty
  // column fills =SUM(3:3) and on down the column, each reading its own row, and every one shows 0
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  t.Set("D1", "X");
  std::string err;
  REQUIRE(t.d.ResizeTable(t.sheet(), id, Rect{0, 0, 3, 3}, &err));
  t.Set("D2", "7");
  t.d.Recalc();
  t.d.defer_table_growth = true;
  t.d.Begin("typing");
  REQUIRE(t.d.SetInput(t.sheet(), 1, 3, "=SUM(2:2)"));
  t.d.Commit();
  t.d.GrowDeferredTables();
  t.d.Recalc();
  CHECK(t.F("D3") == "=SUM(3:3)");
  CHECK(t.F("D4") == "=SUM(4:4)");
  CHECK(t.V("D2").AsDouble() == 0);
  CHECK(t.V("D3").AsDouble() == 0);
  CHECK(t.V("D4").AsDouble() == 0);
  // Undo of the Calculated Column step leaves the typed formula as it showed, 0 (measured)
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.F("D2") == "=SUM(2:2)");
  CHECK(t.V("D2").AsDouble() == 0);
  CHECK(t.F("D3").empty());
}

TEST_CASE("A calculated column filled after an entry shows 0 where a row reads a circular reference", "[table][round8]") {
  // Excel 16, measured by keys 2026-12-15 (key_diff seed 10401): with B2 =SUM(B2:B4) reading itself, =A1&B1 typed in D2
  // of a table fills =A2&B2 into D3, which shows 0 as a formula typed there would, not D2's value
  yctest::Doc t;
  const uint32_t id = SalesTable(t);
  t.Set("D1", "X");
  std::string err;
  REQUIRE(t.d.ResizeTable(t.sheet(), id, Rect{0, 0, 3, 3}, &err));
  t.Set("B2", "=SUM(B2:B4)");
  t.d.Recalc();
  t.d.defer_table_growth = true;
  t.d.Begin("typing");
  REQUIRE(t.d.SetInput(t.sheet(), 1, 3, "=A1&B1"));
  t.d.Commit();
  t.d.GrowDeferredTables();
  t.d.Recalc();
  CHECK(t.F("D3") == "=A2&B2");
  CHECK(t.T("D2") == "NameQty");
  CHECK(t.T("D3") == "0");
  CHECK(t.T("D4") == "b2");
}

TEST_CASE("A formula of a table reference takes the format of the cell it names, as a cell reference does", "[table][round8]") {
  // Excel 16, measured by keys 2026-12-15 (key_diff seed 11701): =Table1[[#Headers],[12.50%]] pointed at under a header
  // typed 12.5% shows 0.00% as the header does; a General cell took no format from a table reference
  yctest::Doc t;
  SalesTable(t);
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("F2", "=B2"));
  const std::string plain = t.d.InferredFormat(sh, 1, 5, "Table1[@Qty]");
  CHECK(plain.empty());
  t.d.ModifyStyle(sh, Rect::Cell(1, 1), [&](yc::model::Style& s) { s.numfmt = t.d.wb_mut().styles.mut().InternString("0.00%"); });
  CHECK(t.d.InferredFormat(sh, 1, 5, "Table1[@Qty]") == "0.00%");
  CHECK(t.d.InferredFormat(sh, 1, 5, "B2") == "0.00%");
}

TEST_CASE("A table that moves or appears beside a formula of its own row gives the formula its row") {
  // Table1[@Qty] beside the rows under a table names no cells, and the dependency index holds nothing for it: cells
  // inserted above the table moved it down beside such formulas, and they kept their error (Document::ReadTablesAgain)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t other = t.d.AddSheet("Other");
  const char* heads[] = {"Name", "Qty", "Px"};
  for (int c = 0; c < 3; ++c) t.Set((std::string(1, static_cast<char>('B' + c)) + "2").c_str(), heads[c]);
  for (int r = 3; r <= 6; ++r) {
    t.Set(("B" + std::to_string(r)).c_str(), "n" + std::to_string(r));
    t.Set(("C" + std::to_string(r)).c_str(), std::to_string(r * 10));
    t.Set(("D" + std::to_string(r)).c_str(), std::to_string(r));
  }
  const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("B2:D6"), true, "TableStyleMedium2");
  REQUIRE(id != 0);
  const std::string name = t.d.S(sh)->tables->front().name;
  // beside the table's rows and under them
  for (int r = 3; r <= 10; ++r) REQUIRE(t.Set(("G" + std::to_string(r)).c_str(), "=IFERROR(" + name + "[@Qty]*2,-1)"));
  REQUIRE(t.Set("H1", "=IFERROR(SUM(Later[Qty]),-5)"));  // a table that isn't there yet
  t.d.Recalc();
  const auto shown = [&] {
    std::string out;
    for (int r = 3; r <= 10; ++r) out += t.T(("G" + std::to_string(r)).c_str()) + " ";
    return out + "| " + t.T("H1");
  };
  const auto full = [&] {  // what a calculation of everything shows
    const std::string now = shown();
    t.d.RebuildAll(true);
    t.d.Recalc();
    CHECK(shown() == now);
  };
  CHECK(shown() == "60 80 100 120 -1 -1 -1 -1 | -5");

  // cells inserted above the table, in its columns: it moves three rows down, the formulas beside it stay
  t.d.Begin("Insert");
  t.d.InsertCells(sh, yctest::Doc::Range("B1:D3"), true);
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.d.S(sh)->tables->front().range == yctest::Doc::Range("B5:D9"));
  CHECK(shown() == "-1 -1 -1 60 80 100 120 -1 | -5");
  full();
  // and deleted again: it moves back up
  t.d.Begin("Delete");
  t.d.DeleteCells(sh, yctest::Doc::Range("B1:D3"), true);
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.d.S(sh)->tables->front().range == yctest::Doc::Range("B2:D6"));
  CHECK(shown() == "60 80 100 120 -1 -1 -1 -1 | -5");
  full();
  // whole rows inserted above it: the formulas beside it move with it
  t.d.Begin("Rows");
  t.d.InsertRows(sh, 0, 2);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.T("G5") == "60");
  CHECK(t.T("G9") == "-1");
  full();
  t.d.Begin("Rows");
  t.d.DeleteRows(sh, 0, 2);
  t.d.Commit();
  t.d.Recalc();
  CHECK(shown() == "60 80 100 120 -1 -1 -1 -1 | -5");
  // a row added inside it: its last row is a row further down, beside a formula that was under it
  t.d.Begin("Row");
  REQUIRE(t.d.TableInsertRow(sh, id, 1));
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.d.S(sh)->tables->front().range == yctest::Doc::Range("B2:D7"));
  CHECK(shown() == "60 0 80 100 120 -1 -1 -1 | -5");
  full();
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(shown() == "60 80 100 120 -1 -1 -1 -1 | -5");
  // the same with formulas that move with the row (one in the table, one under it in its columns): every formula of
  // the sheet is registered again then, and the one beside the new last row with them
  t.Set("D5", "=C5*2");
  t.Set("C12", "=SUM(C3:C6)");
  t.d.Begin("Row");
  REQUIRE(t.d.TableInsertRow(sh, id, 1));
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.d.S(sh)->tables->front().range == yctest::Doc::Range("B2:D7"));
  CHECK(shown() == "60 0 80 100 120 -1 -1 -1 | -5");
  full();
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(shown() == "60 80 100 120 -1 -1 -1 -1 | -5");
  // the table resized over more rows, and a table of the name a formula was waiting for
  t.d.Begin("Resize");
  REQUIRE(t.d.ResizeTable(sh, id, yctest::Doc::Range("B2:D8")));
  t.d.Commit();
  t.d.Recalc();
  CHECK(shown() == "60 80 100 120 0 0 -1 -1 | -5");
  full();
  t.Set("J1", "Qty", other);
  t.Set("J2", "7", other);
  t.Set("J3", "8", other);
  const uint32_t later = t.d.AddTable(other, yctest::Doc::Range("J1:J3"), true, "TableStyleMedium2");
  REQUIRE(later != 0);
  std::string err;
  REQUIRE(t.d.RenameTable(other, later, "Later", &err));
  t.d.Recalc();
  CHECK(t.T("H1") == "15");
  full();
}

TEST_CASE("A table grown by rows under it gives what reads it the values a calculation of everything gives") {
  // ReadGrownTable: only the formulas whose structured references the growth changes are registered again and wait
  for (const int how : {0, 1, 2, 3}) {  // a value typed under it, two rows by Resize, a row added at its end, typed twice
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const uint32_t other = t.d.AddSheet("Other");
    const char* heads[] = {"Name", "Qty", "Px", "Amount"};
    for (int c = 0; c < 4; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + "1").c_str(), heads[c]);
    for (int r = 2; r <= 6; ++r) {
      t.Set(("A" + std::to_string(r)).c_str(), "n" + std::to_string(r));
      t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r));
      t.Set(("C" + std::to_string(r)).c_str(), std::to_string(r * 1.5));
    }
    const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("A1:D6"), true, "TableStyleMedium2");
    REQUIRE(id != 0);
    const std::string name = t.d.S(sh)->tables->front().name;
    for (int r = 2; r <= 6; ++r) t.Set(("D" + std::to_string(r)).c_str(), "=[@Qty]*[@Px]");
    const std::vector<std::pair<std::string, std::string>> beside = {
        {"F1", "=SUM(" + name + "[Qty])"},           // a column of it
        {"F2", "=ROWS(" + name + ")"},               // the table
        {"F3", "=SUM(B2:B6)"},                       // its column's rows by their cells: the range grows with it
        {"F4", "=COUNTA(" + name + "[#All])"},
        {"F5", "=SUM(" + name + "[[Qty]:[Px]])"},
        {"F6", "=B6*2"},
        {"F7", "=" + name + "[@Qty]*2"},             // its own row of the table: outside it until the table grows
        {"F8", "=" + name + "[@Qty]*2"},
        {"F9", "=" + name + "[@Qty]*2"},
        {"G1", "=F1*2"},                             // what reads a reader
        {"G2", "=SUM(D:D)"},
        {"G3", "=SUM(" + name + "[Amount])+F7"},
    };
    for (const auto& [cell, f] : beside) REQUIRE(t.Set(cell.c_str(), f));
    REQUIRE(t.Set("A1", "=SUM(" + name + "[Qty])", other));
    REQUIRE(t.Set("A2", "=Sheet1!F1+1", other));
    REQUIRE(t.Set("A7", "=" + name + "[@Px]", other));  // (the row of the table, from another sheet)
    REQUIRE(t.Set("A8", "=COUNT(" + name + "[Px])", other));
    t.d.Recalc();
    CHECK(t.N("F1") == 20);
    CHECK(t.T("F7") == "#VALUE!");
    auto type = [&](const char* cell, const char* text) {
      t.d.defer_table_growth = true;
      t.d.Begin("Typing");
      const Rect r = yctest::Doc::Range(cell);
      REQUIRE(t.d.SetInput(sh, r.r0, r.c0, text));
      t.d.Commit();
      t.d.GrowDeferredTables();
      t.d.defer_table_growth = false;
      t.d.Recalc();
    };
    const auto shown = [&] {
      std::string out;
      for (const auto& [cell, f] : beside) out += cell + "=" + t.T(cell.c_str()) + " ";
      for (int r = 2; r <= 9; ++r) out += "D" + std::to_string(r) + "=" + t.T(("D" + std::to_string(r)).c_str()) + " ";
      for (const char* cell : {"A1", "A2", "A7", "A8"}) out += std::string("o") + cell + "=" + t.T(cell, other) + " ";
      return out;
    };
    uint32_t last = 6;
    if (how == 0 || how == 3) {
      type("B7", "70");
      last = 7;
      if (how == 3) {
        type("C8", "2.5");
        last = 8;
      }
    } else if (how == 1) {
      t.d.Begin("Resize");
      REQUIRE(t.d.ResizeTable(sh, id, yctest::Doc::Range("A1:D8")));
      t.d.Commit();
      t.d.Recalc();
      last = 8;
    } else {
      t.d.Begin("Add");
      REQUIRE(t.d.TableInsertRow(sh, id, -1));
      t.d.Commit();
      t.d.Recalc();
      last = 7;
    }
    INFO("how " << how);
    REQUIRE(t.d.S(sh)->tables->front().range == Rect{0, 0, last - 1, 3});
    const std::string got = shown();
    if (how == 0) {
      CHECK(t.N("F1") == 90);
      CHECK(t.N("F2") == 6);
      CHECK(t.F("F3") == "=SUM(B2:B7)");
      CHECK(t.N("F7") == 140);
      CHECK(t.T("F8") == "#VALUE!");
      CHECK(t.N("G1") == 180);
      CHECK(t.N("A1", other) == 90);
      CHECK(t.N("A2", other) == 91);
      CHECK(t.F("D7") == "=[@Qty]*[@Px]");
    }
    t.d.RebuildAll(true);
    t.d.Recalc();
    CHECK(got == shown());
  }
}

TEST_CASE("A formula typed under a table whose data rows were all deleted is its first data row (key_diff seed 18101)") {
  // Excel 16 (measured by keys): Table1 over A1:D6, its rows 2:6 deleted (Shift+Space, Ctrl+-), =a1&b1&c1 typed in D2,
  // the empty row left: then 7 typed in B3 grows the table to A1:D3 and D3 takes =A2&B2&C2. D2 was made the totals row,
  // and the table never grew again
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* heads[] = {"Name", "Qty", "Price", "Total"};
  for (int c = 0; c < 4; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + "1").c_str(), heads[c]);
  for (int r = 2; r <= 6; ++r) t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r));
  const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("A1:D6"), true, "TableStyleMedium2");
  REQUIRE(id != 0);
  for (int i = 0; i < 5; ++i) REQUIRE(t.d.TableDeleteRow(sh, id, 0));
  REQUIRE(t.d.S(sh)->tables->front().range == yctest::Doc::Range("A1:D1"));
  auto type = [&](const char* cell, const char* text) {
    t.d.defer_table_growth = true;
    t.d.Begin("Typing");
    const Rect r = yctest::Doc::Range(cell);
    REQUIRE(t.d.SetInput(sh, r.r0, r.c0, text));
    t.d.Commit();
    t.d.GrowDeferredTables();
    t.d.defer_table_growth = false;
    t.d.Recalc();
  };
  type("D2", "=a1&b1&c1");
  const yc::model::Table& tb = t.d.S(sh)->tables->front();
  CHECK_FALSE(tb.totals);
  CHECK(tb.range == yctest::Doc::Range("A1:D2"));
  type("B3", "7");
  const yc::model::Table& grown = t.d.S(sh)->tables->front();
  CHECK_FALSE(grown.totals);
  CHECK(grown.range == yctest::Doc::Range("A1:D3"));
  CHECK(t.F("D3") == "=A2&B2&C2");
}

TEST_CASE("A table over a filtered list starts on its header row and holds all of it (macro_diff seed 809)") {
  // Excel 16, 32 layouts measured 2026-12-22 through ListObjects.Add, with a criterion and without: refused otherwise
  struct Case {
    const char* range;
    bool made;
  };
  for (const Case& c : {Case{"A1:E6", false}, Case{"A1:E7", false}, Case{"A1:E8", false}, Case{"A1:E3", false}, Case{"A2:E3", false}, Case{"A2:E6", false},
                        Case{"A2:E7", true}, Case{"A2:E8", true}}) {
    for (const bool headers : {false, true}) {
      yctest::Doc t;
      const uint32_t sh = t.sheet();
      for (int col = 0; col < 5; ++col) {
        for (int r = 2; r <= 7; ++r) t.Set((std::string(1, static_cast<char>('A' + col)) + std::to_string(r)).c_str(), r == 2 ? "h" + std::to_string(col) : std::to_string(r * col));
      }
      t.Set("A1", "t");
      t.d.SetAutoFilter(sh, yctest::Doc::Range("A2:E7"));
      std::string err;
      INFO(c.range << " " << headers);
      CHECK((t.d.AddTable(sh, yctest::Doc::Range(c.range), headers, "", &err) != 0) == c.made);
      CHECK(t.d.S(sh)->tables->size() == (c.made ? 1u : 0u));
    }
  }
}

TEST_CASE("A filter's list goes down beside a merged cell that holds something (macro_diff seed 809)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 6; ++r) t.Set(("A" + std::to_string(r)).c_str(), std::to_string(r)), t.Set(("B" + std::to_string(r)).c_str(), "x"), t.Set(("C" + std::to_string(r)).c_str(), "y");
  t.d.Merge(sh, yctest::Doc::Range("C6:D9"));
  CHECK(yc::engine::AutoFilterExtent(*t.d.S(sh), yctest::Doc::Range("A1:A6")) == yctest::Doc::Range("A1:A9"));
  t.Set("C6", "");
  CHECK(yc::engine::AutoFilterExtent(*t.d.S(sh), yctest::Doc::Range("A1:A6")) == yctest::Doc::Range("A1:A6"));
}
