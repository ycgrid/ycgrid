// SPDX-License-Identifier: Apache-2.0
// Data tools: Remove Duplicates, Text to Columns, outline, moving cells, Evaluate Formula
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "io/ycg.h"

using yc::core::Rect;

TEST_CASE("Remove Duplicates") {
  yctest::Doc t;
  const char* a[] = {"Name", "x", "y", "X", "z", "y"};
  const char* b[] = {"Qty", "1", "2", "1", "3", "9"};
  for (int i = 0; i < 6; ++i) {
    t.Set(("A" + std::to_string(i + 1)).c_str(), a[i]);
    t.Set(("B" + std::to_string(i + 1)).c_str(), b[i]);
  }
  // by both columns: only "X,1" repeats "x,1" (text is case-insensitive)
  CHECK(t.d.RemoveDuplicates(t.sheet(), Rect{0, 0, 5, 1}, {}, true) == 1);
  t.d.Recalc();
  CHECK(t.T("A1") == "Name");
  CHECK(t.T("A4") == "z");
  CHECK(t.T("A5") == "y");
  CHECK(t.V("A6").IsEmpty());
  // by column A only: the second y goes
  CHECK(t.d.RemoveDuplicates(t.sheet(), Rect{0, 0, 4, 1}, {0}, true) == 1);
  t.d.Recalc();
  CHECK(t.T("A4") == "z");
  CHECK(t.V("A5").IsEmpty());
  CHECK(t.N("B4") == 3);
}

TEST_CASE("Remove Duplicates leaves out a last row of totals") {
  // Excel 16 (measured, dedupe_tot_ cases): a last row whose formula calls SUM, AVERAGE, COUNT, COUNTA, MAX, MIN,
  // SUBTOTAL or AGGREGATE is neither compared nor moved; the rows above close up under it
  auto fill = [](yctest::Doc& t, const char* last_b) {
    const char* a[] = {"K", "a", "d", "d", "x", "d"};
    for (int i = 0; i < 6; ++i) t.Set(("A" + std::to_string(i + 1)).c_str(), a[i]);
    for (int i = 2; i <= 5; ++i) t.Set(("B" + std::to_string(i)).c_str(), std::to_string(i).c_str());
    t.Set("B6", last_b);
    t.d.Recalc();
  };
  {
    yctest::Doc t;
    fill(t, "=IF(TRUE,SUM(B2:B5))");
    CHECK(t.d.RemoveDuplicates(t.sheet(), Rect{0, 0, 5, 1}, {0}, true) == 1);  // only the second d of the rows above
    t.d.Recalc();
    CHECK(t.T("A3") == "d");
    CHECK(t.T("A4") == "x");
    CHECK(t.V("A5").IsEmpty());
    CHECK(t.T("A6") == "d");  // the total stays where it was
    CHECK(t.F("B6") == "=IF(TRUE,SUM(B2:B5))");
  }
  for (const char* plain : {"9", "=B5", "=PRODUCT(B2:B5)", "=ROWS(B2:B5)"}) {
    yctest::Doc t;
    fill(t, plain);
    CHECK(t.d.RemoveDuplicates(t.sheet(), Rect{0, 0, 5, 1}, {0}, true) == 2);  // a row as any: its d goes too
    t.d.Recalc();
    CHECK(t.T("A4") == "x");
    CHECK(t.V("A5").IsEmpty());
    CHECK(t.V("A6").IsEmpty());
  }
}

TEST_CASE("Sort and Remove Duplicates over cells that meet a table work only inside one") {
  // Excel 16 (measured, tblrange_ cases): a table inside the range, over part of it or below it refuses both; the
  // table's whole range and part of its body are sorted; an array of one cell is sorted as a cell
  auto fill = [](yctest::Doc& t) {
    const char* a[] = {"K", "b", "a", "b", "c"};
    for (int i = 0; i < 5; ++i) {
      t.Set(("A" + std::to_string(i + 1)).c_str(), a[i]);
      t.Set(("B" + std::to_string(i + 1)).c_str(), i == 0 ? "V" : std::to_string(i).c_str());
    }
  };
  for (const Rect tbl : {Rect{1, 0, 2, 1}, Rect{3, 1, 6, 2}, Rect{4, 0, 6, 1}}) {  // A2:B3 inside, B4:C7 across, A5:B7 below
    yctest::Doc t;
    fill(t);
    REQUIRE(t.d.AddTable(t.sheet(), tbl, true, "") != 0);
    t.d.Recalc();
    const std::string a2 = t.T("A2"), a3 = t.T("A3");
    const uint32_t blocks = t.d.protect_blocks();
    t.d.Sort(t.sheet(), Rect{0, 0, 4, 1}, {{0, false}}, true);
    CHECK(t.d.protect_blocks() == blocks + 1);
    CHECK(t.d.RemoveDuplicates(t.sheet(), Rect{0, 0, 4, 1}, {0}, true) == 0);
    CHECK(t.d.protect_blocks() == blocks + 2);
    t.d.Recalc();
    CHECK(t.T("A2") == a2);
    CHECK(t.T("A3") == a3);
  }
  {
    yctest::Doc t;
    fill(t);
    REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 0, 4, 1}, true, "") != 0);
    t.d.Sort(t.sheet(), Rect{0, 0, 4, 1}, {{0, false}}, true);  // the table's whole range
    t.d.Recalc();
    CHECK(t.T("A2") == "a");
    CHECK(t.d.RemoveDuplicates(t.sheet(), Rect{1, 0, 4, 1}, {0}, false) == 1);  // its body
  }
  {
    yctest::Doc t;
    fill(t);
    std::string err;
    REQUIRE(t.d.SetArrayFormula(t.sheet(), Rect{1, 2, 1, 2}, "B2*10", &err));  // C2, one cell
    t.d.Sort(t.sheet(), Rect{0, 0, 4, 2}, {{0, false}}, true);
    t.d.Recalc();
    CHECK(t.T("A2") == "a");
    CHECK(t.T("A3") == "b");
  }
}

TEST_CASE("Sort of cells inside a table sorts its body, and a one-cell array stays an array") {
  yctest::Doc t;
  const char* a[] = {"K", "b", "c", "a", "d"};
  for (int i = 0; i < 5; ++i) {
    t.Set(("A" + std::to_string(i + 1)).c_str(), a[i]);
    t.Set(("B" + std::to_string(i + 1)).c_str(), i == 0 ? "V" : std::to_string(i).c_str());
  }
  REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 0, 4, 1}, true, "") != 0);
  // A2:A3 only, with a header named: Excel 16 sorts A2:B5 (measured, tblsort_ cases)
  t.d.Sort(t.sheet(), Rect{1, 0, 2, 0}, {{0, false}}, true);
  t.d.Recalc();
  CHECK(t.T("A2") == "a");
  CHECK(t.N("B2") == 3);
  CHECK(t.T("A5") == "d");
  std::string err;
  yctest::Doc u;
  for (int i = 0; i < 5; ++i) {
    u.Set(("A" + std::to_string(i + 1)).c_str(), a[i]);
    u.Set(("B" + std::to_string(i + 1)).c_str(), i == 0 ? "V" : std::to_string(i).c_str());
  }
  REQUIRE(u.d.SetArrayFormula(u.sheet(), Rect{1, 2, 1, 2}, "B2:B3*10", &err));  // C2, the row of b: one cell
  u.d.Sort(u.sheet(), Rect{0, 0, 4, 2}, {{0, false}}, true);
  u.d.Recalc();
  CHECK(u.T("A3") == "b");
  CHECK(u.F("C3") == "=B3:B4*10");
  CHECK(u.N("C3") == 10);  // its first value: an array still (as a plain formula it spilled)
  CHECK(u.V("C4").IsEmpty());
  REQUIRE(u.d.S(u.sheet())->spills->size() == 1);
  CHECK(u.d.S(u.sheet())->spills->begin()->second.cse);
}

TEST_CASE("Fill Down past a table's last row makes room where the rows below hold something") {
  // Excel 16 (measured, tblfill_down_ cases): table rows are inserted from the first row below that holds something to
  // the fill's end; empty rows before it are taken in; a fill wider than the table writes over the cells
  auto make = [](yctest::Doc& t, const char* e4, const char* e5) {
    t.Set("E1", "Calc");
    t.Set("E2", "1");
    t.Set("E3", "2");
    if (*e4) t.Set("E4", e4);
    if (*e5) t.Set("E5", e5);
    REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 4, 2, 4}, true, "") != 0);
  };
  {
    yctest::Doc t;
    make(t, "x", "");
    t.d.FillDown(t.sheet(), Rect{2, 4, 4, 4});  // E3:E5: x is pushed below the fill
    t.d.Recalc();
    CHECK(t.N("E4") == 2);
    CHECK(t.N("E5") == 2);
    CHECK(t.T("E6") == "x");
    CHECK(t.d.S(t.sheet())->tables->front().range.r1 == 4);
  }
  {
    yctest::Doc t;
    make(t, "", "y");
    t.d.FillDown(t.sheet(), Rect{2, 4, 4, 4});  // E4 empty is taken in, room is made for E5 only
    t.d.Recalc();
    CHECK(t.N("E5") == 2);
    CHECK(t.T("E6") == "y");
    CHECK(t.V("E7").IsEmpty());
  }
  {
    yctest::Doc t;
    make(t, "x", "y");
    t.d.FillDown(t.sheet(), Rect{2, 3, 3, 5});  // D3:F4, wider than the table: E4 is written over
    t.d.Recalc();
    CHECK(t.N("E4") == 2);
    CHECK(t.T("E5") == "y");
  }
}

TEST_CASE("Fill Right of a blank column beside a table grows nothing; Fill Down of a blank row grows it (measured)") {
  // Excel 16, measured by keys 2026-12-14 (key_diff seed 8401): with a table in A1:B4 and B2 empty, Ctrl+R in C2 leaves
  // it A1:B4; with 7 in B3, Ctrl+R over C2:C3 grows it to C; Ctrl+D in A5 under an empty A4 grows it a row
  auto make = [](yctest::Doc& t) {
    t.Set("A1", "h1");
    t.Set("B1", "h2");
    t.Set("A2", "1");
    t.Set("A3", "2");
    REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 0, 3, 1}, true, "") != 0);
  };
  {
    yctest::Doc t;
    make(t);
    t.d.FillRight(t.sheet(), Rect{1, 1, 1, 2});  // B2:C2, B2 empty
    CHECK(t.d.S(t.sheet())->tables->front().range.c1 == 1);
    CHECK(t.V("C1").IsEmpty());
  }
  {
    yctest::Doc t;
    make(t);
    t.Set("B3", "7");
    t.d.FillRight(t.sheet(), Rect{1, 1, 2, 2});  // B2:C3, B3 holds 7
    CHECK(t.d.S(t.sheet())->tables->front().range.c1 == 2);
    CHECK(t.N("C3") == 7);
  }
  {
    yctest::Doc t;
    make(t);
    t.d.FillDown(t.sheet(), Rect{3, 0, 4, 0});  // A4:A5, A4 empty
    CHECK(t.d.S(t.sheet())->tables->front().range.r1 == 4);
  }
}

TEST_CASE("Text to Columns reads the rows of the used range, from its first one") {
  // Excel 16, measured 2026-12-09 (data_diff seed 931): a,b / 1,2 / c,d in A2:A4 split at commas over A1:A4 into A1 go
  // into rows 1:3 and A4 keeps c,d; with a value in H1 (row 1 used) they stay in their rows
  for (const bool row1_used : {false, true}) {
    yctest::Doc t;
    t.Set("A2", "a,b");
    t.Set("A3", "1,2");
    t.Set("A4", "c,d");
    if (row1_used) t.Set("H1", "z");
    yc::engine::TextToColumnsOptions o;
    o.tab = false;
    o.comma = true;
    t.d.TextToColumns(t.sheet(), Rect{0, 0, 3, 0}, 0, 0, o);
    t.d.Recalc();
    INFO(row1_used);
    if (!row1_used) {
      CHECK(t.T("A1") == "a");
      CHECK(t.T("B1") == "b");
      CHECK(t.N("A2") == 1);
      CHECK(t.T("A3") == "c");
      CHECK(t.T("A4") == "c,d");
    } else {
      CHECK(t.V("A1").IsEmpty());
      CHECK(t.T("A2") == "a");
      CHECK(t.N("B3") == 2);
      CHECK(t.T("A4") == "c");
    }
  }
}

TEST_CASE("Text to Columns") {
  yctest::Doc t;
  t.Set("A1", "'a,1,\"x,y\"");
  t.Set("A2", "'b,,2024/1/5");
  t.Set("A3", "7");
  yc::engine::TextToColumnsOptions o;
  o.tab = false;
  o.comma = true;
  CHECK(t.d.TextToColumns(t.sheet(), Rect{0, 0, 2, 0}, 0, 0, o) == 3);
  t.d.Recalc();
  CHECK(t.T("A1") == "a");
  CHECK(t.N("B1") == 1);
  CHECK(t.T("C1") == "x,y");
  CHECK(t.V("B2").IsEmpty());
  CHECK(t.V("C2").IsNumber());  // a date
  CHECK(t.N("A3") == 7);
  // consecutive delimiters, skipped and text columns, another destination
  t.Set("E1", "'p  q r");
  o = {};
  o.tab = false;
  o.space = true;
  o.consecutive = true;
  o.types = {2, 9, 1};
  t.d.TextToColumns(t.sheet(), Rect::Cell(0, 4), 5, 4, o);
  t.d.Recalc();
  CHECK(t.T("E6") == "p");
  CHECK(t.T("F6") == "r");
  // fixed width
  t.Set("H1", "'AB  12345");
  o = {};
  o.fixed = true;
  o.breaks = {2, 4};
  t.d.TextToColumns(t.sheet(), Rect::Cell(0, 7), 0, 7, o);
  t.d.Recalc();
  CHECK(t.T("H1") == "AB");
  CHECK(t.V("I1").IsEmpty());
  CHECK(t.N("J1") == 12345);
}

TEST_CASE("outline groups end at the sheet's last row or column") {
  // a whole column's end marker (0xFFFFFFFF) from Python set four billion levels and ran out of memory
  yctest::Doc t;
  t.d.GroupOutline(t.sheet(), true, 0, 0xFFFFFFFFu, true);
  t.d.GroupOutline(t.sheet(), false, 3, 0xFFFFFFFFu, true);
  const auto& s = *t.d.wb().sheets[0];
  CHECK(s.rows->Levels().size() == 1048576);
  CHECK(s.rows->Level(1048575) == 1);
  CHECK(s.cols->Levels().size() == 16384 - 3);
  CHECK(s.cols->Level(16383) == 1);
}

TEST_CASE("outline groups") {
  yctest::Doc t;
  t.d.GroupOutline(t.sheet(), true, 1, 4, true);
  t.d.GroupOutline(t.sheet(), true, 2, 3, true);
  const auto& rows = *t.d.wb().sheets[0]->rows;
  CHECK(rows.Level(1) == 1);
  CHECK(rows.Level(2) == 2);
  CHECK(rows.MaxLevel() == 2);
  t.d.ShowOutlineLevel(t.sheet(), true, 1);
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(1));
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(3));
  t.d.SetGroupCollapsed(t.sheet(), true, 1, 1, false);
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(1));
  // the inner group was hidden by the level button, not closed by its own: it opens too (Excel 16, measured
  // 2026-11-28); closed by its own button it stays closed
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(2));
  t.d.SetGroupCollapsed(t.sheet(), true, 2, 2, true);
  t.d.SetGroupCollapsed(t.sheet(), true, 1, 1, true);
  t.d.SetGroupCollapsed(t.sheet(), true, 1, 1, false);
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(1));
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(2));
  uint32_t a = 0, b = 0;
  REQUIRE(t.d.OutlineBlock(t.sheet(), true, 3, 2, &a, &b));
  CHECK(a == 2);
  CHECK(b == 3);
  // saved, and shifted by inserted rows
  t.d.GroupOutline(t.sheet(), false, 2, 3, true);
  auto res = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(res.ok);
  CHECK(res.wb.sheets[0]->rows->Level(2) == 2);
  CHECK(res.wb.sheets[0]->cols->Level(3) == 1);
  t.d.InsertRows(t.sheet(), 0, 2);
  CHECK(t.d.wb().sheets[0]->rows->Level(4) == 2);
  t.d.GroupOutline(t.sheet(), true, 3, 6, false);
  CHECK(t.d.wb().sheets[0]->rows->Level(3) == 0);
  CHECK(t.d.wb().sheets[0]->rows->Level(4) == 1);
  t.d.ClearOutline(t.sheet(), true);
  CHECK(t.d.wb().sheets[0]->rows->MaxLevel() == 0);
}

TEST_CASE("Ungroup keeps collapsed rows hidden, Clear Outline shows them (Excel 16, measured)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const auto rows = [&] { return t.d.wb().sheets[0]->rows; };
  t.d.GroupOutline(sh, true, 1, 3, true);
  t.d.ShowOutlineLevel(sh, true, 1);
  REQUIRE(rows()->IsHidden(2));
  t.d.GroupOutline(sh, true, 1, 3, false);  // Alt+Shift+Left, Range.Ungroup
  CHECK(rows()->Level(2) == 0);
  CHECK(rows()->IsHidden(1));
  CHECK(rows()->IsHidden(3));
  t.d.HideRows(sh, 1, 3, false);
  t.d.GroupOutline(sh, true, 1, 3, true);
  t.d.ShowOutlineLevel(sh, true, 1);
  t.d.ClearOutline(sh, true, 1, 2);  // Range("A2:A3").ClearOutline: those rows leave the group and are shown
  CHECK_FALSE(rows()->IsHidden(1));
  CHECK_FALSE(rows()->IsHidden(2));
  CHECK(rows()->IsHidden(3));
  CHECK(rows()->Level(3) == 1);
  t.d.ClearOutline(sh, true);  // the whole sheet's
  CHECK_FALSE(rows()->IsHidden(3));
  CHECK(rows()->MaxLevel() == 0);
}

TEST_CASE("moving cells keeps formulas pointing at them") {
  yctest::Doc t;
  t.Set("A1", "5");
  t.Set("A2", "=A1*2");
  t.Set("C1", "=SUM(A1:A2)");
  t.Set("D1", "=$A$1+1");
  REQUIRE(t.d.MoveCells(t.sheet(), Rect{0, 0, 1, 0}, t.sheet(), 4, 1));  // A1:A2 -> B5:B6
  t.d.Recalc();
  CHECK(t.V("A1").IsEmpty());
  CHECK(t.N("B5") == 5);
  CHECK(t.F("B6") == "=B5*2");
  CHECK(t.N("B6") == 10);
  CHECK(t.F("C1") == "=SUM(B5:B6)");
  CHECK(t.F("D1") == "=$B$5+1");
  CHECK(t.N("C1") == 15);
  // to another sheet
  const uint32_t s2 = t.d.AddSheet("Other");
  REQUIRE(t.d.MoveCells(t.sheet(), Rect::Cell(4, 1), s2, 0, 0));
  t.d.Recalc();
  CHECK(t.F("C1") == "=SUM(B6:B6)");  // its first cell cut to another sheet leaves it (Excel, measured)
  CHECK(t.F("B6") == "=Other!A1*2");
  CHECK(t.N("B6") == 10);
  t.d.Undo();
}

TEST_CASE("Evaluate Formula steps") {
  yctest::Doc t;
  t.Set("A1", "3");
  t.Set("A2", "4");
  t.Set("B1", "=SUM(A1:A2)*A1+1");
  const auto steps = t.d.EvaluateSteps(t.sheet(), 0, 1);
  REQUIRE(steps.size() >= 3);
  CHECK(steps[0].text == "=SUM(A1:A2)*A1+1");
  CHECK(steps[0].text.substr(steps[0].hl_begin, steps[0].hl_len) == "SUM(A1:A2)");
  CHECK(steps[1].text == "=7*A1+1");
  CHECK(steps[1].text.substr(steps[1].hl_begin, steps[1].hl_len) == "A1");
  CHECK(steps.back().text == "=22");
  CHECK(steps.back().hl_len == 0);
}

#include "engine/rule_eval.h"
#include "formula/datetime.h"

TEST_CASE("icon sets") {
  yctest::Doc t;
  for (int i = 0; i < 10; ++i) t.Set(("A" + std::to_string(i + 1)).c_str(), std::to_string((i + 1) * 10));
  yc::model::CfRule r;
  r.type = yc::model::CfType::IconSet;
  r.icon_style = yc::model::kIcon3Arrows;
  r.icon_thresholds = yc::model::DefaultIconThresholds(r.icon_style);
  r.ranges = {Rect{0, 0, 9, 0}};
  t.d.AddCondFormat(t.sheet(), r);
  {
    yc::engine::CondFormatEval ev(t.d.wb(), t.sheet());
    yc::engine::CfVisual v;
    REQUIRE(ev.Eval(0, 0, &v));
    CHECK(v.icon == 0);  // 10: lowest third
    v = {};
    ev.Eval(4, 0, &v);
    CHECK(v.icon == 1);  // 50
    v = {};
    ev.Eval(9, 0, &v);
    CHECK(v.icon == 2);  // 100
  }
  // numbers as thresholds, reversed, icon only; saved
  yc::model::CfRule r2 = r;
  r2.icon_style = yc::model::kIcon4Ratings;
  r2.icon_thresholds = {{1, 25, "", true}, {1, 50, "", true}, {1, 75, "", false}};
  r2.icon_reverse = true;
  r2.icon_only = true;
  r2.ranges = {Rect{0, 1, 9, 1}};
  for (int i = 0; i < 10; ++i) t.Set(("B" + std::to_string(i + 1)).c_str(), std::to_string((i + 1) * 10));
  t.d.AddCondFormat(t.sheet(), r2);
  yc::engine::CondFormatEval ev(t.d.wb(), t.sheet());
  yc::engine::CfVisual v;
  ev.Eval(4, 1, &v);  // 50 >= 25 and >= 50: index 2, reversed -> 1
  CHECK(v.icon == 1);
  CHECK(v.icon_only);
  auto res = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(res.ok);
  const auto& cfs = *res.wb.sheets[0]->cond_formats;
  REQUIRE(cfs.size() == 2);
  bool found = false;
  for (const auto& c : cfs) {
    if (c.icon_style != yc::model::kIcon4Ratings) continue;
    found = true;
    CHECK(c.icon_reverse);
    REQUIRE(c.icon_thresholds.size() == 3);
    CHECK_FALSE(c.icon_thresholds[2].gte);
  }
  CHECK(found);
}

TEST_CASE("color, dynamic and average filters") {
  yctest::Doc t;
  t.Set("A1", "Val");
  for (int i = 0; i < 6; ++i) t.Set(("A" + std::to_string(i + 2)).c_str(), std::to_string(i + 1));
  t.d.ModifyStyle(t.sheet(), Rect{2, 0, 3, 0}, [](yc::model::Style& s) { s.fill_color = 0xFFFFFF00; });
  REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, 6, 0}));
  auto hidden = [&](int row1) { return t.d.wb().sheets[0]->rows->IsHidden(row1 - 1); };
  yc::model::FilterColumn fc;
  fc.kind = 4;
  fc.color = 0xFFFFFF00;
  t.d.SetFilterColumn(t.sheet(), fc);
  CHECK(hidden(2));
  CHECK_FALSE(hidden(3));
  CHECK_FALSE(hidden(4));
  CHECK(hidden(5));
  fc.kind = 6;
  fc.dynamic = 33;  // above average (3.5)
  t.d.SetFilterColumn(t.sheet(), fc);
  CHECK(hidden(4));   // 3
  CHECK_FALSE(hidden(5));  // 4
  // dates: this month / last year
  // dates (a date filter hides a plain number in the period: Excel 16, measured 2026-12-10; feature walk f3-13)
  t.Set("B1", "When");
  t.Set("B2", "=TODAY()");
  t.Set("B3", "=TODAY()-400");
  t.d.ClearAutoFilter(t.sheet());
  REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, 6, 1}));
  fc = {};
  fc.field = 1;
  fc.kind = 6;
  fc.dynamic = 1;  // today
  t.d.SetFilterColumn(t.sheet(), fc);
  CHECK_FALSE(hidden(2));
  CHECK(hidden(3));
}

TEST_CASE("A filter by values is case-insensitive, as Excel's list") {
  yctest::Doc t;
  t.Set("A1", "Sym");
  t.Set("A2", "AAPL");
  t.Set("A3", "MSFT");
  t.Set("A4", "aapl");
  REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, 3, 0}));
  auto hidden = [&](int row1) { return t.d.wb().sheets[0]->rows->IsHidden(row1 - 1); };
  yc::model::FilterColumn fc;
  fc.kind = 1;
  fc.values = {"AAPL"};
  fc.blanks = false;
  t.d.SetFilterColumn(t.sheet(), fc);
  CHECK_FALSE(hidden(2));
  CHECK(hidden(3));
  CHECK_FALSE(hidden(4));
}

TEST_CASE("Text to Columns keeps an apostrophe at the start of a field (measured in Excel 16)") {
  yctest::Doc t;
  t.Set("A1", "''5,6");  // the text '5,6
  yc::engine::TextToColumnsOptions o;
  o.tab = false;
  o.comma = true;
  t.d.TextToColumns(t.sheet(), Rect{0, 0, 0, 0}, 0, 0, o);
  REQUIRE(t.V("A1").IsString());
  CHECK(std::string(t.V("A1").str()) == "'5");
  CHECK(t.N("B1") == 6);
}

TEST_CASE("feature walks f3-8, f1-35: Text to Columns splits a number as the formula bar shows it, not as the cell does (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  t.Set("A1", "1,234");    // a number shown 1,234
  t.Set("A2", "$1,234");
  t.Set("A3", "1,234.5");
  t.Set("A4", "'a,b");
  yc::engine::TextToColumnsOptions o;
  o.tab = false;
  o.comma = true;
  t.d.TextToColumns(t.sheet(), Rect{0, 0, 3, 0}, 0, 0, o);
  t.d.Recalc();
  CHECK(t.N("A1") == 1234);
  CHECK(t.V("B1").IsEmpty());
  CHECK(t.N("A2") == 1234);
  CHECK(t.V("B2").IsEmpty());
  CHECK(t.N("A3") == 1234.5);
  CHECK(t.T("A4") == "a");
  CHECK(t.T("B4") == "b");
  // fixed widths over 1,234 cut "1234"
  yctest::Doc u;
  u.Set("A1", "1,234");
  yc::engine::TextToColumnsOptions f;
  f.fixed = true;
  f.breaks = {2};
  u.d.TextToColumns(u.sheet(), Rect{0, 0, 0, 0}, 0, 0, f);
  u.d.Recalc();
  CHECK(u.N("A1") == 12);
  CHECK(u.N("B1") == 34);
}

TEST_CASE("feature walks f3-17, f8-14: Text to Columns reads a year-first date under MDY and DMY (Excel 16, measured 2026-12-10)") {
  using yc::engine::TextToColumnsDate;
  for (const int type : {3, 4}) {  // MDY, DMY
    CAPTURE(type);
    CHECK(TextToColumnsDate("2026-01-05", type) == "2026-01-05");
    CHECK(TextToColumnsDate("2026-1-5", type) == "2026-01-05");
    CHECK(TextToColumnsDate("2026/01/05", type) == "2026-01-05");
  }
  CHECK(TextToColumnsDate("12/31/2025", 3) == "2025-12-31");  // as before
  CHECK(TextToColumnsDate("13/1/2026", 4) == "2026-01-13");
  CHECK(TextToColumnsDate("1/2/2026", 3) == "2026-01-02");
  // with a time after the date (YMD; Excel 16, measured 2026-12-10: 46027.3958333333, 46027.3960069444)
  CHECK(TextToColumnsDate("2026/01/05 09:30", 5) == "2026-01-05 09:30");
  CHECK(TextToColumnsDate("2026/1/5 9:30:15", 5) == "2026-01-05 9:30:15");
  const yc::formula::InputParse a = yc::formula::ParseInput("2026-01-05 09:30");
  CHECK(std::fabs(a.value.AsDouble() - 46027.3958333333) < 1e-6);
  CHECK(TextToColumnsDate("2026/01/05 ab:c", 5).empty());
}

TEST_CASE("feature walk f1-24: Remove Duplicates leaves the conditional formats on their cells, without the rows left at the bottom (Excel 16, measured 2026-12-10)") {
  auto list = [](yctest::Doc& t) {
    const char* rows[6][2] = {{"h1", "h2"}, {"b", "3"}, {"a", "1"}, {"c", "2"}, {"a", "5"}, {"d", "4"}};
    for (int r = 0; r < 6; ++r) {
      t.Set(("A" + std::to_string(r + 1)).c_str(), rows[r][0]);
      t.Set(("B" + std::to_string(r + 1)).c_str(), rows[r][1]);
    }
  };
  {
    yctest::Doc t;
    list(t);
    yc::model::CfRule r;
    r.type = yc::model::CfType::CellValue;
    r.op = yc::model::CmpOp::Greater;
    r.formula1 = "2";
    r.ranges = {Rect{1, 1, 5, 1}};  // B2:B6
    t.d.AddCondFormat(t.sheet(), r);
    CHECK(t.d.RemoveDuplicates(t.sheet(), Rect{0, 0, 5, 1}, {0}, true) == 1);
    REQUIRE(t.d.S(t.sheet())->cond_formats->size() == 1);
    CHECK(t.d.S(t.sheet())->cond_formats->front().ranges == std::vector<Rect>{Rect{1, 1, 4, 1}});  // B2:B5
  }
  {
    // a rule on the list's first row (no header) stays
    yctest::Doc t;
    list(t);
    yc::model::CfRule r;
    r.type = yc::model::CfType::CellValue;
    r.op = yc::model::CmpOp::Greater;
    r.formula1 = "2";
    r.ranges = {Rect{0, 0, 0, 0}};  // A1
    t.d.AddCondFormat(t.sheet(), r);
    CHECK(t.d.RemoveDuplicates(t.sheet(), Rect{0, 0, 5, 1}, {0}, false) == 1);
    REQUIRE(t.d.S(t.sheet())->cond_formats->size() == 1);
    CHECK(t.d.S(t.sheet())->cond_formats->front().ranges == std::vector<Rect>{Rect{0, 0, 0, 0}});
  }
}

TEST_CASE("feature walk f8-29: a list with subtotals has subtotal rows, one without has none (Remove Duplicates refuses the first: Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const char* rows[6][2] = {{"Sym", "Qty"}, {"a", "1"}, {"a", "2"}, {"b", "4"}, {"b", "5"}, {"c", "6"}};
  for (int r = 0; r < 6; ++r) {
    t.Set(("A" + std::to_string(r + 1)).c_str(), rows[r][0]);
    t.Set(("B" + std::to_string(r + 1)).c_str(), rows[r][1]);
  }
  CHECK_FALSE(t.d.HasSubtotalRows(t.sheet(), Rect{0, 0, 5, 1}));
  std::string err;
  REQUIRE(t.d.Subtotal(t.sheet(), Rect{0, 0, 5, 1}, 0, 9, {1}, true, false, true, &err));
  CHECK(t.d.HasSubtotalRows(t.sheet(), Rect{0, 0, 9, 1}));
  CHECK(t.d.HasSubtotalRows(t.sheet(), Rect{0, 0, 3, 1}));  // the first group and its total
}

TEST_CASE("macro_diff seed 606: a sort over a subtotaled list whose header row is hidden by hand takes the totals away and sorts (Excel 16, measured 2026-12-15)") {
  yctest::Doc t;
  const char* rows[6][2] = {{"h1", "h2"}, {"b", "3"}, {"a", "1"}, {"c", "2"}, {"a", "5"}, {"d", "4"}};
  for (int r = 0; r < 6; ++r) {
    t.Set(("A" + std::to_string(r + 1)).c_str(), rows[r][0]);
    t.Set(("B" + std::to_string(r + 1)).c_str(), rows[r][1]);
  }
  std::string err;
  REQUIRE(t.d.Subtotal(t.sheet(), Rect{0, 0, 5, 1}, 1, 3, {1}, true, false, true, &err));
  REQUIRE(t.T("A12") == "Grand Count");
  t.d.HideRows(t.sheet(), 0, 0, true);  // row 1, the header, hidden by hand (outline level 0)
  t.d.Sort(t.sheet(), Rect{0, 0, 11, 1}, {yc::engine::SortKey{0, true}}, false, true, false, false);
  // the totals go; the hidden header stays where it is, the shown rows are sorted descending
  CHECK(t.T("A1") == "h1");
  CHECK(t.T("A2") == "d");
  CHECK(t.T("A3") == "c");
  CHECK(t.T("A4") == "b");
  CHECK(t.T("A5") == "a");
  CHECK(t.T("A6") == "a");
  CHECK(t.T("A7").empty());
  CHECK(t.T("A12").empty());
}

TEST_CASE("macro_diff seeds 612 and 614: Remove Duplicates without a header shrinks the filter; a table whose header row's insertion cuts a merged cell is refused") {
  // Excel 16, measured 2026-12-15
  auto fill = [](yctest::Doc& t) {
    const char* rows[6][4] = {{"h1", "h2", "h3", "h4"}, {"b", "3", "1.5", "x"}, {"a", "1", "2.5", ""}, {"c", "2", "", "y"}, {"a", "5", "4.5", "z"}, {"d", "4", "5.5", "x"}};
    for (uint32_t r = 0; r < 6; ++r) {
      for (uint32_t c = 0; c < 4; ++c) {
        if (*rows[r][c]) t.d.SetInput(t.sheet(), r, c, rows[r][c]);
      }
    }
  };
  {
    // Range("A1").AutoFilter, then RemoveDuplicates(Columns:=1, Header:=xlNo) over A1:D6: the filter is A1:D5
    yctest::Doc t;
    fill(t);
    REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, 5, 3}));
    REQUIRE(t.d.RemoveDuplicates(t.sheet(), Rect{0, 0, 5, 3}, {0}, false) == 1);
    CHECK(t.d.S(t.sheet())->autofilter->range == Rect{0, 0, 4, 3});
  }
  for (const Rect m : {Rect{5, 0, 7, 3}, Rect{6, 1, 6, 4}}) {
    // A6:D8 (or B7:E7) merged, a table without headers over A1:C4 with row 5 filled: refused, nothing changes
    yctest::Doc t;
    fill(t);
    REQUIRE(t.d.Merge(t.sheet(), m));
    std::string err;
    CHECK(t.d.AddTable(t.sheet(), Rect{0, 0, 3, 2}, false, "TableStyleMedium2", &err) == 0);
    CHECK_FALSE(err.empty());
    CHECK(t.d.S(t.sheet())->tables->empty());
    CHECK(t.T("A1") == "h1");
  }
  {
    // A6:C8 merged moves down whole: the table is made
    yctest::Doc t;
    fill(t);
    REQUIRE(t.d.Merge(t.sheet(), Rect{5, 0, 7, 2}));
    CHECK(t.d.AddTable(t.sheet(), Rect{0, 0, 3, 2}, false, "TableStyleMedium2") != 0);
  }
}

TEST_CASE("feature walk f9-50: cells cut without a rule onto cells with one leave the destination's rules (Excel 16, measured 2026-12-10)") {
  auto setup = [](yctest::Doc& t) {
    yc::model::DvRule v;
    v.type = yc::model::DvType::WholeNumber;
    v.op = yc::model::CmpOp::Between;
    v.formula1 = "1";
    v.formula2 = "9";
    t.d.SetValidation(t.sheet(), Rect{0, 0, 2, 2}, v);  // A1:C3
    yc::model::CfRule c;
    c.type = yc::model::CfType::CellValue;
    c.op = yc::model::CmpOp::Greater;
    c.formula1 = "5";
    c.ranges = {Rect{0, 0, 2, 2}};
    t.d.AddCondFormat(t.sheet(), c);
    for (const char* a : {"B5", "C5", "D5"}) t.Set(a, "1");
  };
  auto cells = [](const std::vector<Rect>& v) {
    uint64_t n = 0;
    for (const Rect& r : v) n += r.Count();
    return n;
  };
  {
    yctest::Doc t;
    setup(t);
    REQUIRE(t.d.MoveCells(t.sheet(), Rect{4, 1, 4, 3}, t.sheet(), 2, 0));  // B5:D5 cut to A3
    const auto& s = *t.d.S(t.sheet());
    REQUIRE(s.validations->size() == 1);
    CHECK(cells(s.validations->front().ranges) == 9);
    REQUIRE(s.cond_formats->size() == 1);
    CHECK(cells(s.cond_formats->front().ranges) == 9);
  }
  {
    yctest::Doc t;
    setup(t);
    REQUIRE(t.d.MoveCells(t.sheet(), Rect{4, 1, 4, 1}, t.sheet(), 1, 1));  // B5 cut to B2
    CHECK(cells(t.d.S(t.sheet())->validations->front().ranges) == 9);
  }
  {
    // a cell that brings a rule of its own takes the destination cell's place in its kind
    yctest::Doc t;
    setup(t);
    yc::model::DvRule w;
    w.type = yc::model::DvType::Decimal;
    w.op = yc::model::CmpOp::Greater;
    w.formula1 = "0";
    t.d.SetValidation(t.sheet(), Rect{4, 1, 4, 1}, w);  // B5
    REQUIRE(t.d.MoveCells(t.sheet(), Rect{4, 1, 4, 1}, t.sheet(), 1, 1));
    uint64_t whole = 0, dec = 0;
    for (const auto& r : *t.d.S(t.sheet())->validations) (r.type == yc::model::DvType::WholeNumber ? whole : dec) += cells(r.ranges);
    CHECK(whole == 8);
    CHECK(dec == 1);
  }
}

TEST_CASE("feature walks f9-48, f2-25: cells deleted that reach a rule's far edge leave it whole unless they take its edge rows (Excel 16, measured 2026-12-10)") {
  auto after = [](Rect rule, Rect del, bool up) {
    yctest::Doc t;
    yc::model::CfRule c;
    c.type = yc::model::CfType::CellValue;
    c.op = yc::model::CmpOp::Greater;
    c.formula1 = "=$H$1";
    c.ranges = {rule};
    t.d.AddCondFormat(t.sheet(), c);
    t.d.DeleteCells(t.sheet(), del, up);
    const auto& cf = *t.d.S(t.sheet())->cond_formats;
    return cf.empty() ? std::vector<Rect>{} : cf.front().ranges;
  };
  using V = std::vector<Rect>;
  const Rect b26{1, 1, 5, 1}, a1c3{0, 0, 2, 2}, c3d5{2, 2, 4, 3};
  CHECK(after(b26, Rect{3, 1, 3, 1}, false) == V{b26});              // B4 left: B2:B6
  CHECK(after(b26, Rect{1, 1, 1, 1}, false) == V{Rect{2, 1, 5, 1}});  // B2 left: B3:B6
  CHECK(after(b26, Rect{1, 1, 2, 2}, false) == V{Rect{3, 1, 5, 1}});  // B2:C3 left: B4:B6
  CHECK(after(b26, Rect{3, 0, 3, 1}, false) == V{b26});              // A4:B4 left
  CHECK(after(a1c3, Rect{1, 1, 1, 4}, false) == V{a1c3});            // B2:E2 left
  CHECK(after(a1c3, Rect{0, 1, 0, 2}, false) == V{a1c3});            // B1:C1 left
  CHECK(after(c3d5, Rect{3, 3, 4, 3}, true) == V{c3d5});             // D4:D5 up
  CHECK(after(c3d5, Rect{3, 2, 3, 4}, true) == V{Rect{2, 2, 3, 3}});  // C4:E4 up: C3:D4
}

TEST_CASE("feature walks f2-29, f1-30: a filter criterion decides every row of the list, and showing all shows them all (Excel 16, measured 2026-12-10)") {
  auto list = [](yctest::Doc& t) {
    const char* a[] = {"h1", "b", "a", "c", "a", "a"};
    for (int r = 0; r < 6; ++r) {
      t.Set(("A" + std::to_string(r + 1)).c_str(), a[r]);
      t.Set(("B" + std::to_string(r + 1)).c_str(), std::to_string(r));
    }
  };
  auto hidden = [](yctest::Doc& t, uint32_t r) { return t.d.S(t.sheet())->rows->IsHidden(r); };
  yc::model::FilterColumn fc;
  fc.kind = 1;
  fc.values = {"a"};
  {
    yctest::Doc t;
    list(t);
    t.d.HideRows(t.sheet(), 2, 3, true);  // rows 3:4 by hand
    REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, 5, 1}));
    CHECK(hidden(t, 2));  // no criterion: the rows hidden by hand stay
    t.d.SetFilterColumn(t.sheet(), fc);
    CHECK(hidden(t, 1));        // b
    CHECK_FALSE(hidden(t, 2));  // a, hidden by hand before: shown
    CHECK(hidden(t, 3));        // c
    t.d.ShowAllData(t.sheet());
    for (uint32_t r = 1; r <= 5; ++r) CHECK_FALSE(hidden(t, r));
  }
  {
    // rows hidden by a script after the filter are shown by ShowAllData too
    yctest::Doc t;
    list(t);
    REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, 5, 1}));
    t.d.SetFilterColumn(t.sheet(), fc);
    t.d.HideRows(t.sheet(), 1, 5, true);
    t.d.ShowAllData(t.sheet());
    for (uint32_t r = 1; r <= 5; ++r) CHECK_FALSE(hidden(t, r));
  }
}

TEST_CASE("feature walk f1-27: Subtotal over a list whose filter hides every row writes the grand total only (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const char* k[] = {"k", "a", "a", "b", "b", "c", "c"};
  for (int r = 0; r < 7; ++r) {
    t.Set(("A" + std::to_string(r + 1)).c_str(), k[r]);
    t.Set(("B" + std::to_string(r + 1)).c_str(), r == 0 ? "v" : std::to_string(r));
  }
  REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, 6, 1}));
  yc::model::FilterColumn fc;
  fc.field = 1;
  fc.kind = 2;
  fc.crit1 = ">10";
  t.d.SetFilterColumn(t.sheet(), fc);
  std::string err;
  REQUIRE(t.d.Subtotal(t.sheet(), Rect{0, 0, 6, 1}, 0, 9, {1}, true, false, true, &err));
  t.d.Recalc();
  CHECK(t.T("A8") == "Grand Total");
  CHECK(t.F("B8") == "=SUBTOTAL(9,B2:B7)");
  CHECK(t.V("A9").IsEmpty());
}

TEST_CASE("feature walk f8-36: Subtotal and Remove All clear the sheet's column groups, Remove All the list's row groups") {
  // Excel 16 (measured 2026-12-10; the rows outside the list measured again 2026-12-15, macro_diff seed 610)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[6][3] = {{"Sym", "Qty", "Px"}, {"a", "1", "5"}, {"a", "2", "4"}, {"b", "3", "3"}, {"b", "4", "2"}, {"c", "5", "1"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  t.d.GroupOutline(sh, false, 1, 2, true);  // B:C
  REQUIRE(t.d.S(sh)->cols->Level(1) == 1);
  std::string err;
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 5, 2}, 0, 9, {2}, true, false, true, &err));
  CHECK(t.d.S(sh)->cols->Level(1) == 0);
  t.d.GroupOutline(sh, false, 4, 5, true);  // E:F
  t.d.GroupOutline(sh, true, 20, 21, true);  // rows 21:22, made by hand, outside the list A1:C10
  t.d.GroupOutline(sh, true, 1, 2, true);  // rows 2:3, inside it
  REQUIRE(t.d.RemoveSubtotal(sh, Rect{0, 0, 9, 2}) == 4);
  CHECK(t.d.S(sh)->cols->Level(4) == 0);
  CHECK(t.d.S(sh)->rows->Level(1) == 0);  // the list's own rows lose their groups
  CHECK(t.d.S(sh)->rows->Level(2) == 0);
  CHECK(t.d.S(sh)->rows->Level(16) == 1);  // rows 21:22, up four rows to 17:18, keep theirs
  CHECK(t.d.S(sh)->rows->Level(17) == 1);
  CHECK(t.d.S(sh)->rows->Level(18) == 0);
}

TEST_CASE("macro_diff seed 610: Remove All keeps a group across the list's end outside it, and another list's subtotals") {
  // Excel 16, measured 2026-12-15: rows 9:12 grouped under a subtotaled A1:C10 keep 11:12 (now 7:8); a second list's
  // subtotals under the first keep their outline
  const char* rows[6][3] = {{"Sym", "Qty", "Px"}, {"a", "1", "5"}, {"a", "2", "4"}, {"b", "3", "3"}, {"b", "4", "2"}, {"c", "5", "1"}};
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  std::string err;
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 5, 2}, 0, 9, {2}, true, false, true, &err));
  t.d.GroupOutline(sh, true, 8, 11, true);  // rows 9:12
  REQUIRE(t.d.RemoveSubtotal(sh, Rect{0, 0, 9, 2}) == 4);
  CHECK(t.d.S(sh)->rows->Level(5) == 0);
  CHECK(t.d.S(sh)->rows->Level(6) == 1);
  CHECK(t.d.S(sh)->rows->Level(7) == 1);
  CHECK(t.d.S(sh)->rows->Level(8) == 0);
  // a second list under the first, subtotaled too
  yctest::Doc u;
  const uint32_t sh2 = u.sheet();
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 3; ++c) u.d.SetInput(sh2, r, c, rows[r][c]);
  }
  u.d.SetInput(sh2, 7, 0, "k");
  u.d.SetInput(sh2, 7, 1, "v");
  u.d.SetInput(sh2, 8, 0, "q");
  u.d.SetInput(sh2, 8, 1, "1");
  REQUIRE(u.d.Subtotal(sh2, Rect{7, 0, 8, 1}, 0, 9, {1}, true, false, true, &err));
  const int second = u.d.S(sh2)->rows->Level(8);
  REQUIRE(second > 0);
  REQUIRE(u.d.Subtotal(sh2, Rect{0, 0, 5, 2}, 0, 9, {2}, true, false, true, &err));
  REQUIRE(u.d.RemoveSubtotal(sh2, Rect{0, 0, 9, 2}) == 4);
  CHECK(u.d.S(sh2)->rows->Level(8) == second);
}

TEST_CASE("feature walk f8-19: a nested subtotal by another column keeps one grand total, another function adds its own") {
  // Excel 16 (measured 2026-12-10)
  auto fill = [](yctest::Doc& t) {
    const char* rows[5][3] = {{"Sym", "Side", "Qty"}, {"a", "B", "1"}, {"a", "S", "2"}, {"b", "S", "4"}, {"b", "B", "6"}};
    for (uint32_t r = 0; r < 5; ++r) {
      for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(t.sheet(), r, c, rows[r][c]);
    }
  };
  auto count = [](yctest::Doc& t, const char* label, uint32_t* at) {
    int n = 0;
    for (uint32_t r = 0; r < 20; ++r) {
      for (uint32_t c = 0; c < 3; ++c) {
        const yc::core::Value& v = t.d.S(t.sheet())->GetValue(r, c);
        if (v.IsString() && v.str() == label) ++n, *at = r;
      }
    }
    return n;
  };
  yctest::Doc t;
  fill(t);
  const uint32_t sh = t.sheet();
  std::string err;
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 4, 2}, 0, 9, {2}, true, false, true, &err));
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 7, 2}, 1, 9, {2}, false, false, true, &err));
  t.d.Recalc();
  uint32_t at = 0;
  CHECK(count(t, "Grand Total", &at) == 1);
  CHECK(at == 11);
  CHECK(t.d.S(sh)->GetValue(11, 2).AsDouble() == 13);
  CHECK(t.d.S(sh)->rows->Level(11) == 0);
  yctest::Doc u;
  fill(u);
  REQUIRE(u.d.Subtotal(u.sheet(), Rect{0, 0, 4, 2}, 0, 9, {2}, true, false, true, &err));
  REQUIRE(u.d.Subtotal(u.sheet(), Rect{0, 0, 7, 2}, 0, 4, {2}, false, false, true, &err));
  uint32_t gm = 0, gt = 0;
  CHECK(count(u, "Grand Max", &gm) == 1);
  CHECK(count(u, "Grand Total", &gt) == 1);
  CHECK(gm + 1 == gt);
  CHECK(u.d.S(u.sheet())->rows->Level(gm) == 0);
}

TEST_CASE("feature walk f1-7: Remove Duplicates over an empty formatted range keeps its formats") {
  // Excel 16 (measured 2026-12-10): A1:E6 filled red stays red
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("H1", "x");  // something used beside it
  t.d.ModifyStyle(sh, Rect{0, 0, 5, 4}, [](yc::model::Style& st) { st.fill_color = 0xFFFF0000; });
  CHECK(t.d.RemoveDuplicates(sh, Rect{0, 0, 5, 4}, {0}, false) == 0);
  for (uint32_t r = 0; r <= 5; ++r) CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, 1)).fill_color == 0xFFFF0000u);
}

TEST_CASE("feature walk f3-21: Filter by Color takes the color a conditional format shows") {
  // Excel 16 (measured 2026-12-10): a rule's red fill over 8 and 9, filtered by red, shows 8 and 9; with 6 filled red by
  // hand too, 8, 9 and 6
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* vals[7] = {"V", "3", "8", "1", "9", "6", "2"};
  for (uint32_t r = 0; r < 7; ++r) t.d.SetInput(sh, r, 0, vals[r]);
  yc::model::CfRule cf;
  cf.type = yc::model::CfType::CellValue;
  cf.op = yc::model::CmpOp::Greater;
  cf.formula1 = "7";
  cf.ranges = {Rect{1, 0, 6, 0}};
  cf.fmt.fill_color = 0xFFFF0000;
  cf.fmt.has_fill = true;
  t.d.AddCondFormat(sh, cf);
  t.d.ModifyStyle(sh, Rect::Cell(5, 0), [](yc::model::Style& st) { st.fill_color = 0xFFFF0000; });
  REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 6, 0}));
  yc::model::FilterColumn fc;
  fc.field = 0;
  fc.kind = 4;
  fc.color = 0xFFFF0000;
  t.d.SetFilterColumn(sh, fc);
  const auto* s = t.d.S(sh);
  CHECK(s->rows->IsHidden(1));
  CHECK_FALSE(s->rows->IsHidden(2));
  CHECK(s->rows->IsHidden(3));
  CHECK_FALSE(s->rows->IsHidden(4));
  CHECK_FALSE(s->rows->IsHidden(5));
  CHECK(s->rows->IsHidden(6));
}

TEST_CASE("feature walk f3-21: Sort by Color takes the color a conditional format shows") {
  // Excel 16 (measured 2026-12-10): a rule's red fill over 8 and 9, sorted by red on top, puts 8 and 9 first
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* vals[6] = {"3", "8", "1", "9", "6", "2"};
  for (uint32_t r = 0; r < 6; ++r) t.d.SetInput(sh, r, 0, vals[r]);
  yc::model::CfRule cf;
  cf.type = yc::model::CfType::CellValue;
  cf.op = yc::model::CmpOp::Greater;
  cf.formula1 = "7";
  cf.ranges = {Rect{0, 0, 5, 0}};
  cf.fmt.fill_color = 0xFFFF0000;
  cf.fmt.has_fill = true;
  t.d.AddCondFormat(sh, cf);
  yc::engine::SortKey k;
  k.col = 0;
  k.sort_on = 1;
  k.color = 0xFFFF0000;
  t.d.Sort(sh, Rect{0, 0, 5, 0}, {k}, false);
  CHECK(t.N("A1") == 8);
  CHECK(t.N("A2") == 9);
  CHECK(t.N("A3") == 3);
}

TEST_CASE("feature walk f3-12: a trend fill leaves a blank seed out of the fit and fills the whole line") {
  // Excel 16 (measured 2026-12-10): 1, blank, 3 over A1:A8 is 1 ... 8 (linear), 1, 1.732, 3 ... (growth); -1, 2 by
  // growth keeps them and empties the rest
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("A3", "3");
  for (const char* b : {"B1", "B2", "B3"}) t.Set(b, "4");
  REQUIRE(t.d.FillTrend(sh, Rect{0, 0, 7, 1}, true, false));
  for (uint32_t r = 0; r < 8; ++r) CHECK(std::fabs(t.d.S(sh)->GetValue(r, 0).AsDouble() - (r + 1)) < 1e-9);
  t.Set("C1", "1");
  t.Set("C3", "3");
  REQUIRE(t.d.FillTrend(sh, Rect{0, 2, 7, 2}, true, true));
  CHECK(std::fabs(t.d.S(sh)->GetValue(1, 2).AsDouble() - std::sqrt(3.0)) < 1e-9);
  CHECK(std::fabs(t.d.S(sh)->GetValue(7, 2).AsDouble() - std::pow(3.0, 3.5)) < 1e-6);
  t.Set("D1", "-1");
  t.Set("D2", "2");
  REQUIRE(t.d.FillTrend(sh, Rect{0, 3, 7, 3}, true, true));
  CHECK(t.N("D1") == -1);
  CHECK(t.N("D2") == 2);
  for (const char* e : {"D3", "D5", "D8"}) CHECK(t.V(e).IsEmpty());
}

TEST_CASE("feature walk f8-15: Text to Columns leaves a number with a thousands separator after its decimal one as text") {
  // Excel 16 (measured 2026-12-10): with "," for decimals and "." for thousands 1,234.5 stays text; 1.234,5 is 1234.5,
  // 1.234 is 1234, 12,5 is 12.5
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* in[4] = {"1,234.5;y", "1.234,5;y", "1.234;y", "12,5;y"};
  for (uint32_t r = 0; r < 4; ++r) t.d.SetInput(sh, r, 0, std::string("'") + in[r]);
  yc::engine::TextToColumnsOptions o;
  o.tab = false;
  o.semicolon = true;
  o.decimal = ',';
  o.thousands = '.';
  REQUIRE(t.d.TextToColumns(sh, Rect{0, 0, 3, 0}, 0, 0, o) > 0);
  CHECK(t.V("A1").IsString());
  CHECK(t.T("A1") == "1,234.5");
  CHECK(t.N("A2") == 1234.5);
  CHECK(t.N("A3") == 1234);
  CHECK(t.N("A4") == 12.5);
}

TEST_CASE("feature walk f9-42: a rule cut to another sheet keeps its references to cells that stay, read on the new sheet") {
  // Excel 16 (measured 2026-12-10): =$C$1:$C$2 and =$C$1>0 stay so on Cy_b; the list cut along is =$A$5:$A$6
  yctest::Doc t;
  const uint32_t a = t.sheet();
  const uint32_t b = t.d.AddSheet("Cy_b");
  yc::model::DvRule dv;
  dv.type = yc::model::DvType::List;
  dv.formula1 = "=$C$1:$C$2";
  dv.ranges = {Rect{0, 0, 2, 0}};
  t.d.SetValidation(a, dv.ranges[0], dv);
  yc::model::CfRule cf;
  cf.type = yc::model::CfType::Expression;
  cf.formula1 = "$C$1>0";
  cf.ranges = {Rect{0, 0, 2, 0}};
  t.d.AddCondFormat(a, cf);
  REQUIRE(t.d.MoveCells(a, Rect{0, 0, 2, 0}, b, 0, 0));
  REQUIRE(!t.d.S(b)->validations->empty());
  CHECK(t.d.S(b)->validations->front().formula1 == "=$C$1:$C$2");
  REQUIRE(!t.d.S(b)->cond_formats->empty());
  CHECK(t.d.S(b)->cond_formats->front().formula1 == "$C$1>0");
  // the list's cells cut with the rule: it follows them
  const uint32_t c = t.d.AddSheet("Cz");
  yc::model::DvRule dv2;
  dv2.type = yc::model::DvType::List;
  dv2.formula1 = "=$A$5:$A$6";
  dv2.ranges = {Rect{0, 0, 2, 0}};
  t.d.SetValidation(a, dv2.ranges[0], dv2);
  t.d.SetInput(a, 4, 0, "x");
  t.d.SetInput(a, 5, 0, "y");
  REQUIRE(t.d.MoveCells(a, Rect{0, 0, 5, 0}, c, 0, 0));
  REQUIRE(!t.d.S(c)->validations->empty());
  CHECK(t.d.S(c)->validations->front().formula1 == "=$A$5:$A$6");
}

TEST_CASE("feature walk f8-20: Subtotal's page breaks include one under the grand total") {
  // Excel 16 (measured 2026-12-10): above rows 6, 9 and 13
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[8][3] = {{"Sym", "Side", "Qty"}, {"a", "B", "1"}, {"a", "B", "2"}, {"a", "S", "4"},
                            {"b", "S", "5"},       {"b", "B", "6"},  {"c", "B", "7"},  {"c", "S", "9"}};
  for (uint32_t r = 0; r < 8; ++r) {
    for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  std::string err;
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 7, 2}, 0, 9, {2}, true, true, true, &err));
  CHECK(t.d.S(sh)->page_setup->row_breaks == std::vector<uint32_t>{5, 8, 12});
}

TEST_CASE("feature walk f8-21: a grand total under rows without a label takes their outline level") {
  // Excel 16 (measured 2026-12-10): rows 7:8 and the Grand Total in row 9 at level 2
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[6][2] = {{"Sym", "Qty"}, {"a", "1"}, {"a", "2"}, {"b", "4"}, {"", "6"}, {"", "7"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 2; ++c) {
      if (*rows[r][c]) t.d.SetInput(sh, r, c, rows[r][c]);
    }
  }
  std::string err;
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 5, 1}, 0, 9, {1}, true, false, true, &err));
  REQUIRE(t.T("A9") == "Grand Total");
  CHECK(t.d.S(sh)->rows->Level(8) == t.d.S(sh)->rows->Level(6));
  CHECK(t.d.S(sh)->rows->Level(8) > 0);
}

TEST_CASE("feature walk f9-38: Text to Columns splits a formula's text and leaves one without a delimiter alone") {
  // Excel 16 (measured 2026-12-10): =B2&C3 at commas stays; ="p,q" is ="p and q"
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B2", "3");
  t.Set("C3", "2.5");
  t.Set("A1", "=B2&C3");
  t.Set("A2", "=\"p,q\"");
  yc::engine::TextToColumnsOptions o;
  o.tab = false;
  o.comma = true;
  t.d.TextToColumns(sh, Rect{0, 0, 0, 0}, 0, 0, o);
  CHECK(t.d.GetFormulaA1(sh, 0, 0) == "=B2&C3");
  t.d.TextToColumns(sh, Rect{1, 0, 1, 0}, 1, 0, o);
  CHECK(t.T("A2") == "=\"p");
  CHECK(t.T("B2") == "q\"");
}

TEST_CASE("feature walk f9-37: Subtotal counts a merged cell's rows in its group") {
  // Excel 16 (measured 2026-12-10): "b" merged over rows 4:5 gives one b Total in row 7, =SUBTOTAL(9,B5:B6)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[6][2] = {{"g", "v"}, {"a", "1"}, {"a", "2"}, {"b", "3"}, {"b", "4"}, {"c", "5"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  t.d.Merge(sh, yctest::Doc::Range("A4:A5"));
  std::string err;
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 5, 1}, 0, 9, {1}, true, false, true, &err));
  t.d.Recalc();
  CHECK(t.d.GetFormulaA1(sh, 6, 1) == "=SUBTOTAL(9,B5:B6)");
  CHECK(t.N("B7") == 7);
}

TEST_CASE("macro_diff seed 717: Subtotal takes the blank cells of a merged cell into the group above them") {
  // Excel 16 (measured 2026-12-19): under 1.5 in B2, B3:B4 merged and blank, or A3:B4 merged with 1 in A3, the 1.5 Count
  // is =SUBTOTAL(3,A2:A4) in row 5; plain blank cells there still end the group (1.5's count is A2:A2)
  for (const char* merged : {"B3:B4", "A3:B4", ""}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* rows[6][2] = {{"h2", "h3"}, {"3", "1.5"}, {"1", ""}, {"2", ""}, {"5", "4.5"}, {"4", "5.5"}};
    for (uint32_t r = 0; r < 6; ++r) {
      for (uint32_t c = 0; c < 2; ++c) {
        if (*rows[r][c]) t.d.SetInput(sh, r, c, rows[r][c]);
      }
    }
    if (*merged) t.d.Merge(sh, yctest::Doc::Range(merged));
    std::string err;
    REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 5, 1}, 1, 3, {0}, true, false, true, &err));
    INFO(merged);
    if (*merged) {
      CHECK(t.d.GetFormulaA1(sh, 4, 0) == "=SUBTOTAL(3,A2:A4)");
      CHECK(t.d.GetFormulaA1(sh, 9, 0) == "=SUBTOTAL(3,A2:A8)");
    } else {
      CHECK(t.d.GetFormulaA1(sh, 2, 0) == "=SUBTOTAL(3,A2:A2)");
    }
  }
}

TEST_CASE("feature walk f1-16: Subtotal over a merged group label totals its rows under it, outside the merge") {
  // Excel 16 (measured 2026-12-10): b Total in row 4, =SUBTOTAL(9,B2:B3), A2:A3 stays the merged cell
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[6][3] = {{"k", "v", "w"}, {"b", "3", "1"}, {"", "1", "2"}, {"c", "2", "3"}, {"c", "5", "4"}, {"d", "4", "5"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 3; ++c) {
      if (*rows[r][c]) t.d.SetInput(sh, r, c, rows[r][c]);
    }
  }
  t.d.Merge(sh, yctest::Doc::Range("A2:A3"));
  std::string err;
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 5, 2}, 0, 9, {1}, true, false, true, &err));
  CHECK(t.d.GetFormulaA1(sh, 3, 1) == "=SUBTOTAL(9,B2:B3)");
  bool merge_kept = false;
  for (const Rect& m : *t.d.S(sh)->merges) merge_kept = merge_kept || m == yctest::Doc::Range("A2:A3");
  CHECK(merge_kept);
}

TEST_CASE("feature walk f4-23: rows each merged across stay merged when they are sorted") {
  // Excel 16 (measured 2026-12-10): A2:A6 AAPL, AMZN, MSFT, NVDA, TSMC and every row still merged A:D
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* names[6] = {"Name", "AAPL", "MSFT", "TSMC", "NVDA", "AMZN"};
  for (uint32_t r = 0; r < 6; ++r) t.d.SetInput(sh, r, 0, names[r]);
  REQUIRE(t.d.Merge(sh, Rect{0, 0, 5, 3}, true));
  REQUIRE(t.d.S(sh)->merges->size() == 6);
  t.d.Sort(sh, Rect{1, 0, 5, 3}, {yc::engine::SortKey{0}}, false);
  const char* want[5] = {"AAPL", "AMZN", "MSFT", "NVDA", "TSMC"};
  for (uint32_t r = 1; r <= 5; ++r) CHECK(t.d.S(sh)->GetValue(r, 0).str() == want[r - 1]);
  CHECK(t.d.S(sh)->merges->size() == 6);
  for (uint32_t r = 0; r <= 5; ++r) {
    bool found = false;
    for (const Rect& m : *t.d.S(sh)->merges) found = found || (m.r0 == r && m.r1 == r && m.c0 == 0 && m.c1 == 3);
    CHECK(found);
  }
}

TEST_CASE("feature walk f4-3: a border a paste brings takes the place of the line the neighbor had on that edge") {
  // Excel 16 (measured 2026-12-10): B1's thin bottom is gone under the double top C2 brought to B2
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.SetBorders(sh, yctest::Doc::Range("A1:D1"), yc::engine::BorderPreset::Bottom);
  t.d.SetBorders(sh, yctest::Doc::Range("C2"), yc::engine::BorderPreset::All, yc::model::LineStyle::Double);
  t.d.Paste(sh, 1, 1, t.d.Copy(sh, yctest::Doc::Range("C2")));
  const auto& st = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, 1));
  CHECK(st.border[yc::model::kBottom].style != yc::model::LineStyle::Thin);
  const auto& b2 = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1, 1));
  CHECK(b2.border[yc::model::kTop].style == yc::model::LineStyle::Double);
  const auto& a1 = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, 0));
  CHECK(a1.border[yc::model::kBottom].style == yc::model::LineStyle::Thin);
}

TEST_CASE("finder f18-2: Subtotal takes labels that differ by spaces before or after them as one group") {
  // Excel 16 (measured 2026-12-12): AAPL, "AAPL " are one group; MSFT, " MSFT", msft another
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[6][2] = {{"Sym", "Vol"}, {"AAPL", "1"}, {"AAPL ", "2"}, {"MSFT", "3"}, {" MSFT", "4"}, {"msft", "5"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  std::string err;
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, 5, 1}, 0, 9, {1}, true, false, true, &err));
  CHECK(t.d.GetFormulaA1(sh, 3, 1) == "=SUBTOTAL(9,B2:B3)");
  CHECK(t.d.GetFormulaA1(sh, 7, 1) == "=SUBTOTAL(9,B5:B7)");
  CHECK(t.d.GetFormulaA1(sh, 8, 1) == "=SUBTOTAL(9,B2:B7)");
}

TEST_CASE("finder f18-16: Replace with nothing to find fills the range's empty cells inside the used range") {
  // Excel 16 (measured 2026-12-12): A3 and A5 become 0; A7, past the used range, stays empty
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* vals[6] = {"Vol", "100", "", "200", "", "300"};
  for (uint32_t r = 0; r < 6; ++r) {
    if (*vals[r]) t.d.SetInput(sh, r, 0, vals[r]);
  }
  CHECK(t.d.Replace(sh, yctest::Doc::Range("A1:A8"), "", "0", false, true) == 2);
  CHECK(t.N("A3") == 0);
  CHECK(t.V("A3").IsNumeric());
  CHECK(t.N("A5") == 0);
  CHECK(t.V("A7").IsEmpty());
}

TEST_CASE("finder f19-1: a filter by values takes * and ? in its values as wildcards") {
  // Excel 16 (measured 2026-12-12): A* among the values shows AAPL and AMZN
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* vals[5] = {"Sym", "AAPL", "MSFT", "AMZN", "TSMC"};
  for (uint32_t r = 0; r < 5; ++r) t.d.SetInput(sh, r, 0, vals[r]);
  REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 4, 0}));
  yc::model::FilterColumn fc;
  fc.field = 0;
  fc.kind = 1;
  fc.values = {"A*", "TSMC"};
  t.d.SetFilterColumn(sh, fc);
  const auto* s = t.d.S(sh);
  CHECK_FALSE(s->rows->IsHidden(1));
  CHECK(s->rows->IsHidden(2));
  CHECK_FALSE(s->rows->IsHidden(3));
  CHECK_FALSE(s->rows->IsHidden(4));
}

TEST_CASE("finder f19-15: Text to Columns reads Taiwan's era dates") {
  // Excel 16 (measured 2026-12-12): FieldInfo Array(1, xlEMDFormat)
  yctest::Doc t;
  t.d.SetValue(t.sheet(), 0, 0, yc::core::Value::String("115/01/05"));
  t.d.SetValue(t.sheet(), 1, 0, yc::core::Value::String("99/12/31"));
  t.d.SetValue(t.sheet(), 2, 0, yc::core::Value::String("112/2/29"));
  yc::engine::TextToColumnsOptions o;
  o.tab = true;
  o.types = {10};
  t.d.TextToColumns(t.sheet(), yctest::Doc::Range("A1:A3"), 0, 0, o);
  CHECK(t.V("A1").AsDouble() == 46027);
  CHECK(t.V("A2").AsDouble() == 40543);
  CHECK(t.V("A3").IsString());
}

TEST_CASE("Remove Duplicates in a filtered table shows the row the shorter table leaves (macro_diff seed 708)") {
  // Excel 16, measured 2026-12-18: a table over A1:E6 filtered to nothing loses its second "a" and shows row 6, which
  // stayed hidden with nothing filtering it
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* col_a[] = {"h1", "b", "a", "c", "a", "d"};
  for (uint32_t r = 0; r < 6; ++r) {
    t.d.SetInput(sh, r, 0, col_a[r]);
    t.d.SetInput(sh, r, 1, r == 0 ? "h2" : std::to_string(r));
  }
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, 5, 1}, true, "TableStyleMedium2");
  REQUIRE(id);
  yc::model::FilterColumn fc;
  fc.kind = 1;
  fc.values = {"x"};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);  // (the first table's buttons are the sheet's AutoFilter)
  for (uint32_t r = 1; r <= 5; ++r) REQUIRE(t.d.S(sh)->rows->IsHidden(r));
  CHECK(t.d.RemoveDuplicates(sh, Rect{0, 0, 2, 1}, {0}, true) == 1);
  CHECK(t.d.S(sh)->tables->front().range == Rect{0, 0, 4, 1});
  for (uint32_t r = 1; r <= 4; ++r) CHECK(t.d.S(sh)->rows->IsHidden(r));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(5));
  CHECK(t.d.S(sh)->tables->front().filter.hidden.count(5) + t.d.S(sh)->autofilter->hidden.count(5) == 0);
}
