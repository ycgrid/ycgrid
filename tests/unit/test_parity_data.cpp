// SPDX-License-Identifier: Apache-2.0
// Data tab parity with Excel: sort, AutoFilter, validation, Remove Duplicates, outline,
// Advanced Filter, Data Analysis
#include <catch2/catch_test_macros.hpp>

#include "engine/rule_eval.h"
#include "io/ycg.h"
#include "test_helpers.h"

using yc::core::Rect;
using yc::core::Value;
namespace engine = yc::engine;
namespace model = yc::model;

namespace {
Rect R(const char* a1) {
  Rect r;
  yc::core::ParseRectA1(a1, &r);
  return r;
}
std::string S(yctest::Doc& t, const char* a1) { return t.V(a1).IsString() ? std::string(t.V(a1).str()) : t.T(a1); }
}  // namespace

TEST_CASE("Data parity H1: sorting a filtered list leaves the hidden rows where they are") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* names[] = {"e", "d", "c", "b", "a", "f"};
  const char* tags[] = {"x", "y", "x", "y", "x", "y"};
  t.Set("A1", "Name");
  t.Set("B1", "Tag");
  for (int i = 0; i < 6; ++i) {
    t.Set(("A" + std::to_string(i + 2)).c_str(), names[i]);
    t.Set(("B" + std::to_string(i + 2)).c_str(), tags[i]);
  }
  REQUIRE(t.d.SetAutoFilter(sh, R("A1:B7")));
  model::FilterColumn fc;
  fc.field = 1;
  fc.kind = 1;
  fc.values = {"x"};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);
  REQUIRE(t.d.S(sh)->rows->IsHidden(2));
  t.d.Sort(sh, R("A1:B7"), {engine::SortKey{0, false}}, true);
  // visible rows 2, 4, 6: a, c, e (all x); hidden rows 3, 5, 7 keep d, b, f (y)
  CHECK(S(t, "A2") == "a");
  CHECK(S(t, "A4") == "c");
  CHECK(S(t, "A6") == "e");
  CHECK(S(t, "B2") == "x");
  CHECK(S(t, "B6") == "x");
  CHECK(S(t, "A3") == "d");
  CHECK(S(t, "A5") == "b");
  CHECK(S(t, "A7") == "f");
  CHECK(S(t, "B3") == "y");
  // everything sorted when asked (visible_only = false)
  t.d.ShowAllData(sh);
  t.d.Sort(sh, R("A1:B7"), {engine::SortKey{0, false}}, true, false);
  CHECK(S(t, "A2") == "a");
  CHECK(S(t, "A7") == "f");
}

TEST_CASE("Data parity H2: Remove Duplicates in a table deletes table rows; the totals row follows") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "Name");
  t.Set("B1", "City");
  t.Set("A2", "d");
  t.Set("B2", "x");
  t.Set("A3", "d");
  t.Set("B3", "x");
  t.Set("A4", "c");
  t.Set("B4", "x");
  t.Set("A5", "a");
  t.Set("B5", "y");
  const uint32_t id = t.d.AddTable(sh, R("A1:B5"), true, "");
  REQUIRE(id);
  REQUIRE(t.d.UpdateTable(sh, id, [](model::Table& x) { x.totals = true; }));
  REQUIRE(t.d.TableById(sh, id)->range == R("A1:B6"));
  const Rect body = t.d.TableById(sh, id)->Data();
  CHECK(t.d.RemoveDuplicates(sh, body, {}, false) == 1);
  const model::Table* tb = t.d.TableById(sh, id);
  REQUIRE(tb);
  CHECK(tb->range == R("A1:B5"));
  CHECK(tb->totals);
  CHECK(S(t, "A2") == "d");
  CHECK(S(t, "A3") == "c");
  CHECK(S(t, "A4") == "a");
  CHECK(t.d.S(sh)->GetFormula(4, 1) != 0);  // the totals row's SUBTOTAL moved up to row 5
}

TEST_CASE("Data parity H4: validation formulas see the value being entered") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "5");
  model::DvRule rule;
  rule.type = model::DvType::Custom;
  rule.formula1 = "=ISNUMBER(A1)";
  rule.ranges = {R("A1")};
  std::string msg;
  CHECK_FALSE(engine::ValidateInput(t.d.wb(), sh, 0, 0, "abc", rule, &msg));
  t.Set("A1", "abc");
  CHECK(engine::ValidateInput(t.d.wb(), sh, 0, 0, "7", rule, &msg));
  // no duplicates in a column: COUNTIF sees the new value in its range
  t.Set("B1", "x");
  t.Set("B2", "y");
  model::DvRule uniq;
  uniq.type = model::DvType::Custom;
  uniq.formula1 = "=COUNTIF($B$1:$B$20,B1)=1";
  uniq.ranges = {R("B1:B20")};
  CHECK_FALSE(engine::ValidateInput(t.d.wb(), sh, 2, 1, "x", uniq, &msg));
  CHECK(engine::ValidateInput(t.d.wb(), sh, 2, 1, "z", uniq, &msg));
  CHECK(engine::ValidateInput(t.d.wb(), sh, 0, 1, "x", uniq, &msg));  // B1 itself: replacing x by x is no duplicate
  // a limit that refers to the cell itself
  model::DvRule lim;
  lim.type = model::DvType::Decimal;
  lim.op = model::CmpOp::Greater;
  lim.formula1 = "=C1-1";
  lim.ranges = {R("C1")};
  t.Set("C1", "100");
  CHECK(engine::ValidateInput(t.d.wb(), sh, 0, 2, "5", lim, &msg));  // 5 > 5-1
}

TEST_CASE("Data parity M6: text length counts characters, not bytes") {
  yctest::Doc t;
  model::DvRule rule;
  rule.type = model::DvType::TextLength;
  rule.op = model::CmpOp::LessEqual;
  rule.formula1 = "4";
  rule.ranges = {R("B1")};
  std::string msg;
  CHECK(engine::ValidateInput(t.d.wb(), t.sheet(), 0, 1, "\xE5\x8F\xB0\xE7\xA9\x8D\xE9\x9B\xBB", rule, &msg));  // three CJK characters
  CHECK_FALSE(engine::ValidateInput(t.d.wb(), t.sheet(), 0, 1, "abcde", rule, &msg));
}

TEST_CASE("Data parity H6: filter criteria read dates, thousands and percents like a cell entry") {
  using engine::MatchCriterion;
  yctest::Doc t;
  t.Set("A1", "2023/10/1");
  t.Set("A2", "2024/1/20");
  t.Set("A3", "2024/1/10");
  const Value d1 = t.V("A1"), d2 = t.V("A2"), d3 = t.V("A3");
  REQUIRE(d2.IsNumeric());
  CHECK_FALSE(MatchCriterion(">1/15/2024", d1, "10/1/2023"));
  CHECK(MatchCriterion(">1/15/2024", d2, "1/20/2024"));
  CHECK_FALSE(MatchCriterion(">1/15/2024", d3, "1/10/2024"));
  CHECK(MatchCriterion(">=2024/1/10", d3, "2024/1/10"));
  CHECK(MatchCriterion(">1,000", Value::Number(1500), "1,500"));
  CHECK_FALSE(MatchCriterion(">1,000", Value::Number(500), "500"));
  CHECK(MatchCriterion("<50%", Value::Number(0.25), "25%"));
  // text keeps its text comparison
  CHECK(MatchCriterion("=a*", Value::String("apple"), "apple"));
}

TEST_CASE("Data parity M1 / M5: other columns' criteria and rows typed below the list") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "Fruit");
  t.Set("B1", "Color");
  t.Set("A2", "Apple");
  t.Set("B2", "Red");
  t.Set("A3", "Pear");
  t.Set("B3", "Green");
  t.Set("A4", "Apple");
  t.Set("B4", "Yellow");
  REQUIRE(t.d.SetAutoFilter(sh, R("A1:B4")));
  model::FilterColumn fc;
  fc.field = 0;
  fc.kind = 1;
  fc.values = {"Apple"};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);
  const model::Sheet& s = *t.d.S(sh);
  const engine::FilterTester test(t.d.wb(), s, *s.autofilter, s.autofilter->range);
  CHECK(test.Passes(1, 1));        // Red: Apple
  CHECK_FALSE(test.Passes(2, 1));  // Green: a pear, hidden by the Fruit column
  CHECK(test.Passes(2, 0));        // ...but listed in the Fruit column's own menu
  // a row typed below the list belongs to it
  t.Set("A5", "Pear");
  t.Set("B5", "Brown");
  CHECK(engine::AutoFilterExtent(*t.d.S(sh), t.d.S(sh)->autofilter->range) == R("A1:B5"));
  t.d.ApplyAutoFilter(sh);
  CHECK(t.d.S(sh)->autofilter->range == R("A1:B5"));
  CHECK(t.d.S(sh)->rows->IsHidden(4));
}

TEST_CASE("Data parity M3: the list's sort is kept, saved and sorted again by Reapply") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "k");
  t.Set("B1", "v");
  for (int i = 0; i < 4; ++i) {
    t.Set(("A" + std::to_string(i + 2)).c_str(), std::string(1, static_cast<char>('a' + i)));
    t.Set(("B" + std::to_string(i + 2)).c_str(), std::to_string(i + 1));
  }
  REQUIRE(t.d.SetAutoFilter(sh, R("A1:B5")));
  t.d.Sort(sh, R("A2:B5"), {engine::SortKey{1, true}}, false);
  t.d.SetFilterSort(sh, {model::SortLevel{1, true}});
  CHECK(t.N("B2") == 4);
  t.Set("B4", "10");
  t.d.ApplyAutoFilter(sh, true);
  CHECK(t.N("B2") == 10);
  // saved: key 6 holds every level, key 5 the first one for older versions
  const std::string bytes = yc::io::SaveYcgToBytes(t.d.wb(), {});
  auto res = yc::io::LoadYcgFromBytes(bytes);
  REQUIRE(res.ok);
  const auto& af = *res.wb.sheets[0]->autofilter;
  REQUIRE(af.sort_levels.size() == 1);
  CHECK(af.sort_levels[0].col == 1);
  CHECK(af.sort_levels[0].desc);
}

TEST_CASE("Data parity M10: outline settings are saved; Auto Outline groups what SUM adds up") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("A2", "2");
  t.Set("A3", "3");
  t.Set("A4", "=SUM(A1:A3)");
  t.Set("C5", "4");
  t.Set("D5", "5");
  t.Set("E5", "=SUBTOTAL(9,C5:D5)");
  CHECK(t.d.AutoOutline(sh, R("A1:E5")) == 2);
  CHECK(t.d.S(sh)->rows->Level(0) == 1);
  CHECK(t.d.S(sh)->rows->Level(2) == 1);
  CHECK(t.d.S(sh)->rows->Level(3) == 0);
  CHECK(t.d.S(sh)->cols->Level(2) == 1);
  CHECK(t.d.S(sh)->cols->Level(3) == 1);
  CHECK(t.d.S(sh)->cols->Level(4) == 0);
  t.d.SetOutlineSettings(sh, false, false, true);
  const std::string bytes = yc::io::SaveYcgToBytes(t.d.wb(), {});
  auto res = yc::io::LoadYcgFromBytes(bytes);
  REQUIRE(res.ok);
  CHECK_FALSE(res.wb.sheets[0]->outline_below);
  CHECK_FALSE(res.wb.sheets[0]->outline_right);
  CHECK(res.wb.sheets[0]->outline_styles);
  // a file without the key: the defaults
  yctest::Doc u;
  auto res2 = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(u.d.wb(), {}));
  REQUIRE(res2.ok);
  CHECK(res2.wb.sheets[0]->outline_below);
  CHECK(res2.wb.sheets[0]->outline_right);
}

TEST_CASE("Data parity L10: Remove Duplicates judges the value shown") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1,000");  // shown 1,000
  t.Set("A2", "1000");   // shown 1000: unique
  t.Set("A3", "abc");
  t.Set("A4", "ABC");    // the same text (case-insensitive)
  CHECK(t.d.RemoveDuplicates(sh, R("A1:A4"), {}, false) == 1);
  CHECK(t.N("A1") == 1000);
  CHECK(t.N("A2") == 1000);
  CHECK(S(t, "A3") == "abc");
  CHECK(t.V("A4").IsEmpty());
}

TEST_CASE("Data parity L9: Advanced Filter's copy keeps the cells' formats") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "Date");
  t.Set("A2", "2024/1/15");
  t.Set("A3", "2024/2/20");
  std::string err;
  REQUIRE(t.d.AdvancedFilter(sh, R("A1:A3"), 0, Rect{}, true, sh, R("G1"), false, &err));
  CHECK(t.T("G2") == t.T("A2"));
  CHECK(t.T("G3") == t.T("A3"));
}

TEST_CASE("Data parity M9: a Data Analysis dry run says where the results go and writes nothing") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int i = 1; i <= 10; ++i) t.Set(("A" + std::to_string(i)).c_str(), std::to_string(i));
  t.Set("E1", "keep");
  engine::Document::AnalysisRequest req;
  req.p.tool = engine::analysis::Tool::Descriptive;
  req.p.summary = true;
  req.in_sheet = sh;
  req.in = R("A1:A10");
  req.has_in = true;
  req.out_sheet = sh;
  req.out_r = 0;
  req.out_c = 4;
  req.dry_run = true;
  uint32_t os = 0;
  Rect orect{};
  std::string err;
  REQUIRE(t.d.RunAnalysis(req, &os, &orect, &err));
  CHECK(os == sh);
  CHECK(orect.r0 == 0);
  CHECK(orect.c0 == 4);
  CHECK(orect.r1 > 0);
  CHECK(S(t, "E1") == "keep");
}

TEST_CASE("Data parity M4: every table has its own AutoFilter") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* a[] = {"k", "x", "y", "x", "y"};
  const char* b[] = {"n", "1", "2", "3", "4"};
  for (int i = 0; i < 5; ++i) {
    t.Set(("A" + std::to_string(i + 1)).c_str(), a[i]);
    t.Set(("B" + std::to_string(i + 1)).c_str(), b[i]);
    t.Set(("D" + std::to_string(i + 1)).c_str(), i ? std::to_string(10 * i) : std::string("v"));
    t.Set(("E" + std::to_string(i + 1)).c_str(), i ? std::string(1, static_cast<char>('a' + i)) : std::string("w"));
  }
  const uint32_t t1 = t.d.AddTable(sh, R("A1:B5"), true, "");
  const uint32_t t2 = t.d.AddTable(sh, R("D1:E5"), true, "");
  REQUIRE(t1);
  REQUIRE(t2);
  const model::Sheet* s = t.d.S(sh);
  CHECK(engine::TableOwnsSheetFilter(*s, *t.d.TableById(sh, t1)));
  CHECK(engine::TableHasOwnFilter(*s, *t.d.TableById(sh, t2)));  // the second table has buttons of its own
  // the first table on A = x (hides rows 3 and 5), the second on D > 25 (hides rows 2 and 3)
  model::FilterColumn f1;
  f1.field = 0;
  f1.kind = 1;
  f1.values = {"x"};
  f1.blanks = false;
  t.d.SetFilterColumn(sh, f1);
  model::FilterColumn f2;
  f2.field = 0;
  f2.kind = 2;
  f2.crit1 = ">25";
  t.d.SetTableFilterColumn(sh, t2, f2);
  s = t.d.S(sh);
  CHECK_FALSE(s->rows->IsHidden(3));  // row 4: x and 30
  CHECK(s->rows->IsHidden(1));        // row 2: x but 10
  CHECK(s->rows->IsHidden(2));        // row 3: y and 20
  CHECK(s->rows->IsHidden(4));        // row 5: y
  // clearing the sheet's filter keeps the table's
  t.d.ShowAllData(sh);
  s = t.d.S(sh);
  CHECK(s->rows->IsHidden(1));
  CHECK_FALSE(s->rows->IsHidden(4));
  // saved with the table (its record's 7th element)
  auto res = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(res.ok);
  const model::Table* lt = nullptr;
  for (const auto& x : *res.wb.sheets[0]->tables) {
    if (x.id == t2) lt = &x;
  }
  REQUIRE(lt);
  REQUIRE(lt->filter.columns.size() == 1);
  CHECK(lt->filter.columns[0].crit1 == ">25");
  CHECK(lt->filter.hidden.count(1));
  // clearing the table's filter shows its rows
  t.d.ClearTableFilter(sh, t2);
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(1));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(2));
}

TEST_CASE("Data parity: a case-sensitive sort weighs case before hyphens and apostrophes (measured in Excel 16)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* in[] = {"AB", "a'b", "Ab", "a-b", "ab-", "cant", "can't", "B", "b"};
  for (int i = 0; i < 9; ++i) t.Set(("A" + std::to_string(i + 1)).c_str(), in[i]);
  t.d.Sort(sh, R("A1:A9"), {engine::SortKey{0, false}}, false, true, true);
  // Excel 16, Case sensitive (measured): ab-, a'b and a-b (lowercase) before Ab before AB; cant before can't
  const char* want[] = {"ab-", "a'b", "a-b", "Ab", "AB", "b", "B", "cant", "can't"};
  for (int i = 0; i < 9; ++i) {
    INFO(i);
    CHECK(S(t, ("A" + std::to_string(i + 1)).c_str()) == want[i]);
  }
  t.d.Sort(sh, R("A1:A9"), {engine::SortKey{0, true}}, false, true, true);
  for (int i = 0; i < 9; ++i) {
    INFO(i);
    CHECK(S(t, ("A" + std::to_string(9 - i)).c_str()) == want[i]);
  }
}

TEST_CASE("Data parity: deleting every data row of a table keeps one, emptied (measured in Excel 16)") {
  // A: outside, B:C a table (header row 3, data rows 4:5), D formulas outside, rows 6:8 other data
  auto fill = [](yctest::Doc& t) {
    const char* rows[][4] = {{"x1", "top", "", "y1"}, {"x2", "", "", "y2"}, {"x3", "Qty", "Px", "y3"}, {"x4", "1", "10", "=B4*2"},
                             {"x5", "2", "20", "=B5*2"}, {"x6", "o6", "p6", "y6"}, {"x7", "o7", "p7", "y7"}, {"x8", "o8", "p8", "y8"}};
    for (int r = 0; r < 8; ++r) {
      for (int c = 0; c < 4; ++c) {
        if (*rows[r][c]) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), rows[r][c]);
      }
    }
    std::string err;
    REQUIRE(t.d.AddTable(t.sheet(), R("B3:C5"), true, "TableStyleMedium2", &err));
  };
  auto row = [](yctest::Doc& t, int r) {
    std::string out;
    for (int c = 0; c < 4; ++c) out += (c ? "|" : "") + t.F((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str());
    return out;
  };
  {  // Rows("4:5").Delete: row 4 stays, its table cells emptied; the formula beside it keeps its cell
    yctest::Doc t;
    fill(t);
    t.d.DeleteRows(t.sheet(), 3, 2);
    CHECK(row(t, 4) == "x4|||=B4*2");
    CHECK(row(t, 5) == "x6|o6|p6|y6");
    REQUIRE(t.d.S(t.sheet())->tables->size() == 1);
    CHECK(t.d.S(t.sheet())->tables->front().range == R("B3:C4"));
  }
  {  // Rows("4:7").Delete: row 4 stays, rows 5:7 go
    yctest::Doc t;
    fill(t);
    t.d.DeleteRows(t.sheet(), 3, 4);
    CHECK(row(t, 4) == "x4|||=B4*2");
    CHECK(row(t, 5) == "x8|o8|p8|y8");
    CHECK(t.d.S(t.sheet())->tables->front().range == R("B3:C4"));
  }
  {  // Range("B4:C5").Delete xlShiftUp: B4:C4 emptied, B5:C5 deleted and the cells below move up
    yctest::Doc t;
    fill(t);
    t.d.DeleteCells(t.sheet(), R("B4:C5"), true);
    CHECK(row(t, 4) == "x4|||=B4*2");
    CHECK(row(t, 5) == "x5|o6|p6|=#REF!*2");
    CHECK(t.d.S(t.sheet())->tables->front().range == R("B3:C4"));
  }
  {  // the whole table, header too: it goes
    yctest::Doc t;
    fill(t);
    t.d.DeleteRows(t.sheet(), 2, 3);
    CHECK(t.d.S(t.sheet())->tables->empty());
    CHECK(row(t, 3) == "x6|o6|p6|y6");
  }
}

TEST_CASE("Data parity: Remove Duplicates takes TRUE and the text true as one, 1 and the text 1 as two (measured)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* in[] = {"TRUE", "'TRUE", "FALSE", "'false", "1", "'1", "#N/A", "'#N/A", "x"};
  for (int i = 0; i < 9; ++i) t.Set(("A" + std::to_string(i + 1)).c_str(), in[i]);
  CHECK(t.d.RemoveDuplicates(sh, R("A1:A9"), {0}, false) == 2);
  // Excel 16: TRUE, FALSE, 1, 1 (text), #N/A, #N/A (text), x
  CHECK(t.V("A1").IsBool());
  CHECK(t.V("A2").IsBool());
  CHECK(t.V("A3").IsNumber());
  CHECK(t.V("A4").IsString());
  CHECK(t.V("A5").IsError());
  CHECK(t.V("A6").IsString());
  CHECK(S(t, "A7") == "x");
  CHECK(t.V("A8").IsEmpty());
}

TEST_CASE("AutoFilter custom criteria as Excel 16 applies them (measured: 20 kinds of cells, 29 criteria)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* cells[] = {"5", "'5", "05", "15", "1,000", "abc", "TRUE", "=NA()", "", "a5", "2024/1/5", "=\"\"", "5.5", "-5", "1000", "\"5\"", "x", "'TRUE", "50%", "0.5"};
  t.Set("A1", "Head");
  for (int i = 0; i < 20; ++i) {
    if (*cells[i]) t.Set(("A" + std::to_string(i + 2)).c_str(), cells[i]);
  }
  // each criterion and the rows Excel left shown (1) and hid (0), A2 first
  const std::pair<const char*, const char*> cases[] = {
      {"=5", "11100000000000000000"},
      {"<>5", "01011111111111111111"},
      {"=05", "00000000000000000000"},
      {"5", "11100000000000000000"},
      {"=1,000", "00001000000000000000"},
      {"=1000", "00000000000000100000"},
      {"<>1000", "11110111111111011111"},
      {">=5", "10111000001010100000"},
      {"<5", "00000000000001000011"},
      {">a", "00000100010000001100"},
      {"<a", "01000000000100010000"},
      {"=TRUE", "00000010000000000100"},
      {"<>TRUE", "11111101111111111111"},
      {"=#N/A", "00000001000000000000"},
      {"<>abc", "11111011111111111111"},
      {"=abc", "00000100000000000000"},
      {"*", "01000100010100011100"},
      {"<>*", "10111011101011100011"},
      {"=*5*", "01000000010000010000"},
      {"<>*5*", "10111111101111101111"},
      {"=0.5", "00000000000000000001"},
      {"=50%", "00000000000000000010"},
      {">=2024/1/1", "00000000001000000000"},
      {"=2024/1/5", "00000000001000000000"},
      {"=1/5/2024", "00000000000000000000"},
      {"=5*", "01000000000000000000"},
      {"?", "01000000000000001000"},
      {"=", "00000000100100000000"},
      {"<>", "11111111011011111111"},
  };
  REQUIRE(t.d.SetAutoFilter(sh, R("A1:A21")));
  for (const auto& k : cases) {
    INFO(k.first);
    model::FilterColumn fc;
    fc.field = 0;
    fc.kind = 2;
    fc.crit1 = k.first;
    t.d.SetFilterColumn(sh, fc);
    std::string shown;
    for (uint32_t r = 1; r <= 20; ++r) shown += t.d.S(sh)->rows->IsHidden(r) ? '0' : '1';
    CHECK(shown == k.second);
  }
}

TEST_CASE("An AutoFilter set outside a table whose buttons use the sheet's keeps the table's criteria, as in Excel") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* a[] = {"k", "x", "y", "x"};
  for (int i = 0; i < 4; ++i) {
    t.Set(("A" + std::to_string(i + 1)).c_str(), a[i]);
    t.Set(("D" + std::to_string(i + 6)).c_str(), i ? std::to_string(i) : std::string("v"));
  }
  const uint32_t t1 = t.d.AddTable(sh, R("A1:A4"), true, "");
  REQUIRE(t1);
  REQUIRE(engine::TableOwnsSheetFilter(*t.d.S(sh), *t.d.TableById(sh, t1)));
  model::FilterColumn f1;
  f1.field = 0;
  f1.kind = 1;
  f1.values = {"x"};
  t.d.SetFilterColumn(sh, f1);
  REQUIRE(t.d.S(sh)->rows->IsHidden(2));  // row 3: y
  // Ctrl+Shift+L on D6:D9: the list gets the sheet's AutoFilter, the table keeps its buttons and its filter
  REQUIRE(t.d.SetAutoFilter(sh, R("D6:D9")));
  const model::Sheet* s = t.d.S(sh);
  CHECK(s->autofilter->on);
  CHECK(s->autofilter->range == R("D6:D9"));
  const model::Table* tb = t.d.TableById(sh, t1);
  REQUIRE(tb);
  CHECK(engine::TableHasOwnFilter(*s, *tb));
  REQUIRE(tb->filter.columns.size() == 1);
  CHECK(s->rows->IsHidden(2));
  // the table's filter still clears by itself
  t.d.ClearTableFilter(sh, t1);
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(2));
  CHECK(t.d.S(sh)->autofilter->on);
}

TEST_CASE("One copied cell pasted over a filtered list fills the rows it shows; a block fills every row (Excel 16, measured)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* k[] = {"k", "a", "b", "a", "b"};
  for (int i = 0; i < 5; ++i) {
    t.Set(("A" + std::to_string(i + 1)).c_str(), k[i]);
    t.Set(("B" + std::to_string(i + 1)).c_str(), i ? std::to_string(i) : std::string("v"));
  }
  t.Set("D1", "z");
  t.Set("D2", "q");
  REQUIRE(t.d.SetAutoFilter(sh, R("A1:B5")));
  model::FilterColumn f;
  f.field = 0;
  f.kind = 1;
  f.values = {"a"};
  t.d.SetFilterColumn(sh, f);
  REQUIRE(t.d.S(sh)->rows->IsHidden(2));
  auto col_b = [&] { return t.T("B2") + t.T("B3") + t.T("B4") + t.T("B5"); };
  // one cell over B2:B5 (Ctrl+V, Worksheet.Paste, Copy Destination): B2 and B4 only
  t.d.PasteRepeated(sh, 1, 1, 4, 1, t.d.Copy(sh, R("D1")));
  CHECK(col_b() == "z2z4");
  // two cells over B2:B5: every row, hidden or not
  for (int i = 2; i <= 5; ++i) t.Set(("B" + std::to_string(i)).c_str(), std::to_string(i - 1));
  t.d.PasteRepeated(sh, 1, 1, 2, 1, t.d.Copy(sh, R("D1:D2")));
  CHECK(col_b() == "zqzq");
  // without a filter one cell fills every row
  t.d.ClearAutoFilter(sh);
  t.d.PasteRepeated(sh, 1, 1, 4, 1, t.d.Copy(sh, R("D2")));
  CHECK(col_b() == "qqqq");
}

TEST_CASE("A table's own filter: clearing and Fill Down leave the rows it hides, as the sheet's AutoFilter does") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  // the first table (J1:K3) owns the sheet's AutoFilter buttons; the second (A1:C6) filters with its own
  t.Set("J1", "p");
  t.Set("K1", "q");
  t.Set("J2", "1");
  t.Set("K2", "2");
  REQUIRE(t.d.AddTable(sh, Rect{0, 9, 1, 10}, true, "TableStyleMedium2"));
  const char* rows[][3] = {{"k", "v", "n"}, {"a", "1", "x"}, {"b", "2", "y"}, {"a", "3", "z"}, {"b", "4", "w"}};
  for (int r = 0; r < 5; ++r) {
    for (int c = 0; c < 3; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), rows[r][c]);
  }
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, 4, 2}, true, "TableStyleMedium2");
  REQUIRE(id);
  yc::model::FilterColumn f;
  f.field = 0;
  f.kind = 1;
  f.values = {"a"};
  f.blanks = false;
  t.d.SetTableFilterColumn(sh, id, f);
  REQUIRE(t.d.S(sh)->rows->IsHidden(2));
  const auto runs = yc::engine::FilterShownRuns(*t.d.S(sh), {Rect{1, 2, 4, 2}});  // C2:C5 shows C2 and C4
  REQUIRE(runs.size() == 2);
  CHECK(runs[0] == Rect{1, 2, 1, 2});
  CHECK(runs[1] == Rect{3, 2, 3, 2});
  t.Set("C2", "top");
  CHECK(t.d.FillDownShown(sh, Rect{1, 2, 4, 2}));
  CHECK(t.T("C3") == "y");  // hidden: kept
  CHECK(t.T("C4") == "top");
  CHECK(t.T("C5") == "w");
  // one row shown (C4 of C3:C5): it takes the row above, hidden or not, as Fill Down over one row does (Excel 16,
  // measured 2026-11-28 over 25 ranges)
  t.Set("C3", "hidden first");
  CHECK(t.d.FillDownShown(sh, Rect{2, 2, 4, 2}));
  CHECK(t.T("C4") == "hidden first");
}

TEST_CASE("Fill Right over a filtered list leaves the rows it hides, as Excel's Ctrl+R") {
  // Excel 16 (measured 2026-11-29 by keys): A1:E6 holds r*10+c, the filter hides row 2 (B2 = 22); Ctrl+R over
  // B2:C3 fills C3 only, over C2:C9 copies B into C on the shown rows, over B2:D4 fills C3:D4; row 2 keeps its cells
  auto run = [](const char* sel, const char* want_row2, const char* want_row3) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (int r = 1; r <= 6; ++r) {
      for (int c = 0; c < 5; ++c) {
        t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), std::to_string(r * 10 + c + 1));
      }
    }
    REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 5, 4}));
    yc::model::FilterColumn fc;
    fc.field = 1;
    fc.kind = 1;
    fc.values = {"12", "32", "42", "52", "62"};
    fc.blanks = false;
    t.d.SetFilterColumn(sh, fc);
    REQUIRE(t.d.S(sh)->rows->IsHidden(1));
    CHECK(t.d.FillRightShown(sh, yctest::Doc::Range(sel)));
    std::string row2, row3;
    for (int c = 0; c < 5; ++c) {
      row2 += t.T((std::string(1, static_cast<char>('A' + c)) + "2").c_str()) + ",";
      row3 += t.T((std::string(1, static_cast<char>('A' + c)) + "3").c_str()) + ",";
    }
    CHECK(row2 == want_row2);
    CHECK(row3 == want_row3);
  };
  run("B2:C3", "21,22,23,24,25,", "31,32,32,34,35,");
  run("C2:C9", "21,22,23,24,25,", "31,32,32,34,35,");
  run("B2:D4", "21,22,23,24,25,", "31,32,32,32,35,");
  // no row hidden: the plain Fill Right's work
  yctest::Doc t;
  t.Set("A1", "1");
  CHECK_FALSE(t.d.FillRightShown(t.sheet(), yctest::Doc::Range("A1:B1")));
}

TEST_CASE("Ctrl+D and Ctrl+R over merged cells repeat the block they make, or fill nothing, or refuse, as Excel's") {
  // Excel 16 (measured by keys 2026-11-29): A1:E6 holds r*10+c, B3:C4 merged (32 kept); the selection as the grid
  // keeps it, grown over the merged cells
  auto doc = [](yctest::Doc& t, std::initializer_list<const char*> merges) {
    const uint32_t sh = t.sheet();
    for (int r = 1; r <= 6; ++r) {
      for (int c = 0; c < 5; ++c) {
        t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), std::to_string(r * 10 + c + 1));
      }
    }
    for (const char* m : merges) t.d.Merge(sh, yctest::Doc::Range(m));
    return sh;
  };
  auto R = yctest::Doc::Range;
  {  // B4:C6 (grown to B3:C6): the merged block B3:C4 goes into B5:C6, merged there
    yctest::Doc t;
    const uint32_t sh = doc(t, {"B3:C4"});
    CHECK(t.d.FillKeysOverMerges(sh, R("B3:C6"), 0));
    CHECK(t.T("B5") == "32");
    CHECK(t.T("C5") == "");
    CHECK(t.T("B6") == "");
    CHECK(t.d.S(sh)->merges->size() == 2);
  }
  {  // C3:E3 (grown to B3:E4), Ctrl+R: B3:C4 into D3:E4
    yctest::Doc t;
    const uint32_t sh = doc(t, {"B3:C4"});
    CHECK(t.d.FillKeysOverMerges(sh, R("B3:E4"), 1));
    CHECK(t.T("D3") == "32");
    CHECK(t.T("E3") == "");
    CHECK(t.T("E4") == "");
  }
  {  // the block is the whole selection: nothing, and no refusal (Ctrl+R over B2:C4, Ctrl+D over B3:E4, the merge alone)
    yctest::Doc t;
    const uint32_t sh = doc(t, {"B3:C4"});
    const uint64_t blocks = t.d.protect_blocks();
    CHECK(t.d.FillKeysOverMerges(sh, R("B2:C4"), 1));
    CHECK(t.d.FillKeysOverMerges(sh, R("B3:E4"), 0));
    CHECK(t.d.FillKeysOverMerges(sh, R("B3:C4"), 0));
    CHECK(t.d.protect_blocks() == blocks);
    CHECK(t.T("B2") == "22");
    CHECK(t.T("E3") == "35");
  }
  {  // refused: B3:C5 (two rows into one), B2:C9 and B2:D4 (single cells into merged and unmerged ones), B2:D4 across
    yctest::Doc t;
    const uint32_t sh = doc(t, {"B3:C4"});
    for (const char* sel : {"B3:C5", "B2:C9", "B2:D4"}) {
      const uint64_t blocks = t.d.protect_blocks();
      CHECK(t.d.FillKeysOverMerges(sh, R(sel), 0));
      CHECK(t.d.protect_blocks() == blocks + 1);
      CHECK(t.d.block_merge_size());
    }
    CHECK(t.d.FillKeysOverMerges(sh, R("B2:D4"), 1));
    CHECK(t.d.block_merge_size());
    CHECK(t.T("B5") == "52");
    CHECK(t.T("D2") == "24");
  }
  {  // B3:C4 and B5:C6 merged: B3:C6 fills the second from the first; B3:C8 (merged and unmerged below) and B3:D6 refuse
    yctest::Doc t;
    const uint32_t sh = doc(t, {"B3:C4", "B5:C6"});
    const uint64_t blocks = t.d.protect_blocks();
    CHECK(t.d.FillKeysOverMerges(sh, R("B3:C8"), 0));
    CHECK(t.d.FillKeysOverMerges(sh, R("B3:D6"), 0));
    CHECK(t.d.protect_blocks() == blocks + 2);
    CHECK(t.d.FillKeysOverMerges(sh, R("B3:C6"), 0));
    CHECK(t.T("B5") == "32");
    // B2:C6: one row of single cells over merged cells of one size covering the rest: the plain fill (it unmerges)
    CHECK_FALSE(t.d.FillKeysOverMerges(sh, R("B2:C6"), 0));
  }
  {  // no merged cell in the selection: the plain fill
    yctest::Doc t;
    const uint32_t sh = doc(t, {"B3:C4"});
    CHECK_FALSE(t.d.FillKeysOverMerges(sh, R("A1:A6"), 0));
  }
}

TEST_CASE("Rows inserted at a table's first data row take its calculated column, as Excel's") {
  // Excel 16 (measured 2026-11-29 through Range("2:3").Insert, A1:E6 a table with =B2*C2 down D): D2 and D3 get
  // =B2*C2 and =B3*C3; they were left empty, while rows inserted further down took it
  auto table = [](yctest::Doc& t, bool other_in_d3) {
    const uint32_t sh = t.sheet();
    const char* head[] = {"Name", "Qty", "Price", "Total", "When"};
    for (int c = 0; c < 5; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + "1").c_str(), head[c]);
    for (int r = 2; r <= 6; ++r) {
      const std::string n = std::to_string(r);
      t.Set(("B" + n).c_str(), std::to_string(r * 10));
      t.Set(("C" + n).c_str(), "2");
      t.Set(("D" + n).c_str(), other_in_d3 && r == 3 ? "=B3+C3" : "=B" + n + "*C" + n);
    }
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A1:E6"), true, "TableStyleMedium2"));
    return sh;
  };
  {
    yctest::Doc t;
    const uint32_t sh = table(t, false);
    t.d.InsertRows(sh, 1, 2);
    CHECK(t.F("D2") == "=B2*C2");
    CHECK(t.F("D3") == "=B3*C3");
    CHECK(t.F("D4") == "=B4*C4");
    CHECK(t.d.S(sh)->tables->front().range == yctest::Doc::Range("A1:E8"));
  }
  {  // Ctrl+Shift+= on the table's first data row (a table row inserted above it) alike
    yctest::Doc t;
    const uint32_t sh = table(t, false);
    REQUIRE(t.d.TableInsertRow(sh, t.d.S(sh)->tables->front().id, 0));
    CHECK(t.F("D2") == "=B2*C2");
    CHECK(t.F("D3") == "=B3*C3");
  }
  {  // the first two data rows hold different formulas: no calculated column to continue
    yctest::Doc t;
    const uint32_t sh = table(t, true);
    t.d.InsertRows(sh, 1, 1);
    CHECK(t.F("D2").empty());
  }
}

TEST_CASE("The unlocked parts of a selection on a protected sheet, for Ctrl+Enter") {
  // Excel 16 (measured by keys 2026-11-29): B2:C4 unlocked, 7 with Ctrl+Enter over B2:D4 fills B2:C4 and says the
  // sheet is protected; over C2:C5 it fills C2:C4
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto R = yctest::Doc::Range;
  t.d.ModifyStyle(sh, R("B2:C4"), [](yc::model::Style& s) { s.locked = false; });
  // not protected: the areas as they are
  CHECK(t.d.UnlockedParts(sh, {R("B2:D4")}) == std::vector<yc::core::Rect>{R("B2:D4")});
  REQUIRE(t.d.ProtectSheet(sh, yc::model::SheetProtection{}, ""));
  const uint32_t blocks = t.d.protect_blocks();
  CHECK(t.d.UnlockedParts(sh, {R("B2:C4")}) == std::vector<yc::core::Rect>{R("B2:C4")});
  CHECK(t.d.protect_blocks() == blocks);
  CHECK(t.d.UnlockedParts(sh, {R("B2:D4")}) == std::vector<yc::core::Rect>{R("B2:C4")});
  CHECK(t.d.protect_blocks() == blocks + 1);
  CHECK(t.d.UnlockedParts(sh, {R("C2:C5"), R("A3:E3")}) == std::vector<yc::core::Rect>{R("C2:C4"), R("B3:C3")});
  CHECK(t.d.UnlockedParts(sh, {R("D5:E6")}).empty());
}

TEST_CASE("Ctrl+Enter over a table's column and the rows under it grows the table, as Excel's") {
  // Excel 16 (measured by keys 2026-11-29): 7 with Ctrl+Enter over C2:C9 beside a table in A1:E6 makes it A1:E9, its
  // calculated column =B2*2 filled down to row 9; the table stayed A1:E6
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 6; ++r) {
    for (int c = 0; c < 5; ++c) {
      t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(),
            r == 1 ? std::string("h") + std::to_string(c + 1) : std::to_string(r * 10 + c + 1));
    }
  }
  REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A1:E6"), true, "TableStyleMedium2"));
  t.d.defer_table_growth = true;
  t.d.Begin("Enter");
  t.d.SetInput(sh, 1, 2, "7");
  t.d.FillFrom(sh, 1, 2, {yctest::Doc::Range("C2:C9")});
  t.d.Commit();
  t.d.GrowDeferredTables();
  REQUIRE(t.d.S(sh)->tables->size() == 1);
  CHECK(t.d.S(sh)->tables->front().range == yctest::Doc::Range("A1:E9"));
  CHECK(t.T("C9") == "7");
}

TEST_CASE("Fill Right copying a column part inside a table and part outside it is refused, as Excel's") {
  // Excel 16 (measured 2026-11-29 by Ctrl+R, a table in A1:E6): C2:C9 copies B2:B9 and A5:B7 copies A5:A7, both
  // refused with "...fill data in a way that tables don't support"; E2:F4 copies E2:E4, inside it, and fills
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 6; ++r) {
    for (int c = 0; c < 5; ++c) {
      t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(),
            r == 1 ? std::string("h") + std::to_string(c + 1) : std::to_string(r * 10 + c + 1));
    }
  }
  REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A1:E6"), true, "TableStyleMedium2"));
  const uint64_t blocks = t.d.protect_blocks();
  t.d.FillRight(sh, yctest::Doc::Range("B2:C9"), false);
  CHECK(t.d.block_table_fill());
  t.d.FillRight(sh, yctest::Doc::Range("A5:B7"));
  CHECK(t.d.protect_blocks() == blocks + 2);
  CHECK(t.T("C2") == "23");
  CHECK(t.T("B5") == "52");
  t.d.FillRight(sh, yctest::Doc::Range("E2:F4"));
  CHECK(t.d.protect_blocks() == blocks + 2);
  CHECK(t.T("F3") == "35");
}

TEST_CASE("Fill Up over rows that hold a whole array entered with Ctrl+Shift+Enter writes over it") {
  // Excel 16 (measured 2026-11-28): FillUp over rows 2:6 through {=B2:B4*2} in G2:G4 copies row 6 over all of it;
  // each line met part of the array and was refused, the lines past it filled before the call raised
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 2; r <= 6; ++r) t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r * 10).c_str());
  std::string err;
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("G2:G4"), "B2:B4*2", &err));
  t.d.Begin("fill");
  t.d.FillEdge(sh, Rect{1, 0, 5, yc::core::kMaxCols - 1}, 2);
  t.d.Commit();
  t.d.Recalc();
  for (int r = 2; r <= 5; ++r) {
    INFO(r);
    CHECK(t.N(("B" + std::to_string(r)).c_str()) == 60);
    CHECK(t.d.GetFormulaA1(sh, static_cast<uint32_t>(r - 1), 6).empty());
    CHECK(t.T(("G" + std::to_string(r)).c_str()).empty());
  }
  // a fill down from the array's first row cuts it: refused, nothing written
  t.d.Undo();
  t.d.Recalc();
  t.d.Begin("fill");
  t.d.FillEdge(sh, Rect{1, 0, 5, yc::core::kMaxCols - 1}, 0);
  t.d.Commit();
  CHECK(t.N("B5") == 50);
  CHECK(t.d.GetFormulaA1(sh, 1, 6) == "=B2:B4*2");
}

TEST_CASE("Cells inserted or deleted with a shift take their notes, hyperlinks and fonts inside the text along") {
  // they followed whole rows and columns only: a note stayed at B3 when B2:C3 was deleted up (Excel 16 takes it with
  // the cells and moves those below up, measured 2026-11-29 by scripts/excel_diff.py's rules state)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto note_at = [&](uint32_t r, uint32_t c) { return t.d.S(sh)->notes->count((uint64_t{r} << 16) | c) > 0; };
  auto link_at = [&](uint32_t r, uint32_t c) { return t.d.S(sh)->links->count((uint64_t{r} << 16) | c) > 0; };
  auto rich_at = [&](uint32_t r, uint32_t c) { return t.d.S(sh)->rich->count((uint64_t{r} << 16) | c) > 0; };
  t.Set("B3", "x");
  t.d.SetNote(sh, 2, 1, "a", "in the deleted cells");  // B3
  t.d.SetNote(sh, 4, 1, "a", "below them");            // B5
  t.d.SetNote(sh, 4, 4, "a", "beside the band");       // E5
  model::Hyperlink link;
  link.address = "https://example.com/";
  t.d.SetHyperlink(sh, 5, 2, link);  // C6
  t.Set("B7", "ab");
  model::RichText rt;
  rt.text = "ab";
  rt.runs.push_back(model::RichRun{});
  rt.runs.push_back(model::RichRun{});
  rt.runs.back().start = 1;
  rt.runs.back().bold = 1;
  t.d.SetRichText(sh, 6, 1, rt);  // B7
  REQUIRE(note_at(2, 1));
  REQUIRE(rich_at(6, 1));
  t.d.Begin("delete");
  t.d.DeleteCells(sh, Rect{1, 1, 2, 2}, true);  // B2:C3 up
  t.d.Commit();
  // B3's note went with the deleted cells, B5's moved up to B3, E5's (outside B:C) stayed
  CHECK(t.d.S(sh)->notes->size() == 2);
  REQUIRE(note_at(2, 1));
  CHECK(t.d.S(sh)->notes->at((uint64_t{2} << 16) | 1).text == "below them");
  CHECK_FALSE(note_at(4, 1));
  CHECK(note_at(4, 4));
  CHECK(link_at(3, 2));  // C6 -> C4
  CHECK_FALSE(link_at(5, 2));
  CHECK(rich_at(4, 1));  // B7 -> B5
  CHECK_FALSE(rich_at(6, 1));
  REQUIRE(t.d.Undo());
  CHECK(note_at(2, 1));
  CHECK(note_at(4, 1));
  CHECK(link_at(5, 2));
  CHECK(rich_at(6, 1));
  t.d.Begin("insert");
  REQUIRE(t.d.InsertCells(sh, Rect{0, 1, 0, 2}, true));  // B1:C1 down
  t.d.Commit();
  CHECK(note_at(3, 1));  // B3 -> B4
  CHECK(note_at(5, 1));  // B5 -> B6
  CHECK(note_at(4, 4));  // E5 stays
  CHECK(link_at(6, 2));  // C6 -> C7
  CHECK(rich_at(7, 1));  // B7 -> B8
}

TEST_CASE("An area of the print area deleted with its cells takes the whole print area, as Excel's Print_Area name") {
  // measured 2026-11-29: B3:B5,D1:D2 has no print area after rows 3:5, column B or B2:B6 shifted up are deleted;
  // B4 deleted up leaves B3:B4,D1:D2; YCGrid dropped the deleted area alone and kept D1:D2
  for (int op = 0; op < 4; ++op) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.UpdatePageSetup(sh, [](model::PageSetup& ps) {
      ps.has_area = true;
      ps.area = Rect{2, 1, 4, 1};
      ps.more_areas = {Rect{0, 3, 1, 3}};
    });
    if (op == 0) t.d.DeleteRows(sh, 2, 3);
    if (op == 1) t.d.DeleteCols(sh, 1, 1);
    if (op == 2) t.d.DeleteCells(sh, Rect{1, 1, 5, 1}, true);
    if (op == 3) t.d.DeleteCells(sh, Rect{3, 1, 3, 1}, true);
    const auto& ps = *t.d.S(sh)->page_setup;
    INFO(op);
    if (op < 3) {
      CHECK_FALSE(ps.has_area);
      CHECK(ps.more_areas.empty());
    } else {
      REQUIRE(ps.has_area);
      CHECK(ps.area == Rect{2, 1, 3, 1});
      REQUIRE(ps.more_areas.size() == 1);
      CHECK(ps.more_areas[0] == Rect{0, 3, 1, 3});
    }
  }
}

namespace {
// which of A1:F8 hold validation (V), a conditional format (F) and a note (N): what excel_diff's rules state reads
std::string RuleMarks(const engine::Document& d, uint32_t sh) {
  const model::Sheet& s = *d.S(sh);
  std::string out;
  for (uint32_t r = 0; r < 8; ++r) {
    for (uint32_t c = 0; c < 6; ++c) {
      std::string m;
      for (const auto& v : *s.validations)
        if (std::any_of(v.ranges.begin(), v.ranges.end(), [&](const Rect& x) { return x.Contains(r, c); })) m += "V";
      for (const auto& f : *s.cond_formats)
        if (std::any_of(f.ranges.begin(), f.ranges.end(), [&](const Rect& x) { return x.Contains(r, c); })) m += "F";
      if (s.notes->count((uint64_t{r} << 16) | c)) m += "N";
      if (!m.empty()) out += yc::core::CellA1(r, c) + "=" + m + " ";
    }
  }
  return out;
}

// excel_diff's list A1:E6 with validation on B2:B6, a rule on C2:C6 and a note on B3
uint32_t RulesState(yctest::Doc& t) {
  const uint32_t sh = t.sheet();
  const char* names[] = {"AAPL", "MSFT", "TSMC", "NVDA", "AMZN"};
  t.Set("A1", "Name");
  t.Set("B1", "Qty");
  t.Set("C1", "Price");
  for (uint32_t i = 0; i < 5; ++i) {
    t.d.SetInput(sh, i + 1, 0, names[i]);
    t.d.SetInput(sh, i + 1, 1, std::to_string((i + 1) * 10));
    t.d.SetInput(sh, i + 1, 2, std::to_string(i + 1));
  }
  model::DvRule dv;
  dv.type = model::DvType::List;
  dv.formula1 = "10,20,30,40,50";
  t.d.SetValidation(sh, Rect{1, 1, 5, 1}, dv);
  model::CfRule cf;
  cf.ranges = {Rect{1, 2, 5, 2}};
  cf.formula1 = "2";
  t.d.AddCondFormat(sh, cf);
  t.d.SetNote(sh, 2, 1, "a", "n");
  return sh;
}
}  // namespace

TEST_CASE("Rules, notes and fills follow the cells as Excel's do (excel_diff's rules state, measured 2026-11-29)") {
  SECTION("cells inserted right through part of a rule's range move that part") {
    yctest::Doc t;
    const uint32_t sh = RulesState(t);
    REQUIRE(t.d.InsertCells(sh, Rect{1, 1, 2, 2}, false));  // B2:C3 shifted right
    CHECK(RuleMarks(t.d, sh) == "D2=V E2=F D3=VN E3=F B4=V C4=F B5=V C5=F B6=V C6=F ");
  }
  SECTION("cells deleted left through part of a rule's range take that part") {
    yctest::Doc t;
    const uint32_t sh = RulesState(t);
    t.d.DeleteCells(sh, Rect{1, 1, 2, 2}, false);  // B2:C3 shifted left
    CHECK(RuleMarks(t.d, sh) == "B4=V C4=F B5=V C5=F B6=V C6=F ");
  }
  SECTION("a sort keeps the conditional formats on their cells and moves the notes with their lines") {
    yctest::Doc t;
    const uint32_t sh = RulesState(t);
    t.d.Sort(sh, Rect{0, 0, 5, 4}, {engine::SortKey{0, false}}, true);  // by name: AAPL AMZN MSFT NVDA TSMC
    // MSFT (row 3, the note) is the third line now
    CHECK(RuleMarks(t.d, sh) == "B2=V C2=F B3=V C3=F B4=VN C4=F B5=V C5=F B6=V C6=F ");
  }
  SECTION("inserted lines join the rules of the neighbor they take their formats from") {
    {
      yctest::Doc t;
      const uint32_t sh = RulesState(t);
      t.d.InsertCols(sh, 2, 1);  // C: the rule moves to D, the new C takes B's validation
      CHECK(RuleMarks(t.d, sh) == "B2=V C2=V D2=F B3=VN C3=V D3=F B4=V C4=V D4=F B5=V C5=V D5=F B6=V C6=V D6=F ");
    }
    {
      yctest::Doc t;
      const uint32_t sh = RulesState(t);
      t.d.InsertRows(sh, 6, 1);  // row 7, under the list: B7 and C7 join
      CHECK(RuleMarks(t.d, sh).find("B7=V C7=F ") != std::string::npos);
    }
    {
      yctest::Doc t;
      const uint32_t sh = RulesState(t);
      t.d.InsertCols(sh, 3, 1, 1);  // D taking its formats from the right (E): no rule
      CHECK(RuleMarks(t.d, sh).find("D2") == std::string::npos);
    }
    {
      yctest::Doc t;
      const uint32_t sh = RulesState(t);
      REQUIRE(t.d.InsertCells(sh, Rect{1, 3, 5, 3}, false));  // D2:D6 shifted right
      CHECK(RuleMarks(t.d, sh).find("C2=F D2=F") != std::string::npos);
    }
  }
  SECTION("a merge takes the rules and notes of the cells after its first") {
    yctest::Doc t;
    const uint32_t sh = RulesState(t);
    t.d.Begin("merge");
    REQUIRE(t.d.Merge(sh, Rect{1, 1, 2, 2}));  // B2:C3
    t.d.Commit();
    CHECK(RuleMarks(t.d, sh) == "B2=V B4=V C4=F B5=V C5=F B6=V C6=F ");
    REQUIRE(t.d.Undo());
    CHECK(RuleMarks(t.d, sh) == "B2=V C2=F B3=VN C3=F B4=V C4=F B5=V C5=F B6=V C6=F ");
  }
  SECTION("a fill right of a whole column repeats its validation") {
    yctest::Doc t;
    const uint32_t sh = RulesState(t);
    t.d.AutoFill(sh, Rect{0, 1, yc::core::kRowEnd, 1}, Rect{0, 1, yc::core::kRowEnd, 3}, 0);  // B:B to B:D
    const std::string m = RuleMarks(t.d, sh);
    INFO(m);
    CHECK(m.find("C2=V D2=V") != std::string::npos);
    CHECK(m.find("C6=V D6=V") != std::string::npos);
  }
  SECTION("a fill down keeps the rule on the cells it fills") {
    yctest::Doc t;
    const uint32_t sh = RulesState(t);
    t.d.AutoFill(sh, Rect{1, 1, 2, 2}, Rect{1, 1, 4, 2}, 0);  // B2:C3 to B2:C5
    const std::string m = RuleMarks(t.d, sh);
    CHECK(m.find("C4=F") != std::string::npos);
    CHECK(m.find("C5=F") != std::string::npos);
    CHECK(m.find("C6=F") != std::string::npos);
  }
}

TEST_CASE("Remove Duplicates moves the notes with their rows, a removed row's after the kept ones (Excel 16, measured 2026-12-02)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* names[] = {"h1", "b", "a", "c", "a", "d", "a"};
  for (int r = 0; r < 7; ++r) t.Set((std::string("A") + std::to_string(r + 1)).c_str(), names[r]);
  t.Set("D1", "h4");  // the list's columns hold something, as in the measured A1:D6
  t.d.SetNote(sh, 4, 2, "", "removed");  // C5, the second "a"
  t.d.SetNote(sh, 6, 2, "", "removed too");  // C7
  t.d.SetNote(sh, 5, 3, "", "kept");  // D6, "d"
  t.d.SetNote(sh, 1, 1, "", "stays");  // B2, "b"
  t.d.Begin("Remove Duplicates");
  CHECK(t.d.RemoveDuplicates(sh, R("A1:D7"), {0}, true) == 2);
  t.d.Commit();
  auto at = [&](uint32_t r, uint32_t c) {
    const auto& notes = *t.d.wb().sheets[0]->notes;
    const auto it = notes.find((uint64_t{r} << 16) | c);
    return it == notes.end() ? std::string() : it->second.text;
  };
  CHECK(t.d.wb().sheets[0]->notes->size() == 4);
  CHECK(at(1, 1) == "stays");
  CHECK(at(4, 3) == "kept");  // D6 up to D5 with its row
  CHECK(at(5, 2) == "removed");  // C5 after the four kept rows: C6
  CHECK(at(6, 2) == "removed too");  // C7 after it
  t.d.Undo();
  CHECK(at(4, 2) == "removed");
  CHECK(at(5, 3) == "kept");
}

namespace {
// the sheet's rules as Excel's FormatConditions lists them: each one's AppliesTo, first rule first
std::string RuleAreas(const yctest::Doc& t, uint32_t sh) {
  std::vector<const model::CfRule*> v;
  (void)sh;
  for (const auto& r : *t.d.wb().sheets[0]->cond_formats) v.push_back(&r);
  std::stable_sort(v.begin(), v.end(), [](const model::CfRule* a, const model::CfRule* b) { return a->priority < b->priority; });
  std::string out;
  for (const model::CfRule* r : v) {
    if (!out.empty()) out += " | ";
    for (size_t i = 0; i < r->ranges.size(); ++i) out += (i ? "," : "") + yc::core::RectA1(r->ranges[i]);
  }
  return out;
}

uint32_t OneRule(yctest::Doc& t, const char* a1) {
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 12; ++r) {
    for (int c = 0; c < 6; ++c) t.d.SetInput(sh, r - 1, c, "1");
  }
  model::CfRule cf;
  cf.ranges = {R(a1)};
  cf.formula1 = "3";
  t.d.AddCondFormat(sh, cf);
  return sh;
}

void CopyTo(yctest::Doc& t, uint32_t sh, const char* src, const char* dst) {  // Copy Destination: the clipboard's kind of copy
  engine::ClipData clip = t.d.Copy(sh, R(src));
  clip.carry_notes = true;
  const Rect d = R(dst);
  t.d.Paste(sh, d.r0, d.c0, clip);
}
}  // namespace

TEST_CASE("A copied conditional format joins its rule only along a line or over it, as Excel's (measured 2026-12-02)") {
  struct Case {
    const char *rule, *src, *dst, *want;
  };
  const Case cases[] = {
      {"B2:B7", "B2:B4", "B8", "B2:B10"},              // one column on
      {"B2:B7", "B2:B4", "B6", "B2:B8"},               // over it
      {"B2:B7", "B2:B4", "G2", "G2:G4 | B2:B7"},       // elsewhere: a rule of its own, first
      {"B2:B7", "B2:B7", "C2", "C2:C7 | B2:B7"},       // beside it, not along it
      {"B2:D2", "B2:D2", "E2", "B2:G2"},               // one row on
      {"B2:D2", "B2:D2", "B3", "B3:D3 | B2:D2"},       // under a row
      {"B2:C7", "B2:C3", "B8", "B8:C9 | B2:C7"},       // under a block
      {"B2:C7", "B2:C3", "B7", "B2:C8"},               // over a block
      {"B2", "B2", "C2", "B2:C2"},                     // one cell: either way
      {"B2:B3", "B3", "B5", "B5 | B2:B3"},             // a gap
  };
  for (const Case& k : cases) {
    yctest::Doc t;
    const uint32_t sh = OneRule(t, k.rule);
    CopyTo(t, sh, k.src, k.dst);
    INFO(k.rule << " " << k.src << " -> " << k.dst);
    CHECK(RuleAreas(t, sh) == k.want);
  }
  SECTION("a second copy joins the copy's rule, not the alike one it came from") {
    yctest::Doc t;
    const uint32_t sh = OneRule(t, "B2:B4");
    CopyTo(t, sh, "B2:B4", "D2");
    CopyTo(t, sh, "D2:D4", "D5");
    CHECK(RuleAreas(t, sh) == "D2:D7 | B2:B4");
    CopyTo(t, sh, "B2:B4", "D8");
    CHECK(RuleAreas(t, sh) == "D8:D10 | D2:D7 | B2:B4");
  }
  SECTION("a copy repeated over a larger destination makes one rule there") {
    yctest::Doc t;
    const uint32_t sh = OneRule(t, "B2:B7");
    engine::ClipData clip = t.d.Copy(sh, R("B2:B4"));
    clip.carry_notes = true;
    t.d.PasteRepeated(sh, 1, 6, 2, 1, clip);  // G2:G7
    CHECK(RuleAreas(t, sh) == "G2:G7 | B2:B7");
  }
  SECTION("a fill grows the rule, its areas joined") {
    yctest::Doc t;
    const uint32_t sh = OneRule(t, "B2:B7");
    t.d.FillDown(sh, R("B2:B10"));
    CHECK(RuleAreas(t, sh) == "B2:B10");
    yctest::Doc u;
    const uint32_t su = OneRule(u, "B2:B7");
    u.d.AutoFill(su, R("B2:B7"), R("B2:D7"), 0);
    CHECK(RuleAreas(u, su) == "B2:D7");
  }
  SECTION("part of a rule cut stays in the rule") {
    yctest::Doc t;
    const uint32_t sh = OneRule(t, "B2:B7");
    t.d.MoveCells(sh, R("B3:B4"), sh, 8, 1);  // to B9
    CHECK(RuleAreas(t, sh) == "B2,B5:B7,B9:B10");
    yctest::Doc u;
    const uint32_t su = OneRule(u, "B2:D2");
    u.d.MoveCells(su, R("C2"), su, 4, 2);  // to C5
    CHECK(RuleAreas(u, su) == "B2,D2,C5");
  }
}

TEST_CASE("A filter never hides the list's last row when it holds a SUBTOTAL formula (Excel 16, measured 2026-12-02)") {
  for (const char* total : {"=SUBTOTAL(9,B2:B6)", "=SUBTOTAL(109,B2:B6)", "=SUM(B2:B6)", "=AGGREGATE(9,5,B2:B6)"}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* names[] = {"Name", "b", "a", "c", "a", "d", "Total"};
    for (int r = 0; r < 7; ++r) t.Set((std::string("A") + std::to_string(r + 1)).c_str(), names[r]);
    for (int r = 1; r < 6; ++r) t.Set((std::string("B") + std::to_string(r + 1)).c_str(), std::to_string(r));
    t.Set("B7", total);
    REQUIRE(t.d.SetAutoFilter(sh, R("A1:B7")));
    model::FilterColumn fc;
    fc.field = 0;
    fc.kind = 1;
    fc.values = {"a"};
    fc.blanks = false;
    t.d.SetFilterColumn(sh, fc);
    INFO(total);
    CHECK(t.d.S(sh)->rows->IsHidden(1));  // b
    CHECK_FALSE(t.d.S(sh)->rows->IsHidden(2));  // a
    CHECK(t.d.S(sh)->rows->IsHidden(5));  // d
    CHECK(t.d.S(sh)->rows->IsHidden(6) == (std::string(total).find("SUBTOTAL") == std::string::npos));
  }
}

TEST_CASE("Replace stops at the first cell its new text makes a formula it can't read (Excel 16, measured 2026-12-03)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("B1", "=1+9");  // would be ==1+9
  t.Set("C1", "1");
  t.Set("A2", "1");
  CHECK(t.d.Replace(sh, R("A1:C2"), "1", "=1", false, false) == 1);
  t.d.Recalc();
  CHECK(t.F("A1") == "=1");
  CHECK(t.F("B1") == "=1+9");
  CHECK(t.T("C1") == "1");  // after it: as it was
  CHECK(t.T("A2") == "1");
  // by columns, A2 comes before B1 (measured 2026-12-06, data_diff seed 914: 10 by =1 changed A4 and stopped at B1's
  // 10a)
  yctest::Doc u;
  u.Set("B1", "10a");
  u.Set("A4", "10");
  u.Set("D4", "10");
  CHECK(u.d.Replace(u.sheet(), R("A1:D5"), "10", "=1", false, false, nullptr, nullptr, false) == 1);
  CHECK(u.F("A4") == "=1");
  CHECK(u.T("B1") == "10a");
  CHECK(u.T("D4") == "10");
  // by columns the range's first cell comes last, by rows first (measured 2026-12-16, data_diff seed 1901: 1000 in A1
  // and B2, 10a in A3: by columns nothing changes, the Replace stopping at A3 before A1; 10a in C1 instead: by rows A1
  // changes and B2 doesn't, by columns B2 changes and A1 doesn't)
  for (const bool by_rows : {false, true}) {
    INFO(by_rows);
    yctest::Doc w;
    w.Set("A1", "1000");
    w.Set("B2", "1000");
    w.Set("C1", "10a");
    w.d.Replace(w.sheet(), R("A1:D5"), "10", "=1", false, false, nullptr, nullptr, by_rows);
    CHECK(w.F("A1") == (by_rows ? "=100" : "1000"));
    CHECK(w.F("B2") == (by_rows ? "1000" : "=100"));
  }
  yctest::Doc x;
  x.Set("A1", "1000");
  x.Set("A3", "10a");
  x.Set("B2", "1000");
  CHECK(x.d.Replace(x.sheet(), R("A1:D5"), "10", "=1", false, false, nullptr, nullptr, false) == 0);
  CHECK(x.F("A1") == "1000");
}

TEST_CASE("A table keeps the sheet's filter buttons as it grows down, then across") {
  // key_diff seed 7943: a formula typed under a table (its totals row), then one beside it: the AutoFilter its buttons
  // are had kept the table's first columns, so it was no longer the table's and Python read AutoFilterMode True (Excel
  // 16: False)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* h[] = {"Name", "Qty", "Price", "Total"};
  for (int c = 0; c < 4; ++c) {
    t.Set((std::string(1, static_cast<char>('A' + c)) + "1").c_str(), h[c]);
    for (int r = 2; r <= 6; ++r) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), std::to_string(r * 10 + c));
  }
  const uint32_t t1 = t.d.AddTable(sh, R("A1:D6"), true, "");
  REQUIRE(t1);
  REQUIRE(engine::TableOwnsSheetFilter(*t.d.S(sh), *t.d.TableById(sh, t1)));
  t.Set("A7", "=B3");
  t.d.GrowDeferredTables();
  REQUIRE(t.d.TableById(sh, t1)->range == R("A1:D7"));
  REQUIRE(t.d.TableById(sh, t1)->totals);
  t.Set("E2", "=SUM(7:7)");
  t.d.GrowDeferredTables();
  REQUIRE(t.d.TableById(sh, t1)->range == R("A1:E7"));
  CHECK(engine::TableOwnsSheetFilter(*t.d.S(sh), *t.d.TableById(sh, t1)));
  CHECK(t.d.S(sh)->autofilter->range.c1 == 4);
}

TEST_CASE("A filter given by its cells ends at the sheet's last cell") {
  // Excel 16, measured 2026-12-08 on fresh sheets (data_diff seed 930): H and 20, 1, 12, 3, 7, 0, 5 in A1:A8, then
  // Range("A1:A11").AutoFilter 1, ">4": AutoFilter.Range is A1:A8 and rows 9:11 stay shown; with C10 filled it is A1:A10
  // and row 10 is hidden; with A12 written and cleared (the last cell kept) A1:A11, rows 10:11 hidden
  auto run = [](const char* extra, bool clear_a12) {
    auto t = std::make_unique<yctest::Doc>();
    const uint32_t sh = t->sheet();
    const char* v[] = {"H", "20", "1", "12", "3", "7", "0", "5"};
    for (int i = 0; i < 8; ++i) t->Set(("A" + std::to_string(i + 1)).c_str(), v[i]);
    if (*extra) t->Set(extra, "1");
    if (clear_a12) {
      t->Set("A12", "1");
      t->d.ClearContents(sh, R("A12"));
    }
    REQUIRE(t->d.SetAutoFilter(sh, R("A1:A11")));
    model::FilterColumn fc;
    fc.field = 0;
    fc.kind = 1;
    fc.values = {"20", "12", "7", "5"};
    fc.blanks = false;
    t->d.SetFilterColumn(sh, fc);
    return t;
  };
  {
    auto t = run("", false);
    const model::Sheet& s = *t->d.S(t->sheet());
    CHECK(s.autofilter->range == R("A1:A8"));
    CHECK(s.rows->IsHidden(2));
    CHECK_FALSE(s.rows->IsHidden(8));
    CHECK_FALSE(s.rows->IsHidden(9));
    CHECK_FALSE(s.rows->IsHidden(10));
  }
  {
    auto t = run("C10", false);
    const model::Sheet& s = *t->d.S(t->sheet());
    CHECK(s.autofilter->range == R("A1:A10"));
    CHECK(s.rows->IsHidden(8));
    CHECK(s.rows->IsHidden(9));  // A10 is blank: tested, though C10 holds something
    CHECK_FALSE(s.rows->IsHidden(10));
  }
  {
    auto t = run("", true);
    const model::Sheet& s = *t->d.S(t->sheet());
    CHECK(s.autofilter->range == R("A1:A11"));
    CHECK(s.rows->IsHidden(9));
    CHECK(s.rows->IsHidden(10));
  }
}

TEST_CASE("Fill Down of whole rows under a filter takes the hidden source row's height") {
  // Excel 16, measured 2026-12-08 (data_diff seed 930): Name / Qty list in A1:B6, Qty filtered to > 15, Fill Down over
  // rows 2:3 copies row 2 into row 3 and hides row 3 as row 2 is; over A2:B3 row 3 stays shown
  for (const bool whole : {true, false}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "Name");
    t.Set("B1", "Qty");
    for (int r = 2; r <= 6; ++r) {
      t.Set(("A" + std::to_string(r)).c_str(), "s" + std::to_string(r));
      t.Set(("B" + std::to_string(r)).c_str(), std::to_string((r - 1) * 10));
    }
    REQUIRE(t.d.SetAutoFilter(sh, R("A1:B6")));
    model::FilterColumn fc;
    fc.field = 1;
    fc.kind = 1;
    fc.values = {"20", "30", "40", "50"};
    t.d.SetFilterColumn(sh, fc);
    REQUIRE(t.d.S(sh)->rows->IsHidden(1));
    t.d.ui_fill = true;
    REQUIRE(t.d.FillDownShown(sh, whole ? Rect{1, 0, 2, yc::core::kMaxCols - 1} : R("A2:B3")));
    t.d.ui_fill = false;
    INFO(whole);
    CHECK(t.N("B3") == 10);
    CHECK(t.d.S(sh)->rows->IsHidden(2) == whole);
  }
}

TEST_CASE("An Advanced Filter in place ends at the sheet's last cell") {
  // Excel 16, measured 2026-12-08 on a fresh sheet (data_diff seed 930): over data to row 8, Range("A1:A11")
  // .AdvancedFilter in place with H > 4 left rows 9:11 shown; here Sym = AAPL over A1:B5 with data to row 3
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "Sym");
  t.Set("B1", "Qty");
  t.Set("A2", "MSFT");
  t.Set("B2", "20");
  t.Set("A3", "AAPL");
  t.Set("B3", "10");
  t.Set("E1", "Sym");
  t.Set("E2", "AAPL");
  std::string err;
  REQUIRE(t.d.AdvancedFilter(sh, R("A1:B5"), sh, R("E1:E2"), false, sh, Rect{}, false, &err));
  CHECK(t.d.S(sh)->rows->IsHidden(1));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(2));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(3));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(4));
}

TEST_CASE("A filter's equality criterion matches a number's shown text without its padding") {
  // Excel 16, measured 2026-12-08 (data_diff seed 929): $5 typed shows "$5 " in $#,##0_);[Red]($#,##0); "=$5", "$5" and
  // "=$5 " keep its row, "=5" and "=$5.00" don't; YCGrid compared the padded text and hid it every time
  const yc::core::Value five = yc::core::Value::Number(5);
  CHECK(yc::engine::MatchCriterion("=$5", five, "$5 "));
  CHECK(yc::engine::MatchCriterion("$5", five, "$5 "));
  CHECK(yc::engine::MatchCriterion("=$5 ", five, "$5 "));
  CHECK_FALSE(yc::engine::MatchCriterion("=5", five, "$5 "));
  CHECK_FALSE(yc::engine::MatchCriterion("=$5.00", five, "$5 "));
  CHECK(yc::engine::MatchCriterion("=$1,000", yc::core::Value::Number(1000), "$1,000 "));
}

TEST_CASE("feature walk f3-2: a filter compares a cell's text and its criterion without the spaces around them") {
  // Excel 16, measured 2026-12-10 (data_diff, fresh instance): =a and the value a show "a ", "a  " and " a"; =AAPL shows
  // "AAPL "; =x y shows "x y "; =? shows "a "; >a hides "a "; <>a hides all four; =a? shows "ab" and not "a "
  using yc::core::Value;
  using yc::engine::MatchCriterion;
  auto s = [](const char* x) { return Value::String(x); };
  for (const char* cell : {"a ", "a", "a  ", " a"}) {
    INFO(cell);
    CHECK(MatchCriterion("=a", s(cell), cell));
    CHECK(MatchCriterion("a", s(cell), cell));
    CHECK(MatchCriterion("=a ", s(cell), cell));
    CHECK(MatchCriterion("=?", s(cell), cell));
    CHECK(MatchCriterion("*a", s(cell), cell));
    CHECK_FALSE(MatchCriterion("<>a", s(cell), cell));
    CHECK_FALSE(MatchCriterion(">a", s(cell), cell));
    CHECK_FALSE(MatchCriterion("=a?", s(cell), cell));
  }
  CHECK(MatchCriterion("=AAPL", s("AAPL "), "AAPL "));
  CHECK(MatchCriterion("=x y", s("x y "), "x y "));
  CHECK_FALSE(MatchCriterion("=xy", s("x y "), "x y "));
  CHECK(MatchCriterion("=a?", s("ab"), "ab"));
  // the value list too: Array("AAPL") shows "AAPL ", Array("10 ") shows the text "10 "
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "H");
  t.Set("A2", "AAPL ");
  t.Set("A3", "b");
  t.Set("A4", " AAPL");
  yc::model::FilterColumn fc;
  fc.field = 0;
  fc.kind = 1;
  fc.values = {"AAPL"};
  t.d.SetAutoFilter(sh, yctest::Doc::Range("A1:A4"), true);
  t.d.SetFilterColumn(sh, fc);
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(1));
  CHECK(t.d.S(sh)->rows->IsHidden(2));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(3));
}

TEST_CASE("feature walk f10-16: Insert Cut Cells asks every part first, and a refused one changes nothing") {
  // a Shift+drag of A2:B2 below A5 in an AutoFilter list: the insertion in the filtered range is refused, and the cut
  // cells were moved over row 5 and their row closed up anyway, "E 45" lost under the message
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* names[] = {"Sym", "A", "B", "C", "D", "E", "F"};
  for (int i = 0; i < 7; ++i) {
    t.Set(("A" + std::to_string(i + 1)).c_str(), names[i]);
    if (i) t.Set(("B" + std::to_string(i + 1)).c_str(), std::to_string(i * 10 - 5));
  }
  REQUIRE(t.d.SetAutoFilter(sh, yctest::Doc::Range("A1:B7")));
  const auto r = yctest::Doc::Range("A2:B2");
  const bool refused = t.d.RefuseInsertCells(sh, yctest::Doc::Range("A6:B6"), true);
  const bool done = t.d.InsertClipAt(sh, 3, yctest::Doc::Range("A6:B6"), sh, r, true, yc::engine::ClipData{});
  CHECK(done == !refused);
  std::vector<std::string> got;
  for (int i = 2; i <= 7; ++i) got.push_back(t.T(("A" + std::to_string(i)).c_str()));
  std::sort(got.begin(), got.end());
  CHECK(got == std::vector<std::string>{"A", "B", "C", "D", "E", "F"});
  if (!done) CHECK(t.T("A6") == "E");
}

TEST_CASE("feature walk f9-36: a copy or a cut onto a cell with a note takes its note away when the source has none") {
  // Excel 16, measured 2026-12-10: Range("E1").Copy / Cut Destination:=D1 leaves no note on D1; a source note replaces it
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto has_note = [&](uint32_t r, uint32_t c) { return t.d.S(sh)->notes->count((uint64_t{r} << 16) | c) != 0; };
  t.d.SetNote(sh, 0, 3, "me", "dd");
  t.Set("D1", "4");
  t.Set("E1", "1");
  yc::engine::ClipData clip = t.d.Copy(sh, yctest::Doc::Range("E1"));
  clip.carry_notes = true;  // the clipboard's copy
  t.d.Paste(sh, 0, 3, clip);
  CHECK(t.N("D1") == 1);
  CHECK_FALSE(has_note(0, 3));
  t.d.SetNote(sh, 1, 3, "me", "dd");  // D2
  t.Set("E2", "2");
  REQUIRE(t.d.MoveCells(sh, yctest::Doc::Range("E2"), sh, 1, 3));
  CHECK(t.N("D2") == 2);
  CHECK_FALSE(has_note(1, 3));
  t.d.SetNote(sh, 2, 4, "me", "ee");  // E3's own note goes with it
  t.d.SetNote(sh, 2, 3, "me", "dd");
  t.Set("E3", "3");
  REQUIRE(t.d.MoveCells(sh, yctest::Doc::Range("E3"), sh, 2, 3));
  REQUIRE(has_note(2, 3));
  CHECK(t.d.S(sh)->notes->at((uint64_t{2} << 16) | 3).text == "ee");
}

TEST_CASE("feature walk f2-28: cells deleted to the left in a filtered table take its columns once") {
  // Excel 16, measured 2026-12-10: B2:C6 of a table A1:E6 filtered on h2 > 2, deleted to the left, deletes columns h2
  // and h3: the table is A1:C6 with h1, h4 and the formula column
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[][4] = {{"h1", "h2", "h3", "h4"}, {"b", "3", "1.5", "x"}, {"a", "1", "2.5", ""}, {"c", "2", "", "y"}, {"a", "5", "4.5", "z"}, {"d", "4", "5.5", "x"}};
  for (int i = 0; i < 6; ++i) {
    for (int j = 0; j < 4; ++j) {
      if (*rows[i][j]) t.Set((std::string(1, static_cast<char>('A' + j)) + std::to_string(i + 1)).c_str(), rows[i][j]);
    }
    if (i) t.Set(("E" + std::to_string(i + 1)).c_str(), "=B" + std::to_string(i + 1) + "*2");
  }
  std::string err;
  const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("A1:E6"), true, "", &err);
  REQUIRE(id);
  yc::model::FilterColumn fc;
  fc.field = 1;
  fc.kind = 2;
  fc.crit1 = ">2";
  t.d.SetFilterColumn(sh, fc);  // the first table's buttons are the sheet's
  REQUIRE(t.d.S(sh)->rows->IsHidden(2));
  t.d.DeleteCellsShown(sh, yctest::Doc::Range("B2:C6"), false);
  const yc::model::Table* tb = t.d.TableById(sh, id);
  REQUIRE(tb);
  CHECK(tb->range == yctest::Doc::Range("A1:C6"));
  CHECK(t.T("B1") == "h4");
  CHECK(t.T("B2") == "x");
}

TEST_CASE("feature walk f2-22: a dynamic array copied or filled with its anchor spills again where it lands") {
  // Excel 16, measured 2026-12-10: I2:I4 of =SEQUENCE(3) copied to K2 is =SEQUENCE(3) spilling 1, 2, 3; filled down
  // over I2:I7 by copying, I5 spills and I6:I7 hold nothing of their own. The spilled values went as constants: K2 and
  // I5 showed #SPILL!
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("I2", "=SEQUENCE(3)"));
  t.d.Recalc();
  REQUIRE(t.N("I4") == 3);
  yc::engine::ClipData clip = t.d.Copy(sh, yctest::Doc::Range("I2:I4"));
  t.d.Paste(sh, 1, 10, clip);  // K2
  t.d.Recalc();
  CHECK(t.F("K2") == "=SEQUENCE(3)");
  CHECK(t.N("K3") == 2);
  CHECK(t.N("K4") == 3);
  CHECK(t.d.S(sh)->GetFormula(2, 10) == 0);
  yc::engine::ClipData part = t.d.Copy(sh, yctest::Doc::Range("I3:I4"));  // without the anchor: values
  t.d.Paste(sh, 1, 12, part);  // M2
  t.d.Recalc();
  CHECK(t.N("M2") == 2);
  CHECK(t.N("M3") == 3);
  for (const int type : {1, 0}) {  // the fill handle: Copy Cells and the default fill
    INFO(type);
    yctest::Doc u;
    REQUIRE(u.Set("I2", "=SEQUENCE(3)"));
    u.d.Recalc();
    u.d.AutoFill(u.sheet(), yctest::Doc::Range("I2:I4"), yctest::Doc::Range("I2:I7"), type);
    u.d.Recalc();
    CHECK(u.F("I5") == "=SEQUENCE(3)");
    CHECK(u.N("I6") == 2);
    CHECK(u.N("I7") == 3);
  }
}

TEST_CASE("feature walk f2-26: Sort and Remove Duplicates over a dynamic array's spill change nothing") {
  // Excel 16, measured 2026-12-10: both raise "You can't change part of an array."; YCGrid sorted the spilled values
  // into constants and the formula was gone
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("I2", "=SEQUENCE(3)"));
  for (const char* a : {"H2", "H3", "H4"}) t.Set(a, std::string(1, a[1]));
  t.d.Recalc();
  const uint32_t b0 = t.d.protect_blocks();
  t.d.Sort(sh, yctest::Doc::Range("H2:I4"), {yc::engine::SortKey{7, true}}, false);
  CHECK(t.F("I2") == "=SEQUENCE(3)");
  CHECK(t.N("H2") == 2);
  t.Set("H1", "k");
  t.Set("I1", "v");
  t.Set("H4", "2");
  CHECK(t.d.RemoveDuplicates(sh, yctest::Doc::Range("H1:I4"), {7}, true) == 0);
  CHECK(t.F("I2") == "=SEQUENCE(3)");
  CHECK(t.N("H4") == 2);
  CHECK(t.d.protect_blocks() > b0);
}

TEST_CASE("feature walk f4-1: what a person formats on a filtered list leaves its hidden columns alone") {
  // Excel 16, measured 2026-12-10 through ExecuteMso: A1:D6 filtered (row 2 hidden), column C hidden, the ribbon's
  // formats over B2:D6 reach B3:B6 and D3:D6; with every selected column hidden, the whole selection
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 6; ++r) {
    for (int c = 0; c < 4; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), r == 1 ? "h" : std::to_string(r * 10 + c));
  }
  REQUIRE(t.d.SetAutoFilter(sh, yctest::Doc::Range("A1:D6")));
  yc::model::FilterColumn fc;
  fc.field = 1;
  fc.kind = 2;
  fc.crit1 = ">25";
  t.d.SetFilterColumn(sh, fc);
  REQUIRE(t.d.S(sh)->rows->IsHidden(1));
  t.d.HideCols(sh, 2, 2, true);
  const auto runs = yc::engine::FilterVisibleCells(*t.d.S(sh), {yctest::Doc::Range("B2:D6")});
  CHECK(runs == std::vector<yc::core::Rect>{yctest::Doc::Range("B3:B6"), yctest::Doc::Range("D3:D6")});
  t.d.HideCols(sh, 1, 3, true);  // every selected column hidden: the selection itself
  CHECK(yc::engine::FilterVisibleCells(*t.d.S(sh), {yctest::Doc::Range("B2:C6")}) == std::vector<yc::core::Rect>{yctest::Doc::Range("B2:C6")});
}

TEST_CASE("feature walks f8-4, f1-20: Remove Duplicates on a filtered list shrinks the filter and filters again") {
  // Excel 16, measured 2026-12-10: Sym/Qty x 1, y 2, x 1, z 3, x 4 filtered on x; Remove Duplicates by Sym leaves x, y, z,
  // the filter's range A1:B4, rows 3 and 4 (y, z) hidden and row 2 shown
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[][2] = {{"Sym", "Qty"}, {"x", "1"}, {"y", "2"}, {"x", "1"}, {"z", "3"}, {"x", "4"}};
  for (int i = 0; i < 6; ++i) {
    t.Set(("A" + std::to_string(i + 1)).c_str(), rows[i][0]);
    t.Set(("B" + std::to_string(i + 1)).c_str(), rows[i][1]);
  }
  REQUIRE(t.d.SetAutoFilter(sh, yctest::Doc::Range("A1:B6")));
  yc::model::FilterColumn fc;
  fc.field = 0;
  fc.kind = 1;
  fc.values = {"x"};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);
  REQUIRE(t.d.S(sh)->rows->IsHidden(2));
  CHECK(t.d.RemoveDuplicates(sh, yctest::Doc::Range("A1:B6"), {0}, true) == 2);
  CHECK(t.d.S(sh)->autofilter->range == yctest::Doc::Range("A1:B4"));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(1));
  CHECK(t.d.S(sh)->rows->IsHidden(2));
  CHECK(t.d.S(sh)->rows->IsHidden(3));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(4));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(5));
}
