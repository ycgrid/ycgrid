// SPDX-License-Identifier: Apache-2.0
// 3D references: Sheet1:Sheet3!A1
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "engine/snapshot.h"
#include "formula/parser.h"

#include <utility>

TEST_CASE("History is a reserved sheet name for a person, not for a script (Excel 16, measured)") {
  yctest::Doc t;
  std::string err;
  CHECK_FALSE(t.d.RenameSheet(t.sheet(), "History", &err));  // the UI's rename
  CHECK_FALSE(err.empty());
  CHECK(t.d.RenameSheet(t.sheet(), "history", &err, /*reserved_ok=*/true));  // Worksheet.Name
  CHECK(t.d.wb().sheets[0]->name == "history");
  CHECK_FALSE(t.d.RenameSheet(t.sheet(), "a:b", &err, true));  // the other rules hold for both
}

TEST_CASE("3D references from a sheet whose name reads as a cell (Excel 16, measured 2026-12-02)") {
  // Q1:Q1_b!A1 was the range from cell Q1 to Q1_b!A1
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  t.d.RenameSheet(s1, "Q1");
  const uint32_t s2 = t.d.AddSheet("Q1_b");
  const uint32_t s3 = t.d.AddSheet("Sum");
  t.Set("A1", "2", s1);
  t.Set("A1", "3", s2);
  t.Set("B1", "=SUM(Q1:Q1_b!A1)", s3);
  CHECK(t.N("B1", s3) == 5);
  CHECK(t.F("B1", s3) == "=SUM('Q1:Q1_b'!A1)");  // (quoted as Excel writes it)
  t.Set("B2", "=SUM(Q1:R2)", s3);  // with no sheet after it, still cells
  CHECK(t.F("B2", s3) == "=SUM(Q1:R2)");
}

TEST_CASE("3D references") {
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  const uint32_t s2 = t.d.AddSheet("Sheet2");
  const uint32_t s3 = t.d.AddSheet("My Sheet");
  const uint32_t s4 = t.d.AddSheet("Sheet4");
  t.Set("A1", "1", s1);
  t.Set("A1", "10", s2);
  t.Set("A2", "5", s2);
  t.Set("A1", "100", s3);
  t.Set("A1", "1000", s4);
  t.d.RenameSheet(s1, "Sheet1");
  t.Set("C1", "=SUM(Sheet1:Sheet2!A1)", s4);
  CHECK(t.N("C1", s4) == 11);
  t.Set("C2", "=SUM('Sheet1:My Sheet'!A1:A2)", s4);
  CHECK(t.N("C2", s4) == 116);
  CHECK(t.F("C2", s4) == "=SUM('Sheet1:My Sheet'!A1:A2)");
  CHECK(t.F("C1", s4) == "=SUM(Sheet1:Sheet2!A1)");
  t.Set("C3", "=COUNT(Sheet1:'My Sheet'!A1:A5)", s4);
  CHECK(t.N("C3", s4) == 4);
  t.Set("C4", "=AVERAGE(Sheet1:Sheet2!A1)", s4);
  CHECK(t.N("C4", s4) == 5.5);
  t.Set("C5", "=MAX(Sheet2:Sheet1!A1)", s4);  // reversed order works too
  CHECK(t.N("C5", s4) == 10);
  t.Set("C6", "=Sheet1:Sheet2!A1", s4);
  CHECK(t.T("C6", s4) == "#REF!");  // (Excel 16, measured 2026-12-10)
  // values change, sheets move into or out of the span
  t.Set("A1", "20", s2);
  CHECK(t.N("C1", s4) == 21);
  t.d.MoveSheet(s4, 1);  // Sheet4 now sits between Sheet1 and Sheet2
  t.d.Recalc();
  CHECK(t.N("C1", s4) == 1021);
  // deleting an end sheet ends the reference at the next sheet inside, as Excel's help says (Sheet4 sits between)
  t.d.DeleteSheet(s2);
  t.d.Recalc();
  CHECK(t.F("C1", s4) == "=SUM(Sheet1:Sheet4!A1)");
  CHECK(t.N("C1", s4) == 1001);
  CHECK(t.N("C5", s4) == 1000);  // the reversed one too: MAX(Sheet4:Sheet1!A1)
  t.Set("C7", "=SUM(Nope:Sheet1!A1)", s4);
  CHECK(t.T("C7", s4) == "#REF!");
}

namespace {
// parse R1C1 text at the origin and give it back in both styles
std::pair<std::string, std::string> R1C1Round(yctest::Doc& t, const char* text, uint32_t r, uint32_t c) {
  const auto pr = yc::formula::Parse(text, yc::core::CellPos{r, c}, &t.d, true);
  if (!pr.ok) return {"error: " + pr.error, ""};
  return {yc::formula::ToA1(pr.root, yc::core::CellPos{r, c}, &t.d), yc::formula::ToR1C1(pr.root, yc::core::CellPos{r, c}, &t.d)};
}
}  // namespace

TEST_CASE("R1C1 reference style") {
  yctest::Doc t;
  // origin C3 (row 2, column 2)
  CHECK(R1C1Round(t, "R[-1]C+RC[-2]", 2, 2) == std::make_pair(std::string("C2+A3"), std::string("R[-1]C+RC[-2]")));
  CHECK(R1C1Round(t, "SUM(R1C1:R2C3)", 2, 2) == std::make_pair(std::string("SUM($A$1:$C$2)"), std::string("SUM(R1C1:R2C3)")));
  CHECK(R1C1Round(t, "SUM(R2:R4)", 2, 2).first == "SUM($2:$4)");
  CHECK(R1C1Round(t, "SUM(C[-1])", 2, 2).first == "SUM(B:B)");
  CHECK(R1C1Round(t, "SUM(C[-1]:C)", 2, 2).second == "SUM(C[-1]:C)");
  CHECK(R1C1Round(t, "ROUND(R[1]C[1],2)+COUNT(C1)", 2, 2).first == "ROUND(D4,2)+COUNT($A:$A)");
  CHECK(R1C1Round(t, "R1C1#", 2, 2).first == "$A$1#");
  // A1 names aren't references in R1C1 style; R1C1 text isn't in A1 style (RC is a name, R1C1 is cell R1C1)
  CHECK(R1C1Round(t, "A1", 2, 2).first == "A1");
  // typing in R1C1 style stores the same formula as A1 style
  t.Set("A1", "5");
  REQUIRE(t.d.SetInput(t.sheet(), 1, 0, "=R[-1]C*2", nullptr, yc::engine::kSrcUser, true));
  t.d.Recalc();
  CHECK(t.F("A2") == "=A1*2");
  CHECK(t.N("A2") == 10);
  CHECK(yc::engine::FormulaTextOf(t.d.wb(), t.sheet(), 1, 0, true) == "=R[-1]C*2");
  CHECK(yc::formula::RangeR1C1(yc::core::Rect{0, 0, 1, 1}, nullptr) == "R1C1:R2C2");
  const yc::core::CellPos o{2, 2};
  CHECK(yc::formula::RangeR1C1(yc::core::Rect::Cell(2, 0), &o) == "RC[-2]");
}

TEST_CASE("feature walk f11-20: a 3D reference where a function reads one rectangle is #VALUE!, as a value #REF!") {
  // Excel 16 (measured 2026-12-10)
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  t.d.RenameSheet(s1, "Wk_a");
  const uint32_t s2 = t.d.AddSheet("Wk_b");
  const uint32_t s3 = t.d.AddSheet("Out");
  t.Set("A1", "1", s1);
  t.Set("A1", "10", s2);
  const char* value_err[] = {"=COUNTIF(Wk_a:Wk_b!A1,\">5\")", "=SUMIF(Wk_a:Wk_b!A1,1)", "=INDEX(Wk_a:Wk_b!A1,1)",
                             "=VLOOKUP(1,Wk_a:Wk_b!A1:B2,1)", "=ROWS(Wk_a:Wk_b!A1:A3)", "=AREAS(Wk_a:Wk_b!A1)"};
  for (const char* f : value_err) {
    t.Set("C1", f, s3);
    CHECK(t.T("C1", s3) == "#VALUE!");
  }
  for (const char* f : {"=SUMPRODUCT(Wk_a:Wk_b!A1)", "=Wk_a:Wk_b!A1", "=Wk_a:Wk_b!A1+1"}) {
    t.Set("C1", f, s3);
    CHECK(t.T("C1", s3) == "#REF!");
  }
  t.Set("C1", "=SUM(Wk_a:Wk_b!A1)", s3);
  CHECK(t.N("C1", s3) == 11);
}

TEST_CASE("feature walk f6-5: XLOOKUP / XMATCH's binary search compares across types, numbers < text < logicals") {
  // Excel 16 (measured 2026-12-10)
  yctest::Doc t;
  t.Set("A1", "1");
  t.Set("A2", "2");
  t.Set("A3", "3");
  t.Set("B1", "10");
  t.Set("B2", "20");
  t.Set("B3", "30");
  CHECK(t.Eval("XLOOKUP(\"b\",A1:A3,B1:B3,,-1,2)") == "30");
  CHECK(t.Eval("XLOOKUP(TRUE,A1:A3,B1:B3,,-1,2)") == "30");
  CHECK(t.Eval("XMATCH(\"7\",A1:A3,-1,2)") == "3");
  t.Set("C1", "1");
  t.Set("C2", "2");
  t.Set("C3", "a");
  t.Set("C4", "c");
  t.Set("C5", "TRUE");
  for (int i = 1; i <= 5; ++i) t.Set(("D" + std::to_string(i)).c_str(), std::to_string(i * 100).c_str());
  CHECK(t.Eval("XLOOKUP(2.5,C1:C5,D1:D5,,1,2)") == "300");
  CHECK(t.Eval("XLOOKUP(\"d\",C1:C5,D1:D5,,1,2)") == "500");
  CHECK(t.Eval("XLOOKUP(\"7\",C1:C5,D1:D5,,-1,2)") == "200");
  CHECK(t.Eval("XMATCH(2,A1:A3,0,2)") == "2");
}

TEST_CASE("feature walk f9-15: a 3D reference is written in tab order, first sheet first") {
  // Excel 16 (measured 2026-12-10): =SUM(Td_b:Td_a!A1) is =SUM(Td_a:Td_b!A1)
  yctest::Doc t;
  const uint32_t a = t.sheet();
  t.d.RenameSheet(a, "Td_a");
  const uint32_t b = t.d.AddSheet("Td_b");
  const uint32_t u = t.d.AddSheet("Td_u");
  t.Set("A1", "1", a);
  t.Set("A1", "2", b);
  t.Set("A1", "=SUM(Td_b:Td_a!A1)", u);
  CHECK(t.F("A1", u) == "=SUM(Td_a:Td_b!A1)");
  CHECK(t.N("A1", u) == 3);
}

TEST_CASE("finder f18-14: a deleted reference where a criteria or lookup function reads a range is #REF!") {
  // Excel 16 (measured 2026-12-12)
  yctest::Doc t;
  t.Set("A1", "1");
  t.Set("A2", "x");
  for (const char* f : {"COUNTIF(#REF!,#REF!)", "COUNTIF(#REF!,1)", "COUNTIFS(#REF!,1)", "SUMIF(#REF!,1)", "SUMIFS(A1:A3,#REF!,1)",
                        "AVERAGEIF(#REF!,1)", "MAXIFS(A1:A3,#REF!,1)", "MATCH(1,#REF!,0)", "XMATCH(1,#REF!)", "VLOOKUP(1,#REF!,1,0)",
                        "XLOOKUP(1,#REF!,A1:A3)", "COUNTBLANK(#REF!)", "AGGREGATE(9,6,#REF!)"}) {
    CAPTURE(f);
    CHECK(t.Eval(f) == "#REF!");
  }
  CHECK(t.Eval("COUNTIF(A1:A3,1)") == "1");
}

TEST_CASE("finder f32-2: more functions refuse a 3D reference") {
  // Excel 16 (measured 2026-12-12): #VALUE!, and #REF! from SORT, UNIQUE and TRANSPOSE
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  t.d.RenameSheet(s1, "Wk_a");
  const uint32_t s2 = t.d.AddSheet("Wk_b");
  const uint32_t s3 = t.d.AddSheet("Out");
  t.Set("A1", "1", s1);
  t.Set("A1", "10", s2);
  const char* value_err[] = {"=SUMIFS(Wk_a:Wk_b!A1,Wk_a:Wk_b!A1,1)", "=COUNTIFS(Wk_a:Wk_b!A1,1)", "=MATCH(1,Wk_a:Wk_b!A1:A3,0)",
                             "=XLOOKUP(1,Wk_a:Wk_b!A1:A3,Wk_a:Wk_b!A1:A3)", "=ROW(Wk_a:Wk_b!A1)", "=COLUMNS(Wk_a:Wk_b!A1:B1)",
                             "=SUBTOTAL(9,Wk_a:Wk_b!A1)", "=COUNTBLANK(Wk_a:Wk_b!A1:A3)"};
  for (const char* f : value_err) {
    t.Set("C1", f, s3);
    CHECK(t.T("C1", s3) == "#VALUE!");
  }
  for (const char* f : {"=SORT(Wk_a:Wk_b!A1:A3)", "=UNIQUE(Wk_a:Wk_b!A1:A3)", "=TRANSPOSE(Wk_a:Wk_b!A1:A3)"}) {
    t.Set("C1", f, s3);
    CHECK(t.T("C1", s3) == "#REF!");
  }
}

TEST_CASE("finders f32-9, f32-3: a sheet named with a digit first, unquoted") {
  // Excel 16 (measured 2026-12-12): =2330!B2 is taken and written '2330'!B2; INDIRECT finds the sheet too
  yctest::Doc t;
  const uint32_t tsmc = t.d.AddSheet("2330");
  const uint32_t tw = t.d.AddSheet("2330.TW");
  t.Set("B2", "5", tsmc);
  t.Set("B2", "6", tw);
  t.Set("A1", "=2330!B2");
  CHECK(t.N("A1") == 5);
  CHECK(t.F("A1") == "='2330'!B2");
  t.Set("A2", "=2330.TW!B2+1");
  CHECK(t.N("A2") == 7);
  t.Set("A3", "=INDIRECT(\"2330!B2\")");
  CHECK(t.N("A3") == 5);
}

TEST_CASE("finder f32-10: COUNTIF and SUMIF over INDIRECT of a missing sheet are #REF!") {
  // Excel 16 (measured 2026-12-12): #REF!, not 0
  yctest::Doc t;
  for (const char* f : {"=COUNTIF(INDIRECT(\"Nope!A1:A3\"),1)", "=SUMIF(INDIRECT(\"Nope!A1:A3\"),1)",
                        "=COUNTIFS(INDIRECT(\"Nope!A1:A3\"),1)", "=SUMIFS(A1:A3,INDIRECT(\"Nope!A1:A3\"),1)"}) {
    t.Set("C1", f);
    CHECK(t.T("C1") == "#REF!");
  }
}

TEST_CASE("finder f32-8: INDIRECT of a sheet's own name") {
  // Excel 16 (measured 2026-12-12): INDIRECT("'Day 1'!Rate") reads the name Rate of sheet Day 1
  yctest::Doc t;
  const uint32_t day = t.d.AddSheet("Day 1");
  t.Set("B2", "0.25", day);
  REQUIRE(t.d.AddName("Rate", "='Day 1'!$B$2", static_cast<int32_t>(day)));
  t.Set("A1", "=INDIRECT(\"'Day 1'!Rate\")");
  CHECK(t.N("A1") == 0.25);
}
