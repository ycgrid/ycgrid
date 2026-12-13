// SPDX-License-Identifier: Apache-2.0
// What-If Analysis and data tools: Goal Seek, Data Tables, Scenarios, Consolidate, Advanced Filter, Flash Fill, Solver
#include <catch2/catch_test_macros.hpp>
#include <catch2/matchers/catch_matchers_floating_point.hpp>

#include "engine/snapshot.h"
#include "io/ycg.h"
#include "test_helpers.h"

using Catch::Matchers::WithinAbs;
using yc::core::CellPos;
using yc::core::Rect;

TEST_CASE("Goal Seek finds the input value") {
  yctest::Doc t;
  t.Set("A1", "5");
  t.Set("B1", "=A1^2+3");
  const auto r = t.d.GoalSeek(t.sheet(), 0, 1, 52, t.sheet(), 0, 0);
  CHECK(r.found);
  REQUIRE_THAT(t.N("A1"), WithinAbs(7, 1e-3));
  REQUIRE_THAT(t.N("B1"), WithinAbs(52, 1e-3));
  // the set cell needs a formula, the changing cell a value
  CHECK_FALSE(t.d.GoalSeek(t.sheet(), 0, 0, 1, t.sheet(), 0, 1).found);
}

TEST_CASE("Goal Seek lands a linear model on its exact root (f10-6)") {
  // Excel 16 (measured 2026-12-10): C2 is exactly 25 and C3 the double nearest 1100/3; YCGrid stopped within its
  // tolerance at 24.999999999999982
  yctest::Doc t;
  t.Set("C2", "20");
  t.Set("D2", "600");
  t.Set("F10", "=C2*D2");
  auto r = t.d.GoalSeek(t.sheet(), 9, 5, 15000, t.sheet(), 1, 2);
  REQUIRE(r.found);
  CHECK(t.N("C2") == 25);
  CHECK(t.N("F10") == 15000);
  t.Set("C3", "1");
  t.Set("D3", "3");
  t.Set("F11", "=C3*D3-100");
  r = t.d.GoalSeek(t.sheet(), 10, 5, 1000, t.sheet(), 2, 2);
  REQUIRE(r.found);
  CHECK(t.N("C3") == 1100.0 / 3);
}

TEST_CASE("Data tables: one and two variables, recalculated, locked") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B1", "0.1");
  // one variable, values down C3:C5, formula in D2
  t.Set("C3", "1");
  t.Set("C4", "2");
  t.Set("C5", "3");
  t.Set("D2", "=B1*10");
  const CellPos col_in{0, 1};
  std::string err;
  REQUIRE(t.d.AddDataTable(sh, Rect{1, 2, 4, 3}, nullptr, &col_in, &err));
  CHECK(t.N("D3") == 10);
  CHECK(t.N("D4") == 20);
  CHECK(t.N("D5") == 30);
  CHECK(t.N("B1") == 0.1);  // the input cell is back
  CHECK(t.F("D4") == "{=TABLE(,B1)}");
  CHECK_FALSE(t.d.SetInput(sh, 3, 3, "5"));  // part of the table
  CHECK(t.d.block_table());
  // follows the formula
  t.Set("D2", "=B1*100");
  CHECK(t.N("D5") == 300);
  // two variables: F1 * G1 with row values H... and column values
  t.Set("F1", "1");
  t.Set("G1", "1");
  t.Set("H3", "=F1*G1");
  t.Set("I3", "2");
  t.Set("J3", "3");
  t.Set("H4", "5");
  t.Set("H5", "7");
  const CellPos row_in{0, 5}, col_in2{0, 6};
  REQUIRE(t.d.AddDataTable(sh, Rect{2, 7, 4, 9}, &row_in, &col_in2, &err));
  CHECK(t.N("I4") == 10);
  CHECK(t.N("J5") == 21);
  // saved and loaded
  auto res = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(res.ok);
  REQUIRE(res.wb.sheets[0]->data_tables->size() == 2);
  CHECK(res.wb.sheets[0]->data_tables->at(1).has_row);
  // clearing the whole body removes the table
  t.d.ClearContents(sh, Rect{2, 3, 4, 3});
  CHECK(t.d.wb().sheets[0]->data_tables->size() == 1);
}

TEST_CASE("Scenarios: show and summary") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "100");
  t.Set("A2", "=A1*2");
  yc::model::Scenario hi{"High", "", {CellPos{0, 0}}, {yc::core::Value::Number(500)}};
  yc::model::Scenario lo{"Low", "", {CellPos{0, 0}}, {yc::core::Value::Number(10)}};
  std::string err;
  REQUIRE(t.d.AddScenario(sh, hi, &err));
  REQUIRE(t.d.AddScenario(sh, lo, &err));
  REQUIRE(t.d.ShowScenario(sh, "high"));
  CHECK(t.N("A2") == 1000);
  t.Set("A1", "100");
  const uint32_t rep = t.d.ScenarioSummary(sh, {CellPos{1, 0}}, &err);
  REQUIRE(rep);
  t.d.Recalc();
  // Excel's layout (measured 2026-12-10, feature walk f12-3): $A$1 in C6, its current value in D6, High in E6, Low in
  // F6; Result Cells: in B7, $A$2 in C8; the title in B2, Current Values: in D3
  CHECK(t.d.GetValue(rep, 1, 1).str() == "Scenario Summary");
  CHECK(t.d.GetValue(rep, 2, 3).str() == "Current Values:");
  CHECK(t.d.GetValue(rep, 5, 2).str() == "$A$1");
  CHECK(t.d.GetValue(rep, 5, 3).AsDouble() == 100);   // current value of $A$1
  CHECK(t.d.GetValue(rep, 5, 4).AsDouble() == 500);   // High
  CHECK(t.d.GetValue(rep, 7, 2).str() == "$A$2");
  CHECK(t.d.GetValue(rep, 7, 5).AsDouble() == 20);    // result $A$2 under Low
  CHECK(t.d.S(rep)->rows->IsHidden(3));               // no comments: their row is hidden
  CHECK(t.N("A1", sh) == 100);                        // left as it was
  auto res = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(res.ok);
  const auto& sc = *res.wb.SheetById(sh)->scenarios;
  REQUIRE(sc.size() == 2);
  CHECK(sc[1].name == "Low");
  CHECK(sc[1].values[0].AsDouble() == 10);
}

TEST_CASE("Scenario summaries take at most 32 result cells") {
  // Excel 16 (measured 2026-11-20): 32 result cells make a summary, 33 and more fail; the Scenario Manager typed
  // A:XFD as the result cells and collected 17 billion of them
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("B1", "=A1*2");
  std::string err;
  REQUIRE(t.d.AddScenario(sh, yc::model::Scenario{"s1", "", {CellPos{0, 0}}, {yc::core::Value::Number(5)}}, &err));
  std::vector<CellPos> res;
  for (uint32_t r = 0; r < 33; ++r) res.push_back(CellPos{r, 1});
  CHECK(t.d.ScenarioSummary(sh, res, &err) == 0);
  CHECK(err.find("at most 32 result cells") != std::string::npos);
  err.clear();
  CHECK(t.d.ScenarioPivotReport(sh, res, &err) == 0);
  CHECK(err.find("at most 32 result cells") != std::string::npos);
  res.pop_back();
  CHECK(t.d.ScenarioSummary(sh, res, &err) != 0);
}

TEST_CASE("Consolidate by labels") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* a[][2] = {{"", "Q1"}, {"East", "10"}, {"West", "20"}};
  const char* b[][2] = {{"", "Q1"}, {"West", "5"}, {"North", "7"}};
  for (int r = 0; r < 3; ++r) {
    for (int c = 0; c < 2; ++c) {
      t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), a[r][c]);
      t.Set((std::string(1, static_cast<char>('D' + c)) + std::to_string(r + 1)).c_str(), b[r][c]);
    }
  }
  std::string err;
  REQUIRE(t.d.Consolidate(sh, 9, 0, {{sh, Rect{0, 0, 2, 1}}, {sh, Rect{0, 3, 2, 4}}}, 0, true, true, &err));
  t.d.Recalc();
  CHECK(t.T("B10") == "Q1");
  CHECK(t.T("A11") == "East");
  CHECK(t.N("B12") == 25);  // West
  CHECK(t.T("A13") == "North");
  CHECK(t.N("B13") == 7);
}

TEST_CASE("Consolidate with every function; a label's cells without numbers stay blank (Excel 16, measured)") {
  // D!A1:C4 and D!F1:H3, as measured; the result's rows a, b, c, d and columns q1, q2, q3
  const char* a[][3] = {{"", "q1", "q2"}, {"a", "1", "2"}, {"b", "3", ""}, {"c", "x", "5"}};
  const char* b[][3] = {{"", "q1", "q3"}, {"a", "10", "7"}, {"d", "4", "8"}};
  // per function: a|q1, b|q1, b|q2, c|q1, c|q2 as Excel showed them ("" = blank)
  const struct {
    int func;
    const char* want[5];
  } cases[] = {
      {0, {"11", "3", "", "", "5"}},     {1, {"2", "1", "", "1", "1"}},    {2, {"5.5", "3", "", "", "5"}},
      {3, {"10", "3", "", "", "5"}},     {4, {"1", "3", "", "", "5"}},     {5, {"10", "3", "", "", "5"}},
      {6, {"2", "1", "", "", "1"}},      {7, {"6.363961031", "#DIV/0!", "", "", "#DIV/0!"}},
      {8, {"4.5", "0", "", "", "0"}},    {9, {"40.5", "#DIV/0!", "", "", "#DIV/0!"}},
      {10, {"20.25", "0", "", "", "0"}},
  };
  for (const auto& k : cases) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (int r = 0; r < 4; ++r) {
      for (int c = 0; c < 3; ++c) {
        if (*a[r][c]) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), a[r][c]);
        if (r < 3 && *b[r][c]) t.Set((std::string(1, static_cast<char>('F' + c)) + std::to_string(r + 1)).c_str(), b[r][c]);
      }
    }
    std::string err;
    REQUIRE(t.d.Consolidate(sh, 9, 0, {{sh, Rect{0, 0, 3, 2}}, {sh, Rect{0, 5, 2, 7}}}, k.func, true, true, &err));
    t.d.Recalc();
    CAPTURE(k.func);
    REQUIRE(t.T("A11") == "a");
    REQUIRE(t.T("C10") == "q2");
    const char* cells[5] = {"B11", "B12", "C12", "B13", "C13"};
    for (int i = 0; i < 5; ++i) {
      CAPTURE(cells[i]);
      CHECK(t.T(cells[i]) == k.want[i]);
    }
    CHECK(t.T("C14").empty());  // d has no q2 in any source
  }
}

TEST_CASE("Advanced Filter: copy unique matches, filter in place") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[][2] = {{"Name", "Qty"}, {"Apple", "5"}, {"Pear", "12"}, {"Apple", "5"}, {"Plum", "20"}};
  for (int r = 0; r < 5; ++r) {
    t.Set(("A" + std::to_string(r + 1)).c_str(), rows[r][0]);
    t.Set(("B" + std::to_string(r + 1)).c_str(), rows[r][1]);
  }
  t.Set("D1", "Qty");
  t.Set("D2", "<15");
  std::string err;
  REQUIRE(t.d.AdvancedFilter(sh, Rect{0, 0, 4, 1}, sh, Rect{0, 3, 1, 3}, true, sh, Rect::Cell(0, 5), true, &err));
  t.d.Recalc();
  CHECK(t.T("F1") == "Name");
  CHECK(t.T("F2") == "Apple");
  CHECK(t.T("F3") == "Pear");
  CHECK(t.T("F4") == "");  // the second Apple 5 is a duplicate
  REQUIRE(t.d.AdvancedFilter(sh, Rect{0, 0, 4, 1}, sh, Rect{0, 3, 1, 3}, false, sh, Rect{}, false, &err));
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(4));   // Plum 20
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(1));
  t.Set("H1", "=SUBTOTAL(9,B2:B5)");
  CHECK(t.N("H1") == 22);
  t.d.ShowAllData(sh);
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(4));
}

TEST_CASE("Flash Fill learns from examples") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "John Smith");
  t.Set("A2", "Mary Jones");
  t.Set("A3", "Bob Lee");
  t.Set("B1", "Smith");
  std::string err;
  CHECK(t.d.FlashFill(sh, 0, 1, &err) == 2);
  CHECK(t.T("B2") == "Jones");
  CHECK(t.T("B3") == "Lee");
  t.Set("C1", "J. SMITH");
  CHECK(t.d.FlashFill(sh, 0, 2, &err) == 2);
  CHECK(t.T("C2") == "M. JONES");
  CHECK(t.T("C3") == "B. LEE");
}

TEST_CASE("feature walk f3-19: Flash Fill takes a time out of date-times as the value's own text") {
  // Excel 16 (measured 2026-12-10): 09:30 beside 2026/1/5 9:30 fills 10:15, 13:45, 08:00 (texts)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "2026-01-05 09:30");
  t.Set("A2", "2026-01-05 10:15");
  t.Set("A3", "2026-01-06 13:45");
  t.Set("A4", "2026-01-07 08:00");
  t.d.ModifyStyle(sh, Rect{0, 0, 3, 0}, [&](yc::model::Style& s) { s.numfmt = t.d.wb_mut().styles.mut().InternString("yyyy/m/d h:mm"); });
  t.d.ModifyStyle(sh, Rect{0, 1, 3, 1}, [&](yc::model::Style& s) { s.numfmt = t.d.wb_mut().styles.mut().InternString("@"); });
  t.Set("B1", "09:30");
  std::string err;
  CHECK(t.d.FlashFill(sh, 0, 1, &err) == 3);
  CHECK(t.T("B2") == "10:15");
  CHECK(t.T("B3") == "13:45");
  CHECK(t.T("B4") == "08:00");
}

TEST_CASE("A condition under a label the list doesn't have is a computed criterion (Excel 16, measured)") {
  // AdvancedFilter in place, DCOUNTA(A1:B6,1,E1:F2) and DSUM(A1:B6,2,E1:F2), measured 2026-12-03 (data_diff seed 903)
  struct Case {
    const char* e1;
    const char* f1;
    const char* e2;
    const char* f2;
    const char* hidden;  // rows 2:6
    double count, sum;
  };
  const Case cases[] = {
      {"Sym", "", "a*", "10", "..H.H", 3, 15},   {"Sym", "Foo", "a*", "10", "..H.H", 3, 15}, {"Sym", "", "a*", "", "..H.H", 3, 15},
      {"", "", "a*", "10", "HHHHH", 0, 0},       {"", "Qty", "a*", "10", "HHHHH", 0, 0},     {"Sym", "", "a*", "=1>2", "HHHHH", 0, 0},
      {"Sym", "Foo", "a*", "=1>2", "HHHHH", 0, 0}, {"Sym", "", "", "10", ".....", 4, 35},
  };
  for (const Case& k : cases) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* data[6][2] = {{"Sym", "Qty"}, {"aapl", "10"}, {"AAPL", "5"}, {"MSFT", "10"}, {"AAPLX", ""}, {"", "10"}};
    for (int i = 0; i < 6; ++i) {
      for (int j = 0; j < 2; ++j) {
        if (*data[i][j]) t.Set((std::string(1, static_cast<char>('A' + j)) + std::to_string(i + 1)).c_str(), data[i][j]);
      }
    }
    if (*k.e1) t.Set("E1", k.e1);
    if (*k.f1) t.Set("F1", k.f1);
    if (*k.e2) t.Set("E2", k.e2);
    if (*k.f2) t.Set("F2", k.f2);
    t.Set("H1", "=DCOUNTA(A1:B6,1,E1:F2)");
    t.Set("H2", "=DSUM(A1:B6,2,E1:F2)");
    CHECK(t.N("H1") == k.count);
    CHECK(t.N("H2") == k.sum);
    std::string err;
    REQUIRE(t.d.AdvancedFilter(sh, Rect{0, 0, 5, 1}, sh, Rect{0, 4, 1, 5}, false, sh, Rect{}, false, &err));
    std::string hidden;
    for (uint32_t r = 1; r <= 5; ++r) hidden += t.d.wb().sheets[0]->rows->IsHidden(r) ? 'H' : '.';
    CHECK(hidden == k.hidden);
  }
}

TEST_CASE("Flash Fill reads only the columns that touch its column, and a formula is no example (Excel 16, measured)") {
  // Range.FlashFill, 2026-12-03: data two columns away is refused, and so are formulas as the only examples; the
  // preview had read the dates and times two columns away and Enter put "39" under =1+2 for a typed 3
  std::string err;
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "Ann Lee");
    t.Set("A2", "Bob Wu");
    t.Set("A3", "Cy Ng");
    t.Set("C1", "Ann");
    CHECK(t.d.FlashFill(sh, 1, 2, &err) == 0);
    CHECK(t.T("C2").empty());
    std::vector<std::pair<uint32_t, std::string>> got;
    CHECK(t.d.FlashFill(sh, 1, 2, &err, &got, true) == 0);
    CHECK(got.empty());
  }
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("B1", "Ann Lee");
    t.Set("B2", "Bob Wu");
    t.Set("B3", "Cy Ng");
    t.Set("C1", "=1+2");
    t.Set("C2", "=1+2");
    CHECK(t.d.FlashFill(sh, 2, 2, &err) == 0);
    CHECK(t.T("C3").empty());
    CHECK(t.F("C2") == "=1+2");
  }
  {
    yctest::Doc t;  // and next to it, the same names fill
    const uint32_t sh = t.sheet();
    t.Set("B1", "Ann Lee");
    t.Set("B2", "Bob Wu");
    t.Set("B3", "Cy Ng");
    t.Set("C1", "Ann");
    CHECK(t.d.FlashFill(sh, 1, 2, &err) == 2);
    CHECK(t.T("C3") == "Cy");
  }
}

TEST_CASE("Flash Fill takes a token at either end over one counted to the middle (Excel 16, measured)") {
  // one example each, the sources of different lengths: Range.FlashFill in Excel 16 gave these
  struct Case {
    std::vector<std::string> src;
    std::string example;
    std::vector<std::string> want;
  };
  const Case cases[] = {
      {{"Taiwan Semi (2330)", "Hon Hai (2317)", "MediaTek (2454)", "Delta Electronics Inc (2308)"}, "2330", {"2317", "2454", "2308"}},
      {{"John Smith", "Mary Ann Lee", "Bob Jones", "Al B Cee Dee"}, "Smith", {"Lee", "Jones", "Dee"}},
      {{"John Smith", "Mary Ann Lee", "Bob Jones", "Al B Cee Dee"}, "John", {"Mary", "Bob", "Al"}},
      {{"a-b-c", "d-e", "f-g-h-i", "j"}, "c", {"e", "i", "j"}},
      // measured 2026-11-28: initials are the words' first letters, not J and a constant ".S."; a domain is what
      // follows "@", where the tokens read d.tw from c.d@mail.tw
      {{"John Smith", "Mary Jones", "Alan Turing", "Ada Lovelace"}, "J.S.", {"M.J.", "A.T.", "A.L."}},
      {{"a@x.com", "bob@yc.org", "c.d@mail.tw", "e@f.net"}, "x.com", {"yc.org", "mail.tw", "f.net"}},
      {{"2330.TW", "AAPL.US", "0700.HK", "7203.T"}, "TW", {"US", "HK", "T"}},
      // measured 2026-12-02: words are runs of letters and runs of digits, an apostrophe inside a word, a point or comma
      // inside a number; what lies between two separators; the capital letters
      {{"John Smith", "Mary Jane Watson", "Lee Chen", "ann o'neil", "Bob  Ray"}, "Smith", {"Watson", "Chen", "o'neil", "Ray"}},
      {{"John Smith", "Mary Jane Watson", "Lee Chen", "Bob  Ray"}, "JS", {"MJW", "LC", "BR"}},
      {{"john.smith@acme.com", "mary@example.org", "lee.chen@bank.com.tw", "x_y@z.io"}, "acme", {"example", "bank.com", "z"}},
      {{"AAPL US Equity", "2330 TT Equity", "MSFT US Equity", "BRK/B US Equity"}, "US", {"TT", "US", "US"}},
      {{"a1", "b22", "c333", "d4444"}, "1", {"22", "333", "4444"}},
      {{"Qty: 10 lots", "Qty: 250 lots", "Qty: 7.5 lots"}, "10 lots", {"250 lots", "7.5 lots"}},
  };
  for (const Case& k : cases) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (size_t i = 0; i < k.src.size(); ++i) t.Set(("A" + std::to_string(i + 1)).c_str(), k.src[i]);
    t.Set("B1", k.example);
    std::string err;
    CHECK(t.d.FlashFill(sh, 0, 1, &err) == k.want.size());
    for (size_t i = 0; i < k.want.size(); ++i) CHECK(t.T(("B" + std::to_string(i + 2)).c_str()) == k.want[i]);
  }
}

TEST_CASE("Solver: linear, nonlinear, integer, evolutionary") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B1", "0");
  t.Set("B2", "0");
  t.Set("B3", "=3*B1+2*B2");
  t.Set("B4", "=B1+B2");
  t.Set("B5", "=B1+3*B2");
  yc::model::SolverModel m;
  m.objective = "$B$3";
  m.goal = 1;
  m.changing = "$B$1:$B$2";
  m.constraints = {{"$B$4", 1, "4"}, {"$B$5", 1, "6"}};
  m.method = 2;
  auto r = t.d.Solve(sh, m);
  CHECK(r.status == 0);
  REQUIRE_THAT(t.N("B3"), WithinAbs(12, 1e-6));
  REQUIRE_THAT(t.N("B1"), WithinAbs(4, 1e-6));
  // the same model with GRG
  t.Set("B1", "0");
  t.Set("B2", "0");
  m.method = 1;
  r = t.d.Solve(sh, m);
  CHECK(r.status == 0);
  REQUIRE_THAT(t.N("B3"), WithinAbs(12, 1e-3));
  // a nonlinear model is refused by Simplex LP
  t.Set("C1", "1");
  t.Set("C2", "1");
  t.Set("C3", "=(C1-3)^2+(C2+1)^2");
  yc::model::SolverModel q;
  q.objective = "C3";
  q.goal = 2;
  q.changing = "C1:C2";
  q.method = 2;
  CHECK(t.d.Solve(sh, q).status == 7);
  q.method = 1;
  r = t.d.Solve(sh, q);
  CHECK(r.status == 0);
  REQUIRE_THAT(t.N("C1"), WithinAbs(3, 1e-3));
  REQUIRE_THAT(t.N("C2"), WithinAbs(0, 1e-3));  // non-negative
  // integer program: max 5x + 4y, 6x + 4y <= 24, x + 2y <= 6
  t.Set("D1", "0");
  t.Set("D2", "0");
  t.Set("D3", "=5*D1+4*D2");
  t.Set("D4", "=6*D1+4*D2");
  t.Set("D5", "=D1+2*D2");
  yc::model::SolverModel ip;
  ip.objective = "D3";
  ip.changing = "D1:D2";
  ip.constraints = {{"D4", 1, "24"}, {"D5", 1, "6"}, {"D1:D2", 4, ""}};
  ip.method = 2;
  r = t.d.Solve(sh, ip);
  CHECK(r.status == 14);
  REQUIRE_THAT(t.N("D3"), WithinAbs(20, 1e-6));
  // infeasible
  yc::model::SolverModel bad = m;
  bad.constraints.push_back({"$B$4", 3, "10"});
  bad.method = 2;
  CHECK(t.d.Solve(sh, bad).status == 5);
  // evolutionary needs bounds; with them it finds the optimum of a bumpy function
  t.Set("E1", "0");
  t.Set("E2", "=-(E1-2)^2+COS(E1*6)");
  yc::model::SolverModel ev;
  ev.objective = "E2";
  ev.changing = "E1";
  ev.method = 3;
  CHECK(t.d.Solve(sh, ev).status == 13);
  ev.constraints = {{"E1", 1, "4"}};
  ev.max_iterations = 200;
  r = t.d.Solve(sh, ev);
  CHECK(r.status == 1);
  CHECK(t.N("E2") > 0.9);
}

TEST_CASE("feature walk f8-32: Advanced Filter refuses a Copy to range without the list's field names") {
  // Excel 16 (measured 2026-12-10): "x" in H1, a blank E1:F1 and Px / Bad raise and write nothing; one blank cell
  // copies every column
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[4][3] = {{"Sym", "Qty", "Px"}, {"a", "3", "1"}, {"b", "1", "2"}, {"c", "2", "3"}};
  for (uint32_t r = 0; r < 4; ++r) {
    for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  const Rect list{0, 0, 3, 2};
  std::string err;
  t.Set("H1", "x");
  t.Set("H2", "y");
  CHECK_FALSE(t.d.AdvancedFilter(sh, list, 0, Rect{}, true, sh, yctest::Doc::Range("H1"), false, &err));
  CHECK_FALSE(err.empty());
  CHECK(t.T("H2") == "y");
  CHECK(t.T("I1").empty());
  err.clear();
  CHECK_FALSE(t.d.AdvancedFilter(sh, list, 0, Rect{}, true, sh, yctest::Doc::Range("E1:F1"), false, &err));
  CHECK(t.T("E2").empty());
  t.Set("E1", "Px");
  t.Set("F1", "Bad");
  CHECK_FALSE(t.d.AdvancedFilter(sh, list, 0, Rect{}, true, sh, yctest::Doc::Range("E1:F1"), false, &err));
  CHECK(t.T("E2").empty());
  REQUIRE(t.d.AdvancedFilter(sh, list, 0, Rect{}, true, sh, yctest::Doc::Range("J1"), false, &err));
  CHECK(t.T("J1") == "Sym");
  CHECK(t.T("L4") == "3");
  t.Set("E1", "Qty");
  t.Set("F1", "Sym");
  REQUIRE(t.d.AdvancedFilter(sh, list, 0, Rect{}, true, sh, yctest::Doc::Range("E1:F1"), false, &err));
  CHECK(t.T("E2") == "3");
  CHECK(t.T("F2") == "a");
}

TEST_CASE("feature walk f8-33: an AutoFilter set over an Advanced Filter in place starts from every row") {
  // Excel 16 (measured 2026-12-10): rows 4 and 6 the Advanced Filter hid come back, only Qty 1 and 2 are hidden
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[6][2] = {{"Sym", "Qty"}, {"a", "3"}, {"b", "1"}, {"a", "9"}, {"b", "2"}, {"a", "3"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  std::string err;
  REQUIRE(t.d.AdvancedFilter(sh, Rect{0, 0, 5, 0}, 0, Rect{}, false, sh, Rect{}, true, &err));
  REQUIRE(t.d.S(sh)->rows->IsHidden(3));
  REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 5, 1}));
  yc::model::FilterColumn fc;
  fc.field = 1;
  fc.kind = 2;
  fc.crit1 = ">2";
  t.d.SetFilterColumn(sh, fc);
  const auto* s = t.d.S(sh);
  CHECK_FALSE(s->rows->IsHidden(1));
  CHECK(s->rows->IsHidden(2));
  CHECK_FALSE(s->rows->IsHidden(3));
  CHECK(s->rows->IsHidden(4));
  CHECK_FALSE(s->rows->IsHidden(5));
}

TEST_CASE("feature walks f3-18, f3-23: Flash Fill writes texts for a text example and takes a lowercased initial") {
  // Excel 16 (measured 2026-12-10): '906 from Smith-906 gives the text 058 for Chen-058; alee from Ann Lee gives bwang
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* codes[5] = {"Smith-906", "Smith-766", "Chen-058", "Ng-678", "Ng-114"};
  for (uint32_t r = 0; r < 5; ++r) t.d.SetInput(sh, r, 0, codes[r]);
  t.d.SetInput(sh, 0, 1, "'906");
  std::string err;
  REQUIRE(t.d.FlashFill(sh, 1, 1, &err) == 4);
  CHECK(t.V("B3").IsString());
  CHECK(t.T("B3") == "058");
  yctest::Doc u;
  const uint32_t us = u.sheet();
  const char* names[5] = {"Ann Lee", "Bob Wang", "Carl Chen", "Dee Ng", "Eve Smith"};
  for (uint32_t r = 0; r < 5; ++r) u.d.SetInput(us, r, 0, names[r]);
  u.d.SetInput(us, 0, 1, "alee");
  REQUIRE(u.d.FlashFill(us, 1, 1, &err) == 4);
  CHECK(u.T("B2") == "bwang");
  CHECK(u.T("B5") == "esmith");
  u.d.SetInput(us, 0, 2, "al");
  REQUIRE(u.d.FlashFill(us, 1, 2, &err) == 4);
  CHECK(u.T("C2") == "bw");
}

TEST_CASE("feature walk f8-3: Advanced Filter names its list and criteria, and a later one without criteria reuses them") {
  // Excel 16 (measured 2026-12-10): _FilterDatabase and Criteria for the sheet; Unique alone then shows only a,1
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[5][2] = {{"Sym", "Qty"}, {"a", "1"}, {"b", "5"}, {"a", "1"}, {"c", "3"}};
  for (uint32_t r = 0; r < 5; ++r) {
    for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  t.Set("F1", "Sym");
  t.Set("F2", "a");
  std::string err;
  REQUIRE(t.d.AdvancedFilter(sh, Rect{0, 0, 4, 1}, sh, yctest::Doc::Range("F1:F2"), false, sh, Rect{}, false, &err));
  bool db = false, crit = false;
  for (const auto& n : *t.d.wb().names) {
    if (n.sheet_scope != static_cast<int32_t>(sh)) continue;
    db = db || (n.name == "_FilterDatabase" && n.hidden);
    crit = crit || (n.name == "Criteria" && n.refers_to.find("$F$1:$F$2") != std::string::npos);
  }
  CHECK(db);
  CHECK(crit);
  t.d.ShowAllData(sh);
  REQUIRE(t.d.AdvancedFilter(sh, Rect{0, 0, 4, 1}, 0, Rect{}, false, sh, Rect{}, true, &err));
  const auto* s = t.d.S(sh);
  CHECK_FALSE(s->rows->IsHidden(1));
  CHECK(s->rows->IsHidden(2));
  CHECK(s->rows->IsHidden(3));
  CHECK(s->rows->IsHidden(4));
}

TEST_CASE("finder f18-15: Advanced Filter reads a criterion written as a formula by its value") {
  // Excel 16 (measured 2026-12-12): ="<"&190 under Close copies the rows under 190
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[4][2] = {{"Sym", "Close"}, {"AAPL", "185.5"}, {"MSFT", "370"}, {"TSMC", "112"}};
  for (uint32_t r = 0; r < 4; ++r) {
    for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  t.d.SetInput(sh, 0, 7, "Close");
  t.d.SetInput(sh, 1, 7, "=\"<\"&190");  // not calculated yet
  std::string err;
  REQUIRE(t.d.AdvancedFilter(sh, Rect{0, 0, 3, 1}, sh, yctest::Doc::Range("H1:H2"), true, sh, yctest::Doc::Range("J1"), false, &err));
  CHECK(t.T("J2") == "AAPL");
  CHECK(t.T("J3") == "TSMC");
  CHECK(t.T("J4").empty());
}

TEST_CASE("finder f22-1: Flash Fill never fills cells under a data validation rule") {
  // Excel 16 (measured 2026-12-12): FlashFill over a validated column raises and writes nothing
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* a[4] = {"AAPL x", "QQQ y", "RRR z", "TSMC w"};
  for (uint32_t r = 0; r < 4; ++r) t.d.SetInput(sh, r + 1, 0, a[r]);
  yc::model::DvRule dv;
  dv.type = yc::model::DvType::List;
  dv.formula1 = "AAPL,MSFT,TSMC";
  t.d.SetValidation(sh, yctest::Doc::Range("B2:B7"), dv);
  t.d.SetInput(sh, 1, 1, "AAPL");
  std::string err;
  std::vector<std::pair<uint32_t, std::string>> got;
  CHECK(t.d.FlashFill(sh, 2, 1, &err, &got, true) == 0);  // no preview
  CHECK(got.empty());
  CHECK(t.d.FlashFill(sh, 2, 1, &err) == 0);  // nor a fill
  CHECK_FALSE(err.empty());
  CHECK(t.V("B3").IsEmpty());
}

TEST_CASE("finder f22-8: Flash Fill never fills parameter cells") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* a[4] = {"x5", "x50", "x7", "x9000"};
  for (uint32_t r = 0; r < 4; ++r) t.d.SetInput(sh, r + 1, 0, a[r]);
  t.d.SetInput(sh, 1, 1, "5");
  std::string err;
  std::vector<std::pair<uint32_t, std::string>> got;
  REQUIRE(t.d.FlashFill(sh, 2, 1, &err, &got, true) > 0);  // a pattern it fills without the parameters
  got.clear();
  for (uint32_t r = 1; r <= 4; ++r) {
    yc::model::ParameterDef p;
    p.sheet = sh;
    p.row = r;
    p.col = 1;
    p.name = "p" + std::to_string(r);
    std::string e;
    REQUIRE(t.d.SetParameter(p, &e));
  }
  CHECK(t.d.FlashFill(sh, 2, 1, &err, &got, true) == 0);
  CHECK(got.empty());
}

TEST_CASE("finder f23-9: rows, columns and cells shifted through a data table are refused") {
  // Excel 16 (measured 2026-12-12): "Cannot change part of a data table"
  auto made = [](yctest::Doc& t) {
    t.Set("B2", "3");
    t.Set("F1", "=B2*2");
    t.Set("E2", "1");
    t.Set("E3", "2");
    t.Set("E4", "3");
    std::string err;
    const yc::core::CellPos in{1, 1};
    REQUIRE(t.d.AddDataTable(t.sheet(), yctest::Doc::Range("E1:F4"), nullptr, &in, &err));
  };
  {
    yctest::Doc t;
    made(t);
    t.d.InsertRows(t.sheet(), 1, 1);
    CHECK(t.d.S(t.sheet())->data_tables->front().rect == yctest::Doc::Range("E1:F4"));
    t.d.DeleteRows(t.sheet(), 2, 1);
    CHECK(t.d.S(t.sheet())->data_tables->front().rect == yctest::Doc::Range("E1:F4"));
    t.d.InsertCols(t.sheet(), 5, 1);
    CHECK(t.d.S(t.sheet())->data_tables->front().rect == yctest::Doc::Range("E1:F4"));
    t.d.InsertRows(t.sheet(), 0, 1);  // above it: it moves
    CHECK(t.d.S(t.sheet())->data_tables->front().rect == yctest::Doc::Range("E2:F5"));
  }
}
