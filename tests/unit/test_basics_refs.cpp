// SPDX-License-Identifier: Apache-2.0
// References at a range's edge, as Excel adjusts them (measured: tests/data/excel_basics_measured.json, the edge_ and
// delete_up / cut_ cases): cells deleted with a shift trim a range whose edge they hold whole, and a cut that moves a
// range's edge moves that edge; cell formulas, defined names and the rules' formulas follow alike.
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

using yc::core::Rect;

namespace {

// A1:F10 hold numbers (10 * row + column), the formulas sit far from them
void Fill(yctest::Doc& t) {
  for (int r = 1; r <= 10; ++r) {
    for (int c = 0; c < 6; ++c) {
      const std::string a1 = std::string(1, static_cast<char>('A' + c)) + std::to_string(r);
      t.Set(a1.c_str(), std::to_string(10 * r + c + 1));
    }
  }
}

std::string Name(yctest::Doc& t, const char* name) {
  const auto* n = t.d.FindName(name, t.sheet());
  return n ? n->refers_to : "(none)";
}

// a rule on J1 whose formula reads a range, and a validation on K1 reading it too
void AddRules(yctest::Doc& t, const std::string& formula) {
  yc::model::CfRule cf;
  cf.type = yc::model::CfType::Expression;
  cf.formula1 = formula;
  cf.ranges = {Rect::Cell(0, 9)};
  t.d.AddCondFormat(t.sheet(), cf);
  yc::model::DvRule dv;
  dv.type = yc::model::DvType::Custom;
  dv.formula1 = formula;
  t.d.SetValidation(t.sheet(), Rect::Cell(0, 10), dv);
}
std::string CfFormula(yctest::Doc& t) { return t.d.S(t.sheet())->cond_formats->front().formula1; }
std::string DvFormula(yctest::Doc& t) { return t.d.S(t.sheet())->validations->front().formula1; }

bool Move(yctest::Doc& t, const Rect& src, uint32_t dst_sheet, uint32_t r, uint32_t c) {
  t.d.Begin("Move");
  const bool ok = t.d.MoveCells(t.sheet(), src, dst_sheet, r, c);
  t.d.Commit();
  t.d.Recalc();
  return ok;
}

}  // namespace

TEST_CASE("Basics: cells deleted with a shift up trim a range whose edge columns they hold whole") {
  yctest::Doc t;
  Fill(t);
  t.Set("H20", "=SUM(B2:C3)");     // its first column deleted whole: C2:C3
  t.Set("H21", "=SUM(A2:B3)");     // its last column: A2:A3
  t.Set("H22", "=SUM(B1:C3)");     // B1 stays: kept as it is
  t.Set("H23", "=SUM($B$2:$D$3)");  // absolute too: $C$2:$D$3
  t.Set("H24", "=SUM(2:2)");       // whole rows keep their text
  t.Set("H25", "=SUM(B3:B6)");     // inside the band: shifts as before (B2:B2)
  REQUIRE(t.d.AddName("NA", "=Sheet1!$B$2:$C$3"));
  AddRules(t, "SUM($B$2:$C$3)>0");
  t.d.DeleteCells(t.sheet(), Rect{1, 1, 4, 1}, true);  // B2:B5, shift up
  t.d.Recalc();
  CHECK(t.F("H20") == "=SUM(C2:C3)");
  CHECK(t.N("H20") == 23 + 33);
  CHECK(t.F("H21") == "=SUM(A2:A3)");
  CHECK(t.F("H22") == "=SUM(B1:C3)");
  CHECK(t.F("H23") == "=SUM($C$2:$D$3)");
  CHECK(t.F("H24") == "=SUM(2:2)");
  CHECK(t.F("H25") == "=SUM(B2:B2)");
  CHECK(Name(t, "NA") == "Sheet1!$C$2:$C$3");
  CHECK(CfFormula(t) == "SUM($C$2:$C$3)>0");
  CHECK(DvFormula(t) == "SUM($C$2:$C$3)>0");
  // the last columns of a range (D2:D3 of B2:D3)
  yctest::Doc u;
  Fill(u);
  u.Set("H20", "=SUM(B2:D3)");
  u.d.DeleteCells(u.sheet(), Rect{1, 3, 2, 3}, true);  // D2:D3, shift up
  u.d.Recalc();
  CHECK(u.F("H20") == "=SUM(B2:C3)");
  CHECK(u.N("H20") == 22 + 23 + 32 + 33);
}

TEST_CASE("Basics: cells deleted with a shift left trim a range whose edge rows they hold whole") {
  yctest::Doc t;
  Fill(t);
  t.Set("H20", "=SUM(B3:D4)");  // row 3 deleted whole within B:D: B4:D4
  t.Set("H21", "=SUM(B1:C3)");  // its last rows: B1:C1
  t.Set("H22", "=SUM(B1:D4)");  // only its middle: kept
  t.Set("H23", "=SUM(B:D)");    // whole columns keep their text
  REQUIRE(t.d.AddName("ND", "=Sheet1!$B$3:$D$4"));
  AddRules(t, "SUM($B$3:$D$4)>0");
  t.d.DeleteCells(t.sheet(), Rect{1, 1, 2, 3}, false);  // B2:D3, shift left
  t.d.Recalc();
  CHECK(t.F("H20") == "=SUM(B4:D4)");
  CHECK(t.N("H20") == 42 + 43 + 44);
  CHECK(t.F("H21") == "=SUM(B1:C1)");
  CHECK(t.F("H22") == "=SUM(B1:D4)");
  CHECK(t.F("H23") == "=SUM(B:D)");
  CHECK(Name(t, "ND") == "Sheet1!$B$4:$D$4");
  CHECK(CfFormula(t) == "SUM($B$4:$D$4)>0");
  CHECK(DvFormula(t) == "SUM($B$4:$D$4)>0");
  // undo puts the texts back
  yctest::Doc u;
  Fill(u);
  u.Set("H20", "=SUM(B2:C3)");
  const size_t depth = u.d.UndoDepth();
  u.d.Begin("Delete");
  u.d.DeleteCells(u.sheet(), Rect{1, 1, 4, 1}, true);
  u.d.Commit();
  REQUIRE(u.d.UndoDepth() == depth + 1);
  u.d.Recalc();
  CHECK(u.F("H20") == "=SUM(C2:C3)");
  REQUIRE(u.d.Undo());
  u.d.Recalc();
  CHECK(u.F("H20") == "=SUM(B2:C3)");
}

TEST_CASE("Basics: a cut that moves a range's whole edge along it moves that edge") {
  yctest::Doc t;
  Fill(t);
  t.Set("H20", "=SUM(B2:B5)");     // B2 to B3: B3:B5
  t.Set("H21", "=SUM($B$2:$B$5)");
  t.Set("H22", "=SUM(B2:C5)");     // B2 isn't a whole edge of it: kept
  t.Set("H23", "=SUM(B1:B3)");     // B2 in its middle, B3 written over inside it: kept
  REQUIRE(t.d.AddName("NB", "=Sheet1!$B$2:$B$5"));
  AddRules(t, "SUM($B$2:$B$5)>0");
  REQUIRE(Move(t, Rect::Cell(1, 1), t.sheet(), 2, 1));  // B2 -> B3
  CHECK(t.F("H20") == "=SUM(B3:B5)");
  CHECK(t.N("H20") == 22 + 42 + 52);  // B3 holds the 22 of B2 now
  CHECK(t.F("H21") == "=SUM($B$3:$B$5)");
  CHECK(t.F("H22") == "=SUM(B2:C5)");
  CHECK(t.F("H23") == "=SUM(B1:B3)");
  CHECK(Name(t, "NB") == "Sheet1!$B$3:$B$5");
  CHECK(CfFormula(t) == "SUM($B$3:$B$5)>0");
  CHECK(DvFormula(t) == "SUM($B$3:$B$5)>0");
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.F("H20") == "=SUM(B2:B5)");
  CHECK(Name(t, "NB") == "Sheet1!$B$2:$B$5");
}

TEST_CASE("Basics: a cut edge moved outward stretches the range; sideways or past its other edge it stays") {
  {
    yctest::Doc t;
    Fill(t);
    t.Set("H20", "=SUM(B2:B4)");  // its last row to B9: B2:B9
    t.Set("H21", "=SUM(B2:B5)");  // B4 in its middle: kept
    REQUIRE(Move(t, Rect::Cell(3, 1), t.sheet(), 8, 1));
    CHECK(t.F("H20") == "=SUM(B2:B9)");
    CHECK(t.F("H21") == "=SUM(B2:B5)");
  }
  {
    yctest::Doc t;
    Fill(t);
    t.Set("H20", "=SUM(B2:D3)");  // D2:D5 to H2: its last column goes along, B2:H3
    REQUIRE(t.d.AddName("NC", "=Sheet1!$B$2:$D$3"));
    REQUIRE(Move(t, Rect{1, 3, 4, 3}, t.sheet(), 1, 7));
    CHECK(t.F("H20") == "=SUM(B2:H3)");
    CHECK(Name(t, "NC") == "Sheet1!$B$2:$H$3");
  }
  {
    yctest::Doc t;
    Fill(t);
    t.Set("H20", "=SUM(B2:B5)");
    REQUIRE(Move(t, Rect::Cell(1, 1), t.sheet(), 1, 8));  // B2 -> I2: sideways
    CHECK(t.F("H20") == "=SUM(B2:B5)");
    REQUIRE(Move(t, Rect::Cell(1, 8), t.sheet(), 1, 1));  // back
    REQUIRE(Move(t, Rect::Cell(1, 1), t.sheet(), 6, 1));  // B2 -> B7: past B5
    CHECK(t.F("H20") == "=SUM(B2:B5)");
  }
  {
    yctest::Doc t;
    Fill(t);
    t.Set("H20", "=SUM(B2:B5)");  // B2 -> B5, onto its last cell: B3:B5
    REQUIRE(Move(t, Rect::Cell(1, 1), t.sheet(), 4, 1));
    CHECK(t.F("H20") == "=SUM(B3:B5)");
  }
}

TEST_CASE("Basics: cells written over at a range's edge by a block reaching past it leave the range") {
  yctest::Doc t;
  Fill(t);
  t.Set("H20", "=SUM(B5:B9)");  // B4:B5 written over: B6:B9
  t.Set("H21", "=SUM(B3:B6)");  // its first row moves to B5, B4 written over: B5:B6
  t.Set("H22", "=SUM(B2:B5)");  // its first rows move to B4:B5: B4:B5
  t.Set("H23", "=SUM(B1:B3)");  // its last rows move out to B4:B5: B1:B5
  t.Set("H24", "=SUM(B4:B5)");  // written over whole: #REF!
  REQUIRE(Move(t, Rect{1, 1, 2, 1}, t.sheet(), 3, 1));  // B2:B3 -> B4:B5
  CHECK(t.F("H20") == "=SUM(B6:B9)");
  CHECK(t.F("H21") == "=SUM(B5:B6)");
  CHECK(t.F("H22") == "=SUM(B4:B5)");
  CHECK(t.F("H23") == "=SUM(B1:B5)");
  CHECK(t.F("H24") == "=SUM(#REF!)");
  // written over inside it, by cells from outside: kept (B5 -> B4 leaves B2:B4)
  yctest::Doc u;
  Fill(u);
  u.Set("H20", "=SUM(B2:B4)");
  REQUIRE(Move(u, Rect::Cell(4, 1), u.sheet(), 3, 1));
  CHECK(u.F("H20") == "=SUM(B2:B4)");
}

TEST_CASE("Basics: a range's edge cut to another sheet leaves it; whole rows and columns move their edges") {
  {
    yctest::Doc t;
    Fill(t);
    const uint32_t other = t.d.AddSheet("Other");
    t.Set("H20", "=SUM(B2:B5)");
    t.Set("H21", "=SUM(B2:F2)");
    REQUIRE(t.d.AddName("NB", "=Sheet1!$B$2:$B$5"));
    REQUIRE(Move(t, Rect::Cell(1, 1), other, 9, 7));  // B2 -> Other!H10
    CHECK(t.F("H20") == "=SUM(B3:B5)");
    CHECK(t.F("H21") == "=SUM(C2:F2)");
    CHECK(Name(t, "NB") == "Sheet1!$B$3:$B$5");
  }
  {
    yctest::Doc t;
    Fill(t);
    t.Set("H20", "=SUM(2:2)");    // moved whole: 12:12
    t.Set("H21", "=SUM(B1:D2)");  // its last row: B1:D12
    t.Set("H22", "=SUM(2:3)");    // its first row past its last: kept
    const uint32_t last = yc::core::kMaxCols - 1;
    REQUIRE(Move(t, Rect{1, 0, 1, last}, t.sheet(), 11, 0));  // row 2 -> row 12
    CHECK(t.F("H20") == "=SUM(12:12)");
    CHECK(t.F("H21") == "=SUM(B1:D12)");
    CHECK(t.F("H22") == "=SUM(2:3)");
  }
  {
    yctest::Doc t;
    Fill(t);
    t.Set("H20", "=SUM(B:D)");    // its last column: B:F
    t.Set("H21", "=SUM(B2:D3)");  // B2:F3
    t.Set("H22", "=SUM(A:B)");    // kept
    REQUIRE(Move(t, Rect{0, 3, yc::core::kRowEnd, 3}, t.sheet(), 0, 5));  // D:D (open-ended, as Python sends it) -> F:F
    CHECK(t.N("F2") == 24);
    CHECK(t.V("D2").IsEmpty());
    CHECK(t.F("H20") == "=SUM(B:F)");
    CHECK(t.F("H21") == "=SUM(B2:F3)");
    CHECK(t.F("H22") == "=SUM(A:B)");
  }
}

TEST_CASE("finder f23-2: a rule whose first row is deleted is read at the row that comes up") {
  // Excel 16 (measured 2026-12-12)
  auto rule = [](yctest::Doc& t, const char* f, const char* range) {
    yc::model::CfRule cf;
    cf.type = yc::model::CfType::Expression;
    cf.formula1 = f;
    cf.ranges = {yctest::Doc::Range(range)};
    t.d.AddCondFormat(t.sheet(), cf);
    yc::model::DvRule dv;
    dv.type = yc::model::DvType::Custom;
    dv.formula1 = f;
    t.d.SetValidation(t.sheet(), yctest::Doc::Range(range), dv);
  };
  {
    yctest::Doc t;
    rule(t, "=$B2>$C2", "B2:B5");
    t.d.DeleteRows(t.sheet(), 1, 1);
    CHECK(t.d.S(t.sheet())->cond_formats->front().formula1 == "=$B2>$C2");
    CHECK(t.d.S(t.sheet())->validations->front().formula1 == "=$B2>$C2");
  }
  {
    yctest::Doc t;
    rule(t, "=B2>AVERAGE($B$2:$B$5)", "B2:B5");
    t.d.DeleteRows(t.sheet(), 1, 1);
    CHECK(t.d.S(t.sheet())->cond_formats->front().formula1 == "=B2>AVERAGE($B$2:$B$4)");
  }
  {
    yctest::Doc t;
    rule(t, "=$B2>$C2", "B2:B5");
    t.d.DeleteCells(t.sheet(), yctest::Doc::Range("B2"), true);
    CHECK(t.d.S(t.sheet())->cond_formats->front().formula1 == "=$B2>$C3");
  }
  {
    yctest::Doc t;
    rule(t, "=H2<$B$2", "H2:H5");
    t.d.DeleteRows(t.sheet(), 1, 1);
    CHECK(t.d.S(t.sheet())->validations->front().formula1 == "=H2<#REF!");
  }
}

TEST_CASE("finder f23-1: a name whose range mixes $ between its ends is #REF! when an absolute end is deleted") {
  // Excel 16 (measured 2026-12-12)
  auto after = [](const char* refers, bool rows, uint32_t at) {
    yctest::Doc t;
    const std::string sheet = t.d.S(t.sheet())->name;
    std::string err;
    REQUIRE(t.d.AddName("mx", "=" + sheet + "!" + refers, -1, &err));
    if (rows) t.d.DeleteRows(t.sheet(), at, 1);
    else t.d.DeleteCols(t.sheet(), at, 1);
    const std::string got = t.d.wb().names->front().refers_to;
    return got.substr(got.find('!') + 1);
  };
  CHECK(after("$B2:B$5", true, 4) == "#REF!");
  CHECK(after("$B$2:B5", true, 1) == "#REF!");
  CHECK(after("$B$2:$D2", false, 3) == "#REF!");
  CHECK(after("B$2:B$5", true, 4) == "B$2:B$4");
  CHECK(after("$B2:$D2", false, 3) == "$B2:$C2");
  CHECK(after("$B2:B$5", true, 1) == "$B2:B$4");
}

TEST_CASE("finder f19-17: a reference pushed past the last row by an inserted row is #REF! at once") {
  // Excel 16 (measured 2026-12-12): =#REF! in A2, and what reads it #REF!
  yctest::Doc t;
  t.Set("A1", "=A1048576");
  t.Set("C1", "=A1+1");
  t.d.Recalc();
  t.d.InsertRows(t.sheet(), 0, 1);
  t.d.Recalc();
  CHECK(t.V("A2").IsError());
  CHECK(t.V("C2").IsError());
}

TEST_CASE("finder f23-7: deleting all the print-title rows clears the title columns too") {
  // Excel 16 (measured 2026-12-12): one Print_Titles name holds both
  auto titled = [](yctest::Doc& t) {
    t.d.UpdatePageSetup(t.sheet(), [](yc::model::PageSetup& ps) {
      ps.has_title_rows = true, ps.title_r0 = 0, ps.title_r1 = 1;
      ps.has_title_cols = true, ps.title_c0 = 0, ps.title_c1 = 0;
    });
  };
  {
    yctest::Doc t;
    titled(t);
    t.d.DeleteRows(t.sheet(), 0, 2);
    CHECK_FALSE(t.d.S(t.sheet())->page_setup->has_title_rows);
    CHECK_FALSE(t.d.S(t.sheet())->page_setup->has_title_cols);
  }
  {
    yctest::Doc t;
    titled(t);
    t.d.DeleteRows(t.sheet(), 0, 1);
    CHECK(t.d.S(t.sheet())->page_setup->has_title_rows);
    CHECK(t.d.S(t.sheet())->page_setup->title_r1 == 0);
    CHECK(t.d.S(t.sheet())->page_setup->has_title_cols);
  }
}

TEST_CASE("finder f23-3: cells shifted through a rule that reads another column split it") {
  // Excel 16 (measured 2026-12-12)
  auto rules = [](yctest::Doc& t) {
    std::vector<std::string> out;
    for (const auto& r : *t.d.S(t.sheet())->cond_formats) {
      std::string a;
      for (const auto& x : r.ranges) a += (a.empty() ? "" : ",") + yc::core::RectA1(x);
      out.push_back(r.formula1 + " " + a);
    }
    return out;
  };
  auto add = [](yctest::Doc& t, const char* f) {
    yc::model::CfRule cf;
    cf.type = yc::model::CfType::Expression;
    cf.formula1 = f;
    cf.ranges = {yctest::Doc::Range("B2:B5")};
    t.d.AddCondFormat(t.sheet(), cf);
  };
  {
    yctest::Doc t;
    add(t, "=$B2>$C2");
    t.d.InsertCells(t.sheet(), yctest::Doc::Range("B3"), true);
    CHECK(rules(t) == std::vector<std::string>{"=$B2>$C2 B2:B3", "=$B4>$C3 B4:B6"});
  }
  {
    yctest::Doc t;
    add(t, "=$B2>$C2");
    t.d.DeleteCells(t.sheet(), yctest::Doc::Range("B3"), true);
    CHECK(rules(t) == std::vector<std::string>{"=$B2>$C2 B2", "=$B3>$C4 B3:B4"});
  }
  {
    yctest::Doc t;
    add(t, "=B2>0");  // reads its own column only: one rule
    t.d.InsertCells(t.sheet(), yctest::Doc::Range("B3"), true);
    CHECK(rules(t).size() == 1);
  }
}

TEST_CASE("finder f24-3: whole rows inserted or deleted inside a rule that reads the next row split it") {
  // Excel 16 (measured 2026-12-12)
  auto rules = [](yctest::Doc& t) {
    std::vector<std::string> out;
    for (const auto& r : *t.d.S(t.sheet())->cond_formats) {
      std::string a;
      for (const auto& x : r.ranges) a += (a.empty() ? "" : ",") + yc::core::RectA1(x);
      out.push_back(r.formula1 + " " + a);
    }
    return out;
  };
  auto add = [](yctest::Doc& t, const char* f, const char* range) {
    yc::model::CfRule cf;
    cf.type = yc::model::CfType::Expression;
    cf.formula1 = f;
    cf.ranges = {yctest::Doc::Range(range)};
    t.d.AddCondFormat(t.sheet(), cf);
  };
  {
    yctest::Doc t;
    add(t, "=A1>A2", "A1:A6");
    t.d.InsertRows(t.sheet(), 3, 1);
    CHECK(rules(t) == std::vector<std::string>{"=A1>A2 A1:A2,A5:A7", "=A3>A5 A3:A4"});
  }
  {
    yctest::Doc t;
    add(t, "=A1>A2", "A1:A6");
    t.d.DeleteRows(t.sheet(), 3, 1);
    CHECK(rules(t) == std::vector<std::string>{"=A1>A2 A1:A2,A4:A5", "=A3>#REF! A3"});
  }
  {
    yctest::Doc t;
    add(t, "=A2>A1", "A1:A6");
    t.d.InsertRows(t.sheet(), 3, 1);
    CHECK(rules(t) == std::vector<std::string>{"=A2>A1 A1:A2,A5:A7", "=A5>A3 A3:A4"});
  }
  {
    // a rule reading its own row only stays one rule
    yctest::Doc t;
    add(t, "=A1>$B$1", "A1:A6");
    t.d.InsertRows(t.sheet(), 3, 1);
    CHECK(rules(t) == std::vector<std::string>{"=A1>$B$1 A1:A7"});
  }
}
