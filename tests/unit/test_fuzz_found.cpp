// SPDX-License-Identifier: Apache-2.0
// Problems tests/fuzz/doc_fuzz.cpp found, each cut down to the steps that still show it (yc_doc_fuzz --replay FILE
// --minimize) and kept here so they stay fixed.
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "io/content_dump.h"
#include "io/xlsx.h"
#include "io/ycg.h"

#include <string>

namespace model = yc::model;
using yc::core::Rect;

namespace {

std::string Dump(const yctest::Doc& t) { return yc::io::ContentDump(t.d.wb()); }

// the members of each sheet that differ between two versions (the dump keeps a checksum of the sheet's chunk only)
std::string SheetDiff(const model::Workbook& a, const model::Workbook& b) {
  std::string out;
  for (size_t i = 0; i < a.sheets.size() && i < b.sheets.size(); ++i) {
    const model::Sheet& x = *a.sheets[i];
    const model::Sheet& y = *b.sheets[i];
    auto note = [&](bool same, const char* what) {
      if (!same) out += x.name + "." + what + " ";
    };
    if (!(*x.merges == *y.merges)) {
      out += x.name + ".merges (";
      for (const Rect& m : *x.merges) out += yc::core::RectA1(m) + " ";
      out += "vs ";
      for (const Rect& m : *y.merges) out += yc::core::RectA1(m) + " ";
      out += ") ";
    }
    note(*x.row_styles == *y.row_styles, "row_styles");
    note(*x.col_styles == *y.col_styles, "col_styles");
    note(*x.cond_formats == *y.cond_formats, "cond_formats");
    note(*x.validations == *y.validations, "validations");
    note(*x.autofilter == *y.autofilter, "autofilter");
    note(*x.spills == *y.spills, "spills");
    note(*x.tables == *y.tables, "tables");
    note(*x.notes == *y.notes, "notes");
    note(*x.links == *y.links, "links");
    note(*x.rich == *y.rich, "rich");
    note(*x.ignored_errors == *y.ignored_errors, "ignored_errors");
    note(*x.protection == *y.protection, "protection");
    note(*x.page_setup == *y.page_setup, "page_setup");
    note(x.has_used == y.has_used && x.used == y.used, "used");
    note(x.row_limit == y.row_limit, "row_limit");
  }
  return out;
}

// one user step, checked as doc_fuzz checks it: Undo gives back what was there, Redo what the step made
template <class Fn>
void CheckStep(yctest::Doc& t, Fn&& step) {
  const std::string before = Dump(t);
  const model::Workbook wb_before = t.d.wb();
  t.d.Begin("step");
  step();
  t.d.Commit();
  t.d.Recalc();
  const std::string after = Dump(t);
  const model::Workbook wb_after = t.d.wb();
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  {
    INFO("after Undo, these differ: " << SheetDiff(wb_before, t.d.wb()));
    CHECK(Dump(t) == before);
  }
  REQUIRE(t.d.Redo());
  t.d.Recalc();
  INFO("after Redo, these differ: " << SheetDiff(wb_after, t.d.wb()));
  CHECK(Dump(t) == after);
}

}  // namespace

TEST_CASE("doc_fuzz seed 23: an array that spills over the cells it reads is a circular reference, the first time as after Redo") {
  // Rate is relative (no $): read from D3 it is E3:F3, where =Rate*2 spills
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  model::NameDef rate;
  rate.name = "Rate";
  rate.refers_to = "=Sheet1!$B$2";
  REQUIRE(t.d.DefineName(rate));
  t.d.ClearUndo();
  SECTION("each step undone and redone, as the fuzzer does") {
    CheckStep(t, [&] { t.d.InsertRows(data, 10, 2); });
    CheckStep(t, [&] { REQUIRE(t.d.SetArrayFormula(sh, Rect{10, 1, 11, 1}, "A1:B3*2")); });
    CheckStep(t, [&] {
      model::NameDef n = rate;
      n.refers_to = "=Sheet1!B1:C1";
      REQUIRE(t.d.DefineName(n));
    });
    CheckStep(t, [&] { t.d.SetInput(sh, 2, 3, "=Rate*2"); });
  }
  SECTION("without the array") {
    CheckStep(t, [&] {
      model::NameDef n = rate;
      n.refers_to = "=Sheet1!B1:C1";
      REQUIRE(t.d.DefineName(n));
    });
    CheckStep(t, [&] { t.d.SetInput(sh, 2, 3, "=Rate*2"); });
  }
}

TEST_CASE("doc_fuzz seed 102: Undo of a clear next to cells shifted up through merged areas") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  const uint32_t text = t.d.wb_mut().styles.mut().InternString("@");
  t.d.ClearUndo();
  CheckStep(t, [&] { t.d.Merge(data, Rect{3, 2, 5, 3}); });           // C4:D6
  CheckStep(t, [&] { t.d.DeleteRows(data, 10, 1); });
  CheckStep(t, [&] { t.d.Paste(sh, 11, 4, t.d.Copy(sh, Rect{3, 3, 5, 3})); });  // D4:D6 to E12
  CheckStep(t, [&] { t.d.SetInput(sh, 6, 2, "Pear"); });
  CheckStep(t, [&] { t.d.ModifyStyle(data, Rect{0, 1, 2, 1}, [text](model::Style& s) { s.numfmt = text; }); });
  CheckStep(t, [&] { t.d.Merge(data, Rect{2, 4, 3, 4}); });           // E3:E4
  CheckStep(t, [&] { t.d.SetInput(sh, 11, 2, "TRUE"); });
  CheckStep(t, [&] { t.d.SetInput(data, 1, 0, "Pear"); });
  CheckStep(t, [&] { t.d.DeleteCells(data, Rect{5, 2, 7, 3}, true); });  // C6:D8, up
  CheckStep(t, [&] { t.d.ClearContents(data, Rect::Cell(4, 3)); });  // D5
}

TEST_CASE("doc_fuzz seed 112: an array formula over several cells of a table is refused, as in Excel") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B2", "h1");
  t.Set("C2", "h2");
  REQUIRE(t.d.AddTable(sh, Rect{1, 1, 2, 2}, true, "TableStyleMedium2") != 0);  // B2:C3
  std::string err;
  CHECK_FALSE(t.d.SetArrayFormula(sh, Rect{1, 2, 2, 2}, "{1;2}", &err));  // C2:C3, through the header
  CHECK(err == "Multi-cell array formulas aren't allowed in tables.");
  CHECK(t.d.S(sh)->spills->empty());
  CHECK(t.V("C2").str() == "h2");
  CHECK(t.d.SetArrayFormula(sh, Rect{5, 5, 6, 5}, "{1;2}", &err));  // F6:F7, outside it
  CHECK(t.d.SetArrayFormula(sh, Rect{2, 2, 2, 2}, "1+1", &err));    // one cell of the table: an ordinary formula there
}

TEST_CASE("Excel's random cases (rand_*): a sort moves formulas as a copy, but references to other sheets stay and ranges are cut at the edge") {
  // Excel 16, measured (probes of 2026-11-15; 40 of the 150 random sequences differed on a sort before)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t other = t.d.AddSheet("Other");
  for (const char* a : {"A1", "A2", "A3", "A4"}) t.Set(a, "1", other);
  t.Set("A1", "k");
  t.Set("A2", "3");  // goes to row 4
  t.Set("A3", "1");  // to row 2
  t.Set("A4", "2");  // to row 3
  t.Set("C2", "=A3");
  t.Set("E2", "=Other!A2");
  t.Set("F2", "=$A$2");
  t.Set("G2", "=A$2");
  t.Set("H4", "=A1");          // two rows up: past the top
  t.Set("D4", "=SUM(A1:A3)");  // one row up: A0:A2, cut to A1:A2
  t.Set("I4", "=SUM(A2:A3)");  // one row up: A1:A2
  // the app's frame holds a snapshot that shares the formula table: a formula the sort makes is added to a copy of it
  // (rand_147 lost =Other!A1+B3 to its value that way, only in a running YCGrid)
  const model::Workbook snapshot = t.d.wb();
  t.d.Sort(sh, Rect{0, 0, 3, 8}, {yc::engine::SortKey{0}}, true);
  CHECK(t.F("C4") == "=A5");
  CHECK(t.F("E4") == "=Other!A2");
  CHECK(t.F("F4") == "=$A$2");
  CHECK(t.F("G4") == "=A$2");
  CHECK(t.F("H3") == "=#REF!");
  CHECK(t.F("D3") == "=SUM(A1:A2)");
  CHECK(t.F("I3") == "=SUM(A1:A2)");
}

TEST_CASE("feature walks f3-3, f8-5: Remove Duplicates compares General numbers by their exact values") {
  // Excel 16, measured 2026-12-10: =0.1+0.2 and 0.3 are two, =1/3 and 0.333333333333333 too; =0.3 and 0.3 are one
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "v");
  t.Set("A2", "=0.1+0.2");
  t.Set("A3", "0.3");
  t.Set("A4", "=0.3");
  t.Set("A5", "=1/3");
  t.Set("A6", "0.333333333333333");
  t.Set("A7", "=1+2^-48");
  t.Set("A8", "1");
  t.d.Recalc();
  CHECK(t.d.RemoveDuplicates(sh, Rect{0, 0, 7, 0}, {0}, true) == 1);
  CHECK(t.F("A2") == "=0.1+0.2");
  CHECK(t.T("A3") == "0.3");
  CHECK(t.F("A4") == "=1/3");
  CHECK(t.N("A5") == 0.333333333333333);
  CHECK(t.F("A6") == "=1+2^-48");
  CHECK(t.T("A7") == "1");
  CHECK(t.T("A8") == "");
}

TEST_CASE("feature walk f3-1: a sort cuts a range at the edge by its ends' places, not their written order") {
  // Excel 16, measured 2026-12-10 (data_diff seed 950): =SUM($A$1:A1) moved up a row is =SUM($A$1:A1), not #REF!
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "5");
  t.Set("A2", "1");
  t.Set("A3", "6");
  t.Set("B2", "=SUM($A$1:A1)");
  t.Set("C2", "=SUM(A$1:A1)");
  t.Set("D2", "=COUNT($A$1:A1)");
  t.Set("E2", "=SUM(A1:$A$1)");
  t.d.Sort(sh, Rect{0, 0, 2, 4}, {yc::engine::SortKey{0}}, false);
  CHECK(t.F("B1") == "=SUM($A$1:A1)");
  CHECK(t.F("C1") == "=SUM(A$1:A1)");
  CHECK(t.F("D1") == "=COUNT($A$1:A1)");
  CHECK(t.F("E1") == "=SUM(A1:$A$1)");
  yctest::Doc u;  // two rows up
  u.Set("A1", "5");
  u.Set("A2", "6");
  u.Set("A3", "1");
  u.Set("B3", "=SUM($A$1:A2)");
  u.d.Sort(u.sheet(), Rect{0, 0, 2, 1}, {yc::engine::SortKey{0}}, false);
  CHECK(u.F("B1") == "=SUM($A$1:A1)");
}

TEST_CASE("Excel's random cases (rand_103): arithmetic reads its operands left to right, each as a number") {
  yctest::Doc t;
  t.Set("A1", "=\"Qty\"*#REF!");
  CHECK(t.T("A1") == "#VALUE!");
  t.Set("A2", "=\"5\"*#N/A");  // text that reads as a number: the right side's error
  CHECK(t.T("A2") == "#N/A");
  t.Set("A3", "=#N/A*\"Qty\"");
  CHECK(t.T("A3") == "#N/A");
  t.Set("A4", "=\"Qty\"&#N/A");  // joining text reads no number
  CHECK(t.T("A4") == "#N/A");
  t.Set("A5", "=\"Qty\"=#N/A");
  CHECK(t.T("A5") == "#N/A");
}

TEST_CASE("A formula reading a relative name is calculated again when the cells the name reaches from it change") {
  yctest::Doc t;
  model::NameDef n;
  n.name = "Right1";
  n.refers_to = "=Sheet1!B1";  // relative: one column right of the cell that reads it
  REQUIRE(t.d.DefineName(n));
  REQUIRE(t.Set("D3", "=Right1"));
  CHECK(t.N("D3") == 0);
  REQUIRE(t.Set("E3", "5"));
  CHECK(t.N("D3") == 5);
  REQUIRE(t.Set("B1", "7"));  // what the name says from A1, not what D3 reads
  CHECK(t.N("D3") == 5);
}

TEST_CASE("doc_fuzz seed 247: a #SPILL! anchor brought back by Undo / Redo spills once the cell in its way goes") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto step = [&](const char* a1, const char* text) {  // one user step, with its Undo step
    t.d.Begin("type");
    REQUIRE(t.Set(a1, text));
    t.d.Commit();
    t.d.Recalc();
  };
  step("B6", "=TRANSPOSE(A1:B2)");
  step("C7", "$5");
  REQUIRE(t.V("B6").IsError());
  SECTION("Undo and Redo of the typing in the way") {
    REQUIRE(t.d.Undo());
    t.d.Recalc();
    CHECK(t.V("C7").IsNumber());  // the spill is back
    REQUIRE(t.d.Redo());
    t.d.Recalc();
    REQUIRE(t.V("B6").IsError());
  }
  SECTION("Redo of a structural step") {
    t.d.Begin("insert");
    t.d.InsertRows(sh, 20, 1);
    t.d.Commit();
    t.d.Recalc();
    REQUIRE(t.d.Undo());
    REQUIRE(t.d.Redo());
    t.d.Recalc();
    REQUIRE(t.V("B6").IsError());
  }
  SECTION("Undo of a step taken after it") {
    step("A20", "1");
    REQUIRE(t.d.Undo());
    t.d.Recalc();
    REQUIRE(t.V("B6").IsError());
  }
  // the cell in the way goes with its column: B6 spills over B6:C7 (A1:B2 is empty: zeros)
  t.d.DeleteCols(sh, 2, 1);
  t.d.Recalc();
  CHECK(t.V("B6").IsNumber());
  CHECK(t.V("C7").IsNumber());
  t.d.Recalc();
  CHECK(t.V("B6").IsNumber());
}

TEST_CASE("doc_fuzz seed 10030116: the parts of a Ctrl+Shift+Enter array paste as arrays, as Excel's (cse_ cases)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const char* a : {"A1", "B1", "A2", "B2", "A3", "B3"}) REQUIRE(t.Set(a, std::to_string(a[0] - 'A' + 1 + 2 * (a[1] - '1'))));
  REQUIRE(t.Set("C1", "7"));
  REQUIRE(t.Set("D1", "8"));
  REQUIRE(t.Set("C2", "9"));
  REQUIRE(t.Set("D2", "10"));
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A8:B10"), "A1:B3*2"));
  t.d.Recalc();
  auto array_at = [&](const char* a1) {
    uint32_t ar = 0, ac = 0;
    const auto p = yctest::Doc::P(a1);
    const model::SpillRange* sp = t.d.S(sh)->SpillAt(p.row, p.col, &ar, &ac);
    return sp && sp->cse ? yc::core::RectA1(sp->rect) : std::string();
  };
  auto copy = [&](const char* from, const char* to) {
    const auto p = yctest::Doc::P(to);
    t.d.Paste(sh, p.row, p.col, t.d.Copy(sh, yctest::Doc::Range(from)));
    t.d.Recalc();
  };
  SECTION("part of it: an array of the part's size, its formula moved from the array's first cell") {
    copy("A6:B8", "C7");  // A8:B8 lands in C9:D9
    CHECK(array_at("C9") == "C9:D9");
    CHECK(t.F("C9") == "=C2:D4*2");
    CHECK(t.N("C9") == 18);
    CHECK(t.N("D9") == 20);
    CHECK(t.V("C10").IsEmpty());
  }
  SECTION("one cell of it") {
    copy("B9", "D8");
    CHECK(array_at("D8") == "D8");
    CHECK(t.F("D8") == "=D1:E3*2");
    CHECK(t.N("D8") == 16);
  }
  SECTION("all of it") {
    copy("A8:B10", "D8");
    CHECK(array_at("E10") == "D8:E10");
    CHECK(t.F("D8") == "=D1:E3*2");
  }
  SECTION("the fill handle from its last row, and all of it dragged down") {
    t.d.AutoFill(sh, yctest::Doc::Range("A10:B10"), yctest::Doc::Range("A10:B12"));
    t.d.Recalc();
    CHECK(array_at("A11") == "A11:B11");
    CHECK(t.F("A12") == "=A5:B7*2");
    t.d.AutoFill(sh, yctest::Doc::Range("A8:B10"), yctest::Doc::Range("A8:B13"));
    t.d.Recalc();
    CHECK(array_at("B13") == "A11:B13");
    CHECK(t.F("A11") == "=A4:B6*2");
  }
  SECTION("the fill handle past the array's end: the part that fits, calculated (doc_fuzz seed 10040032)") {
    yctest::Doc u;
    const uint32_t us = u.sheet();
    REQUIRE(u.Set("A3", "164"));
    REQUIRE(u.d.SetArrayFormula(us, yctest::Doc::Range("A5:A6"), "A1:B3*2"));
    u.d.Recalc();
    const uint32_t dup = u.d.CopySheet(us);  // on a copy of the sheet, as the fuzzer found it
    u.d.Recalc();
    for (const uint32_t at : {us, dup}) {
      u.d.Begin("fill");
      u.d.AutoFill(at, yctest::Doc::Range("A5:A6"), yctest::Doc::Range("A5:A7"));
      u.d.Commit();
      u.d.Recalc();
      CHECK(u.F("A7", at) == "=A3:B5*2");
      CHECK(u.N("A7", at) == 328);
    }
  }
  SECTION("a fill down from its last row: an array a row") {
    t.d.FillDown(sh, yctest::Doc::Range("A10:B12"));
    t.d.Recalc();
    CHECK(array_at("B11") == "A11:B11");
    CHECK(t.F("A11") == "=A4:B6*2");
    CHECK(array_at("A12") == "A12:B12");
    CHECK(t.F("A12") == "=A5:B7*2");
  }
}

TEST_CASE("doc_fuzz seed 10090004: a table over any of a multi-cell array is refused, as in Excel; a one-cell array is taken in") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("C6:D7"), "A1:B3*2"));
  t.d.Recalc();
  std::string err;
  CHECK(t.d.AddTable(sh, yctest::Doc::Range("D7:E9"), true, "", &err) == 0);  // part of it
  CHECK(err == "Multi-cell array formulas aren't allowed in tables.");
  CHECK(t.d.AddTable(sh, yctest::Doc::Range("C6:D9"), true, "", &err) == 0);  // all of it
  CHECK(t.d.AddTable(sh, yctest::Doc::Range("D3:E6"), true, "", &err) == 0);  // its first row as the table's data
  CHECK(t.d.AddTable(sh, yctest::Doc::Range("F6:G9"), true, "", &err) != 0);  // beside it
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A12"), "A1:B3*2"));
  CHECK(t.d.AddTable(sh, yctest::Doc::Range("A11:B14"), true, "", &err) != 0);  // a one-cell array in its body
}

TEST_CASE("doc_fuzz seed 10040032: a range over an array of a copied sheet is read after Undo and Redo") {
  // Redo of a step put back a version and emptied the pending set, but left the copy's array in pending_spills_: every
  // range over its cells waited for a cell nobody calculated, and SUM over them stayed 0
  yctest::Doc t;
  const uint32_t data = t.d.AddSheet("Data");
  t.d.ClearUndo();
  t.d.SetInput(data, 2, 0, "164");
  CheckStep(t, [&] { t.d.SetArrayFormula(data, yctest::Doc::Range("A5:A6"), "A1:B3*2"); });
  uint32_t dup = 0;
  CheckStep(t, [&] { dup = t.d.CopySheet(data); });
  REQUIRE(t.Set("B1", "=SUM('Data (2)'!A3:B5)"));
  CHECK(t.N("B1") == 164);
  // and the fill handle over that array, each step undone and redone as the fuzzer found it
  CheckStep(t, [&] { t.d.AutoFill(dup, yctest::Doc::Range("A5:A6"), yctest::Doc::Range("A5:A7")); });
  CHECK(t.F("A7", dup) == "=A3:B5*2");
  CHECK(t.N("A7", dup) == 328);
}

TEST_CASE("lessons checked against Excel 16: the 15-digit correction and a formula's format (measured 2026-11-15)") {
  yctest::Doc t;
  // the last addition or subtraction that cancels is 0; parentheses, 1*(...) and a +0 after it keep the residue
  CHECK(t.Eval("0.1+0.2-0.3") == "0");
  CHECK(t.Eval("0.3-0.2-0.1") == "0");
  CHECK(t.Eval("(0.1+0.2)-0.3") == "0");
  CHECK(t.Eval("SUM(0.1,0.2,-0.3)") == "0");
  CHECK(t.N("Z1000") == 0);
  t.Eval("(0.1+0.2-0.3)");
  CHECK(t.N("Z1000") != 0);
  t.Eval("1*(0.1+0.2-0.3)");
  CHECK(t.N("Z1000") != 0);
  t.Eval("0.1+0.2-0.3+0");
  CHECK(t.N("Z1000") != 0);
  // a formula in a General cell takes the format of what it reads, the first that has one
  const uint32_t pct = t.d.wb_mut().styles.mut().InternString("0.00%");
  t.d.ModifyStyle(t.sheet(), yctest::Doc::Range("A1:A2"), [pct](model::Style& st) { st.numfmt = pct; });
  REQUIRE(t.Set("A1", "0.5"));
  REQUIRE(t.Set("A2", "0.5"));
  REQUIRE(t.Set("B2", "3"));
  REQUIRE(t.Set("B1", "=A1+1"));
  REQUIRE(t.Set("C2", "=B2+A2"));
  auto fmt = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return std::string(t.d.wb().styles->NumberFormat(t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(p.row, p.col))));
  };
  CHECK(fmt("B1") == "0.00%");
  CHECK(fmt("C2") == "0.00%");
}

TEST_CASE("doc_fuzz seed 10110000: merging cells over part or all of an array, as Excel 16 does (measured)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto array_at = [&](const char* a1) {
    uint32_t ar = 0, ac = 0;
    const auto p = yctest::Doc::P(a1);
    const model::SpillRange* sp = t.d.S(sh)->SpillAt(p.row, p.col, &ar, &ac);
    return sp && sp->cse ? yc::core::RectA1(sp->rect) : std::string();
  };
  auto merged = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    for (const auto& m : *t.d.S(sh)->merges) {
      if (m.Contains(p.row, p.col)) return yc::core::RectA1(m);
    }
    return std::string();
  };
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A11:B12"), "A1:B3*2"));
  t.d.Recalc();
  SECTION("over part of it: refused") {
    t.d.Merge(sh, yctest::Doc::Range("B10:C12"));
    CHECK(merged("B11").empty());
    CHECK(array_at("B12") == "A11:B12");
  }
  SECTION("over exactly it: refused") {
    t.d.Merge(sh, yctest::Doc::Range("A11:B12"));
    CHECK(merged("A11").empty());
    CHECK(array_at("B12") == "A11:B12");
  }
  SECTION("over all of it and more: merged, the array gone") {
    t.d.Merge(sh, yctest::Doc::Range("A10:C13"));
    t.d.Recalc();
    CHECK(merged("A11") == "A10:C13");
    CHECK(array_at("A11").empty());
    CHECK(t.V("A10").IsEmpty());  // the array's value isn't the one kept
    CHECK(t.F("A10").empty());
  }
  SECTION("with the array in its first row: refused") {
    yctest::Doc u;
    REQUIRE(u.d.SetArrayFormula(u.sheet(), yctest::Doc::Range("B11:C12"), "A1:B3*2"));
    u.d.Merge(u.sheet(), yctest::Doc::Range("A11:C12"));
    CHECK(u.d.S(u.sheet())->merges->empty());
    u.d.Merge(u.sheet(), yctest::Doc::Range("B11:C13"));
    CHECK(u.d.S(u.sheet())->merges->empty());
  }
  SECTION("a one-cell array: merged, the array kept") {
    REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("E11"), "A1:B3*2"));
    t.d.Merge(sh, yctest::Doc::Range("E11:F11"));
    t.d.Recalc();
    CHECK(merged("E11") == "E11:F11");
    CHECK(array_at("E11") == "E11");
  }
}

TEST_CASE("doc_fuzz seed 10130034: an array entered over a dynamic array's spill takes its cells; the dynamic array shows #SPILL!") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("B6", "=SEQUENCE(3)"));
  REQUIRE(t.N("B8") == 3);
  CheckStep(t, [&] { REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A7:B8"), "A1:B3*2")); });
  CHECK(t.V("B6").IsError());
  CHECK(t.N("B7") == 0);  // the array's own value
  CheckStep(t, [&] { t.d.InsertCells(sh, yctest::Doc::Range("A6"), false); });  // row 6 shifts right, the array stays
  CHECK(t.N("C8") == 3);  // moved off the array, it spills again
  CHECK(t.V("B7").IsNumber());
  CHECK(t.V("B8").IsNumber());
  const model::Workbook copy = t.d.wb();
  yc::io::LoadResult lr = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(copy, yc::io::SaveOptions{}));
  REQUIRE(lr.ok);
  yc::engine::Document fresh(std::move(lr.wb));
  CHECK(yc::io::ContentDump(fresh.wb()) == Dump(t));
}

TEST_CASE("doc_fuzz seed 10250095: inserting or deleting cells that would move part of a table is refused, as Excel 16 (measured)") {
  struct Case {
    const char* cells;
    bool insert, vertical, refused;
    const char* table_after;
  };
  // table C7:D9; Excel 16's answers, measured through ListObjects
  const Case cases[] = {
      {"C6", false, true, true, "C7:D9"},     {"C6:D6", false, true, false, "C6:D8"}, {"B6:E6", false, true, false, "C6:D8"},
      {"C10:D10", true, true, false, "C7:D9"}, {"C10", true, true, false, "C7:D9"},  {"C8", true, true, true, "C7:D9"},
      {"C8:D8", true, true, false, "C7:D10"}, {"C6", true, true, true, "C7:D9"},     {"B8", true, false, true, "C7:D9"},
      {"B7:B9", true, false, false, "D7:E9"}, {"B8", false, false, true, "C7:D9"},  {"E8", true, false, false, "C7:D9"},
      {"E8", false, false, false, "C7:D9"},
  };
  for (const Case& k : cases) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("C7:D9"), true, "") != 0);
    const uint32_t before = t.d.protect_blocks();
    if (k.insert) t.d.InsertCells(sh, yctest::Doc::Range(k.cells), k.vertical);
    else t.d.DeleteCells(sh, yctest::Doc::Range(k.cells), k.vertical);
    INFO((k.insert ? "insert " : "delete ") << k.cells << (k.vertical ? " vertically" : " sideways"));
    CHECK((t.d.protect_blocks() > before) == k.refused);
    CHECK(yc::core::RectA1(t.d.S(sh)->tables->front().range) == k.table_after);
  }
}

TEST_CASE("doc_fuzz seed 10260083: cells deleted inside a table across part of it delete its whole rows or columns (Excel 16, measured)") {
  auto setup = [](yctest::Doc& t) {
    const uint32_t sh = t.sheet();
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("C7:D10"), true, "") != 0);
    for (const auto& [a, v] : std::vector<std::pair<const char*, const char*>>{
             {"C8", "a8"}, {"D8", "b8"}, {"C9", "a9"}, {"D9", "b9"}, {"C10", "a10"}, {"D10", "b10"}, {"C11", "below"}}) {
      REQUIRE(t.Set(a, v));
    }
  };
  SECTION("C9 up: the table's row 9") {
    yctest::Doc t;
    setup(t);
    t.d.DeleteCells(t.sheet(), yctest::Doc::Range("C9"), true);
    CHECK(t.T("C9") == "a10");
    CHECK(t.T("D9") == "b10");
    CHECK(t.T("C10") == "below");
  }
  SECTION("D10 up: the table's last row") {
    yctest::Doc t;
    setup(t);
    t.d.DeleteCells(t.sheet(), yctest::Doc::Range("D10"), true);
    CHECK(t.T("C9") == "a9");
    CHECK(t.T("C10") == "below");
    CHECK(t.V("D10").IsEmpty());
  }
  SECTION("D9 left: the table's column D") {
    yctest::Doc t;
    setup(t);
    t.d.DeleteCells(t.sheet(), yctest::Doc::Range("D9"), false);
    CHECK(t.T("C9") == "a9");
    CHECK(t.V("D8").IsEmpty());
    CHECK(t.V("D9").IsEmpty());
    CHECK(t.V("D10").IsEmpty());
  }
  SECTION("a formula never lands in its header row") {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    REQUIRE(t.Set("C7", "=SUM(A1:C5)"));
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A7:A10"), true, "") != 0);
    t.d.DeleteCells(sh, yctest::Doc::Range("A7:B8"), false);
    for (const auto& tb : *t.d.S(sh)->tables) {
      for (uint32_t c = tb.range.c0; c <= tb.range.c1; ++c) CHECK(t.d.S(sh)->GetFormula(tb.range.r0, c) == 0);
    }
  }
}

TEST_CASE("doc_fuzz seed 10240003: a copied sheet's #SPILL! spills once the cell in its way goes; its arrays are indexed") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("C8", "=A1:A3*2"));
  REQUIRE(t.Set("C10", "x"));
  REQUIRE(t.V("C8").IsError());
  const uint32_t dup = t.d.CopySheet(sh);
  t.d.Recalc();
  REQUIRE(t.V("C8", dup).IsError());
  t.d.DeleteRows(dup, 9, 1);  // row 10, with the x
  t.d.Recalc();
  CHECK(t.N("C8", dup) == 0);
  CHECK(t.N("C10", dup) == 0);
  // the copy's spill is an array of its own: an array entered over it takes the cells
  REQUIRE(t.d.SetArrayFormula(dup, yctest::Doc::Range("B9:C9"), "A1:B1"));
  t.d.Recalc();
  CHECK(t.V("C8", dup).IsError());
}

TEST_CASE("lessons checked against Excel 16: a defined name that is a union (measured 2026-11-15)") {
  yctest::Doc t;
  const uint32_t data = t.d.AddSheet("Data");
  REQUIRE(t.Set("A1", "1", data));
  REQUIRE(t.Set("A3", "2", data));
  model::NameDef u;
  u.name = "U";
  u.refers_to = "=Data!$A$1,Data!$A$3";
  REQUIRE(t.d.DefineName(u));
  CHECK(t.Eval("SUM(U)") == "3");
  CHECK(t.Eval("AREAS(U)") == "2");
  CHECK(t.Eval("COUNT(U)") == "2");
  CHECK(t.Eval("U") == "#VALUE!");
  CHECK(t.Eval("ROWS(U)") == "#REF!");
  CHECK(t.Eval("INDEX(U,1,1,2)") == "2");
  CHECK(t.Eval("SUM(U,5)") == "8");
}

TEST_CASE("a circular reference without iteration: what each cell shows, as Excel 16 (measured 2026-11-15)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "5"));
  REQUIRE(t.Set("B1", "=$A$1*2"));
  REQUIRE(t.Set("A1", "=A1+1"));  // typed: closes a cycle, shows 0; what reads it keeps its value
  CHECK(t.N("A1") == 0);
  CHECK(t.N("B1") == 10);
  REQUIRE(t.Set("C1", "=$A$1*3"));  // typed, reads the cycle: 0
  CHECK(t.N("C1") == 0);
  t.d.Paste(sh, 0, 3, t.d.Copy(sh, yctest::Doc::Range("B1")));  // copied: keeps the value it was copied with
  t.d.Recalc();
  CHECK(t.F("D1") == "=$A$1*2");
  CHECK(t.N("D1") == 10);
  t.d.FillRight(sh, yctest::Doc::Range("B1:E1"));
  t.d.Recalc();
  CHECK(t.N("C1") == 10);
  CHECK(t.N("E1") == 10);
  REQUIRE(t.Set("B2", "7"));
  REQUIRE(t.Set("B3", "=$A$1+B2"));
  CHECK(t.N("B3") == 0);
  REQUIRE(t.Set("B2", "8"));
  CHECK(t.N("B3") == 0);
  // a range over its own cell
  REQUIRE(t.Set("G5", "x"));
  REQUIRE(t.Set("G6", "y"));
  REQUIRE(t.Set("G7", "=COUNTA(G4:G9)"));
  CHECK(t.N("G7") == 0);
  REQUIRE(t.Set("H5", "1"));
  REQUIRE(t.Set("H7", "2"));
  REQUIRE(t.Set("H6", "=SUM(H5:H7)"));
  CHECK(t.N("H6") == 0);
  REQUIRE(t.Set("J5", "3"));
  REQUIRE(t.Set("J6", "=ROWS(J5:J7)+J5"));  // reads no value of its own cell: no cycle
  CHECK(t.N("J6") == 6);
}

TEST_CASE("a range read up to an error before its own cell is no circular reference, as Excel 16 (measured 2026-12-06, key_diff seed 7923)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  SECTION("SUM stops at an error before its own cell") {
    REQUIRE(t.Set("B2", "5"));
    REQUIRE(t.Set("A2", "=1/0"));
    REQUIRE(t.Set("A3", "=SUM(2:4)"));
    CHECK(t.T("A3") == "#DIV/0!");
    REQUIRE(t.Set("A4", "=SUM(A1:A5)+1"));  // (an error before it: no cycle either)
    CHECK(t.T("A4") == "#DIV/0!");
  }
  SECTION("COUNT reads past the error to its own cell") {
    REQUIRE(t.Set("A2", "=1/0"));
    REQUIRE(t.Set("A3", "=COUNT(2:4)"));
    CHECK(t.T("A3") == "0");
  }
  SECTION("an error after its own cell") {
    REQUIRE(t.Set("B2", "=1/0"));
    REQUIRE(t.Set("A2", "=SUM(2:2)"));
    CHECK(t.T("A2") == "0");
    REQUIRE(t.Set("A5", "=1/0"));
    REQUIRE(t.Set("A1", "4"));
    REQUIRE(t.Set("A3", "=SUM(A1:A5)"));
    CHECK(t.T("A3") == "0");
  }
  SECTION("a spill blocked by the formula itself") {
    REQUIRE(t.Set("F1", "=SEQUENCE(3)"));
    REQUIRE(t.Set("F2", "=SUM(F:F)"));
    CHECK(t.T("F1") == "#SPILL!");
    CHECK(t.T("F2") == "#SPILL!");
  }
  SECTION("an array and a formula reading each other's other values") {
    REQUIRE(t.Set("A1", "1"));
    REQUIRE(t.Set("A2", "3"));
    REQUIRE(t.Set("A3", "5"));
    REQUIRE(t.Set("A4", "7"));
    REQUIRE(t.Set("B4", "8"));
    REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("D1:D4"), "A1:A4*2"));
    t.d.Recalc();
    REQUIRE(t.Set("A1", "=SUM(4:4)"));
    CHECK(t.N("A1") == 29);
    CHECK(t.N("D1") == 58);
    CHECK(t.N("D4") == 14);
    REQUIRE(t.Set("A1", "=SUM(D1:D4)"));  // D1 reads A1: a circular reference
    CHECK(t.T("A1") == "0");
    CHECK(t.N("D1") == 58);
  }
  SECTION("an error before the cell through which the range would close a cycle") {
    // key_diff seed 9301, measured by keys in Excel 16: B5 =SUM(D:D) with D5 =B5*C5 and D3 #VALUE! shows #VALUE! and so
    // does D5; YCGrid met D5 waiting, calculated it, found B5 and showed a circular reference (0, D5 kept 190)
    REQUIRE(t.Set("B2", "10"));
    REQUIRE(t.Set("C2", "1.5"));
    REQUIRE(t.Set("C3", "x"));
    REQUIRE(t.Set("B5", "40"));
    REQUIRE(t.Set("C5", "4.75"));
    REQUIRE(t.Set("D2", "=B2*C2"));
    REQUIRE(t.Set("D3", "=B3*C3"));
    REQUIRE(t.Set("D5", "=B5*C5"));
    t.d.Recalc();
    CHECK(t.N("D5") == 190);
    REQUIRE(t.Set("B5", "=SUM(D:D)"));
    t.d.Recalc();
    CHECK(t.T("B5") == "#VALUE!");
    CHECK(t.T("D5") == "#VALUE!");
    // the error gone, B5 reads D5: a circular reference, whose cells keep what they show (Excel 16)
    REQUIRE(t.Set("C3", "2"));
    t.d.Recalc();
    CHECK(t.T("D3") == "0");
    CHECK(t.T("B5") == "#VALUE!");
    CHECK(t.T("D5") == "#VALUE!");
  }
  SECTION("a range that reaches the cycle's cell with no error before it is still a cycle") {
    // key fixture case 6996 (Excel 16, measured by keys): {=A1:A4*2} in D1:D4, A1 =SUM(A:A), then =SUM(B:D) typed in A2,
    // which D2 reads, shows 0; the reading in order (ordered_waits) calculated it to 57
    REQUIRE(t.Set("A3", "5"));
    REQUIRE(t.Set("A4", "7"));
    REQUIRE(t.Set("B1", "7"));
    REQUIRE(t.Set("B2", "4"));
    REQUIRE(t.Set("B3", "6"));
    REQUIRE(t.Set("B4", "8"));
    REQUIRE(t.Set("A1", "1"));
    REQUIRE(t.Set("A2", "3"));
    REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("D1:D4"), "A1:A4*2"));
    t.d.Recalc();
    REQUIRE(t.Set("A1", "=SUM(A:A)"));
    t.d.Recalc();
    REQUIRE(t.Set("A2", "=SUM(B:D)"));
    t.d.Recalc();
    CHECK(t.T("A2") == "0");
  }
  SECTION("an error before the cell through which the range would close a cycle, at a full calculation") {
    // calc_fuzz seed 7837 (Excel 16, measured 2026-12-19: typed, CalculateFull and CalculateFullRebuild alike): C6
    // =SUM(9:29) meets H13's #VALUE! before B26 =SUM(4:6), which reads C6, so neither is a circular reference; the full
    // calculation YCGrid runs at an open reported C6 circular
    REQUIRE(t.Set("H13", "=1+\"a\""));
    REQUIRE(t.Set("B26", "=SUM(4:6)"));
    REQUIRE(t.Set("C6", "=SUM(9:29)"));
    t.d.Recalc();
    CHECK(t.T("C6") == "#VALUE!");
    CHECK(t.d.circular_cells.empty());
    t.d.RecalcAll();
    CHECK(t.T("C6") == "#VALUE!");
    CHECK(t.T("B26") == "#VALUE!");
    CHECK(t.d.circular_cells.empty());
  }
}

TEST_CASE("what read a circular reference stays uncalculated at later calculations, as Excel 16 (measured 2026-12-06, basics rand_043)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto layout = [&] {
    REQUIRE(t.Set("B2", "10"));
    REQUIRE(t.Set("C2", "1.5"));
    REQUIRE(t.Set("D2", "=B2*C2"));
    REQUIRE(t.Set("B3", "20"));
    REQUIRE(t.Set("C3", "2.25"));
    REQUIRE(t.Set("D3", "=B3*C3"));
    REQUIRE(t.Set("C4", "3"));
    REQUIRE(t.Set("D4", "=B4*C4"));
    REQUIRE(t.Set("B5", "40"));
    REQUIRE(t.Set("C5", "4"));
    REQUIRE(t.Set("D5", "=B5*C5"));
    REQUIRE(t.Set("D6", "=SUM(D2:D5)"));
    REQUIRE(t.Set("C5", "=MAX(C2:C5)+1"));  // closes a cycle: D5 and D6 read it and keep 160 and 220
    CHECK(t.N("C5") == 0);
    CHECK(t.N("D5") == 160);
    CHECK(t.N("D6") == 220);
  };
  SECTION("another input of a reader's reader changes") {
    layout();
    REQUIRE(t.Set("D3", "12.5"));
    CHECK(t.N("D6") == 220);
    REQUIRE(t.Set("B3", "30"));
    CHECK(t.N("D6") == 220);
    REQUIRE(t.Set("D2", "=B2*C2+1"));
    CHECK(t.N("D2") == 16);
    CHECK(t.N("D6") == 220);
  }
  SECTION("after rows are inserted") {
    layout();
    t.d.InsertRows(sh, 2, 1);
    t.d.Recalc();
    CHECK(t.N("D7") == 220);
    REQUIRE(t.Set("D4", "12.5"));
    CHECK(t.N("D7") == 220);
  }
  SECTION("the cycle broken: its readers are calculated again") {
    layout();
    REQUIRE(t.Set("D3", "12.5"));
    REQUIRE(t.Set("C5", "4"));
    CHECK(t.N("D5") == 160);
    CHECK(t.N("D6") == 187.5);
  }
  SECTION("a reader whose formula no longer reads the cycle") {
    layout();
    REQUIRE(t.Set("D5", "=B5*2"));
    CHECK(t.N("D5") == 80);
    CHECK(t.N("D6") == 140);
  }
}

TEST_CASE("unit tests' formula claims checked against Excel 16: ADDRESS, the match modes, references only (measured 2026-11-15)") {
  yctest::Doc t;
  SECTION("ADDRESS quotes a sheet name as a reference would, after a [book] prefix") {
    CHECK(t.Eval("ADDRESS(2,3,1,FALSE,\"[Book1]Sheet1\")") == "[Book1]Sheet1!R2C3");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"[Book1]Sheet1\")") == "[Book1]Sheet1!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"[My Book]Sheet1\")") == "'[My Book]Sheet1'!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"[Book1]My Sheet\")") == "'[Book1]My Sheet'!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"[Book1]\")") == "[Book1]!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"abc[1]\")") == "'abc[1]'!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"Sheet-1\")") == "'Sheet-1'!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"1abc\")") == "'1abc'!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"R1C1\")") == "'R1C1'!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"Sheet'1\")") == "'Sheet''1'!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"a.b\")") == "a.b!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"_x\")") == "_x!$C$2");
    CHECK(t.Eval("ADDRESS(2,3,1,TRUE,\"a(b)\")") == "'a(b)'!$C$2");
  }
  SECTION("XMATCH and XLOOKUP take the integer part of a mode (INT), MATCH its sign") {
    CHECK(t.Eval("XMATCH(2,{1,2,3},0,-1.5)") == "2");
    CHECK(t.Eval("XMATCH(2,{1,2,3},0,1.9)") == "2");
    CHECK(t.Eval("XMATCH(2,{1,2,3},0.5)") == "2");
    CHECK(t.Eval("XMATCH(2.5,{1,2,3},-1.5)") == "#VALUE!");
    CHECK(t.Eval("XMATCH(2.5,{1,2,3},1.9)") == "3");
    CHECK(t.Eval("XMATCH(2,{1,2,3},0,2.5)") == "2");
    CHECK(t.Eval("XMATCH(2,{1,2,3},0,-2.5)") == "#VALUE!");
    CHECK(t.Eval("XMATCH(2,{1,2,3},0,0.5)") == "#VALUE!");
    CHECK(t.Eval("XMATCH(2,{1,2,3},0,-0.5)") == "2");
    CHECK(t.Eval("XLOOKUP(2,{1,2,3},{4,5,6},\"x\",0.9)") == "5");
    CHECK(t.Eval("XLOOKUP(2,{1,2,3},{4,5,6},\"x\",0,-1.5)") == "5");
    CHECK(t.Eval("XLOOKUP(2.5,{1,2,3},{4,5,6},\"x\",-1.2)") == "#VALUE!");
    CHECK(t.Eval("MATCH(2,{1,2,3},0.5)") == "2");
    CHECK(t.Eval("MATCH(2.5,{1,2,3},0.5)") == "2");
    CHECK(t.Eval("MATCH(2.5,{3,2,1},-0.5)") == "1");
    // the binary searches step as Excel's (measured): the leftmost equal value probed, the rightmost when descending
    const std::pair<const char*, const char*> binary[] = {
        {"XMATCH(2,{1,2,2,2,3},0,2)", "2"}, {"XMATCH(2,{1,2,2,2,2,2,3},0,2)", "2"}, {"XMATCH(2,{1,1,1,2,2,2,2,3,3},0,2)", "4"},
        {"XMATCH(2,{3,2,2,2,1},0,-2)", "4"}, {"XMATCH(2,{1,2,3},0,-2)", "2"}, {"XMATCH(1,{1,2,3},0,-2)", "#N/A"},
        {"XMATCH(3,{1,2,3},0,-2)", "#N/A"}, {"XMATCH(2,{3,1,2},0,2)", "3"}, {"XMATCH(1,{3,1,2},0,2)", "2"},
        {"XMATCH(2.5,{1,2,3},-1,2)", "2"}, {"XMATCH(2.5,{1,2,2,3},-1,2)", "3"}, {"XMATCH(2.5,{1,2,2,3},1,2)", "4"},
        {"XMATCH(2,{1,2,2,3},-1,2)", "2"}, {"XMATCH(2,{1,2,2,3},1,2)", "2"}, {"XMATCH(0,{1,2,3},-1,2)", "#N/A"},
        {"XMATCH(4,{1,2,3},1,2)", "#N/A"}, {"XMATCH(2.5,{3,2,1},-1,-2)", "2"}, {"XMATCH(2.5,{3,2,1},1,-2)", "1"},
        {"XMATCH(2,{3,2,2,1},-1,-2)", "3"}, {"XMATCH(7,{1,2,3,4,5,6,7,8},0,2)", "7"}, {"XMATCH(8,{1,2,3,4,5,6,7,8},0,2)", "8"},
        {"XMATCH(2,{2,2,2,2,2,2,2,3},0,2)", "1"}, {"XMATCH(\"b\",{\"a\",\"b\",\"b\",\"c\"},0,2)", "2"},
        {"XLOOKUP(2,{1,2,2,2,3},{10,20,30,40,50},,0,2)", "20"}, {"XLOOKUP(2,{1,2,3},{4,5,6},\"x\",0,-2)", "5"},
    };
    for (const auto& [f, want] : binary) {
      INFO(f);
      CHECK(t.Eval(f) == want);
    }
  }
  SECTION("a constant where only a reference goes is refused as it is typed, as is LET without names") {
    for (const char* f : {"=PHONETIC(\"abc\")", "=ROW(\"A1\")", "=COLUMN(5)", "=OFFSET(\"A1\",1,1)", "=AREAS(\"A1\")",
                          "=SUMIF(\"a\",\"a\")", "=COUNTIF({1,2},1)", "=LET(1,2,3)", "=LET(x,1)"}) {
      INFO(f);
      CHECK_FALSE(t.Set("B1", f));
    }
    REQUIRE(t.Set("B1", "=LET(x,1,y)"));
    CHECK(t.T("B1") == "#NAME?");
    REQUIRE(t.Set("B1", "=LET(x_1,1,x_1)"));
    CHECK(t.N("B1") == 1);
    REQUIRE(t.Set("B1", "=ROW(INDIRECT(\"A3\"))"));  // a reference made by a function is fine
    CHECK(t.N("B1") == 3);
  }
  SECTION("a union takes references only (Excel 16, measured 2026-12-03, data_diff seed 905)") {
    for (const char* f : {"=(1,A1)", "=(A1,1)", "=SUM((1,2))", "=SUM((A1,\"x\"))", "=(A1,B1,TRUE)", "=+(1,2)"}) {
      INFO(f);
      CHECK_FALSE(t.Set("B1", f));
    }
    for (const char* f : {"=SUM((A2,C2))", "=AREAS((A2:B3,C4,INDEX(A1:A3,2)))", "=SUM((A2:A3,x))", "=-(A2,C2)"}) {
      INFO(f);
      CHECK(t.Set("B1", f));
    }
  }
}

TEST_CASE("doc_fuzz seeds 10280369, 10290940, 10270301: whatever lands in a table's header row is its text") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  REQUIRE(t.d.AddTable(data, yctest::Doc::Range("B10:C13"), true, "") != 0);
  t.d.ClearUndo();
  SECTION("cut onto it from another sheet (10280369)") {
    REQUIRE(t.Set("B4", "00123"));
    CheckStep(t, [&] { t.d.MoveCells(sh, yctest::Doc::Range("B4:C6"), data, 9, 2); });
    CHECK(t.V("C10", data).IsString());
    CHECK(t.T("C10", data) == "123");
  }
  SECTION("filled down into it (10290940)") {
    REQUIRE(t.Set("B9", "92", data));
    REQUIRE(t.Set("C9", "=1+1", data));
    CheckStep(t, [&] { t.d.FillDown(data, yctest::Doc::Range("B9:C10")); });
    CHECK(t.V("B10", data).IsString());
    CHECK(t.d.S(data)->GetFormula(9, 2) == 0);
  }
  SECTION("blanks filled down into it (10290940)") {
    CheckStep(t, [&] { t.d.FillDown(data, yctest::Doc::Range("B9:C10")); });
    CHECK(t.T("B10", data) == "Column1");
    CHECK(t.T("C10", data) == "Column2");
  }
  SECTION("a formula cut onto it (10270301)") {
    REQUIRE(t.Set("A1", "=1+1"));
    CheckStep(t, [&] { t.d.MoveCells(sh, yctest::Doc::Range("A1"), data, 9, 1); });
    CHECK(t.d.S(data)->GetFormula(9, 1) == 0);
    CHECK(t.V("B10", data).IsString());
  }
}

TEST_CASE("doc_fuzz seed 10312766: a table grows by typing beside it only over what a table can hold") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("C8:D10"), "A1:B3*2"));
  const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("B10:B12"), true, "");
  REQUIRE(id != 0);
  REQUIRE(t.Set("C12", "5"));  // beside it: would take in C10, part of the array
  CHECK(yc::core::RectA1(t.d.S(sh)->tables->front().range) == "B10:B12");
  REQUIRE(t.Set("B13", "6"));  // below it: grows
  CHECK(yc::core::RectA1(t.d.S(sh)->tables->front().range) == "B10:B13");
  std::string err;
  CHECK_FALSE(t.d.ResizeTable(sh, id, yctest::Doc::Range("B10:C13"), &err));
  CHECK(err == "Multi-cell array formulas aren't allowed in tables.");
}

TEST_CASE("doc_fuzz seed 10301020: a #SPILL! anchor spills once whatever was in its way is gone, a merged area too") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("C8:C10")));
  REQUIRE(t.Set("C7", "=SEQUENCE(3)"));
  REQUIRE(t.V("C7").IsError());
  CheckStep(t, [&] { t.d.Unmerge(sh, yctest::Doc::Range("C8:C10")); });  // no value changed there
  CHECK(t.N("C9") == 3);
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("C8:C10")));
  t.d.Recalc();
  CHECK(t.V("C7").IsError());
  // a fill over part of the merged area removes it, as a paste does
  CheckStep(t, [&] { t.d.AutoFill(sh, yctest::Doc::Range("B7:B9"), yctest::Doc::Range("B7:C9")); });
  t.d.Recalc();
  const model::Workbook copy = t.d.wb();
  yc::io::LoadResult lr = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(copy, yc::io::SaveOptions{}));
  REQUIRE(lr.ok);
  yc::engine::Document fresh(std::move(lr.wb));
  CHECK(yc::io::ContentDump(fresh.wb()) == Dump(t));
}

TEST_CASE("doc_fuzz seed 10320462: tables and dynamic arrays, as Excel 16 (measured): no spill in or into a table") {
  SECTION("a table over part of a spill takes its cells empty; the array shows #SPILL!") {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    REQUIRE(t.Set("C6", "=SEQUENCE(3)"));
    CheckStep(t, [&] { REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("C7:D9"), true, "") != 0); });
    CHECK(t.T("C7") == "Column1");
    CHECK(t.T("D7") == "Column2");
    CHECK(t.V("C6").IsError());
    CHECK(t.V("C8").IsEmpty());
  }
  SECTION("a dynamic array typed in a table, or spilling into one, is #SPILL!") {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("C7:D9"), true, "") != 0);
    REQUIRE(t.Set("D8", "=SEQUENCE(2)"));
    CHECK(t.V("D8").IsError());
    REQUIRE(t.Set("C3", "=SEQUENCE(6)"));
    CHECK(t.V("C3").IsError());
    REQUIRE(t.Set("F3", "=SEQUENCE(2)"));  // beside it: spills
    CHECK(t.N("F4") == 2);
  }
}

TEST_CASE("calc_fuzz seed 3022: a binary search over a whole column, as Excel 16 (measured): data in other columns changes nothing") {
  yctest::Doc t;
  const int vals[] = {5, 60, 7, 45, 3, 90, 12, 44, 2, 80, 41, 9, 70, 30, 55, 1, 99, 20, 43, 8};
  for (int i = 0; i < 20; ++i) REQUIRE(t.Set(("G" + std::to_string(i + 1)).c_str(), std::to_string(vals[i])));
  REQUIRE(t.Set("A1", "=MATCH(43,G:G,1)"));
  REQUIRE(t.Set("A2", "=MATCH(43,G1:G20,1)"));
  REQUIRE(t.Set("A3", "=MATCH(43,G1:G1000,1)"));
  REQUIRE(t.Set("A4", "=XMATCH(43,G:G,-1,2)"));
  CHECK(t.N("A1") == 20);
  CHECK(t.N("A2") == 7);
  CHECK(t.N("A3") == 12);
  CHECK(t.N("A4") == 20);
  for (const char* far : {"C25", "C1000", "C5000"}) {
    REQUIRE(t.Set(far, "1"));
    t.d.RecalcAll();
    INFO(far);
    CHECK(t.N("A1") == 20);
    CHECK(t.N("A3") == 12);
    CHECK(t.N("A4") == 20);
  }
}

TEST_CASE("feature walk f6-4: COUNTIF and COUNTIFS over whole columns count the empty cells past the data") {
  // Excel 16, measured 2026-12-10: A1:B5 Sym/Px, AAPL/190.5, MSFT/410.25, (blank)/5, AAPL/191
  yctest::Doc t;
  const char* a[] = {"Sym", "AAPL", "MSFT", "", "AAPL"};
  const char* b[] = {"Px", "190.5", "410.25", "5", "191"};
  for (int i = 0; i < 5; ++i) {
    if (*a[i]) REQUIRE(t.Set(("A" + std::to_string(i + 1)).c_str(), a[i]));
    REQUIRE(t.Set(("B" + std::to_string(i + 1)).c_str(), b[i]));
  }
  REQUIRE(t.Set("D1", "=COUNTIF(A:A,\"<>AAPL\")"));
  REQUIRE(t.Set("D2", "=COUNTIF(A:A,\"\")"));
  REQUIRE(t.Set("D3", "=COUNTIFS(A:A,\"\",B:B,\"\")"));
  REQUIRE(t.Set("D4", "=ROWS(A:A)-COUNTIF(A:A,\"\")"));
  REQUIRE(t.Set("D5", "=COUNTIF(A1:A10,\"\")"));
  REQUIRE(t.Set("D6", "=COUNTIFS(A:A,\"AAPL\",B:B,\">191\")"));
  REQUIRE(t.Set("D7", "=COUNTIF(A2:A1048576,\"\")"));
  t.d.Recalc();
  CHECK(t.N("D1") == 1048574);
  CHECK(t.N("D2") == 1048572);
  CHECK(t.N("D3") == 1048571);
  CHECK(t.N("D4") == 4);
  CHECK(t.N("D5") == 6);
  CHECK(t.N("D6") == 0);
  CHECK(t.N("D7") == 1048572);
}

TEST_CASE("feature walk f6-1: XLOOKUP over whole columns and rows, as Excel 16 (measured 2026-12-10)") {
  yctest::Doc t;
  REQUIRE(t.Set("A1", "Sym"));
  REQUIRE(t.Set("B1", "Px"));
  REQUIRE(t.Set("A2", "AAPL"));
  REQUIRE(t.Set("B2", "1"));
  REQUIRE(t.Set("A3", "MSFT"));
  REQUIRE(t.Set("B3", "2"));
  REQUIRE(t.Set("D11", "=XLOOKUP(\"MSFT\",A:A,B:B)"));
  REQUIRE(t.Set("D12", "=XLOOKUP(\"Px\",1:1,2:2)"));
  REQUIRE(t.Set("D13", "=XLOOKUP(\"zz\",A:A,B:B,\"no\")"));
  REQUIRE(t.Set("D14", "=XLOOKUP(\"MSFT\",A:A,C:C)"));
  REQUIRE(t.Set("D15", "=XLOOKUP(\"MSFT\",A1:A3,B:B)"));  // lengths differ: #VALUE! in Excel too
  REQUIRE(t.Set("F11", "=XLOOKUP(\"MSFT\",A:A,A:B)"));
  REQUIRE(t.Set("D16", "=XMATCH(\"MSFT\",A:A)"));
  t.d.Recalc();
  CHECK(t.T("D11") == "2");
  CHECK(t.T("D12") == "1");
  CHECK(t.T("D13") == "no");
  CHECK(t.T("D14") == "0");
  CHECK(t.T("D15") == "#VALUE!");
  CHECK(t.T("F11") == "MSFT");
  CHECK(t.T("G11") == "2");
  CHECK(t.N("D16") == 3);
  REQUIRE(t.Set("B5", "9"));
  REQUIRE(t.Set("J11", "=ROWS(FILTER(A:B,A:A=\"MSFT\"))"));
  REQUIRE(t.Set("K11", "=INDEX(SORTBY(A:A,B:B),1)"));
  REQUIRE(t.Set("L11", "=SUMPRODUCT(--(A:A=\"MSFT\"),B:B)"));
  t.d.Recalc();
  CHECK(t.T("J11") == "1");
  CHECK(t.T("K11") == "AAPL");
  CHECK(t.T("L11") == "2");
}

TEST_CASE("doc_fuzz seed 10420333: a formula naming a deleted sheet is the formula its text reads back as") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  const uint32_t dup = t.d.CopySheet(sh);
  t.d.Recalc();
  REQUIRE(t.Set("C5", "=Data!B2+1"));
  REQUIRE(t.Set("D5", "=Data!C2+1"));
  t.d.DeleteCols(data, 1, 1);  // C5 reads Data!#REF!
  t.d.Recalc();
  t.d.DeleteSheet(data);
  t.d.Recalc();
  REQUIRE(t.Set("B10", "=Data!B2+1", dup));  // typed after: #REF!+1, as C5 shows
  REQUIRE(t.Set("B11", "=#REF!B2+1", dup));
  CHECK(t.F("C5") == "=#REF!+1");
  CHECK(t.d.S(sh)->GetFormula(4, 2) == t.d.S(dup)->GetFormula(9, 1));  // one formula, as after an open
  const model::Workbook copy = t.d.wb();
  yc::io::LoadResult lr = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(copy, yc::io::SaveOptions{}));
  REQUIRE(lr.ok);
  yc::engine::Document fresh(std::move(lr.wb));
  CHECK(yc::io::ContentDump(fresh.wb()) == Dump(t));
}

TEST_CASE("doc_fuzz seed 10431002: a formula reading through a name sees the cells a spill fills in the same calculation") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  model::NameDef rate;
  rate.name = "Rate";
  rate.refers_to = "=Sheet1!E4:F5";  // relative: from B8 it is F11:G12
  REQUIRE(t.d.DefineName(rate));
  REQUIRE(t.Set("B8", "=Rate*2"));
  CHECK(t.N("B8") == 0);
  CheckStep(t, [&] { t.d.SetInput(sh, 9, 5, "=SEQUENCE(3)"); });  // F10:F12
  CHECK(t.N("B8") == 4);
  CHECK(t.N("B9") == 6);
  REQUIRE(t.Set("F10", ""));  // the spill goes: B8 reads empty cells again
  CHECK(t.N("B8") == 0);
}

TEST_CASE("doc_fuzz seed 10460222: a range on a deleted sheet reads back as it is written") {
  yctest::Doc t;
  const uint32_t data = t.d.AddSheet("Data");
  REQUIRE(t.Set("F8", "=SUM(Data!A1:A3)"));
  REQUIRE(t.Set("F9", "=Data!A1:B2"));
  t.d.DeleteSheet(data);
  t.d.Recalc();
  CHECK(t.F("F8") == "=SUM(#REF!A1:A3)");
  CHECK(t.F("F9") == "=#REF!A1:B2");
  // copied up and left, off the sheet: #REF! alone there, and the original keeps its text after a save and open
  t.d.Paste(t.sheet(), 0, 0, t.d.Copy(t.sheet(), yctest::Doc::Range("F8")));
  t.d.Recalc();
  CHECK(t.F("A1") == "=SUM(#REF!)");
  CHECK(t.F("F8") == "=SUM(#REF!A1:A3)");
  const model::Workbook copy = t.d.wb();
  yc::io::LoadResult lr = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(copy, yc::io::SaveOptions{}));
  REQUIRE(lr.ok);
  yc::engine::Document fresh(std::move(lr.wb));
  CHECK(yc::io::ContentDump(fresh.wb()) == Dump(t));
}

TEST_CASE("doc_fuzz seed 88001420: a reference to a deleted sheet moves with its formula as one to another sheet does") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  REQUIRE(t.Set("B3", "=OFFSET(Data!A1,1,1)"));
  REQUIRE(t.Set("C5", "=SUM(Data!B2:B4)"));
  t.d.DeleteSheet(data);
  t.d.Recalc();
  CHECK(t.F("B3") == "=OFFSET(#REF!A1,1,1)");
  t.d.DeleteRows(sh, 0, 1);  // the formulas move up a row; what they name doesn't
  t.d.Recalc();
  CHECK(t.F("B2") == "=OFFSET(#REF!A1,1,1)");
  CHECK(t.F("C4") == "=SUM(#REF!B2:B4)");
  t.d.InsertCols(sh, 0, 1);
  t.d.Recalc();
  CHECK(t.F("C2") == "=OFFSET(#REF!A1,1,1)");
  t.d.Sort(sh, yctest::Doc::Range("C1:C4"), {yc::engine::SortKey{2}}, false);
  t.d.Recalc();
  const model::Workbook copy = t.d.wb();
  yc::io::LoadResult lr = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(copy, yc::io::SaveOptions{}));
  REQUIRE(lr.ok);
  yc::engine::Document fresh(std::move(lr.wb));
  CHECK(yc::io::ContentDump(fresh.wb()) == Dump(t));
}

TEST_CASE("doc_fuzz seed 10503625: an array spilling into cells its own inputs read is a circular reference, found in every order") {
  // Excel 16, measured: =Rate*2 (Rate relative, E8:F8 from A2) with =OFFSET(A1,1,1) in E8 reading B2 reports the
  // circular reference and spills 0, 0 over A2:B2 (its own spill read as empty: calc_fuzz seed 6580)
  for (const char* f : {"=Rate*2", "=E8:F8*2"}) {
    INFO(f);
    yctest::Doc t;
    const uint32_t data = t.d.AddSheet("Data");
    model::NameDef rate;
    rate.name = "Rate";
    rate.refers_to = "=Data!E7:F7";
    REQUIRE(t.d.DefineName(rate));
    REQUIRE(t.Set("E8", "=OFFSET(A1,1,1)", data));
    REQUIRE(t.Set("A2", f, data));
    CHECK_FALSE(t.d.circular_cells.empty());
    CHECK(t.N("A2", data) == 0);
    CHECK(t.V("B2", data).IsNumber());
    CHECK(t.N("B2", data) == 0);
  }
}

TEST_CASE("calc_fuzz seed 6580: an array that reads its own spill range spills it as empty and is the circular reference") {
  // Excel 16 (measured 2026-12-16, 26 in C30 and 17 in H30): an array in C28 that reads its own spill range C28:H28
  // reports the circular reference at C28 and spills what reading the range as empty gives; later changes and a full
  // calculation leave the spill alone; entered again it is worked out the same way. One that never reads the range
  // (an XLOOKUP searching up from the last row, which meets H30 first) is no cycle
  auto start = [](yctest::Doc& t) {
    REQUIRE(t.Set("C30", "26"));
    REQUIRE(t.Set("H30", "17"));
  };
  for (const char* f : {"=IFERROR(XLOOKUP(17,H:H,C:H),0)", "=XLOOKUP(17,H:H,C:H)", "=XLOOKUP(17,H1:H40,C1:H40)", "=C30:H30+COUNT(D28)"}) {
    INFO(f);
    yctest::Doc t;
    start(t);
    REQUIRE(t.Set("C28", f));
    t.d.Recalc();
    CHECK(t.N("C28") == 26);
    CHECK(t.N("D28") == 0);
    CHECK(t.N("H28") == 17);
    CHECK_FALSE(t.d.circular_cells.empty());
  }
  {
    // one that reads its own cell waits for itself and shows 0, as a formula of one value does (Excel 16, measured by
    // keys: =A1:A2 typed in A1, key_diff case 7931; =A2:A5&"x" typed in A5 under three fruits, basics rand3_003)
    yctest::Doc t;
    REQUIRE(t.Set("A2", "Apple"));
    REQUIRE(t.Set("A3", "Pear"));
    REQUIRE(t.Set("A1", "=A1:A2"));
    REQUIRE(t.Set("A5", "=A2:A5&\"x\""));
    t.d.Recalc();
    CHECK(t.N("A1") == 0);
    CHECK(t.N("A5") == 0);
    CHECK(t.V("A6").IsEmpty());
    CHECK(t.d.circular_cells.size() == 2);
  }
  {
    yctest::Doc t;
    start(t);
    REQUIRE(t.Set("C28", "=XLOOKUP(17,H:H,C:H,0,0,-1)"));
    t.d.Recalc();
    CHECK(t.N("C28") == 26);
    CHECK(t.N("H28") == 17);
    CHECK(t.d.circular_cells.empty());
  }
  {
    // with its range blocked it shows #SPILL! and is the circular reference all the same (Excel 16, measured)
    yctest::Doc b;
    start(b);
    REQUIRE(b.Set("H28", "100"));
    REQUIRE(b.Set("C28", "=SUM(H:H)+SEQUENCE(1,6)"));
    b.d.Recalc();
    CHECK(b.V("C28").IsError());
    REQUIRE(b.d.circular_cells.size() == 1);
    CHECK(b.d.circular_cells.front() == yc::engine::Key(b.sheet(), 27, 2));
  }
  yctest::Doc t;
  start(t);
  REQUIRE(t.Set("C28", "=SUM(H:H)+SEQUENCE(1,6)"));
  t.d.Recalc();
  CHECK(t.N("C28") == 18);
  CHECK(t.N("H28") == 23);
  CHECK_FALSE(t.d.circular_cells.empty());
  REQUIRE(t.Set("H30", "20"));
  t.d.Recalc();
  CHECK(t.N("C28") == 18);
  CHECK(t.N("H28") == 23);
  t.d.RecalcAll();
  CHECK(t.N("C28") == 18);
  CHECK(t.N("H28") == 23);
  REQUIRE(t.Set("C28", "=SUM(H:H)+SEQUENCE(1,6)"));
  t.d.Recalc();
  CHECK(t.N("C28") == 21);
  CHECK(t.N("H28") == 26);
  CHECK_FALSE(t.d.circular_cells.empty());
}

TEST_CASE("calc_fuzz seed 6580: an array that reads its own spill range stays the circular reference when lines are inserted") {
  // Excel 16 (measured 2026-12-16): 26 in C30, 17 in G30, =IFERROR(XLOOKUP(17,G:G,C:G),0) in C28 spills 26, 0, 0, 0,
  // 17 and is the circular reference; rows inserted below it or above it and a column inserted inside it keep the
  // spill (C28:H28 with the column) and the circular reference at the formula's new place
  struct Case {
    const char* what;
    bool rows;
    uint32_t at;
    const char* cell;
    const char* last;
  };
  for (const Case& k : {Case{"row 40", true, 39, "C28", "G28"}, Case{"row 2", true, 1, "C29", "G29"}, Case{"column D", false, 3, "C28", "H28"},
                        Case{"column M", false, 12, "C28", "G28"}}) {
    INFO(k.what);
    yctest::Doc t;
    // (another sheet holds one too: the cycles of every sheet are found again after a shift, macro_diff's run)
    for (const uint32_t at : {t.sheet(), t.d.AddSheet("Other")}) {
      REQUIRE(t.Set("C30", "26", at));
      REQUIRE(t.Set("G30", "17", at));
      REQUIRE(t.Set("C28", "=IFERROR(XLOOKUP(17,G:G,C:G),0)", at));
      t.d.Recalc();
    }
    const uint32_t sh = t.d.wb().sheets[1]->id;
    REQUIRE(t.N("G28", sh) == 17);
    REQUIRE(t.d.circular_cells.size() == 2);
    if (k.rows) t.d.InsertRows(sh, k.at, 1);
    else t.d.InsertCols(sh, k.at, 1);
    t.d.Recalc();
    CHECK(t.N(k.cell, sh) == 26);
    CHECK(t.N(k.last, sh) == 17);
    CHECK(t.d.circular_cells.size() == 2);
    const uint64_t at = yc::engine::Key(sh, yctest::Doc::P(k.cell).row, yctest::Doc::P(k.cell).col);
    CHECK(std::find(t.d.circular_cells.begin(), t.d.circular_cells.end(), at) != t.d.circular_cells.end());
  }
}

TEST_CASE("doc_fuzz seed 99007204: an array entered over several cells isn't cut into a table") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("D3:E4"), true, "") != 0);
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("B3:B4"), "A1:A2*2"));
  t.d.Recalc();
  const uint32_t before = t.d.protect_blocks();
  CHECK_FALSE(t.d.MoveCells(sh, yctest::Doc::Range("B3:B5"), sh, 1, 3));  // B3:B4 would be D2:D3, over the header
  CHECK(t.d.protect_blocks() > before);
  CHECK(t.T("D3") == "Column1");
  CHECK(t.d.MoveCells(sh, yctest::Doc::Range("B3:B5"), sh, 6, 0));  // elsewhere: moves
  t.d.Recalc();
  CHECK(t.F("A7") == "=A1:A2*2");  // a cut keeps naming the cells it named
}

TEST_CASE("doc_fuzz seed 10573473: Undo of a fill over a #SPILL! anchor gives the cell in its way back") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("C10", "$5"));
  REQUIRE(t.Set("C8", "=SEQUENCE(3)"));
  REQUIRE(t.V("C8").IsError());
  // the fill empties C10 (C7's blank): C8 spills; Undo puts the 5 back and C8 is #SPILL! again
  CheckStep(t, [&] { t.d.AutoFill(sh, yctest::Doc::Range("C6:D8"), yctest::Doc::Range("C6:D11")); });
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.N("C10") == 5);
  CHECK(t.V("C8").IsError());
}

TEST_CASE("doc_fuzz seed 10553941: two arrays reading each other's spill are a circular reference, in every order") {
  for (int order = 0; order < 2; ++order) {
    INFO("order " << order);
    yctest::Doc t;
    // A4 reads G5:H6 (G4's spill) and spills over B4; G4 reads B3:C4 (B4 is A4's spill)
    auto a4 = [&] { REQUIRE(t.Set("A4", "=G4:H5*2")); };
    auto g4 = [&] { REQUIRE(t.Set("G4", "=TRANSPOSE(B3:C4)")); };
    if (order == 0) a4(), g4();
    else g4(), a4();
    CHECK_FALSE(t.d.circular_cells.empty());
    const auto circular = t.d.circular_cells.size();
    t.d.RecalcAll();
    CHECK(t.d.circular_cells.size() == circular);
  }
}

TEST_CASE("doc_fuzz seed 10592817: a formula typed into a spill after a fill through it blocks the spill") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("B12", "=TRANSPOSE(A1:B2)"));
  REQUIRE(t.V("C13").IsNumber());
  CheckStep(t, [&] { t.d.AutoFill(sh, yctest::Doc::Range("C9:C10"), yctest::Doc::Range("C9:C12")); });

  CheckStep(t, [&] { t.d.SetInput(sh, 11, 2, "=A1+B2"); });
  CHECK(t.V("B12").IsError());
}

TEST_CASE("doc_fuzz seed 580: Undo puts back a formula a cycle keeps with the value it showed") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A11", "=VLOOKUP(A1,A1:C9,2,FALSE)"));
  REQUIRE(t.T("A11") == "#N/A");
  // cells deleted up move it into the range it reads: a cycle, which keeps the value it showed
  t.d.DeleteCells(sh, yctest::Doc::Range("A7:A9"), true);
  t.d.Recalc();
  REQUIRE(t.F("A8") == "=VLOOKUP(A1,A1:C9,2,FALSE)");
  REQUIRE(t.T("A8") == "#N/A");
  // a fill clears it, and Undo puts it back as it was, not as a typed formula's 0
  CheckStep(t, [&] { t.d.FillDown(sh, yctest::Doc::Range("A7:A9")); });
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.T("A8") == "#N/A");
}

TEST_CASE("doc_fuzz seed 10660583: deleting an array's anchor calculates what read its spilled values") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  SECTION("alone") {
    REQUIRE(t.Set("B2", "=SEQUENCE(3)"));
    REQUIRE(t.Set("F7", "=B3*2"));
    REQUIRE(t.T("F7") == "4");
    t.d.DeleteRows(sh, 0, 2);
    t.d.Recalc();
    CHECK(t.F("F5") == "=B1*2");
    CHECK(t.T("F5") == "0");
  }
  SECTION("as the fuzzer did") {
    const uint32_t two = t.d.AddSheet("Q 1");
    REQUIRE(t.Set("B2", "=SEQUENCE(3)"));
    REQUIRE(t.Set("F7", "=B3*2"));
    t.d.AutoFill(sh, yctest::Doc::Range("B9:B11"), yctest::Doc::Range("B9:B14"));
    t.d.Recalc();
    t.d.SetInput(two, 7, 3, "=OFFSET(A1,1,1)");
    t.d.Recalc();
    REQUIRE(t.T("F7") == "4");
    t.d.DeleteRows(sh, 0, 2);
    t.d.Recalc();
    CHECK(t.T("F5") == "0");
  }
}

TEST_CASE("doc_fuzz seed 10882828: Undo and Redo keep the circular references their version had") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("E9", "=VLOOKUP(A1,A1:C9,2,FALSE)"));
  REQUIRE(t.T("E9") == "#N/A");
  REQUIRE(t.Set("B5", "=COUNT(A:A)"));
  // moved into column A: a cycle, which E9 reads and keeps its value; Redo puts back a version taken settled
  CheckStep(t, [&] { t.d.DeleteCells(sh, yctest::Doc::Range("A4:A6"), false); });
  REQUIRE(t.F("A5") == "=COUNT(A:A)");
  CHECK(!t.d.circular_cells.empty());
  CHECK(t.T("E9") == "#N/A");
  CheckStep(t, [&] { REQUIRE(t.d.Merge(sh, yctest::Doc::Range("E9:F9"))); });
  CHECK(t.T("E9") == "#N/A");
}

TEST_CASE("doc_fuzz seed 11051768: a formula reading a table header follows the text the header is made") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "a"));
  REQUIRE(t.Set("B1", "b"));
  REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A1:B3"), true, "TableStyleMedium2") != 0);
  REQUIRE(t.Set("E1", "=B1&\"x\""));
  REQUIRE(t.T("E1") == "bx");
  // a formula typed into a header becomes its value as text before it is calculated: "0" (Excel)
  CheckStep(t, [&] { t.d.SetInput(sh, 0, 1, "=1+1"); });
  CHECK(t.V("B1").IsString());
  CHECK(t.T("E1") == t.T("B1") + "x");
}

TEST_CASE("doc_fuzz seed 11051768: the fuzzer's steps") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto step = [&](auto&& fn) {
    t.d.Begin("step");
    fn();
    t.d.Commit();
    t.d.Recalc();
  };
  step([&] { t.d.SetArrayFormula(sh, yctest::Doc::Range("E3"), "A1:B3*2"); });
  step([&] { t.d.ClearContents(sh, yctest::Doc::Range("D6:E7")); });
  step([&] { t.d.InsertCols(sh, 0, 1); });
  step([&] { t.d.Paste(sh, 7, 0, t.d.Copy(sh, yctest::Doc::Range("B2:C3"))); });
  step([&] { t.d.AddTable(sh, yctest::Doc::Range("A1:A3"), true, "TableStyleMedium2"); });
  step([&] { t.d.SetInput(sh, 11, 4, "12%"); });
  step([&] { t.d.MoveCells(sh, yctest::Doc::Range("E8:E10"), sh, 6, 5); });
  step([&] { t.d.SetInput(sh, 0, 1, "=OFFSET(A1,1,1)"); });
  step([&] { t.d.InsertRows(sh, 2, 2); });
  step([&] { t.d.Paste(sh, 0, 3, t.d.Copy(sh, yctest::Doc::Range("B5:C5"))); });
  step([&] { t.d.SetInput(sh, 0, 0, "=A1+B2"); });
  INFO("B1 " << t.T("B1") << " F5 " << t.F("F5"));
  const std::string shown = t.T("F5");
  t.d.RebuildAll();
  t.d.Recalc();
  CHECK(t.T("F5") == shown);
}

TEST_CASE("doc_fuzz seed 11652641: a fill refused over part of an array changes nothing, its merged cells either") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("D11:E11")));
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("D12:E14"), "A1:B3*2"));
  t.d.Recalc();
  const std::string before = Dump(t);
  const size_t merges = t.d.S(sh)->merges->size();
  t.d.Begin("fill");
  t.d.AutoFill(sh, yctest::Doc::Range("D11:E13"), yctest::Doc::Range("D11:E14"));
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.S(sh)->merges->size() == merges);
  CHECK(Dump(t) == before);
}

TEST_CASE("doc_fuzz seed 11682258: a reference to a deleted sheet on a copied sheet stays one formula with its text") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  auto step = [&](auto&& fn) {
    t.d.Begin("step");
    fn();
    t.d.Commit();
    t.d.Recalc();
  };
  auto chart = [&](uint32_t on, const std::string& values) {
    model::ChartObj c;
    c.series.emplace_back();
    c.series[0].values = values;
    t.d.AddChart(on, c);
  };
  step([&] { t.d.SetInput(sh, 7, 1, "=SUM(Data!A1:A3)"); });
  step([&] { t.d.AddTable(data, yctest::Doc::Range("B6:C8"), true, "TableStyleMedium2"); });
  step([&] { t.d.ClearContents(sh, yctest::Doc::Range("A4:B4")); });
  step([&] { t.d.InsertCols(sh, 0, 1); });
  step([&] { chart(data, "Data!C6:D8"); });
  step([&] { t.d.InsertCols(data, 2, 1); });
  step([&] { t.d.SetInput(sh, 3, 0, "=TRANSPOSE(A1:B2)"); });
  step([&] { t.d.SetInput(sh, 7, 1, "=COUNT(A:A)"); });
  uint32_t copy = 0;
  step([&] { copy = t.d.CopySheet(sh); });
  step([&] { t.d.SetInput(copy, 2, 1, "-23"); });
  step([&] { t.d.SetInput(sh, 3, 1, "21"); });
  step([&] { REQUIRE(t.d.DeleteSheet(data)); });
  step([&] { t.d.MoveCells(copy, yctest::Doc::Range("A10:B12"), copy, 10, 1); });
  step([&] { t.d.InsertRows(sh, 1, 2); });
  step([&] { t.d.Merge(sh, yctest::Doc::Range("C9:D10")); });
  step([&] {
    model::CfRule rule;
    rule.ranges.push_back(yctest::Doc::Range("B1"));
    rule.type = model::CfType::Expression;
    rule.formula1 = "SUM($B$1:$B$4)>3";
    t.d.AddCondFormat(copy, rule);
  });
  step([&] { chart(copy, "'Sheet1 (2)'!D5:E5"); });
  step([&] { t.d.InsertRows(copy, 6, 1); });
  // the two cells' =SUM(#REF!A1:A3) are one formula, as their text reads back
  CHECK(t.d.S(sh)->GetFormula(8, 2) == t.d.S(copy)->GetFormula(8, 2));
  const model::Workbook wb = t.d.wb();
  yc::io::LoadResult lr = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(wb, yc::io::SaveOptions{}));
  REQUIRE(lr.ok);
  yc::engine::Document fresh(std::move(lr.wb));
  CHECK(yc::io::ContentDump(fresh.wb()) == Dump(t));
}

TEST_CASE("a sort that leaves every line in place is a step on the undo list, as Excel's (measured)") {
  // measured 2026-11-16: after sorting 1, 2, 3 ascending, Excel's Undo is enabled; Ctrl+Z took back the edit before
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "1"));
  REQUIRE(t.Set("A2", "2"));
  REQUIRE(t.Set("A3", "3"));
  const size_t depth = t.d.UndoDepth();
  t.d.Begin("Sort");
  t.d.Sort(sh, yctest::Doc::Range("A1:A3"), {yc::engine::SortKey{0, false}}, false);
  t.d.Commit();
  CHECK(t.d.UndoDepth() == depth + 1);
  REQUIRE(t.d.Undo());
  CHECK(t.T("A3") == "3");  // the sort's step undone, the typing before it kept
}

namespace {

// A1:E6 a list with the sheet's AutoFilter hiding row 3 (MSFT), a total in row 7 and a column G beside it
uint32_t FilteredList(yctest::Doc& t) {
  const uint32_t sh = t.sheet();
  const char* names[] = {"AAPL", "MSFT", "TSMC", "NVDA", "AMZN"};
  const char* heads[] = {"Name", "Qty", "Price", "Total", "When"};
  for (int c = 0; c < 5; ++c) REQUIRE(t.Set((std::string(1, static_cast<char>('A' + c)) + "1").c_str(), heads[c]));
  for (int i = 0; i < 5; ++i) {
    const std::string r = std::to_string(i + 2);
    REQUIRE(t.Set(("A" + r).c_str(), names[i]));
    REQUIRE(t.Set(("B" + r).c_str(), std::to_string(10 * (i + 1))));
    REQUIRE(t.Set(("C" + r).c_str(), "1.5"));
    REQUIRE(t.Set(("D" + r).c_str(), "=B" + r + "*C" + r));
    REQUIRE(t.Set(("E" + r).c_str(), std::to_string(45000 + i)));
    REQUIRE(t.Set(("G" + r).c_str(), r));
  }
  REQUIRE(t.Set("A7", "Sum"));
  REQUIRE(t.Set("B7", "=SUBTOTAL(9,B2:B6)"));
  REQUIRE(t.d.SetAutoFilter(sh, yctest::Doc::Range("A1:E6")));
  model::FilterColumn fc;
  fc.field = 0;
  fc.kind = 1;
  fc.values = {"aapl", "tsmc", "nvda", "amzn"};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);
  REQUIRE(t.d.S(sh)->rows->IsHidden(2));
  return sh;
}

}  // namespace

TEST_CASE("a table over part of a filtered list is refused before anything changes, as Excel's (measured)") {
  // basics seq2708: Ctrl+T over B2:E7 without headers inserted no header row (refused), went on, and made D2's formula
  // the text 15 of a header. Excel 16 (ListObjects.Add, measured 2026-11-16) refuses B2:E7, A2:E7, A3:E4 and A1:D6
  // with or without headers: "This will change a filtered range on your worksheet..."
  for (const char* range : {"B2:E7", "A2:E7", "A3:E4", "A1:D6"}) {
    for (const bool headers : {false, true}) {
      yctest::Doc t;
      const uint32_t sh = FilteredList(t);
      const std::string before = Dump(t);
      const size_t depth = t.d.UndoDepth();
      std::string err;
      t.d.Begin("Create Table");
      CHECK(t.d.AddTable(sh, yctest::Doc::Range(range), headers, "", &err) == 0);
      t.d.Commit();
      INFO(range << (headers ? " with headers" : " without headers"));
      CHECK(err.find("change a filtered range") != std::string::npos);
      CHECK(Dump(t) == before);
      CHECK(t.d.UndoDepth() == depth);
      CHECK(t.F("D2") == "=B2*C2");
    }
  }
}

TEST_CASE("a table over all of a filtered list takes its criteria only when it is the list, as Excel's (measured)") {
  // the list is A1:E7: applying the filter takes in the rows under it (AutoFilterExtent), as Excel's AutoFilter.Range
  // reads (measured: A1:E7 for a filter set on A1:E6)
  {  // exactly the list: the table's buttons are the sheet's, the hidden row stays hidden
    yctest::Doc t;
    const uint32_t sh = FilteredList(t);
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A1:E7"), true, "") != 0);
    CHECK(t.d.S(sh)->rows->IsHidden(2));
    CHECK(yc::engine::TableOwnsSheetFilter(*t.d.S(sh), t.d.S(sh)->tables->front()));
  }
  for (const char* range : {"A1:E8", "A1:F7", "A1:F9", "A1:E6"}) {  // more or fewer rows: the criteria go, the row shows
    yctest::Doc t;
    const uint32_t sh = FilteredList(t);
    INFO(range);
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range(range), true, "") != 0);
    CHECK_FALSE(t.d.S(sh)->rows->IsHidden(2));
    CHECK(t.d.S(sh)->autofilter->hidden.empty());
    CHECK(t.d.S(sh)->autofilter->columns.empty());
  }
  {  // the list without headers: a header row is inserted above it, the criteria go
    yctest::Doc t;
    const uint32_t sh = FilteredList(t);
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A1:E6"), false, "") != 0);
    CHECK(t.T("A1") == "Column1");
    CHECK(t.T("A2") == "Name");
    CHECK(t.F("D3") == "=B3*C3");
    CHECK(t.T("G2") == "2");  // column G stays
    for (uint32_t r = 0; r < 9; ++r) CHECK_FALSE(t.d.S(sh)->rows->IsHidden(r));
  }
  {  // apart from the list: the sheet's AutoFilter stays as it was
    yctest::Doc t;
    const uint32_t sh = FilteredList(t);
    REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("I1:J3"), true, "") != 0);
    CHECK(t.d.S(sh)->rows->IsHidden(2));
    CHECK(t.d.S(sh)->autofilter->range == yctest::Doc::Range("A1:E7"));
  }
  {  // apart, without headers, its header row inserted across the hidden row: refused (Excel raises), nothing changes
    yctest::Doc t;
    const uint32_t sh = FilteredList(t);
    const std::string before = Dump(t);
    t.d.Begin("Create Table");
    CHECK(t.d.AddTable(sh, yctest::Doc::Range("G2:H3"), false, "") == 0);
    t.d.Commit();
    CHECK(Dump(t) == before);
  }
}

TEST_CASE("a table's header or totals row whose insertion is refused writes nothing over the cells in the way") {
  yctest::Doc t;
  const uint32_t sh = FilteredList(t);
  REQUIRE(t.Set("I2", "a"));
  REQUIRE(t.Set("J2", "b"));
  REQUIRE(t.Set("I3", "1"));
  REQUIRE(t.Set("J3", "2"));
  REQUIRE(t.Set("I4", "in the way"));
  const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("I2:J3"), true, "");
  REQUIRE(id != 0);
  // the header row, hidden and shown again with I2 taken, needs an insertion at I3 across the hidden row 3: refused,
  // and I2 keeps its text (it was written over with the column's name)
  REQUIRE(t.d.UpdateTable(sh, id, [](model::Table& x) { x.header = false; }));
  REQUIRE(t.Set("I2", "taken"));
  const std::string before = Dump(t);
  CHECK_FALSE(t.d.UpdateTable(sh, id, [](model::Table& x) { x.header = true; }));
  CHECK(t.T("I2") == "taken");
  CHECK(Dump(t) == before);
  // the totals row under a table whose next row is taken, the insertion across the hidden row refused
  yctest::Doc u;
  const uint32_t sh2 = FilteredList(u);
  REQUIRE(u.Set("I1", "a"));
  REQUIRE(u.Set("J1", "b"));
  REQUIRE(u.Set("I2", "1"));
  REQUIRE(u.Set("I3", "in the way"));
  const uint32_t id2 = u.d.AddTable(sh2, yctest::Doc::Range("I1:J2"), true, "");
  REQUIRE(id2 != 0);
  const std::string before2 = Dump(u);
  CHECK_FALSE(u.d.UpdateTable(sh2, id2, [](model::Table& x) { x.totals = true; }));
  CHECK(u.T("I3") == "in the way");
  CHECK(Dump(u) == before2);
}

TEST_CASE("an AutoFilter set on whole rows or columns goes as far as the data, as Excel's (measured)") {
  // Excel 16, measured 2026-11-16: over data in A1:H7, Range("3:4").AutoFilter reads A3:H7 and Range("B:C") B1:C7.
  // Whole rows kept their width to XFD, and a table over the list was refused (basics seq19)
  for (const bool rows : {true, false}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (int r = 1; r <= 7; ++r) {
      for (char c = 'A'; c <= 'H'; ++c) REQUIRE(t.Set((std::string(1, c) + std::to_string(r)).c_str(), r == 1 ? std::string("h") + c : std::to_string(r)));
    }
    const model::Sheet& s0 = *t.d.S(sh);
    const Rect given = rows ? Rect{2, 0, 3, s0.col_limit - 1} : Rect{0, 1, s0.row_limit - 1, 2};
    REQUIRE(t.d.SetAutoFilter(sh, given));
    INFO((rows ? "rows 3:4" : "columns B:C"));
    CHECK(t.d.S(sh)->autofilter->range == yctest::Doc::Range(rows ? "A3:H7" : "B1:C7"));
    // a table over part of the list is refused, one over all its header row and columns takes it over (measured)
    std::string err;
    CHECK(t.d.AddTable(sh, yctest::Doc::Range(rows ? "A3:E4" : "B1:B7"), true, "", &err) == 0);
    CHECK(err.find("change a filtered range") != std::string::npos);
    CHECK(t.d.AddTable(sh, yctest::Doc::Range(rows ? "A3:H4" : "B1:C7"), true, "", &err) != 0);
  }
}

TEST_CASE("a paste whose copy area would run past the sheet's edge is refused, as Excel's (measured)") {
  // Excel 16, measured 2026-11-16 (Range.Copy Destination): B5:XFD6 to J2, A1:B2 to XFD1 and a whole column to row 2
  // raise "We can't paste here because the Copy area and paste area aren't the same size"; B5:XFD6 to A2 fits.
  // YCGrid pasted the used part of the copy and selected cells past XFD (basics seq 268656)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("B5", "1"));
  REQUIRE(t.Set("C6", "2"));
  const model::Sheet& s = *t.d.S(sh);
  const yc::engine::ClipData wide = t.d.Copy(sh, Rect{4, 1, 5, s.col_limit - 1});
  CHECK(wide.cols == 2);  // only the used part is copied...
  CHECK(wide.area.Cols() == 16383);  // ...but the copy area is what a paste must fit
  CHECK(yc::engine::PasteRunsOffSheet(wide, 1, 9));
  CHECK_FALSE(yc::engine::PasteRunsOffSheet(wide, 1, 0));
  CHECK(yc::engine::PasteRunsOffSheet(t.d.Copy(sh, yctest::Doc::Range("A1:B2")), 0, 16383));
  CHECK_FALSE(yc::engine::PasteRunsOffSheet(t.d.Copy(sh, yctest::Doc::Range("A1:B2")), 0, 16382));
  const yc::engine::ClipData column = t.d.Copy(sh, Rect{0, 1, s.row_limit - 1, 1});
  CHECK_FALSE(yc::engine::PasteRunsOffSheet(column, 0, 3));
  CHECK(yc::engine::PasteRunsOffSheet(column, 1, 3));
  // transposed, the copy area's rows go across
  CHECK(yc::engine::PasteRunsOffSheet(t.d.Copy(sh, yctest::Doc::Range("A1:A3")), 0, 16382, true));
}

TEST_CASE("a refusal's kind stays until the next refusal, whatever is allowed in between") {
  // basics seq270330: Delete Sheet Rows over two areas refused the first (a table's header row), the next area's
  // allowed check cleared the kind, and the UI showed "The cell or chart you're trying to change is on a protected
  // sheet" on a sheet without protection
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("D5", "a"));
  REQUIRE(t.Set("E5", "b"));
  REQUIRE(t.Set("D6", "1"));
  REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("D5:E6"), true, "") != 0);
  const uint32_t before = t.d.protect_blocks();
  CHECK(t.d.RefuseRowsCols(sh, true, false, 4, 1));  // row 5, the table's header row: refused
  CHECK(t.d.protect_blocks() == before + 1);
  CHECK(t.d.block_table_shift());
  CHECK_FALSE(t.d.RefuseRowsCols(sh, true, false, 1, 1));  // row 2: allowed
  REQUIRE(t.Set("A1", "x"));  // a write (Refuse asked, allowed)
  CHECK(t.d.protect_blocks() == before + 1);
  CHECK(t.d.block_table_shift());  // still what the last refusal was
  // the next refusal says its own kind only
  t.d.SetArrayFormula(sh, yctest::Doc::Range("J1:J3"), "1");
  t.d.SetInput(sh, 1, 9, "5");  // part of the array: refused
  CHECK(t.d.protect_blocks() == before + 2);
  CHECK(t.d.block_array());
  CHECK_FALSE(t.d.block_table_shift());
}

TEST_CASE("the anchor of an array entered with Ctrl+Shift+Enter is part of it: a write there changes nothing") {
  // Excel 16 (measured): Range("A4").Formula = "=1" over A4:B4's array {=D1*2} leaves A4 and B4 as they were. Written
  // as "a range written cell by cell", the anchor took a plain formula while the array's record and B4's value stayed;
  // a formula reading B4 was never calculated again, and a save and open showed other values (doc_fuzz seed 17241693)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("D1", "3"));
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A4:B4"), "D1*2"));
  t.d.Recalc();
  const uint32_t before = t.d.protect_blocks();
  t.d.SetFormula(sh, 3, 0, "1");
  t.d.SetInput(sh, 3, 0, "5");
  t.d.Recalc();
  CHECK(t.d.protect_blocks() == before + 2);
  CHECK(t.d.block_array());
  CHECK(t.F("A4") == "=D1*2");
  CHECK(t.N("A4") == 6);
  CHECK(t.N("B4") == 6);
  // the whole array written over is fine
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A4:B4"), "D1*3"));
  t.d.Recalc();
  CHECK(t.N("B4") == 9);
}

TEST_CASE("the merged cells a fill repeats are an Undo step even when no value changes") {
  // doc_fuzz seed 17480302: C6:C8 holding only the merged C7:C8, filled down to C11, repeated the merge as C10:C11;
  // every pasted cell was already empty, nothing noted the merges, and the workbook changed without an Undo step
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("C7:C8")));
  const size_t depth = t.d.UndoDepth();
  t.d.Begin("Fill");
  t.d.AutoFill(sh, yctest::Doc::Range("C6:C8"), yctest::Doc::Range("C6:C11"), 0);
  t.d.Commit();
  REQUIRE(t.d.S(sh)->MergeAt(9, 2) != nullptr);  // C10:C11
  CHECK(t.d.UndoDepth() == depth + 1);
  REQUIRE(t.d.Undo());
  CHECK(t.d.S(sh)->MergeAt(9, 2) == nullptr);
  CHECK(t.d.S(sh)->MergeAt(6, 2) != nullptr);  // C7:C8 stays
}

TEST_CASE("a table cut onto another sheet's table, then cleared: Undo and Redo give back each version") {
  // doc_fuzz seed 20411091 (cut down): the cut table was kept as a table over the other one, the two fought over B9's
  // name, and Redo of Clear gave back the other. Excel 16 (measured): the cut table goes into the other as cells, one
  // table is left, and what named the cut table is #REF!
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  const uint32_t s2 = t.d.AddSheet("Data");
  auto step = [&](auto fn) {
    t.d.Begin("step");
    fn();
    t.d.Commit();
    t.d.Recalc();
  };
  step([&] { t.d.Paste(s1, 9, 0, t.d.Copy(s1, Rect{1, 4, 1, 5})); });  // copy E2:F2 to A10
  step([&] { t.d.AddTable(s1, Rect{5, 0, 6, 0}, true, "TableStyleMedium2"); });  // A6:A7
  step([&] { t.d.SetInput(s2, 9, 4, "=OFFSET(A1,1,1)"); });
  step([&] { t.d.Merge(s1, Rect{5, 1, 7, 2}, false, false, false); });  // B6:C8
  step([&] { t.d.SetInput(s2, 7, 0, "apple"); });
  step([&] { t.d.AddTable(s2, Rect{8, 0, 11, 1}, true, "TableStyleMedium2"); });  // A9:B12
  step([&] { t.d.SetInput(s1, 1, 7, "=ROWS(Table1)"); });  // H2 names the table that will be cut
  step([&] { t.d.MoveCells(s1, Rect{5, 0, 6, 0}, s2, 8, 1); });  // cut A6:A7 to Data!B9
  auto tables = [&](uint32_t sh) {
    std::string out;
    for (const auto& x : *t.d.S(sh)->tables) {
      out += x.name + " " + yc::core::RectA1(x.range) + " [";
      for (const auto& c : x.columns) out += c.name + ",";
      out += "] ";
    }
    return out;
  };
  INFO("after the cut: " << tables(s2));
  REQUIRE(t.d.S(s2)->tables->size() == 1);
  CHECK(yc::core::RectA1(t.d.S(s2)->tables->front().range) == "A9:B12");
  CHECK(t.d.S(s1)->tables->empty());
  CHECK(t.F("H2") == "=ROWS(#REF!)");
  const std::string before = Dump(t);
  const size_t depth = t.d.UndoDepth();
  t.d.Begin("clear");
  t.d.ClearContents(s2, Rect::Cell(8, 1));  // B9
  t.d.Commit();
  t.d.Recalc();
  const std::string after = Dump(t);
  const std::string after_tables = tables(s2);
  INFO("after the clear: " << after_tables);
  if (t.d.UndoDepth() > depth) {
    REQUIRE(t.d.Undo());
    t.d.Recalc();
    CHECK(Dump(t) == before);
    REQUIRE(t.d.Redo());
    t.d.Recalc();
    INFO("after Redo: " << tables(s2));
    CHECK(tables(s2) == after_tables);
    CHECK(Dump(t) == after);
  } else {
    CHECK(after == before);
  }
}

TEST_CASE("a merge over any of a table's cells is refused, as in Excel") {
  // doc_fuzz seed 31000041 (its invariants): rows inserted above a table moved it under a later merge, which cut it.
  // Excel 16 refuses Range.Merge over a table's edge and inside it (measured)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("C10", "h1"));
  REQUIRE(t.Set("D10", "h2"));
  REQUIRE(t.d.AddTable(sh, Rect{9, 2, 11, 3}, true, "TableStyleMedium2") != 0);  // C10:D12
  const uint32_t refused = t.d.protect_blocks();
  CHECK_FALSE(t.d.Merge(sh, Rect{8, 3, 10, 3}, false, false, false));  // D9:D11, across its edge
  CHECK_FALSE(t.d.Merge(sh, Rect{10, 2, 10, 3}, false, false, false));  // C11:D11, inside
  CHECK(t.d.protect_blocks() == refused + 2);
  CHECK(t.d.block_table_merge());
  CHECK(t.d.S(sh)->merges->empty());
  CHECK(t.d.Merge(sh, Rect{1, 5, 2, 6}, false, false, false));  // F2:G3, beside it
}

TEST_CASE("merged cells cut or copied onto a table's cells come unmerged, as in Excel") {
  // doc_fuzz seed 32000257 (its invariants): a cut of D7:E9 merged onto a table made a merged area inside it. Excel 16
  // moves or pastes the cells there unmerged (measured), and the table keeps its range
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("C4", "h1"));
  REQUIRE(t.Set("D4", "h2"));
  REQUIRE(t.d.AddTable(sh, Rect{3, 2, 4, 3}, true, "TableStyleMedium2") != 0);  // C4:D5
  REQUIRE(t.Set("G7", "m"));
  REQUIRE(t.d.Merge(sh, Rect{6, 6, 8, 7}, false, false, false));  // G7:H9
  REQUIRE(t.d.MoveCells(sh, Rect{6, 6, 8, 7}, sh, 4, 2));         // cut to C5
  CHECK(t.d.S(sh)->merges->empty());
  CHECK(t.T("C5") == "m");
  CHECK(yc::core::RectA1(t.d.S(sh)->tables->front().range) == "C4:D5");
  REQUIRE(t.Set("K7", "n"));
  REQUIRE(t.d.Merge(sh, Rect{6, 10, 7, 11}, false, false, false));  // K7:L8
  t.d.Paste(sh, 3, 2, t.d.Copy(sh, Rect{6, 10, 7, 11}));            // copy onto C4
  CHECK(t.d.S(sh)->merges->size() == 1);  // K7:L8 itself
}

TEST_CASE("merged cells cut onto part of another merged area undo that one, and a copy there is refused") {
  // doc_fuzz seed 33003351 (its invariants): the cut left two merged areas overlapping. Excel 16 (measured): the cut
  // goes through and undoes the merged area it lands on part of; a copy onto part of one is refused
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A2", "a"));
  REQUIRE(t.d.Merge(sh, Rect{1, 0, 2, 1}, false, false, false));  // A2:B3
  REQUIRE(t.Set("F3", "f"));
  REQUIRE(t.d.Merge(sh, Rect{2, 5, 4, 6}, false, false, false));  // F3:G5
  const auto before = Dump(t);
  t.d.Begin("cut");
  REQUIRE(t.d.MoveCells(sh, Rect{1, 0, 2, 1}, sh, 2, 4));  // to E3
  t.d.Commit();
  REQUIRE(t.d.S(sh)->merges->size() == 1);
  CHECK(yc::core::RectA1(t.d.S(sh)->merges->front()) == "E3:F4");
  CHECK(t.T("E3") == "a");
  REQUIRE(t.d.Undo());
  CHECK(Dump(t) == before);
}

TEST_CASE("rows inserted into a table on whole columns grow the sheet with it; columns past XFD are refused") {
  // doc_fuzz --wide seeds 20680024, 20840077: a row inserted into a table on A:B, or above a merged area reaching the
  // last row, pushed it past the sheet's end without growing the sheet. Rows grow on demand (PLAN 5.1, kept on purpose
  // where Excel refuses, measured): the sheet grows as for cells. Columns stop at XFD: refused, as in Excel (measured)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "h1"));
  REQUIRE(t.Set("B1", "h2"));
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  REQUIRE(t.d.AddTable(sh, Rect{0, 0, last, 1}, true, "TableStyleMedium2") != 0);  // A:B
  REQUIRE(t.d.Merge(sh, Rect{last - 1, 3, last, 4}, false, false, false));         // D1048575:E1048576
  t.d.InsertRows(sh, 11, 1);
  const auto* s = t.d.S(sh);
  CHECK(s->tables->front().range.r1 == last + 1);
  CHECK(s->merges->front().r1 == last + 1);
  CHECK(s->row_limit > last + 1);
  yctest::Doc u;
  const uint32_t sh2 = u.sheet();
  REQUIRE(u.Set("XFC1", "h1"));
  REQUIRE(u.d.AddTable(sh2, Rect{0, 16382, 4, 16383}, true, "TableStyleMedium2") != 0);  // XFC1:XFD5
  const uint32_t refused = u.d.protect_blocks();
  u.d.InsertCols(sh2, 3, 1);
  CHECK(u.d.protect_blocks() == refused + 1);
  CHECK(u.d.block_table_shift());
}

TEST_CASE("a name over two whole rows spilled from column B doesn't fit the sheet: #SPILL!, the same after Undo and Redo") {
  // doc_fuzz --wide seed 20920008: =Rate*2 in B10 with Rate = A3:XFD4 (2 x 16,384) spilled part of itself, and Redo
  // spilled another part. It runs past XFD from column B: #SPILL! with nothing spilled (Excel 16, measured; from
  // column A it spills)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.AddName("Rate", "=Sheet1!$A$3:$XFD$4"));
  REQUIRE(t.Set("A3", "1"));
  const std::string before = Dump(t);
  t.d.Begin("type");
  REQUIRE(t.d.SetInput(sh, 9, 1, "=Rate*2"));
  t.d.Commit();
  t.d.Recalc();
  const std::string after = Dump(t);
  CHECK(t.T("B10") == "#SPILL!");
  CHECK(t.T("B11").empty());
  CHECK(t.T("C10").empty());
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(Dump(t) == before);
  REQUIRE(t.d.Redo());
  t.d.Recalc();
  CHECK(Dump(t) == after);
  REQUIRE(t.Set("A20", "=Rate*2"));  // from column A it fits
  CHECK(t.T("A20") == "2");
  CHECK(t.T("XFD21") == "0");
}

TEST_CASE("cells or columns inserted that would push a merged area past XFD are refused") {
  // doc_fuzz --wide seed 21200010: cells inserted at B:B with a shift right stretched A7:XFD7 merged to A7:XFE7. Excel 16
  // refuses an insertion that would push merged cells off the sheet (measured)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.Merge(sh, Rect{6, 0, 6, yc::core::kMaxCols - 1}, false, false, false));  // A7:XFD7
  const uint32_t refused = t.d.protect_blocks();
  t.d.InsertCells(sh, Rect{0, 1, t.d.S(sh)->row_limit - 1, 1}, false);  // B:B, shift right
  CHECK(t.d.protect_blocks() == refused + 1);
  CHECK(t.d.block_off_sheet());
  t.d.InsertCols(sh, 3, 1);
  CHECK(t.d.protect_blocks() == refused + 2);
  REQUIRE(t.d.S(sh)->merges->size() == 1);
  CHECK(t.d.S(sh)->merges->front().c1 == yc::core::kMaxCols - 1);
  t.d.InsertCells(sh, Rect{0, 1, 3, 1}, false);  // B1:B4: rows the merged area isn't in
  CHECK(t.d.protect_blocks() == refused + 2);
}

TEST_CASE("Paste Special with an operation over an array formula is refused, and leaves the array whole") {
  // doc_fuzz --more seed 80142: Values and formats, transposed, Divide, from empty cells onto D4:F5, over all of the
  // array E4:F5: its anchor kept the array's formula while its other cells took #DIV/0! as constants, and Redo showed
  // the array's values again
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.SetArrayFormula(sh, Rect{3, 4, 4, 5}, "A1:B3*2"));  // E4:F5
  t.d.Recalc();
  const yc::engine::ClipData clip = t.d.Copy(sh, Rect{10, 3, 12, 4});  // D11:E13, empty
  const std::string before = Dump(t);
  const uint32_t refused = t.d.protect_blocks();
  t.d.Begin("paste");
  t.d.Paste(sh, 3, 3, clip, yc::engine::PasteMode::ValuesAndFormats, true, false, yc::engine::PasteOp::Divide);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.protect_blocks() == refused + 1);
  CHECK(t.d.block_array());
  CHECK(Dump(t) == before);
  // beside the array the operation works, with Undo and Redo
  t.Set("H4", "6");
  t.Set("J1", "3");
  const yc::engine::ClipData three = t.d.Copy(sh, Rect{0, 9, 0, 9});
  CheckStep(t, [&] { t.d.Paste(sh, 3, 7, three, yc::engine::PasteMode::Values, false, false, yc::engine::PasteOp::Multiply); });
  CHECK(t.N("H4") == 18);
  // so is Skip Blanks over all of an array (doc_fuzz --more seed 22650345: one cell of E4:F5 written, the array kept
  // over the others, and Redo showed the array's value there)
  t.Set("L1", "8");
  const yc::engine::ClipData blanks = t.d.Copy(sh, Rect{0, 10, 1, 11});  // K1:L2: one value among blanks
  const std::string before2 = Dump(t);
  t.d.Begin("paste");
  t.d.Paste(sh, 3, 4, blanks, yc::engine::PasteMode::Formulas, false, true);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.protect_blocks() == refused + 2);
  CHECK(t.d.block_array());
  CHECK(Dump(t) == before2);
}

TEST_CASE("a name before a sheet's reference is written so it reads back the same (Ab:Sheet1!A3)") {
  // doc_fuzz --more seed 24071853: Replace made =A1:A3*2 =Ab:A3*2 (the name Ab to A3), and cut to another sheet it was
  // written =Ab:Sheet1!A3*2, which reads back as the sheets Ab to Sheet1 (#REF!) after a save and an open
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t two = t.d.AddSheet("Two");
  REQUIRE(t.Set("B11", "=A1:A3*2"));
  t.d.Replace(sh, Rect{10, 1, 10, 1}, "1", "b", false, false);
  REQUIRE(t.d.GetFormulaA1(sh, 10, 1) == "=Ab:A3*2");
  REQUIRE(t.d.MoveCells(sh, Rect{10, 1, 10, 1}, two, 7, 2));  // to Two!C8
  const std::string text = t.d.GetFormulaA1(two, 7, 2);
  CHECK(text == "=(Ab):Sheet1!A3*2");
  // the text reads back as the same formula
  REQUIRE(t.d.SetFormula(two, 8, 2, text.substr(1)));
  CHECK(t.d.GetFormulaA1(two, 8, 2) == text);
  t.d.Recalc();
  CHECK(t.d.GetValue(two, 8, 2) == t.d.GetValue(two, 7, 2));
  // what the same reference is without the name stays as it was
  REQUIRE(t.d.SetFormula(two, 9, 2, "SUM(Sheet1!A1:A3)"));
  CHECK(t.d.GetFormulaA1(two, 9, 2) == "=SUM(Sheet1!A1:A3)");
}

TEST_CASE("a whole column in an array formula is as long as its column's data, whatever else the sheet holds") {
  // doc_fuzz --more seed 26213328: =B:B*2 in D5 was cut to the sheet's used range, which its own spill widened; calculated
  // again (Redo) it spilled further
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B1", "1");
  t.Set("B2", "2");
  t.Set("B3", "3");
  CheckStep(t, [&] { REQUIRE(t.Set("D5", "=B:B*2")); });
  t.d.Recalc();
  CHECK(t.N("D7") == 6);
  CHECK(t.T("D8").empty());
  // the sheet's used range grows elsewhere: the spill stays three cells
  t.Set("Z100", "1");
  t.d.RecalcAll();
  t.d.Recalc();
  CHECK(t.T("D8").empty());
  uint32_t ar = 0, ac = 0;
  const yc::model::SpillRange* sp = t.d.S(sh)->SpillAt(4, 3, &ar, &ac);
  REQUIRE(sp);
  CHECK(sp->rect == Rect{4, 3, 6, 3});
}

TEST_CASE("doc_fuzz seed 33240081: a reference an insertion pushes past XFD is #REF!, and cells as wide as the sheet are rows") {
  // a reference pushed past the last column was kept as an offset past XFD: it read #REF! as text, and only a save and
  // an open made it the #REF! that text is (two formulas of one text until then). Excel 16 (measured, edge_insert_
  // cases): =XFD1+1 is =#REF!+1 after column C goes in, =SUM(B1:XFD1) stays; A11:XFD12 inserted to the right (deleted
  // to the left) are rows 11:12
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("J10", "=XFD1+1");
  t.Set("J9", "=SUM(B1:XFD1)");
  t.d.InsertCols(sh, 2, 1);
  CHECK(t.F("K10") == "=#REF!+1");
  CHECK(t.F("K9") == "=SUM(B1:XFD1)");
  const auto* f = t.d.Formula(t.d.S(sh)->GetFormula(9, 10));
  REQUIRE(f);
  CHECK(f->key.find("#REF!") != std::string::npos);  // one formula with what =#REF!+1 typed is
  yctest::Doc u;
  const uint32_t us = u.sheet();
  u.Set("J10", "=B13*2");
  u.Set("J9", "=B11");
  REQUIRE(u.d.InsertCells(us, Rect{10, 0, 11, yc::core::kMaxCols - 1}, false));  // A11:XFD12 right: rows 11:12 go in
  CHECK(u.F("J10") == "=B15*2");
  CHECK(u.F("J9") == "=B13");
  u.d.DeleteCells(us, Rect{10, 0, 11, yc::core::kMaxCols - 1}, false);  // and back, as rows
  CHECK(u.F("J10") == "=B13*2");
  CHECK(u.F("J9") == "=B11");
}

TEST_CASE("doc_fuzz --xlsx seed 34112022: a name read through a deleted sheet is what its text reads back as") {
  // Replace made Data!A:A3 of Data!A1:A3 (Data!A is a name of the sheet, never defined: #NAME?, Excel 16 measured);
  // Data deleted, its text read #REF!:A3 while it kept #NAME? until a save and an open gave #REF!
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  t.d.RenameSheet(sh, "Sheet1");
  t.Set("A3", "3");
  t.Set("B2", "=SUM(Data!A:A3)");
  t.d.Recalc();
  CHECK(t.T("B2") == "#NAME?");
  REQUIRE(t.d.DeleteSheet(data));
  t.d.Recalc();
  CHECK(t.F("B2") == "=SUM(#REF!:A3)");
  CHECK(t.T("B2") == "#REF!");
}

TEST_CASE("doc_fuzz --xlsx --more seed 35490977: the parentheses the writer puts around a name before a sheet's reference aren't kept") {
  // =(A):Data!E13*2 is written so (A:Data!E13 would read as a range of sheets); read back, the parentheses made it
  // another formula than the one written, one text two formulas until a save and an open
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.AddSheet("Data");
  for (const char* text : {"=(A):Data!E13*2", "=(A1):Data!B2", "=SUM((Foo):Data!A1:A3)"}) {
    t.Set("B1", text);
    CHECK(t.F("B1") == text);
    const auto* f = t.d.Formula(t.d.S(sh)->GetFormula(0, 1));
    REQUIRE(f);
    INFO(f->key);
    // no Paren node around the name or cell: a name's key ends with ', a Paren's with ): "(N'A'):..." / "(R[..]C[..]):..."
    CHECK(f->key.find("')") == std::string::npos);
    CHECK(f->key.rfind("(R", 0) == std::string::npos);
  }
  t.Set("B2", "=(A1):B2");  // parentheses the writer wouldn't put back are the formula's
  CHECK(t.F("B2") == "=(A1):B2");
}

TEST_CASE("doc_fuzz --gaps seed 700022: Undo on a sheet whose calculation is off gives the formulas their values back") {
  // a formula entered there shows 0 (Excel 16); one Undo puts back, moved by inserted cells, keeps the value it had
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "5");
  t.Set("B1", "=A1*2");
  REQUIRE(t.N("B1") == 10);
  t.d.SetSheetCalculation(sh, false);
  t.Set("C1", "=A1+1");
  CHECK(t.N("C1") == 0);  // entered: 0 until the sheet calculates
  const size_t depth = t.d.UndoDepth();
  t.d.Begin("insert");
  REQUIRE(t.d.InsertCells(sh, Rect{0, 0, 0, 0}, false));  // shift right
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.d.UndoDepth() > depth);
  CHECK(t.N("C1") == 10);  // =B1*2 moved right keeps its value
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.F("B1") == "=A1*2");
  CHECK(t.N("B1") == 10);  // put back with its value, not a typed formula's 0
  t.d.SetSheetCalculation(sh, true);
  CHECK(t.N("C1") == 6);
}

TEST_CASE("doc_fuzz --gaps seed 26: an array reading its own cells and another circular reference is still circular") {
  // its values were settled one by one, and the read of A1, a cell another cycle blocks, ended the process (NeedCell
  // isn't a std::exception); the array waits for that cycle, as before
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B2", "10");
  t.Set("B3", "20");
  t.Set("A1", "=A1+1");
  REQUIRE_FALSE(t.d.circular_cells.empty());
  std::string err;
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("C2:C3"), "B2:C3*2+A1", &err));
  t.d.Recalc();
  CHECK_FALSE(t.d.circular_cells.empty());
  CHECK(t.N("C2") == 0);
  t.Set("A2", "=SUM(C2:C3)");  // what reads it waits too
  CHECK(t.N("A2") == 0);
}

TEST_CASE("doc_fuzz --xlsx seed 24000181430: an array value that reads a formula entered later is calculated") {
  // C2:D2 {=A1:B3*2} is A1*2, B1*2; B1's VLOOKUP reads A1:C9, which holds C2, but C2's value doesn't read B1, so no
  // value waits for itself: D2 follows B1 (#N/A). After the step's Redo it kept 0 until a full calculation (Undo of
  // the next step) gave #N/A, so Undo didn't give back what was there
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  std::string err;
  t.d.ClearUndo();
  CheckStep(t, [&] { REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("B3:B5"), "A1:B3*2", &err)); });
  CheckStep(t, [&] { REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("C2:D2"), "A1:B3*2", &err)); });
  CheckStep(t, [&] { REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("E6:F8"), "A1:B3*2", &err)); });
  CheckStep(t, [&] { t.d.SetInput(sh, 0, 1, "=VLOOKUP(A1,A1:C9,2,FALSE)"); });
  CHECK(t.T("B1") == "#N/A");
  CHECK(t.N("C2") == 0);
  CHECK(t.T("D2") == "#N/A");
  CHECK(t.T("F6") == "#N/A");
  CheckStep(t, [&] { t.d.ModifyStyle(sh, yctest::Doc::Range("A1"), [](model::Style& x) { x.bold = true; }); });
}


TEST_CASE("doc_fuzz --xlsx seed 24002581569: a formula filled beside an array follows a cell the next array writes") {
  // B3 {=A1:B3*2} (one cell: A1*2), A4 177, C1 =SUMIF(A1:A10,">2") filled to C4 (=SUMIF(A4:A13,">2")), then
  // A2:A4 {=A1:B3*2} wrote 0 over A4: C4 kept 177 (only a full calculation gave 0)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  std::string err;
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("B3"), "A1:B3*2", &err));
  t.Set("A4", "177");
  t.Set("C1", "=SUMIF(A1:A10,\">2\")");
  t.d.AutoFill(sh, yctest::Doc::Range("C1:D3"), yctest::Doc::Range("C1:D6"));
  t.d.Recalc();
  CHECK(t.N("C4") == 177);
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A2:A4"), "A1:B3*2", &err));
  t.d.Recalc();
  CHECK(t.N("A4") == 0);
  CHECK(t.N("C4") == 0);
}


TEST_CASE("doc_fuzz --xlsx seed 24004181633: a formula under a table doesn't make a totals row over another table") {
  // a formula in the row under a table makes that row its totals row (Excel 16, measured), but the row was the next
  // table's header: the first table took it and the two overlapped
  yctest::Doc t;
  t.Set("A1", "Qty");
  t.Set("A2", "5");
  t.Set("A3", "Px");
  t.Set("A4", "7");
  std::string err;
  const uint32_t first = t.d.AddTable(t.sheet(), Rect{0, 0, 1, 0}, true, "", &err);
  const uint32_t second = t.d.AddTable(t.sheet(), Rect{2, 0, 3, 0}, true, "", &err);
  REQUIRE(first);
  REQUIRE(second);
  t.Set("A3", "=1+1");
  t.d.Recalc();
  CHECK(t.d.TableById(t.sheet(), first)->range == Rect{0, 0, 1, 0});
  CHECK_FALSE(t.d.TableById(t.sheet(), first)->totals);
  CHECK(t.d.TableById(t.sheet(), second)->range == Rect{2, 0, 3, 0});
}


TEST_CASE("doc_fuzz --xlsx seed 2400534: an array reads a lookup that never reads the cells it spills over") {
  // B1 {=A1:B2*2} reads its own cell but its value doesn't (A1*2): settled, no cycle. B4 =TRANSPOSE(A1:B2) reads B1
  // and B2 =VLOOKUP(#REF!,A1:C7,2,FALSE), whose table holds B4's spill, but VLOOKUP stops at its error before it reads
  // the table: no cycle, B4 spills (Excel 16, measured 2026-11-28). Each pass met B1 unsettled, set B4 aside, and the
  // next pass marked B1 again through B2: B4 showed 0 unspilled until Undo of the next step calculated it again.
  // (A sort made the two formulas; header or not, they land one row apart.)
  for (const bool header : {true, false}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    std::string err;
    CheckStep(t, [&] { REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("B2"), "A1:B3*2", &err)); });
    CheckStep(t, [&] { t.d.SetInput(sh, 3, 1, "=VLOOKUP(A1,A1:C9,2,FALSE)"); });
    CheckStep(t, [&] { t.d.Sort(sh, yctest::Doc::Range("B1:B4"), {yc::engine::SortKey{1}}, header); });
    CheckStep(t, [&] { t.d.SetInput(sh, 3, 1, "=TRANSPOSE(A1:B2)"); });
    std::string cyc;
    for (const uint64_t k : t.d.circular_cells) cyc += yc::core::CellA1(yc::engine::KeyRow(k), yc::engine::KeyCol(k)) + " ";
    INFO("circular: " << cyc << "\n" << Dump(t));
    CHECK(t.d.circular_cells.empty());
    const model::SpillRange* sp = t.d.S(sh)->SpillOf(3, 1);
    REQUIRE(sp);
    CHECK(yc::core::RectA1(sp->rect) == "B4:C5");
    CHECK(t.T("C5") == (header ? "0" : "#REF!"));
  }
  // =SUM(A1:C7) there reads the spill: a cycle, and B4 shows 0 without spilling (measured)
  yctest::Doc u;
  u.Set("A1", "1");
  u.Set("B2", "=SUM(A1:C7)");
  u.Set("B4", "=TRANSPOSE(A1:B2)");
  u.d.Recalc();
  CHECK_FALSE(u.d.circular_cells.empty());
  CHECK(u.N("B4") == 0);
  CHECK(u.T("C4").empty());
}

TEST_CASE("Fuzz found: with precision as displayed, a new format on a Ctrl+Shift+Enter array's other cell takes its value back") {
  // doc_fuzz --gaps seed 24037631667: {=A1:B3*2} in C6:D8 with 1E-7 in B1, D6 in 0.000 (2E-7 kept as 0), then D6:D8
  // in another format: D6 kept 0 until a save and an open calculated the array again under the new format
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B1", "0.0000001");
  auto format = [&](const char* range, const char* code) {
    const uint32_t nf = t.d.wb_mut().styles.mut().InternString(code);
    t.d.Begin("format");
    t.d.ModifyStyle(sh, yctest::Doc::Range(range), [nf](model::Style& s) { s.numfmt = nf; });
    t.d.Commit();
    t.d.Recalc();
  };
  format("D6", "0.000");
  t.d.SetPrecisionAsDisplayed(true);
  t.d.Begin("array");
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("C6:D8"), "A1:B3*2"));
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.N("D6") == 0);
  format("D6:D8", "0.00E+00");
  CHECK(t.N("D6") == 0.0000002);
  t.d.RecalcAll();
  CHECK(t.N("D6") == 0.0000002);
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.N("D6") == 0);
}

TEST_CASE("Fuzz found: with precision as displayed, a new format on a spilled value takes it back from the array") {
  // doc_fuzz --xlsx --gaps seed 24006751937: =SEQUENCE(3) in D9, D10:D11 in #,##0.0, (2 shows 0.0, kept as 0), then
  // # ?/?: D10 kept 0 until a calculation from the file spilled 2 again. A format a value was rounded to goes with the
  // array's next result, as a formula's own cell is calculated again under its new format
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "=1+1");
  t.Set("D9", "=SEQUENCE(3)");
  t.d.Recalc();
  t.d.SetPrecisionAsDisplayed(true);
  auto format = [&](const char* range, const char* code) {
    const uint32_t nf = t.d.wb_mut().styles.mut().InternString(code);
    t.d.Begin("format");
    t.d.ModifyStyle(sh, yctest::Doc::Range(range), [nf](model::Style& s) { s.numfmt = nf; });
    t.d.Commit();
    t.d.Recalc();
  };
  format("A1", "#,##0.0,");
  format("D10:D11", "#,##0.0,");
  CHECK(t.N("A1") == 0);
  CHECK(t.N("D10") == 0);
  format("A1", "# ?/?");
  format("D10:D11", "# ?/?");
  const double a1 = t.N("A1"), d10 = t.N("D10"), d11 = t.N("D11");
  t.d.RecalcAll();
  CHECK(t.N("A1") == a1);
  CHECK(t.N("D10") == d10);
  CHECK(t.N("D11") == d11);
  CHECK(d10 == 2);
  CHECK(d11 == 3);
  // Undo of the format: the values under #,##0.0, again
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.N("D10") == 0);
  REQUIRE(t.d.Redo());
  t.d.Recalc();
  CHECK(t.N("D10") == 2);
}

TEST_CASE("Chaos found: a calculation with nothing changed leaves volatile formulas alone, as Excel's") {
  // chaos seed 8248: a million =TEXT(NOW(),"yyyy") down a column, and every command that only read (the status bar's
  // sum, Python's ui.state) calculated them all again: 3 s a request. Excel calculates them after a change, or F9
  yctest::Doc t;
  t.Set("A1", "=RAND()");
  t.d.Recalc();
  (void)t.d.TakeChanges();
  const double first = t.N("A1");
  t.d.Recalc();  // what the engine does after a command that changed nothing
  CHECK(t.N("A1") == first);
  t.Set("B1", "5");  // a change: the volatile formulas are calculated again
  t.d.Recalc();
  const double second = t.N("A1");
  CHECK(second != first);
  (void)t.d.TakeChanges();
  t.d.CalculateNow();  // F9 calculates them whatever changed
  CHECK(t.N("A1") != second);
}

TEST_CASE("doc_fuzz --gaps seed 24006993036: a circular reference on a sheet whose calculation is off stays one when columns move") {
  // inserting a column there dropped the cycle (it is found again only by calculating it, and that sheet isn't), so a
  // later step's Undo calculated a formula reading it as if no cycle were there: 0 became #DIV/0!
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  t.d.SetInput(data, 0, 0, "=TRANSPOSE(A1:B2)");
  t.d.Recalc();
  t.Set("F10", "=SUM(Data!A1:A3)/0");
  t.d.Recalc();
  REQUIRE(t.N("F10") == 0);  // typed while it reads a cycle: 0
  t.d.SetSheetCalculation(data, false);
  t.d.Begin("insert");
  t.d.InsertCols(data, 4, 1);
  t.d.Commit();
  t.d.Recalc();
  CHECK(std::find(t.d.circular_cells.begin(), t.d.circular_cells.end(), yc::engine::Key(data, 0, 0)) != t.d.circular_cells.end());
  t.d.ClearUndo();
  CheckStep(t, [&] { REQUIRE(t.d.MoveCells(sh, Rect{11, 5, 12, 6}, data, 0, 0)); });
  CHECK(t.N("F10") == 0);
}

TEST_CASE("doc_fuzz --xlsx --more seed 24007573843: a range of #REF! parts reads back from an Excel copy") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  // Replace of A1 by b made =SUM(Data!A1:A3) the range from the name b on Data to this sheet's A3
  REQUIRE(t.Set("F4", "=SUM(Data!b:A3)", sh));
  t.d.DeleteSheet(data);
  t.d.Recalc();
  CHECK(t.F("F4", sh) == "=SUM(#REF!:A3)");
  // copied three columns left, A3 is off the sheet
  t.d.Paste(sh, 10, 2, t.d.Copy(sh, yctest::Doc::Range("F4")));
  t.d.Recalc();
  CHECK(t.F("C11", sh) == "=SUM(#REF!:#REF!)");
  model::Workbook wb;
  std::string err;
  REQUIRE(yc::io::ImportXlsxBytes(yc::io::ExportXlsxBytes(t.d.wb()), &wb, &err, nullptr));
  yc::engine::Document back(std::move(wb));
  const uint32_t s = back.wb().sheets[0]->id;
  CHECK(back.GetInputText(s, 3, 5) == "=SUM(#REF!:A3)");
  CHECK(back.GetInputText(s, 10, 2) == "=SUM(#REF!:#REF!)");  // was the text SUM(#REF!#REF!) in the file: #REF!
}

TEST_CASE("doc_fuzz --xlsx --more seed 24012051213: a lookup read by two arrays it reads gives back what Undo should") {
  // B2 =VLOOKUP over A1:C9 reads B7:B8 {=A1:B3*2} and B9:C11 {=A1:B3*2}, each of which reads B2: a cycle settled with the
  // first array only was met again at every round and left B9:C11 from before the edit (a change since taken back)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("B2", "=VLOOKUP(A1,A1:C9,2,FALSE)"));
  REQUIRE(t.d.SetArrayFormula(sh, Rect{8, 1, 10, 2}, "A1:B3*2"));
  REQUIRE(t.d.SetArrayFormula(sh, Rect{6, 1, 7, 1}, "A1:B3*2"));
  t.d.Recalc();
  t.d.ClearUndo();
  CheckStep(t, [&] { t.d.SetInput(sh, 1, 0, "x"); });
}

TEST_CASE("doc_fuzz --wide seed 24015120003: inside borders over D8:XFD1048576 give no row a style of its own") {
  // the bottom lines of D8:XFD1048575 reach the last column: through the rows' styles they made a million of them, and
  // the next format of wide columns gave every cell where they crossed a style of its own (out of memory). Past a few
  // rows the cells take them one by one
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.d.Begin("borders");
  t.d.SetBorders(sh, yc::core::Rect{7, 3, 1048575, 16383}, yc::engine::BorderPreset::InsideH);
  t.d.Commit();
  CHECK(t.d.S(sh)->row_styles->size() <= yc::engine::Document::kFewRowsStyled);
  t.d.Undo();
  CHECK(t.d.S(sh)->row_styles->empty());
}

TEST_CASE("doc_fuzz --more seed 24012051213 (b): a formula set aside by arrays that settle is calculated after them") {
  // B2's VLOOKUP over A1:C9 reads the array {=A1:B3*2} in B7:C8 and B4's spill, both of which read B2: the arrays
  // settle, and B4, set aside while they did, kept the "apple" of the step Undo took back
  yctest::Doc t;
  const uint32_t sh = t.sheet(), data = t.d.AddSheet("Data");
  auto step = [&](auto&& fn) {  // as the fuzzer runs each operation
    t.d.Begin("fuzz");
    fn();
    t.d.Commit();
    t.d.Recalc();
  };
  auto at = [](const char* a1) { return yctest::Doc::P(a1); };
  step([&] { t.d.SetInput(sh, at("A7").row, at("A7").col, "=IF(A1>2,C1,D2)"); });
  step([&] { t.d.SetArrayFormula(data, yctest::Doc::Range("A6:B8"), "A1:B3*2"); });
  step([&] { t.d.SetInput(sh, at("B4").row, at("B4").col, "=TRANSPOSE(A1:B2)"); });
  step([&] { t.d.SetArrayFormula(data, yctest::Doc::Range("A9:B10"), "A1:B3*2"); });
  step([&] { t.d.FillRight(data, yctest::Doc::Range("B2:C4")); });
  step([&] { t.d.SetInput(sh, at("B2").row, at("B2").col, "=VLOOKUP(A1,A1:C9,2,FALSE)"); });
  step([&] { t.d.SetArrayFormula(sh, yctest::Doc::Range("B7:C8"), "A1:B3*2"); });
  const std::string before = Dump(t);
  step([&] { t.d.SetInput(sh, 0, 0, "apple"); });
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.V("B4").IsNumber());
  CHECK(t.N("B4") == 0);
  CHECK(Dump(t) == before);
}

TEST_CASE("doc_fuzz --xlsx seed 24019343067: a formula that closes a cycle through an array reading its own cells shows 0") {
  // A2:B2 {=A1:B3*2} reads its own cells and settles; A1 =IFERROR(1/A2,"x") then makes A1 and A2 read each other: a
  // circular reference, A1 typed shows 0 and the array keeps its 0s (Excel 16, measured 2026-12-09). YCGrid settled
  // the array from A1's "x" (#VALUE!), and Redo, where the array came back first, showed 0
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A2:B2"), "A1:B3*2"));
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("B3"), "A1:B3*2"));
  t.d.Recalc();
  t.d.ClearUndo();
  CheckStep(t, [&] { REQUIRE(t.Set("A1", "=IFERROR(1/A2,\"x\")")); });
  t.d.Recalc();
  CHECK(t.V("A1").IsNumber());
  CHECK(t.N("A1") == 0);
  CHECK(t.N("A2") == 0);
  CHECK(t.N("B2") == 0);
  CHECK(t.N("B3") == 0);
}

TEST_CASE("doc_fuzz --xlsx seed 24019343067 (b): the cycle through an array reading its own cells, without a reader beside it") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A2:B2"), "A1:B3*2"));
  t.d.Recalc();
  t.d.ClearUndo();
  CheckStep(t, [&] { REQUIRE(t.Set("A1", "=IFERROR(1/A2,\"x\")")); });
  t.d.Recalc();
  CHECK(t.V("A1").IsNumber());
  CHECK(t.N("A1") == 0);
  CHECK(t.N("A2") == 0);
  CHECK(t.N("B2") == 0);
}

TEST_CASE("an array of one cell that reads itself through IFERROR is a circular reference; one that reads past it is not") {
  // Excel 16, measured 2026-12-09: A1 {=IFERROR(A1,5)} shows 0, A1:A2 {=IFERROR(A1:A2,5)} 0 and 0; with B1 3, A2:B2 {=IFERROR(A1:B3*2,9)} and A1
  // =IFERROR(1/B2,"x") (B2 is B1*2, which doesn't read A1) A1 is 1/6 and A2 1/3
  {
    yctest::Doc t;
    REQUIRE(t.d.SetArrayFormula(t.sheet(), yctest::Doc::Range("A1"), "IFERROR(A1,5)"));
    t.d.Recalc();
    CHECK(t.V("A1").IsNumber());
    CHECK(t.N("A1") == 0);
  }
  {
    yctest::Doc t;
    REQUIRE(t.d.SetArrayFormula(t.sheet(), yctest::Doc::Range("A1:A2"), "IFERROR(A1:A2,5)"));
    t.d.Recalc();
    CHECK(t.N("A1") == 0);
    CHECK(t.N("A2") == 0);
  }
  {
    yctest::Doc t;
    REQUIRE(t.Set("B1", "3"));
    REQUIRE(t.d.SetArrayFormula(t.sheet(), yctest::Doc::Range("A2:B2"), "IFERROR(A1:B3*2,9)"));
    REQUIRE(t.Set("A1", "=IFERROR(1/B2,\"x\")"));
    t.d.Recalc();
    CHECK(t.N("B2") == 6);
    CHECK(t.N("A1") > 0.1666);
    CHECK(t.N("A1") < 0.1667);
    CHECK(t.N("A2") > 0.3333);
  }
}

TEST_CASE("doc_fuzz --xlsx --more seed 24020010050: two one-cell arrays reading each other's cells settle on open") {
  // Data!B1 and Data!B2 are each {=A1:B3*2} (A1*2, 0); Sheet1!B11 =Data!B2+1 showed 1, and 0 after the Excel copy
  // was opened, the arrays taken for a circular reference
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  REQUIRE(t.d.SetArrayFormula(data, yctest::Doc::Range("B2"), "A1:B3*2"));
  REQUIRE(t.d.SetArrayFormula(data, yctest::Doc::Range("B1"), "A1:B3*2"));
  REQUIRE(t.Set("B11", "=Data!B2+1", sh));
  t.d.Recalc();
  CHECK(t.N("B11", sh) == 1);
  model::Workbook wb;
  std::string err;
  REQUIRE(yc::io::ImportXlsxBytes(yc::io::ExportXlsxBytes(t.d.wb()), &wb, &err, nullptr));
  yc::engine::Document back(std::move(wb));
  const uint32_t s = back.wb().sheets[0]->id;
  CHECK(back.GetValue(s, 10, 1).IsNumber());
  CHECK(back.GetValue(s, 10, 1).number() == 1);
  CHECK(back.circular_cells.empty());
}

TEST_CASE("doc_fuzz --xlsx --more seed 24021513935: a dynamic array that closes a cycle spills zeros in its shape") {
  // B1 =VLOOKUP over A1:C9, A2 {=A1:B3*2}, then C3 =A1:A3*2: a circular reference (C3 reads A2, A2 reads B1, B1 reads C3's
  // spill). Excel 16 spills 0, 0, 0 (measured 2026-12-10); YCGrid stored one 0, and Redo spilled nothing
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A4", "205"));
  REQUIRE(t.Set("B1", "=VLOOKUP(A1,A1:C9,2,FALSE)"));
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("A2"), "A1:B3*2"));
  t.d.Recalc();
  t.d.ClearUndo();
  CheckStep(t, [&] { REQUIRE(t.Set("C3", "=A1:A3*2")); });
  t.d.Recalc();
  CHECK(t.V("C4").IsNumber());
  CHECK(t.V("C5").IsNumber());
  CHECK(t.N("C3") == 0);
}

TEST_CASE("feature walk f6-2: an error in the data is the result of a statistic over it, as Excel 16 (measured 2026-12-10)") {
  // A1:A3 1, #N/A, 4 and B1:B3 2, "x", 5: Excel 16 gives #N/A for each of these; YCGrid skipped the #N/A as a blank
  yctest::Doc t;
  REQUIRE(t.Set("A1", "1"));
  REQUIRE(t.Set("A2", "=NA()"));
  REQUIRE(t.Set("A3", "4"));
  REQUIRE(t.Set("B1", "2"));
  REQUIRE(t.Set("B2", "x"));
  REQUIRE(t.Set("B3", "5"));
  REQUIRE(t.Set("C1", "3"));
  REQUIRE(t.Set("C2", "6"));
  REQUIRE(t.Set("C3", "2"));
  const char* fns[] = {"=PERCENTILE(A1:A3,0.5)",    "=PERCENTILE.INC(A1:A3,0.5)", "=PERCENTILE.EXC(A1:A3,0.5)", "=QUARTILE(A1:A3,1)",
                       "=QUARTILE.INC(A1:A3,1)",    "=QUARTILE.EXC(A1:A3,1)",     "=CORREL(A1:A3,B1:B3)",       "=PEARSON(A1:A3,B1:B3)",
                       "=RSQ(B1:B3,A1:A3)",         "=SLOPE(B1:B3,A1:A3)",        "=INTERCEPT(B1:B3,A1:A3)",    "=COVAR(A1:A3,B1:B3)",
                       "=COVARIANCE.S(A1:A3,B1:B3)", "=STEYX(B1:B3,A1:A3)",       "=FORECAST(2,B1:B3,A1:A3)",   "=FORECAST.LINEAR(2,B1:B3,A1:A3)",
                       "=T.TEST(A1:A3,C1:C3,2,2)",  "=F.TEST(A1:A3,C1:C3)",       "=CORREL(C1:C3,A1:A3)",
                       "=PROB(A1:A3,C1:C3,1,4)"};  // (f6-3: PROB gave #NUM!)
  int row = 11;
  for (const char* f : fns) {
    const std::string at = "E" + std::to_string(row++);
    REQUIRE(t.Set(at.c_str(), f));
  }
  t.d.Recalc();
  for (int r = 11; r < row; ++r) {
    INFO(fns[r - 11]);
    CHECK(t.T(("E" + std::to_string(r)).c_str()) == "#N/A");
  }
  // text, logicals and blanks in the data are still skipped
  REQUIRE(t.Set("F1", "=PERCENTILE(B1:B3,0.5)"));
  REQUIRE(t.Set("F2", "=CORREL(B1:B3,C1:C3)"));
  t.d.Recalc();
  CHECK(t.N("F1") == 3.5);
  CHECK(std::fabs(t.N("F2") + 1) < 1e-12);
}

TEST_CASE("feature walk f6-3: an error in a regression's data or IRR's values is #VALUE!, NPV and MIRR pass it on (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const char* a[] = {"5", "3", "=NA()", "8", "1", "9"};
  const char* e[] = {"-100", "30", "=NA()", "50", "1", "1"};
  for (int i = 0; i < 6; ++i) {
    REQUIRE(t.Set(("A" + std::to_string(i + 2)).c_str(), a[i]));
    REQUIRE(t.Set(("B" + std::to_string(i + 2)).c_str(), std::to_string(i + 1)));
    REQUIRE(t.Set(("C" + std::to_string(i + 2)).c_str(), std::to_string(9 - i)));
    REQUIRE(t.Set(("D" + std::to_string(i + 2)).c_str(), i == 2 ? "=NA()" : std::to_string(i + 1)));
    REQUIRE(t.Set(("E" + std::to_string(i + 2)).c_str(), e[i]));
  }
  REQUIRE(t.Set("F1", "=ERROR.TYPE(INDEX(LINEST(A2:A7,B2:B7),1))"));
  REQUIRE(t.Set("F2", "=ERROR.TYPE(INDEX(LINEST(C2:C7,D2:D7),1))"));
  REQUIRE(t.Set("F3", "=ERROR.TYPE(INDEX(TREND(C2:C7,D2:D7),1))"));
  REQUIRE(t.Set("F4", "=ERROR.TYPE(INDEX(TREND(C2:C7,B2:B7,D2:D7),1))"));
  REQUIRE(t.Set("F5", "=ERROR.TYPE(IRR(E2:E7))"));
  REQUIRE(t.Set("F6", "=ERROR.TYPE(NPV(0.1,E2:E7))"));
  REQUIRE(t.Set("F7", "=ERROR.TYPE(MIRR(E2:E7,0.1,0.1))"));
  REQUIRE(t.Set("F8", "=ERROR.TYPE(INDEX(LOGEST(C2:C7,D2:D7),1))"));
  REQUIRE(t.Set("F9", "=ERROR.TYPE(INDEX(GROWTH(A2:A7,B2:B7),1))"));
  REQUIRE(t.Set("F10", "=ERROR.TYPE(INDEX(LINEST(A2:A7),1))"));
  t.d.Recalc();
  const double want[] = {3, 3, 3, 3, 3, 7, 7, 3, 3, 3};
  for (int i = 0; i < 10; ++i) {
    INFO("F" << (i + 1));
    CHECK(t.N(("F" + std::to_string(i + 1)).c_str()) == want[i]);
  }
}

TEST_CASE("feature walks f6-13, f6-14: AVERAGEIF grows its average range as SUMIF, the *IFS want ranges of one size (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const char* a[] = {"1", "2", "3", "", "5"};
  for (int i = 0; i < 5; ++i) {
    if (*a[i]) REQUIRE(t.Set(("A" + std::to_string(i + 1)).c_str(), a[i]));
    if (*a[i]) REQUIRE(t.Set(("B" + std::to_string(i + 1)).c_str(), std::to_string((i + 1) * 10)));
  }
  REQUIRE(t.Set("D1", "=AVERAGEIF(A1:A5,\">1\",B1)"));
  REQUIRE(t.Set("D2", "=AVERAGEIF(A1:A5,\">1\",B2)"));
  REQUIRE(t.Set("D3", "=AVERAGEIF(A1:A5,\">1\",B1:B2)"));
  REQUIRE(t.Set("D4", "=MAXIFS(B1:B5,A1:A4,\">0\")"));
  REQUIRE(t.Set("D5", "=MINIFS(B1:B5,A1:A4,\">0\")"));
  REQUIRE(t.Set("D6", "=AVERAGEIFS(B1:B5,A1:A4,\">0\")"));
  REQUIRE(t.Set("D7", "=MAXIFS(B1:B5,A1:E1,\">0\")"));
  REQUIRE(t.Set("D8", "=MAXIFS(B1:B5,A1:A5,\">0\")"));
  t.d.Recalc();
  CHECK(std::fabs(t.N("D1") - 100.0 / 3) < 1e-9);
  CHECK(t.N("D2") == 30);
  CHECK(std::fabs(t.N("D3") - 100.0 / 3) < 1e-9);
  CHECK(t.T("D4") == "#VALUE!");
  CHECK(t.T("D5") == "#VALUE!");
  CHECK(t.T("D6") == "#VALUE!");
  CHECK(t.T("D7") == "#VALUE!");
  CHECK(t.N("D8") == 50);
}

TEST_CASE("feature walk f6-11: SWITCH stops at a case value that is an error and spills over an array of case values (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  REQUIRE(t.Set("A1", "5"));
  REQUIRE(t.Set("A2", "=1/0"));
  REQUIRE(t.Set("A3", "3"));
  REQUIRE(t.Set("C1", "=SWITCH(A1,A2,\"x\",5,\"y\")"));
  REQUIRE(t.Set("C2", "=SWITCH(1,NA(),\"a\",1,\"b\")"));
  REQUIRE(t.Set("C3", "=SWITCH(A1,A2,\"x\")"));
  REQUIRE(t.Set("C4", "=SWITCH(1,1,\"a\",NA(),\"b\")"));  // a match before the error: the error doesn't matter
  REQUIRE(t.Set("E1", "=SWITCH(\"a\",{\"b\",\"a\"},1,0)"));
  REQUIRE(t.Set("E3", "=SWITCH(A1,A2:A3,\"x\",\"d\")"));
  t.d.Recalc();
  CHECK(t.T("C1") == "#DIV/0!");
  CHECK(t.T("C2") == "#N/A");
  CHECK(t.T("C3") == "#DIV/0!");
  CHECK(t.T("C4") == "a");
  CHECK(t.N("E1") == 0);
  CHECK(t.N("F1") == 1);
  CHECK(t.T("E3") == "#DIV/0!");
  CHECK(t.T("E4") == "d");
}

TEST_CASE("feature walk f6-18: an array function given one error value is that error, a reference to an error cell is stacked (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  REQUIRE(t.Set("A1", "a"));
  REQUIRE(t.Set("A2", "b"));
  REQUIRE(t.Set("A3", "c"));
  REQUIRE(t.Set("B1", "1"));
  REQUIRE(t.Set("B2", "=1/0"));
  REQUIRE(t.Set("B3", "3"));
  REQUIRE(t.Set("D1", "=VSTACK(A1:A3,NA())"));
  REQUIRE(t.Set("F1", "=HSTACK(A1:A3,NA())"));
  REQUIRE(t.Set("H1", "=HSTACK(A1:A3,XLOOKUP(\"q\",A1:A3,B1:B3))"));
  REQUIRE(t.Set("J1", "=HSTACK(A1:A3,FILTER(B1:B3,B1:B3>100,\"\"))"));
  REQUIRE(t.Set("L1", "=EXPAND(NA(),2,2)"));
  REQUIRE(t.Set("N1", "=WRAPROWS(VSTACK(1,NA(),3),2)"));
  REQUIRE(t.Set("P1", "=HSTACK(A1:A3,B2)"));
  t.d.Recalc();
  CHECK(t.T("D1") == "#N/A");
  CHECK(t.V("D2").IsEmpty());
  CHECK(t.T("F1") == "#N/A");
  CHECK(t.V("G1").IsEmpty());
  CHECK(t.T("H1") == "#N/A");
  CHECK(t.T("J1") == "#DIV/0!");
  CHECK(t.T("L1") == "#N/A");
  CHECK(t.V("M1").IsEmpty());
  CHECK(t.T("N1") == "#N/A");
  CHECK(t.V("O1").IsEmpty());
  CHECK(t.T("P1") == "a");
  CHECK(t.T("Q1") == "#DIV/0!");
}

TEST_CASE("feature walk f6-8: HYPGEOM.DIST of a count the draw can't hold is 0 or 1, not #NUM! (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  REQUIRE(t.Set("A1", "=HYPGEOM.DIST(11,10,20,50,TRUE)"));
  REQUIRE(t.Set("A2", "=HYPGEOM.DIST(11,10,20,50,FALSE)"));
  REQUIRE(t.Set("A3", "=HYPGEOMDIST(11,10,20,50)"));
  REQUIRE(t.Set("A4", "=HYPGEOM.DIST(5,10,3,50,TRUE)"));
  REQUIRE(t.Set("A5", "=HYPGEOM.DIST(2,45,20,50,TRUE)"));
  REQUIRE(t.Set("A6", "=HYPGEOM.DIST(-1,10,20,50,TRUE)"));
  REQUIRE(t.Set("A7", "=HYPGEOM.DIST(3,10,20,50,TRUE)"));
  t.d.Recalc();
  CHECK(t.N("A1") == 1);
  CHECK(t.N("A2") == 0);
  CHECK(t.N("A3") == 0);
  CHECK(t.N("A4") == 1);
  CHECK(t.N("A5") == 0);
  CHECK(t.T("A6") == "#NUM!");
  CHECK(t.N("A7") > 0.1);
  CHECK(t.N("A7") < 0.5);
}

TEST_CASE("feature walk f6-9: XLOOKUP over one cell returns the whole one-dimensional return array (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const char* rows[3][3] = {{"1", "10", "x"}, {"2", "20", "y"}, {"3", "30", "z"}};
  for (int r = 0; r < 3; ++r) {
    for (int c = 0; c < 3; ++c) REQUIRE(t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), rows[r][c]));
  }
  REQUIRE(t.Set("E1", "=XLOOKUP(\"x\",C1,A1:A3)"));
  REQUIRE(t.Set("F1", "=XLOOKUP(1,A1,B1:B3)"));
  REQUIRE(t.Set("G1", "=XLOOKUP(1,A1,{5,6})"));
  REQUIRE(t.Set("G5", "=XLOOKUP(\"x\",C1,A1:B3)"));
  REQUIRE(t.Set("G6", "=XLOOKUP(\"q\",C1,A1:A3,\"none\")"));
  REQUIRE(t.Set("G7", "=COUNTIF(XLOOKUP(\"x\",C1,A1:A3),\">1\")"));
  t.d.Recalc();
  CHECK(t.N("E1") == 1);
  CHECK(t.N("E2") == 2);
  CHECK(t.N("E3") == 3);
  CHECK(t.N("F3") == 30);
  CHECK(t.N("G1") == 5);
  CHECK(t.N("H1") == 6);
  CHECK(t.T("G5") == "#VALUE!");
  CHECK(t.T("G6") == "none");
  CHECK(t.N("G7") == 2);
}

TEST_CASE("feature walk f6-16: statistics whose spread overflows are errors, not 0; a median of two huge values is that value (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  REQUIRE(t.Set("A1", "1E+300"));
  REQUIRE(t.Set("A2", "2"));
  REQUIRE(t.Set("A3", "3"));
  REQUIRE(t.Set("A4", "9E+307"));  // (typed 1E+308 is text, past Excel's numbers; two 9E+307 overflow their sum)
  REQUIRE(t.Set("B4", "9E+307"));
  REQUIRE(t.Set("C1", "=CORREL({1,2,1E+300},{1,2,3})"));
  REQUIRE(t.Set("C2", "=SKEW(A1:A3)"));
  REQUIRE(t.Set("C3", "=KURT(A1:A3,1,2)"));
  REQUIRE(t.Set("C4", "=MEDIAN(A4:B4)"));
  REQUIRE(t.Set("C5", "=MEDIAN(1,3)"));
  t.d.Recalc();
  CHECK(t.T("C1") == "#NUM!");
  CHECK(t.T("C2") == "#DIV/0!");
  CHECK(t.T("C3") == "#DIV/0!");
  CHECK(t.N("C4") == 9e307);
  CHECK(t.N("C5") == 2);
}

TEST_CASE("feature walk f6-15: MAP pairs its arrays by position, #N/A where one has no element, a constant beside them is #VALUE! (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  int v = 1;
  for (const char* r : {"1", "2", "3"}) {
    for (const char* c : {"A", "B", "C"}) REQUIRE(t.Set((std::string(c) + r).c_str(), std::to_string(v++)));
  }
  REQUIRE(t.Set("E1", "=MAP(A1:A3,B1,LAMBDA(a,b,a+b))"));
  REQUIRE(t.Set("G1", "=MAP(A1:A3,5,LAMBDA(a,b,a+b))"));
  REQUIRE(t.Set("E5", "=MAP(A1:A3,B1:B2,LAMBDA(a,b,a+b))"));
  REQUIRE(t.Set("G5", "=MAP(A1:B1,A1:A2,LAMBDA(a,b,a+b))"));
  REQUIRE(t.Set("E9", "=MAP(A1:A3,B1:C1,LAMBDA(a,b,IFERROR(a+b,\"x\")))"));
  REQUIRE(t.Set("I1", "=MAP(A1:C1,LAMBDA(a,a*2))"));
  REQUIRE(t.Set("I5", "=SCAN(0,A1:C3,LAMBDA(a,v,{1,2}))"));
  REQUIRE(t.Set("I9", "=MAKEARRAY(2.7,1,LAMBDA(r,c,r))"));
  REQUIRE(t.Set("I12", "=MAKEARRAY(2,1,LAMBDA(r,c,r))"));
  t.d.Recalc();
  CHECK(t.T("I5") == "#CALC!");
  CHECK(t.V("J5").IsEmpty());
  CHECK(t.T("I9") == "#VALUE!");
  CHECK(t.N("I13") == 2);
  CHECK(t.N("E1") == 3);
  CHECK(t.T("E2") == "#N/A");
  CHECK(t.T("E3") == "#N/A");
  CHECK(t.T("G1") == "#VALUE!");
  CHECK(t.N("E5") == 3);
  CHECK(t.N("E6") == 9);
  CHECK(t.T("E7") == "#N/A");
  CHECK(t.N("G5") == 2);
  CHECK(t.T("H5") == "#N/A");
  CHECK(t.T("G6") == "#N/A");
  CHECK(t.T("H6") == "#N/A");
  CHECK(t.N("E9") == 3);
  CHECK(t.T("F9") == "#N/A");  // not called: no "x"
  CHECK(t.N("K1") == 6);
}

TEST_CASE("a cell reference called as a function is #REF!, a name past the sheet #NAME? (key_diff seed 10801)") {
  // Excel 16, measured through Range.Formula 2026-12-15: =ROW3() and =A1() are #REF! (a cell called as a LAMBDA is),
  // =B2(1) too, =XFE1() past the last column and =FOO() #NAME?, =LOG10(100) 2; the text stays as typed
  yctest::Doc t;
  REQUIRE(t.Set("C3", "=ROW3()"));
  CHECK(t.T("C3") == "#REF!");
  CHECK(t.F("C3") == "=ROW3()");
  REQUIRE(t.Set("C4", "=A1()"));
  CHECK(t.T("C4") == "#REF!");
  REQUIRE(t.Set("C5", "=B2(1)"));
  CHECK(t.T("C5") == "#REF!");
  REQUIRE(t.Set("C6", "=XFE1()"));
  CHECK(t.T("C6") == "#NAME?");
  REQUIRE(t.Set("C7", "=LOG10(100)"));
  CHECK(t.T("C7") == "2");
  REQUIRE(t.Set("C8", "=FOO()"));
  CHECK(t.T("C8") == "#NAME?");
}

TEST_CASE("doc_fuzz rounds 2402217 to 2402331: a dynamic array read back by a cell it reads is one circular reference, and Undo keeps its spill") {
  // Excel 16, measured 2026-12-15: =TRANSPOSE(A1:B2) in D1 with =IF(A1>2,C1,D2) or =D2+1 in A2 is a circular reference
  // at D1 in any order (CircularReference); YCGrid finds it only when A2 came first, reads the values one by one, and
  // Undo of a step that calculates everything (precision as displayed, a sheet moved, copied or deleted) leaves the
  // array without its spill (fixed 2026-12-16: a dynamic array settles all at once, and spills as the cells show)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto step = [&](auto&& fn) {
    t.d.Begin("s");
    fn();
    t.d.Commit();
    t.d.Recalc();
    t.d.TakeChanges();
  };
  step([&] { t.d.SetInput(sh, 0, 3, "=TRANSPOSE(A1:B2)"); });  // D1
  step([&] { t.d.SetInput(sh, 1, 0, "=IF(A1>2,C1,D2)"); });    // A2
  const std::string e1 = t.T("E1");
  step([&] { t.d.SetPrecisionAsDisplayed(true); });
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.T("E1") == e1);
}


TEST_CASE("A dynamic array read back by a cell it reads is circular in either order of entry, as Excel 16 shows it") {
  // Excel 16, measured 2026-12-15 (B1 5, B2 7): =TRANSPOSE(A1:B2) in D1, then =D2+1 in A2: A2 shows 0 (entered, it
  // closes the cycle), the array 0, 0, 5, 7; the other way round A2 keeps 1 and the array, entered last, spills 0, 1,
  // 5, 7 as the cells show. Both are a circular reference at D1
  for (int order = 0; order < 2; ++order) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("B1", "5");
    t.Set("B2", "7");
    auto step = [&](uint32_t r, uint32_t c, const char* f) {
      t.d.Begin("s");
      t.d.SetInput(sh, r, c, f);
      t.d.Commit();
      t.d.Recalc();
      t.d.TakeChanges();
    };
    if (order == 0) {
      step(0, 3, "=TRANSPOSE(A1:B2)");
      step(1, 0, "=D2+1");
    } else {
      step(1, 0, "=D2+1");
      step(0, 3, "=TRANSPOSE(A1:B2)");
    }
    CHECK_FALSE(t.d.circular_cells.empty());
    CHECK(t.T("A2") == (order == 0 ? "0" : "1"));
    CHECK(t.T("D1") == "0");
    CHECK(t.T("E1") == (order == 0 ? "0" : "1"));
    CHECK(t.T("D2") == "5");
    CHECK(t.T("E2") == "7");
  }
}

TEST_CASE("doc_fuzz seed 24024800198: a row's format pushed past the last row by inserted rows goes") {
  // a double bottom border over the whole sheet gives the last row a format of its own; two rows inserted pushed it
  // past the sheet, the used range ran past the last row and a save and an open grew the sheet to two million rows.
  // Excel drops the formats inserted rows push off the sheet
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("D10", "x"));
  t.d.Begin("b");
  t.d.SetBorders(sh, Rect{0, 0, yc::core::kDefaultRows - 1, yc::core::kMaxCols - 1}, yc::engine::BorderPreset::DoubleBottom);
  t.d.Commit();
  REQUIRE_FALSE(t.d.S(sh)->row_styles->empty());
  t.d.Begin("i");
  t.d.InsertRows(sh, 1, 2);
  t.d.Commit();
  const auto* s = t.d.S(sh);
  CHECK(s->row_limit == yc::core::kDefaultRows);
  CHECK((s->row_styles->empty() || s->row_styles->rbegin()->first < s->row_limit));
  CHECK((!s->has_used || s->used.r1 < s->row_limit));
  CHECK(t.V("D12").str() == "x");
  const yc::model::Workbook copy = t.d.wb();
  yc::io::LoadResult lr = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(copy, yc::io::SaveOptions{}));
  REQUIRE(lr.ok);
  CHECK(lr.wb.sheets[0]->row_limit == yc::core::kDefaultRows);
}

TEST_CASE("doc_fuzz seed 24027332673: a number in parentheses before #REF! reads back as the formula written") {
  // the writer puts the left side of 21:#REF! in parentheses (a bare text before a reference with !), and the parser
  // took them for the formula's: one text, two formulas, until a save and an open made them one
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "=(21):#REF!*2"));
  REQUIRE(t.Set("A2", "=21:#REF!*2"));
  CHECK(t.F("A1") == "=(21):#REF!*2");
  CHECK(t.F("A2") == "=(21):#REF!*2");
  CHECK(t.d.S(sh)->GetFormula(0, 0) == t.d.S(sh)->GetFormula(1, 0));
}

TEST_CASE("doc_fuzz seed 24033372099: what reads an array's other cells waits with it, and a cycle through them is found in every order") {
  // Excel 16 (measured 2026-12-18): {=A1:B3*2} in B1:C3, A2 =B3*2, then A3 =IFERROR(1/A2,"x") is a circular reference
  // and shows 0 in A2, A3 and B3. With =SUM(A1:C5) in A9, A2 was calculated in the pass that met A3 and the cycle was
  // never found: A2 #VALUE!, A3 "x", and a copy opened again showed 0
  for (int extra = 0; extra < 4; ++extra) {
    INFO(extra);
    yctest::Doc t;
    REQUIRE(t.d.SetArrayFormula(t.sheet(), yctest::Doc::Range("B1:C3"), "A1:B3*2"));
    t.d.Recalc();
    REQUIRE(t.Set("A2", "=B3*2"));
    if (extra & 1) REQUIRE(t.Set("A9", "=SUM(A1:C5)"));
    if (extra & 2) REQUIRE(t.Set("B12", "=C1#"));
    REQUIRE(t.Set("A3", "=IFERROR(1/A2,\"x\")"));
    CHECK_FALSE(t.d.circular_cells.empty());
    CHECK(t.T("A2") == "0");
    CHECK(t.T("A3") == "0");
    CHECK(t.T("B3") == "0");
  }
}

TEST_CASE("key case 8286: a cell read through an array that waits is no cycle when no value reads itself") {
  // Excel 16 (key_diff fixture 8286): {=A1:A4*2} in D1:D4, A1 =SUM(B3:D5) reads D3:D4, which read A3:A4 only; then
  // A2 =A$1 makes the array and A1 wait together, and every value settles: A2 40, D2 80, no circular reference
  yctest::Doc t;
  for (const char* c : {"A1", "A2", "A3", "A4", "B1", "B3", "B4"}) REQUIRE(t.Set(c, "7"));
  REQUIRE(t.d.SetArrayFormula(t.sheet(), yctest::Doc::Range("D1:D4"), "A1:A4*2"));
  t.d.Recalc();
  REQUIRE(t.Set("A1", "=SUM(B3:D5)"));
  CHECK(t.T("A1") == "42");
  CHECK(t.T("D1") == "84");
  REQUIRE(t.Set("A2", "=A$1"));
  CHECK(t.d.circular_cells.empty());
  CHECK(t.T("A2") == "42");
  CHECK(t.T("D2") == "84");
  CHECK(t.T("A1") == "42");
}

TEST_CASE("doc_fuzz --xlsx --more seed 24037013292: formulas read from a file keep the values a circular reference leaves them") {
  // {=A4:B5*2} reading a cycle's reader, copied there by AutoFill, showed 2 in D14; saved as .xlsx and opened it showed 0,
  // every formula read being taken as one just typed, and an array's values dropped. Excel keeps the file's values
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "=B1+1"));
  REQUIRE(t.Set("B1", "=A1+1"));
  REQUIRE(t.Set("C1", "=A1*2"));
  std::string err;
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("D1:E1"), "A1:B1*2", &err));
  t.d.Recalc();
  REQUIRE_FALSE(t.d.circular_cells.empty());
  model::Workbook wb = t.d.wb();
  model::Sheet* ms = wb.MutSheetById(sh);
  ms->SetValue(0, 2, yc::core::Value::Number(9));  // the values the workbook showed when it was saved
  ms->SetValue(0, 3, yc::core::Value::Number(4));
  ms->SetValue(0, 4, yc::core::Value::Number(6));
  model::Workbook back;
  REQUIRE(yc::io::ImportXlsxBytes(yc::io::ExportXlsxBytes(wb), &back, &err, nullptr));
  const model::Sheet& s = *back.sheets[0];
  CHECK(s.GetValue(0, 2).AsDouble() == 9);
  CHECK(s.GetValue(0, 3).AsDouble() == 4);
  CHECK(s.GetValue(0, 4).AsDouble() == 6);
}

TEST_CASE("doc_fuzz --gaps seed 118: a column inserted inside a table keeps no end of its own for the table's filter") {
  // a column inserted inside a plain filter list keeps the list at its own end (key_diff seed 17101); the same was kept
  // for a table's buttons, which follow the table, and an Undo of a later step (borders over the header) made them again
  // from the table without it
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.AddSheet("Data");
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("F1:G3"), "A1:B3*2"));
  t.d.Recalc();
  t.d.ClearUndo();
  CheckStep(t, [&] { t.d.AddTable(sh, yctest::Doc::Range("D10:E13"), true, "TableStyleMedium2"); });
  CheckStep(t, [&] { t.d.InsertCols(sh, 4, 1); });
  CHECK_FALSE(t.d.wb().SheetById(sh)->autofilter->fixed_end);
  CheckStep(t, [&] { t.d.SetBorders(sh, yctest::Doc::Range("F8:F10"), yc::engine::BorderPreset::None, model::LineStyle::Thin); });
}

TEST_CASE("doc_fuzz --more seed 24039611362: Undo of a cut out of a filter's list keeps the end the list kept") {
  // a column inserted inside a filter's list keeps the list at its own end until a person writes in its rows (key_diff
  // seed 17101); Undo marked the cells it put back as written, and took that end away
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t data = t.d.AddSheet("Data");
  t.d.SetAutoFilter(data, yctest::Doc::Range("A5:B8"));
  REQUIRE(t.d.SetInput(data, 1, 1, "TRUE"));
  t.d.Recalc();
  t.d.ClearUndo();
  CheckStep(t, [&] { t.d.InsertCols(data, 1, 1); });
  const bool kept = t.d.wb().SheetById(data)->autofilter->fixed_end;
  CheckStep(t, [&] { REQUIRE(t.d.MoveCells(data, yctest::Doc::Range("A5"), sh, 0, 0)); });
  CheckStep(t, [&] { REQUIRE(t.d.SetInput(data, 9, 3, "5")); });
  INFO(kept);
}

TEST_CASE("key_diff seed 17401: only the values of an array that read a circular reference wait with it") {
  // Excel 16 (measured by keys 2026-12-21): {=A1:A4*2} in D1:D4 over 1..7 in A1:A4, then =TEXT(A1,"0") in A1 (a cycle of
  // its own: 0) and =SUM(B3:D5) in A2: A2 is 38 (B3:B4 and D3:D4 read no cycle) and D2, which reads A2, is 76; D1 keeps 2
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const auto& [a, v] : std::vector<std::pair<const char*, const char*>>{{"A1", "1"}, {"B1", "2"}, {"A2", "3"}, {"B2", "4"}, {"A3", "5"}, {"B3", "6"}, {"A4", "7"}, {"B4", "8"}})
    REQUIRE(t.Set(a, v));
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("D1:D4"), "A1:A4*2"));
  t.d.Recalc();
  REQUIRE(t.Set("A1", "=TEXT(A1,\"0\")"));
  CHECK(t.T("A1") == "0");
  CHECK(t.N("D1") == 2);
  REQUIRE(t.Set("A2", "=SUM(B3:D5)"));
  CHECK(t.N("A2") == 38);
  CHECK(t.N("D2") == 76);
  CHECK(t.N("D1") == 2);
  CHECK(t.N("D3") == 10);
  // and 2 typed in B4 calculates A2 (32) and D2 (64): A2 reads no value that waits for the cycle (measured 2026-12-21)
  REQUIRE(t.Set("B4", "2"));
  CHECK(t.N("A2") == 32);
  CHECK(t.N("D2") == 64);
  CHECK(t.N("D1") == 2);
}

TEST_CASE("key fixture 10650: a value that reads an array's value kept for a circular reference keeps its own") {
  // Excel 16 (measured by keys): {=A1:A4*2} in D1:D4 over 1..8 in A1:B4, =SUM(B3:D5) in A2 (38, D2 76), then =$A$3 in A3
  // (a cycle of its own: D3 keeps 10) and 2 in B4: A2 reads D3, waits for that cycle and keeps 38, D2 keeps 76
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const auto& [a, v] : std::vector<std::pair<const char*, const char*>>{{"A1", "1"}, {"B1", "2"}, {"A2", "3"}, {"B2", "4"}, {"A3", "5"}, {"B3", "6"}, {"A4", "7"}, {"B4", "8"}})
    REQUIRE(t.Set(a, v));
  REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("D1:D4"), "A1:A4*2"));
  t.d.Recalc();
  REQUIRE(t.Set("A1", "=B3"));
  REQUIRE(t.Set("A2", "=SUM(B3:D5)"));
  CHECK(t.N("A2") == 38);
  CHECK(t.N("D2") == 76);
  REQUIRE(t.Set("A3", "=$A$3"));
  CHECK(t.N("A3") == 0);
  CHECK(t.N("D3") == 10);
  REQUIRE(t.Set("B4", "2"));
  CHECK(t.N("A2") == 38);
  CHECK(t.N("D2") == 76);
  CHECK(t.N("D3") == 10);
  CHECK(t.N("D4") == 14);
}

TEST_CASE("doc_fuzz --wide seed 992000070: a sort in a table as large as the sheet sorts its rows") {
  // the key's column was copied down to the used range only, and its blank rows below were read past its end
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const auto& [a, v] : std::vector<std::pair<const char*, const char*>>{{"A1", "h"}, {"A2", "3"}, {"A3", "1"}, {"A4", "2"}, {"B4", "x"}}) REQUIRE(t.Set(a, v));
  REQUIRE(t.d.AddTable(sh, Rect{0, 0, t.d.S(sh)->row_limit - 1, yc::core::kMaxCols - 1}, true, "", nullptr));
  t.d.Sort(sh, yctest::Doc::Range("A3:B4"), {yc::engine::SortKey{0, false}}, false);
  CHECK(t.N("A2") == 1);
  CHECK(t.N("A3") == 2);
  CHECK(t.T("B3") == "x");
  CHECK(t.N("A4") == 3);
}
