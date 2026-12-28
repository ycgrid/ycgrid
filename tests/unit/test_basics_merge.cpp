// SPDX-License-Identifier: Apache-2.0
// Basic operations measured in Excel 16 (tests/data/excel_basics_measured.json and probes of the same Excel): what
// merging does with the values and formats of its cells, and typed month / year input (1/0 is January 2000).
#include <catch2/catch_test_macros.hpp>

#include "formula/numfmt.h"
#include "io/content_dump.h"
#include "test_helpers.h"

#include <algorithm>
#include <cmath>
#include <set>
#include <string>
#include <tuple>
#include <vector>

using yc::core::Rect;
namespace model = yc::model;
namespace formula = yc::formula;

namespace {
Rect R(const char* a1) {
  Rect r;
  yc::core::ParseRectA1(a1, &r);
  return r;
}
const model::Style& StyleAt(yctest::Doc& t, const char* a1) {
  const auto p = yctest::Doc::P(a1);
  return t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(p.row, p.col));
}
std::string Fmt(yctest::Doc& t, const char* a1) { return t.d.wb().styles->NumberFormat(StyleAt(t, a1)); }
void SetFmt(yctest::Doc& t, const char* range, const char* code) {
  const uint32_t nf = t.d.wb_mut().styles.mut().InternString(code);
  t.d.ModifyStyle(t.sheet(), R(range), [nf](model::Style& s) { s.numfmt = nf; });
}
// the "merge" layout of scripts/excel_basics_cases.py
void MergeLayout(yctest::Doc& t) {
  t.Set("A1", "x");
  t.Set("B1", "5");
  SetFmt(t, "B1", "0.00");
  t.Set("C1", "z");
  t.Set("B2", "y");
  t.Set("C2", "7");
  SetFmt(t, "C2", "0%");
  t.Set("A3", "=B1*2");
  t.Set("D1", "=B1");
  t.Set("D2", "=SUM(A1:C2)");
}
}  // namespace

TEST_CASE("Basics merge: every cell of the merge takes the upper-left cell's formats (Excel 16, measured)") {
  yctest::Doc t;
  MergeLayout(t);
  REQUIRE(Fmt(t, "B1") == "0.00");
  REQUIRE(t.d.Merge(t.sheet(), R("A1:B2")));
  t.d.Recalc();
  CHECK(t.V("A1").str() == "x");
  CHECK(t.V("B1").IsEmpty());
  CHECK(t.V("B2").IsEmpty());
  for (const char* a : {"A1", "B1", "A2", "B2"}) CHECK(Fmt(t, a) == "General");
  CHECK(Fmt(t, "C2") == "0%");   // outside the merge
  CHECK(Fmt(t, "D1") == "0.00");  // =B1 took B1's format when it was entered
  CHECK(t.N("D2") == 7);
  // the formats stay after an UnMerge, a Clear and in a copy (merge_unmerge_A1B2, merge_clear_A1B2)
  t.d.Unmerge(t.sheet(), R("A1"));
  CHECK(Fmt(t, "B1") == "General");
}

TEST_CASE("Basics merge: the formats come with the font, the fill and the alignment, not only the number format") {
  yctest::Doc t;
  t.Set("A1", "x");
  t.Set("B1", "5");
  t.d.ModifyStyle(t.sheet(), R("A1"), [](model::Style& s) {
    s.bold = true;
    s.fill_color = 0xFFFFFF00;
  });
  t.d.ModifyStyle(t.sheet(), R("B1"), [](model::Style& s) {
    s.italic = true;
    s.fill_color = 0xFFFF0000;
    s.halign = model::HAlign::Right;
  });
  t.d.ModifyStyle(t.sheet(), R("B2"), [](model::Style& s) { s.wrap = true; });
  REQUIRE(t.d.Merge(t.sheet(), R("A1:B2")));
  for (const char* a : {"A1", "B1", "A2", "B2"}) {
    INFO(a);
    const model::Style& st = StyleAt(t, a);
    CHECK(st.bold);
    CHECK_FALSE(st.italic);
    CHECK(st.fill_color == 0xFFFFFF00u);
    CHECK(st.halign == model::HAlign::General);
    CHECK_FALSE(st.wrap);
  }
}

TEST_CASE("Basics merge: an empty upper-left cell takes the first value, with that cell's formats") {
  yctest::Doc t;
  MergeLayout(t);
  // merge_A2C2: A2 is empty, B2 and C2 hold y and 7: Excel keeps y (the first in reading order) in A2
  REQUIRE(t.d.Merge(t.sheet(), R("A2:C2")));
  t.d.Recalc();
  REQUIRE(t.V("A2").IsString());
  CHECK(t.V("A2").str() == "y");
  CHECK(t.V("B2").IsEmpty());
  CHECK(t.V("C2").IsEmpty());
  for (const char* a : {"A2", "B2", "C2"}) CHECK(Fmt(t, a) == "General");
  CHECK(t.N("D2") == 5);

  // the value cell's formats go to every cell (A5 was 0% and bold; B5 holds 3 in 0.00, italic)
  t.Set("B5", "3");
  SetFmt(t, "A5", "0%");
  SetFmt(t, "B5", "0.00");
  t.d.ModifyStyle(t.sheet(), R("A5"), [](model::Style& s) { s.bold = true; });
  t.d.ModifyStyle(t.sheet(), R("B5"), [](model::Style& s) { s.italic = true; });
  t.Set("C5", "z");
  REQUIRE(t.d.Merge(t.sheet(), R("A5:C5")));
  CHECK(t.N("A5") == 3);
  CHECK(t.V("C5").IsEmpty());
  for (const char* a : {"A5", "B5", "C5"}) {
    INFO(a);
    CHECK(Fmt(t, a) == "0.00");
    CHECK(StyleAt(t, a).italic);
    CHECK_FALSE(StyleAt(t, a).bold);
  }

  // a formula is the first value even in a later row, before a value further on (A7:B9: B8 then A9)
  t.Set("B8", "=1+2");
  t.Set("A9", "q");
  REQUIRE(t.d.Merge(t.sheet(), R("A7:B9")));
  t.d.Recalc();
  CHECK(t.F("A7") == "=1+2");
  CHECK(t.N("A7") == 3);
  CHECK(t.V("B8").IsEmpty());
  CHECK(t.V("A9").IsEmpty());
}

TEST_CASE("Basics merge: Merge Across does the same row by row") {
  yctest::Doc t;
  MergeLayout(t);
  // merge_A1C2_across: row 1 keeps x, row 2 keeps B2's y in A2; each row takes its value cell's formats
  REQUIRE(t.d.Merge(t.sheet(), R("A1:C2"), true));
  t.d.Recalc();
  CHECK(t.V("A1").str() == "x");
  CHECK(t.V("A2").str() == "y");
  for (const char* a : {"B1", "C1", "B2", "C2"}) CHECK(t.V(a).IsEmpty());
  for (const char* a : {"A1", "B1", "C1", "A2", "B2", "C2"}) CHECK(Fmt(t, a) == "General");
  CHECK(t.N("D2") == 0);

  t.Set("A11", "1");
  SetFmt(t, "A11", "0.00");
  t.Set("B11", "b");
  SetFmt(t, "A12", "0%");
  t.Set("B12", "2");
  SetFmt(t, "B12", "#,##0");
  REQUIRE(t.d.Merge(t.sheet(), R("A11:C13"), true));
  CHECK(Fmt(t, "C11") == "0.00");
  CHECK(t.N("A12") == 2);
  CHECK(Fmt(t, "A12") == "#,##0");
  CHECK(Fmt(t, "C12") == "#,##0");
  CHECK(Fmt(t, "B13") == "General");
}

TEST_CASE("Basics merge: a merged area read from a file keeps its cells as saved") {
  yctest::Doc t;
  t.Set("B1", "kept");
  SetFmt(t, "B1", "0.00");
  t.d.AddMergedArea(t.sheet(), R("A1:B1"));
  REQUIRE(t.d.S(t.sheet())->MergeAt(0, 1));
  CHECK(t.V("A1").IsEmpty());
  CHECK(t.V("B1").str() == "kept");
  CHECK(Fmt(t, "B1") == "0.00");
}

namespace {
// the edges of a cell that have a line, in the order L T R B, D (diagonal down) and U (diagonal up)
std::string Lines(yctest::Doc& t, const char* a1) {
  const model::Style& st = StyleAt(t, a1);
  std::string out;
  for (int e = 0; e < model::kEdgeCount; ++e) {
    if (st.border[e].style != model::LineStyle::None) out += "LTRBDU"[e];
  }
  return out;
}
void Line(yctest::Doc& t, const char* a1, int edge, model::LineStyle ls = model::LineStyle::Thin, uint32_t color = 0) {
  t.d.ModifyStyle(t.sheet(), R(a1), [&](model::Style& s) { s.border[edge] = model::BorderSide{ls, color}; });
}
void AllBorders(yctest::Doc& t, const char* range, model::LineStyle ls = model::LineStyle::Thin, uint32_t color = 0) {
  t.d.SetBorders(t.sheet(), R(range), yc::engine::BorderPreset::All, ls, color);
}
}  // namespace

// Borders under a merge, measured in Excel 16 (Range.Merge / Merge(True) / MergeCells = True, then each cell's
// Borders(edge) and again after UnMerge): a side of the area keeps its line only when every cell along it shows the
// same one, the edges inside are cleared, and the diagonals stay only when every cell has the same pair.
TEST_CASE("Basics merge: All Borders then Merge leaves the outline, and UnMerge keeps it (Excel 16, measured)") {
  for (const char* value_at : {"B2", "C3", ""}) {  // the value cell doesn't matter
    INFO(value_at);
    yctest::Doc t;
    if (*value_at) t.Set(value_at, "v");
    AllBorders(t, "B2:C3");
    REQUIRE(t.d.Merge(t.sheet(), R("B2:C3")));
    CHECK(Lines(t, "B2") == "LT");
    CHECK(Lines(t, "C2") == "TR");
    CHECK(Lines(t, "B3") == "LB");
    CHECK(Lines(t, "C3") == "RB");
    t.d.Unmerge(t.sheet(), R("B2"));
    CHECK(Lines(t, "B2") == "LT");
    CHECK(Lines(t, "C3") == "RB");
  }
  // 3x3 in medium red: the outline keeps its weight and color, the middle cell has none
  yctest::Doc t;
  t.Set("C3", "v");
  AllBorders(t, "B2:D4", model::LineStyle::Medium, 0xFFFF0000);
  REQUIRE(t.d.Merge(t.sheet(), R("B2:D4")));
  CHECK(Lines(t, "C3").empty());
  CHECK(Lines(t, "C2") == "T");
  CHECK(Lines(t, "D3") == "R");
  CHECK(Lines(t, "D4") == "RB");
  CHECK(StyleAt(t, "D4").border[model::kBottom] == model::BorderSide{model::LineStyle::Medium, 0xFFFF0000});
}

TEST_CASE("Basics merge: the value cell's right and bottom lines go to every cell when it has none on its left or top (Excel 16, measured 2026-12-06)") {
  // measured by the ribbon's Merge Cells and Range.Merge alike (data_diff seed 913 and 35 layouts)
  struct Case {
    const char* edges;  // A1's lines before A1:C3 is merged
    const char* each;   // every cell's after
  };
  for (const Case& c : {Case{"R", "R"}, Case{"B", "B"}, Case{"RB", "RB"}, Case{"L", ""}, Case{"T", ""}, Case{"LR", ""}, Case{"TB", ""}}) {
    INFO(c.edges);
    yctest::Doc t;
    t.Set("A1", "v");
    for (const char* e = c.edges; *e; ++e) Line(t, "A1", *e == 'L' ? model::kLeft : *e == 'T' ? model::kTop : *e == 'R' ? model::kRight : model::kBottom);
    REQUIRE(t.d.Merge(t.sheet(), R("A1:C3")));
    for (const char* a : {"A1", "B2", "C3", "C1", "A3"}) CHECK(Lines(t, a) == c.each);
  }
  // another cell's lines go, whatever they are: B1's bottom beside A1's right leaves the right lines only
  yctest::Doc t;
  t.Set("A1", "v");
  Line(t, "A1", model::kRight);
  Line(t, "B1", model::kBottom);
  REQUIRE(t.d.Merge(t.sheet(), R("A1:C3")));
  CHECK(Lines(t, "B1") == "R");
  CHECK(Lines(t, "C3") == "R");
  // a line on the outline doesn't spread: A1's bottom over A1:D1, A1's right over A1:A6; nor one whose side of the
  // outline differs: A1's right over A1:D6 beside D1's own right line
  for (const auto& [edge, area, other] : {std::tuple{model::kBottom, "A1:D1", ""}, std::tuple{model::kRight, "A1:A6", ""},
                                         std::tuple{model::kRight, "A1:D6", "D1"}}) {
    yctest::Doc u;
    u.Set("A1", "v");
    Line(u, "A1", edge);
    if (*other) Line(u, other, edge);
    REQUIRE(u.d.Merge(u.sheet(), R(area)));
    INFO(area << " " << other);
    CHECK(Lines(u, "A1").empty());
    CHECK(Lines(u, "A2").empty());
  }
  // nor while any line shows on the outline, another cell's own or a facing one outside (measured 2026-12-06,
  // data_diff case 1312: B2's thick left line beside A1:A2 kept A1's double bottom from spreading)
  struct Other {
    int edge;           // A1's line
    const char* cell;   // another line
    int other;
    const char* area;
  };
  for (const Other& o : {Other{model::kBottom, "B2", model::kLeft, "A1:A2"}, Other{model::kBottom, "A3", model::kTop, "A1:A2"},
                         Other{model::kBottom, "A2", model::kRight, "A1:A2"}, Other{model::kBottom, "A2", model::kLeft, "A1:A2"},
                         Other{model::kBottom, "C2", model::kLeft, "A1:B2"}, Other{model::kBottom, "B1", model::kTop, "A1:B2"},
                         Other{model::kRight, "B3", model::kTop, "A1:B2"}, Other{model::kRight, "B2", model::kBottom, "A1:B2"},
                         Other{model::kRight, "A2", model::kBottom, "A1:B2"}}) {
    yctest::Doc u;
    u.Set("A1", "v");
    Line(u, "A1", o.edge);
    Line(u, o.cell, o.other);
    REQUIRE(u.d.Merge(u.sheet(), R(o.area)));
    INFO(o.area << " " << o.cell);
    CHECK(Lines(u, "A1").empty());
    CHECK(Lines(u, "A2").empty());
  }
  // a line between the merged cells is no line on the outline: B2's left inside A1:B3 leaves A1's bottom spreading
  yctest::Doc v;
  v.Set("A1", "v");
  Line(v, "A1", model::kBottom);
  Line(v, "B2", model::kLeft);
  REQUIRE(v.d.Merge(v.sheet(), R("A1:B3")));
  for (const char* a : {"A1", "B2", "A3", "B3"}) CHECK(Lines(v, a) == "B");
}

TEST_CASE("Basics merge: a side whose cells differ loses its line (Excel 16, measured)") {
  yctest::Doc t;
  // a box around the upper-left cell only: every side is partly drawn, so nothing is left
  t.Set("B2", "v");
  for (int e : {model::kLeft, model::kTop, model::kRight, model::kBottom}) Line(t, "B2", e);
  REQUIRE(t.d.Merge(t.sheet(), R("B2:C3")));
  for (const char* a : {"B2", "C2", "B3", "C3"}) CHECK(Lines(t, a).empty());
  // the right and bottom edges of the second cell of B5:C5: the right side is all of it and stays, the bottom isn't
  t.Set("B5", "q");
  Line(t, "C5", model::kRight);
  Line(t, "C5", model::kBottom);
  REQUIRE(t.d.Merge(t.sheet(), R("B5:C5")));
  CHECK(Lines(t, "B5").empty());
  CHECK(Lines(t, "C5") == "R");
  // the same style in another color or weight differs too
  Line(t, "B7", model::kTop, model::LineStyle::Thin, 0xFFFF0000);
  Line(t, "C7", model::kTop, model::LineStyle::Thin, 0xFF0000FF);
  Line(t, "B7", model::kLeft, model::LineStyle::Medium);
  Line(t, "B8", model::kLeft, model::LineStyle::Medium);
  Line(t, "C7", model::kRight, model::LineStyle::Medium);
  Line(t, "C8", model::kRight, model::LineStyle::Thin);
  REQUIRE(t.d.Merge(t.sheet(), R("B7:C8")));
  CHECK(Lines(t, "B7") == "L");
  CHECK(Lines(t, "C7").empty());
  CHECK(Lines(t, "B8") == "L");
  CHECK(Lines(t, "C8").empty());
  // the first cell's right and bottom lines, without one on its left or top, go to every cell (Excel 16, measured
  // 2026-12-06 with and without a value: this layout was written down as "edges between the merged cells go")
  Line(t, "B10", model::kRight);
  Line(t, "B10", model::kBottom);
  Line(t, "C10", model::kBottom);
  Line(t, "B11", model::kRight);
  REQUIRE(t.d.Merge(t.sheet(), R("B10:C11")));
  for (const char* a : {"B10", "C10", "B11", "C11"}) CHECK(Lines(t, a) == "RB");
  // 1x3: top on all three stays, the bottom of the middle one goes, the two ends stay
  Line(t, "B13", model::kTop);
  Line(t, "C13", model::kTop);
  Line(t, "D13", model::kTop);
  Line(t, "C13", model::kBottom);
  Line(t, "B13", model::kLeft);
  Line(t, "D13", model::kRight);
  REQUIRE(t.d.Merge(t.sheet(), R("B13:D13")));
  CHECK(Lines(t, "B13") == "LT");
  CHECK(Lines(t, "C13") == "T");
  CHECK(Lines(t, "D13") == "TR");
}

TEST_CASE("Basics merge: the facing edge of the cell outside counts, and the cells outside keep theirs") {
  yctest::Doc t;
  // B2's own top and C1's bottom: the top is drawn all along, so B2 keeps it (Excel 16, measured)
  t.Set("B2", "v");
  Line(t, "B2", model::kTop);
  Line(t, "C1", model::kBottom);
  REQUIRE(t.d.Merge(t.sheet(), R("B2:C2")));
  CHECK(Lines(t, "B2") == "T");
  CHECK(Lines(t, "C1") == "B");
  // A5's right edge faces half of the left side: the side loses its line, A5 keeps its own
  Line(t, "A5", model::kRight);
  Line(t, "B5", model::kTop);
  REQUIRE(t.d.Merge(t.sheet(), R("B5:C6")));
  CHECK(Lines(t, "A5") == "R");
  CHECK(Lines(t, "B5").empty());
  CHECK(Lines(t, "B6").empty());
}

TEST_CASE("Basics merge: diagonals stay only when every cell has the same pair (Excel 16, measured)") {
  yctest::Doc t;
  for (const char* a : {"B2", "C2", "B3", "C3"}) {
    Line(t, a, model::kDiagDown);
    Line(t, a, model::kDiagUp);
  }
  REQUIRE(t.d.Merge(t.sheet(), R("B2:C3")));
  for (const char* a : {"B2", "C2", "B3", "C3"}) CHECK(Lines(t, a) == "DU");
  // the upper-left cell's alone goes
  Line(t, "B5", model::kDiagDown);
  REQUIRE(t.d.Merge(t.sheet(), R("B5:C6")));
  CHECK(Lines(t, "B5").empty());
  // up on both, down on one: both go
  Line(t, "B8", model::kDiagUp);
  Line(t, "C8", model::kDiagUp);
  Line(t, "C8", model::kDiagDown);
  REQUIRE(t.d.Merge(t.sheet(), R("B8:C8")));
  CHECK(Lines(t, "B8").empty());
  CHECK(Lines(t, "C8").empty());
  // down on both in two colors: goes
  Line(t, "B10", model::kDiagDown);
  Line(t, "C10", model::kDiagDown, model::LineStyle::Thin, 0xFFFF0000);
  REQUIRE(t.d.Merge(t.sheet(), R("B10:C10")));
  CHECK(Lines(t, "B10").empty());
  CHECK(Lines(t, "C10").empty());
}

TEST_CASE("Basics merge: Merge Across and MergeCells = True follow the same rule (Excel 16, measured)") {
  yctest::Doc t;
  // across: each row is a merged area of its own, with its own outline
  t.Set("B2", "v");
  AllBorders(t, "B2:D3");
  REQUIRE(t.d.Merge(t.sheet(), R("B2:D3"), true));
  CHECK(Lines(t, "B2") == "LTB");
  CHECK(Lines(t, "C2") == "TB");
  CHECK(Lines(t, "D3") == "TRB");
  Line(t, "B5", model::kTop);
  Line(t, "C5", model::kTop);
  Line(t, "D5", model::kTop);
  Line(t, "B6", model::kBottom);
  REQUIRE(t.d.Merge(t.sheet(), R("B5:D6"), true));
  CHECK(Lines(t, "C5") == "T");
  CHECK(Lines(t, "B6").empty());
  // MergeCells = True: the outline of All Borders stays; a box around the upper-left cell goes
  t.Set("B8", "v");
  AllBorders(t, "B8:C9");
  REQUIRE(t.d.Merge(t.sheet(), R("B8:C9"), false, false, true));
  CHECK(Lines(t, "B8") == "LT");
  CHECK(Lines(t, "C8") == "TR");
  CHECK(Lines(t, "C9") == "RB");
  t.Set("B11", "v");
  for (int e : {model::kLeft, model::kTop, model::kRight, model::kBottom}) Line(t, "B11", e);
  t.d.ModifyStyle(t.sheet(), R("B11"), [](model::Style& s) { s.bold = true; });
  REQUIRE(t.d.Merge(t.sheet(), R("B11:C12"), false, false, true));
  CHECK(Lines(t, "B11").empty());
  CHECK(StyleAt(t, "B11").bold);  // the upper-left cell keeps its other formats
  CHECK(Lines(t, "C12").empty());
}

TEST_CASE("Many areas merged or unmerged at once are the areas merged one by one") {
  // MergeAreas / UnmergeAreas: one pass where the areas lie apart and no merged cell meets them, else area by area
  uint64_t seed = 2024;
  const auto next = [&](uint32_t n) {
    seed = seed * 6364136223846793005ull + 1442695040888963407ull;
    return static_cast<uint32_t>((seed >> 33) % n);
  };
  for (int round = 0; round < 48; ++round) {
    const bool across = round % 3 == 1, center = round % 3 == 2, property = round % 4 == 3;
    const bool apart = round % 6 != 5;          // each area under the one before: they go together
    const bool merged_before = round % 8 == 7;  // a merged cell under one of them: one by one
    std::vector<Rect> areas;
    uint32_t r = 2;
    const uint32_t count = 24 + next(20);
    for (uint32_t k = 0; k < count; ++k) {
      const uint32_t h = 1 + next(3), c0 = next(4), w = 1 + next(4);
      areas.push_back(Rect{r, c0, r + h - 1, c0 + w});
      r += h + next(3);
    }
    if (!apart) std::swap(areas[3], areas[9]);
    const uint32_t last = r + 4;
    const auto make = [&](yctest::Doc& t) {
      const uint32_t sh = t.sheet();
      for (uint32_t rr = 0; rr <= last; ++rr) {
        for (uint32_t cc = 0; cc < 9; ++cc) {
          if ((rr * 7 + cc * 3) % 4 == 0) continue;  // blanks among them: a merge keeps the first cell that holds a value
          t.d.SetValue(sh, rr, cc, yc::core::Value::Number(rr * 10 + cc), yc::engine::kSrcUser);
        }
      }
      model::CfRule cf;
      cf.type = model::CfType::Expression;
      cf.ranges = {Rect{1, 0, last, 8}};
      cf.formula1 = "$A2>5";
      t.d.SetCondFormats(sh, {cf});
      model::DvRule dv;
      dv.type = model::DvType::WholeNumber;
      dv.formula1 = "0";
      dv.formula2 = "100000";
      t.d.SetValidation(sh, Rect{1, 1, last, 6}, dv);
      for (uint32_t rr = 2; rr <= last; rr += 3) t.d.SetNote(sh, rr, (rr / 3) % 9, "me", "note");
      for (uint32_t rr = 3; rr <= last; rr += 4) {
        model::Hyperlink link;
        link.address = "https://example.com/";
        t.d.SetHyperlink(sh, rr, (rr / 4) % 9, link);
      }
      SetFmt(t, "C1:E400", "0.00");
      if (merged_before) t.d.Merge(sh, Rect{areas[5].r0, areas[5].c0, areas[5].r0, areas[5].c0 + 1});
      t.d.Recalc();
    };
    // what the sheet holds: its cells and merged areas as the file keeps them, and the cells of each rule, note and link
    // (the rules' ranges are cut around the merged cells in other pieces, of the same cells)
    const auto state = [](const yctest::Doc& t) {
      std::string out = yc::io::ContentDump(t.d.wb());
      const size_t at = out.find("chunk SHET");
      REQUIRE(at != std::string::npos);
      out.erase(at, out.find('\n', at) - at);
      const auto* s = t.d.S(t.sheet());
      const auto cells = [](const std::vector<Rect>& ranges) {
        std::set<std::pair<uint32_t, uint32_t>> in;
        for (const Rect& x : ranges) {
          for (uint32_t rr = x.r0; rr <= x.r1; ++rr) {
            for (uint32_t cc = x.c0; cc <= x.c1; ++cc) in.insert({rr, cc});
          }
        }
        std::string text;
        for (const auto& [rr, cc] : in) text += std::to_string(rr) + "," + std::to_string(cc) + ";";
        return text;
      };
      for (const auto& rule : *s->cond_formats) out += "\ncf " + rule.formula1 + " " + cells(rule.ranges);
      for (const auto& rule : *s->validations) out += "\ndv " + rule.formula1 + " " + cells(rule.ranges);
      std::set<uint64_t> notes, links;
      for (const auto& kv : *s->notes) notes.insert(kv.first);
      for (const auto& kv : *s->links) links.insert(kv.first);
      out += "\nnotes";
      for (const uint64_t k : notes) out += " " + std::to_string(k);
      out += "\nlinks";
      for (const uint64_t k : links) out += " " + std::to_string(k);
      return out;
    };
    yctest::Doc one, all;
    make(one);
    make(all);
    const std::string before = yc::io::ContentDump(all.d.wb());
    one.d.Begin("merge");
    bool one_ok = true;
    for (const Rect& a : areas) one_ok = one.d.Merge(one.sheet(), a, across, center, property) && one_ok;
    one.d.Commit();
    all.d.Begin("merge");
    const bool all_ok = all.d.MergeAreas(all.sheet(), areas, across, center, property);
    all.d.Commit();
    INFO("round " << round << " of " << areas.size() << " areas");
    CHECK(all_ok == one_ok);
    CHECK(!all.d.S(all.sheet())->merges->empty());
    CHECK(state(all) == state(one));

    // unmerged: some of the areas, and one that only meets a merged cell
    std::vector<Rect> some;
    for (size_t i = 0; i < areas.size(); ++i) {
      if (i % 5 != 2) some.push_back(i % 7 == 3 ? Rect::Cell(areas[i].r0, areas[i].c0 + 1) : areas[i]);
    }
    one.d.Begin("unmerge");
    for (const Rect& a : some) one.d.Unmerge(one.sheet(), a);
    one.d.Commit();
    all.d.Begin("unmerge");
    all.d.UnmergeAreas(all.sheet(), some);
    all.d.Commit();
    CHECK(state(all) == state(one));
    REQUIRE(all.d.Undo());
    REQUIRE(all.d.Undo());
    CHECK(yc::io::ContentDump(all.d.wb()) == before);
  }
}

TEST_CASE("A fill over many runs a filter shows takes the merged cells under them as a fill of one run does") {
  // ClearMergesUnderRuns: each run's paste looked through every merged cell of the sheet for those under it
  struct Case {
    uint32_t rows;
    bool brings;  // the filled row holds a merged cell, which every row filled gets
    int dir;      // 0 down, 1 right
    bool locked;  // a protected sheet whose cells are unlocked but for one: its row is refused and keeps its own
  };
  for (const Case& k : {Case{240, true, 0, false}, Case{3000, false, 0, false}, Case{240, true, 1, false}, Case{3000, false, 1, false},
                        Case{240, true, 0, true}, Case{3000, false, 0, true}}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet(), n = k.rows;
    const auto shown_row = [](uint32_t r) { return r % 3 != 0; };  // rows 1, 2 shown, 3 hidden, ...
    for (uint32_t r = 1; r <= n; ++r) {
      t.d.SetValue(sh, r, 0, yc::core::Value::String(shown_row(r) ? "Buy" : "Sell"), yc::engine::kSrcUser);
      for (uint32_t c = 1; c <= 5; ++c) t.d.SetValue(sh, r, c, yc::core::Value::Number(r * 10 + c), yc::engine::kSrcUser);
    }
    for (uint32_t c = 0; c <= 5; ++c) t.d.SetValue(sh, 0, c, yc::core::Value::String("h" + std::to_string(c)), yc::engine::kSrcUser);
    if (k.brings && k.dir == 0) REQUIRE(t.d.Merge(sh, Rect{1, 2, 1, 3}));  // C2:D2, in the row filled down
    for (uint32_t r = 3; r <= n; r += 3) t.d.Merge(sh, Rect{r, 2, r, 3});  // in every hidden row: they stay
    for (uint32_t r = 7; r <= n; r += 12) t.d.Merge(sh, Rect{r, 3, r, 4});       // D:E of some shown rows: they go
    for (uint32_t r = 11; r + 1 <= n; r += 24) t.d.Merge(sh, Rect{r, 5, r + 1, 5});  // F11:F12, shown and hidden: it goes
    for (uint32_t r = 4; r <= n; r += 30) t.d.Merge(sh, Rect{r, 8, r, 9});       // beside the fill: they stay
    const uint32_t locked_row = 10;  // shown (10 % 3 == 1), a run with row 11
    if (k.locked) {
      t.d.ModifyStyle(sh, Rect{0, 0, n, 9}, [](model::Style& s) { s.locked = false; });
      t.d.ModifyStyle(sh, Rect{locked_row, 4, locked_row, 4}, [](model::Style& s) { s.locked = true; });
      t.d.Merge(sh, Rect{locked_row, 2, locked_row, 3});  // a merged cell of the refused run
    }
    REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, n, 5}));
    model::FilterColumn fc;
    fc.kind = 1;
    fc.values = {"Buy"};
    fc.blanks = false;
    t.d.SetFilterColumn(sh, fc);
    REQUIRE(t.d.S(sh)->rows->IsHidden(3));
    REQUIRE(!t.d.S(sh)->rows->IsHidden(1));
    if (k.locked) REQUIRE(t.d.ProtectSheet(sh, model::SheetProtection{}, ""));
    t.d.Recalc();

    const Rect a{1, 1, n, 5};  // B2:F<n+1>
    // the runs filled and what each takes: down, the first shown row is the source and isn't one of them
    std::vector<Rect> dest;
    for (uint32_t r = 1; r <= n;) {
      if (!shown_row(r)) {
        ++r;
        continue;
      }
      uint32_t e = r;
      while (e + 1 <= n && shown_row(e + 1)) ++e;
      Rect run{r, a.c0, e, a.c1};
      if (k.dir == 0 && run.r0 == 1) ++run.r0;
      if (k.dir == 1) ++run.c0;
      if (k.locked && run.r0 <= locked_row && locked_row <= run.r1) {  // (a fill down pastes a row at a time)
        for (uint32_t x = run.r0; x <= run.r1; ++x) {
          if (x != locked_row) dest.push_back(Rect{x, run.c0, x, run.c1});
        }
      } else if (run.r0 <= run.r1) {
        dest.push_back(run);
      }
      r = e + 1;
    }
    REQUIRE(dest.size() > 16);
    std::vector<Rect> want;
    for (const Rect& m : *t.d.S(sh)->merges) {
      if (std::none_of(dest.begin(), dest.end(), [&](const Rect& x) { return x.Intersects(m); })) want.push_back(m);
    }
    if (k.brings && k.dir == 0) {
      for (const Rect& x : dest) {
        for (uint32_t r = x.r0; r <= x.r1; ++r) want.push_back(Rect{r, 2, r, 3});
      }
    }
    const auto sorted = [](std::vector<Rect> v) {
      std::sort(v.begin(), v.end(), [](const Rect& x, const Rect& y) { return std::tie(x.r0, x.c0, x.r1, x.c1) < std::tie(y.r0, y.c0, y.r1, y.c1); });
      return v;
    };
    const std::string before = yc::io::ContentDump(t.d.wb());
    t.d.Begin("fill");
    if (k.dir == 1) REQUIRE(t.d.FillRightShown(sh, a));
    else REQUIRE(t.d.FillDownShown(sh, a));
    t.d.Commit();
    t.d.Recalc();
    INFO("rows " << n << " brings " << k.brings << " dir " << k.dir << " locked " << k.locked);
    const std::vector<Rect> got = sorted(*t.d.S(sh)->merges);
    CHECK(got.size() == want.size());
    CHECK(got == sorted(want));
    // the values: a shown row filled down holds the first shown row's (column B), a row filled right its own column
    // B's (column C); a hidden row and the refused row hold their own
    for (uint32_t r = 2; r <= std::min<uint32_t>(n, 60); ++r) {
      const bool filled = std::any_of(dest.begin(), dest.end(), [&](const Rect& x) { return x.r0 <= r && r <= x.r1; });
      INFO("row " << r);
      if (k.dir == 0) CHECK(t.d.GetValue(sh, r, 1).AsDouble() == (filled ? 11 : r * 10 + 1));
      else CHECK(t.d.GetValue(sh, r, 2).AsDouble() == (filled ? r * 10 + 1 : r * 10 + 2));
    }
    REQUIRE(t.d.Undo());
    CHECK(yc::io::ContentDump(t.d.wb()) == before);
  }
}

TEST_CASE("Basics input: a number that can't be a day of the month makes a month and year (Excel 16, measured)") {
  struct Case {
    const char* text;
    double serial;
  };
  // typed in Excel 16: Value2 and NumberFormat mmm-yy (Jan-00, Dec-99, Feb-30, Jan-32, Apr-31, Dec-24)
  const Case dates[] = {{"1/0", 36526},    {"1/00", 36526},     {"01/0", 36526}, {"1-0", 36526},  {"12/99", 36495},
                        {"12-99", 36495},  {"12/0", 36861},     {"2/30", 10990}, {"2/31", 11355}, {"1/32", 11689},
                        {"1-32", 11689},   {"4/31", 11414},     {"1/50", 18264}, {"6/45", 16589}, {"12/2024", 45627},
                        {"2/1929", 10625}, {"1/1900", 1},       {"1/9999", 2958101}};
  for (const Case& c : dates) {
    INFO(c.text);
    const formula::InputParse p = formula::ParseInput(c.text);
    REQUIRE(p.value.IsNumber());
    CHECK(p.value.AsDouble() == c.serial);
    CHECK(p.format == "mmm-yy");
  }
  // with a time: the date and time (Excel's code is the region's short date with h:mm)
  const formula::InputParse t = formula::ParseInput("1/0 9:30");
  REQUIRE(t.value.IsNumber());
  CHECK(std::abs(t.value.AsDouble() - (36526 + 9.5 / 24)) < 1e-9);
  // text in Excel: no such month, a three- or five-digit year, a year before 1900, three parts with a zero
  for (const char* text : {"13/5", "0/5", "0/0", "13/2024", "1/100", "1/032", "1/1000", "1/1899", "1/10000", "1/0/0",
                           "31/12", "32/1", "2024/1", "2024/13"}) {
    INFO(text);
    CHECK(formula::ParseInput(text).value.IsString());
  }
  // a day of the month stays month / day of this year
  const formula::InputParse md = formula::ParseInput("1/29");
  REQUIRE(md.value.IsNumber());
  CHECK(md.format != "mmm-yy");
  // typed into a cell: shown as Excel's Jan-00
  yctest::Doc d;
  d.Set("A1", "1/0");
  CHECK(d.N("A1") == 36526);
  CHECK(Fmt(d, "A1") == "mmm-yy");
  CHECK(d.T("A1") == "Jan-00");
}
