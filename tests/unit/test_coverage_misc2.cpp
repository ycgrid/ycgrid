// SPDX-License-Identifier: Apache-2.0
// Coverage of smaller corners: Go To Special's notes, last cell, conditional formats and validation, and row
// differences of text and logicals (engine/navigate.cpp); the workbook's default table style as the store keeps it
// (model/table_style.cpp); decimals converted from doubles and compared past the mantissa (core/decimal.cpp).
#include <catch2/catch_approx.hpp>
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include <algorithm>
#include <functional>
#include <map>
#include <memory>
#include <string>
#include <string_view>
#include <vector>

#include "core/decimal.h"
#include "engine/chart_layout.h"
#include "engine/navigate.h"
#include "io/ycg.h"
#include "model/table_style.h"

using yc::core::Rect;
using yc::engine::Special;

TEST_CASE("Go To Special coverage: notes, the last cell, rules and validation, differences of text and logicals") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "x");
  t.Set("B1", "x");
  t.Set("C1", "y");
  t.Set("A2", "TRUE");
  t.Set("B2", "TRUE");
  t.Set("C2", "FALSE");
  t.Set("A3", "x");
  t.Set("B3", "TRUE");
  t.Set("E9", "1");
  t.d.SetNote(sh, 1, 1, "me", "inside");
  t.d.SetNote(sh, 7, 7, "me", "outside");
  yc::model::CfRule cf;
  cf.ranges = {Rect{0, 0, 9, 1}};
  cf.formula1 = "0";
  t.d.AddCondFormat(sh, cf);
  yc::model::DvRule dv;
  dv.type = yc::model::DvType::WholeNumber;
  dv.formula1 = "1";
  t.d.SetValidation(sh, Rect{2, 2, 3, 3}, dv);
  const auto& s = *t.d.S(sh);
  const Rect within{0, 0, 4, 3};
  CHECK(yc::engine::SpecialCells(s, within, Special::Comments) == std::vector<Rect>{Rect::Cell(1, 1)});
  // (the used range's corner, the note in H8 too: UsedRange counts notes, measured)
  CHECK(yc::engine::SpecialCells(s, within, Special::LastCell) == std::vector<Rect>{Rect::Cell(8, 7)});
  CHECK(yc::engine::SpecialCells(s, within, Special::AllFormatConditions) == std::vector<Rect>{Rect{0, 0, 4, 1}});  // clipped
  CHECK(yc::engine::SpecialCells(s, within, Special::AllValidation) == std::vector<Rect>{Rect{2, 2, 3, 3}});
  // each row against column A: text and logicals compare by their values, a text against a logical differs
  const auto diff = yc::engine::DifferenceCells(s, Rect{0, 0, 2, 2}, 0, 0, true);
  std::vector<Rect> want = {Rect::Cell(0, 2), Rect::Cell(1, 2), Rect::Cell(2, 1), Rect::Cell(2, 2)};  // C3 is empty
  std::vector<yc::core::CellPos> got;
  for (const auto& r : diff) {
    for (uint32_t rr = r.r0; rr <= r.r1; ++rr) {
      for (uint32_t cc = r.c0; cc <= r.c1; ++cc) got.push_back({rr, cc});
    }
  }
  CHECK(got.size() == 4);
  for (const auto& w : want) CHECK(std::find(got.begin(), got.end(), yc::core::CellPos{w.r0, w.c0}) != got.end());
  yctest::Doc empty;
  CHECK(yc::engine::SpecialCells(*empty.d.S(empty.sheet()), within, Special::LastCell) == std::vector<Rect>{Rect::Cell(0, 0)});  // A1, as Excel's
}

TEST_CASE("Table styles coverage: the default style as the store keeps it, in every msgpack string form") {
  using yc::model::DefaultTableStyle;
  const std::string key = yc::model::kDefaultTableStyleKey;
  CHECK(DefaultTableStyle({}) == "TableStyleMedium2");
  CHECK(DefaultTableStyle({{key, ""}}) == "TableStyleMedium2");
  CHECK(DefaultTableStyle({{key, yc::model::EncodeStoreString("TableStyleLight9")}}) == "TableStyleLight9");
  CHECK(DefaultTableStyle({{key, std::string(1, static_cast<char>(0xA0 | 6)) + "Mine 1"}}) == "Mine 1");  // fixstr
  const std::string long_name(40, 'n');
  CHECK(DefaultTableStyle({{key, std::string(1, static_cast<char>(0xD9)) + std::string(1, 40) + long_name}}) == long_name);  // str8
  CHECK(DefaultTableStyle({{key, std::string("\xDA\x00\x03", 3) + "abc"}}) == "abc");  // str16
  CHECK(DefaultTableStyle({{key, std::string("\x01x", 2)}}) == "TableStyleMedium2");  // not a string
  CHECK(DefaultTableStyle({{key, std::string("\xDB\x00", 2)}}) == "TableStyleMedium2");  // cut short
  CHECK(DefaultTableStyle({{key, std::string(1, static_cast<char>(0xA0))}}) == "TableStyleMedium2");  // an empty name
  const std::string enc = yc::model::EncodeStoreString("ab");
  CHECK(enc == std::string("\xDB\x00\x00\x00\x02" "ab", 7));
}

TEST_CASE("Decimals coverage: from doubles, and compared when one scale can't hold the other") {
  using namespace yc::core;
  Dec d;
  REQUIRE(DecFromDouble(0.125, 2, &d));  // exact in binary: rounds half away from zero
  CHECK(DecToString(d) == "0.13");
  CHECK(DecToDouble(d) == 0.13);
  REQUIRE(DecFromDouble(-0.5, 0, &d));
  CHECK(DecToString(d) == "-1");  // half away from zero
  CHECK_FALSE(DecFromDouble(1e40, 2, &d));
  Dec big, tiny;
  REQUIRE(DecParse("1000000000000000000000", &big));
  REQUIRE(DecParse("0.0000000000000000000000000001", &tiny));
  CHECK(DecCompare(big, tiny) == 1);  // 10^21 at scale 28 overflows: compared as doubles
  CHECK(DecCompare(tiny, big) == -1);
  Dec neg;
  REQUIRE(DecParse("-1000000000000000000000", &neg));
  CHECK(DecCompare(neg, tiny) == -1);
}

TEST_CASE("Go To Special: a cell found inside a merged cell brings all of it, as Excel's") {
  // Excel 16 (measured 2026-11-29): A1:E6 holding a list, B3:C4 merged (B3 keeps 20): the blanks of A1:E6 and of
  // B2:C3 are $B$3:$C$4, the constants of B2:C3 $B$2:$C$4
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 6; ++r) {
    for (int c = 0; c < 5; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), std::to_string(r * 10 + c));
  }
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("B3:C4")));
  const yc::model::Sheet& s = *t.d.S(sh);
  CHECK(yc::engine::SpecialCells(s, yctest::Doc::Range("A1:E6"), Special::Blanks) == std::vector<Rect>{yctest::Doc::Range("B3:C4")});
  CHECK(yc::engine::SpecialCells(s, yctest::Doc::Range("B2:C3"), Special::Blanks) == std::vector<Rect>{yctest::Doc::Range("B3:C4")});
  CHECK(yc::engine::SpecialCells(s, yctest::Doc::Range("B2:C3"), Special::Constants, 23) == std::vector<Rect>{yctest::Doc::Range("B2:C4")});
}

TEST_CASE("Go To Special's blanks stop at the cells the sheet uses now, not at where cells once were") {
  // macro_diff seed 516: after Fill Right over column D the sheet's grow-only estimate of its used range reached the
  // last row, and the blanks of D:D were D6:D1000004 (cut at a million cells) where Excel 16 gives the list's own
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("B1", "2");
  t.Set("A3", "3");
  t.Set("B3", "4");
  t.Set("B900000", "x");
  t.d.ClearContents(sh, yctest::Doc::Range("B900000"));
  const yc::model::Sheet& s = *t.d.S(sh);
  CHECK(yc::engine::SpecialCells(s, Rect{0, 1, s.row_limit - 1, 1}, Special::Blanks) == std::vector<Rect>{yctest::Doc::Range("B2")});
  CHECK(yc::engine::SpecialCells(s, yctest::Doc::Range("A1:B3"), Special::Blanks) == std::vector<Rect>{yctest::Doc::Range("A2:B2")});
}

TEST_CASE("Go To Special: a merged cell beside the runs is an area of its own (Excel 16, macro_diff seed 402)") {
  // the list A1:D6, =B2*2 in E2:E6, D1:E5 merged: the constants are $A$1:$C$3,$D$1:$E$5,$A$4:$B$4,$A$5:$C$5,$A$6:$D$6;
  // joined into the rows, they overlapped once selected and Selection.Insert refused them
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[6][4] = {{"h1", "h2", "h3", "h4"}, {"b", "3", "1.5", "x"}, {"a", "1", "2.5", ""}, {"c", "2", "", "y"}, {"a", "5", "4.5", "z"}, {"d", "4", "5.5", "x"}};
  for (int r = 0; r < 6; ++r) {
    for (int c = 0; c < 4; ++c) {
      if (*rows[r][c]) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), rows[r][c]);
    }
    if (r) t.Set(("E" + std::to_string(r + 1)).c_str(), "=B" + std::to_string(r + 1) + "*2");
  }
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("D1:E5")));
  const yc::model::Sheet& s = *t.d.S(sh);
  const std::vector<Rect> want{yctest::Doc::Range("A1:C3"), yctest::Doc::Range("D1:E5"), yctest::Doc::Range("A4:B4"), yctest::Doc::Range("A5:C5"),
                               yctest::Doc::Range("A6:D6")};
  CHECK(yc::engine::SpecialCells(s, yctest::Doc::Range("A1:E6"), Special::Constants, 23) == want);
}

TEST_CASE("Merged whole columns aren't used, and Go To Special's blanks list a merged cell found inside it last") {
  // macro_diff seed 536, Excel 16 measured 2026-12-08 over the list A1:D6 with =B2*2 in E2:E6: A:B merged leaves UsedRange
  // A1:E6 and the blanks are E1,D3,C4,A:B; A1:B20 merged makes it A1:E20 and the blanks E1,D3,C4,C7:E20,A1:B20. The
  // merged columns took the used range to the last row, and the blanks were cut at a million cells
  for (const char* merged : {"A:B", "A1:B20"}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* rows[6][4] = {{"h1", "h2", "h3", "h4"}, {"b", "3", "1.5", "x"}, {"a", "1", "2.5", ""}, {"c", "2", "", "y"}, {"a", "5", "4.5", "z"}, {"d", "4", "5.5", "x"}};
    for (int r = 0; r < 6; ++r) {
      for (int c = 0; c < 4; ++c) {
        if (*rows[r][c]) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), rows[r][c]);
      }
      if (r) t.Set(("E" + std::to_string(r + 1)).c_str(), "=B" + std::to_string(r + 1) + "*2");
    }
    const bool whole = std::string(merged) == "A:B";
    const Rect m = whole ? Rect{0, 0, t.d.S(sh)->row_limit - 1, 1} : yctest::Doc::Range(merged);
    REQUIRE(t.d.Merge(sh, m));
    const yc::model::Sheet& s = *t.d.S(sh);
    Rect u;
    REQUIRE(yc::engine::UsedArea(s, &u));
    CHECK(u == yctest::Doc::Range(whole ? "A1:E6" : "A1:E20"));
    const std::vector<Rect> want = whole ? std::vector<Rect>{yctest::Doc::Range("E1"), yctest::Doc::Range("D3"), yctest::Doc::Range("C4"), m}
                                         : std::vector<Rect>{yctest::Doc::Range("E1"), yctest::Doc::Range("D3"), yctest::Doc::Range("C4"),
                                                             yctest::Doc::Range("C7:E20"), m};
    CHECK(yc::engine::SpecialCells(s, Rect{0, 0, s.row_limit - 1, s.col_limit - 1}, Special::Blanks) == want);
  }
}

TEST_CASE("Merged whole lines are used in their first line, and whole lines leave the merged cells they cut alone") {
  // macro_diff seed 539, Excel 16 measured 2026-12-08 over A1:D6 with =B2*2 in E2:E6: F:G merged makes UsedRange A1:G6,
  // 8:9 merged A1:E9; Columns("F").Interior over F:G merged leaves all of it, Columns("G") over F1:G5 merged G1:G5
  for (const char* merged : {"F:G", "8:9"}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "h1");
    t.Set("D6", "x");
    for (int r = 2; r <= 6; ++r) t.Set(("E" + std::to_string(r)).c_str(), "=B" + std::to_string(r) + "*2");
    const yc::model::Sheet& s0 = *t.d.S(sh);
    const bool cols = std::string(merged) == "F:G";
    REQUIRE(t.d.Merge(sh, cols ? Rect{0, 5, s0.row_limit - 1, 6} : Rect{7, 0, 8, s0.col_limit - 1}));
    Rect u;
    REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u));
    CHECK(u == yctest::Doc::Range(cols ? "A1:G6" : "A1:E9"));
  }
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("F1:G5")));
  const yc::model::Sheet& s = *t.d.S(sh);
  CHECK(yc::engine::WithoutCutMerges(s, {Rect{0, 6, s.row_limit - 1, 6}}) == std::vector<Rect>{Rect{5, 6, s.row_limit - 1, 6}});
  CHECK(yc::engine::WithoutCutMerges(s, {Rect{0, 5, s.row_limit - 1, 6}}) == std::vector<Rect>{Rect{0, 5, s.row_limit - 1, 6}});
  CHECK(yc::engine::WithoutCutMerges(s, {Rect{0, 0, 1, s.col_limit - 1}}) == std::vector<Rect>{Rect{0, 0, 1, 4}, Rect{0, 7, 1, s.col_limit - 1}});
}

TEST_CASE("A cell formatted is used though the format is what it had (Excel 16, macro_diff seed 431)") {
  // E8 under A1:B2: Bold off, no borders or Locked on an empty cell make the used range A1:E8; the Normal style, the
  // borders a line set clears beside it and Clear Formats don't (measured 2026-12-04)
  auto used = [](yctest::Doc& t) {
    Rect r;
    REQUIRE(yc::engine::UsedArea(*t.d.S(t.sheet()), &r));
    return r;
  };
  auto fresh = [] {
    auto t = std::make_unique<yctest::Doc>();
    t->Set("A1", "1");
    t->Set("B2", "2");
    return t;
  };
  {
    auto t = fresh();
    t->d.ModifyStyle(t->sheet(), yctest::Doc::Range("E8"), [](yc::model::Style& x) { x.bold = false; });
    CHECK(used(*t) == yctest::Doc::Range("A1:E8"));
    t->d.ClearFormats(t->sheet(), yctest::Doc::Range("E8"));
    CHECK(used(*t) == yctest::Doc::Range("A1:B2"));
  }
  {
    auto t = fresh();
    REQUIRE(t->d.ApplyCellStyle(t->sheet(), yctest::Doc::Range("E8"), "Normal"));
    CHECK(used(*t) == yctest::Doc::Range("A1:B2"));
  }
  {
    auto t = fresh();
    t->d.SetBorders(t->sheet(), yctest::Doc::Range("E8:F9"), yc::engine::BorderPreset::None);
    CHECK(used(*t) == yctest::Doc::Range("A1:F9"));
  }
}

TEST_CASE("Cells formatted to the sheet's edge are used up to the line before them (Excel 16, key_diff seed 7901)") {
  // Excel formats the whole columns (rows) of cells that reach the last row (column) past more lines than lie before
  // them, and the cells before them keep their look as records of their own: Bold on E8:F1048576 under A1:B2 makes the
  // used range A1:F7, on E8:XFD9 A1:D9, on E1048570:F1048576 (few rows, cell by cell) A1:F1048576 (measured 2026-12-04)
  constexpr uint32_t kLastRow = 1048575, kLastCol = 16383;
  auto used = [](yctest::Doc& t) {
    Rect r;
    REQUIRE(yc::engine::UsedArea(*t.d.S(t.sheet()), &r));
    return r;
  };
  auto last = [](yctest::Doc& t) { return yc::engine::LastCell(*t.d.S(t.sheet())); };
  auto fresh = [] {
    auto t = std::make_unique<yctest::Doc>();
    t->Set("A1", "1");
    t->Set("B2", "2");
    return t;
  };
  auto bold = [](bool on) { return [on](yc::model::Style& x) { x.bold = on; }; };
  struct Case {
    Rect area;
    bool on;
    Rect want;
  };
  const Case cases[] = {
      {Rect{7, 4, kLastRow, 5}, true, Rect{0, 0, 6, 5}},           // E8:F1048576: A1:F7
      {Rect{7, 4, kLastRow, 5}, false, Rect{0, 0, 6, 5}},          // Bold off too
      {Rect{7, 4, 8, kLastCol}, true, Rect{0, 0, 8, 3}},           // E8:XFD9: A1:D9
      {Rect{7, 4, 8, kLastCol}, false, Rect{0, 0, 8, 3}},
      {Rect{499999, 4, kLastRow, 5}, true, Rect{0, 0, 499998, 5}}, // E500000:F1048576: A1:F499999
      {Rect{1048569, 4, kLastRow, 5}, true, Rect{0, 0, kLastRow, 5}},  // E1048570:F1048576: cell by cell
      {Rect{7, 16380, 8, kLastCol}, true, Rect{0, 0, 8, kLastCol}},   // XFA8:XFD9: cell by cell
  };
  for (const Case& k : cases) {
    CAPTURE(k.area.r0, k.area.c0, k.area.r1, k.area.c1, k.on);
    auto t = fresh();
    t->d.Begin("bold");
    t->d.ModifyStyle(t->sheet(), k.area, bold(k.on));
    t->d.Commit();
    CHECK(used(*t) == k.want);
    // what the cells show is what was asked: the area bold (or not), the cells before it as they were
    const auto& st = t->d.wb().styles;
    CHECK(st->Get(t->d.S(t->sheet())->GetStyle(k.area.r1, k.area.c1)).bold == k.on);
    CHECK(st->Get(t->d.S(t->sheet())->GetStyle(k.area.r0, k.area.c0)).bold == k.on);
    if (k.area.r0 > 0) CHECK_FALSE(st->Get(t->d.S(t->sheet())->GetStyle(k.area.r0 - 1, k.area.c0)).bold);
    if (k.area.c0 > 0) CHECK_FALSE(st->Get(t->d.S(t->sheet())->GetStyle(k.area.r0, k.area.c0 - 1)).bold);
    if (k.want.r1 < kLastRow && k.want.c1 < kLastCol) {
      const auto lc = last(*t);
      CHECK(lc.row <= k.want.r1);
      CHECK(lc.col <= k.want.c1);
    }
    // and Undo gives the cells back as they were
    t->d.Undo();
    CHECK(used(*t) == Rect{0, 0, 1, 1});
  }
  // a fill across from the line before them takes their format away to the sheet's edge, past the used range too
  // (key_diff case 1694: Ctrl+R over C5:D1048576 after a format of D5:D1048576 left D7 in percent)
  {
    auto t = fresh();
    const uint32_t sh = t->sheet();
    t->d.ModifyStyle(sh, Rect{4, 3, kLastRow, 3}, bold(true));
    t->d.FillRight(sh, Rect{4, 2, kLastRow, 3});
    const auto& st = t->d.wb().styles;
    for (const uint32_t r : {4u, 6u, 500u, kLastRow}) CHECK_FALSE(st->Get(t->d.S(sh)->GetStyle(r, 3)).bold);
    t->d.ModifyStyle(sh, Rect{7, 4, 8, kLastCol}, bold(true));
    t->d.FillDown(sh, Rect{6, 4, 8, kLastCol});
    for (const uint32_t c : {4u, 26u, kLastCol}) CHECK_FALSE(st->Get(t->d.S(sh)->GetStyle(8, c)).bold);
    CHECK_FALSE(st->Get(t->d.S(sh)->GetStyle(8, 0)).bold);
  }
  // no borders clears the facing lines beside the cells too, which makes nothing used (Borders.LineStyle = xlNone)
  for (const auto& [area, want] : {std::pair{Rect{7, 4, kLastRow, 5}, Rect{0, 0, 6, 5}}, std::pair{Rect{7, 4, 8, kLastCol}, Rect{0, 0, 8, 3}}}) {
    auto t = fresh();
    t->d.SetBorders(t->sheet(), area, yc::engine::BorderPreset::None);
    CHECK(used(*t) == want);
  }
}

TEST_CASE("Go To Special: a merged cell inside a block of the cells found is part of it (Excel 16, macro_diff seed 425)") {
  // A4:D6 filled, C4:D5 merged (C4 holding a value): the constants are $A$4:$D$6; next to it, A1:C3 filled and D1:E5
  // merged stays an area of its own (seed 402, above)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 4; r <= 6; ++r) {
    for (int c = 0; c < 4; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), std::to_string(r * 10 + c));
  }
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("C4:D5")));
  const yc::model::Sheet& s = *t.d.S(sh);
  CHECK(yc::engine::SpecialCells(s, yctest::Doc::Range("A1:E8"), Special::Constants, 23) == std::vector<Rect>{yctest::Doc::Range("A4:D6")});
}

TEST_CASE("Ungroup where nothing is grouped makes no Undo step (Excel 16, key_diff seed 7903)") {
  // Alt+Shift+Left on row 6 without an outline changes nothing, and Ctrl+Z after it takes back the typing before it
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.Begin("type");
  t.Set("D5", "7");
  t.d.Commit();
  const size_t depth = t.d.UndoDepth();
  t.d.Begin("Ungroup");
  t.d.GroupOutline(sh, true, 5, 5, false);
  t.d.Commit();
  CHECK(t.d.UndoDepth() == depth);
  t.d.Begin("Group");
  t.d.GroupOutline(sh, true, 5, 5, true);
  t.d.Commit();
  CHECK(t.d.UndoDepth() == depth + 1);
  t.d.Begin("Ungroup");
  t.d.GroupOutline(sh, true, 5, 5, false);
  t.d.Commit();
  CHECK(t.d.UndoDepth() == depth + 2);
}

TEST_CASE("A border on whole rows or columns makes the line past them no part of the used range (macro_diff seed 441)") {
  // Borders(xlEdgeBottom) on rows 1:8 clears row 9's facing top line, which changes nothing there: UsedRange stays 1:8
  // (Excel 16, measured); row 9 took a style of its own and it read 1:9. So does a right border on columns A:D
  for (const bool rows : {true, false}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "1");
    t.Set("B2", "2");
    const Rect area = rows ? Rect{0, 0, 7, 16383} : Rect{0, 0, 1048575, 3};
    t.d.SetBorders(sh, area, rows ? yc::engine::BorderPreset::Bottom : yc::engine::BorderPreset::Right);
    Rect used;
    REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &used));
    CAPTURE(rows, used.r1, used.c1);
    if (rows) CHECK(used.r1 == 7);
    else CHECK(used.c1 == 3);
  }
}

TEST_CASE("A range over every row keeps its edges when its first cell is cut (Excel 16, macro_diff seed 443)") {
  // =SUM(A$1:A1048576) in A2, A1 cut to A4: Excel keeps A$1:A1048576, as for A:A; its start followed to A$2
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B2", "=SUM(A$1:A1048576)");
  REQUIRE(t.d.MoveCells(sh, yctest::Doc::Range("A1"), sh, 3, 0));
  CHECK(t.F("B2") == "=SUM(A$1:A1048576)");
}

TEST_CASE("A hidden row is part of the used range Ctrl+End walks (Excel 16, key_diff seed 7907)") {
  // data to row 7, row 1048576 hidden: End, Home goes to D1048575, the last row shown of a used range down to it
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("D7", "1");
  t.d.HideRows(sh, 1048575, 1048575, true);
  CHECK(yc::engine::LastCell(*t.d.S(sh)).row == 1048575);
  CHECK(yc::engine::LastShownCell(*t.d.S(sh)).row == 1048574);
  t.d.SetRowHeight(sh, 20, 20, 40);
  CHECK(yc::engine::LastCell(*t.d.S(sh)).row == 1048575);
}

TEST_CASE("Ctrl+End goes as far as a formatted column or row, as the used range (Excel 16, key_diff seed 7956)") {
  // 7 in A1, then column B underlined: Ctrl+End goes to B1 (measured by keys 2026-12-08)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "7");
  constexpr uint32_t kLastRow = 1048575;
  t.d.Begin("underline");
  t.d.ModifyStyle(sh, Rect{0, 1, kLastRow, 1}, [](yc::model::Style& x) { x.underline = yc::model::Underline::Single; });
  t.d.Commit();
  Rect used;
  REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &used));
  const auto last = yc::engine::LastCell(*t.d.S(sh));
  CHECK(last.col == used.c1);
  CHECK(last.col == 1);
  CHECK(last.row == 0);
  // and a formatted row under it: row 4 bold
  t.d.Begin("bold");
  t.d.ModifyStyle(sh, Rect{3, 0, 3, yc::core::kMaxCols - 1}, [](yc::model::Style& x) { x.bold = true; });
  t.d.Commit();
  REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &used));
  CHECK(yc::engine::LastCell(*t.d.S(sh)).row == used.r1);
}

TEST_CASE("Ctrl+End goes as far as the last hidden column, the used range and xlLastCell don't (Excel 16, key_diff seed 7924)") {
  using yc::engine::Special;
  {
    // B2:E6 with G:H hidden: Ctrl+Shift+End reaches H6, Ctrl+End shows F6; UsedRange stays B2:E6 and xlLastCell E6
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("B2", "1");
    t.Set("E6", "2");
    t.d.HideCols(sh, 6, 7, true);
    const auto last = yc::engine::LastCell(*t.d.S(sh)), shown = yc::engine::LastShownCell(*t.d.S(sh));
    CHECK((last.row == 5 && last.col == 7));
    CHECK((shown.row == 5 && shown.col == 5));
    CHECK(t.d.S(sh)->used.c1 == 4);
    const auto lc = yc::engine::SpecialCells(*t.d.S(sh), yctest::Doc::Range("A1"), Special::LastCell);
    REQUIRE(lc.size() == 1);
    CHECK((lc[0].r0 == 5 && lc[0].c0 == 4));
  }
  {
    // an empty sheet with C:D and rows 3:4 hidden: the rows make A3:A4 used, Ctrl+End's corner is D4 (shown as B2) and
    // xlLastCell is A2, the row shown above them
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.HideCols(sh, 2, 3, true);
    t.d.HideRows(sh, 2, 3, true);
    REQUIRE(t.d.S(sh)->has_used);
    CHECK((t.d.S(sh)->used.r0 == 2 && t.d.S(sh)->used.r1 == 3 && t.d.S(sh)->used.c1 == 0));
    const auto last = yc::engine::LastCell(*t.d.S(sh)), shown = yc::engine::LastShownCell(*t.d.S(sh));
    CHECK((last.row == 3 && last.col == 3));
    CHECK((shown.row == 1 && shown.col == 1));
    const auto lc = yc::engine::SpecialCells(*t.d.S(sh), yctest::Doc::Range("A1"), Special::LastCell);
    REQUIRE(lc.size() == 1);
    CHECK((lc[0].r0 == 1 && lc[0].c0 == 0));
  }
  {
    // hidden lines that run to the sheet's edge past more lines than lie before them don't count (key_diff case 3048,
    // measured 2026-12-06): G:XFD hidden leave Ctrl+End at E6, XFC:XFD hidden take it to XFD6 (shown as XFB6), every row
    // hidden leaves the corner at row 6
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("B2", "1");
    t.Set("E6", "2");
    t.d.HideCols(sh, 6, yc::core::kMaxCols - 1, true);
    auto last = yc::engine::LastCell(*t.d.S(sh));
    CHECK((last.row == 5 && last.col == 4));
    t.d.HideCols(sh, 6, yc::core::kMaxCols - 3, false);
    last = yc::engine::LastCell(*t.d.S(sh));
    const auto shown = yc::engine::LastShownCell(*t.d.S(sh));
    CHECK((last.row == 5 && last.col == yc::core::kMaxCols - 1));
    CHECK((shown.row == 5 && shown.col == yc::core::kMaxCols - 3));
    t.d.HideRows(sh, 0, t.d.S(sh)->row_limit - 1, true);
    CHECK(yc::engine::LastCell(*t.d.S(sh)).row == 5);
    yc::core::Rect u;
    REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u));
    CHECK((u.r1 == 5 && u.c1 == 4));
  }
  {
    // an empty sheet with every row or every column hidden has nothing used: Ctrl+Shift+End stays on A1
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.HideRows(sh, 0, t.d.S(sh)->row_limit - 1, true);
    t.d.HideCols(sh, 0, yc::core::kMaxCols - 1, true);
    CHECK(!t.d.S(sh)->has_used);
    const auto last = yc::engine::LastCell(*t.d.S(sh));
    CHECK((last.row == 0 && last.col == 0));
    yc::core::Rect u;
    CHECK(!yc::engine::UsedArea(*t.d.S(sh), &u));
    // and Ctrl+End, with no line shown either way, goes to the sheet's last row and column (A1048576, XFD1 measured)
    const auto shown = yc::engine::LastShownCell(*t.d.S(sh));
    CHECK((shown.row == t.d.S(sh)->row_limit - 1 && shown.col == yc::core::kMaxCols - 1));
  }
  {
    // A:E hidden over B2:E6: no column shown left of E, Ctrl+End goes right to F6; rows 1:6 hidden, down to row 7
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("B2", "1");
    t.Set("E6", "2");
    t.d.HideCols(sh, 0, 4, true);
    auto shown = yc::engine::LastShownCell(*t.d.S(sh));
    CHECK((shown.row == 5 && shown.col == 5));
    t.d.HideCols(sh, 0, 4, false);
    t.d.HideRows(sh, 0, 5, true);
    shown = yc::engine::LastShownCell(*t.d.S(sh));
    CHECK((shown.row == 6 && shown.col == 4));
  }
}

TEST_CASE("doc_fuzz --wide --more seed 24016880010: Undo of a paste past the used range gives the rows above back") {
  // a whole sheet formatted, copied whole onto itself at E9: the columns' formats go from E9 down, the rows above keep
  // them cell by cell, and Undo takes those cells back with the columns'
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.Begin("a");
  t.d.ModifyStyle(sh, Rect{0, 0, 1048575, 16383}, [](yc::model::Style& x) { x.halign = yc::model::HAlign::Center; });
  t.d.Commit();
  const uint32_t col_e = t.d.S(sh)->col_styles->at(4);
  t.d.Begin("paste");
  auto clip = t.d.Copy(sh, Rect{0, 0, 1048575, 16383});
  clip.carry_notes = clip.cut_down;
  t.d.Paste(sh, 8, 4, clip);
  t.d.Commit();
  t.d.Undo();
  CHECK(t.d.S(sh)->GetOwnStyle(0, 4) == 0);
  CHECK(t.d.S(sh)->col_styles->at(4) == col_e);
}

TEST_CASE("Go To Special groups the cells into Excel's areas, in Excel's order (166 patterns measured in Excel 16)") {
  struct Measured {
    const char* cells;
    const char* areas;
  };
  static const Measured kMeasured[] = {
#include "excel_measured_areas.inc"
  };
  // A1-style cells and ranges of one-letter columns, as the table writes them
  auto parse = [](std::string_view text) {
    std::vector<yc::core::CellPos> out;
    size_t i = 0;
    while (i < text.size()) {
      size_t j = text.find(',', i);
      if (j == std::string_view::npos) j = text.size();
      std::string part;
      for (char ch : text.substr(i, j - i)) {
        if (ch != '$') part += ch;
      }
      const size_t colon = part.find(':');
      auto cell = [](std::string_view a) { return yc::core::CellPos{static_cast<uint32_t>(std::stoi(std::string(a.substr(1))) - 1), static_cast<uint32_t>(a[0] - 'A')}; };
      const yc::core::CellPos p0 = cell(std::string_view(part).substr(0, colon));
      const yc::core::CellPos p1 = colon == std::string::npos ? p0 : cell(std::string_view(part).substr(colon + 1));
      for (uint32_t r = p0.row; r <= p1.row; ++r) {
        for (uint32_t c = p0.col; c <= p1.col; ++c) out.push_back({r, c});
      }
      i = j + 1;
    }
    return out;
  };
  auto text_of = [](const std::vector<yc::core::Rect>& rects) {
    std::string s;
    for (const yc::core::Rect& r : rects) {
      if (!s.empty()) s += ',';
      s += std::string("$") + static_cast<char>('A' + r.c0) + "$" + std::to_string(r.r0 + 1);
      if (!r.IsCell()) s += std::string(":$") + static_cast<char>('A' + r.c1) + "$" + std::to_string(r.r1 + 1);
    }
    return s;
  };
  for (const Measured& m : kMeasured) {
    INFO(m.cells);
    CHECK(text_of(yc::engine::CellsToRects(parse(m.cells))) == m.areas);
  }
}

TEST_CASE("A blank cell beside a list is part of it only with a fill or a border (Excel 16, macro_diff seed 483)") {
  // B1:D6 filled, A1 blank with one format each: Sort from A1 by A1 raises in Excel unless A1 has a fill or a border
  // (measured 2026-12-06), so the list around A1 is B1:D6 for bold, a number format, an alignment or Borders = xlNone
  using yc::core::Rect;
  struct Case {
    const char* what;
    std::function<void(yc::model::Style&)> fmt;
    bool part;
  };
  const std::vector<Case> cases = {
      {"bold", [](yc::model::Style& x) { x.bold = true; }, false},
      {"alignment", [](yc::model::Style& x) { x.halign = yc::model::HAlign::Center; }, false},
      {"no borders", [](yc::model::Style& x) { for (auto& b : x.border) b = yc::model::BorderSide{}; }, false},
      {"fill", [](yc::model::Style& x) { x.fill_color = 0xFF0000FFu; }, true},
      {"border", [](yc::model::Style& x) { x.border[yc::model::kTop].style = yc::model::LineStyle::Thin; }, true},
  };
  for (const Case& k : cases) {
    INFO(k.what);
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (const char* col : {"B", "C", "D"}) {
      for (int row = 1; row <= 6; ++row) t.Set((std::string(col) + std::to_string(row)).c_str(), "x");
    }
    t.d.ModifyStyle(sh, Rect::Cell(0, 0), k.fmt);
    const Rect got = yc::engine::ListRegion(*t.d.wb().styles, *t.d.S(sh), 0, 0);
    CHECK(got == (k.part ? Rect{0, 0, 5, 3} : Rect{0, 1, 5, 3}));
  }
}

TEST_CASE("Whole columns or rows cut take their formats along (Excel 16, macro_diff seed 484)") {
  // Columns("A:B") bold cut to F1: A:B have no format of their own left, F:G take it; Undo puts both back
  using yc::core::Rect;
  for (const bool rows : {false, true}) {
    INFO((rows ? "rows" : "columns"));
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "x");
    const uint32_t last_row = t.d.S(sh)->row_limit - 1;
    const Rect lines = rows ? Rect{0, 0, 1, yc::core::kMaxCols - 1} : Rect{0, 0, last_row, 1};
    t.d.Begin("bold");
    t.d.ModifyStyle(sh, lines, [](yc::model::Style& x) { x.bold = true; });
    t.d.Commit();
    auto styles = [&]() -> const std::map<uint32_t, uint32_t>& { return rows ? *t.d.S(sh)->row_styles : *t.d.S(sh)->col_styles; };
    REQUIRE(styles().count(0) == 1);
    t.d.Begin("cut");
    REQUIRE(t.d.MoveCells(sh, lines, sh, rows ? 4 : 0, rows ? 0 : 5));
    t.d.Commit();
    CHECK(styles().count(0) == 0);
    CHECK(styles().count(1) == 0);
    CHECK(styles().count(rows ? 4 : 5) == 1);
    CHECK(styles().count(rows ? 5 : 6) == 1);
    CHECK(!t.d.wb().styles->Get(t.d.S(sh)->GetStyle(rows ? 0 : 99, rows ? 99 : 0)).bold);
    CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(rows ? 4 : 99, rows ? 99 : 5)).bold);
    t.d.Undo();
    CHECK(styles().count(0) == 1);
    CHECK(styles().count(rows ? 4 : 5) == 0);
  }
}

TEST_CASE("Precedents are listed a column at a time (Excel 16, key_diff seed 7925)") {
  // Ctrl+[ over A1:C5 with B3 =B2+A3 and C1 reading A1:A4: B3's precedents come first, so the selection starts at B2
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("B3", "=B2+A3");
  t.Set("C1", "=SUM(A1:A4)");
  const std::vector<Rect> got = t.d.Precedents(sh, Rect{0, 0, 4, 2}, true);
  REQUIRE(got.size() == 3);
  CHECK(got[0] == Rect::Cell(1, 1));
  CHECK(got[1] == Rect::Cell(2, 0));
  CHECK(got[2] == (Rect{0, 0, 3, 0}));
}

TEST_CASE("An axis over values that are all 0 runs 0 to 1 in the steps its length gives (Excel 16, data_diff seeds 917, 918)") {
  // up a column chart 0.1, across a bar chart's (fewer divisions) 0.2, as Excel 16 shows them (measured)
  double a = -1, b = -1, step = -1;
  yc::engine::NiceAxis(0, 0, &a, &b, &step, 0.5, 10);
  CHECK((a == 0 && b == 1));
  CHECK(step == Catch::Approx(0.1));
  yc::engine::NiceAxis(0, 0, &a, &b, &step, 0.5, 5);
  CHECK(step == Catch::Approx(0.2));
}

TEST_CASE("Remove Duplicates keeps the merged cells along the rows it keeps (Excel 16, macro_diff seed 492)") {
  // A1:A6 h, a, b, a, c, b with A1:C6 merged across: by column A without headers rows 1, 2, 3, 5 stay, merged A1:C1 to
  // A4:C4, and rows 5 and 6 have no merged cells (measured 2026-12-07)
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* v[] = {"h", "a", "b", "a", "c", "b"};
  for (int i = 0; i < 6; ++i) t.Set(("A" + std::to_string(i + 1)).c_str(), v[i]);
  REQUIRE(t.d.Merge(sh, Rect{0, 0, 5, 2}, true));
  REQUIRE(t.d.S(sh)->merges->size() == 6);
  CHECK(t.d.RemoveDuplicates(sh, Rect{0, 0, 5, 2}, {0}, false) == 2);
  std::vector<Rect> m(t.d.S(sh)->merges->begin(), t.d.S(sh)->merges->end());
  std::sort(m.begin(), m.end(), [](const Rect& a, const Rect& b) { return a.r0 < b.r0; });
  REQUIRE(m.size() == 4);
  for (uint32_t r = 0; r < 4; ++r) CHECK(m[r] == (Rect{r, 0, r, 2}));
  CHECK(t.T("A4") == "c");
}

TEST_CASE("Merged blocks taller than a row: Sort moves them as records, Remove Duplicates leaves them in place (Excel 16, macro_diff seed 503)") {
  // measured 2026-12-07 over A1:B2, A3:B4, A5:B6 merged (and A1:B3, A4:B6)
  using yc::core::Rect;
  auto merges = [](const yctest::Doc& t, uint32_t sh) {
    std::vector<Rect> m(t.d.S(sh)->merges->begin(), t.d.S(sh)->merges->end());
    std::sort(m.begin(), m.end(), [](const Rect& a, const Rect& b) { return a.r0 < b.r0; });
    return m;
  };
  auto blocks = [](yctest::Doc& t, uint32_t sh, uint32_t h, std::vector<const char*> v) {
    for (uint32_t r = 0; r < 6; r += h) {
      REQUIRE(t.d.Merge(sh, Rect{r, 0, r + h - 1, 1}, false));
      t.Set(yc::core::CellA1(r, 0).c_str(), v[r / h]);
    }
  };
  SECTION("Sort: c, a, b sort to a, b, c with the blocks merged, a header ignored") {
    for (const bool header : {false, true}) {
      yctest::Doc t;
      const uint32_t sh = t.sheet();
      blocks(t, sh, 2, {"c", "a", "b"});
      t.d.Sort(sh, Rect{0, 0, 5, 1}, {yc::engine::SortKey{0}}, header);
      CHECK(t.T("A1") == "a");
      CHECK(t.T("A3") == "b");
      CHECK(t.T("A5") == "c");
      CHECK(t.T("A2").empty());
      CHECK(merges(t, sh) == std::vector<Rect>{Rect{0, 0, 1, 1}, Rect{2, 0, 3, 1}, Rect{4, 0, 5, 1}});
    }
  }
  SECTION("Sort over whole rows asks every column: A1:Z2, A3:Z4, A5:Z6 merged is refused") {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (uint32_t r = 0; r < 6; r += 2) REQUIRE(t.d.Merge(sh, Rect{r, 0, r + 1, 25}, false));
    t.Set("A1", "c");
    t.Set("A3", "a");
    t.d.Sort(sh, Rect{0, 0, 5, yc::core::kMaxCols - 1}, {yc::engine::SortKey{0}}, false);
    CHECK(t.T("A1") == "c");
  }
  SECTION("Sort over whole columns asks down to the last value: merged cells reaching past it are refused") {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    REQUIRE(t.d.Merge(sh, Rect{0, 4, 9, 4}, false));
    REQUIRE(t.d.Merge(sh, Rect{10, 4, 19, 4}, false));
    t.Set("E1", "1");
    t.Set("E11", "2");
    const Rect col{0, 4, yc::core::kMaxRows - 1, 4};
    t.d.Sort(sh, col, {yc::engine::SortKey{4, true}}, false);
    CHECK(t.T("E1") == "1");  // E1:E11 asked, E11:E20 reaches past it (measured)
    t.d.Sort(sh, Rect{0, 4, 19, 4}, {yc::engine::SortKey{4, true}}, false);
    CHECK(t.T("E1") == "2");  // E1:E20 named sorts
    // E:E merged whole: refused under a value in A3, nothing to sort under E1 alone (measured)
    yctest::Doc u;
    const uint32_t s2 = u.sheet();
    u.Set("E1", "1");
    REQUIRE(u.d.Merge(s2, col, false));
    u.d.Sort(s2, col, {yc::engine::SortKey{4, true}}, true);
    CHECK_FALSE(u.d.block_merge_size());
    u.Set("A3", "2");
    u.d.Sort(s2, col, {yc::engine::SortKey{4, true}}, false);
    CHECK(u.d.S(s2)->merges->size() == 1);
    CHECK(u.d.block_merge_size());
  }
  SECTION("Remove Duplicates: the values move up row by row, the merges reaching the cleared rows come apart") {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    blocks(t, sh, 2, {"a", "a", "b"});
    CHECK(t.d.RemoveDuplicates(sh, Rect{0, 0, 5, 1}, {0}, false) == 3);  // rows 1, 2 and 5 stay
    CHECK(t.T("A1") == "a");
    CHECK(t.T("A3") == "b");
    CHECK(merges(t, sh) == std::vector<Rect>{Rect{0, 0, 1, 1}});
    yctest::Doc u;
    const uint32_t s2 = u.sheet();
    blocks(u, s2, 3, {"a", "b"});
    CHECK(u.d.RemoveDuplicates(s2, Rect{0, 0, 5, 1}, {0}, false) == 3);  // rows 1, 2 and 4 stay
    CHECK(u.T("A3") == "b");  // inside A1:B3, which stays merged
    CHECK(merges(u, s2) == std::vector<Rect>{Rect{0, 0, 2, 1}});
  }
  SECTION("Remove Duplicates: a header row that cuts a block is refused, a merged header is not") {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    blocks(t, sh, 2, {"a", "b", "c"});
    CHECK(t.d.RemoveDuplicates(sh, Rect{0, 0, 5, 1}, {0}, true) == 0);
    CHECK(merges(t, sh).size() == 3);
    yctest::Doc u;
    const uint32_t s2 = u.sheet();
    const char* v[] = {"h", "b", "a", "c", "a", "d"};
    for (int i = 0; i < 6; ++i) u.Set(("A" + std::to_string(i + 1)).c_str(), v[i]);
    REQUIRE(u.d.Merge(s2, Rect{0, 0, 0, 1}, false));
    CHECK(u.d.RemoveDuplicates(s2, Rect{0, 0, 5, yc::core::kMaxCols - 1}, {0}, true) == 1);  // 1:6, as measured
    CHECK(u.T("A5") == "d");
  }
}

TEST_CASE("A fill whose last repeat isn't whole goes ahead over a source of merged cells of one size (Excel 16, macro_diff seed 504)") {
  // measured 2026-12-07
  using yc::core::Rect;
  auto cuts = [](std::vector<Rect> merges, Rect src, Rect dest, bool* sizes) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (const Rect& m : merges) REQUIRE(t.d.Merge(sh, m, false));
    return yc::engine::FillCutsMerge(*t.d.S(sh), src, dest, sizes);
  };
  bool sizes = false;
  // B3:E7 merged row by row, filled to B3:E10: three rows of the five repeat
  std::vector<Rect> rows;
  for (uint32_t r = 2; r <= 6; ++r) rows.push_back(Rect{r, 1, r, 4});
  CHECK_FALSE(cuts(rows, Rect{2, 1, 6, 4}, Rect{2, 1, 9, 4}, &sizes));
  // B2:B3 and B4:B5 merged, filled to B2:B11: the last repeat is B2:B3's
  CHECK_FALSE(cuts({Rect{1, 1, 2, 1}, Rect{3, 1, 4, 1}}, Rect{1, 1, 4, 1}, Rect{1, 1, 10, 1}, &sizes));
  // ... to B2:B10 ends inside one
  CHECK(cuts({Rect{1, 1, 2, 1}, Rect{3, 1, 4, 1}}, Rect{1, 1, 4, 1}, Rect{1, 1, 9, 1}, &sizes));
  // B2:D2 merged over B2:D4 filled to B2:D8: refused, the merged cells not all of one size
  CHECK(cuts({Rect{1, 1, 1, 3}}, Rect{1, 1, 3, 3}, Rect{1, 1, 7, 3}, &sizes));
  CHECK(sizes);
  // whole repeats go ahead
  CHECK_FALSE(cuts({Rect{1, 1, 1, 3}}, Rect{1, 1, 3, 3}, Rect{1, 1, 6, 3}, &sizes));
}

TEST_CASE("Deleting every column takes the rows' own formats, deleting every row keeps the columns' (Excel 16, macro_diff seed 495)") {
  // row 2 filled, then Columns("A:XFD").Delete: A2 has no fill; column C filled, then Rows("1:1048576").Delete: C3 keeps
  // it; Columns("B:XFD").Delete keeps row 2's fill in B2 (measured 2026-12-07)
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto fill = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(p.row, p.col)).fill_color;
  };
  auto red = [](yc::model::Style& s) { s.fill_color = 0xFFFF0000; };
  t.d.ModifyStyle(sh, Rect{1, 0, 1, yc::core::kMaxCols - 1}, red);
  t.d.DeleteCols(sh, 1, yc::core::kMaxCols - 1);
  CHECK(fill("B2") == 0xFFFF0000);
  t.d.ModifyStyle(sh, Rect{0, 2, yc::core::kMaxRows - 1, 2}, red);
  t.d.DeleteRows(sh, 0, t.d.S(sh)->row_limit);
  CHECK(fill("C3") == 0xFFFF0000);
  t.d.ModifyStyle(sh, Rect{1, 0, 1, yc::core::kMaxCols - 1}, red);
  REQUIRE(fill("E2") == 0xFFFF0000);
  t.d.DeleteCols(sh, 0, yc::core::kMaxCols);
  CHECK(fill("A2") != 0xFFFF0000);
  CHECK(fill("E2") != 0xFFFF0000);
}

TEST_CASE("Ctrl+End goes as far as the lines a group made records of, the used range doesn't (Excel 16, key_diff seed 7938)") {
  using yc::engine::Special;
  auto last_cell = [](const yctest::Doc& t, uint32_t sh) {
    const auto lc = yc::engine::SpecialCells(*t.d.S(sh), yctest::Doc::Range("A1"), Special::LastCell);
    return lc.empty() ? std::string("none") : yc::core::CellA1(lc[0].r0, lc[0].c0);
  };
  auto ctrl_end = [](const yctest::Doc& t, uint32_t sh) {
    const auto p = yc::engine::LastCell(*t.d.S(sh));
    return yc::core::CellA1(p.row, p.col);
  };
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("E6", "2");
  // rows 5:6 grouped: rows 5:7 get records, the row under the group too; the used range stays A1:E6
  t.d.GroupOutline(sh, true, 4, 5, true);
  CHECK(ctrl_end(t, sh) == "E7");
  CHECK(last_cell(t, sh) == "E7");
  CHECK(t.d.S(sh)->used.r1 == 5);
  // the records stay after Ungroup and Clear Outline
  t.d.GroupOutline(sh, true, 4, 5, false);
  CHECK(ctrl_end(t, sh) == "E7");
  t.d.GroupOutline(sh, true, 7, 8, true);
  t.d.ClearOutline(sh, true);
  CHECK(ctrl_end(t, sh) == "E10");
  // columns G:H grouped: the columns themselves, not the one beside
  t.d.GroupOutline(sh, false, 6, 7, true);
  CHECK(ctrl_end(t, sh) == "H10");
  // they move with inserted rows, and go with deleted ones
  t.d.InsertRows(sh, 0, 2);
  CHECK(ctrl_end(t, sh) == "H12");
  t.d.DeleteRows(sh, 10, 2);
  CHECK(ctrl_end(t, sh) == "H10");
  // a hidden group's rows: the last cell is the row under them, shown
  yctest::Doc u;
  const uint32_t s2 = u.sheet();
  u.Set("E6", "2");
  u.d.GroupOutline(s2, true, 4, 5, true);
  u.d.HideRows(s2, 4, 5, true);
  CHECK(last_cell(u, s2) == "E7");
  // and a save keeps them
  auto back = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(u.d.wb(), {}));
  REQUIRE(back.ok);
  CHECK(back.wb.sheets[0]->outline_last_row == 6);
}

TEST_CASE("Go To Special from one cell searches as far as a group's records, as the last cell (Excel 16, macro_diff seed 575)") {
  // A1:B2 filled, rows 5:6 grouped: the blanks from A1 are A3:B7 (measured 2026-12-10); the search stopped at B2
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const char* a : {"A1", "B1", "A2", "B2"}) t.Set(a, "1");
  t.d.GroupOutline(sh, true, 4, 5, true);
  yc::core::CellPos corner;
  REQUIRE(yc::engine::SearchCorner(*t.d.S(sh), &corner));
  CHECK(corner.row == 6);
  CHECK(corner.col == 1);
  const auto blanks = yc::engine::SpecialCells(*t.d.S(sh), yc::core::Rect{0, 0, corner.row, corner.col}, yc::engine::Special::Blanks, 0);
  REQUIRE(blanks.size() == 1);
  CHECK(blanks[0] == (yc::core::Rect{2, 0, 6, 1}));
  // a group alone on an empty sheet still gives a corner, columns grouped too
  yctest::Doc u;
  const uint32_t s2 = u.sheet();
  CHECK_FALSE(yc::engine::SearchCorner(*u.d.S(s2), &corner));
  u.d.GroupOutline(s2, false, 2, 3, true);
  REQUIRE(yc::engine::SearchCorner(*u.d.S(s2), &corner));
  CHECK(corner.row == 0);
  CHECK(corner.col == 3);
}


TEST_CASE("An AutoFilter on whole rows ends at their data or their region, not at what stands under them (Excel 16, key_diff seed 7941)") {
  using yc::core::Rect;
  auto af = [](uint32_t r0, uint32_t r1, bool full_f) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char* head[] = {"Name", "Qty", "Price", "Total"};
    for (int c = 0; c < 4; ++c) t.Set(yc::core::CellA1(0, c).c_str(), head[c]);
    for (int r = 1; r < 6; ++r)
      for (int c = 0; c < 4; ++c) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c));
    if (full_f) {
      t.Set("F1", "=A1");
      t.d.FillFrom(sh, 0, 5, {Rect{0, 5, t.d.S(sh)->row_limit - 1, 5}});  // the whole of F, as Ctrl+Enter gives it
    }
    REQUIRE(t.d.SetAutoFilter(sh, Rect{r0, 0, r1, yc::core::kMaxCols - 1}));
    const Rect g = t.d.S(sh)->autofilter->range;
    return yc::core::CellA1(g.r0, g.c0) + ":" + yc::core::CellA1(g.r1, g.c1);
  };
  CHECK(af(0, 6, false) == "A1:D6");
  CHECK(af(1, 3, false) == "A2:D6");
  CHECK(af(3, 6, false) == "A4:D6");
  CHECK(af(0, 6, true) == "A1:F7");
  CHECK(af(1, 3, true) == "A2:F6");
  // E4 joins the list to F: the region around A7 reaches F's last row while the list ends at row 6, and A7 stands alone
  // once it ends at row 5
  auto joined = [](int list_rows) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (int r = 0; r < list_rows; ++r)
      for (int c = 0; c < 4; ++c) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c + 1));
    t.Set("E4", "7");
    t.Set("F1", "7");
    t.d.FillFrom(sh, 0, 5, {Rect{0, 5, t.d.S(sh)->row_limit - 1, 5}});
    REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 6, yc::core::kMaxCols - 1}));
    const Rect g = t.d.S(sh)->autofilter->range;
    return yc::core::CellA1(g.r0, g.c0) + ":" + yc::core::CellA1(g.r1, g.c1);
  };
  CHECK(joined(6) == "A1:F1048576");
  CHECK(joined(5) == "A1:F7");
  {  // a list from column B with B3 blank: row 2 above it reads the region around B2 (key_diff case 3987: B2:E7)
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (int r = 2; r < 7; ++r)
      for (int c = 1; c < 5; ++c)
        if (r != 2 || c != 1) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c));
    REQUIRE(t.d.SetAutoFilter(sh, Rect{1, 0, 1, yc::core::kMaxCols - 1}));
    CHECK(t.d.S(sh)->autofilter->range == Rect{1, 0, 6, 4});
  }
  // the filter key gives the extent it worked out as it is: the list stays A1:F7 when read and filtered again, F's rows
  // under it left out (it took them all), while a list set from its cell still takes rows typed under it later
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 0; r < 6; ++r)
    for (int c = 0; c < 4; ++c) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c + 1));
  t.Set("F1", "7");
  t.d.FillFrom(sh, 0, 5, {Rect{0, 5, t.d.S(sh)->row_limit - 1, 5}});
  REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 6, 8}, true));  // (a border in I: the columns end at the last value's)
  CHECK(t.d.S(sh)->autofilter->range == Rect{0, 0, 6, 5});
  CHECK(t.d.S(sh)->autofilter->fixed_end);
  CHECK(yc::engine::AutoFilterExtent(*t.d.S(sh), t.d.S(sh)->autofilter->range) == Rect{0, 0, 6, 5});
  t.d.ApplyAutoFilter(sh);
  CHECK(t.d.S(sh)->autofilter->range == Rect{0, 0, 6, 5});
  t.Set("B3", "8");  // an entry in the list: it takes F's rows again (F2, Ctrl+Enter over 1:7 in Excel)
  CHECK_FALSE(t.d.S(sh)->autofilter->fixed_end);
  CHECK(yc::engine::AutoFilterExtent(*t.d.S(sh), t.d.S(sh)->autofilter->range).r1 == t.d.S(sh)->row_limit - 1);
  REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 5, 3}, true));  // nothing under A1:D6 (E is blank): grows by typing as before
  CHECK_FALSE(t.d.S(sh)->autofilter->fixed_end);
  t.Set("A7", "x");
  CHECK(yc::engine::AutoFilterExtent(*t.d.S(sh), t.d.S(sh)->autofilter->range) == Rect{0, 0, 6, 3});
}

TEST_CASE("key_diff seed 17101: a column inserted inside a filter's list leaves it at its own end until its rows are written") {
  using yc::engine::AutoFilterExtent;
  auto extent = [](yctest::Doc& t, uint32_t sh) { return AutoFilterExtent(*t.d.S(sh), t.d.S(sh)->autofilter->range); };
  auto made = [](yctest::Doc& t) {
    const uint32_t sh = t.sheet();
    for (int r = 0; r < 6; ++r)
      for (int c = 0; c < 4; ++c) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c + 1));
    REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 5, 3}));
    t.Set("C7", "5");  // typed under A1:D6: the list is A1:D7
    REQUIRE(AutoFilterExtent(*t.d.S(sh), t.d.S(sh)->autofilter->range) == Rect{0, 0, 6, 3});
    return sh;
  };
  {  // a column inserted at C: A1:E6, and 5 typed under it in C7 keeps it so; 5 in B3 takes row 7 in again
    yctest::Doc t;
    const uint32_t sh = made(t);
    t.d.InsertCols(sh, 2, 1);
    CHECK(extent(t, sh) == Rect{0, 0, 5, 4});
    t.Set("C7", "5");
    CHECK(extent(t, sh) == Rect{0, 0, 5, 4});
    t.Set("B3", "5");
    CHECK(extent(t, sh) == Rect{0, 0, 6, 4});
  }
  {  // at A the whole list moves with its rows (B1:E7), at E beside it nothing changes (A1:D7)
    yctest::Doc t;
    const uint32_t sh = made(t);
    t.d.InsertCols(sh, 0, 1);
    CHECK(extent(t, sh) == Rect{0, 1, 6, 4});
    yctest::Doc u;
    const uint32_t su = made(u);
    u.d.InsertCols(su, 4, 1);
    CHECK(extent(u, su) == Rect{0, 0, 6, 3});
  }
}

TEST_CASE("key_diff seed 15901: a filter's list is read down from the end Excel keeps, so it shrinks when the rows under it are cleared") {
  using yc::engine::AutoFilterExtent;
  auto list = [](yctest::Doc& t, uint32_t first) {
    for (const char* h : {"A1", "B1", "C1", "D1"}) t.Set(h, "h");
    for (uint32_t r = first; r < first + 5; ++r)
      for (uint32_t c = 0; c < 4; ++c) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c));
  };
  auto read = [](yctest::Doc& t) { return AutoFilterExtent(*t.d.S(t.sheet()), t.d.S(t.sheet())->autofilter->range); };
  auto clear = [](yctest::Doc& t, const char* a1) { t.d.ClearContents(t.sheet(), yctest::Doc::Range(a1)); };
  {  // rows 2:4 over a list in A5:D9 (Range("2:4").AutoFilter): A2:D9, A2:D4 once the list is cleared, A2:D5 with A5 typed
    yctest::Doc t;
    list(t, 4);
    REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{1, 0, 3, yc::core::kMaxCols - 1}));
    CHECK(read(t) == Rect{1, 0, 8, 3});
    clear(t, "A5:D9");
    CHECK(read(t) == Rect{1, 0, 3, 3});
    t.Set("A5", "x");
    CHECK(read(t) == Rect{1, 0, 4, 3});
    clear(t, "A5");
    t.d.ApplyAutoFilter(t.sheet());  // filtered again: the list it keeps is the one read
    CHECK(t.d.S(t.sheet())->autofilter->range == Rect{1, 0, 3, 3});
  }
  {  // the filter key over rows 2:4 gives its extent and the rows selected: row 7 cleared ends the list at row 6
    yctest::Doc t;
    list(t, 4);
    REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{1, 0, 8, 3}, true, 3));
    CHECK(read(t) == Rect{1, 0, 8, 3});
    clear(t, "A7:D7");
    CHECK(read(t) == Rect{1, 0, 5, 3});
    clear(t, "A5:A9");  // (a row with B:D left in it goes on)
    CHECK(read(t) == Rect{1, 0, 5, 3});
  }
  {  // A1:D3 over A1:D6 reads A1:D6 and A1:D3 once row 4 is cleared; the list from A1 keeps its end
    yctest::Doc t;
    list(t, 1);
    REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, 2, 3}));
    CHECK(read(t) == Rect{0, 0, 5, 3});
    clear(t, "A3:D3");  // (inside what it keeps: row 4 still goes on from it)
    CHECK(read(t) == Rect{0, 0, 5, 3});
    clear(t, "A4:D4");
    CHECK(read(t) == Rect{0, 0, 2, 3});
    yctest::Doc u;
    list(u, 1);
    REQUIRE(u.d.SetAutoFilter(u.sheet(), Rect{0, 0, 5, 3}));
    clear(u, "A2:D6");
    CHECK(read(u) == Rect{0, 0, 5, 3});
    u.Set("A7", "x");
    CHECK(read(u) == Rect{0, 0, 6, 3});
    clear(u, "A7");
    CHECK(read(u) == Rect{0, 0, 5, 3});
  }
  {  // the end it keeps moves with rows inserted above it and is saved with the workbook
    yctest::Doc t;
    list(t, 4);
    REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{1, 0, 3, yc::core::kMaxCols - 1}));
    t.d.InsertRows(t.sheet(), 2, 1);
    CHECK(t.d.S(t.sheet())->autofilter->base_end == 4);
    clear(t, "A6:D10");
    CHECK(read(t) == Rect{1, 0, 4, 3});
  }
}

TEST_CASE("macro_diff seed 717: a table made without headers gives its header row the formats of the row under it, its rules as rules of their own") {
  auto make = [](yctest::Doc& t, const Rect& fmt, const Rect& table) {
    for (uint32_t r = 0; r < 6; ++r)
      for (uint32_t c = 0; c < 4; ++c) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c));
    t.d.ModifyStyle(t.sheet(), fmt, [](yc::model::Style& s) { s.bold = true; });
    yc::model::CfRule cf;
    cf.type = yc::model::CfType::Expression;
    cf.formula1 = "=A1>2";
    cf.ranges = {fmt};
    t.d.AddCondFormat(t.sheet(), cf);
    yc::model::DvRule dv;
    dv.type = yc::model::DvType::WholeNumber;
    dv.formula1 = "1";
    dv.formula2 = "9";
    t.d.SetValidation(t.sheet(), fmt, dv);
    REQUIRE(t.d.AddTable(t.sheet(), table, false, "TableStyleMedium2") != 0);
  };
  auto bold = [](yctest::Doc& t, const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(p.row, p.col)).bold;
  };
  {  // A1:C4 formatted, the table over A1:C4: the header A1:C1 is bold, its rule $A$1:$C$1 apart from $A$2:$C$5, no validation
    yctest::Doc t;
    make(t, Rect{0, 0, 3, 2}, Rect{0, 0, 3, 2});
    CHECK(bold(t, "A1"));
    CHECK(bold(t, "C1"));
    CHECK_FALSE(bold(t, "D1"));
    const auto& rules = *t.d.S(t.sheet())->cond_formats;
    REQUIRE(rules.size() == 2);
    std::vector<Rect> got;
    for (const auto& r : rules) got.insert(got.end(), r.ranges.begin(), r.ranges.end());
    CHECK(std::count(got.begin(), got.end(), Rect{0, 0, 0, 2}) == 1);
    CHECK(std::count(got.begin(), got.end(), Rect{1, 0, 4, 2}) == 1);
    for (const auto& r : rules) {
      if (r.ranges.front() == Rect{0, 0, 0, 2}) CHECK(r.formula1 == "=A1>2");  // (written for its own first cell)
    }
    for (const auto& v : *t.d.S(t.sheet())->validations) {
      for (const Rect& x : v.ranges) CHECK_FALSE(x.Intersects(Rect{0, 0, 0, 2}));
    }
  }
  {  // A2:C2 formatted above a table over A3:C6: the header in row 3 takes row 3's plain look, not row 2's
    yctest::Doc t;
    make(t, Rect{1, 0, 1, 2}, Rect{2, 0, 5, 2});
    CHECK(bold(t, "A2"));
    CHECK_FALSE(bold(t, "A3"));
    REQUIRE(t.d.S(t.sheet())->cond_formats->size() == 1);
    CHECK(t.d.S(t.sheet())->cond_formats->front().ranges == std::vector<Rect>{Rect{1, 0, 1, 2}});
  }
}

TEST_CASE("macro_diff seed 717: a filter from a merged whole column goes as far as the used range") {
  yctest::Doc t;
  for (uint32_t r = 0; r < 6; ++r)
    for (uint32_t c = 0; c < 5; ++c) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c));
  REQUIRE(t.d.Merge(t.sheet(), Rect{0, 0, t.d.S(t.sheet())->row_limit - 1, 0}));
  // (the region of A1 is A:E, the merged cell holding a value all the way down)
  REQUIRE(t.d.SetAutoFilter(t.sheet(), Rect{0, 0, t.d.S(t.sheet())->row_limit - 1, 4}));
  CHECK(t.d.S(t.sheet())->autofilter->range == Rect{0, 0, 5, 4});
}

TEST_CASE("key_diff seed 16001: rows and columns a person inserts beside a list keep records, so Ctrl+End reaches them") {
  using yc::engine::LastCell;
  auto list = [](yctest::Doc& t) {
    for (uint32_t r = 0; r < 6; ++r)
      for (uint32_t c = 0; c < 4; ++c) t.Set(yc::core::CellA1(r, c).c_str(), std::to_string(r * 10 + c));
  };
  auto corner = [](yctest::Doc& t) {
    const auto p = LastCell(*t.d.S(t.sheet()));
    return yc::core::CellA1(p.row, p.col);
  };
  {  // row 7 under A1:D6: D7, the cells under A6:D6 showing what they showed
    yctest::Doc t;
    list(t);
    t.d.InsertRows(t.sheet(), 6, 1);
    CHECK(corner(t) == "D6");  // (the object model's Rows(7).Insert: no records)
    t.d.RecordInsertedLines(t.sheet(), true, 6, 1);
    CHECK(corner(t) == "D7");
    CHECK(t.d.S(t.sheet())->GetOwnStyle(6, 3) == yc::model::kStyleOwnNormal);
    CHECK(t.d.S(t.sheet())->GetOwnStyle(6, 4) == 0);
  }
  {  // column E beside it: E6; two rows: D8
    yctest::Doc t;
    list(t);
    t.d.InsertCols(t.sheet(), 4, 1);
    t.d.RecordInsertedLines(t.sheet(), false, 4, 1);
    CHECK(corner(t) == "E6");
    t.d.InsertRows(t.sheet(), 6, 2);
    t.d.RecordInsertedLines(t.sheet(), true, 6, 2);
    CHECK(corner(t) == "E8");
  }
  {  // a row farther down (row 8): no record; under a bold column, the record is the column's look
    yctest::Doc t;
    list(t);
    t.d.InsertRows(t.sheet(), 7, 1);
    t.d.RecordInsertedLines(t.sheet(), true, 7, 1);
    CHECK(corner(t) == "D6");
    t.d.ModifyStyle(t.sheet(), Rect{0, 1, t.d.S(t.sheet())->row_limit - 1, 1}, [](yc::model::Style& s) { s.bold = true; });
    t.d.InsertRows(t.sheet(), 6, 1);
    t.d.RecordInsertedLines(t.sheet(), true, 6, 1);
    const uint32_t id = t.d.S(t.sheet())->GetOwnStyle(6, 1);
    CHECK(id != 0);
    CHECK(t.d.wb().styles->Get(id).bold);
  }
  {  // a million rows under a full row: only the last of them takes records, at once
    yctest::Doc t;
    for (uint32_t c = 0; c < 2000; ++c) t.d.SetInput(t.sheet(), 0, c, "1");
    const uint32_t n = t.d.S(t.sheet())->row_limit - 2;
    t.d.InsertRows(t.sheet(), 1, n);
    t.d.RecordInsertedLines(t.sheet(), true, 1, n);
    CHECK(LastCell(*t.d.S(t.sheet())).row == n);
    CHECK(t.d.S(t.sheet())->GetOwnStyle(1, 0) == 0);
  }
}

TEST_CASE("key_diff seed 16001: a typed & shows the format its operands share, Range.Formula's none") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "Name");
  t.Set("B1", "Qty");
  t.Set("C1", "0.5");
  t.Set("D1", "Total");
  const uint32_t nf = t.d.wb_mut().styles.mut().InternString("0%");
  t.d.ModifyStyle(sh, yctest::Doc::Range("A1:C1"), [nf](yc::model::Style& s) { s.numfmt = nf; });
  auto fmt = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->NumberFormat(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(p.row, p.col)));
  };
  const std::pair<const char*, const char*> typed[] = {
      {"=A1&B1", "0%"}, {"=(A1&B1)", "0%"}, {"=A1&B1&C1", "0%"}, {"=SUM(C1)&B1", "0%"}, {"=A1&A1", "0%"},
      {"=A1&B1&D1", "General"}, {"=A1&\"x\"", "General"}, {"=-A1&B1", "General"}, {"=A1&B1+0", "General"}, {"=A1*B1", "General"},  // (two texts: #VALUE!)
      {"=A1&D1", "General"}};
  uint32_t row = 9;
  for (const auto& [f, want] : typed) {
    const std::string cell = "F" + std::to_string(++row);
    t.Set(cell.c_str(), f);
    INFO(f);
    CHECK(fmt(cell.c_str()) == want);
  }
  REQUIRE(t.d.SetInput(sh, 30, 6, "=A1&B1", nullptr, yc::engine::kSrcPython));  // (Range.Formula)
  CHECK(fmt("G31") == "General");
}

TEST_CASE("key_diff seed 16201: Fill Right over a dynamic array's column keeps its spill and copies its anchor") {
  // Ctrl+R over F1:G3 right of =SEQUENCE(3) in F1: G1 is =SEQUENCE(3) and spills, F1:F3 stay its spill (Excel 16,
  // measured by keys 2026-12-19); the line counted as changed took F2:F3 out of the spill and F1 showed #SPILL!
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("F1", "=SEQUENCE(3)");
  t.d.TakeChanges();
  t.d.FillRight(sh, yctest::Doc::Range("F1:G3"));
  t.d.Recalc();
  CHECK(t.T("F1") == "1");
  CHECK(t.T("F3") == "3");
  CHECK(t.F("G1") == "=SEQUENCE(3)");
  CHECK(t.T("G3") == "3");
  REQUIRE(t.d.S(sh)->spills->size() == 2);
  for (const auto& [k, sp] : *t.d.S(sh)->spills) CHECK(sp.rect.Rows() == 3);
}

TEST_CASE("feature walks f9-33, f5-8: Ctrl+arrow and End stop at a table's edge and on an empty totals cell (Excel 16, measured 2026-12-10)") {
  using yc::engine::CtrlJump;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "k");
  t.Set("B1", "v");
  t.Set("C1", "w");
  for (const char* a : {"A2", "B2", "C2", "A3", "B3", "C3"}) t.Set(a, "1");
  for (const char* a : {"A4", "B4", "C4"}) t.Set(a, "2");
  std::string err;
  const uint32_t id = t.d.AddTable(sh, yc::core::Rect{0, 0, 2, 1}, true, "TableStyleMedium2", &err);  // A1:B3
  const auto& s = *t.d.S(sh);
  CHECK(CtrlJump(s, 0, 0, false, 1) == 1);   // A1 right: B1
  CHECK(CtrlJump(s, 0, 0, true, 1) == 2);    // A1 down: A3
  CHECK(CtrlJump(s, 0, 2, false, -1) == 1);  // C1 left: B1
  CHECK(CtrlJump(s, 3, 0, true, -1) == 2);   // A4 up: A3
  CHECK(CtrlJump(s, 1, 0, false, 1) == 1);   // A2 right: B2
  CHECK(CtrlJump(s, 1, 1, true, 1) == 2);    // B2 down: B3
  // an empty totals cell stops a walk up from under it, and from it the walk goes on into the data
  yctest::Doc u;
  const uint32_t s2 = u.sheet();
  u.Set("A1", "Name");
  u.Set("B1", "Qty");
  for (int r = 2; r <= 4; ++r) {
    u.Set(("A" + std::to_string(r)).c_str(), "x");
    u.Set(("B" + std::to_string(r)).c_str(), std::to_string(r));
  }
  const uint32_t id2 = u.d.AddTable(s2, yc::core::Rect{0, 0, 3, 1}, true, "TableStyleMedium2", &err);
  REQUIRE(u.d.UpdateTable(s2, id2, [](yc::model::Table& x) { x.totals = true; }));
  REQUIRE(u.d.SetTableTotal(s2, id2, 1, 0, ""));  // B5 empty
  REQUIRE(u.F("B5").empty());
  const auto& s2s = *u.d.S(s2);
  CHECK(CtrlJump(s2s, 6, 1, true, -1) == 4);  // B7 up: B5, the empty totals cell
  CHECK(CtrlJump(s2s, 4, 1, true, -1) == 3);  // B5 up: B4
  // a filled totals cell is part of the table's block: A2 down goes on into A5's label (key case 8312)
  REQUIRE(!s2s.IsEmptyCell(4, 0));
  CHECK(CtrlJump(s2s, 1, 0, true, 1) == 4);  // A2 down: A5
  CHECK(CtrlJump(s2s, 1, 1, true, 1) == 3);  // B2 down: B4, the last data row above the empty totals cell (Excel 16, measured by keys: finder f17-25)
  (void)id;
}

TEST_CASE("finder f18-10: Go To Special joins neighbouring rules' cells into one area") {
  // Excel 16 (measured 2026-12-12): validations on G2:G5 and H2:H5 are $G$2:$H$5
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  yc::model::DvRule dv;
  dv.type = yc::model::DvType::Decimal;
  dv.formula1 = "0";
  t.d.SetValidation(sh, yctest::Doc::Range("G2:G5"), dv);
  dv.formula1 = "5";
  t.d.SetValidation(sh, yctest::Doc::Range("H2:H5"), dv);
  const auto got = yc::engine::SpecialCells(*t.d.S(sh), yctest::Doc::Range("A1:J9"), yc::engine::Special::AllValidation);
  CHECK(got == std::vector<Rect>{yctest::Doc::Range("G2:H5")});
}

TEST_CASE("An AutoFilter beside a table takes the list without the table's columns (macro_diff seed 713)") {
  // Excel 16, measured 2026-12-18: A3 beside a table in C1:D6 filters A1:B6; F5 right of a table in A1:C5 whose old
  // rows stand in A6:C7 filters D1:F6, neither over the table nor down its columns
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* grid[6][5] = {{"h1", "h2", "h3", "h4", ""}, {"b", "3", "1.5", "x", "=B2*2"}, {"a", "1", "2.5", "", "=B3*2"},
                            {"c", "2", "", "y", "=B4*2"}, {"a", "5", "4.5", "z", "=B5*2"}, {"d", "4", "5.5", "x", "=B6*2"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 5; ++c) {
      if (*grid[r][c]) t.d.SetInput(sh, r, c, grid[r][c]);
    }
  }
  REQUIRE(t.d.AddTable(sh, Rect{0, 2, 5, 3}, true, "TableStyleMedium2"));
  CHECK(yc::engine::FilterListAround(*t.d.wb().styles, *t.d.S(sh), 2, 0) == Rect{0, 0, 5, 1});
  yctest::Doc u;
  const uint32_t su = u.sheet();
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 5; ++c) {
      if (*grid[r][c]) u.d.SetInput(su, r, c, grid[r][c]);
    }
  }
  u.Set("A7", "q");  // a row of the list's left neighbour under the table
  u.Set("C7", "5.5");
  u.Set("F5", "=1");
  REQUIRE(u.d.AddTable(su, Rect{0, 0, 4, 2}, true, "TableStyleMedium2"));
  const Rect list = yc::engine::FilterListAround(*u.d.wb().styles, *u.d.S(su), 4, 5);
  CHECK(list == Rect{0, 3, 5, 5});
  CHECK(yc::engine::AutoFilterExtent(*u.d.S(su), list) == Rect{0, 3, 5, 5});
}

TEST_CASE("A list around an emptied cell keeps the merged cells it holds whole (macro_diff seed 715)") {
  // Excel 16, measured 2026-12-18: C2:F3 merged over a list in A1:E6, A1 emptied: Range("A1").AutoFilter filters A1:F6,
  // the merged cell's value in C2 holding F2:F3 too; the list was cut to E, the last column a cell of its own held
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* grid[6][5] = {{"h1", "h2", "h3", "h4", ""}, {"b", "3", "1.5", "x", "=B2*2"}, {"a", "1", "2.5", "", "=B3*2"},
                            {"c", "2", "", "y", "=B4*2"}, {"a", "5", "4.5", "z", "=B5*2"}, {"d", "4", "5.5", "x", "=B6*2"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 5; ++c) {
      if (*grid[r][c]) t.d.SetInput(sh, r, c, grid[r][c]);
    }
  }
  REQUIRE(t.d.Merge(sh, yctest::Doc::Range("C2:F3")));
  t.d.ClearContents(sh, yctest::Doc::Range("A1"));
  CHECK(yc::engine::ListRegion(*t.d.wb().styles, *t.d.S(sh), 0, 0) == yctest::Doc::Range("A1:F6"));
  CHECK(yc::engine::FilterListAround(*t.d.wb().styles, *t.d.S(sh), 0, 0) == yctest::Doc::Range("A1:F6"));
}

TEST_CASE("key_diff seed 16401: a row a table grows by takes the number format its calculated column was typed with") {
  // Excel 16 (measured by keys 2026-12-19): =D$3 typed into General D4 of a table makes D a calculated column, and
  // 12.5% or 1 1/2 typed under the table then is General; typed in a 0% D4, 7 under it is 0%. A table made over formulas
  // already there keeps what is typed under it (12.5% is 0.00%)
  auto numfmt = [](yctest::Doc& t, const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->NumberFormat(t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(p.row, p.col)));
  };
  auto table = [](yctest::Doc& t, bool formulas) {
    const char* rows[] = {"Name", "Qty", "Price", "Total"};
    for (int c = 0; c < 4; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + "1").c_str(), rows[c]);
    for (int r = 2; r <= 6; ++r) {
      t.Set(("A" + std::to_string(r)).c_str(), "x" + std::to_string(r));
      t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r * 10));
      t.Set(("C" + std::to_string(r)).c_str(), "2");
      if (formulas) t.Set(("D" + std::to_string(r)).c_str(), "=B" + std::to_string(r) + "*C" + std::to_string(r));
    }
    std::string err;
    REQUIRE(t.d.AddTable(t.sheet(), yc::core::Rect{0, 0, 5, 3}, true, "TableStyleMedium2", &err) != 0);
  };
  // typed as a person types: the entry, then the table's growth as a step of its own (sheet_actions' CommitEdit)
  auto typed = [](yctest::Doc& t, const char* a1, const std::string& text) {
    const auto p = yctest::Doc::P(a1);
    t.d.defer_table_growth = true;
    t.d.Begin("e");
    REQUIRE(t.d.SetInput(t.sheet(), p.row, p.col, text));
    t.d.Commit();
    t.d.defer_table_growth = false;
    t.d.Begin("g");
    t.d.GrowDeferredTables();
    t.d.Commit();
    t.d.Recalc();
  };
  {
    yctest::Doc t;
    table(t, true);
    t.Set("D4", "=D$3");
    CHECK(t.F("D2") == "=D$3");
    typed(t, "D7", "12.5%");
    CHECK(t.d.S(t.sheet())->tables->front().range.r1 == 6);
    CHECK(t.V("D7").AsDouble() == 0.125);
    CHECK(numfmt(t, "D7") == "General");
    typed(t, "D8", "1 1/2");
    CHECK(numfmt(t, "D8") == "General");
    // kept through a save and an open
    auto back = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
    REQUIRE(back.ok);
    CHECK(back.wb.sheets[0]->tables->front().columns[3].data_format == "General");
  }
  {
    yctest::Doc t;
    table(t, true);
    t.d.ModifyStyle(t.sheet(), yctest::Doc::Range("D4"), [&](yc::model::Style& x) { x.numfmt = t.d.wb_mut().styles.mut().InternString("0%"); });
    t.Set("D4", "=D$3");
    CHECK(numfmt(t, "D2") == "0%");
    typed(t, "D7", "7");
    CHECK(t.V("D7").AsDouble() == 7);
    CHECK(numfmt(t, "D7") == "0%");
  }
  {
    yctest::Doc t;
    table(t, true);
    typed(t, "D7", "12.5%");
    CHECK(numfmt(t, "D7") == "0.00%");
  }
}

TEST_CASE("key_diff seed 16501: the row Tab adds in a table's last cell takes what each column's rows share") {
  // Excel 16 (measured by keys and through the object model 2026-12-19): 0% on D6 alone, Tab in the last cell, and D7 is
  // General; bold B2:B6 make B7 bold. ListRows.Add takes the row above's (D7 0%, B7 bold from B6 alone)
  auto make = [](yctest::Doc& t) {
    t.Set("A1", "Name");
    t.Set("B1", "Qty");
    t.Set("C1", "Total");
    for (int r = 2; r <= 6; ++r) {
      t.Set(("A" + std::to_string(r)).c_str(), "x");
      t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r));
      t.Set(("C" + std::to_string(r)).c_str(), "=B" + std::to_string(r) + "*2");
    }
    std::string err;
    const uint32_t id = t.d.AddTable(t.sheet(), yc::core::Rect{0, 0, 5, 2}, true, "TableStyleMedium2", &err);
    REQUIRE(id != 0);
    const uint32_t pct = t.d.wb_mut().styles.mut().InternString("0%");
    t.d.ModifyStyle(t.sheet(), yctest::Doc::Range("C6"), [pct](yc::model::Style& x) { x.numfmt = pct; });
    t.d.ModifyStyle(t.sheet(), yctest::Doc::Range("B2:B6"), [](yc::model::Style& x) { x.bold = true; });
    return id;
  };
  auto style = [](yctest::Doc& t, const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(p.row, p.col));
  };
  {
    yctest::Doc t;
    const uint32_t id = make(t);
    REQUIRE(t.d.TableInsertRow(t.sheet(), id, -1, true));
    CHECK(t.F("C7") == "=B7*2");
    CHECK(t.d.wb().styles->NumberFormat(style(t, "C7")) == "General");
    CHECK(style(t, "B7").bold);
  }
  {
    yctest::Doc t;
    const uint32_t id = make(t);
    REQUIRE(t.d.TableInsertRow(t.sheet(), id, -1));
    CHECK(t.d.wb().styles->NumberFormat(style(t, "C7")) == "0%");
    CHECK(style(t, "B7").bold);
  }
}

TEST_CASE("key_diff seed 17201: columns inserted at A take the look of a run of columns to the sheet's edge") {
  const uint32_t last = yc::core::kMaxCols - 1;
  auto bold_col = [](yctest::Doc& t, uint32_t c) {
    const auto& st = t.d.S(t.sheet())->col_styles;
    const auto it = st->find(c);
    return it != st->end() && t.d.wb().styles->Get(it->second).bold;
  };
  {  // G:XFD hidden: a column inserted at A is hidden, three at A all three, one at B none
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.HideCols(sh, 6, last, true);
    t.d.InsertCols(sh, 0, 1);
    CHECK(t.d.S(sh)->cols->IsHidden(0));
    CHECK_FALSE(t.d.S(sh)->cols->IsHidden(1));
    CHECK(t.d.S(sh)->cols->IsHidden(7));
    t.d.InsertCols(sh, 1, 1);
    CHECK_FALSE(t.d.S(sh)->cols->IsHidden(1));
    yctest::Doc u;
    u.d.HideCols(u.sheet(), 6, last, true);
    u.d.InsertCols(u.sheet(), 0, 3);
    for (uint32_t c = 0; c < 3; ++c) CHECK(u.d.S(u.sheet())->cols->IsHidden(c));
    CHECK_FALSE(u.d.S(u.sheet())->cols->IsHidden(3));
  }
  {  // XFC:XFD hidden, or XFC alone: a run no longer than the columns before it gives nothing
    yctest::Doc t;
    t.d.HideCols(t.sheet(), last - 1, last, true);
    t.d.InsertCols(t.sheet(), 0, 1);
    CHECK_FALSE(t.d.S(t.sheet())->cols->IsHidden(0));
  }
  {  // G:XFD bold: the new A is bold; XFD bold alone gives nothing
    yctest::Doc t;
    t.d.ModifyStyle(t.sheet(), Rect{0, 6, t.d.S(t.sheet())->row_limit - 1, last}, [](yc::model::Style& s) { s.bold = true; });
    t.d.InsertCols(t.sheet(), 0, 1);
    CHECK(bold_col(t, 0));
    yctest::Doc u;
    u.d.ModifyStyle(u.sheet(), Rect{0, last, u.d.S(u.sheet())->row_limit - 1, last}, [](yc::model::Style& s) { s.bold = true; });
    u.d.InsertCols(u.sheet(), 0, 1);
    CHECK_FALSE(bold_col(u, 0));
  }
  {  // rows 9:1048576 hidden: a row inserted at 1 isn't (rows aren't columns, measured)
    yctest::Doc t;
    t.d.HideRows(t.sheet(), 8, t.d.S(t.sheet())->row_limit - 1, true);
    t.d.InsertRows(t.sheet(), 0, 1);
    CHECK_FALSE(t.d.S(t.sheet())->rows->IsHidden(0));
  }
}

TEST_CASE("macro_diff seed 803: a filter from one cell takes the second row for the header when only it differs from the row under it") {
  // Excel 16, measured 2026-12-21 by the object model and by keys (Ctrl+Shift+L)
  auto list = [](std::vector<std::vector<const char*>> g, uint32_t at = 0) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (uint32_t r = 0; r < g.size(); ++r) {
      for (uint32_t c = 0; c < g[r].size(); ++c) {
        if (*g[r][c]) t.d.SetInput(sh, at + r, c, g[r][c]);
      }
    }
    return yc::engine::FilterListAround(*t.d.wb().styles, *t.d.S(sh), at, 0);
  };
  CHECK(list({{"a", "1"}, {"b", "2"}, {"c", "x"}, {"d", "4"}}) == yctest::Doc::Range("A2:B4"));
  CHECK(list({{"a", "1"}, {"b", "2"}, {"c", "x"}, {"d", "4"}}, 4) == yctest::Doc::Range("A6:B8"));
  CHECK(list({{"a", "1"}, {"b", "2"}, {"c", "TRUE"}, {"d", "4"}}) == yctest::Doc::Range("A2:B4"));
  CHECK(list({{"", "1"}, {"b", "2"}, {"c", "x"}, {"d", "4"}}) == yctest::Doc::Range("A2:B4"));  // a blank matches any kind
  CHECK(list({{"a", "1"}, {"b", "x"}, {"c", "3"}, {"d", "4"}}) == yctest::Doc::Range("A1:B4"));
  CHECK(list({{"a", "1"}, {"b", "2"}, {"c", "3"}, {"d", "x"}}) == yctest::Doc::Range("A1:B4"));
  CHECK(list({{"a", "1"}, {"b", ""}, {"c", "x"}, {"d", "4"}}) == yctest::Doc::Range("A1:B4"));
  CHECK(list({{"1", "2"}, {"3", "4"}, {"5", "6"}, {"7", "8"}}) == yctest::Doc::Range("A1:B4"));
  CHECK(list({{"x", "y"}, {"1", "2"}, {"3", "4"}}) == yctest::Doc::Range("A1:B3"));
  CHECK(list({{"a", "1"}, {"b", "2"}}) == yctest::Doc::Range("A1:B2"));
  // text over a number moves nothing (key case 7906), nor does a constant over a formula in the first two rows (14704)
  CHECK(list({{"1", ""}, {"5", "ab"}, {"", "1000"}, {"9", ""}}) == yctest::Doc::Range("A1:B4"));
  CHECK(list({{"1", "4"}, {"5", "=A1"}, {"t", ""}, {"9", ""}}) == yctest::Doc::Range("A1:B4"));
}

TEST_CASE("macro_diff seed 804: Remove All takes a SUBTOTAL row out of the list's first row too") {
  // Excel 16, measured 2026-12-21: a total above the header (B1 =SUBTOTAL(9,B3:B7) over A2:C7) and a header that holds
  // one go with the subtotals, at Remove All and at Subtotal's Replace; a sort's removal starts under the header
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* grid[6][3] = {{"h1", "h2", "h3"}, {"b", "3", "1.5"}, {"a", "1", "2.5"}, {"a", "2", "4"}, {"c", "5", "4.5"}, {"d", "4", "5.5"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, r + 1, c, grid[r][c]);
  }
  t.Set("B1", "=SUBTOTAL(9,B3:B7)");
  CHECK(t.d.RemoveSubtotal(sh, yctest::Doc::Range("A1:C7"), true) == 1);
  CHECK(t.T("A1") == "h1");
  CHECK(t.T("B2") == "3");
  // without the first row (a sort's) it stays
  t.Set("C1", "=SUBTOTAL(9,C2:C6)");
  CHECK(t.d.RemoveSubtotal(sh, yctest::Doc::Range("A1:C6")) == 0);
  CHECK(t.F("C1") == "=SUBTOTAL(9,C2:C6)");
}

TEST_CASE("rows added under a filtered list stay in it when a column is inserted") {
  // Excel 16, measured 2026-12-23: a row under the filter's list stays in it when it holds something left of the column
  // inserted (A7 for one at B; B7 for one at C), and is left out otherwise
  for (const auto& [cell, at, last] : std::vector<std::tuple<const char*, uint32_t, uint32_t>>{{"A7", 1, 6}, {"A7", 2, 6}, {"B7", 2, 6}, {"B7", 1, 5}, {"C7", 2, 5}}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (int r = 1; r <= 6; ++r) {
      for (const char* c : {"A", "B", "C", "D"}) t.Set((c + std::to_string(r)).c_str(), std::to_string(r));
    }
    REQUIRE(t.d.SetAutoFilter(sh, yctest::Doc::Range("A1:D6")));
    t.Set(cell, "5");
    t.d.InsertCols(sh, at, 1);
    CHECK(yc::engine::AutoFilterExtent(*t.d.S(sh), t.d.S(sh)->autofilter->range).r1 == last);
  }
}
