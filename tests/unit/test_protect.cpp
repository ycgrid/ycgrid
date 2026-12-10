// SPDX-License-Identifier: Apache-2.0
// Sheet and workbook protection
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "io/ycg.h"

using yc::core::Rect;

TEST_CASE("password hash matches Excel") {
  CHECK(yc::model::ProtectionHash("password") == 0x83AF);
  CHECK(yc::model::ProtectionHash("") == 0);
}

TEST_CASE("protected sheets refuse changes to locked cells") {
  yctest::Doc t;
  t.Set("A1", "1");
  t.d.ModifyStyle(t.sheet(), Rect::Cell(1, 0), [](yc::model::Style& s) { s.locked = false; });  // A2 is unlocked
  yc::model::SheetProtection p;
  p.insert_rows = true;
  REQUIRE(t.d.ProtectSheet(t.sheet(), p, "pw"));
  const uint32_t b0 = t.d.protect_blocks();
  CHECK_FALSE(t.Set("A1", "2"));
  CHECK(t.N("A1") == 1);
  CHECK(t.d.protect_blocks() == b0 + 1);
  CHECK(t.Set("A2", "5"));
  CHECK(t.N("A2") == 5);
  t.d.ModifyStyle(t.sheet(), Rect::Cell(0, 0), [](yc::model::Style& s) { s.bold = true; });  // formatting not allowed
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(0, 0)).bold);
  t.d.DeleteCols(t.sheet(), 0, 1);
  CHECK(t.N("A1") == 1);
  t.d.InsertRows(t.sheet(), 0, 1);  // allowed
  CHECK(t.N("A2") == 1);
  // Python with UserInterfaceOnly
  t.d.wb_mut().sheets[0].mut().protection.mut().ui_only = true;
  t.d.python_call = true;
  CHECK(t.Set("A2", "9"));
  t.d.python_call = false;
  // allow edit ranges: open without a password, or after unlocking
  const std::vector<yc::model::AllowEditRange> ranges = {{"open", Rect::Cell(5, 0), 0}, {"secret", Rect::Cell(6, 0), yc::model::ProtectionHash("k")}};
  // changed while the sheet is unprotected only (Excel 16, measured 2026-12-10; feature walk f9-25: code opened locked
  // cells without the password)
  CHECK_FALSE(t.d.SetAllowEditRanges(t.sheet(), ranges));
  CHECK(t.d.S(t.sheet())->protection->ranges.empty());
  CHECK_FALSE(t.Set("A6", "6"));
  REQUIRE(t.d.UnprotectSheet(t.sheet(), "pw"));
  CHECK(t.d.SetAllowEditRanges(t.sheet(), ranges));
  REQUIRE(t.d.ProtectSheet(t.sheet(), p, "pw"));
  CHECK(t.Set("A6", "6"));
  CHECK_FALSE(t.Set("A7", "7"));
  CHECK(t.d.block_range() == 1);
  CHECK_FALSE(t.d.UnlockEditRange(t.sheet(), 1, "x"));
  CHECK(t.d.UnlockEditRange(t.sheet(), 1, "k"));
  CHECK(t.Set("A7", "7"));
  // saved
  auto res = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(res.ok);
  const auto& pr = *res.wb.sheets[0]->protection;
  CHECK(pr.on);
  CHECK(pr.insert_rows);
  CHECK_FALSE(pr.ui_only);  // not saved, like Excel
  CHECK(pr.ranges.size() == 2);
  // unprotect
  CHECK_FALSE(t.d.UnprotectSheet(t.sheet(), "nope"));
  CHECK(t.d.UnprotectSheet(t.sheet(), "pw"));
  CHECK(t.Set("A1", "3"));
}

TEST_CASE("feature walk f9-4: Delete Columns on a protected sheet that allows it takes only columns of unlocked cells") {
  // Excel 16, measured 2026-12-10: with AllowDeletingColumns, deleting a column of locked cells is refused, with data
  // or without; a column unlocked before protecting is deleted
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const char* a : {"A1", "B1", "C1", "A3", "B3", "C3"}) t.Set(a, "15");
  t.Set("I1", "x");
  t.d.ModifyStyle(sh, Rect{0, 7, yc::core::kMaxRows - 1, 7}, [](yc::model::Style& s) { s.locked = false; });  // H:H
  yc::model::SheetProtection p;
  p.delete_columns = true;
  REQUIRE(t.d.ProtectSheet(sh, p, ""));
  t.d.DeleteCols(sh, 1, 1);  // B: locked, with data
  CHECK(t.N("B1") == 15);
  CHECK(t.N("C1") == 15);
  t.d.DeleteCols(sh, 6, 1);  // G: locked, empty
  CHECK(t.T("I1") == "x");
  t.d.DeleteCols(sh, 7, 1);  // H: every cell unlocked
  CHECK(t.T("H1") == "x");
}

TEST_CASE("feature walk f9-3: a protected sheet keeps what protects its cells, and clears the formats of unlocked cells only") {
  // Excel 16, measured 2026-12-10: with AllowFormattingCells, Range.Locked and FormulaHidden raise (unlocked cells too),
  // Bold goes through, ClearFormats raises on a locked cell and clears an unlocked one; without it ClearFormats of an
  // unlocked cell goes through too
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto style = [&](const char* a1) {
    const auto p = yctest::Doc::Range(a1);
    return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(p.r0, p.c0));
  };
  t.Set("A1", "1");
  t.Set("B1", "=A1");
  t.d.ModifyStyle(sh, yctest::Doc::Range("C1:C2"), [](yc::model::Style& s) { s.locked = false; });
  t.d.ModifyStyle(sh, yctest::Doc::Range("A1:C2"), [](yc::model::Style& s) { s.bold = true; });
  yc::model::SheetProtection p;
  p.format_cells = true;
  REQUIRE(t.d.ProtectSheet(sh, p, ""));
  t.d.ModifyStyle(sh, yctest::Doc::Range("B1"), [](yc::model::Style& s) { s.locked = false; });
  CHECK(style("B1").locked);
  CHECK_FALSE(t.Set("B1", "7"));
  CHECK(t.F("B1") == "=A1");
  t.d.ModifyStyle(sh, yctest::Doc::Range("C1"), [](yc::model::Style& s) { s.hidden = true; });
  CHECK_FALSE(style("C1").hidden);
  t.d.ModifyStyle(sh, yctest::Doc::Range("C1"), [](yc::model::Style& s) { s.locked = true; });
  CHECK_FALSE(style("C1").locked);
  t.d.ModifyStyle(sh, yctest::Doc::Range("A2"), [](yc::model::Style& s) { s.italic = true; });  // a format: allowed
  CHECK(style("A2").italic);
  t.d.ClearFormats(sh, yctest::Doc::Range("A1"));
  CHECK(style("A1").bold);
  t.d.ClearFormats(sh, yctest::Doc::Range("C1"));
  CHECK_FALSE(style("C1").bold);
  REQUIRE(t.d.UnprotectSheet(sh, ""));
  REQUIRE(t.d.ProtectSheet(sh, yc::model::SheetProtection{}, ""));
  t.d.ClearFormats(sh, yctest::Doc::Range("C2"));
  CHECK_FALSE(style("C2").bold);
}

TEST_CASE("protected workbook structure") {
  yctest::Doc t;
  REQUIRE(t.d.ProtectWorkbook("w", true, false));
  CHECK(t.d.AddSheet("X") == 0);
  CHECK_FALSE(t.d.RenameSheet(t.sheet(), "Y"));
  CHECK(t.d.wb().sheets.size() == 1);
  auto res = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(res.ok);
  CHECK(res.wb.protect_structure);
  CHECK_FALSE(t.d.UnprotectWorkbook("bad"));
  CHECK(t.d.UnprotectWorkbook("w"));
  CHECK(t.d.AddSheet("X") != 0);
}

TEST_CASE("a fill into a protected sheet is refused whole when any cell it writes is locked (Excel 16, measured)") {
  // measured 2026-11-15: A1:A2 filled to A1:A5 with A1:A3 unlocked raises and leaves A3 empty; with A1:A5 unlocked
  // it fills A5
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("A2", "2");
  t.Set("B1", "1");
  t.Set("B2", "2");
  t.d.ModifyStyle(sh, yctest::Doc::Range("A1:A3"), [](yc::model::Style& s) { s.locked = false; });
  t.d.ModifyStyle(sh, yctest::Doc::Range("B1:B5"), [](yc::model::Style& s) { s.locked = false; });
  yc::model::SheetProtection p;
  REQUIRE(t.d.ProtectSheet(sh, p, ""));
  t.d.AutoFill(sh, yctest::Doc::Range("A1:A2"), yctest::Doc::Range("A1:A5"));
  t.d.AutoFill(sh, yctest::Doc::Range("B1:B2"), yctest::Doc::Range("B1:B5"));
  t.d.Recalc();
  CHECK(t.V("A3").IsEmpty());
  CHECK(t.T("B5") == "5");
}

TEST_CASE("an unlocked cell of a protected sheet takes the format its entry carries") {
  // Excel 16 (measured 2026-11-29, excel_diff's protected state): 2026/1/5 typed into an unlocked cell is a date and
  // 12.5% a percent, though the sheet doesn't allow Format Cells. YCGrid stored 46027 in General and refused the format
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.ModifyStyle(sh, Rect{0, 1, 9, 2}, [](yc::model::Style& s) { s.locked = false; });  // B1:C10
  REQUIRE(t.d.ProtectSheet(sh, yc::model::SheetProtection{}, ""));
  const uint32_t b0 = t.d.protect_blocks();
  auto code = [&](uint32_t r, uint32_t c) { return std::string(t.d.wb().styles->NumberFormat(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)))); };
  CHECK(t.Set("B2", "2026/1/5"));
  CHECK(t.N("B2") == 46027);
  CHECK(code(1, 1) != "General");
  CHECK(t.Set("C3", "12.5%"));
  CHECK(code(2, 2).find('%') != std::string::npos);
  CHECK(t.d.protect_blocks() == b0);
  // the sheet's own Format Cells stays refused, and a locked cell takes neither the entry nor its format
  t.d.ModifyStyle(sh, Rect::Cell(1, 1), [](yc::model::Style& s) { s.bold = true; });
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1, 1)).bold);
  CHECK_FALSE(t.Set("A2", "2026/1/5"));
  CHECK(code(1, 0) == "General");
}
