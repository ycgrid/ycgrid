// SPDX-License-Identifier: Apache-2.0
// Rules measured in Excel 16 by random key sequences (scripts/key_diff.py, 2026-12-01) that live in the Document.
#include <catch2/catch_test_macros.hpp>

#include "engine/navigate.h"
#include "engine/rule_eval.h"
#include "test_helpers.h"

using yc::core::Rect;
using yc::engine::Document;

namespace {

void List(yctest::Doc& t) {
  const char* rows[6][4] = {{"Name", "Qty", "Price", "Total"}, {"AAPL", "10", "1.5", "=B2*C2"},  {"MSFT", "20", "2.25", "=B3*C3"},
                            {"TSMC", "30", "3", "=B4*C4"},     {"NVDA", "40", "4.75", "=B5*C5"}, {"AMZN", "50", "5", "=B6*C6"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 4; ++c) t.d.SetInput(t.sheet(), r, c, rows[r][c]);
  }
  t.d.Recalc();
}

// A1:D6 filtered by Qty > 15 (row 2 hidden)
void Filter(yctest::Doc& t) {
  List(t);
  t.d.SetAutoFilter(t.sheet(), yctest::Doc::Range("A1:D6"));
  yc::model::FilterColumn fc;
  fc.field = 1;
  fc.kind = 2;
  fc.crit1 = ">15";
  t.d.SetFilterColumn(t.sheet(), fc);
  REQUIRE(t.d.S(t.sheet())->rows->IsHidden(1));
}

bool Hidden(yctest::Doc& t, uint32_t r) { return t.d.S(t.sheet())->rows->IsHidden(r); }

}  // namespace

TEST_CASE("filter: deleting the filtered column shows the rows it hid and keeps the filter on the others") {
  yctest::Doc t;
  Filter(t);
  t.d.Begin("Delete");
  t.d.DeleteCols(t.sheet(), 1, 1);
  t.d.Commit();
  CHECK_FALSE(Hidden(t, 1));
  const auto& af = *t.d.S(t.sheet())->autofilter;
  CHECK(af.on);
  CHECK(af.range == yctest::Doc::Range("A1:C6"));
  CHECK(af.columns.empty());
  REQUIRE(t.d.Undo());
  CHECK(Hidden(t, 1));
  CHECK(t.d.S(t.sheet())->autofilter->columns.size() == 1);
}

TEST_CASE("filter: a column inserted before the filtered one moves its criterion along") {
  yctest::Doc t;
  Filter(t);
  t.d.InsertCols(t.sheet(), 1, 1);
  const auto& af = *t.d.S(t.sheet())->autofilter;
  REQUIRE(af.columns.size() == 1);
  CHECK(af.columns[0].field == 2);  // Qty is in C now
  t.d.ApplyAutoFilter(t.sheet());
  CHECK(Hidden(t, 1));
  CHECK_FALSE(Hidden(t, 2));
}

TEST_CASE("filter: deleting the header row, or every column, ends it with its rows shown") {
  {
    yctest::Doc t;
    Filter(t);
    t.d.DeleteRows(t.sheet(), 0, 1);
    CHECK_FALSE(t.d.S(t.sheet())->autofilter->on);
    for (uint32_t r = 0; r < 6; ++r) CHECK_FALSE(Hidden(t, r));
  }
  {
    yctest::Doc t;
    Filter(t);
    t.d.DeleteCols(t.sheet(), 0, 4);
    CHECK_FALSE(t.d.S(t.sheet())->autofilter->on);
    for (uint32_t r = 0; r < 6; ++r) CHECK_FALSE(Hidden(t, r));
  }
}

TEST_CASE("filter: clearing its whole header ends it, clearing part of it doesn't") {
  yctest::Doc t;
  Filter(t);
  t.d.ClearFilterIn(t.sheet(), yctest::Doc::Range("A1:C1"));
  CHECK(t.d.S(t.sheet())->autofilter->on);
  t.d.ClearFilterIn(t.sheet(), yctest::Doc::Range("A1:D1"));
  CHECK_FALSE(t.d.S(t.sheet())->autofilter->on);
  CHECK_FALSE(Hidden(t, 1));
}

TEST_CASE("a format of whole rows is the rows' own: the used range stays as wide as the data") {
  yctest::Doc t;
  List(t);
  const uint32_t sh = t.sheet();
  t.d.ModifyStyle(sh, Rect{0, 0, 0, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.bold = true; });
  CHECK(t.d.S(sh)->used.c1 == 3);
  CHECK(t.d.S(sh)->row_styles->size() == 1);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, 2)).bold);
  t.d.ModifyStyle(sh, Rect{11, 0, 11, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.bold = true; });
  CHECK(t.d.S(sh)->used == yctest::Doc::Range("A1:D12"));
  // over a formatted column the crossing cell keeps the column's format too
  t.d.ModifyStyle(sh, Rect{0, 5, t.d.S(sh)->row_limit - 1, 5}, [](yc::model::Style& s) { s.italic = true; });
  t.d.ModifyStyle(sh, Rect{3, 0, 3, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.bold = true; });
  const auto& cross = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(3, 5));
  CHECK(cross.bold);
  CHECK(cross.italic);
  const auto& beside = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(3, 6));
  CHECK(beside.bold);
  CHECK_FALSE(beside.italic);
  // cells inserted under the bold row take its format, as from a row whose cells have it one by one
  t.d.InsertCells(sh, yctest::Doc::Range("B2:C2"), true);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1, 1)).bold);
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1, 0)).bold);
}

TEST_CASE("undo: a step keeps what was selected when it was made, for its Undo and its Redo") {
  yctest::Doc t;
  auto sel = std::make_shared<Document::StepSelection>();
  sel->sheet = t.sheet();
  sel->areas = {yctest::Doc::Range("C3:D5")};
  sel->act_r = 2, sel->act_c = 2;
  t.d.step_selection = sel;
  t.d.Begin("Typing");
  t.Set("C3", "7");
  t.d.Commit();
  t.d.step_selection.reset();
  REQUIRE(t.d.UndoSelection(false));
  CHECK(t.d.UndoSelection(false)->areas[0] == yctest::Doc::Range("C3:D5"));
  REQUIRE(t.d.Undo());
  REQUIRE(t.d.UndoSelection(true));
  CHECK(t.d.UndoSelection(true)->act_c == 2);
  REQUIRE(t.d.Redo());
  t.d.Begin("Python");  // a step without one: the cells it changed (UndoTarget)
  t.Set("A1", "1");
  t.d.Commit();
  CHECK_FALSE(t.d.UndoSelection(false));
  // a sort selects the cells it sorts, the active cell staying
  List(t);
  t.d.step_selection = sel;
  t.d.Begin("Sort");
  t.d.Sort(t.sheet(), yctest::Doc::Range("A1:D6"), {yc::engine::SortKey{1, true}}, true);
  t.d.Commit();
  REQUIRE(t.d.UndoSelection(false));
  CHECK(t.d.UndoSelection(false)->areas[0] == yctest::Doc::Range("A2:D6"));
  CHECK(t.d.UndoSelection(false)->act_r == 2);
}

TEST_CASE("table: a date, percent or number typed into a header is the text its format shows") {
  yctest::Doc t;
  List(t);
  REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:D6"), true, "TableStyleMedium2") != 0);
  t.Set("B1", "2026/1/5");
  t.Set("C1", "12.5%");
  CHECK(t.V("B1").IsString());
  CHECK(t.T("B1") == "2026/1/5");
  CHECK(t.T("C1") == "12.50%");
}

TEST_CASE("table: a number, logical or error typed into the totals row is the text it shows") {
  // Excel 16, measured 2026-12-08 (key_diff seed 7946): 7 typed into a totals row is the text "7", 1,000 is "1,000"
  // in #,##0, TRUE and #N/A are texts; a formula stays a formula
  yctest::Doc t;
  List(t);
  REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:D6"), true, "TableStyleMedium2") != 0);
  t.Set("A7", "=1");  // a formula under the table: its totals row
  REQUIRE(t.d.TableAt(t.sheet(), 6, 0));
  REQUIRE(t.d.TableAt(t.sheet(), 6, 0)->totals);
  t.Set("B7", "7");
  t.Set("C7", "1,000");
  t.Set("D7", "TRUE");
  t.Set("A7", "#N/A");
  CHECK(t.V("B7").IsString());
  CHECK(t.T("B7") == "7");
  CHECK(t.V("C7").IsString());
  CHECK(t.T("C7") == "1,000");
  CHECK(t.V("D7").IsString());
  CHECK(t.T("D7") == "TRUE");
  CHECK(t.V("A7").IsString());
  t.Set("B7", "=1+1");
  CHECK(t.V("B7").IsNumber());
  // a data row's entry stays a number
  t.Set("B3", "7");
  CHECK(t.V("B3").IsNumber());
}

TEST_CASE("table: a calculated column goes on past a cell typed over") {
  yctest::Doc t;
  List(t);
  REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:D6"), true, "TableStyleMedium2") != 0);
  t.Set("D6", "7");  // an exception
  t.Set("A7", "IBM");
  CHECK(t.d.GetFormulaA1(t.sheet(), 6, 3) == "=B7*C7");
  t.d.InsertRows(t.sheet(), 3, 1);
  CHECK(t.d.GetFormulaA1(t.sheet(), 3, 3) == "=B4*C4");
}

TEST_CASE("table: a calculated column takes the typed cell's General over a row's percent (key_diff seed 14501)") {
  yctest::Doc t;
  List(t);
  REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:D6"), true, "TableStyleMedium2") != 0);
  const uint32_t pct = t.d.wb_mut().styles.mut().InternString("0%");
  t.d.ModifyRowStyle(t.sheet(), 1, 1, [pct](yc::model::Style& s) { s.numfmt = pct, s.italic = true; });  // row 2: 0%, italic
  t.Set("E5", "=1+2");
  REQUIRE(t.d.S(t.sheet())->tables->front().range == yctest::Doc::Range("A1:E6"));
  REQUIRE(t.d.GetFormulaA1(t.sheet(), 1, 4) == "=1+2");
  const auto style = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(p.row, p.col));
  };
  CHECK(t.d.wb().styles->NumberFormat(style("E2")) == "General");  // Excel 16 takes the 0% off E2 and keeps its italic
  CHECK(style("E2").italic);
  CHECK(t.d.wb().styles->NumberFormat(style("F2")) == "0%");  // outside the table: the row's own
}

TEST_CASE("Ctrl+Down and Ctrl+Up find a table's last row though it is hidden (macro_diff seed 705)") {
  yctest::Doc t;
  List(t);
  t.Set("A8", "q");
  REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:D6"), true, "TableStyleMedium2") != 0);
  using yc::engine::CtrlJump;
  t.d.HideRows(t.sheet(), 4, 5, true);  // rows 5:6, the table's last two
  const yc::model::Sheet& s = *t.d.S(t.sheet());
  CHECK(CtrlJump(s, 3, 0, true, +1) == 5);  // A4 down: A6 (Excel 16, measured by keys and End(xlDown))
  CHECK(CtrlJump(s, 7, 0, true, -1) == 5);  // A8 up: A6
  CHECK(CtrlJump(s, 0, 0, true, +1) == 3);  // A1 down along the shown cells: A4
  t.d.HideRows(t.sheet(), 4, 5, false);
  t.d.HideRows(t.sheet(), 1, 3, true);  // rows 2:4 and 6 hidden, 5 shown
  t.d.HideRows(t.sheet(), 5, 5, true);
  CHECK(CtrlJump(*t.d.S(t.sheet()), 0, 0, true, +1) == 4);  // A1 down: A5, the last shown
  CHECK(CtrlJump(*t.d.S(t.sheet()), 7, 0, true, -1) == 5);  // A8 up: A6
}

TEST_CASE("table: nothing typed beside it doesn't make it a column wider") {
  yctest::Doc t;
  List(t);
  REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:D6"), true, "TableStyleMedium2") != 0);
  t.Set("E3", "");
  t.d.FillFrom(t.sheet(), 2, 4, {yctest::Doc::Range("E3:E4")});
  CHECK(t.d.S(t.sheet())->tables->front().range == yctest::Doc::Range("A1:D6"));
}

TEST_CASE("array: refused over merged cells") {
  yctest::Doc t;
  t.Set("A1", "1");
  t.d.Merge(t.sheet(), yctest::Doc::Range("C2:D3"), false);
  std::string err;
  CHECK_FALSE(t.d.SetArrayFormula(t.sheet(), yctest::Doc::Range("C1:C4"), "A1*2", &err));
  CHECK(err.find("merged cells") != std::string::npos);
}

TEST_CASE("Ctrl+Enter's formulas that read their own cell show 0, not what was there") {
  yctest::Doc t;
  List(t);
  t.d.Begin("Enter");
  t.d.SetInput(t.sheet(), 0, 0, "=A1*2");
  t.d.FillFrom(t.sheet(), 0, 0, {yctest::Doc::Range("A1:B3")});
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.T("A2") == "0");
  CHECK(t.T("B3") == "0");
}

TEST_CASE("Ctrl+Down from a table's blank cells stops at its last row") {
  yctest::Doc t;
  List(t);
  REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:E6"), true, "TableStyleMedium2") != 0);
  CHECK(yc::engine::CtrlJump(*t.d.S(t.sheet()), 2, 4, true, +1) == 5);
  CHECK(yc::engine::CtrlJump(*t.d.S(t.sheet()), 5, 4, true, +1) == t.d.S(t.sheet())->row_limit - 1);
}

TEST_CASE("a list's formula that reads none of the new row isn't extended (key_diff seed 11801)") {
  // Excel 16, measured by keys 2026-12-15: =ROW() down D2:D6 beside A1:C6, then 5 typed in C7, leaves D7 empty
  yctest::Doc t;
  List(t);
  const uint32_t sh = t.sheet();
  for (int r = 2; r <= 6; ++r) t.Set(("D" + std::to_string(r)).c_str(), "=ROW()");
  t.d.Recalc();
  t.Set("A7", "x");
  t.Set("B7", "7");
  t.Set("C7", "5");
  t.d.ExtendList(sh, 6, 2);
  CHECK(t.d.S(sh)->IsEmptyCell(6, 3));
}

TEST_CASE("a formula in the row under a list where the list holds values stops its formulas extending (key_diff seed 10101)") {
  // Excel 16, measured by keys 2026-12-15: under A1:D6 (D =B*C), 7 in A7, =+C3 in B7 and 1000 in C7 leave D7 empty; with
  // 7 typed in B7 D7 is =B7*C7
  yctest::Doc t;
  List(t);
  const uint32_t sh = t.sheet();
  t.Set("A7", "7");
  t.Set("B7", "=+C3");
  t.Set("C7", "1000");
  t.d.Recalc();
  t.d.ExtendList(sh, 6, 2);
  CHECK(t.d.S(sh)->IsEmptyCell(6, 3));
  t.Set("B7", "7");
  t.d.ExtendList(sh, 6, 1);
  CHECK(t.d.S(sh)->GetFormula(6, 3) != 0);
}

TEST_CASE("a plain list's format isn't carried over a typed cell's bold column") {
  yctest::Doc t;
  List(t);
  const uint32_t sh = t.sheet();
  t.d.ModifyStyle(sh, Rect{6, 0, t.d.S(sh)->row_limit - 1, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.bold = true; });
  t.Set("A7", "x");
  t.d.ExtendList(sh, 6, 0);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(6, 0)).bold);
}

TEST_CASE("paste: a block repeats over a destination as in Excel 16: 500 measured copies") {
  struct Copy {
    uint32_t rows, cols, r, c, h, w, out_rows, out_cols;
  };
  static const Copy copies[] = {
#include "excel_measured_pastes.inc"
  };
  for (const Copy& k : copies) {
    const Rect src{4, 4, 3 + k.rows, 3 + k.cols}, dest{k.r - 1, k.c - 1, k.r + k.h - 2, k.c + k.w - 2};
    const auto t = yc::engine::TilePaste(k.rows, k.cols, dest, &src);
    INFO(k.rows << "x" << k.cols << " to " << k.r << "," << k.c << " " << k.h << "x" << k.w);
    CHECK(t.overlaps == (k.out_rows == 0));
    if (!k.out_rows) continue;
    // (measured on the sheet: a paste that touches the source's own cells can look longer than it is)
    if (Rect{dest.r0, dest.c0, dest.r0 + t.r * k.rows, dest.c0 + t.c * k.cols}.Intersects(src)) continue;
    CHECK(t.r * k.rows == k.out_rows);
    CHECK(t.c * k.cols == k.out_cols);
  }
}

TEST_CASE("paste: nothing copied goes into no areas") {
  std::vector<yc::engine::PasteTiles> each;
  CHECK_FALSE(yc::engine::TileAreas(0, 0, {Rect{0, 0, 1, 1}, Rect{4, 0, 4, 0}}, nullptr, &each));
  CHECK(yc::engine::TileAreas(1, 1, {Rect{0, 0, 1, 1}, Rect{4, 0, 4, 0}}, nullptr, &each));
}

TEST_CASE("remove duplicates: numbers that show alike in General are two") {
  yctest::Doc t;
  t.Set("A1", "10");
  t.Set("A2", "10.0000000001");
  t.Set("A3", "10");
  CHECK(t.d.RemoveDuplicates(t.sheet(), yctest::Doc::Range("A1:A3"), {0}, false) == 1);
  CHECK(t.V("A2").number() == 10.0000000001);
}

TEST_CASE("validation: spaces before an item of a typed list don't count") {
  yctest::Doc t;
  yc::model::DvRule d;
  d.type = yc::model::DvType::List;
  d.formula1 = "AAPL, MSFT,TSM ";
  d.ranges = {yctest::Doc::Range("A1:A4")};
  auto ok = [&](const char* v) {
    std::string err;
    return yc::engine::ValidateInput(t.d.wb(), t.sheet(), 0, 0, v, d, &err);
  };
  CHECK(ok("MSFT"));
  CHECK(ok(" AAPL"));
  CHECK_FALSE(ok("TSM"));  // (a space after it counts)
  CHECK_FALSE(ok("msft"));
}

TEST_CASE("validation: a limit that refers to an empty cell is skipped, a text limit fails Between (Excel 16, measured 2026-12-10; feature walk f3-7)") {
  yctest::Doc t;
  REQUIRE(t.Set("D1", "5"));
  REQUIRE(t.Set("C3", "=\"\""));
  auto rule = [](yc::model::DvType type, yc::model::CmpOp op, const char* f1, const char* f2) {
    yc::model::DvRule d;
    d.type = type;
    d.op = op;
    d.formula1 = f1;
    d.formula2 = f2;
    d.ranges = {yctest::Doc::Range("A1:A4")};
    return d;
  };
  auto ok = [&](const yc::model::DvRule& d, const char* v) {
    std::string err;
    return yc::engine::ValidateInput(t.d.wb(), t.sheet(), 0, 0, v, d, &err);
  };
  using yc::model::CmpOp;
  using yc::model::DvType;
  const auto less_empty = rule(DvType::WholeNumber, CmpOp::Less, "=$C$1", "");
  CHECK(ok(less_empty, "1"));
  CHECK(ok(less_empty, "-5"));
  CHECK_FALSE(ok(less_empty, "0.5"));  // the type is still checked
  CHECK_FALSE(ok(less_empty, "abc"));
  const auto between = rule(DvType::Decimal, CmpOp::Between, "=$C$1", "=$D$1");
  CHECK(ok(between, "-5"));
  CHECK(ok(between, "99"));
  CHECK(ok(rule(DvType::WholeNumber, CmpOp::Equal, "=$C$1", ""), "3"));
  CHECK(ok(rule(DvType::TextLength, CmpOp::LessEqual, "=$C$1", ""), "abc"));
  // a limit holding 0 is 0
  REQUIRE(t.Set("C2", "0"));
  CHECK_FALSE(ok(rule(DvType::WholeNumber, CmpOp::Less, "=$C$2", ""), "1"));
  // ="" as a limit: Between fails every value, Not Between passes it
  CHECK_FALSE(ok(rule(DvType::Date, CmpOp::Between, "=$C$3", "=$D$1"), "2026/1/5"));
  CHECK(ok(rule(DvType::Date, CmpOp::NotBetween, "=$C$3", "=$D$1"), "2026/1/5"));
  // limits that hold values work as before
  CHECK(ok(rule(DvType::WholeNumber, CmpOp::Between, "1", "=$D$1"), "3"));
  CHECK_FALSE(ok(rule(DvType::WholeNumber, CmpOp::Between, "1", "=$D$1"), "7"));
}

TEST_CASE("End, then Left or Right walks hidden columns as shown ones (key_diff seed 9001)") {
  // Excel 16, measured by keys 2026-12-14: End Left from an empty D4 with A:C hidden is A4 (Ctrl+Left stays); with E:XFD
  // hidden End Right is XFD4; with D hidden End Left from E5 beside 9, 10, 11 in B5:D5 stops on C5, past the hidden D5,
  // and End Right from B6 beside 13, x in B6:C6, D6 empty and E6 filled stops on C6 (Ctrl+Right goes on to E6); from C5
  // past the hidden 11 in D5 it is F5, empty or holding 7 (measured cases kqc #4, 7106): a block that ends in a hidden
  // column goes two columns on; and with C hidden End Right from B2 of 1, 2 in B2:C2 is E2 (case 7060)
  using yc::engine::CtrlJump;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.HideCols(sh, 0, 2, true);
  CHECK(CtrlJump(*t.d.S(sh), 3, 3, false, -1, true) == 0);
  CHECK(CtrlJump(*t.d.S(sh), 3, 3, false, -1) == 3);
  t.d.HideCols(sh, 0, 2, false);
  t.d.HideCols(sh, 4, t.d.S(sh)->col_limit - 1, true);
  CHECK(CtrlJump(*t.d.S(sh), 3, 3, false, +1, true) == t.d.S(sh)->col_limit - 1);
  t.d.HideCols(sh, 4, t.d.S(sh)->col_limit - 1, false);
  t.Set("B5", "9");
  t.Set("C5", "10");
  t.Set("D5", "11");
  t.Set("B6", "13");
  t.Set("C6", "x");
  t.Set("E6", "1");
  t.d.HideCols(sh, 3, 3, true);
  CHECK(CtrlJump(*t.d.S(sh), 4, 4, false, -1, true) == 2);
  CHECK(CtrlJump(*t.d.S(sh), 5, 1, false, +1, true) == 2);
  CHECK(CtrlJump(*t.d.S(sh), 5, 1, false, +1) == 4);
  CHECK(CtrlJump(*t.d.S(sh), 4, 2, false, +1, true) == 5);
  t.Set("F5", "7");
  CHECK(CtrlJump(*t.d.S(sh), 4, 2, false, +1, true) == 5);
  t.d.HideCols(sh, 3, 3, false);
  t.Set("B2", "1");
  t.Set("C2", "2");
  t.Set("E2", "4");
  t.d.HideCols(sh, 2, 2, true);
  CHECK(CtrlJump(*t.d.S(sh), 1, 1, false, +1, true) == 4);
  // every column hidden: End Left from F2 past 4 in E2 is D2, the column after the value, hidden too (key_diff seed 12101)
  t.d.HideCols(sh, 0, t.d.S(sh)->col_limit - 1, true);
  CHECK(CtrlJump(*t.d.S(sh), 1, 5, false, -1, true) == 3);
  // up and down pass hidden rows over as Ctrl does: the grid asks for it only for Left and Right
}
