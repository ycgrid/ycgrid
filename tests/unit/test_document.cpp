// SPDX-License-Identifier: Apache-2.0
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"
#include "engine/navigate.h"
#include "io/content_dump.h"
#include "io/ycg.h"

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <map>
#include <set>

using yc::core::Rect;

TEST_CASE("插入與刪除列會調整公式參照") {
  yctest::Doc t;
  t.Set("A1", "1");
  t.Set("A2", "2");
  t.Set("A3", "3");
  t.Set("B1", "=SUM(A1:A3)");
  t.Set("C5", "=A3*2");
  t.d.InsertRows(t.sheet(), 1, 2);  // insert 2 rows before row 2
  t.d.Recalc();
  CHECK(t.F("B1") == "=SUM(A1:A5)");
  CHECK(t.F("C7") == "=A5*2");
  CHECK(t.N("C7") == 6);
  t.d.DeleteRows(t.sheet(), 4, 1);  // delete row 5 (the old A3)
  t.d.Recalc();
  CHECK(t.F("B1") == "=SUM(A1:A4)");
  CHECK(t.F("C6") == "=#REF!*2");
  CHECK(t.N("B1") == 3);
  t.d.InsertCols(t.sheet(), 0, 1);
  t.d.Recalc();
  CHECK(t.F("C1") == "=SUM(B1:B4)");
}

TEST_CASE("復原與取消復原（COW 快照）") {
  yctest::Doc t;
  t.d.Begin("輸入");
  t.Set("A1", "10");
  t.d.Commit();
  t.d.Begin("輸入");
  t.Set("A2", "=A1*2");
  t.d.Commit();
  t.d.Begin("輸入");
  t.Set("A1", "7");
  t.d.Commit();
  CHECK(t.N("A2") == 14);
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.N("A1") == 10);
  CHECK(t.N("A2") == 20);
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.V("A2").IsEmpty());
  REQUIRE(t.d.Redo());
  t.d.Recalc();
  CHECK(t.N("A2") == 20);
  // structure changes undo too
  t.d.Begin("插入列");
  t.d.InsertRows(t.sheet(), 0, 1);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.F("A3") == "=A2*2");
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.F("A2") == "=A1*2");
  CHECK(t.N("A2") == 20);
}

TEST_CASE("複製貼上：相對參照位移") {
  yctest::Doc t;
  t.Set("A1", "1");
  t.Set("A2", "2");
  t.Set("B1", "=A1*10");
  auto clip = t.d.Copy(t.sheet(), Rect::Cell(0, 1));
  t.d.Paste(t.sheet(), 1, 1, clip);
  t.d.Recalc();
  CHECK(t.F("B2") == "=A2*10");
  CHECK(t.N("B2") == 20);
  t.d.Paste(t.sheet(), 0, 0, clip);  // pasted at A1: a reference left of column A -> #REF!
  t.d.Recalc();
  CHECK(t.F("A1") == "=#REF!*10");
}

TEST_CASE("Paste transposed: references to the copied cells turn with them, absolute ones too (measured)") {
  yctest::Doc t;
  t.Set("A1", "2");
  t.Set("B1", "=A1*10");
  t.Set("C1", "=$A$1+1");
  auto clip = t.d.Copy(t.sheet(), Rect{0, 0, 0, 2});
  t.d.Paste(t.sheet(), 3, 0, clip, yc::engine::PasteMode::All, true, false);  // A4:A6
  t.d.Recalc();
  CHECK(t.N("A4") == 2);
  CHECK(t.F("A5") == "=A4*10");  // one column left became one row up
  CHECK(t.N("A5") == 20);
  CHECK(t.F("A6") == "=$A$4+1");  // Excel 16, measured: $A$1 was copied, so it turns to its new place
}

TEST_CASE("Paste Special operations combine the copied number with each cell") {
  yctest::Doc t;
  t.Set("E1", "10");
  t.Set("A1", "5");
  t.Set("A2", "=A1*2");
  t.Set("A3", "text");
  auto clip = t.d.Copy(t.sheet(), Rect{0, 4, 0, 4});  // E1
  using yc::engine::PasteMode;
  using yc::engine::PasteOp;
  t.d.Paste(t.sheet(), 0, 0, clip, PasteMode::Values, false, false, PasteOp::Multiply);  // A1 * 10
  t.d.Paste(t.sheet(), 1, 0, clip, PasteMode::Values, false, false, PasteOp::Add);       // a formula becomes =(A1*2)+10
  t.d.Paste(t.sheet(), 2, 0, clip, PasteMode::Values, false, false, PasteOp::Subtract);  // text stays
  t.d.Paste(t.sheet(), 3, 0, clip, PasteMode::Values, false, false, PasteOp::Divide);    // blank is 0: 0/10
  t.d.Recalc();
  CHECK(t.N("A1") == 50);
  CHECK(t.F("A2") == "=(A1*2)+10");
  CHECK(t.N("A2") == 110);
  CHECK(t.T("A3") == "text");
  CHECK(t.N("A4") == 0);
  // dividing by a blank copied cell gives #DIV/0!
  auto blank = t.d.Copy(t.sheet(), Rect{9, 9, 9, 9});
  t.d.Paste(t.sheet(), 0, 0, blank, PasteMode::Values, false, false, PasteOp::Divide);
  CHECK(t.T("A1") == "#DIV/0!");
  // Column widths pastes only the widths
  t.d.SetColWidth(t.sheet(), 4, 4, 150);
  auto wide = t.d.Copy(t.sheet(), Rect{0, 4, 0, 4});
  t.d.Paste(t.sheet(), 0, 6, wide, PasteMode::ColumnWidths);
  CHECK(t.d.S(t.sheet())->cols->Size(6) == 150);
  CHECK(t.T("G1") == "");
}

TEST_CASE("自動填滿與排序") {
  yctest::Doc t;
  t.Set("A1", "1");
  t.Set("A2", "3");
  t.d.AutoFill(t.sheet(), Rect{0, 0, 1, 0}, Rect{0, 0, 4, 0});
  t.d.Recalc();
  CHECK(t.N("A5") == 9);
  t.Set("B1", "Item1");
  t.d.AutoFill(t.sheet(), Rect{0, 1, 0, 1}, Rect{0, 1, 2, 1});
  CHECK(t.T("B3") == "Item3");
  t.Set("C1", "一月");
  t.d.AutoFill(t.sheet(), Rect{0, 2, 0, 2}, Rect{0, 2, 12, 2});
  CHECK(t.T("C12") == "十二月");
  CHECK(t.T("C13") == "一月");
  // mixed pattern: the number parts continue their step
  t.Set("G1", "1");
  t.Set("G2", "2");
  t.Set("G3", "一月");
  t.d.AutoFill(t.sheet(), Rect{0, 6, 2, 6}, Rect{0, 6, 5, 6});
  CHECK(t.T("G4") == "3");
  CHECK(t.T("G5") == "4");
  CHECK(t.T("G6") == "二月");
  t.Set("E1", "b");
  t.Set("E2", "c");
  t.Set("E3", "a");
  t.Set("F1", "2");
  t.Set("F2", "3");
  t.Set("F3", "1");
  t.d.Sort(t.sheet(), Rect{0, 4, 2, 5}, {{4, false}}, false);
  t.d.Recalc();
  CHECK(t.T("E1") == "a");
  CHECK(t.T("F1") == "1");
  CHECK(t.T("E3") == "c");
}

TEST_CASE("動態列數擴充") {
  yctest::Doc t;
  CHECK(t.d.S(t.sheet())->row_limit == 1048576);
  t.d.SetValue(t.sheet(), 2000000, 0, yc::core::Value::Number(1));
  CHECK(t.d.S(t.sheet())->row_limit == 1048576 * 2);
  t.Set("B1", "=SUM(A:A)");
  CHECK(t.N("B1") == 1);
}

TEST_CASE("工作表新增、改名、刪除") {
  yctest::Doc t;
  const uint32_t s2 = t.d.AddSheet("資料");
  t.d.SetInput(s2, 0, 0, "42");
  t.Set("A1", "=資料!A1+1");
  CHECK(t.N("A1") == 43);
  REQUIRE(t.d.RenameSheet(s2, "報價"));
  CHECK(t.F("A1") == "=報價!A1+1");
  std::string err;
  CHECK_FALSE(t.d.RenameSheet(s2, "a/b", &err));
  // another sheet's name, in any case: Excel 16's message (measured)
  CHECK_FALSE(t.d.RenameSheet(s2, "sheet1", &err));
  CHECK(err == "That name is already taken. Try a different one.");
  REQUIRE(t.d.DeleteSheet(s2));
  t.d.Recalc();
  CHECK(t.T("A1") == "#REF!");
}

TEST_CASE("Deleting a sheet recalculates what read it, not every formula of the workbook") {
  yctest::Doc t;
  const uint32_t s2 = t.d.AddSheet("Data");
  const uint32_t s3 = t.d.AddSheet("Other");
  t.d.SetInput(s2, 0, 0, "42");
  t.d.SetInput(s3, 0, 0, "5");
  REQUIRE(t.d.AddName("Px", "=Data!$A$1"));
  t.Set("A1", "=Data!A1+1");      // reads the sheet: #REF!
  t.Set("B1", "=A1*2");           // follows A1
  t.Set("C1", "=Px");             // through a name
  t.Set("D1", "=INDIRECT(\"Data!A1\")");
  t.Set("E1", "=Other!A1*3");     // unrelated: keeps its value
  for (int r = 1; r <= 2000; ++r) t.d.SetInput(t.sheet(), static_cast<uint32_t>(r), 5, "=Other!A1+" + std::to_string(r));
  t.d.Recalc();
  CHECK(t.N("B1") == 86);
  CHECK(t.N("C1") == 42);
  CHECK(t.N("D1") == 42);
  REQUIRE(t.d.DeleteSheet(s2));
  t.d.Recalc();
  CHECK(t.T("A1") == "#REF!");
  CHECK(t.T("B1") == "#REF!");
  CHECK(t.T("C1") == "#REF!");
  CHECK(t.T("D1") == "#REF!");
  CHECK(t.N("E1") == 15);
  CHECK(t.N("F2001") == 2005);
  CHECK(t.d.last_stats().evaluated < 100);  // not the 2,000 formulas on "Other"
  // what was waiting before the delete is still calculated
  t.d.SetInput(s3, 0, 0, "7");
  REQUIRE(t.d.DeleteSheet(t.d.AddSheet("Spare")));
  t.d.Recalc();
  CHECK(t.N("E1") == 21);
  CHECK(t.N("F2") == 8);
}

namespace {
struct CountingProvider : yc::engine::ExternalProvider {
  std::vector<std::string> keys;
  void RequestUdf(const std::string& key, const std::string&, const std::vector<std::shared_ptr<yc::formula::Array>>&, uint32_t, uint32_t, uint32_t) override {
    keys.push_back(key);
  }
  void Subscribe(const std::string&, const std::vector<yc::core::Value>&) override {}
};
}  // namespace

TEST_CASE("Formulas no cell holds any more are forgotten, and the ones a step taken back brings again are kept") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "5");
  t.Set("C1", "=A1+100");
  const uint32_t before = t.d.wb().formulas->size();
  // a macro's way: the same cells given a formula with another number in it, again and again
  for (int i = 1; i <= 300; ++i) {
    for (uint32_t r = 0; r < 4; ++r) t.d.SetInput(sh, r, 1, "=A1*" + std::to_string(i * 10 + static_cast<int>(r)), nullptr, yc::engine::kSrcPython);
  }
  t.d.Recalc();
  CHECK(t.d.wb().formulas->size() == before + 1200);
  CHECK(t.d.CollectFormulas() == 0);  // not yet: the table hasn't grown by 32,768
  CHECK(t.d.CollectFormulas(true) == 1196);
  CHECK(t.d.CollectFormulas(true) == 0);
  CHECK(t.N("B1") == 5 * 3000);
  CHECK(t.F("B4") == "=A1*3003");
  CHECK(t.N("C1") == 105);
  // a formula written again after it was forgotten is a new one, and reads the same
  t.d.SetInput(sh, 6, 1, "=A1*10", nullptr, yc::engine::kSrcPython);
  t.d.Recalc();
  CHECK(t.N("B7") == 50);
  // a step taken back brings its formula again: the versions the undo list keeps hold it
  t.d.Begin("Typing");
  t.d.SetInput(sh, 0, 2, "=A1+200");
  t.d.Commit();
  t.d.Begin("Typing");
  t.d.SetInput(sh, 0, 2, "7");
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.CollectFormulas(true) == 0);  // =A1+100 and =A1+200 are in versions kept
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.F("C1") == "=A1+200");
  CHECK(t.N("C1") == 205);
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.F("C1") == "=A1+100");
  CHECK(t.N("C1") == 105);
  REQUIRE(t.d.Redo());
  REQUIRE(t.d.Redo());
  t.d.Recalc();
  CHECK(t.N("C1") == 7);
  // the steps gone (a script's structure change ends the list), their formulas go too
  t.d.ClearUndo();
  CHECK(t.d.CollectFormulas(true) == 2);
  // thousands of them: whole blocks of the table hold nothing any more, and the ids after them read as before
  for (int i = 1; i <= 9000; ++i) t.d.SetInput(sh, 20, 1, "=A1+" + std::to_string(i), nullptr, yc::engine::kSrcPython);
  t.d.Recalc();
  CHECK(t.d.CollectFormulas(true) == 8999);
  CHECK(t.N("B21") == 9005);
  CHECK(t.F("B1") == "=A1*3000");
  t.d.SetInput(sh, 21, 1, "=A1+1", nullptr, yc::engine::kSrcPython);  // one of those forgotten, written again
  t.d.Recalc();
  CHECK(t.N("B22") == 6);
  CHECK(t.d.CollectFormulas(true) == 0);
  const auto bytes = yc::io::SaveYcgToBytes(t.d.wb(), yc::io::SaveOptions{});
  yc::io::LoadResult lr = yc::io::LoadYcgFromBytes(bytes);
  REQUIRE(lr.ok);
  CHECK(yc::io::ContentDump(lr.wb) == yc::io::ContentDump(t.d.wb()));
}

TEST_CASE("A function of a value that keeps changing: the calls no formula makes any more are forgotten") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  CountingProvider pv;
  t.d.provider = &pv;
  t.d.ProviderChanged();
  t.d.retired_calls_limit = 50;
  t.Set("A1", "1");
  for (uint32_t r = 1; r <= 3; ++r) t.d.SetInput(sh, r, 1, "=MYFN($A$1," + std::to_string(r) + ")");  // B2:B4
  t.d.Recalc();
  auto answer = [&] {
    for (; t.d.CallsWaiting() > 0 && !pv.keys.empty(); pv.keys.pop_back()) t.d.SetUdfResult(pv.keys.back(), yc::core::Value::Number(static_cast<double>(pv.keys.size())));
    pv.keys.clear();
    t.d.Recalc();
  };
  answer();
  REQUIRE(t.d.CallsKept() == 3);
  size_t asked = 0;
  for (int tick = 2; tick <= 400; ++tick) {
    t.Set("A1", std::to_string(tick));
    asked += pv.keys.size();
    answer();
    CHECK(t.V("B2").IsNumber());
  }
  CHECK(asked == 399 * 3);          // a new call for each formula at each tick
  CHECK(t.d.CallsKept() <= 3 + 50);  // the three made now, and the newest of those nobody makes any more
  CHECK(t.d.CallsWaiting() == 0);
  // a value that comes back finds its answer: nothing is asked again
  t.Set("A1", "399");
  CHECK(pv.keys.empty());
  CHECK(t.V("B3").IsNumber());
  t.Set("A1", "400");
  CHECK(pv.keys.empty());
  // a formula that is gone takes its calls with it, and so does one whose row is deleted
  t.d.ClearContents(sh, Rect::Cell(1, 1), yc::engine::kSrcUser);
  t.d.DeleteRows(sh, 2, 1);
  t.d.Recalc();
  for (int tick = 401; tick <= 500; ++tick) {
    t.Set("A1", std::to_string(tick));
    answer();
  }
  CHECK(t.d.CallsKept() <= 1 + 50);
  CHECK(t.V("B3").IsNumber());  // (the one formula left, now a row up)
}

TEST_CASE("The Python host starting again asks each call once; the cells keep their values until it answers") {
  yctest::Doc t;
  CountingProvider pv;
  t.Set("A1", "=MYFN(2)");   // calculated before the host is there
  CHECK(t.T("A1") == "#NAME?");
  t.d.provider = &pv;
  t.d.ProviderChanged();
  t.d.RecalcUdfCells();       // the host is ready: asked
  CHECK(pv.keys.size() == 1);
  t.d.SetUdfResult(pv.keys[0], yc::core::Value::Number(10));
  t.d.Recalc();
  CHECK(t.N("A1") == 10);
  t.Set("B1", "=A1+1");
  for (int r = 1; r <= 1000; ++r) t.d.SetInput(t.sheet(), static_cast<uint32_t>(r), 2, "=MYFN(2)*" + std::to_string(r));
  for (int r = 1; r <= 3000; ++r) t.d.SetInput(t.sheet(), static_cast<uint32_t>(r), 3, "=" + std::to_string(r) + "*2");
  t.d.Recalc();
  CHECK(t.N("C1001") == 10000);
  // a reload with the same answer: one formula asks, nothing else is calculated
  t.d.provider = nullptr;
  t.d.ProviderChanged();      // the host stops: values stay
  CHECK(t.N("A1") == 10);
  t.d.provider = &pv;
  t.d.ProviderChanged();
  t.d.RecalcUdfCells();
  CHECK(pv.keys.size() == 2);
  CHECK(t.d.last_stats().evaluated < 10);
  CHECK(t.N("C1001") == 10000);  // still shown
  t.d.SetUdfResult(pv.keys[1], yc::core::Value::Number(10));
  t.d.Recalc();
  CHECK(t.d.last_stats().evaluated == 0);
  CHECK(t.N("C1001") == 10000);
  // a reload with another answer: every formula of the call follows, and what depends on them
  t.d.RecalcUdfCells();
  CHECK(pv.keys.size() == 3);
  t.d.SetUdfResult(pv.keys[2], yc::core::Value::Number(20));
  t.d.Recalc();
  CHECK(t.N("A1") == 20);
  CHECK(t.N("B1") == 21);
  CHECK(t.N("C1001") == 20000);
  CHECK(t.N("D3001") == 6000);
  // a formula edited since its call was asked: the call is asked by the others
  t.Set("A1", "=1");
  t.d.RecalcUdfCells();
  CHECK(pv.keys.size() == 4);
  t.d.provider = nullptr;
}

TEST_CASE("A Python function's answer reaches the cell that asked wherever the cell went meanwhile") {
  // (a slow function: rows move, the sheet is copied or a step is taken back before or after the answer comes)
  using yc::core::Value;
  const auto ask = [](yctest::Doc& t, CountingProvider& pv) {
    t.d.provider = &pv;
    t.d.ProviderChanged();
    t.Set("A3", "5");
    t.Set("B3", "=MYFN(A3)");  // asked, not answered yet
    REQUIRE(pv.keys.size() == 1);
    REQUIRE(t.V("B3").IsPending());
  };
  const auto rows = [](yctest::Doc& t) {
    t.d.Begin("rows");
    t.d.InsertRows(t.sheet(), 1, 1);
    t.d.Commit();
    t.d.Recalc();
  };
  SECTION("a row inserted above before the answer") {
    yctest::Doc t;
    CountingProvider pv;
    ask(t, pv);
    rows(t);
    t.d.SetUdfResult(pv.keys[0], Value::Number(50));
    t.d.Recalc();
    CHECK(t.N("B4") == 50);
    t.d.provider = nullptr;
  }
  SECTION("the row taken back after the answer") {
    yctest::Doc t;
    CountingProvider pv;
    ask(t, pv);
    rows(t);
    t.d.SetUdfResult(pv.keys[0], Value::Number(50));
    t.d.Recalc();
    REQUIRE(t.d.Undo());  // the version that comes back holds the cell still waiting
    t.d.Recalc();
    CHECK(t.N("B3") == 50);
    t.d.provider = nullptr;
  }
  SECTION("the sheet copied before the answer") {
    yctest::Doc t;
    CountingProvider pv;
    ask(t, pv);
    const uint32_t cp = t.d.CopySheet(t.sheet());
    REQUIRE(cp != 0);
    t.d.Recalc();
    t.d.SetUdfResult(pv.keys[0], Value::Number(50));
    t.d.Recalc();
    CHECK(t.N("B3") == 50);
    CHECK(t.N("B3", cp) == 50);
    CHECK(pv.keys.size() == 1);  // (one question for both)
    t.d.provider = nullptr;
  }
  SECTION("the host started again answers otherwise: cells that moved, and a copy's, follow") {
    yctest::Doc t;
    CountingProvider pv;
    ask(t, pv);
    t.d.SetUdfResult(pv.keys[0], Value::Number(50));
    t.d.Recalc();
    REQUIRE(t.N("B3") == 50);
    rows(t);
    const uint32_t cp = t.d.CopySheet(t.sheet());
    REQUIRE(cp != 0);
    t.d.Recalc();
    t.d.provider = nullptr;
    t.d.ProviderChanged();
    t.d.provider = &pv;
    t.d.ProviderChanged();
    t.d.RecalcUdfCells();
    REQUIRE(pv.keys.size() == 2);
    t.d.SetUdfResult(pv.keys[1], Value::Number(70));
    t.d.Recalc();
    CHECK(t.N("B4") == 70);
    CHECK(t.N("B4", cp) == 70);
    t.d.provider = nullptr;
  }
}

TEST_CASE("Formulas calculated without a host are asked when it comes only if they call one of its functions") {
  yctest::Doc t;
  CountingProvider pv;
  t.Set("A1", "=MYFN(2)");
  for (int r = 1; r <= 2000; ++r) t.d.SetInput(t.sheet(), static_cast<uint32_t>(r), 1, "=NOSUCH(" + std::to_string(r) + ")");
  t.d.Recalc();
  CHECK(t.T("B2") == "#NAME?");
  t.d.provider = &pv;
  t.d.ProviderChanged();
  const std::vector<std::string> names{"MYFN"};
  t.d.RecalcUdfCells(&names);
  CHECK(pv.keys.size() == 1);                // MYFN only: NOSUCH isn't the host's
  CHECK(t.d.last_stats().evaluated < 10);
  CHECK(t.T("B2") == "#NAME?");
  t.d.provider = nullptr;
}

TEST_CASE("Stream formulas subscribe again with a new host") {
  struct Subs : yc::engine::ExternalProvider {
    std::vector<std::string> topics;
    void RequestUdf(const std::string&, const std::string&, const std::vector<std::shared_ptr<yc::formula::Array>>&, uint32_t, uint32_t, uint32_t) override {}
    void Subscribe(const std::string& topic, const std::vector<yc::core::Value>&) override { topics.push_back(topic); }
  };
  yctest::Doc t;
  Subs a, b;
  t.d.provider = &a;
  t.Set("A1", "=QUOTE(\"TXF\")");
  CHECK(a.topics.size() == 1);
  t.d.UpdateTopic(a.topics[0], yc::core::Value::Number(23000));
  t.d.Recalc();
  CHECK(t.N("A1") == 23000);
  t.d.provider = nullptr;   // the host stops: the last value stays
  t.d.ProviderChanged();
  CHECK(t.N("A1") == 23000);
  t.d.provider = &b;        // a new host: the formula subscribes with it
  t.d.ProviderChanged();
  CHECK(b.topics.size() == 1);
  t.d.provider = nullptr;
}

TEST_CASE("Ctrl+Enter fills the selection like a paste of the cell (FillFrom)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (uint32_t r = 0; r < 10; ++r) t.d.SetInput(sh, r, 0, std::to_string(r + 1));
  t.d.Begin("Enter");
  REQUIRE(t.d.SetInput(sh, 4, 2, "=A4*2"));   // C5 refers to the row above
  t.d.FillFrom(sh, 4, 2, {Rect{0, 2, 9, 3}});   // C1:D10
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.F("C2") == "=A1*2");
  CHECK(t.N("C2") == 2);
  CHECK(t.F("C10") == "=A9*2");
  CHECK(t.F("D7") == "=B6*2");
  CHECK(t.T("C1") == "#REF!");                  // the row above row 1 is off the sheet
  t.d.Begin("Enter");
  REQUIRE(t.d.SetInput(sh, 0, 5, "x"));
  t.d.FillFrom(sh, 0, 5, {Rect{0, 5, 1048575, 5}});  // a whole column of a value
  t.d.Commit();
  CHECK(t.d.GetValue(sh, 1048575, 5).str() == "x");
  REQUIRE(t.d.Undo());
  CHECK(t.d.GetValue(sh, 1048575, 5).IsEmpty());
  CHECK(t.d.GetValue(sh, 0, 5).IsEmpty());
}

TEST_CASE("A copied sheet keeps its values, follows its inputs, and the workbook isn't recalculated") {
  yctest::Doc t;
  const uint32_t src = t.sheet();
  const uint32_t other = t.d.AddSheet("Other");
  t.d.SetInput(other, 0, 0, "100");
  t.Set("A1", "5");
  t.Set("B1", "=A1*2");
  t.Set("C1", "=Other!A1+B1");
  t.Set("D1", "=SHEET()");
  for (int r = 1; r <= 3000; ++r) t.d.SetInput(other, static_cast<uint32_t>(r), 1, "=" + std::to_string(r) + "+1");
  t.d.Recalc();
  const uint32_t cp = t.d.CopySheet(src);
  REQUIRE(cp != 0);
  t.d.Recalc();
  CHECK(t.d.last_stats().evaluated < 20);  // not the 3,000 formulas on "Other"
  CHECK(t.N("B1", cp) == 10);
  CHECK(t.N("C1", cp) == 110);
  CHECK(t.N("D1", cp) == 2);               // SHEET() of the copy, calculated again
  t.Set("A1", "7", cp);                     // the copy follows its own inputs
  CHECK(t.N("B1", cp) == 14);
  CHECK(t.N("C1", cp) == 114);
  CHECK(t.N("B1") == 10);                   // the original doesn't
  t.d.SetInput(other, 0, 0, "200");
  t.d.Recalc();
  CHECK(t.N("C1", cp) == 214);
  CHECK(t.N("C1") == 210);
  t.Set("E1", "=SHEETS()");
  CHECK(t.N("E1") == 3);
  REQUIRE(t.d.MoveSheet(cp, 2));            // moved last: SHEET() follows
  t.d.Recalc();
  CHECK(t.N("D1", cp) == 3);
  REQUIRE(t.d.DeleteSheet(other));
  t.d.Recalc();
  CHECK(t.N("D1", cp) == 2);
  CHECK(t.N("E1") == 2);
  t.d.AddSheet("Third");                    // a new sheet counts too
  t.d.Recalc();
  CHECK(t.N("E1") == 3);
}

TEST_CASE("Inserting and deleting rows recalculates what can change, not every formula") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (uint32_t r = 0; r < 10; ++r) t.d.SetInput(sh, r, 0, std::to_string((r + 1) * 10));  // A1:A10 = 10..100
  t.Set("B1", "=SUM(A:A)");
  t.Set("B2", "=SUM(A1:A10)");
  t.Set("B3", "=ROW()");
  t.Set("B4", "=A9*2");          // reads across the insertion point
  t.Set("C1", "=SEQUENCE(3)");   // a dynamic array
  for (uint32_t r = 20; r < 3020; ++r) t.d.SetInput(sh, r, 4, "=" + std::to_string(r) + "+1");  // E21:E3020, no references
  t.d.Recalc();
  CHECK(t.N("B1") == 550);
  t.d.InsertRows(sh, 2, 1);      // a new row 3: B3 moves to B4, B4 to B5
  t.d.Recalc();
  CHECK(t.d.last_stats().evaluated < 50);  // not the 3,000 formulas in column E
  CHECK(t.N("B4") == 4);         // ROW() of the moved cell
  CHECK(t.F("B5") == "=A10*2");
  CHECK(t.N("B5") == 180);
  CHECK(t.F("B2") == "=SUM(A1:A11)");
  CHECK(t.N("C3") == 3);         // the array spilled again
  CHECK(t.N("E3021") == 3020);   // moved with its value
  t.d.DeleteRows(sh, 0, 1);      // row 1 (A1 = 10, B1, C1) goes
  t.d.Recalc();
  CHECK(t.N("B3") == 3);         // ROW() moved up
  CHECK(t.N("B4") == 180);
  t.Set("H5", "=SUM(A:A)");
  CHECK(t.N("H5") == 540);       // A1 = 20, A3:A10 = 30..100
  t.d.DeleteRows(sh, 0, 1);      // A1 (20) goes: SUM(A:A) keeps its text, loses the value
  t.d.Recalc();
  CHECK(t.F("H4") == "=SUM(A:A)");
  CHECK(t.N("H4") == 520);
}

TEST_CASE("Whole-column references follow inserted and deleted rows (MATCH, INDEX)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (uint32_t r = 0; r < 10; ++r) t.d.SetInput(sh, r, 0, std::to_string(r + 1));  // A1:A10 = 1..10
  t.Set("C1", "=MATCH(5,A:A,0)");
  t.Set("C2", "=INDEX(A:A,3)");
  t.Set("D1", "=ROWS(A2:A10)");
  CHECK(t.N("C1") == 5);
  CHECK(t.N("C2") == 3);
  t.d.InsertRows(sh, 2, 2);  // two rows above the 3 and the 5 (C1 and C2 stay where they are)
  t.d.Recalc();
  CHECK(t.N("C1") == 7);
  CHECK(t.T("C2") == "0");   // A3 is empty now
  CHECK(t.N("D1") == 11);
  t.d.DeleteRows(sh, 2, 2);
  t.d.Recalc();
  CHECK(t.N("C1") == 5);
  CHECK(t.N("C2") == 3);
  t.d.InsertCols(sh, 0, 1);  // a column before A: the formulas move to D, their references to B:B
  t.d.Recalc();
  CHECK(t.F("D1") == "=MATCH(5,B:B,0)");
  CHECK(t.N("D1") == 5);
  t.d.DeleteCols(sh, 6, 3);  // columns to the right of everything: nothing moves
  t.d.Recalc();
  CHECK(t.N("D1") == 5);
  CHECK(t.d.last_stats().evaluated < 10);
  t.d.SetInput(sh, 4, 1, "50");  // the dependencies are intact
  t.d.Recalc();
  CHECK(t.T("D1") == "#N/A");
}

TEST_CASE("A reader of a spilled value on another sheet is calculated again after a shift (calc_fuzz seed 3102)") {
  // Data!D12 spills 3,4,5 into D12:F12; Data!A24 looks 24 up in F4:H29 (finds the 5); Sheet1!F21 reads Data!A24.
  // A shift on Data clears its spills and marks A24 again; A24 is calculated before D12 spills again (F12 empty: -1)
  // and F21 reads that; the spill then marks A24 again, which gives 5 within the same pass. F21 has to follow.
  yctest::Doc t;
  const uint32_t s2 = t.d.AddSheet("Data");
  t.d.SetInput(s2, 11, 3, "=SEQUENCE(1,3,3)");
  t.d.SetInput(s2, 23, 0, "=IFERROR(VLOOKUP(24,F4:H29,1,TRUE),-1)");
  t.Set("F21", "=Data!A24");
  CHECK(t.N("F12", s2) == 5);
  CHECK(t.N("A24", s2) == 5);
  CHECK(t.N("F21") == 5);
  t.d.DeleteCols(s2, 9, 1);  // column J: nothing A24 reads moves
  t.d.Recalc();
  CHECK(t.N("A24", s2) == 5);
  CHECK(t.N("F21") == 5);
  t.d.InsertCols(s2, 6, 1);  // column G: A24 reads F4:I29 now
  t.d.Recalc();
  CHECK(t.F("A24", s2) == "=IFERROR(VLOOKUP(24,F4:I29,1,TRUE),-1)");
  CHECK(t.N("A24", s2) == 5);
  CHECK(t.N("F21") == 5);
  t.d.InsertRows(s2, 9, 1);  // row 10: D12 moves to D13 and A24 to A25, F21 follows to Data!A25
  t.d.Recalc();
  CHECK(t.F("F21") == "=Data!A25");
  CHECK(t.N("A25", s2) == 5);
  CHECK(t.N("F21") == 5);
}

TEST_CASE("Undoing a structural change brings back the values without recalculating everything") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.SetInput(sh, 0, 0, "5");
  t.Set("B1", "=A1*2");
  t.Set("C1", "=RAND()");
  for (uint32_t r = 10; r < 2010; ++r) t.d.SetInput(sh, r, 3, "=" + std::to_string(r) + "*3");
  t.d.Recalc();
  t.d.Begin("Insert");
  t.d.InsertRows(sh, 0, 1);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.N("B2") == 10);
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.d.last_stats().evaluated < 20);  // RAND() only, not the 2,000 others
  CHECK(t.N("B1") == 10);
  CHECK(t.N("D2001") == 6000);
  t.Set("A1", "6");                          // the dependencies are there
  CHECK(t.N("B1") == 12);
}

TEST_CASE("A structural undo on one sheet leaves the other sheets' dependencies as they are") {
  yctest::Doc t;
  const uint32_t big = t.sheet();
  const uint32_t small = t.d.AddSheet("Small");
  t.d.SetInput(small, 0, 0, "3");
  t.d.SetInput(small, 0, 1, "=A1*2");
  t.d.SetInput(big, 0, 0, "=Small!A1+1");
  for (uint32_t r = 1; r <= 3000; ++r) t.d.SetInput(big, r, 1, "=A1+" + std::to_string(r));  // B2:B3001 read A1
  t.d.Recalc();
  t.d.Begin("Insert");
  t.d.InsertRows(small, 0, 1);  // Small!A1 moves to A2; big!A1 follows (=Small!A2+1)
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.F("A1", big) == "=Small!A2+1");
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.F("A1", big) == "=Small!A1+1");
  CHECK(t.N("B3001", big) == 3004);
  t.d.SetInput(small, 0, 0, "10");  // both sheets follow their inputs after the undo
  t.d.Recalc();
  CHECK(t.N("B1", small) == 20);
  CHECK(t.N("A1", big) == 11);
  CHECK(t.N("B3001", big) == 3011);
}

TEST_CASE("格式與合併") {
  yctest::Doc t;
  t.Set("A1", "標題");
  t.Set("B1", "x");
  REQUIRE(t.d.Merge(t.sheet(), Rect{0, 0, 0, 3}, false, true));
  CHECK(t.V("B1").IsEmpty());
  REQUIRE(t.d.S(t.sheet())->MergeAt(0, 2) != nullptr);
  t.d.ModifyStyle(t.sheet(), Rect{1, 0, 3, 2}, [](yc::model::Style& st) { st.bold = true; });
  CHECK(t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(2, 1)).bold);
  t.d.SetBorders(t.sheet(), Rect{1, 0, 3, 2}, yc::engine::BorderPreset::Outside);
  const auto& st = t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(1, 0));
  CHECK(st.border[yc::model::kTop].style == yc::model::LineStyle::Thin);
  CHECK(st.border[yc::model::kLeft].style == yc::model::LineStyle::Thin);
  CHECK(st.border[yc::model::kRight].style == yc::model::LineStyle::None);
  t.Set("D5", "50%");
  CHECK(t.T("D5") == "50%");
  CHECK(t.F("D5") == "50%");
}

TEST_CASE("尋找與取代") {
  yctest::Doc t;
  t.Set("A1", "apple");
  t.Set("B3", "Pineapple");
  t.Set("C2", "=\"apple\"&1");
  uint32_t r = 0, c = 0;
  REQUIRE(t.d.Find(t.sheet(), Rect{0, 0, 1000, 100}, "APPLE", 0, 0, true, false, false, false, &r, &c));
  CHECK(r == 1);
  CHECK(c == 2);
  CHECK(t.d.Replace(t.sheet(), Rect{0, 0, 1000, 100}, "apple", "pear", false, true) == 1);
  CHECK(t.T("A1") == "pear");
}

TEST_CASE("Find looking in values passes over hidden rows and columns, looking in formulas finds them") {
  // Excel 16, measured 2026-11-28: Find("TSMC", LookIn:=xlValues) skips D2 in a hidden column and A4 in a hidden row
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A2", "TSMC");
  t.Set("A4", "TSMC");
  t.Set("D2", "TSMC");
  t.d.HideRows(sh, 3, 3, true);
  t.d.HideCols(sh, 3, 3, true);
  auto all = [&](bool formulas) {
    std::string out;
    for (const auto& p : t.d.FindAll(sh, Rect{0, 0, 9, 9}, "TSMC", true, false, false, formulas, 20)) {
      out += yc::core::CellA1(p.row, p.col) + " ";
    }
    return out;
  };
  CHECK(all(false) == "A2 ");
  CHECK(all(true) == "A2 D2 A4 ");
}

TEST_CASE("Go To Special Same validation takes every rule with the same settings, relative formulas alike") {
  // Excel 16, measured 2026-11-28: "a,b" on G1:G3 and G8 are one rule, "a, b" or an input message makes another;
  // =A6>0 in J6 is J1's =A1>0, =A1>0 in J8 isn't
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto list = [&](const char* where, const char* items, const char* msg = "") {
    yc::model::DvRule d;
    d.type = yc::model::DvType::List;
    d.formula1 = items;
    d.input_message = msg;
    t.d.SetValidation(sh, yctest::Doc::Range(where), d);
  };
  list("G1:G3", "a,b");
  list("G6", "a,b", "pick");
  list("G8", "a,b");
  list("G10", "a, b");
  auto custom = [&](const char* where, const char* f) {
    yc::model::DvRule d;
    d.type = yc::model::DvType::Custom;
    d.formula1 = f;
    t.d.SetValidation(sh, yctest::Doc::Range(where), d);
  };
  custom("J1:J3", "=A1>0");
  custom("J6", "=A6>0");
  custom("J8", "=A1>0");
  auto same = [&](const char* at) {
    const Rect a = yctest::Doc::Range(at);
    std::string out;
    for (const Rect& q : yc::engine::SameValidationAreas(*t.d.S(sh), a.r0, a.c0, &t.d)) out += yc::core::RectA1(q) + " ";
    return out;
  };
  CHECK(same("G2") == "G1:G3 G8 ");
  CHECK(same("J2") == "J1:J3 J6 ");
}

TEST_CASE("Iterative calculation of circular references") {
  yctest::Doc t;
  t.Set("A1", "=(A1+10)/2");  // converges to 10
  CHECK(!t.d.circular_cells.empty());  // iteration off: reported, and the cell shows 0 (Excel)
  CHECK(t.N("A1") == 0);

  t.d.iterate = true;
  t.d.max_change = 1e-9;
  t.d.RecalcAll();
  CHECK(t.d.circular_cells.empty());
  CHECK(std::fabs(t.N("A1") - 10) < 1e-6);

  // two cells referencing each other: B1 = C1/2 + 1, C1 = B1/2 + 1 -> both 2
  t.Set("B1", "=C1/2+1");
  t.Set("C1", "=B1/2+1");
  CHECK(std::fabs(t.N("B1") - 2) < 1e-6);
  CHECK(std::fabs(t.N("C1") - 2) < 1e-6);
  CHECK(t.d.last_stats().iterations > 0);

  // the iteration count is capped
  t.d.max_iterations = 3;
  t.Set("D1", "=D1+1");
  CHECK(t.N("D1") <= 4);
}

TEST_CASE("BindTopics: pushed values go straight into the bound cells") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("E1", "=SUM(A1:B1)");
  t.d.BindTopics(sh, yc::core::Rect{0, 0, 0, 1}, {"QUOTE|x", "QUOTE|y"});
  t.d.UpdateTopic("QUOTE|x", yc::core::Value::Number(2));
  t.d.UpdateTopic("QUOTE|y", yc::core::Value::Number(5));
  t.d.Recalc();
  CHECK(t.N("A1") == 2);
  CHECK(t.N("B1") == 5);
  CHECK(t.N("E1") == 7);  // formulas that use the cells recalculate
  CHECK(t.d.BoundTopics(sh, yc::core::Rect{0, 0, 0, 2}) == std::vector<std::string>{"QUOTE|x", "QUOTE|y", ""});
  // a cell bound later shows the last value at once
  t.d.BindTopics(sh, yc::core::Rect::Cell(1, 0), {"QUOTE|x"});
  CHECK(t.N("A2") == 2);
  CHECK(t.d.GetTopicStats().bound_cells == 3);
  t.d.UnbindTopics(sh, yc::core::Rect{0, 0, 0, 0});
  t.d.UpdateTopic("QUOTE|x", yc::core::Value::Number(9));
  t.d.Recalc();
  CHECK(t.N("A1") == 2);  // unbound: keeps its last value
  CHECK(t.N("A2") == 9);
  CHECK(t.d.GetTopicStats().updates == 3);
}

TEST_CASE("=QUOTE cells go on following their topics after two steps are taken back without a calculation between them") {
  // (two Ctrl+Z that reach the engine together, Undo of several steps from its list, or manual calculation)
  for (const bool redo : {false, true}) {
    CAPTURE(redo);
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "=QUOTE(\"x\")");
    t.Set("B1", "=A1*2");
    t.d.UpdateTopic("QUOTE|x", yc::core::Value::Number(5));
    t.d.Recalc();
    REQUIRE(t.N("B1") == 10);
    for (const uint32_t at : {5u, 6u}) {
      t.d.Begin("rows");
      t.d.InsertRows(sh, at, 1);
      t.d.Commit();
      t.d.Recalc();
    }
    REQUIRE(t.d.Undo());
    REQUIRE(t.d.Undo());
    if (redo) {
      REQUIRE(t.d.Redo());
      REQUIRE(t.d.Redo());
    }
    t.d.Recalc();
    t.d.UpdateTopic("QUOTE|x", yc::core::Value::Number(7));
    t.d.Recalc();
    CHECK(t.N("A1") == 7);
    CHECK(t.N("B1") == 14);
  }
}

TEST_CASE("the workbook's only =QUOTE follows its topic after it is taken back and brought back with the step after it") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.UpdateTopic("QUOTE|x", yc::core::Value::Number(5));
  t.d.Begin("type");
  t.d.SetInput(sh, 0, 0, "=QUOTE(\"x\")");
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.N("A1") == 5);
  t.d.Begin("rows");
  t.d.InsertRows(sh, 5, 1);
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.d.Undo());
  REQUIRE(t.d.Undo());
  t.d.Recalc();
  CHECK(t.V("A1").IsEmpty());
  REQUIRE(t.d.Redo());
  REQUIRE(t.d.Redo());  // (no calculation between the two)
  t.d.Recalc();
  t.d.UpdateTopic("QUOTE|x", yc::core::Value::Number(7));
  t.d.Recalc();
  CHECK(t.N("A1") == 7);
}

TEST_CASE("a copied sheet's =QUOTE cells follow their topics as the cells they were copied from") {
  for (const bool manual : {false, true}) {
    CAPTURE(manual);
    yctest::Doc t;
    const uint32_t src = t.sheet();
    t.Set("A1", "=QUOTE(\"x\")");
    t.Set("B1", "=A1*2");
    t.Set("C1", "=QUOTE(\"y\")+A1");
    t.d.UpdateTopic("QUOTE|x", yc::core::Value::Number(5));
    t.d.UpdateTopic("QUOTE|y", yc::core::Value::Number(1));
    t.d.Recalc();
    REQUIRE(t.N("C1") == 6);
    t.d.auto_calc = !manual;
    const uint32_t cp = t.d.CopySheet(src);
    REQUIRE(cp != 0);
    if (!manual) t.d.Recalc();
    CHECK(t.N("B1", cp) == 10);
    for (const double v : {7.0, 9.0}) {  // the first push after the copy, and one after the copy was calculated
      t.d.UpdateTopic("QUOTE|x", yc::core::Value::Number(v));
      if (manual) t.d.CalculateNow();
      else t.d.Recalc();
      for (const uint32_t s : {src, cp}) {
        CHECK(t.N("A1", s) == v);
        CHECK(t.N("B1", s) == v * 2);
        CHECK(t.N("C1", s) == v + 1);
      }
    }
  }
}

TEST_CASE("manual calculation: an entered formula is computed, its dependents wait for Recalc (as in Excel)") {
  yctest::Doc t;
  t.d.auto_calc = false;
  auto input = [&](uint32_t r, uint32_t c, const char* text) { t.d.SetInput(t.sheet(), r, c, text); };
  input(0, 0, "5");             // A1
  input(0, 1, "=A1*2");         // B1
  input(0, 2, "=SUM(A1:B1)");   // C1
  t.d.CalcEntered();
  CHECK(t.N("B1") == 10);  // entered: computed at once
  CHECK(t.N("C1") == 15);
  input(0, 0, "7");
  t.d.CalcEntered();
  CHECK(t.N("B1") == 10);  // a precedent changed: stays until F9
  CHECK(t.N("C1") == 15);
  CHECK(t.d.has_pending());
  t.d.Recalc();
  CHECK(t.N("B1") == 14);
  CHECK(t.N("C1") == 21);
  CHECK_FALSE(t.d.has_pending());
}

TEST_CASE("manual calculation: a sheet copied while its formulas wait is calculated by F9 as the sheet it came from") {
  yctest::Doc t;
  const uint32_t src = t.sheet();
  auto input = [&](uint32_t r, uint32_t c, const std::string& text) { t.d.SetInput(src, r, c, text); };
  input(0, 0, "5");              // A1
  input(0, 1, "=A1*2");          // B1
  input(0, 2, "=B1+1");          // C1 reads the formula that reads the changed cell
  input(2, 0, "=SEQUENCE(A1)");  // A3: an array as long as A1 says
  for (uint32_t r = 0; r < 100; ++r) input(r, 6, "=F" + std::to_string(r + 1) + "+1");  // G1:G100 read F
  t.d.Recalc();
  t.d.auto_calc = false;
  input(0, 0, "7");
  for (uint32_t r = 0; r < 100; ++r) input(r, 5, "1");  // more cells written than are marked one by one
  input(0, 3, "=A1+100");        // D1: entered, not calculated yet
  const uint32_t cp = t.d.CopySheet(src);
  REQUIRE(cp != 0);
  t.d.CalcEntered();
  CHECK(t.N("D1") == 107);
  CHECK(t.N("D1", cp) == 107);   // entered on the copy as on the source
  CHECK(t.N("B1", cp) == 10);    // what waits shows what it showed
  CHECK(t.N("G100", cp) == 1);
  t.d.CalculateNow();
  for (const uint32_t s : {src, cp}) {
    CHECK(t.N("B1", s) == 14);
    CHECK(t.N("C1", s) == 15);
    CHECK(t.N("A9", s) == 7);    // the array spilled to its new length
    CHECK(t.N("G1", s) == 2);
    CHECK(t.N("G100", s) == 2);
  }
  CHECK_FALSE(t.d.has_pending());
}

TEST_CASE("manual calculation: formulas entered that read each other, then a row inserted, are all calculated by F9") {
  // (two steps before the entered formulas are calculated once: a macro's, or two commands in quick succession)
  for (const int then : {0, 1, 2}) {
    CAPTURE(then);
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (uint32_t r = 0; r < 30; ++r) {
      for (uint32_t c = 0; c < 8; ++c) t.d.SetValue(sh, r, c, yc::core::Value::Number((r * 7 + c * 3) % 50), yc::engine::kSrcUser);
    }
    t.d.Recalc();
    t.d.auto_calc = false;
    t.d.Begin("enter");  // =C7*1 in A2, over A2:E20: A reads C, C reads E, E reads G
    for (uint32_t r = 1; r < 20; ++r) {
      for (uint32_t c = 0; c < 5; ++c) t.d.SetInput(sh, r, c, "=" + yc::core::CellA1(r + 5, c + 2) + "*1");
    }
    t.d.Commit();
    if (then == 1) {
      t.d.Begin("rows");
      t.d.InsertRows(sh, 3, 1);
      t.d.Commit();
    } else if (then == 2) {
      t.d.CalcEntered();  // calculated once as entered, some from cells not calculated yet
      t.d.Begin("type");
      t.d.SetInput(sh, 20, 7, "=A2+1");  // H21 reads one of them
      t.d.Commit();
    }
    t.d.CalcEntered();
    t.d.CalculateNow();
    const std::string got = yc::io::ContentDump(t.d.wb());
    t.d.RecalcAll();
    CHECK(got == yc::io::ContentDump(t.d.wb()));
    CHECK_FALSE(t.d.has_pending());
  }
}

TEST_CASE("manual calculation: a step made while a formula waits and taken back after F9 leaves the formula calculated") {
  // (a step undone by its whole version: one that writes over an array's cells)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "5");
  t.Set("B1", "=A1*2");
  t.Set("D1", "=SEQUENCE(3)");
  REQUIRE(t.N("D3") == 3);
  t.d.auto_calc = false;
  t.d.Begin("type");
  t.d.SetInput(sh, 0, 0, "7");  // B1 waits, showing 10
  t.d.Commit();
  t.d.CalcEntered();
  REQUIRE(t.N("B1") == 10);
  t.d.Begin("type");
  t.d.SetInput(sh, 1, 3, "9");  // D2, in the array's way
  t.d.Commit();
  t.d.CalcEntered();
  t.d.CalculateNow();
  REQUIRE(t.N("B1") == 14);
  REQUIRE(t.d.Undo());
  t.d.CalculateNow();
  CHECK(t.N("B1") == 14);
  CHECK(t.N("D3") == 3);
  REQUIRE(t.d.Redo());
  t.d.CalculateNow();
  CHECK(t.N("B1") == 14);
  REQUIRE(t.d.Undo());
  REQUIRE(t.d.Undo());  // A1 is 5 again
  t.d.CalculateNow();
  CHECK(t.N("B1") == 10);
}

TEST_CASE("manual calculation: typed and array formulas are computed as they are entered, pasted and filled ones at F9") {
  yctest::Doc t;
  t.d.auto_calc = false;
  auto input = [&](uint32_t r, uint32_t c, const char* text) { t.d.SetInput(t.sheet(), r, c, text); };
  input(0, 0, "5");       // A1
  input(1, 0, "7");       // A2
  input(2, 0, "9");       // A3
  input(0, 1, "=A1*2");   // B1
  t.d.CalcEntered();
  CHECK(t.N("B1") == 10);
  // a paste and Fill Down show the value copied until F9 (Excel 16, measured 2026-12-10, finder f13-2)
  const auto clip = t.d.Copy(t.sheet(), Rect::Cell(0, 1));
  t.d.Paste(t.sheet(), 1, 1, clip);
  t.d.FillDown(t.sheet(), Rect{1, 1, 2, 1});
  t.d.CalcEntered();
  CHECK(t.N("B2") == 10);
  CHECK(t.N("B3") == 10);
  t.d.Recalc();
  CHECK(t.N("B2") == 14);
  CHECK(t.N("B3") == 18);
  // Ctrl+Shift+Enter
  CHECK(t.d.SetArrayFormula(t.sheet(), Rect{3, 1, 3, 1}, "SUM(A1:A3)"));
  t.d.CalcEntered();
  CHECK(t.N("B4") == 21);
  CHECK_FALSE(t.d.has_pending());
}

TEST_CASE("a formula past the last column is refused instead of writing outside the tile directory") {
  yctest::Doc t;
  std::string err;
  CHECK_FALSE(t.d.SetFormula(t.sheet(), 0, 16384, "1", &err));
  CHECK_FALSE(t.d.SetFormula(t.sheet(), 0, 0xFFFFFFFFu, "1", &err));
  CHECK(t.d.SetFormula(t.sheet(), 0, 16383, "1", &err));  // XFD1 is fine
}

TEST_CASE("CurrentRegion is linear in the region's size and stops at blank rows and columns") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (uint32_t r = 0; r < 20000; ++r)
    for (uint32_t c = 0; c < 5; ++c) t.d.SetValue(sh, r, c, yc::core::Value::Number(r + c), yc::engine::kSrcPython);
  t.d.SetValue(sh, 29, 6, yc::core::Value::Number(1), yc::engine::kSrcPython);   // an island at G30:H31
  t.d.SetValue(sh, 30, 7, yc::core::Value::Number(1), yc::engine::kSrcPython);
  t.d.Recalc();
  const auto& s = *t.d.S(sh);
  CHECK(yc::engine::CurrentRegion(s, 10, 2) == Rect{0, 0, 19999, 4});   // was quadratic: ~4e8 cell probes for this
  CHECK(yc::engine::CurrentRegion(s, 19999, 0) == Rect{0, 0, 19999, 4});
  CHECK(yc::engine::CurrentRegion(s, 29, 6) == Rect{29, 6, 30, 7});      // diagonal neighbours count, as in Excel
  CHECK(yc::engine::CurrentRegion(s, 25, 6) == Rect{25, 6, 25, 6});      // an empty cell with nothing around it
  CHECK(yc::engine::CurrentRegion(s, 100, 9) == Rect{100, 9, 100, 9});
}

TEST_CASE("Inserting or deleting cells recalculates ranges that reach past the shifted band") {
  yctest::Doc t;
  for (uint32_t r = 0; r < 30; ++r) {
    for (uint32_t c = 0; c < 8; ++c) t.d.SetInput(t.sheet(), r, c, std::to_string(r + 1));
  }
  t.Set("J5", "=SUM(A11:H28)");    // A:C shift, D:H stay: the text stays, the cells read change
  t.Set("J6", "=SUMIF(A11:H28,\">10\")");
  t.Set("J7", "=SUM(B15)");        // moves with its cell: same value
  REQUIRE(t.N("J5") == 2808);
  t.d.InsertCells(t.sheet(), Rect{8, 0, 29, 2}, true);  // A9:C30, shift down
  t.d.Recalc();
  CHECK(t.N("J5") == 1755);
  CHECK(t.N("J6") == 1755);
  CHECK(t.N("J7") == 15);
  t.d.DeleteCells(t.sheet(), Rect{8, 0, 29, 2}, true);  // and back up
  t.d.Recalc();
  // A11:C28 lie wholly in the deleted cells: the range loses those columns (Excel, measured: delete_up_B2_B5)
  CHECK(t.F("J5") == "=SUM(D11:H28)");
  CHECK(t.N("J5") == 1755);
  t.Set("J5", "=SUM(A11:H28)");
  CHECK(t.N("J5") == 2808);
  t.d.InsertCells(t.sheet(), Rect{9, 1, 11, 3}, false);  // B10:D12, shift right
  t.d.Recalc();
  CHECK(t.N("J5") == 2739);
  t.d.DeleteCells(t.sheet(), Rect{9, 1, 11, 3}, false);
  t.d.Recalc();
  CHECK(t.N("J5") == 2808);
}

TEST_CASE("Sheet names: at most 31 characters, counted in characters (not bytes)") {
  yctest::Doc t;
  const uint32_t s = t.sheet();
  std::string err;
  CHECK(t.d.RenameSheet(s, std::string(31, 'A'), &err));
  CHECK_FALSE(t.d.RenameSheet(s, std::string(32, 'A'), &err));  // 32 ASCII letters are only 32 bytes, still too many
  CHECK(err.find("31") != std::string::npos);
  std::string cjk;
  for (int i = 0; i < 31; ++i) cjk += "\xE5\x8F\xB0";  // 31 characters of 3 bytes each
  CHECK(t.d.RenameSheet(s, cjk, &err));
  CHECK_FALSE(t.d.RenameSheet(s, cjk + "\xE5\x8F\xB0", &err));
  CHECK(t.d.S(s)->name == cjk);
}

TEST_CASE("Without iteration a circular reference shows 0 and doesn't grow at each calculation") {
  yctest::Doc t;
  t.Set("C1", "=C1+1");
  REQUIRE(!t.d.circular_cells.empty());
  CHECK(t.N("C1") == 0);
  t.d.CalculateNow();
  CHECK(t.N("C1") == 0);
  t.d.RecalcAll();
  CHECK(t.N("C1") == 0);
  t.Set("F1", "5");  // an edit elsewhere
  CHECK(t.N("C1") == 0);
  t.Set("C1", "=1+1");  // broken: calculated again
  CHECK(t.N("C1") == 2);
}

TEST_CASE("CurrentRegion asks the cells that are there: the same region as a walk cell by cell, and a sheet's width and height at once") {
  // A region whose first row and last column are full is the sheet's width times its height: each row it grew by asked
  // every cell of that row, 17 billion in all, and the frame that looks for a typed cell's list never ended (a table
  // made over a sheet used to its last cell, a formula in its last column, then a cell typed under it)
  const auto reference = [](const yc::model::Sheet& sh, uint32_t r, uint32_t c) {  // the region by its definition
    Rect a = Rect::Cell(r, c);
    std::vector<Rect> held;
    for (const Rect& m : *sh.merges) {
      if (!m.IsCell() && !sh.IsEmptyCell(m.r0, m.c0)) held.push_back(m);
    }
    const auto occupied = [&](int64_t rr, int64_t cc) {
      if (rr < 0 || cc < 0 || rr >= sh.row_limit || cc >= sh.col_limit) return false;
      if (!sh.IsEmptyCell(static_cast<uint32_t>(rr), static_cast<uint32_t>(cc))) return true;
      return std::any_of(held.begin(), held.end(), [&](const Rect& m) { return m.Contains(static_cast<uint32_t>(rr), static_cast<uint32_t>(cc)); });
    };
    for (const Rect& m : held) {
      if (m.Contains(r, c)) a = m;
    }
    for (bool grew = true; grew;) {
      grew = false;
      const int64_t r0 = int64_t{a.r0} - 1, r1 = int64_t{a.r1} + 1, c0 = int64_t{a.c0} - 1, c1 = int64_t{a.c1} + 1;
      const auto row = [&](int64_t rr) {
        for (int64_t cc = c0; cc <= c1; ++cc) {
          if (occupied(rr, cc)) return true;
        }
        return false;
      };
      const auto col = [&](int64_t cc) {
        for (int64_t rr = r0; rr <= r1; ++rr) {
          if (occupied(rr, cc)) return true;
        }
        return false;
      };
      if (row(r0)) --a.r0, grew = true;
      if (row(r1)) ++a.r1, grew = true;
      if (col(c0)) --a.c0, grew = true;
      if (col(c1)) ++a.c1, grew = true;
    }
    return a;
  };
  // random cells around the edges of the tiles (256 rows, 16 columns), values and formulas, merged cells with and
  // without something in them
  uint64_t seed = 20261227;
  const auto next = [&](uint32_t n) {
    seed = seed * 6364136223846793005ull + 1442695040888963407ull;
    return static_cast<uint32_t>((seed >> 33) % n);
  };
  for (int round = 0; round < 120; ++round) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const uint32_t r_base = 236 + next(8), c_base = 6 + next(8), rows = 20 + next(30), cols = 10 + next(30);
    const uint32_t one_in = 2 + next(9);
    for (uint32_t r = 0; r < rows; ++r) {
      for (uint32_t c = 0; c < cols; ++c) {
        if (next(one_in)) continue;
        if (next(4) == 0) t.d.SetInput(sh, r_base + r, c_base + c, "=1+1");
        else t.d.SetValue(sh, r_base + r, c_base + c, yc::core::Value::Number(r + c), yc::engine::kSrcPython);
      }
    }
    for (uint32_t k = next(4); k > 0; --k) {
      const uint32_t r = r_base + next(rows), c = c_base + next(cols);
      t.d.Merge(sh, Rect{r, c, r + 1 + next(3), c + 1 + next(3)});
      if (next(2)) t.d.SetValue(sh, r, c, yc::core::Value(), yc::engine::kSrcPython);  // (an empty merged cell is no data)
    }
    t.d.Recalc();
    const auto& s = *t.d.S(sh);
    for (int k = 0; k < 25; ++k) {
      const uint32_t r = r_base + next(rows + 4) - 2, c = c_base + next(cols + 4) - 2;
      const Rect want = reference(s, r, c), got = yc::engine::CurrentRegion(s, r, c);
      if (!(got == want)) {
        FAIL("round " << round << ": from " << r << "," << c << " the region is " << got.r0 << "," << got.c0 << ":" << got.r1 << "," << got.c1 << ", by its cells "
                      << want.r0 << "," << want.c0 << ":" << want.r1 << "," << want.c1);
      }
    }
  }
  // a row across the sheet and a column down it: the region is the sheet, found in a moment
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last_col = yc::core::kMaxCols - 1, last_row = 1048575;
  std::vector<yc::core::Value> across(yc::core::kMaxCols, yc::core::Value::String("h")), down(last_row + 1, yc::core::Value::Number(1));
  t.d.SetValues(sh, Rect{0, 0, 0, last_col}, across);
  t.d.SetValues(sh, Rect{0, last_col, last_row, last_col}, down);
  const auto t0 = std::chrono::steady_clock::now();
  CHECK(yc::engine::CurrentRegion(*t.d.S(sh), 0, last_col) == Rect{0, 0, last_row, last_col});
  CHECK(yc::engine::CurrentRegion(*t.d.S(sh), last_row, last_col) == Rect{0, 0, last_row, last_col});
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - t0).count() < yctest::TimeLimit(3.0));
}

TEST_CASE("CurrentRegion takes a merged cell that holds something whole (Excel 16, measured)") {
  // 2026-12-03, macro_diff seed 404: taken cell by cell, Sort from a merged cell cut the merges of its list in two
  struct Case {
    std::vector<std::pair<const char*, const char*>> vals;
    std::vector<const char*> merges;
    std::vector<std::pair<const char*, const char*>> want;  // cell, its region
  };
  const Case cases[] = {
      {{{"A10", "b"}, {"A11", "a"}}, {"A10:B10", "A11:B11"}, {{"A10", "A10:B11"}, {"A11", "A10:B11"}, {"B10", "A10:B11"}}},
      {{{"A10", "b"}, {"A11", "a"}}, {"A10:B10"}, {{"A10", "A10:B11"}, {"A11", "A10:B11"}}},
      {{{"A1", "x"}, {"B3", "y"}}, {"B3:C5"}, {{"A1", "A1"}, {"B3", "B3:C5"}, {"C5", "B3:C5"}}},
      {{{"A1", "x"}, {"B2", "y"}, {"D5", "z"}}, {"B2:C4"}, {{"A1", "A1:D5"}, {"B2", "A1:D5"}, {"D5", "A1:D5"}}},
      {{{"B2", "y"}, {"E3", "z"}}, {"B2:D2"}, {{"B2", "B2:E3"}, {"E3", "B2:E3"}}},
      {{{"B2", "y"}, {"B6", "z"}}, {"B2:B5"}, {{"B2", "B2:B6"}, {"B6", "B2:B6"}}},
      {{{"A1", "h"}, {"A2", "1"}, {"C1", "k"}}, {"A3:C3"}, {{"A1", "A1:A2"}, {"C1", "C1"}}},  // an empty merged cell is no data
  };
  for (const Case& k : cases) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (const auto& [a, v] : k.vals) t.Set(a, v);
    for (const char* m : k.merges) REQUIRE(t.d.Merge(sh, yctest::Doc::Range(m)));
    for (const auto& [a, want] : k.want) {
      const auto p = yctest::Doc::P(a);
      CHECK(yc::engine::CurrentRegion(*t.d.S(sh), p.row, p.col) == yctest::Doc::Range(want));
    }
  }
}

TEST_CASE("finders f19-7, f19-8: a topic keeps a value pushed before any cell used it, and a protected sheet updates") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.UpdateTopic("QUOTE|QB1", yc::core::Value::Number(600));  // nothing uses it yet
  t.d.BindTopics(sh, yc::core::Rect::Cell(0, 2), {"QUOTE|QB1"});
  CHECK(t.N("C1") == 600);
  // a protected sheet: the bound locked cell still takes the pushed values
  yc::model::SheetProtection pr;
  pr.on = true;
  REQUIRE(t.d.ProtectSheet(sh, pr, ""));
  t.d.UpdateTopic("QUOTE|QB1", yc::core::Value::Number(610));
  CHECK(t.N("C1") == 610);
}

TEST_CASE("finder f19-6: bound cells move with inserted and deleted rows, sorts and cuts, and Undo puts them back") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A2", "AAPL");
  t.Set("A3", "MSFT");
  t.Set("A4", "TSMC");
  t.d.BindTopics(sh, yc::core::Rect{1, 1, 3, 1}, {"AAPL.bid", "MSFT.bid", "TSMC.bid"});
  t.d.UpdateTopic("AAPL.bid", yc::core::Value::Number(185));
  t.d.UpdateTopic("MSFT.bid", yc::core::Value::Number(370));
  t.d.UpdateTopic("TSMC.bid", yc::core::Value::Number(112));
  const size_t depth = t.d.UndoDepth();
  t.d.Begin("Insert");
  t.d.InsertRows(sh, 2, 1);  // a row above MSFT
  t.d.Commit();
  t.Set("A3", "NVDA");
  t.d.UpdateTopic("MSFT.bid", yc::core::Value::Number(371));
  t.d.UpdateTopic("TSMC.bid", yc::core::Value::Number(113));
  CHECK(t.N("B4") == 371);  // beside MSFT, now in row 4
  CHECK(t.N("B5") == 113);
  CHECK(t.V("B3").IsEmpty());
  // Undo of the inserted row and the typing: the bindings are back beside their symbols
  while (t.d.UndoDepth() > depth) t.d.Undo();
  t.d.UpdateTopic("MSFT.bid", yc::core::Value::Number(372));
  CHECK(t.T("A3") == "MSFT");
  CHECK(t.N("B3") == 372);
  // a sort of the rows takes the bindings with them
  t.d.Sort(sh, yc::core::Rect{1, 0, 3, 1}, {yc::engine::SortKey{0, true}}, false);  // Z to A: TSMC, MSFT, AAPL
  t.d.UpdateTopic("AAPL.bid", yc::core::Value::Number(190));
  CHECK(t.T("A4") == "AAPL");
  CHECK(t.N("B4") == 190);
}

TEST_CASE("bound cells are beside their symbols again after Undo and Redo of a sort, a cut and Remove Duplicates") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A2", "AAPL");
  t.Set("A3", "MSFT");
  t.Set("A4", "TSMC");
  t.d.BindTopics(sh, yc::core::Rect{1, 1, 3, 1}, {"AAPL.bid", "MSFT.bid", "TSMC.bid"});
  double base = 0;
  auto tick = [&] {
    base += 1000;
    t.d.UpdateTopic("AAPL.bid", yc::core::Value::Number(base + 1));
    t.d.UpdateTopic("MSFT.bid", yc::core::Value::Number(base + 2));
    t.d.UpdateTopic("TSMC.bid", yc::core::Value::Number(base + 3));
  };
  // each symbol of A2:A9 has its own topic's last price beside it, in column `col`
  auto beside = [&](const char* col) {
    for (int r = 2; r <= 9; ++r) {
      const std::string s = t.T(("A" + std::to_string(r)).c_str());
      if (s.empty()) continue;
      const double want = base + (s == "AAPL" ? 1 : s == "MSFT" ? 2 : 3);
      if (t.N((col + std::to_string(r)).c_str()) != want) return false;
    }
    return true;
  };
  tick();
  REQUIRE(beside("B"));
  SECTION("a sort") {
    t.d.Begin("Sort");
    t.d.Sort(sh, yc::core::Rect{1, 0, 3, 1}, {yc::engine::SortKey{0, true}}, false);  // Z to A: TSMC, MSFT, AAPL
    t.d.Commit();
    tick();
    REQUIRE(t.T("A2") == "TSMC");
    CHECK(beside("B"));
    REQUIRE(t.d.Undo());
    REQUIRE(t.T("A2") == "AAPL");
    CHECK(beside("B"));  // the latest prices, without a tick since
    tick();
    CHECK(beside("B"));
    REQUIRE(t.d.Redo());
    REQUIRE(t.T("A2") == "TSMC");
    CHECK(beside("B"));
    tick();
    CHECK(beside("B"));
  }
  SECTION("a cut") {
    t.d.Begin("Move");
    REQUIRE(t.d.MoveCells(sh, yc::core::Rect{1, 1, 3, 1}, sh, 1, 3));  // B2:B4 to D2
    t.d.Commit();
    tick();
    CHECK(beside("D"));
    CHECK(t.V("B2").IsEmpty());
    REQUIRE(t.d.Undo());
    CHECK(beside("B"));
    CHECK(t.V("D2").IsEmpty());
    tick();
    CHECK(beside("B"));
    CHECK(t.V("D2").IsEmpty());  // nothing ticks where the cells had been moved to
    REQUIRE(t.d.Redo());
    CHECK(beside("D"));
    tick();
    CHECK(beside("D"));
    CHECK(t.V("B2").IsEmpty());
  }
  SECTION("Remove Duplicates") {
    t.Set("A5", "MSFT");
    t.Set("A6", "TSMC");
    t.d.BindTopics(sh, yc::core::Rect{4, 1, 5, 1}, {"MSFT.bid", "TSMC.bid"});
    t.Set("A3", "AAPL");  // AAPL, AAPL, TSMC, MSFT, TSMC, each bound to its own topic
    t.d.BindTopics(sh, yc::core::Rect::Cell(2, 1), {"AAPL.bid"});
    tick();
    REQUIRE(beside("B"));
    t.d.Begin("Remove Duplicates");
    CHECK(t.d.RemoveDuplicates(sh, yc::core::Rect{1, 0, 5, 1}, {0}, false) == 2);
    t.d.Commit();
    REQUIRE(t.T("A3") == "TSMC");
    REQUIRE(t.T("A4") == "MSFT");
    tick();
    CHECK(beside("B"));
    CHECK(t.V("B5").IsEmpty());  // nothing ticks under the list
    CHECK(t.V("B6").IsEmpty());
    REQUIRE(t.d.Undo());
    REQUIRE(t.T("A6") == "TSMC");
    CHECK(beside("B"));
    tick();
    CHECK(beside("B"));
  }
}

TEST_CASE("a quote board's bound cells stay beside their rows however the rows and cells move, with Undo and Redo") {
  struct Row {
    std::string id, topic;  // topic: what the row's cell of the bound column shows ("": not bound)
  };
  struct Board {
    uint32_t top = 4, kc = 2, bc = 3;  // its first row, the symbols' column, the bound column
    std::vector<Row> rows;
  };
  for (uint32_t seed = 1; seed <= 80; ++seed) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    uint64_t state = seed * 0x9E3779B97F4A7C15ULL + 1;
    auto rnd = [&](size_t n) {
      state = state * 6364136223846793005ULL + 1442695040888963407ULL;
      return static_cast<uint32_t>((state >> 33) % n);
    };
    Board b;
    uint32_t ids = 0;
    auto fresh = [&] {
      char s[16];
      std::snprintf(s, sizeof s, "S%03u", ids++);
      return std::string(s);
    };
    std::vector<std::string> topics;
    for (uint32_t i = 0; i < 8; ++i) {
      const std::string id = fresh();
      b.rows.push_back(Row{id, id + ".px"});
      t.d.SetInput(sh, b.top + i, b.kc, id);
      topics.push_back(id + ".px");
    }
    t.d.BindTopics(sh, Rect{b.top, b.bc, b.top + 7, b.bc}, topics);
    std::map<std::string, double> last;
    double clock = 0;
    auto tick = [&](bool all) {
      for (const std::string& name : topics) {
        if (!all && rnd(2)) continue;
        last[name] = ++clock;
        t.d.UpdateTopic(name, yc::core::Value::Number(clock));
      }
    };
    tick(true);
    // "": every row holds its symbol, its bound cell shows its own topic's last price, and no other cell is bound
    auto wrong = [&]() -> std::string {
      size_t bound = 0;
      for (size_t i = 0; i < b.rows.size(); ++i) {
        const uint32_t r = b.top + static_cast<uint32_t>(i);
        const std::string at = "row " + std::to_string(r + 1) + " (" + b.rows[i].id + "): ";
        const std::string id = yc::engine::DisplayTextOf(t.d.GetValue(sh, r, b.kc), "General");
        if (id != b.rows[i].id) return at + "the symbol is " + id;
        const std::string topic = t.d.BoundTopics(sh, Rect::Cell(r, b.bc))[0];
        if (topic != b.rows[i].topic) return at + "bound to '" + topic + "', not '" + b.rows[i].topic + "'";
        const yc::core::Value& v = t.d.GetValue(sh, r, b.bc);
        if (topic.empty()) {
          if (!v.IsEmpty()) return at + "a value in a cell that isn't bound";
          continue;
        }
        ++bound;
        if (v.AsDouble() != last[topic]) return at + "shows " + std::to_string(v.AsDouble()) + ", the last price is " + std::to_string(last[topic]);
      }
      if (t.d.GetTopicStats().bound_cells != bound) return std::to_string(t.d.GetTopicStats().bound_cells) + " cells are bound, the board has " + std::to_string(bound);
      return "";
    };
    std::vector<Board> undo, redo;
    std::string log;
    for (int step = 0; step < 60; ++step) {
      const uint32_t n = static_cast<uint32_t>(b.rows.size());
      const uint32_t c0 = std::min(b.kc, b.bc), c1 = std::max(b.kc, b.bc);
      const Rect all{b.top, c0, b.top + n - 1, c1};
      const Board before = b;
      const size_t depth = t.d.UndoDepth();
      const uint32_t op = rnd(16);
      std::string what = "-";
      if (op == 13) {
        if (!undo.empty()) {
          REQUIRE(t.d.Undo());
          redo.push_back(b);
          b = undo.back();
          undo.pop_back();
          what = "Undo";
        }
      } else if (op == 14) {
        if (!redo.empty()) {
          REQUIRE(t.d.Redo());
          undo.push_back(b);
          b = redo.back();
          redo.pop_back();
          what = "Redo";
        }
      } else {
        t.d.Begin("Step");
        switch (op) {
          case 0: {
            const bool descending = rnd(2) != 0;
            what = descending ? "sorted Z to A" : "sorted A to Z";
            t.d.Sort(sh, all, {yc::engine::SortKey{b.kc, descending}}, false);
            std::stable_sort(b.rows.begin(), b.rows.end(), [&](const Row& x, const Row& y) { return descending ? x.id > y.id : x.id < y.id; });
            break;
          }
          case 1: {
            if (n < 2) break;
            const uint32_t i = 1 + rnd(n - 1);
            what = "a row inserted inside";
            t.d.InsertRows(sh, b.top + i, 1);
            const std::string id = fresh();
            t.d.SetInput(sh, b.top + i, b.kc, id);
            b.rows.insert(b.rows.begin() + i, Row{id, ""});
            break;
          }
          case 2:
            what = "a row inserted above";
            t.d.InsertRows(sh, rnd(b.top + 1), 1);
            ++b.top;
            break;
          case 3: {
            if (n < 3) break;
            const uint32_t i = rnd(n);
            what = "a row deleted";
            t.d.DeleteRows(sh, b.top + i, 1);
            b.rows.erase(b.rows.begin() + i);
            break;
          }
          case 4:
            if (b.top == 0) break;
            what = "a row above deleted";
            t.d.DeleteRows(sh, rnd(b.top), 1);
            --b.top;
            break;
          case 5: {
            const uint32_t c = rnd(c1 + 1);
            what = "a column inserted";
            t.d.InsertCols(sh, c, 1);
            if (c <= b.kc) ++b.kc;
            if (c <= b.bc) ++b.bc;
            break;
          }
          case 6: {
            std::vector<uint32_t> others;
            for (uint32_t c = 0; c < c1; ++c) {
              if (c != b.kc && c != b.bc) others.push_back(c);
            }
            if (others.empty()) break;
            const uint32_t c = others[rnd(others.size())];
            what = "a column deleted";
            t.d.DeleteCols(sh, c, 1);
            if (c < b.kc) --b.kc;
            if (c < b.bc) --b.bc;
            break;
          }
          case 7: {
            const uint32_t w = c1 - c0 + 1;
            const uint32_t dc = c0 >= w + 1 && rnd(2) ? c0 - w - 1 : c1 + 2;
            const uint32_t dr = rnd(8);
            what = "the board cut and pasted";
            if (!t.d.MoveCells(sh, all, sh, dr, dc)) break;
            b.top = dr;
            b.kc = b.kc - c0 + dc;
            b.bc = b.bc - c0 + dc;
            break;
          }
          case 8: {
            std::vector<uint32_t> to;
            for (uint32_t c = c0 ? c0 - 1 : 0; c <= c1 + 2; ++c) {
              if (c != b.kc && c != b.bc) to.push_back(c);
            }
            const uint32_t nc = to[rnd(to.size())];
            what = "the bound column cut and pasted";
            if (!t.d.MoveCells(sh, Rect{b.top, b.bc, b.top + n - 1, b.bc}, sh, b.top, nc)) break;
            b.bc = nc;
            break;
          }
          case 9: {
            const uint32_t i = rnd(n), j = rnd(n);
            if (i == j) break;
            what = "a symbol typed twice";
            t.d.SetInput(sh, b.top + i, b.kc, b.rows[j].id);
            b.rows[i].id = b.rows[j].id;
            break;
          }
          case 10: {
            what = "Remove Duplicates";
            t.d.RemoveDuplicates(sh, all, {b.kc}, false);
            std::vector<Row> kept;
            std::set<std::string> seen;
            for (const Row& r : b.rows) {
              if (seen.insert(r.id).second) kept.push_back(r);
            }
            b.rows = kept;
            break;
          }
          case 11: {
            const uint32_t i = rnd(n);
            what = "cells inserted, the rest shifted down";
            if (!t.d.InsertCells(sh, Rect{b.top + i, c0, b.top + i, c1}, true)) break;
            const std::string id = fresh();
            t.d.SetInput(sh, b.top + i, b.kc, id);
            b.rows.insert(b.rows.begin() + i, Row{id, ""});
            break;
          }
          case 12: {
            if (n < 3) break;
            const uint32_t i = rnd(n);
            what = "cells deleted, the rest shifted up";
            t.d.DeleteCells(sh, Rect{b.top + i, c0, b.top + i, c1}, true);
            b.rows.erase(b.rows.begin() + i);
            break;
          }
          default: break;
        }
        t.d.Commit();
        if (t.d.UndoDepth() > depth) {
          undo.push_back(before);
          redo.clear();
        }
      }
      if (rnd(2)) tick(false);
      log += what + "; ";
      INFO("seed " << seed << ": " << log);
      REQUIRE(wrong() == "");
    }
  }
}

TEST_CASE("finder f21-1: a ticking topic doesn't empty the undo list; Undo of deleted rows keeps the latest price") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 5; ++r) t.Set(("A" + std::to_string(r)).c_str(), std::to_string(r * 10).c_str());
  t.d.BindTopics(sh, yc::core::Rect::Cell(0, 5), {"TW.2330"});  // F1
  t.d.UpdateTopic("TW.2330", yc::core::Value::Number(600));
  t.d.Begin("Delete Rows");
  t.d.DeleteRows(sh, 2, 2);  // rows 3:4
  t.d.Commit();
  const size_t depth = t.d.UndoDepth();
  REQUIRE(depth > 0);
  t.d.UpdateTopic("TW.2330", yc::core::Value::Number(601));  // a tick after the step
  CHECK(t.d.UndoDepth() == depth);
  REQUIRE(t.d.Undo());
  CHECK(t.N("A3") == 30);  // the rows are back
  CHECK(t.N("F1") == 601);  // with the latest price
}

TEST_CASE("finder f21-5: the undo list keeps a budget of cells, dropping its oldest steps") {
  yctest::Doc t;
  t.d.undo_cell_budget = 40'000;
  for (int i = 0; i < 5; ++i) {
    t.d.Begin("Fill");
    std::vector<yc::core::Value> v(1000, yc::core::Value::Number(i));
    t.d.SetValues(t.sheet(), yc::core::Rect{0, 0, 999, 0}, v, yc::engine::kSrcUser);
    t.d.Commit();
  }
  // a step keeps the four tiles its 1,000 cells are in (16,384 cells): two of them fit in 40,000, with the newest,
  // which weighs its 1,000 cells until the next step tells what it keeps
  CHECK(t.d.UndoDepth() == 3);
  t.d.Undo();
  CHECK(t.V("A1").AsDouble() == 3);
}

TEST_CASE("a step taken back keeps what a script keeps in the sheet's store, and protection ends the steps before it") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  auto store = [&](const char* key) {
    const auto& m = *t.d.S(sh)->store;
    const auto it = m.find(key);
    return it == m.end() ? std::string("(none)") : it->second;
  };
  t.d.M(sh)->store.mut()["last_order"] = "100";
  t.d.Begin("Insert");
  t.d.InsertRows(sh, 5, 1);  // taken back with the whole workbook
  t.d.Commit();
  t.d.M(sh)->store.mut()["last_order"] = "250";  // the script goes on
  t.d.M(sh)->store.mut()["added"] = "x";
  REQUIRE(t.d.Undo());
  CHECK(store("last_order") == "250");
  CHECK(store("added") == "x");
  REQUIRE(t.d.Redo());
  CHECK(store("last_order") == "250");
  // a sheet protected: the steps before can't be taken back, with their whole version (which wasn't protected) or by
  // their cells (which are locked now)
  t.d.Begin("Typing");
  t.d.SetInput(sh, 0, 0, "2");
  t.d.Commit();
  REQUIRE(t.d.UndoDepth() == 2);
  yc::model::SheetProtection p;
  REQUIRE(t.d.ProtectSheet(sh, p, "pw"));
  CHECK(t.d.UndoDepth() == 0);
  CHECK_FALSE(t.d.Undo());
  CHECK(t.d.S(sh)->protection->on);
  // protected again the same way: nothing changes, nothing ends
  REQUIRE(t.d.UnprotectSheet(sh, "pw"));
  t.d.Begin("Typing");
  t.d.SetInput(sh, 0, 0, "3");
  t.d.Commit();
  REQUIRE(t.d.ProtectSheet(sh, p, "pw"));
  CHECK(t.d.UndoDepth() == 0);
  REQUIRE(t.d.ProtectSheet(sh, p, "pw"));
  // the workbook's structure protected: a sheet added before stays
  REQUIRE(t.d.UnprotectSheet(sh, "pw"));
  t.d.Begin("Insert Sheet");
  t.d.AddSheet("Second");
  t.d.Commit();
  const size_t sheets = t.d.wb().sheets.size();
  REQUIRE(t.d.ProtectWorkbook("pw", true, false));
  CHECK_FALSE(t.d.Undo());
  CHECK(t.d.wb().sheets.size() == sheets);
  CHECK(t.d.wb().protect_structure);
}

TEST_CASE("a step taken back leaves alerts, parameter cells, safety settings, the change log and the file's password") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  auto typed = [&] {
    t.d.Begin("Typing");
    t.d.SetInput(sh, 3, 3, "9");
    t.d.Commit();
  };
  auto inserted = [&] {
    t.d.Begin("Insert");
    t.d.InsertRows(sh, 8, 1);  // taken back with the whole workbook
    t.d.Commit();
  };
  inserted();
  typed();
  REQUIRE(t.d.UndoDepth() == 2);
  SECTION("an alert rule set in its dialog or by a script") {
    yc::model::AlertRule rule;
    rule.name = "Limit";
    rule.sheet = sh;
    rule.range = Rect::Cell(0, 0);
    t.d.SetAlert(rule);
    CHECK(t.d.UndoDepth() == 1);  // the step taken back by its cell stays
    REQUIRE(t.d.Undo());
    CHECK_FALSE(t.d.Undo());
    CHECK(t.d.wb().alerts->size() == 1);
    inserted();
    CHECK(t.d.RemoveAlert("Limit"));
    CHECK_FALSE(t.d.Undo());
    CHECK(t.d.wb().alerts->empty());
  }
  SECTION("a parameter cell") {
    yc::model::ParameterDef def;
    def.sheet = sh;
    def.row = 0;
    def.col = 0;
    def.has_max = true;
    def.max = 10;
    REQUIRE(t.d.SetParameter(def, nullptr));
    CHECK(t.d.UndoDepth() == 1);
    REQUIRE(t.d.Undo());
    CHECK_FALSE(t.d.Undo());
    CHECK(t.d.wb().parameters->size() == 1);
  }
  SECTION("the safety settings") {
    yc::model::SafetySettings s = *t.d.wb().safety;
    s.kill_macro = "flatten_all";
    t.d.SetSafetySettings(s);
    CHECK(t.d.UndoDepth() == 1);
    REQUIRE(t.d.Undo());
    CHECK_FALSE(t.d.Undo());
    CHECK(t.d.wb().safety->kill_macro == "flatten_all");
  }
  SECTION("the change log and the file's password stay, with the steps") {
    yc::model::AuditEntry e;
    e.kind = "order";
    e.target = "TXF";
    t.d.AddAudit(e);
    t.d.wb_mut().open_password = "secret";
    CHECK(t.d.UndoDepth() == 2);  // a line of the log ends no step
    REQUIRE(t.d.Undo());
    REQUIRE(t.d.Undo());
    CHECK(t.d.wb().audit_log->size() == 1);
    CHECK(t.d.wb().open_password == "secret");
    REQUIRE(t.d.Redo());
    CHECK(t.d.wb().audit_log->size() == 1);
    CHECK(t.d.wb().open_password == "secret");
  }
}

TEST_CASE("a script's cut ends the steps on the cells it moved, and those before them") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto type = [&](const char* a1, const char* text) {
    t.d.Begin("Typing");
    t.d.SetInput(sh, yctest::Doc::P(a1).row, yctest::Doc::P(a1).col, text);
    t.d.Commit();
  };
  type("H1", "oldest");
  type("B5", "50");
  type("B5", "555");  // the step on a cell the script moves
  type("E3", "beside");
  REQUIRE(t.d.UndoDepth() == 4);
  REQUIRE(t.d.MoveCells(sh, yctest::Doc::Range("B4:B6"), sh, 3, 3));  // to D4, as Range.Cut does: no step of its own
  t.d.ForgetStepsOver(sh, yctest::Doc::Range("B4:B6"), sh, yctest::Doc::Range("D4:D6"));
  CHECK(t.d.UndoDepth() == 1);  // the step beside stays
  REQUIRE(t.d.Undo());
  CHECK(t.V("E3").IsEmpty());
  CHECK_FALSE(t.d.Undo());
  CHECK(t.N("D5") == 555);
  CHECK(t.V("B5").IsEmpty());  // nothing came back where the cell had been
  CHECK(t.T("H1") == "oldest");
  // a step taken back that would be brought again over the moved cells goes too
  type("D5", "7");
  REQUIRE(t.d.Undo());
  REQUIRE(t.d.RedoDepth() == 1);
  REQUIRE(t.d.MoveCells(sh, yctest::Doc::Range("D4:D6"), sh, 3, 5));  // to F4
  t.d.ForgetStepsOver(sh, yctest::Doc::Range("D4:D6"), sh, yctest::Doc::Range("F4:F6"));
  CHECK(t.d.RedoDepth() == 0);
  CHECK(t.N("F5") == 555);
}

TEST_CASE("the undo list's budget counts what a feed or a script rewrote between a person's steps") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.undo_cell_budget = 2'000'000;
  // a block a script rewrites in full: 100 tiles of values, 409,600 cells
  const yc::core::Rect block{0, 0, 25599, 15};
  std::vector<yc::core::Value> v(static_cast<size_t>(block.Count()));
  for (int i = 0; i < 20; ++i) {
    for (auto& x : v) x = yc::core::Value::Number(i);
    t.d.SetValues(sh, block, v, yc::engine::kSrcPython);
    t.d.Begin("Typing");
    t.d.SetInput(sh, 5, 40 + static_cast<uint32_t>(i), std::to_string(i));  // a step elsewhere, taken back by its cell
    t.d.Commit();
  }
  // each step keeps the block as it was when the step was made: a few of them fill the budget
  CHECK(t.d.UndoDepth() >= 2);
  CHECK(t.d.UndoDepth() <= 6);
  REQUIRE(t.d.Undo());
  CHECK(t.d.GetValue(sh, 5, 59).IsEmpty());
  CHECK(t.d.GetValue(sh, 5, 58).AsDouble() == 18);
  CHECK(t.d.GetValue(sh, 0, 0).AsDouble() == 19);  // the script's values stay
}

TEST_CASE("a step that moves every row of a long list weighs the list in the undo list's budget") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.undo_cell_budget = 2'000'000;
  const yc::core::Rect list{0, 0, 25599, 15};  // 100 tiles of values, 409,600 cells
  std::vector<yc::core::Value> v(static_cast<size_t>(list.Count()));
  for (size_t i = 0; i < v.size(); ++i) v[i] = yc::core::Value::Number(static_cast<double>(i / 16));  // each row holds its number
  t.d.SetValues(sh, list, v, yc::engine::kSrcPython);
  for (int i = 0; i < 12; ++i) {
    t.d.Begin("Insert");
    t.d.InsertRows(sh, 3, 1);  // every row below moves: the step keeps the list as it was
    t.d.Commit();
  }
  CHECK(t.d.UndoDepth() >= 2);
  CHECK(t.d.UndoDepth() <= 6);
  CHECK(t.d.GetValue(sh, 15, 0).AsDouble() == 3);
  REQUIRE(t.d.Undo());
  CHECK(t.d.GetValue(sh, 14, 0).AsDouble() == 3);  // the newest steps are still taken back
  REQUIRE(t.d.Undo());
  CHECK(t.d.GetValue(sh, 13, 0).AsDouble() == 3);
}

TEST_CASE("finder f21-7: =QUOTE cells keep ticking after rows move them") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B2", "=QUOTE(\"TW.A\")");
  t.Set("B3", "=QUOTE(\"TW.B\")");
  t.d.Recalc();
  t.d.UpdateTopic("QUOTE|TW.A", yc::core::Value::Number(1));
  t.d.UpdateTopic("QUOTE|TW.B", yc::core::Value::Number(2));
  t.d.Recalc();
  t.d.InsertRows(sh, 0, 1);  // both move down a row
  t.d.Recalc();
  t.d.UpdateTopic("QUOTE|TW.B", yc::core::Value::Number(5));
  t.d.UpdateTopic("QUOTE|TW.A", yc::core::Value::Number(4));
  t.d.Recalc();
  CHECK(t.N("B3") == 4);
  CHECK(t.N("B4") == 5);
}
