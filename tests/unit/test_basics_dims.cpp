// SPDX-License-Identifier: Apache-2.0
// Rows and columns on the whole sheet: hiding, unhiding and resizing every row must stay fast (Ctrl+9 then Ctrl+Shift+9
// with whole columns selected froze YCGrid for minutes: each unhidden row erased the front of a sorted array), and
// give the same rows back.
#include <catch2/catch_test_macros.hpp>

#include "core/parallel.h"
#include "engine/chart_layout.h"
#include "engine/dep_index.h"
#include "engine/navigate.h"
#include "engine/page_layout.h"
#include "engine/pivot_engine.h"
#include "io/content_dump.h"
#include "io/ycg.h"
#include "model/dim_index.h"
#include "model/tile_dir.h"
#include "test_helpers.h"

#include <algorithm>
#include <array>
#include <chrono>
#include <map>
#include <memory>
#include <random>
#include <set>
#include <sstream>
#include <string>
#include <vector>

#include <windows.h>
#include <psapi.h>

using yc::core::Rect;
using yc::model::DimIndex;

namespace {

double Seconds(const std::chrono::steady_clock::time_point& t0) {
  return std::chrono::duration<double>(std::chrono::steady_clock::now() - t0).count();
}

// The limits guard against the freezes these tests were written for (minutes); a debug build runs the same work a
// few times slower, and under a debugger or the coverage runner (OpenCppCoverage debugs the tests) time says nothing.
// debug_seconds: for work a debug build runs many times slower (formulas calculated on every core share the debug
// heap's one lock; text is copied where a release build moves it)
double Limit(double release_seconds, double debug_seconds = 0) {
  if (IsDebuggerPresent()) return 1e9;
#ifdef NDEBUG
  (void)debug_seconds;
  return yctest::TimeLimit(release_seconds);
#else
  return yctest::TimeLimit(debug_seconds > 0 ? debug_seconds : release_seconds * 3);
#endif
}

}  // namespace

TEST_CASE("Rows: hiding and unhiding all 1,048,576 rows is fast and gives the rows back") {
  constexpr int64_t kRows = 1048576;
  DimIndex d(20);
  d.Set(5, 40);  // a custom height survives hiding and unhiding
  const auto t0 = std::chrono::steady_clock::now();
  for (int64_t r = 0; r < kRows; ++r) d.Hide(r, true);
  CHECK(d.Offset(kRows) == 0);
  for (int64_t r = 0; r < kRows; ++r) d.Hide(r, false);
  CHECK(Seconds(t0) < Limit(3.0));  // was minutes
  CHECK(d.Size(5) == 40);
  CHECK(d.Size(6) == 20);
  CHECK(d.Offset(kRows) == kRows * 20 + 20);
  CHECK(d.Entries().size() == 1);
  CHECK(d.custom_count() == 1);
  // every row a height, then back to the default
  const auto t1 = std::chrono::steady_clock::now();
  for (int64_t r = 0; r < kRows; ++r) d.Set(r, 30);
  for (int64_t r = 0; r < kRows; ++r) d.Set(r, 20);
  CHECK(Seconds(t1) < Limit(3.0));
  CHECK(d.Entries().empty());
  CHECK(d.Offset(100) == 2000);
  CHECK(d.IndexAt(2010) == 100);
}

TEST_CASE("Rows: entries set back to the default don't count, and survive a new default size and deleted rows") {
  DimIndex d(20);
  for (int64_t r = 0; r < 10; ++r) d.Set(r, 25);
  for (int64_t r = 0; r < 5; ++r) d.Set(r, 20);  // back to the default: stale until compacted
  CHECK(d.custom_count() == 5);
  CHECK_FALSE(d.IsCustom(2));
  CHECK(d.IsCustom(7));
  d.Hide(2, true);  // a stale entry hidden again
  CHECK(d.IsHidden(2));
  d.Hide(2, false);
  CHECK(d.Size(2) == 20);
  d.Remove(0, 3);  // rows 1-3 deleted: 5..9 (25) are now 2..6
  CHECK(d.Size(2) == 25);
  CHECK(d.Size(1) == 20);
  d.set_default_size(18);
  CHECK(d.Size(0) == 18);
  CHECK(d.Size(4) == 25);
  CHECK(d.Entries().size() == 5);
}

TEST_CASE("Rows: the document hides and unhides every row of the sheet at once, with Undo") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("hide");
  t.d.HideRows(sh, 0, last, true);
  t.d.Commit();
  CHECK(t.d.S(sh)->rows->IsHidden(500000));
  t.d.Begin("unhide");
  t.d.HideRows(sh, 0, last, false);
  t.d.Commit();
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(500000));
  REQUIRE(t.d.Undo());
  CHECK(t.d.S(sh)->rows->IsHidden(500000));
  REQUIRE(t.d.Undo());
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(0));
  CHECK(Seconds(t0) < Limit(5.0));
}

TEST_CASE("Rows: hiding to the end marker or past the sheet stops at its last row (Rows.Hidden = False froze)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  const auto t0 = std::chrono::steady_clock::now();
  t.d.HideRows(sh, 0, 0xFFFFFFFFu, true);  // r <= 0xFFFFFFFF never ended
  CHECK(t.d.S(sh)->rows->IsHidden(t.d.S(sh)->row_limit - 1));
  t.d.HideRows(sh, 0, 0x7FFFFFFEu, false);  // 2^31 rows took seconds
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(7));
  t.d.HideCols(sh, 0, 0xFFFFFFFFu, true);
  CHECK(t.d.S(sh)->cols->IsHidden(16383));
  t.d.HideCols(sh, 0, 0xFFFFFFFFu, false);
  t.d.SetRowHeight(sh, 0, 0xFFFFFFFFu, 30);
  t.d.SetColWidth(sh, 0, 0xFFFFFFFFu, 90);
  CHECK(t.d.S(sh)->rows->Size(5) == 30);
  CHECK(t.d.S(sh)->cols->Size(5) == 90);
  CHECK(Seconds(t0) < Limit(5.0));
}

TEST_CASE("Rows: none is taller than Excel's tallest, also one that fits a long text") {
  // 409.5 points. A row that fitted its wrapped text had no limit: a note of 5,000 characters made one of 15,000 points
  // (twenty screens), and a pasted file one of a million pixels, whose copy border was half a million dashes a frame
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.FitRowHeight(sh, 3, 20000);
  CHECK(t.d.S(sh)->rows->Size(3) == yc::core::kMaxRowHeightPx);
  std::vector<std::pair<uint32_t, int32_t>> many;
  for (uint32_t r = 10; r < 40; ++r) many.emplace_back(r, 3000000);
  t.d.FitRowHeights(sh, many);
  CHECK(t.d.S(sh)->rows->Size(10) == 546);
  CHECK(t.d.S(sh)->rows->Size(39) == 546);
  t.d.SetRowHeight(sh, 50, 60, 547);
  CHECK(t.d.S(sh)->rows->Size(55) == 546);
  t.d.SetRowHeight(sh, 50, 60, 545);
  CHECK(t.d.S(sh)->rows->Size(55) == 545);
}

TEST_CASE("Rows: the next shown row past a million hidden ones is found without a step for each") {
  // the rows under a report hidden to the sheet's end (Ctrl+Shift+Down, Ctrl+9): the grid asked for the next shown row
  // one hidden row at a time, a search each, in every frame (50 ms a frame)
  constexpr int64_t kRows = 1048576;
  DimIndex d(20);
  d.Set(3, 35);
  for (int64_t r = 10; r < kRows - 5; ++r) d.Hide(r, true);
  d.Set(kRows - 5, 50);  // a custom row right after the hidden ones
  d.Finalize();
  const auto t0 = std::chrono::steady_clock::now();
  int64_t sum = 0;
  for (int k = 0; k < 20000; ++k) {
    sum += d.NextVisible(10 + k, +1, kRows);
    sum += d.NextVisible(kRows - 6 - k, -1, kRows);
  }
  CHECK(Seconds(t0) < Limit(1.0));  // was 20,000 walks of a million rows
  CHECK(sum == 20000 * (kRows - 5 + 9));
  CHECK(d.NextVisible(9, +1, kRows) == 9);
  CHECK(d.NextVisible(10, +1, kRows) == kRows - 5);
  CHECK(d.NextVisible(10, +1, kRows - 5) == -1);  // none before the limit
  CHECK(d.NextVisible(kRows - 6, -1, kRows) == 9);
  CHECK(d.NextVisible(kRows, +1, kRows) == -1);
  CHECK(d.NextVisible(-1, -1, kRows) == -1);
  // hidden from the first row on, and to the last
  DimIndex e(20);
  for (int64_t r = 0; r < 100; ++r) e.Hide(r, true);
  for (int64_t r = 500; r < 1000; ++r) e.Hide(r, true);
  CHECK(e.NextVisible(0, +1, 1000) == 100);
  CHECK(e.NextVisible(50, -1, 1000) == -1);
  CHECK(e.NextVisible(99, -1, 1000) == -1);
  CHECK(e.NextVisible(700, +1, 1000) == -1);
  CHECK(e.NextVisible(700, -1, 1000) == 499);
  CHECK(e.NextVisible(999, +1, 2000) == 1000);
  // any mix of sizes, hidden rows and rows set back to the default gives what a walk gives
  std::mt19937 rng(20261226);
  DimIndex f(20);
  std::vector<int32_t> naive(3000, 20);
  for (int round = 0; round < 40; ++round) {
    for (int i = 0; i < 150; ++i) {
      const int64_t at = static_cast<int64_t>(rng() % 3000);
      const int64_t run = 1 + static_cast<int64_t>(rng() % (round % 4 == 0 ? 400 : 12));
      const int what = static_cast<int>(rng() % 5);
      for (int64_t r = at; r < std::min<int64_t>(3000, at + run); ++r) {
        if (what == 0) f.Hide(r, true), naive[static_cast<size_t>(r)] = 0;
        else if (what == 1) {
          f.Hide(r, false);
          if (naive[static_cast<size_t>(r)] == 0) naive[static_cast<size_t>(r)] = f.Size(r);
        } else if (what == 2) f.Set(r, 20), naive[static_cast<size_t>(r)] = 20;
        else if (what == 3) f.Set(r, 0), naive[static_cast<size_t>(r)] = 0;
        else f.Set(r, 33), naive[static_cast<size_t>(r)] = 33;
      }
    }
    bool same = true;
    for (int64_t r = 0; r < 3000 && same; ++r) {
      const int64_t limit = round % 2 ? 3000 : 2000 + static_cast<int64_t>(rng() % 1000);
      int64_t up = -1, down = -1;
      for (int64_t x = r; x < limit; ++x) {
        if (naive[static_cast<size_t>(x)] > 0) {
          up = x;
          break;
        }
      }
      for (int64_t x = r; x >= 0 && r < limit; --x) {
        if (naive[static_cast<size_t>(x)] > 0) {
          down = x;
          break;
        }
      }
      same = f.NextVisible(r, +1, limit) == up && f.NextVisible(r, -1, limit) == down;
      if (!same) INFO("row " << r << " of " << limit << ": " << f.NextVisible(r, +1, limit) << " for " << up << ", " << f.NextVisible(r, -1, limit) << " for " << down);
      CHECK(same);
    }
  }
}

TEST_CASE("Fill: a fill handle's fill of more than 20,000,000 cells is refused before it writes them") {
  // a whole row's handle dragged past a million hidden rows on a sheet used to its last column: a paste for each of
  // 17 billion cells, memory by the gigabyte until none was left
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Name"));
  REQUIRE(t.Set("A2", "kept"));
  REQUIRE(t.Set("XFD5", "far"));  // the sheet is used to its last column: a whole row has 16,384 lanes
  const Rect row{0, 0, 0, yc::core::kMaxCols - 1};
  const auto t0 = std::chrono::steady_clock::now();
  const uint32_t refused = t.d.protect_blocks();
  t.d.Begin("AutoFill");
  t.d.AutoFill(sh, row, Rect{0, 0, 1048575, yc::core::kMaxCols - 1}, 0);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));  // was hours, and all the memory
  CHECK(t.d.protect_blocks() == refused + 1);
  CHECK(t.d.block_too_large());
  CHECK(t.T("A2") == "kept");
  CHECK(t.T("XFD5") == "far");
  // across, from a whole column: as many lanes as the sheet has used rows
  REQUIRE(t.Set("A300000", "end"));
  t.d.Begin("AutoFill");
  t.d.AutoFill(sh, Rect{0, 0, 1048575, 0}, Rect{0, 0, 1048575, 199}, 0);  // 300,000 lanes, 199 columns each
  t.d.Commit();
  CHECK(t.d.protect_blocks() == refused + 2);
  CHECK(t.d.block_too_large());
  CHECK(t.T("B1").empty());
  // a fill a list has is done: three columns down 300,000 rows, and the whole row down a few rows
  REQUIRE(t.Set("C1", "=ROW()*2"));
  REQUIRE(t.Set("D1", "1"));
  REQUIRE(t.Set("E1", "Item1"));
  t.d.Begin("AutoFill");
  t.d.AutoFill(sh, Rect{0, 2, 0, 4}, Rect{0, 2, 299999, 4}, 0);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.protect_blocks() == refused + 2);
  CHECK(t.N("C300000") == 600000);
  CHECK(t.N("D300000") == 300000);
  CHECK(t.T("E300000") == "Item300000");
  t.d.Begin("AutoFill");
  t.d.AutoFill(sh, row, Rect{0, 0, 3, yc::core::kMaxCols - 1}, 0);
  t.d.Commit();
  CHECK(t.d.protect_blocks() == refused + 2);
  CHECK(t.T("A3") == "Name");
  CHECK(t.T("A2") == "Name");
}

TEST_CASE("Fill: Ctrl+D down a whole column or the whole sheet stops at the sheet's end and takes no time") {
  // a paste per row took minutes for a whole column; the whole sheet ran past the sheet's end and out of memory
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("C1", "5");
  t.Set("D1", "=C1*2");
  t.Set("E5", "=1+1");
  t.d.ModifyStyle(sh, Rect::Cell(0, 0), [](yc::model::Style& s) { s.bold = true; });
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  t.d.FillDown(sh, Rect{0, 2, 0xFFFFFFFFu, 3});  // C:D from Python: the end marker
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.S(sh)->row_limit - 1 == last);
  CHECK(t.d.GetValue(sh, last, 2).AsDouble() == 5);
  CHECK(t.d.GetFormulaA1(sh, 500000, 3) == "=C500001*2");
  CHECK(t.d.GetValue(sh, 500000, 3).AsDouble() == 10);
  REQUIRE(t.d.Undo());
  CHECK(t.d.GetValue(sh, 500000, 2).IsEmpty());
  CHECK(t.d.GetFormulaA1(sh, 500000, 3).empty());
  CHECK(t.d.GetValue(sh, 0, 2).AsDouble() == 5);
  // the whole sheet: row 1 into every row (E5's formula goes, A keeps its bold)
  t.d.Begin("fill all");
  t.d.FillDown(sh, Rect{0, 0, 0xFFFFFFFFu, yc::core::kMaxCols - 1});
  t.d.Commit();
  CHECK(t.d.S(sh)->row_limit - 1 == last);
  CHECK(t.d.S(sh)->used.r1 == last);
  CHECK(t.d.GetFormulaA1(sh, 4, 4).empty());
  CHECK(t.d.GetValue(sh, 4, 4).IsEmpty());
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(700000, 0)).bold);
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(700000, 1)).bold);
  CHECK(t.d.GetValue(sh, 700000, 2).AsDouble() == 5);
  REQUIRE(t.d.Undo());
  CHECK(t.d.GetFormulaA1(sh, 4, 4) == "=1+1");
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(700000, 0)).bold);
  // every column in italics (column styles) and a formula in the last cell: no cell is written for its style
  t.d.ModifyStyle(sh, Rect{0, 0, last, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.italic = true; });
  t.Set("XFD1048576", "=E9*2");
  const auto t1 = std::chrono::steady_clock::now();
  t.d.Begin("fill italics");
  t.d.FillDown(sh, Rect{0, 0, last, yc::core::kMaxCols - 1});
  t.d.Commit();
  CHECK(Seconds(t1) < Limit(5.0));
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(900000, 9000)).italic);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(900000, 0)).bold);
  CHECK(t.d.GetFormulaA1(sh, last, 16383).empty());
  CHECK(Seconds(t0) < Limit(25.0));
}

TEST_CASE("Fill: a large fill gives what a paste per row gives, up and left too") {
  using yc::core::Rect;
  auto build = [](yctest::Doc& t) {
    const uint32_t sh = t.sheet();
    t.Set("A1", "7");
    t.Set("B1", "=A1+1");
    t.Set("C1", "x");
    t.Set("B5", "old");
    t.Set("A200000", "9");
    t.Set("B200000", "=$A$1*A200000");
    t.d.ModifyStyle(sh, Rect::Cell(0, 2), [](yc::model::Style& s) { s.italic = true; });
    t.d.ModifyStyle(sh, Rect::Cell(9, 1), [](yc::model::Style& s) { s.bold = true; });
  };
  yctest::Doc t;
  build(t);
  const uint32_t sh = t.sheet();
  t.d.FillEdge(sh, Rect{0, 0, 199999, 3}, 0);  // 800,000 cells: the bulk way
  t.d.Recalc();
  CHECK(t.d.GetValue(sh, 150000, 0).AsDouble() == 7);
  CHECK(t.d.GetFormulaA1(sh, 4, 1) == "=A5+1");
  CHECK(t.d.GetValue(sh, 4, 1).AsDouble() == 8);
  CHECK(t.d.GetInputText(sh, 199999, 2) == "x");
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(123456, 2)).italic);
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(9, 1)).bold);  // B10's own bold went: B1 has none
  CHECK(t.d.GetValue(sh, 199999, 3).IsEmpty());
  // up: the bottom row into the rows above it; left: the right column into the columns before it
  yctest::Doc u;
  build(u);
  u.d.FillEdge(sh, Rect{0, 0, 199999, 1}, 2);
  u.d.Recalc();
  CHECK(u.d.GetValue(sh, 0, 0).AsDouble() == 9);
  CHECK(u.d.GetFormulaA1(sh, 0, 1) == "=$A$1*A1");
  CHECK(u.d.GetValue(sh, 0, 1).AsDouble() == 81);
  yctest::Doc w;
  w.Set("C1", "q");
  w.Set("C9", "z");
  w.d.FillEdge(w.sheet(), Rect{0, 0, 0xFFFFFFFFu, 2}, 3);  // whole columns A:C, filled left from C
  CHECK(w.d.GetInputText(w.sheet(), 8, 0) == "z");
  CHECK(w.d.GetInputText(w.sheet(), 0, 1) == "q");
  CHECK(w.d.S(w.sheet())->row_limit == 1048576);
}

TEST_CASE("Fill: Ctrl+D down a whole column under conditional formatting grows the rule once") {
  // a paste per row grew the rule a row at a time: a million ranges, each paste comparing them all
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("C1", "5");
  yc::model::CfRule cf;
  cf.type = yc::model::CfType::Expression;
  cf.formula1 = "=C1>3";
  cf.ranges = {Rect{0, 2, 9, 2}};
  t.d.AddCondFormat(sh, cf);
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  t.d.FillDown(sh, Rect{0, 2, 0xFFFFFFFFu, 2});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.d.GetValue(sh, last, 2).AsDouble() == 5);
  const auto& rules = *t.d.S(sh)->cond_formats;
  REQUIRE(rules.size() == 1);
  CHECK(rules.front().formula1 == "=C1>3");
  uint64_t covered = 0;
  for (const Rect& r : rules.front().ranges) covered += r.Count();
  CHECK(covered >= last + 1);
  REQUIRE(t.d.Undo());
  REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
  CHECK(t.d.S(sh)->cond_formats->front().ranges.size() == 1);
}

TEST_CASE("The deepest outline level is known at once, however many rows are grouped") {
  // every frame asked for it, and the million rows Subtotal grouped took a frame's time to scan
  DimIndex d;
  std::map<int64_t, uint8_t> lv;
  for (int64_t i = 0; i < 200000; ++i) lv.emplace_hint(lv.end(), i, static_cast<uint8_t>(i % 3 == 0 ? 2 : 1));
  d.LoadLevels(std::move(lv));
  CHECK(d.MaxLevel() == 2);
  const auto t0 = std::chrono::steady_clock::now();
  int sum = 0;
  for (int k = 0; k < 2000; ++k) sum += d.MaxLevel();
  CHECK(sum == 4000);
  CHECK(Seconds(t0) < Limit(0.5));
  // the count follows every change
  d.SetLevel(5, 7);
  CHECK(d.MaxLevel() == 7);
  d.SetLevel(5, 9);
  CHECK(d.Level(5) == 7);
  d.SetLevel(5, 0);
  CHECK(d.MaxLevel() == 2);
  d.Remove(0, 200000);
  CHECK(d.MaxLevel() == 0);
  CHECK(d.Levels().empty());
  d.SetLevel(10, 3);
  d.SetLevel(11, 3);
  d.Insert(11, 2);  // rows inserted inside a group join it
  CHECK(d.Level(11) == 3);
  CHECK(d.Level(12) == 3);
  CHECK(d.Level(13) == 3);
  CHECK(d.Level(14) == 0);
  CHECK(d.MaxLevel() == 3);
  const DimIndex copy = d;
  d.Remove(10, 4);
  CHECK(d.MaxLevel() == 0);
  CHECK(copy.MaxLevel() == 3);
  DimIndex odd;
  odd.LoadLevels({{1, 0}, {2, 9}});  // a damaged file: a level 0 entry and one past the deepest
  CHECK(odd.MaxLevel() == 7);
  odd.SetLevel(2, 0);
  CHECK(odd.MaxLevel() == 0);
}

TEST_CASE("the whole sheet filled down from a short row uses the lanes it filled, and copies") {
  // basics seed 2390: Ctrl+A, Ctrl+D over four cells in row 1 made the whole sheet the used range, and Ctrl+C of it
  // then refused 17 billion cells; Excel's used range is A1:D1048576
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Name"));
  REQUIRE(t.Set("D1", "Note"));
  t.d.FillDown(sh, yc::core::Rect{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1});
  const auto* s = t.d.S(sh);
  REQUIRE(s->has_used);
  CHECK(s->used == yctest::Doc::Range("A1:D1048576"));
  const yc::engine::ClipData clip = t.d.Copy(sh, yc::core::Rect{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1});
  CHECK(clip.rows == s->row_limit);
  CHECK(clip.cols == 4);
}

TEST_CASE("a million whole rows inserted under a row with a border in every cell take its formats in a moment") {
  // basics seq316723: Outside Borders over the whole sheet gives each cell of row 1 a style of its own, and the
  // million rows then inserted at row 2 took them cell by cell (17 billion cell styles: out of memory)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  using LS = yc::model::LineStyle;
  auto side = [&](uint32_t r, uint32_t c, int e) {
    return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)).border[e].style;
  };
  const yc::core::Rect all{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1};
  t.d.SetBorders(sh, all, yc::engine::BorderPreset::Outside, LS::Thin, 0);
  t.Set("C1", "x");
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("insert");
  t.d.InsertRows(sh, 1, 1048575, 0);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  // the new rows show what row 1 and the row after them share: the left and right borders at their ends, not row 1's top
  for (const uint32_t r : {1u, 500000u, 1048575u}) {
    CHECK(side(r, 0, yc::model::kTop) == LS::None);
    CHECK(side(r, 0, yc::model::kLeft) == LS::Thin);
    CHECK(side(r, 7, yc::model::kTop) == LS::None);
    CHECK(side(r, 7, yc::model::kLeft) == LS::None);
    CHECK(side(r, 16383, yc::model::kRight) == LS::Thin);
  }
  CHECK(side(1048576, 7, yc::model::kTop) == LS::None);  // the row that was row 2
  CHECK(side(1048576, 0, yc::model::kLeft) == LS::Thin);
  // and Undo gives the sheet back
  REQUIRE(t.d.Undo());
  CHECK(side(1, 7, yc::model::kTop) == LS::None);
  CHECK(side(1, 0, yc::model::kLeft) == LS::Thin);
  // whole columns next to column A, all of whose cells but the last have a style of their own
  yctest::Doc u;
  const uint32_t sh2 = u.sheet();
  u.d.ModifyStyle(sh2, yc::core::Rect{0, 0, 1048574, 0}, [](yc::model::Style& st) { st.bold = true; });
  u.Set("A1048576", "end");
  const auto t1 = std::chrono::steady_clock::now();
  u.d.InsertCols(sh2, 1, 3000, 0);
  CHECK(Seconds(t1) < Limit(5.0));
  auto bold = [&](uint32_t r, uint32_t c) { return u.d.wb().styles->Get(u.d.S(sh2)->GetStyle(r, c)).bold; };
  CHECK(bold(700000, 2000));
  CHECK(bold(0, 1));
  CHECK_FALSE(bold(1048575, 2000));
  CHECK_FALSE(bold(5, 3001));  // the column that was B
}

TEST_CASE("borders over the whole sheet and whole columns are set in a moment, on the right sides") {
  // basics seq268600: Ctrl+Shift+7 (Outside Borders) over the whole sheet looped over 17 billion cells (a freeze), and
  // over whole columns B:C over two million; each preset is now a few rectangles set through ModifyStyle
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  using yc::engine::BorderPreset;
  using LS = yc::model::LineStyle;
  auto side = [&](uint32_t r, uint32_t c, int e) {
    const auto* s = t.d.S(sh);
    return t.d.wb().styles->Get(s->GetStyle(r, c)).border[e].style;
  };
  const yc::core::Rect all{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1};
  const auto t0 = std::chrono::steady_clock::now();
  t.d.SetBorders(sh, all, BorderPreset::Outside, LS::Thin, 0);
  CHECK(Seconds(t0) < Limit(3.0));  // was a freeze
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  CHECK(side(0, 0, yc::model::kTop) == LS::Thin);
  CHECK(side(0, 0, yc::model::kLeft) == LS::Thin);
  CHECK(side(500, 0, yc::model::kLeft) == LS::Thin);
  CHECK(side(500, 16383, yc::model::kRight) == LS::Thin);
  CHECK(side(last, 7, yc::model::kBottom) == LS::Thin);
  CHECK(side(500, 7, yc::model::kLeft) == LS::None);
  CHECK(side(500, 7, yc::model::kTop) == LS::None);
  const auto t1 = std::chrono::steady_clock::now();
  t.d.SetBorders(sh, yc::core::Rect{0, 1, yc::core::kMaxRows - 1, 2}, BorderPreset::Inside, LS::Thin, 0);
  t.d.SetBorders(sh, all, BorderPreset::None, LS::Thin, 0);
  t.d.SetBorders(sh, all, BorderPreset::All, LS::Thin, 0);
  CHECK(Seconds(t1) < Limit(3.0));
  CHECK(side(500, 7, yc::model::kLeft) == LS::Thin);
  CHECK(side(500, 7, yc::model::kBottom) == LS::Thin);
  // a block: the sides each preset sets, as before (B2:D4)
  yctest::Doc u;
  const uint32_t sh2 = u.sheet();
  auto side2 = [&](const char* a1, int e) {
    const auto p = yctest::Doc::P(a1);
    return u.d.wb().styles->Get(u.d.S(sh2)->GetStyle(p.row, p.col)).border[e].style;
  };
  u.d.SetBorders(sh2, yctest::Doc::Range("B2:D4"), BorderPreset::Outside, LS::Thin, 0);
  CHECK(side2("B2", yc::model::kTop) == LS::Thin);
  CHECK(side2("B2", yc::model::kLeft) == LS::Thin);
  CHECK(side2("D4", yc::model::kBottom) == LS::Thin);
  CHECK(side2("D4", yc::model::kRight) == LS::Thin);
  CHECK(side2("C3", yc::model::kTop) == LS::None);
  CHECK(side2("C2", yc::model::kLeft) == LS::None);
  u.d.SetBorders(sh2, yctest::Doc::Range("B2:D4"), BorderPreset::Inside, LS::Thin, 0);
  CHECK(side2("B2", yc::model::kBottom) == LS::Thin);
  CHECK(side2("B4", yc::model::kBottom) == LS::Thin);  // the outside's, kept
  CHECK(side2("C3", yc::model::kRight) == LS::Thin);
  CHECK(side2("D3", yc::model::kRight) == LS::Thin);
  u.d.SetBorders(sh2, yctest::Doc::Range("C3"), BorderPreset::None, LS::Thin, 0);
  CHECK(side2("C3", yc::model::kRight) == LS::None);
  CHECK(side2("C2", yc::model::kBottom) == LS::None);  // the facing edges too
  CHECK(side2("B3", yc::model::kRight) == LS::None);
  CHECK(side2("B2", yc::model::kBottom) == LS::Thin);
  u.d.SetBorders(sh2, yctest::Doc::Range("F6:G6"), BorderPreset::TopThickBottom, LS::Thin, 0);
  CHECK(side2("G6", yc::model::kTop) == LS::Thin);
  CHECK(side2("G6", yc::model::kBottom) == LS::Medium);  // (Excel 16's thick presets are medium, measured)
  // a line set on one side of an edge takes the place of the other side's (Excel: one line between two cells)
  u.d.SetBorders(sh2, yctest::Doc::Range("J5:K5"), BorderPreset::Bottom, LS::Thin, 0);
  u.d.SetBorders(sh2, yctest::Doc::Range("J6"), BorderPreset::ThickOutside, LS::Thin, 0);
  CHECK(side2("J5", yc::model::kBottom) == LS::None);
  CHECK(side2("J6", yc::model::kTop) == LS::Medium);
  CHECK(side2("K5", yc::model::kBottom) == LS::Thin);
}

TEST_CASE("the border presets over whole columns or rows leave the sheet's far edge alone, as Excel's") {
  // Excel 16 (measured 2026-12-08 through ExecuteMso, key_diff seed 7942): B:C or 3:4 under A1:D6 given Outside, Thick
  // Outside, Top and Bottom or Right Border get no bottom line in row 1,048,576 and no right line in column XFD, and the
  // used range stays A1:D6 (Ctrl+Shift+7 over column A took Ctrl+End to D1048576); All Borders draws there (the lines'
  // own styles)
  using yc::engine::BorderPreset;
  using LS = yc::model::LineStyle;
  for (const BorderPreset p : {BorderPreset::Outside, BorderPreset::ThickOutside, BorderPreset::TopBottom, BorderPreset::Bottom, BorderPreset::Right}) {
    for (const bool cols : {true, false}) {
      yctest::Doc t;
      const uint32_t sh = t.sheet();
      for (const char* a : {"A1", "D6"}) t.Set(a, "1");
      const uint32_t lr = t.d.S(sh)->row_limit - 1, lc = t.d.S(sh)->col_limit - 1;
      const yc::core::Rect sel = cols ? yc::core::Rect{0, 1, lr, 2} : yc::core::Rect{2, 0, 3, lc};
      t.d.SetBorders(sh, sel, p, LS::Thin, 0);
      auto side = [&](uint32_t r, uint32_t c, int e) { return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)).border[e].style; };
      INFO(static_cast<int>(p) << (cols ? " B:C" : " 3:4"));
      if (cols) CHECK(side(lr, 1, yc::model::kBottom) == LS::None);
      else CHECK(side(2, lc, yc::model::kRight) == LS::None);
      yc::core::Rect u;
      REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u));
      CHECK(u == yctest::Doc::Range("A1:D6"));
      if (p == BorderPreset::Outside && cols) CHECK(side(0, 1, yc::model::kTop) == LS::Thin);
      if (p == BorderPreset::Outside && !cols) CHECK(side(2, 0, yc::model::kLeft) == LS::Thin);
    }
  }
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t lr = t.d.S(sh)->row_limit - 1;
  t.d.SetBorders(sh, yc::core::Rect{0, 1, lr, 2}, BorderPreset::All, LS::Thin, 0);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(lr, 1)).border[yc::model::kBottom].style == LS::Thin);
}

TEST_CASE("a page layout over the whole sheet makes its first pages only, in a moment") {
  // basics seq277302: a value typed into XFD1048576 in Page Layout view laid the used range out over tens of millions
  // of pages at every edit (18 s each, gigabytes)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "x"));
  REQUIRE(t.Set("XFD1048576", "y"));
  const auto t0 = std::chrono::steady_clock::now();
  const yc::engine::PrintLayout L = yc::engine::LayoutPages(*t.d.S(sh), *t.d.S(sh)->page_setup);
  CHECK(Seconds(t0) < Limit(3.0));
  CHECK(L.truncated);
  CHECK(L.pages.size() == yc::engine::kMaxLayoutPages);
  CHECK(L.row_segs.size() * L.col_segs.size() > yc::engine::kMaxLayoutPages);
  CHECK(L.pages.front().r0 == 0);
  CHECK(L.pages.front().c0 == 0);
  // a sheet of a few pages is laid out whole
  yctest::Doc u;
  REQUIRE(u.Set("A1", "x"));
  REQUIRE(u.Set("Z200", "y"));
  const yc::engine::PrintLayout M = yc::engine::LayoutPages(*u.d.S(u.sheet()), *u.d.S(u.sheet())->page_setup);
  CHECK_FALSE(M.truncated);
  CHECK(M.pages.size() == M.row_segs.size() * M.col_segs.size());
}

TEST_CASE("merging the whole sheet walks the cells that hold something, in a moment") {
  // basics seq280931: Ctrl+A, Merge & Center looped over all 17 billion cells to clear them (a freeze); the first
  // value in reading order moves to A1 at any size, as Excel 16 does (measured for small areas)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("C5", "first"));
  REQUIRE(t.Set("B9", "later"));
  REQUIRE(t.Set("XFD1048576", "far"));
  REQUIRE(t.Set("E7", "=1+1"));
  const auto t0 = std::chrono::steady_clock::now();
  CHECK(t.d.Merge(sh, yc::core::Rect{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1}, false, true));
  CHECK(Seconds(t0) < Limit(3.0));  // was a freeze
  CHECK(t.T("A1") == "first");
  CHECK(t.T("C5").empty());
  CHECK(t.T("B9").empty());
  CHECK(t.T("XFD1048576").empty());
  CHECK(t.F("E7").empty());
  // Merge Across over the whole sheet: a merged area a row, each walked by the cells that hold something
  yctest::Doc u;
  REQUIRE(u.Set("C5", "x"));
  const auto t1 = std::chrono::steady_clock::now();
  u.d.Merge(u.sheet(), yc::core::Rect{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1}, true, false);
  CHECK(Seconds(t1) < Limit(10.0));
  CHECK(u.T("A5") == "x");
}

TEST_CASE("Fill Right over whole rows whose first cells have styles of their own takes a moment, and undoes") {
  // basics seq283522: Outside Borders gave column A's cells of whole rows a left border each, and Ctrl+R then wrote
  // that style into all 16,383 other cells of every row (17 billion)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  using LS = yc::model::LineStyle;
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  t.d.SetBorders(sh, yc::core::Rect{2, 0, last, 0}, yc::engine::BorderPreset::Left, LS::Thin, 0);
  REQUIRE(t.Set("A5", "x"));
  auto left = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(p.row, p.col)).border[yc::model::kLeft].style;
  };
  const size_t depth = t.d.UndoDepth();
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Fill Right");
  t.d.FillRight(sh, yc::core::Rect{2, 0, last, yc::core::kMaxCols - 1});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));  // was a freeze
  CHECK(left("B500") == LS::Thin);
  CHECK(left("XFD1000000") == LS::Thin);
  CHECK(t.T("XFD5") == "x");
  CHECK(left("B2") == LS::None);  // a row above the fill
  CHECK(t.d.UndoDepth() == depth + 1);
  REQUIRE(t.d.Undo());
  CHECK(left("B500") == LS::None);
  CHECK(left("A500") == LS::Thin);
  CHECK(t.T("XFD5").empty());
}

TEST_CASE("a format over the whole sheet after its inside borders takes a moment, and Clear takes it off") {
  // the inside horizontal lines of the whole sheet were set on rows 1:1048575, a style a row; a format over the whole
  // sheet then gave every cell where those rows met a column a style of its own (17 billion, a freeze), and
  // Cells.Clear left the columns' and rows' own styles, so the borders stayed on every cell
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  using LS = yc::model::LineStyle;
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  const yc::core::Rect all{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1};
  auto st = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(p.row, p.col));
  };
  t.d.SetBorders(sh, all, yc::engine::BorderPreset::InsideH, LS::Thin, 0);
  // whole columns take the lines on every cell, the first row's top and the last row's bottom too (Excel 16, measured),
  // through the columns' styles: no style a row
  CHECK(t.d.S(sh)->row_styles->empty());
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(last, 3)).border[yc::model::kBottom].style == LS::Thin);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, 3)).border[yc::model::kTop].style == LS::Thin);
  const auto t0 = std::chrono::steady_clock::now();
  const size_t depth = t.d.UndoDepth();
  t.d.Begin("Center");
  t.d.ModifyStyle(sh, all, [](yc::model::Style& s) { s.halign = yc::model::HAlign::Center; });
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));  // was a freeze
  CHECK(st("B5").halign == yc::model::HAlign::Center);
  CHECK(st("B5").border[yc::model::kBottom].style == LS::Thin);  // the row's border kept
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(last, 3)).halign == yc::model::HAlign::Center);
  CHECK(t.d.UndoDepth() == depth + 1);
  REQUIRE(t.d.Undo());
  CHECK(st("B5").halign != yc::model::HAlign::Center);
  CHECK(st("B5").border[yc::model::kBottom].style == LS::Thin);
  // Clear over the whole sheet takes every line's style off
  const auto t1 = std::chrono::steady_clock::now();
  t.d.Begin("Clear");
  t.d.ClearAll(sh, all, yc::engine::kSrcUser, false);
  t.d.Commit();
  CHECK(Seconds(t1) < Limit(5.0));
  CHECK(st("B5").border[yc::model::kBottom].style == LS::None);
  CHECK(t.d.S(sh)->row_styles->empty());
  REQUIRE(t.d.Undo());
  CHECK(st("B5").border[yc::model::kBottom].style == LS::Thin);
}

TEST_CASE("Clear Formats over whole columns and whole rows takes their own formats off, and Undo puts them back") {
  // Excel 16: column C filled, then Home > Clear Formats over C:C leaves C9 without the fill; YCGrid cleared only
  // the cells with styles of their own and the column's fill stayed
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  auto fill = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(p.row, p.col)).fill_color;
  };
  auto red = [](yc::model::Style& s) { s.fill_color = 0xFFFF0000; };
  t.d.ModifyStyle(sh, yc::core::Rect{0, 2, yc::core::kMaxRows - 1, 3}, red);   // C:D
  t.d.ModifyStyle(sh, yc::core::Rect{4, 0, 4, yc::core::kMaxCols - 1}, red);   // row 5
  t.d.ModifyStyle(sh, yc::core::Rect{1000, 0, 1999, yc::core::kMaxCols - 1}, red);  // rows 1001:2000, rows' own styles
  REQUIRE(fill("C9") == 0xFFFF0000);
  REQUIRE(fill("H1500") == 0xFFFF0000);
  REQUIRE(t.d.S(sh)->row_styles->size() == 1001);  // row 5 too, however few rows take a format
  t.d.Begin("Clear Formats");
  t.d.ClearFormats(sh, yc::core::Rect{0, 2, last, 2}, false);  // C:C
  t.d.Commit();
  CHECK(fill("C9") == yc::model::kColorAuto);
  CHECK(fill("C3") == yc::model::kColorAuto);
  CHECK(fill("D9") == 0xFFFF0000);  // the column beside it keeps its fill
  t.d.Begin("Clear Formats");
  t.d.ClearFormats(sh, yc::core::Rect{1000, 0, 1999, yc::core::kMaxCols - 1}, false);  // rows 1001:2000
  t.d.Commit();
  CHECK(fill("H1500") == yc::model::kColorAuto);
  CHECK(fill("D1500") == yc::model::kColorAuto);  // the rows' Normal wins over column D's fill, as in Excel
  CHECK(fill("D999") == 0xFFFF0000);
  CHECK(fill("H5") == 0xFFFF0000);  // row 5 isn't in it
  REQUIRE(t.d.Undo());
  CHECK(fill("H1500") == 0xFFFF0000);
  REQUIRE(t.d.Undo());
  CHECK(fill("C9") == 0xFFFF0000);
}

TEST_CASE("a cell set back to Normal under a bold column or row shows Normal, after Undo and a reopen too") {
  // Excel 16: column C bold, then Clear Formats on C5 or Bold off on C6 leaves them not bold, and a plain cell pasted
  // on C7 is plain; YCGrid wrote the default as "no style of its own" and the cells showed the column's bold again
  // (Bold off on C6 changed nothing at all)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  auto bold = [&](const yc::model::Workbook& wb, const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return wb.styles->Get(wb.sheets[0]->GetStyle(p.row, p.col)).bold;
  };
  t.d.ModifyStyle(sh, yc::core::Rect{0, 2, last, 2}, [](yc::model::Style& s) { s.bold = true; });  // C:C
  REQUIRE(bold(t.d.wb(), "C5"));
  t.d.Begin("Clear Formats");
  t.d.ClearFormats(sh, yctest::Doc::Range("C5"), false);
  t.d.Commit();
  CHECK_FALSE(bold(t.d.wb(), "C5"));
  CHECK(bold(t.d.wb(), "C4"));
  t.d.Begin("Bold");
  t.d.ModifyStyle(sh, yctest::Doc::Range("C6"), [](yc::model::Style& s) { s.bold = false; });
  t.d.Commit();
  CHECK_FALSE(bold(t.d.wb(), "C6"));
  t.d.Begin("Paste");
  t.d.Paste(sh, 6, 2, t.d.Copy(sh, yctest::Doc::Range("A1")));  // a plain cell on C7
  t.d.Commit();
  CHECK_FALSE(bold(t.d.wb(), "C7"));
  // the same under a row with formats of its own crossing the column (row 1001's bold, through ModifyRowStyle)
  t.d.ModifyStyle(sh, yc::core::Rect{1000, 0, 1199, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.italic = true; });
  REQUIRE(t.d.S(sh)->row_styles->size() == 200);
  t.d.ClearFormats(sh, yctest::Doc::Range("H1100"), false);
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1099, 7)).italic);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1099, 8)).italic);
  // saved and opened again, they are still Normal
  auto r = yc::io::LoadYcgFromBytes(yc::io::SaveYcgToBytes(t.d.wb(), {}));
  REQUIRE(r.ok);
  CHECK_FALSE(bold(r.wb, "C5"));
  CHECK_FALSE(bold(r.wb, "C6"));
  CHECK(bold(r.wb, "C8"));
  CHECK_FALSE(r.wb.styles->Get(r.wb.sheets[0]->GetStyle(1099, 7)).italic);
  // Undo gives the column's bold back to each
  REQUIRE(t.d.Undo());
  REQUIRE(t.d.Undo());
  REQUIRE(t.d.Undo());
  CHECK(bold(t.d.wb(), "C5"));
  CHECK(bold(t.d.wb(), "C6"));
  CHECK(bold(t.d.wb(), "C7"));
}

TEST_CASE("Clear Formats over whole rows crossing a column's formats leaves them Normal") {
  // Excel 16 keeps a Normal style on the rows cleared, which wins over the column's (C5 isn't bold after row 5's
  // Clear Formats under a bold column C)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  t.d.ModifyStyle(sh, yc::core::Rect{0, 2, last, 2}, [](yc::model::Style& s) { s.bold = true; });
  t.d.ClearFormats(sh, yc::core::Rect{4, 0, 4, yc::core::kMaxCols - 1}, false);
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(4, 2)).bold);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(5, 2)).bold);
}

TEST_CASE("a format of every row but the last goes through the columns' styles and leaves the last row as it was") {
  // Excel 16, measured: rows 1:1048575 bold leave D1048576 not bold. As a style for each of a million rows, the next
  // format of whole columns crossed every one of them
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  auto st = [&](uint32_t r, uint32_t c) { return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)); };
  t.d.ModifyStyle(sh, yc::core::Rect{last, 4, last, 4}, [](yc::model::Style& s) { s.italic = true; });  // E1048576
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Bold");
  t.d.ModifyStyle(sh, yc::core::Rect{0, 0, last - 1, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.bold = true; });
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(3.0));
  CHECK(t.d.S(sh)->row_styles->size() <= 1);
  CHECK(st(4, 3).bold);
  CHECK(st(last - 1, 16383).bold);
  CHECK_FALSE(st(last, 3).bold);
  CHECK_FALSE(st(last, 4).bold);
  CHECK(st(last, 4).italic);
  const auto t1 = std::chrono::steady_clock::now();
  t.d.ModifyStyle(sh, yc::core::Rect{0, 1, last, 3}, [](yc::model::Style& s) { s.italic = true; });  // B:D
  CHECK(Seconds(t1) < Limit(3.0));
  CHECK(st(500, 2).italic);
  CHECK(st(500, 2).bold);
  REQUIRE(t.d.Undo());
  CHECK_FALSE(st(4, 3).bold);
  CHECK(st(last, 4).italic);
}

TEST_CASE("a cut out of a formatted column leaves the column's format, a plain cell cut into one is Normal there") {
  // Excel 16, measured (linefmt_cut_out, linefmt_cut_plain_in): H3 cut to J3 shows column H's format again, J3 takes it;
  // A2 (General) cut to H5 is General there
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  auto italic = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(p.row, p.col)).italic;
  };
  t.d.ModifyStyle(sh, yc::core::Rect{0, 7, last, 7}, [](yc::model::Style& s) { s.italic = true; });  // H:H
  REQUIRE(t.Set("H3", "7"));
  REQUIRE(t.Set("A2", "Apple"));
  REQUIRE(t.d.MoveCells(sh, yctest::Doc::Range("H3"), sh, 2, 9));  // to J3
  CHECK(italic("H3"));
  CHECK(italic("J3"));
  REQUIRE(t.d.MoveCells(sh, yctest::Doc::Range("A2"), sh, 4, 7));  // to H5
  CHECK_FALSE(italic("H5"));
  CHECK(t.T("H5") == "Apple");
}

TEST_CASE("a PivotTable of 100,000 distinct row items with Show Values As is computed in a moment") {
  // each level's siblings were gathered with a find over the list so far: 100,000 distinct items made ten billion
  // steps (Rank, % of Parent Row and the others that read siblings)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  constexpr uint32_t kRows = 100000;
  std::vector<yc::core::Value> vals;
  vals.reserve(static_cast<size_t>(kRows + 1) * 2);
  vals.push_back(yc::core::Value::String("Key"));
  vals.push_back(yc::core::Value::String("Qty"));
  for (uint32_t i = 0; i < kRows; ++i) {
    vals.push_back(yc::core::Value::String("K" + std::to_string(1000000 + i)));
    vals.push_back(yc::core::Value::Number(static_cast<double>(i % 97)));
  }
  t.d.SetValues(sh, yc::core::Rect{0, 0, kRows, 1}, vals);
  yc::model::PivotTable p;
  p.src_sheet = sh;
  p.src = yc::core::Rect{0, 0, kRows, 1};
  p.c0 = 4;
  yc::model::PivotAxisField a;
  a.field = 0;
  p.rows.push_back(a);
  yc::model::PivotDataField d;
  d.field = 1;
  d.show_as = yc::model::PivotShowAs::RankAscending;
  d.base_field = 0;
  p.data.push_back(d);
  yc::engine::PivotCache cache;
  std::string err;
  REQUIRE(yc::engine::ReadPivotSource(t.d.wb(), p, &cache, &err));
  const auto t0 = std::chrono::steady_clock::now();
  const auto rep = yc::engine::ComputePivot(p, cache);
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(rep.rows >= kRows);
}

TEST_CASE("Remove Duplicates over the whole sheet with a value in its last cell takes a moment") {
  // scale_sweep: every row was compared and copied across 16,384 columns (17 billion cells); its OK never answered.
  // Empty rows are duplicates of each other: the first stays, and the last row's value moves up below it
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Name"));
  REQUIRE(t.Set("B1", "Qty"));
  const char* names[] = {"a", "b", "a", "c", "d"};
  const char* qty[] = {"1", "2", "1", "3", "4"};
  for (int i = 0; i < 5; ++i) {
    REQUIRE(t.Set(("A" + std::to_string(i + 2)).c_str(), names[i]));
    REQUIRE(t.Set(("B" + std::to_string(i + 2)).c_str(), qty[i]));
  }
  REQUIRE(t.Set("XFD1048576", "far"));
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Remove Duplicates");
  const uint32_t removed = t.d.RemoveDuplicates(sh, yc::core::Rect{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1}, {}, true);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));  // was a freeze
  CHECK(removed == 1048575u - 6u);  // the second "a 1" and every empty row but the first
  CHECK(t.T("A4") == "c");
  CHECK(t.T("A5") == "d");
  CHECK(t.T("A6").empty());
  CHECK(t.T("XFD7") == "far");
  CHECK(t.T("XFD1048576").empty());
  REQUIRE(t.d.Undo());
  CHECK(t.T("A4") == "a");
  CHECK(t.T("XFD1048576") == "far");
}

TEST_CASE("Advanced Filter and Auto Outline over the whole sheet with a value in its last cell answer in a moment") {
  // scale_sweep: Advanced Filter read the whole sheet into one array (17 billion cells, its OK never answered) and Auto
  // Outline asked every cell for a formula (12 s)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Qty"));
  REQUIRE(t.Set("A2", "1"));
  REQUIRE(t.Set("A3", "2"));
  REQUIRE(t.Set("A4", "=SUM(A2:A3)"));
  REQUIRE(t.Set("XFD1048576", "far"));
  const yc::core::Rect all{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1};
  auto t0 = std::chrono::steady_clock::now();
  std::string err;
  CHECK_FALSE(t.d.AdvancedFilter(sh, all, sh, yc::core::Rect{}, false, sh, yc::core::Rect{}, true, &err));
  CHECK(err.find("too large") != std::string::npos);
  CHECK(Seconds(t0) < Limit(2.0));
  t0 = std::chrono::steady_clock::now();
  CHECK(t.d.AutoOutline(sh, all) == 1);  // rows 2:3 under the total in A4
  CHECK(Seconds(t0) < Limit(2.0));
}

TEST_CASE("A sort of the whole sheet writes the rows that hold something, not the million under the list") {
  // scale_sweep --wide, and a random sequence: every row of the selection was copied and written. With one cell left
  // in the sheet's last row, a list of 30 columns took 6 s to sort with the whole sheet selected, one of 300 a minute,
  // and after Fill Right over the whole sheet (every column holding something) the sort didn't come back. The rows
  // must land where a sort that copies them all puts them
  auto sorted = [](uint32_t last, double* seconds) {
    auto t = std::make_unique<yctest::Doc>();
    const uint32_t sh = t->sheet();
    // a header, then c, a, a row without a key that holds something, b: 400 columns of them
    const char* keys[5] = {"Name", "c", "a", "", "b"};
    const int qty[5] = {0, 3, 1, 9, 2};
    for (uint32_t r = 0; r < 5; ++r) {
      t->d.SetInput(sh, r, 0, keys[r]);
      for (uint32_t c = 1; c < 400; ++c) t->d.SetInput(sh, r, c, r == 0 ? std::string("h") : std::to_string(qty[r] + static_cast<int>(c)));
    }
    t->d.SetInput(sh, 1, 400, "=B2*2");  // a formula goes with its row
    t->d.ModifyStyle(sh, Rect::Cell(2, 0), [](yc::model::Style& x) { x.bold = true; });  // and so does a format
    t->d.SetInput(sh, last - 5, 3, "far");  // a row without a key far down stays after the rows with one
    t->d.SetInput(sh, last, 0, "z");        // one with a key in the last row comes up under the list
    t->d.Recalc();
    const auto t0 = std::chrono::steady_clock::now();
    t->d.Begin("Sort");
    t->d.Sort(sh, Rect{0, 0, last, yc::core::kMaxCols - 1}, {yc::engine::SortKey{0, false}}, true);
    t->d.Commit();
    t->d.Recalc();
    *seconds = Seconds(t0);
    return t;
  };
  double small_s = 0, whole_s = 0;
  const auto small = sorted(200, &small_s);  // 201 rows: each is copied
  const uint32_t last = small->d.S(small->sheet())->row_limit - 1;
  const auto whole = sorted(last, &whole_s);
  CHECK(whole_s < Limit(5.0, 60.0));  // was 80 s
  const uint32_t a = small->sheet(), b = whole->sheet();
  int differ = 0;
  auto same = [&](uint32_t ra, uint32_t rb) {
    for (uint32_t c = 0; c <= 401; ++c) {
      const bool bold_a = small->d.wb().styles->Get(small->d.S(a)->GetStyle(ra, c)).bold, bold_b = whole->d.wb().styles->Get(whole->d.S(b)->GetStyle(rb, c)).bold;
      if (small->d.GetInputText(a, ra, c) != whole->d.GetInputText(b, rb, c) || !(small->d.GetValue(a, ra, c) == whole->d.GetValue(b, rb, c)) || bold_a != bold_b) ++differ;
    }
  };
  for (uint32_t r = 0; r < 10; ++r) same(r, r);               // the list
  for (uint32_t k = 0; k <= 8; ++k) same(200 - k, last - k);  // the rows at the end
  CHECK(differ == 0);
  const uint32_t sh = whole->sheet();
  CHECK(whole->T("A2") == "a");
  CHECK(whole->d.wb().styles->Get(whole->d.S(sh)->GetStyle(1, 0)).bold);
  CHECK(whole->T("A3") == "b");
  CHECK(whole->T("A4") == "c");
  CHECK(whole->d.GetInputText(sh, 3, 400) == "=B4*2");
  CHECK(whole->d.GetValue(sh, 3, 400).AsDouble() == 8);
  CHECK(whole->T("A5") == "z");
  CHECK(whole->T("A6").empty());
  CHECK(whole->N("B6") == 10);  // the row without a key, after the rows with one
  CHECK(whole->d.GetValue(sh, last - 4, 3).str() == "far");  // a row down: "z" was under it
  CHECK(whole->d.GetValue(sh, last - 5, 3).IsEmpty());
  CHECK(whole->d.GetValue(sh, last, 0).IsEmpty());
  REQUIRE(whole->d.Undo());
  whole->d.Recalc();
  CHECK(whole->T("A2") == "c");
  CHECK(whole->d.GetInputText(sh, 1, 400) == "=B2*2");
  CHECK(whole->d.GetValue(sh, last - 5, 3).str() == "far");
  CHECK(whole->d.GetValue(sh, last, 0).str() == "z");
  CHECK_FALSE(whole->d.wb().styles->Get(whole->d.S(sh)->GetStyle(1, 0)).bold);
}

TEST_CASE("A sort by the rows that hold something puts every row where the order of its key says") {
  // random lists with rows that hold nothing, rows without a key, formats, notes and hyperlinks, sorted whole: numbers,
  // then texts, then the rows without a key in the order they had, each row with its cells. Every other list has one
  // cell far to the right: it is a million cells then, and only its rows that hold something are copied
  std::mt19937 rng(20270101);
  constexpr uint32_t kRows = 220, kCols = 5, kFar = 6000;
  struct Line {
    int kind = 0;  // 0 nothing, 1 cells without a key, 2 a number, 3 a text
    int num = 0;
    std::string text, cells[kCols];
    bool bold = false, link = false, note = false, has_far = false;  // (`far` is a word of windows.h)
  };
  for (int round = 0; round < 24; ++round) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    std::vector<Line> lines(kRows);
    bool far_left = round % 2 == 1;
    for (uint32_t r = 0; r < kRows; ++r) {
      Line& x = lines[r];
      const uint32_t pick = rng() % 10;
      x.kind = pick < 3 ? 0 : pick < 4 ? 1 : pick < 7 ? 2 : 3;
      if (x.kind == 0) continue;
      if (x.kind == 2) x.num = static_cast<int>(rng() % 12), t.d.SetInput(sh, r, 0, std::to_string(x.num));
      if (x.kind == 3) x.text = std::string(1, static_cast<char>('a' + rng() % 6)) + static_cast<char>('a' + rng() % 3), t.d.SetInput(sh, r, 0, x.text);
      for (uint32_t c = 1; c < kCols; ++c) {
        if (c > 2 && rng() % 3 == 0) continue;  // (the first two always: a note and a link sit on them)
        x.cells[c] = "r" + std::to_string(r) + "c" + std::to_string(c);
        t.d.SetInput(sh, r, c, x.cells[c]);
      }
      if (rng() % 4 == 0) x.bold = true, t.d.ModifyStyle(sh, Rect::Cell(r, 1), [](yc::model::Style& st) { st.bold = true; });
      if (rng() % 5 == 0) x.link = true, t.d.SetHyperlink(sh, r, 2, yc::model::Hyperlink{"https://example.com/" + std::to_string(r), "", ""});
      if (rng() % 5 == 0) x.note = true, t.d.SetNote(sh, r, 1, "me", "n" + std::to_string(r));
      if (far_left) x.has_far = true, far_left = false, t.d.SetInput(sh, r, kFar, "far");
    }
    t.d.Recalc();
    t.d.Begin("Sort");
    t.d.Sort(sh, Rect{0, 0, kRows - 1, yc::core::kMaxCols - 1}, {yc::engine::SortKey{0, false}}, false);
    t.d.Commit();
    t.d.Recalc();
    std::vector<uint32_t> order(kRows);
    for (uint32_t i = 0; i < kRows; ++i) order[i] = i;
    std::stable_sort(order.begin(), order.end(), [&](uint32_t a, uint32_t b) {
      const Line& x = lines[a];
      const Line& y = lines[b];
      const int rx = x.kind == 2 ? 0 : x.kind == 3 ? 1 : 2, ry = y.kind == 2 ? 0 : y.kind == 3 ? 1 : 2;
      if (rx != ry) return rx < ry;
      if (rx == 0) return x.num < y.num;
      return rx == 1 && x.text < y.text;
    });
    int wrong = 0;
    const auto* s = t.d.S(sh);
    for (uint32_t i = 0; i < kRows; ++i) {
      const Line& x = lines[order[i]];
      const yc::core::Value& key = t.d.GetValue(sh, i, 0);
      if (x.kind == 2 ? !(key.IsNumber() && key.number() == x.num) : x.kind == 3 ? !(key.IsString() && key.str() == x.text) : !key.IsEmpty()) ++wrong;
      for (uint32_t c = 1; c < kCols; ++c) {
        const yc::core::Value& v = t.d.GetValue(sh, i, c);
        if (x.cells[c].empty() ? !v.IsEmpty() : !(v.IsString() && v.str() == x.cells[c])) ++wrong;
      }
      if (t.d.wb().styles->Get(s->GetStyle(i, 1)).bold != x.bold) ++wrong;
      const auto link = s->links->find((uint64_t{i} << 16) | 2);
      if ((link != s->links->end()) != x.link || (x.link && link->second.address != "https://example.com/" + std::to_string(order[i]))) ++wrong;
      const auto note = s->notes->find((uint64_t{i} << 16) | 1);
      if ((note != s->notes->end()) != x.note || (x.note && note->second.text != "n" + std::to_string(order[i]))) ++wrong;
      if (t.d.GetValue(sh, i, kFar).IsEmpty() == x.has_far) ++wrong;
    }
    INFO("round " << round);
    CHECK(wrong == 0);
  }
}

TEST_CASE("Remove Duplicates over whole columns compares and moves the rows that hold something") {
  // scale_sweep --wide: a key was made for every row and every row copied: a list of 60 columns with one cell left in
  // the sheet's last row took 5 s. The rows must land where the comparison of every row puts them
  auto deduped = [](uint32_t last, double* seconds, uint32_t* removed) {
    auto t = std::make_unique<yctest::Doc>();
    const uint32_t sh = t->sheet();
    const char* names[6] = {"Name", "a", "b", "a", "c", "b"};  // the second a repeats the first; the second b differs in a column
    for (uint32_t r = 0; r < 6; ++r) {
      t->d.SetInput(sh, r, 0, names[r]);
      for (uint32_t c = 1; c < 300; ++c) t->d.SetInput(sh, r, c, r == 0 ? std::string("h") : std::to_string(names[r][0] + static_cast<int>(c)));
    }
    t->d.SetInput(sh, 5, 7, "other");
    t->d.SetInput(sh, last, 0, "z");  // a row of its own in the last row: it comes up under the one empty row kept
    t->d.SetInput(sh, last - 3, 0, "a");  // and a third a above it, which goes
    for (uint32_t c = 1; c < 300; ++c) t->d.SetInput(sh, last - 3, c, std::to_string('a' + static_cast<int>(c)));
    t->d.Recalc();
    const auto t0 = std::chrono::steady_clock::now();
    t->d.Begin("Remove Duplicates");
    *removed = t->d.RemoveDuplicates(sh, Rect{0, 0, yc::core::kMaxRows - 1, 299}, {}, true);
    t->d.Commit();
    t->d.Recalc();
    *seconds = Seconds(t0);
    return t;
  };
  double small_s = 0, whole_s = 0;
  uint32_t small_n = 0, whole_n = 0;
  const auto small = deduped(200, &small_s, &small_n);
  const uint32_t last = small->d.S(small->sheet())->row_limit - 1;
  const auto whole = deduped(last, &whole_s, &whole_n);
  CHECK(whole_s < Limit(5.0, 60.0));  // was 25 s
  CHECK(small_n == 200u - 6u);  // a, b, c, the other b, one empty row and z stay
  CHECK(whole_n == last - 6u);
  int differ = 0;
  for (uint32_t r = 0; r < 12; ++r) {
    for (uint32_t c = 0; c < 300; ++c) {
      if (!(small->d.GetValue(small->sheet(), r, c) == whole->d.GetValue(whole->sheet(), r, c))) ++differ;
    }
  }
  CHECK(differ == 0);
  CHECK(whole->T("A2") == "a");
  CHECK(whole->T("A3") == "b");
  CHECK(whole->T("A4") == "c");
  CHECK(whole->T("A5") == "b");
  CHECK(whole->T("H5") == "other");
  CHECK(whole->T("A6").empty());
  CHECK(whole->T("A7") == "z");
  CHECK(whole->T("A8").empty());
  CHECK(whole->d.GetValue(whole->sheet(), last, 0).IsEmpty());
  CHECK(whole->d.GetValue(whole->sheet(), last - 3, 5).IsEmpty());
  REQUIRE(whole->d.Undo());
  CHECK(whole->T("A4") == "a");
  CHECK(whole->d.GetValue(whole->sheet(), last, 0).str() == "z");
  CHECK(whole->d.GetValue(whole->sheet(), last - 3, 0).str() == "a");
}

TEST_CASE("A PivotTable's source with rows that hold nothing is read by the rows that hold a value") {
  // scale_sweep --wide: every cell of the source was read three times and every row made a record: whole columns of 60
  // over a list with one cell left in the sheet's last row took 3.4 s to read, and Recommended PivotTables 5.5 s. The
  // rows that hold nothing are one record of blanks, which gives the report what a million of them gave: a (blank)
  // item and nothing to count or add
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  constexpr uint32_t kCols = 8;
  for (uint32_t c = 0; c < kCols; ++c) t.d.SetInput(sh, 0, c, "F" + std::to_string(c));
  const char* names[3] = {"a", "b", "a"};
  for (uint32_t r = 1; r <= 3; ++r) {
    t.d.SetInput(sh, r, 0, names[r - 1]);
    for (uint32_t c = 1; c < kCols; ++c) t.d.SetInput(sh, r, c, std::to_string(r * 10 + c));
  }
  const uint32_t two_places = t.d.wb_mut().styles.mut().InternString("0.00");
  t.d.ModifyStyle(sh, Rect{1, 2, 3, 2}, [two_places](yc::model::Style& x) { x.numfmt = two_places; });
  const uint32_t last = 5000;
  t.d.SetInput(sh, last, 1, "7");
  t.d.Recalc();
  yc::model::PivotTable p;
  p.src_sheet = sh;
  p.src = Rect{0, 0, yc::core::kMaxRows - 1, kCols - 1};  // whole columns: down to the used range
  yc::engine::PivotCache cache;
  std::string err;
  REQUIRE(yc::engine::ReadPivotSource(t.d.wb(), p, &cache, &err));
  REQUIRE(cache.source_records == 5);  // a, b, a, the rows that hold nothing, the last row
  CHECK(cache.records[0][0].str() == "a");
  CHECK(cache.records[2][kCols - 1].AsDouble() == 30 + kCols - 1);
  for (uint32_t c = 0; c < kCols; ++c) CHECK(cache.records[3][c].IsEmpty());
  CHECK(cache.records[4][0].IsEmpty());
  CHECK(cache.records[4][1].AsDouble() == 7);
  CHECK(cache.numfmts[2] == "0.00");
  CHECK(cache.numfmts[1].empty());
  // the report: a and b by name with the count and the sum of F1, and the (blank) item of the rows without a name
  yc::model::PivotAxisField name;
  name.field = 0;
  p.rows.push_back(name);
  yc::model::PivotDataField sum, count;
  sum.field = count.field = 1;
  count.func = yc::model::PivotFunc::Count;
  p.data.push_back(sum);
  p.data.push_back(count);
  REQUIRE(yc::engine::ReadPivotSource(t.d.wb(), p, &cache, &err));
  const auto rep = yc::engine::ComputePivot(p, cache);
  std::map<std::string, std::pair<double, double>> got;  // a row's label -> its sum and count
  for (uint32_t r = 0; r < rep.rows; ++r) {
    const auto& label = rep.at(r, 0);
    if (label.kind != yc::engine::PivotCell::RowLabel || rep.cols < 3) continue;
    got[yc::engine::DisplayTextOf(label.v, "General")] = {rep.at(r, 1).v.AsDouble(), rep.at(r, 2).v.AsDouble()};
  }
  CHECK(got["a"] == std::pair<double, double>{11 + 31, 2});
  CHECK(got["b"] == std::pair<double, double>{21, 1});
  CHECK(got["(blank)"] == std::pair<double, double>{7, 1});
}

TEST_CASE("on a protected sheet, unlocked whole columns are cleared, and a locked cell among them is refused") {
  // a range past 2,000,000 cells counted as locked without a look: Delete over B:C, both unlocked, was refused on a
  // protected sheet (Excel 16 clears them and refuses B:D, measured). The cells are read by their own, their rows' and their columns' styles
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  t.d.ModifyStyle(sh, yc::core::Rect{0, 1, last, 2}, [](yc::model::Style& s) { s.locked = false; });  // B:C
  REQUIRE(t.Set("B5", "x"));
  REQUIRE(t.Set("C900000", "y"));
  REQUIRE(t.d.ProtectSheet(sh, yc::model::SheetProtection{}, ""));
  const yc::core::Rect bc{0, 1, last, 2};
  const auto t0 = std::chrono::steady_clock::now();
  CHECK_FALSE(t.d.IsLockedRange(sh, bc));
  CHECK(t.d.IsLockedRange(sh, yc::core::Rect{0, 1, last, 3}));  // D is locked
  CHECK(Seconds(t0) < Limit(1.0));
  t.d.ClearContents(sh, bc);
  CHECK(t.T("B5").empty());
  CHECK(t.T("C900000").empty());
  // one locked cell inside the unlocked columns, a row of its own, and an unlocked row over locked columns
  t.d.UnprotectSheet(sh, "");
  t.d.ModifyStyle(sh, yctest::Doc::Range("C7"), [](yc::model::Style& s) { s.locked = true; });
  t.d.ModifyStyle(sh, yc::core::Rect{10, 0, 10, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.locked = false; });
  REQUIRE(t.d.ProtectSheet(sh, yc::model::SheetProtection{}, ""));
  CHECK(t.d.IsLockedRange(sh, bc));
  CHECK_FALSE(t.d.IsLockedRange(sh, yc::core::Rect{10, 0, 10, yc::core::kMaxCols - 1}));
  CHECK_FALSE(t.d.IsLockedRange(sh, yc::core::Rect{0, 1, 5, 2}));
}

TEST_CASE("a format from row 2 to the sheet's last cell (Ctrl+Shift+End from B2) is set, in a moment") {
  // B2:XFD1048576 is neither whole rows nor whole columns and past 20,000,000 cells: ModifyStyle set nothing at all
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  REQUIRE(t.Set("C1", "head"));
  t.d.ModifyStyle(sh, yctest::Doc::Range("D1"), [](yc::model::Style& s) { s.italic = true; });
  auto st = [&](uint32_t r, uint32_t c) { return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)); };
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Bold");
  t.d.ModifyStyle(sh, yc::core::Rect{1, 1, last, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.bold = true; });
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(3.0));
  CHECK(st(1, 1).bold);
  CHECK(st(last, 16383).bold);
  CHECK(st(500000, 7000).bold);
  CHECK_FALSE(st(0, 1).bold);  // row 1 as it was
  CHECK_FALSE(st(0, 3).bold);
  CHECK(st(0, 3).italic);
  CHECK_FALSE(st(5, 0).bold);  // column A isn't in it
  REQUIRE(t.d.Undo());
  CHECK_FALSE(st(1, 1).bold);
  CHECK_FALSE(st(last, 16383).bold);
}

TEST_CASE("Fill Right over whole rows from a column formatted whole gives every row the column's format") {
  // the line copied for the bulk fill was cut to the used range, and a column's format doesn't make cells used: B500
  // stayed plain under rows 3:1048576 filled right from column A, whose border was the column's own. A fill copies what
  // the source cell shows (Excel 16 didn't answer for minutes over these rows, measured)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  using LS = yc::model::LineStyle;
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  t.d.SetBorders(sh, yc::core::Rect{0, 0, last, 0}, yc::engine::BorderPreset::Left, LS::Thin, 0);  // A:A, the column's
  REQUIRE(t.Set("A5", "x"));
  auto left = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(p.row, p.col)).border[yc::model::kLeft].style;
  };
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Fill Right");
  t.d.FillRight(sh, yc::core::Rect{2, 0, last, yc::core::kMaxCols - 1});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(left("B500") == LS::Thin);
  CHECK(left("XFD1000000") == LS::Thin);
  CHECK(left("B2") == LS::None);  // a row above the fill
  CHECK(t.T("XFD5") == "x");
  REQUIRE(t.d.Undo());
  CHECK(left("B500") == LS::None);
}

TEST_CASE("Row and Column Differences look only at the lines that matter, and select what comparing every cell does") {
  // scale_sweep: Column Differences over the whole sheet with a value in XFD1048576 compared 17 billion cells (a freeze).
  // Random sheets: the cells found are the ones a cell-by-cell comparison finds
  auto brute = [](const yc::model::Sheet& s, yc::core::Rect w, uint32_t cr, uint32_t cc, bool rows) {
    std::set<std::pair<uint32_t, uint32_t>> out;
    auto same = [&](uint32_t r, uint32_t c, uint32_t r2, uint32_t c2) {
      const uint32_t f1 = s.GetFormula(r, c), f2 = s.GetFormula(r2, c2);
      if (f1 || f2) return f1 == f2;
      const auto& a = s.GetValue(r, c);
      const auto& b = s.GetValue(r2, c2);
      if (a.IsEmpty() || b.IsEmpty()) return a.IsEmpty() == b.IsEmpty();
      if (a.IsNumeric() && b.IsNumeric()) return a.AsDouble() == b.AsDouble();
      if (a.IsString() && b.IsString()) return a.str() == b.str();
      return false;
    };
    w.r1 = std::min(w.r1, s.used.r1);
    w.c1 = std::min(w.c1, s.used.c1);
    for (uint32_t r = w.r0; r <= w.r1; ++r) {
      for (uint32_t c = w.c0; c <= w.c1; ++c) {
        if (s.rows->IsHidden(r) || s.cols->IsHidden(c)) continue;
        const uint32_t r2 = rows ? r : cr, c2 = rows ? cc : c;
        if ((r != r2 || c != c2) && !same(r, c, r2, c2)) out.insert({r, c});
      }
    }
    return out;
  };
  uint32_t seed = 12345;
  auto rnd = [&](uint32_t n) {
    seed = seed * 1103515245u + 12345u;
    return (seed >> 16) % n;
  };
  for (int round = 0; round < 60; ++round) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (int k = 0; k < 40; ++k) {
      const std::string a1 = std::string(1, static_cast<char>('A' + rnd(8))) + std::to_string(1 + rnd(10));
      const uint32_t kind = rnd(4);
      REQUIRE(t.Set(a1.c_str(), kind == 0 ? "x" : kind == 1 ? "1" : kind == 2 ? "=1+1" : "2"));
    }
    if (rnd(2)) {
      const uint32_t h = rnd(10);
      t.d.HideRows(sh, h, h, true);
    }
    const yc::core::Rect w{0, 0, 11, 9};
    const uint32_t cr = rnd(10), cc = rnd(8);
    for (const bool rows : {true, false}) {
      std::set<std::pair<uint32_t, uint32_t>> got;
      for (const auto& x : yc::engine::DifferenceCells(*t.d.S(sh), w, cr, cc, rows)) {
        for (uint32_t r = x.r0; r <= x.r1; ++r) {
          for (uint32_t c = x.c0; c <= x.c1; ++c) got.insert({r, c});
        }
      }
      INFO("round " << round << (rows ? " rows" : " columns") << " at " << cr << "," << cc);
      CHECK(got == brute(*t.d.S(sh), w, cr, cc, rows));
    }
  }
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Name"));
  REQUIRE(t.Set("B2", "10"));
  REQUIRE(t.Set("XFD1048576", "far"));
  const auto t0 = std::chrono::steady_clock::now();
  const auto found = yc::engine::DifferenceCells(*t.d.S(sh), yc::core::Rect{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1}, 0, 0, false);
  CHECK(Seconds(t0) < Limit(2.0));  // was a freeze
  CHECK_FALSE(found.empty());
}

TEST_CASE("a formula typed in a table over whole columns fills its calculated column in one paste") {
  // a table given whole columns to the hard row limit had two billion rows, and the column was filled a paste a row:
  // doc_fuzz --wide reached 49 GB of memory
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Qty"));
  REQUIRE(t.Set("B1", "Twice"));
  REQUIRE(t.Set("A2", "5"));
  REQUIRE(t.d.AddTable(sh, yc::core::Rect{0, 0, yc::core::kMaxRows - 1, 1}, true, "") != 0);  // to the hard limit
  REQUIRE(t.d.S(sh)->tables->size() == 1);
  CHECK(t.d.S(sh)->tables->front().range.r1 == t.d.S(sh)->row_limit - 1);  // the sheet's rows
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Type");
  REQUIRE(t.d.SetInput(sh, 1, 1, "=A2*2"));  // B2
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t0) < Limit(10.0));
  CHECK(t.F("B3") == "=A3*2");
  CHECK(t.F("B1000000") == "=A1000000*2");
  CHECK(t.N("B2") == 10);
}

TEST_CASE("a column inserted into a table across the whole width renames its headers in a moment") {
  // doc_fuzz --wide: each header renamed by the shift walked every formula and rebuilt the engine's index (one walk a
  // header over 16,384 columns), and the next free ColumnN name was looked for in every header for each try
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Qty"));
  REQUIRE(t.Set("A2", "5"));
  REQUIRE(t.Set("A3", "7"));
  REQUIRE(t.d.AddTable(sh, yc::core::Rect{0, 0, 2, yc::core::kMaxCols - 2}, true, "") != 0);  // A1:XFC3, room to shift
  for (int i = 0; i < 2000; ++i) REQUIRE(t.Set(("A" + std::to_string(10 + i)).c_str(), "=SUM(Table1[Column3])"));
  REQUIRE(t.Set("C2", "4"));
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Insert");
  t.d.InsertCols(sh, 1, 1);  // a column at B, inside the table
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(10.0));
  REQUIRE(t.d.S(sh)->tables->size() == 1);
  CHECK(t.T("A1") == "Qty");
  CHECK(t.d.S(sh)->tables->front().range.c1 == yc::core::kMaxCols - 1);  // it grew by the column
}

TEST_CASE("Fill Right then Fill Down over the whole sheet is refused before it writes billions of values") {
  // basics seq297242: Fill Right copied column A into every column, and Fill Down then wrote row 1 into a million rows
  // (17 billion values, a freeze). A fill past 20,000,000 filled cells is refused, as a copy that large is
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Name"));
  REQUIRE(t.Set("A2", "AAPL"));
  REQUIRE(t.Set("XFD1048576", "far"));
  const yc::core::Rect all{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1};
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Fill Right");
  t.d.FillRight(sh, all);
  t.d.Commit();
  CHECK(t.T("XFD1") == "Name");  // two values across: 32,766 cells
  const uint32_t refused = t.d.protect_blocks();
  t.d.Begin("Fill Down");
  t.d.FillDown(sh, all);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));  // was a freeze
  CHECK(t.d.protect_blocks() == refused + 1);
  CHECK(t.d.block_too_large());
  CHECK(t.T("B500").empty());
  CHECK(t.T("A2") == "AAPL");
}

TEST_CASE("Fill Right across a table as wide as the sheet syncs its headers once, in a moment") {
  // basics seq308046: Ctrl+R pasted a column at a time, and each paste made all 16,384 headers text again (268
  // million header texts: a freeze)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Name"));
  REQUIRE(t.Set("A2", "7"));
  REQUIRE(t.d.AddTable(sh, yc::core::Rect{0, 0, 2, yc::core::kMaxCols - 1}, true, "") != 0);  // 1:3, every column
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Fill Right");
  t.d.FillRight(sh, yc::core::Rect{1, 0, 2, yc::core::kMaxCols - 1});  // rows 2:3
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));  // was a freeze
  CHECK(t.T("XFD2") == "7");
  CHECK(t.T("A1") == "Name");
  CHECK(t.d.S(sh)->tables->front().columns.size() == yc::core::kMaxCols);
}

TEST_CASE("an array formula over the whole sheet is refused before it takes the machine's memory") {
  // doc_fuzz --wide: Ctrl+Shift+Enter over A1:XFD1048576 through the Document (Python's Range.FormulaArray) calculated
  // an array of 17 billion values, and the process held 80 GB before it died. The UI refused past 20,000,000 cells
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  std::string err;
  const auto t0 = std::chrono::steady_clock::now();
  CHECK_FALSE(t.d.SetArrayFormula(sh, yc::core::Rect{0, 0, 1048575, yc::core::kMaxCols - 1}, "ROW()", &err));
  CHECK(err.find("too large") != std::string::npos);
  CHECK(Seconds(t0) < Limit(1.0));
  CHECK(t.d.SetArrayFormula(sh, yc::core::Rect{0, 0, 2, 1}, "ROW()", &err));  // A1:B3
  t.d.Recalc();
  CHECK(t.T("A1") == "1");
}

TEST_CASE("cells inserted down most of the sheet under a row with a style in every cell are refused, not run out of memory") {
  // B2 to the last cell (Ctrl+Shift+End with a value in XFD1048576) inserted shifting down under Outside Borders on
  // the whole sheet: row 1's 16,383 styles copied to a million rows each
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  using LS = yc::model::LineStyle;
  t.d.SetBorders(sh, yc::core::Rect{0, 0, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1}, yc::engine::BorderPreset::Outside, LS::Thin, 0);
  t.Set("XFD1048576", "far");
  const uint32_t refused = t.d.protect_blocks();
  const auto t0 = std::chrono::steady_clock::now();
  CHECK_FALSE(t.d.InsertCells(sh, yc::core::Rect{1, 1, 1048575, yc::core::kMaxCols - 1}, true));
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.d.protect_blocks() == refused + 1);
  CHECK(t.d.block_too_large());
  // a few rows of it go in (row 1's top border isn't theirs: the row under them has none, as in Excel)
  CHECK(t.d.InsertCells(sh, yc::core::Rect{1, 1, 3, yc::core::kMaxCols - 1}, true));
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(2, 7)).border[yc::model::kTop].style == LS::None);
  // inside a grid every border is theirs
  t.d.SetBorders(sh, yc::core::Rect{9, 1, 12, 3}, yc::engine::BorderPreset::All, LS::Thin, 0);
  t.d.InsertRows(sh, 11, 2, 0);
  for (int e = yc::model::kLeft; e <= yc::model::kBottom; ++e) CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(11, 2)).border[e].style == LS::Thin);
}

TEST_CASE("Ctrl+Enter's cells over half a million merged cells down a column are found in a moment") {
  using yc::engine::WithoutMergedTails;
  auto cells = [](const std::vector<yc::core::Rect>& v) {
    uint64_t n = 0;
    for (const auto& r : v) n += uint64_t{r.Rows()} * r.Cols();
    return n;
  };
  auto has = [](const std::vector<yc::core::Rect>& v, uint32_t r, uint32_t c) {
    return std::any_of(v.begin(), v.end(), [&](const yc::core::Rect& x) { return x.Contains(r, c); });
  };
  {  // B2:C4 with B3:C4 merged: B2, C2 and B3 (Excel 16, measured by keys 2026-11-29)
    yctest::Doc t;
    REQUIRE(t.d.Merge(t.sheet(), yctest::Doc::Range("B3:C4")));
    const auto v = WithoutMergedTails(*t.d.S(t.sheet()), {yctest::Doc::Range("B2:C4")});
    CHECK(cells(v) == 3);
    CHECK(has(v, 1, 1));
    CHECK(has(v, 1, 2));
    CHECK(has(v, 2, 1));
    CHECK_FALSE(has(v, 2, 2));
    CHECK_FALSE(has(v, 3, 1));
  }
  // basics seq820340: B9:C10 merged, Ctrl+Shift+Down and Ctrl+D made it 524,284 merged cells down to the sheet's end,
  // and Ctrl+Enter over them froze the window (every merged cell copied the list of areas it had cut)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  {
    auto& mm = t.d.wb_mut().MutSheetById(sh)->merges.mut();
    for (uint32_t r = 8; r + 1 <= last; r += 2) mm.push_back(yc::core::Rect{r, 1, r + 1, 2});
  }
  REQUIRE(t.d.S(sh)->merges->size() > 500000);
  const auto t0 = std::chrono::steady_clock::now();
  const auto v = WithoutMergedTails(*t.d.S(sh), {yc::core::Rect{8, 1, last, 2}});
  CHECK(Seconds(t0) < Limit(2.0));
  CHECK(cells(v) == t.d.S(sh)->merges->size());  // one first cell of each
  CHECK(has(v, 8, 1));
  CHECK_FALSE(has(v, 8, 2));
  CHECK_FALSE(has(v, 9, 1));
  CHECK(has(v, 10, 1));
}

TEST_CASE("Fill Right over the whole sheet after Clear All left one row of Outside Borders is done in a moment") {
  // basics seq812720 (filtered): Ctrl+A, Outside Borders, Clear All over the rows the filter showed (row 3 kept its
  // borders and its value, the filter went), then Ctrl+R over the whole sheet froze YCGrid and took 6 GB
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  using LS = yc::model::LineStyle;
  const uint32_t last = yc::core::kMaxRows - 1, right = yc::core::kMaxCols - 1;
  t.d.SetBorders(sh, yc::core::Rect{0, 0, last, right}, yc::engine::BorderPreset::Outside, LS::Thin, 0);
  t.Set("A3", "MSFT");
  t.Set("B3", "20");
  t.d.ClearAll(sh, yc::core::Rect{0, 0, 1, right}, yc::engine::kSrcUser, true);
  t.d.ClearAll(sh, yc::core::Rect{3, 0, last, right}, yc::engine::kSrcUser, true);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.FillRight(sh, yc::core::Rect{0, 0, last, right});
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.T("XFD3") == "MSFT");
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(2, 7)).border[yc::model::kLeft].style == LS::Thin);  // A3's left border
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(500, 7)).border[yc::model::kLeft].style == LS::None);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(500, right)).border[yc::model::kRight].style == LS::None);  // A500's look
}

TEST_CASE("cells inserted with a shift right over a sheet grown past a million rows are checked in a moment") {
  // basics seq321952: Insert Sheet Rows over the whole sheet (a value in XFD1048576) grew it to two million rows, and
  // Ctrl+Shift+= with rows 1:1048576 then read 34 billion cells one by one for a value the shift would push off (33 s)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("XFD1048576", "far");
  t.d.InsertRows(sh, 0, 1048576);
  REQUIRE(t.d.S(sh)->used.r1 == 2097151);
  const auto t0 = std::chrono::steady_clock::now();
  const uint32_t refused = t.d.protect_blocks();
  CHECK(t.d.InsertCells(sh, yc::core::Rect{0, 0, 1048575, yc::core::kMaxCols - 1}, false));  // nothing there to push off
  CHECK(t.d.protect_blocks() == refused);
  CHECK(Seconds(t0) < Limit(3.0));
  // cells as wide as the sheet shifted right are rows (Excel 16, measured: edge_insert_cells_right): the value moves
  // down with them instead of being pushed off XFD
  const auto t1 = std::chrono::steady_clock::now();
  CHECK(t.d.InsertCells(sh, yc::core::Rect{1048576, 0, 2097151, yc::core::kMaxCols - 1}, false));
  CHECK(t.d.protect_blocks() == refused);
  CHECK(t.d.S(sh)->used.r1 == 2097151 + 2 * 1048576);  // rows went in both times
  CHECK(Seconds(t1) < Limit(3.0));
}

TEST_CASE("a million rows inserted under rows that keep Normal over formatted columns take it as their own Normal") {
  // basics seq327428: Wrap Text over D5:XFD1048576 goes to the columns' styles, rows 1:4 keeping Normal cell by cell;
  // a million rows inserted at row 5 took that Normal cell by cell (17 billion styles: out of memory)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.ModifyStyle(sh, yc::core::Rect{4, 3, 1048575, yc::core::kMaxCols - 1}, [](yc::model::Style& st) { st.wrap = true; });
  auto wrap = [&](uint32_t r, uint32_t c) { return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)).wrap; };
  REQUIRE(wrap(4, 3));
  REQUIRE_FALSE(wrap(3, 3));
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("insert");
  t.d.InsertRows(sh, 4, 1048572, 0);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  // the new rows show what row 4 shows (Normal), the rows that moved down keep their Wrap Text
  CHECK_FALSE(wrap(4, 3));
  CHECK_FALSE(wrap(600000, 9000));
  CHECK_FALSE(wrap(1048575, 3));
  CHECK(wrap(1048576, 3));
  CHECK_FALSE(wrap(1048576, 2));  // column C was never wrapped
  REQUIRE(t.d.Undo());
  CHECK(wrap(4, 3));
}

TEST_CASE("Clear Formats from a cell to the sheet's last cell under formatted columns ends in a moment") {
  // doc_fuzz --wide --more seed 89031: Clear All over C11:XFD1048576 with columns C:XFD formatted gave each of 17
  // billion cells Normal one by one (out of memory); the columns lose their formats and rows 1:10 keep showing them
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.ModifyStyle(sh, yc::core::Rect{0, 2, 1048575, yc::core::kMaxCols - 1}, [](yc::model::Style& st) { st.bold = true; });
  t.d.ModifyStyle(sh, yc::core::Rect{6, 0, 6, yc::core::kMaxCols - 1}, [](yc::model::Style& st) { st.italic = true; });  // row 7
  t.Set("E20", "x");
  auto st = [&](uint32_t r, uint32_t c) { return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)); };
  REQUIRE(st(500000, 9000).bold);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("clear");
  t.d.ClearAll(sh, yc::core::Rect{10, 2, 1048575, yc::core::kMaxCols - 1});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK_FALSE(st(500000, 9000).bold);
  CHECK_FALSE(st(10, 2).bold);
  CHECK(st(9, 2).bold);           // C10, above the cells cleared
  CHECK(st(0, 16383).bold);       // XFD1
  CHECK(st(6, 5).italic);         // row 7's format
  CHECK(st(6, 5).bold);
  CHECK_FALSE(st(20, 1).bold);    // B21: column B was never bold
  CHECK(t.T("E20").empty());
  REQUIRE(t.d.Undo());
  CHECK(st(500000, 9000).bold);
  CHECK(t.T("E20") == "x");
  // a shape no other way does is refused, contents and all, before anything changes
  yctest::Doc u;
  const uint32_t s2 = u.sheet();
  u.d.ModifyStyle(s2, yc::core::Rect{0, 2, 1048575, yc::core::kMaxCols - 1}, [](yc::model::Style& x) { x.bold = true; });
  u.Set("E20", "x");
  const uint32_t refused = u.d.protect_blocks();
  // (not to the last row nor the last column, half a million rows above)
  u.d.ClearAll(s2, yc::core::Rect{500000, 2, 1048574, yc::core::kMaxCols - 2});
  CHECK(u.d.protect_blocks() == refused + 1);
  CHECK(u.d.block_too_large());
  CHECK(u.T("E20") == "x");
  // out to the last column, two columns before it: through the rows' styles (basics seq709815)
  u.d.ClearAll(s2, yc::core::Rect{500000, 2, 1048574, yc::core::kMaxCols - 1});
  CHECK(u.d.protect_blocks() == refused + 1);
  auto ust = [&](uint32_t r, uint32_t c) { return u.d.wb().styles->Get(u.d.S(s2)->GetStyle(r, c)); };
  CHECK_FALSE(ust(600000, 9000).bold);
  CHECK(ust(499999, 9000).bold);
  CHECK(ust(1048575, 9000).bold);
  CHECK_FALSE(ust(600000, 1).bold);
}

TEST_CASE("Fill: Ctrl+R across the whole width under conditional formatting keeps the rule's ranges few") {
  // doc_fuzz --wide --more seed 91473: each column's paste added a range to the rule, and each paste's
  // ClearCondFormats walked them all (16,383 ranges: seconds)
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A6", "5");
  yc::model::CfRule cf;
  cf.type = yc::model::CfType::Expression;
  cf.formula1 = "=$A6>3";
  cf.ranges = {Rect{0, 0, 1048575, 0}};  // all of column A
  t.d.AddCondFormat(sh, cf);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  t.d.FillRight(sh, Rect{5, 0, 7, yc::core::kMaxCols - 1});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(1.5));
  const auto& rules = *t.d.S(sh)->cond_formats;
  REQUIRE(rules.size() == 1);
  CHECK(rules.front().ranges.size() <= 3);
  uint64_t covered = 0;
  for (const Rect& r : rules.front().ranges) covered += r.Count();
  CHECK(covered == 1048576 + 3ull * (yc::core::kMaxCols - 1));
  CHECK(t.d.GetValue(sh, 5, 16383).AsDouble() == 5);
}

TEST_CASE("Fill: Ctrl+R across the whole width of a cell with data validation keeps the rules few") {
  // as the conditional formats (doc_fuzz --wide --more seed 91473): a paste a column added a validation rule and
  // each paste's ClearValidation walked them all
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  yc::model::DvRule dv;
  dv.type = yc::model::DvType::List;
  dv.formula1 = "Buy,Sell";
  t.d.SetValidation(sh, Rect{5, 0, 7, 0}, dv);  // A6:A8
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  t.d.FillRight(sh, Rect{5, 0, 7, yc::core::kMaxCols - 1});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(1.5));
  const auto& rules = *t.d.S(sh)->validations;
  uint64_t covered = 0, ranges = 0;
  for (const auto& r : rules) {
    ranges += r.ranges.size();
    for (const Rect& x : r.ranges) covered += x.Count();
  }
  CHECK(ranges <= 3);
  CHECK(covered == 3ull * yc::core::kMaxCols);
}

TEST_CASE("Paste: one cell with data validation pasted over 50,000 cells keeps the rules few") {
  // a paste a tile (PasteRepeated) added a validation rule at each, and each tile's ClearValidation walked them all:
  // the same shape as Fill Right's conditional formats (doc_fuzz --wide --more seed 91473)
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  yc::model::DvRule dv;
  dv.type = yc::model::DvType::List;
  dv.formula1 = "Buy,Sell";
  t.d.SetValidation(sh, Rect{0, 0, 0, 0}, dv);  // A1
  yc::engine::ClipData clip = t.d.Copy(sh, Rect{0, 0, 0, 0});
  clip.carry_notes = true;  // the clipboard's copy: notes and validation come along
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("paste");
  t.d.PasteRepeated(sh, 0, 1, 50000, 1, clip);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(3.0));
  uint64_t covered = 0, ranges = 0;
  for (const auto& r : *t.d.S(sh)->validations) {
    ranges += r.ranges.size();
    for (const Rect& x : r.ranges) covered += x.Count();
  }
  CHECK(t.d.S(sh)->validations->size() <= 2);
  CHECK(ranges <= 3);
  CHECK(covered == 50001);
}

TEST_CASE("Paste: a cell of a list with a conditional format pasted down its column leaves the rule whole") {
  // each pasted cell made way in the rule and was taken in again, which cut the rule's range around it: one cell
  // copied and pasted over a column of 30,000 rows took 36 s, of 300,000 an hour
  using yc::core::Rect;
  const auto covered = [](const yctest::Doc& t) {
    uint64_t cells = 0;
    for (const auto& r : *t.d.S(t.sheet())->cond_formats) {
      for (const Rect& x : r.ranges) cells += x.Count();
    }
    return cells;
  };
  for (const uint32_t n : {40u, 60000u}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    std::vector<yc::core::Value> v;
    for (uint32_t r = 0; r < n; ++r) {
      for (uint32_t c = 0; c < 3; ++c) v.push_back(yc::core::Value::Number(r % 50 + c));
    }
    t.d.SetValues(sh, Rect{1, 0, n, 2}, v);
    yc::model::CfRule e;
    e.type = yc::model::CfType::Expression;
    e.ranges = {Rect{1, 0, n, 2}};
    e.formula1 = "$B2>40";
    t.d.SetCondFormats(sh, {e});
    yc::engine::ClipData clip = t.d.Copy(sh, Rect{1, 1, 1, 1});  // B2, as Ctrl+C takes it
    clip.carry_notes = true;
    REQUIRE(clip.rules.size() == 1);
    INFO(n << " rows");
    auto t0 = std::chrono::steady_clock::now();
    t.d.Begin("paste");
    t.d.PasteRepeated(sh, 1, 1, n, 1, clip);  // down its own column: the rule is as it was
    t.d.Commit();
    CHECK(Seconds(t0) < Limit(2.0));
    REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
    CHECK(t.d.S(sh)->cond_formats->front().ranges == e.ranges);
    CHECK(t.d.S(sh)->cond_formats->front().formula1 == "$B2>40");
    CHECK(t.d.S(sh)->GetValue(n, 1).AsDouble() == 1);
    t0 = std::chrono::steady_clock::now();
    t.d.Begin("paste");
    t.d.PasteRepeated(sh, 1, 2, n, 1, clip);  // down the column beside it, under the same rule: C reads $B as before
    t.d.Commit();
    CHECK(Seconds(t0) < Limit(2.0));
    CHECK(covered(t) == 3ull * n);
    CHECK(t.d.S(sh)->cond_formats->size() == 1);
    t0 = std::chrono::steady_clock::now();
    t.d.Begin("paste");
    t.d.PasteRepeated(sh, 1, 5, n, 1, clip);  // and down a column the rule doesn't hold: it takes it in, a range of it
    t.d.Commit();
    CHECK(Seconds(t0) < Limit(2.0));
    CHECK(covered(t) == 4ull * n);
    uint64_t ranges = 0;
    for (const auto& r : *t.d.S(sh)->cond_formats) ranges += r.ranges.size();
    CHECK(ranges <= 4);
    REQUIRE(t.d.Undo());
    REQUIRE(t.d.Undo());
    REQUIRE(t.d.Undo());
    REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
    CHECK(t.d.S(sh)->cond_formats->front().ranges == e.ranges);
    CHECK(t.d.S(sh)->GetValue(n, 1).AsDouble() == (n - 1) % 50 + 1);
  }
  // a cell pasted where another rule holds the cells makes way for the copy, as before
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("D1", "2");
  yc::model::CfRule a, b;
  a.type = b.type = yc::model::CfType::Expression;
  a.ranges = {Rect{0, 0, 9, 0}};
  a.formula1 = "$A1>0";
  b.ranges = {Rect{0, 3, 9, 3}};
  b.formula1 = "$D1>1";
  t.d.SetCondFormats(sh, {a, b});
  yc::engine::ClipData clip = t.d.Copy(sh, Rect{0, 0, 0, 0});
  clip.carry_notes = true;
  t.d.Begin("paste");
  t.d.PasteRepeated(sh, 2, 3, 3, 1, clip);  // A1 over D3:D5
  t.d.Commit();
  uint64_t on_d = 0;
  for (const auto& r : *t.d.S(sh)->cond_formats) {
    for (const Rect& x : r.ranges) {
      if (x.c0 == 3 && r.formula1.find("$D") != std::string::npos) on_d += x.Count();
    }
  }
  CHECK(on_d == 7);  // D1:D2 and D6:D10 keep the rule that reads $D; D3:D5 have the copy's
}

TEST_CASE("A conditional format whose first cells are cleared reads the same cells afterwards") {
  // the rule's formulas are written for its first cell: =$B2>5 over A2:B10 stayed =$B2>5 over A4:B10 once the formats
  // of A2:B3 were cleared (or a plain cell pasted there), so row 4 read row 2 and the rows that were red weren't
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  yc::model::CfRule e;
  e.type = yc::model::CfType::Expression;
  e.ranges = {Rect{1, 0, 9, 1}};
  e.formula1 = "$B2>5";
  e.formula2 = "A2<>B$1";
  t.d.SetCondFormats(sh, {e});
  t.d.ClearFormats(sh, Rect{1, 0, 2, 1});  // A2:B3
  REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
  CHECK(t.d.S(sh)->cond_formats->front().ranges == std::vector<Rect>{Rect{3, 0, 9, 1}});
  CHECK(t.d.S(sh)->cond_formats->front().formula1 == "$B4>5");
  CHECK(t.d.S(sh)->cond_formats->front().formula2 == "A4<>B$1");
  t.d.ClearCondFormats(sh, Rect{3, 0, 3, 0});  // A4 alone: B4 is the rule's first cell of its first range now
  const auto& r = t.d.S(sh)->cond_formats->front();
  const yc::core::CellPos first{r.ranges.front().r0, r.ranges.front().c0};
  CHECK(r.formula1 == "$B" + std::to_string(first.row + 1) + ">5");
  // a first cell left as it is keeps the formulas as they are
  t.d.ClearCondFormats(sh, Rect{8, 0, 9, 1});
  CHECK(t.d.S(sh)->cond_formats->front().formula1 == r.formula1);
}

TEST_CASE("The rules of many areas cleared together are what an area at a time leaves") {
  // Clear Formats over the rows a filter shows: each run's pass cut the rule's ranges the others had left, and a
  // 300,000-row list with a conditional format never answered
  using yc::core::Rect;
  std::mt19937 rng(5);
  const auto cells = [](const yctest::Doc& t, bool validation) {
    std::set<std::pair<uint32_t, uint64_t>> out;  // (rule, cell)
    uint32_t k = 0;
    const auto add = [&](const std::vector<Rect>& ranges) {
      for (const Rect& x : ranges) {
        for (uint32_t r = x.r0; r <= x.r1; ++r) {
          for (uint32_t c = x.c0; c <= x.c1; ++c) out.emplace(k, (uint64_t{r} << 16) | c);
        }
      }
      ++k;
    };
    if (validation) {
      for (const auto& r : *t.d.S(t.sheet())->validations) add(r.ranges);
    } else {
      for (const auto& r : *t.d.S(t.sheet())->cond_formats) add(r.ranges);
    }
    return out;
  };
  for (int round = 0; round < 12; ++round) {
    yctest::Doc one, all;
    std::vector<Rect> areas;
    for (uint32_t r = 1 + rng() % 3; r < 200; r += 1 + rng() % 5) {
      const uint32_t c0 = round % 3 == 0 ? 1 : rng() % 4, last = r + rng() % 3;
      areas.push_back(Rect{r, c0, last, round % 3 == 0 ? 1 : c0 + rng() % 3});
      r = round % 2 ? last : r;  // (odd rounds: no two areas share a row)
    }
    REQUIRE(areas.size() > 16);
    for (yctest::Doc* t : {&one, &all}) {
      yc::model::CfRule a, b;
      a.type = b.type = yc::model::CfType::Expression;
      a.ranges = {Rect{1, 0, 210, 4}};
      a.formula1 = "$B2>5";
      b.ranges = {Rect{20, 1, 60, 2}, Rect{100, 0, 120, 6}};
      b.formula1 = "B21<C$1";
      t->d.SetCondFormats(t->sheet(), {a, b});
      yc::model::DvRule dv;
      dv.type = yc::model::DvType::Custom;
      dv.formula1 = "=$A2>0";
      t->d.SetValidation(t->sheet(), Rect{1, 0, 150, 3}, dv);
    }
    for (const Rect& a : areas) one.d.ClearAll(one.sheet(), a, yc::engine::kSrcUser, true);
    all.d.ClearAreas(all.sheet(), areas, 2);
    INFO("round " << round);
    CHECK(cells(all, false) == cells(one, false));
    CHECK(cells(all, true) == cells(one, true));
    // each rule's formula is the one written for its first cell
    for (const auto& r : *all.d.S(all.sheet())->cond_formats) {
      if (r.formula1.rfind("$B", 0) == 0) CHECK(r.formula1 == "$B" + std::to_string(r.ranges.front().r0 + 1) + ">5");
    }
    for (const auto& r : *all.d.S(all.sheet())->validations) CHECK(r.formula1 == "=$A" + std::to_string(r.ranges.front().r0 + 1) + ">0");
  }
  // the rows a filter shows of a long list
  yctest::Doc t;
  const uint32_t n = 120000, sh = t.sheet();
  yc::model::CfRule e;
  e.type = yc::model::CfType::Expression;
  e.ranges = {Rect{1, 0, n, 6}};
  e.formula1 = "$D2>40";
  t.d.SetCondFormats(sh, {e});
  std::vector<Rect> runs;
  for (uint32_t r = 2; r + 1 <= n; r += 5) runs.push_back(Rect{r, 0, r + 1, 6});
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Clear Formats");
  t.d.ClearAreas(sh, runs, 1);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(2.0));
  REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
  CHECK(t.d.S(sh)->cond_formats->front().ranges.size() == runs.size() + 1);
  CHECK(t.d.S(sh)->cond_formats->front().ranges.front() == Rect{1, 0, 1, 6});
  CHECK(t.d.S(sh)->cond_formats->front().formula1 == "$D2>40");
  REQUIRE(t.d.Undo());
  CHECK(t.d.S(sh)->cond_formats->front().ranges == e.ranges);
}

TEST_CASE("Fills over the rows a filter shows give each filled cell its source's rules, the hidden rows keeping theirs") {
  // a paste or a fill for each run of rows: each made way in the rules on its own and looked its source up in every
  // range the runs before had left. Ctrl+D, Ctrl+R and Fill Left over a filtered list of 300,000 rows with a
  // conditional format and a validation rule never ended
  using yc::core::Rect;
  const uint32_t n = 200;
  const auto shown_row = [](uint32_t r) { return r >= 1 && r % 5 != 0 && r % 5 != 3; };  // (rows by their index: 0 is the header)
  const auto build = [&](yctest::Doc& t, bool more_rules) {
    const uint32_t sh = t.sheet();
    std::vector<yc::core::Value> v;
    for (uint32_t r = 0; r <= n; ++r) {
      v.push_back(yc::core::Value::String(r == 0 ? "Side" : shown_row(r) ? "Buy" : "Sell"));
      for (uint32_t c = 1; c < 6; ++c) v.push_back(r ? yc::core::Value::Number(r % 9 + c) : yc::core::Value::String(std::string(1, static_cast<char>('a' + c))));
    }
    t.d.SetValues(sh, Rect{0, 0, n, 5}, v);
    yc::model::CfRule all, part;
    all.type = part.type = yc::model::CfType::Expression;
    all.ranges = {Rect{1, 0, n, 5}};
    all.formula1 = "$B2>5";
    part.ranges = {Rect{1, 2, 100, 3}};  // C2:D101
    part.formula1 = "C2>1";
    t.d.SetCondFormats(sh, more_rules ? std::vector<yc::model::CfRule>{all, part} : std::vector<yc::model::CfRule>{all});
    yc::model::DvRule list, custom;
    list.type = yc::model::DvType::List;
    list.formula1 = "1,2,3";
    custom.type = yc::model::DvType::Custom;
    custom.formula1 = "=$A2<>\"\"";
    t.d.SetValidation(sh, Rect{1, 1, 150, 2}, list);    // B2:C151
    t.d.SetValidation(sh, Rect{1, 4, n, 4}, custom);    // E2:E201
    REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, n, 5}));
    yc::model::FilterColumn fc;
    fc.kind = 1;
    fc.values = {"Buy"};
    fc.blanks = false;
    t.d.SetFilterColumn(sh, fc);
    REQUIRE(t.d.S(sh)->rows->IsHidden(3));
    REQUIRE(!t.d.S(sh)->rows->IsHidden(1));
  };
  // which rules hold each cell: conditional formats by their formula, validation by its type
  const auto rules_of = [&](const yctest::Doc& t) {
    std::map<std::pair<uint32_t, uint32_t>, std::set<std::string>> out;
    const auto* s = t.d.S(t.sheet());
    for (const auto& r : *s->cond_formats) {
      const std::string name = r.formula1.find("$B") != std::string::npos ? "all" : "part";
      for (const Rect& x : r.ranges) {
        for (uint32_t rr = x.r0; rr <= x.r1; ++rr) {
          for (uint32_t cc = x.c0; cc <= x.c1; ++cc) out[{rr, cc}].insert(name);
        }
      }
    }
    for (const auto& r : *s->validations) {
      const std::string name = r.type == yc::model::DvType::List ? "list" : "custom";
      for (const Rect& x : r.ranges) {
        for (uint32_t rr = x.r0; rr <= x.r1; ++rr) {
          for (uint32_t cc = x.c0; cc <= x.c1; ++cc) out[{rr, cc}].insert(name);
        }
      }
    }
    return out;
  };
  for (const bool more_rules : {true, false}) {
    for (const int dir : {0, 1, 2}) {  // down, right, up
      yctest::Doc t;
      build(t, more_rules);
      const uint32_t sh = t.sheet();
      const auto before = rules_of(t);
      const Rect a{1, 1, n, 4};  // B2:E201
      uint32_t src = 0;
      for (uint32_t r = dir == 2 ? n : 1; r >= 1 && r <= n; r += dir == 2 ? -1 : 1) {
        if (shown_row(r)) {
          src = r;
          break;
        }
      }
      t.d.Begin("fill");
      if (dir == 1) REQUIRE(t.d.FillRightShown(sh, a));
      else REQUIRE(t.d.FillDownShown(sh, a, dir == 2));
      t.d.Commit();
      auto want = before;
      for (uint32_t r = 1; r <= n; ++r) {
        if (!shown_row(r)) continue;
        for (uint32_t c = a.c0; c <= a.c1; ++c) {
          if (dir == 1 ? c == a.c0 : r == src) continue;
          const auto from = before.find(dir == 1 ? std::make_pair(r, a.c0) : std::make_pair(src, c));
          if (from == before.end()) want.erase({r, c});
          else want[{r, c}] = from->second;
        }
      }
      INFO((more_rules ? "two rules" : "one rule") << ", direction " << dir);
      CHECK(rules_of(t) == want);
      for (const auto& r : *t.d.S(sh)->cond_formats) {
        if (r.formula1.find("$B") != std::string::npos) CHECK(r.formula1 == "$B" + std::to_string(r.ranges.front().r0 + 1) + ">5");
      }
      if (!more_rules && dir != 1) {  // every run under the one rule already: it is the range it was
        REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
        CHECK(t.d.S(sh)->cond_formats->front().ranges == std::vector<Rect>{Rect{1, 0, n, 5}});
      }
      REQUIRE(t.d.Undo());
      CHECK(rules_of(t) == before);
    }
  }
  // and a long list in a moment
  yctest::Doc t;
  const uint32_t rows = 60000, sh = t.sheet();
  std::vector<yc::core::Value> v;
  for (uint32_t r = 0; r <= rows; ++r) {
    v.push_back(yc::core::Value::String(r == 0 ? "Side" : shown_row(r) ? "Buy" : "Sell"));
    for (uint32_t c = 1; c < 4; ++c) v.push_back(yc::core::Value::Number(r % 9 + c));
  }
  t.d.SetValues(sh, Rect{0, 0, rows, 3}, v);
  yc::model::CfRule all;
  all.type = yc::model::CfType::Expression;
  all.ranges = {Rect{1, 0, rows, 3}};
  all.formula1 = "$B2>5";
  t.d.SetCondFormats(sh, {all});
  yc::model::DvRule list;
  list.type = yc::model::DvType::List;
  list.formula1 = "1,2,3";
  t.d.SetValidation(sh, Rect{1, 1, rows, 1}, list);
  REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, rows, 3}));
  yc::model::FilterColumn fc;
  fc.kind = 1;
  fc.values = {"Buy"};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  REQUIRE(t.d.FillRightShown(sh, Rect{1, 1, rows, 3}));
  REQUIRE(t.d.FillDownShown(sh, Rect{0, 1, rows, 3}));  // from the header row, which no rule holds
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(3.0));
  CHECK(t.d.S(sh)->GetValue(rows - 1, 3).AsDouble() == 3);  // (the header row's number, in a row the filter shows)
  CHECK(t.d.S(sh)->GetValue(rows - 2, 3).AsDouble() == (rows - 2) % 9 + 3);  // (and a hidden row as it was)
}

TEST_CASE("A copied row pasted over a list gives each row its rules, however many rows and whatever a filter hides") {
  // a paste a row: each made the validation rules go under its row and took them in again, and each asked the
  // conditional formats. A row of a list pasted over its 300,000 rows took 4 s, and over the rows a filter shows of
  // them it never ended (the rules were left a range for every run, which every later row's paste walked)
  using yc::core::Rect;
  using yc::engine::PasteMode;
  const auto shown_row = [](uint32_t r) { return r >= 1 && r % 5 != 0 && r % 5 != 3; };  // (rows by their index: 0 is the header)
  const auto build = [&](yctest::Doc& t, uint32_t n, bool filtered, bool more_rules) {
    const uint32_t sh = t.sheet();
    std::vector<yc::core::Value> v;
    for (uint32_t r = 0; r <= n; ++r) {
      v.push_back(yc::core::Value::String(r == 0 ? "Side" : shown_row(r) ? "Buy" : "Sell"));
      for (uint32_t c = 1; c < 6; ++c) v.push_back(r ? yc::core::Value::Number(r % 9 + c) : yc::core::Value::String(std::string(1, static_cast<char>('a' + c))));
    }
    t.d.SetValues(sh, Rect{0, 0, n, 5}, v);
    t.d.SetInput(sh, 1, 5, "=B2*2");  // F2
    yc::model::CfRule all, part;
    all.type = part.type = yc::model::CfType::Expression;
    all.ranges = {Rect{1, 0, n, 5}};
    all.formula1 = "$B2>5";
    part.ranges = {Rect{1, 2, 30, 3}};  // C2:D31
    part.formula1 = "C2>1";
    t.d.SetCondFormats(sh, more_rules ? std::vector<yc::model::CfRule>{all, part} : std::vector<yc::model::CfRule>{all});
    yc::model::DvRule list, custom;
    list.type = yc::model::DvType::List;
    list.formula1 = "1,2,3";
    custom.type = yc::model::DvType::Custom;
    custom.formula1 = "=$A2<>\"\"";
    t.d.SetValidation(sh, Rect{1, 1, 20, 2}, list);   // B2:C21
    t.d.SetValidation(sh, Rect{1, 4, n, 4}, custom);  // E2:E(n+1)
    if (filtered) {
      REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, n, 5}));
      yc::model::FilterColumn fc;
      fc.kind = 1;
      fc.values = {"Buy"};
      fc.blanks = false;
      t.d.SetFilterColumn(sh, fc);
      REQUIRE(t.d.S(sh)->rows->IsHidden(3));
    }
    t.d.Recalc();
  };
  // which rules hold each cell: conditional formats by their formula, validation by its type
  const auto rules_of = [&](const yctest::Doc& t) {
    std::map<std::pair<uint32_t, uint32_t>, std::set<std::string>> out;
    const auto* s = t.d.S(t.sheet());
    for (const auto& r : *s->cond_formats) {
      const std::string name = r.formula1.find("$B") != std::string::npos ? "all" : "part";
      for (const Rect& x : r.ranges) {
        for (uint32_t rr = x.r0; rr <= x.r1; ++rr) {
          for (uint32_t cc = x.c0; cc <= x.c1; ++cc) out[{rr, cc}].insert(name);
        }
      }
    }
    for (const auto& r : *s->validations) {
      const std::string name = r.type == yc::model::DvType::List ? "list" : "custom";
      for (const Rect& x : r.ranges) {
        for (uint32_t rr = x.r0; rr <= x.r1; ++rr) {
          for (uint32_t cc = x.c0; cc <= x.c1; ++cc) out[{rr, cc}].insert(name);
        }
      }
    }
    return out;
  };
  // 40 rows: a paste a row; 150: the validation rules written after the rows; 700: the rows in blocks
  for (const uint32_t n : {40u, 150u, 700u}) {
    for (const int state : {0, 1, 2, 3, 4, 5, 6, 7}) {
      const bool filtered = (state & 1) != 0, away = (state & 2) != 0, more_rules = (state & 4) != 0;
      for (const PasteMode mode : {PasteMode::All, PasteMode::Values, PasteMode::Formats}) {
        yctest::Doc t;
        build(t, n, filtered, more_rules);
        const uint32_t sh = t.sheet(), where = away ? 8 : 0;  // its own columns, or I:N where no rule is
        const auto before = rules_of(t);
        yc::engine::ClipData clip = t.d.Copy(sh, Rect{1, 0, 1, 5});  // A2:F2, as Ctrl+C takes it
        clip.carry_notes = true;
        t.d.Begin("paste");
        t.d.PasteRepeated(sh, 2, where, n - 1, 1, clip, mode);
        t.d.Commit();
        t.d.Recalc();
        auto want = before;
        for (uint32_t r = 2; r <= n; ++r) {
          if (filtered && !shown_row(r)) continue;
          for (uint32_t c = 0; c < 6; ++c) {
            // All brings the conditional formats and the validation, Formats the conditional formats, Values neither
            std::set<std::string> now;
            const auto under = before.find({r, c + where});
            const auto from = before.find({1, c});
            for (const char* name : {"all", "part", "list", "custom"}) {
              const bool cf = name[0] == 'a' || name[0] == 'p';
              const bool brought = mode == PasteMode::All || (cf && mode == PasteMode::Formats);
              const auto& taken = brought ? from : under;
              if (taken != before.end() && taken->second.count(name)) now.insert(name);
            }
            if (now.empty()) want.erase({r, c + where});
            else want[{r, c + where}] = now;
          }
        }
        INFO(n << " rows, " << (filtered ? "filtered, " : "") << (away ? "pasted beside the list, " : "pasted down the list, ") << (more_rules ? "two rules" : "one rule")
               << ", mode " << static_cast<int>(mode));
        CHECK(rules_of(t) == want);
        // a rule's formulas are written for its first cell
        for (const auto& r : *t.d.S(sh)->cond_formats) {
          const Rect& first = r.ranges.front();
          if (r.formula1.find("$B") != std::string::npos) CHECK(r.formula1 == "$B" + std::to_string(first.r0 + 1) + ">5");
          else CHECK(r.formula1 == yc::core::ColumnName(first.c0) + std::to_string(first.r0 + 1) + ">1");
        }
        for (const auto& r : *t.d.S(sh)->validations) {
          if (r.type == yc::model::DvType::Custom) CHECK(r.formula1 == "=$A" + std::to_string(r.ranges.front().r0 + 1) + "<>\"\"");
        }
        // the cells: the copied row's in the rows the filter shows, the others as they were
        for (const uint32_t r : {2u, 3u, 4u, 5u, 6u, n - 1, n}) {
          const bool pasted = (!filtered || shown_row(r)) && mode != PasteMode::Formats;
          const yc::core::Value& b = t.d.S(sh)->GetValue(r, where + 1);
          if (pasted) CHECK(b.AsDouble() == 2);
          else if (away) CHECK(b.IsEmpty());
          else CHECK(b.AsDouble() == r % 9 + 1);
          if (pasted && mode == PasteMode::All) CHECK(t.d.GetFormulaA1(sh, r, where + 5) == "=" + yc::core::ColumnName(where + 1) + std::to_string(r + 1) + "*2");
        }
        if (n > 64 && !away && !more_rules && mode == PasteMode::All) {
          // down its own list the one rule is the range it was, and the validation rule isn't left a range a run
          REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
          CHECK(t.d.S(sh)->cond_formats->front().ranges == std::vector<Rect>{Rect{1, 0, n, 5}});
          for (const auto& r : *t.d.S(sh)->validations) {
            if (r.type == yc::model::DvType::Custom) CHECK(r.ranges.size() <= 2);
          }
        }
        REQUIRE(t.d.Undo());
        CHECK(rules_of(t) == before);
      }
    }
  }
  // two cells of the row across and down: C2:D2 over C3:F(n+1)
  for (const uint32_t n : {40u, 150u, 700u}) {
    for (const bool filtered : {false, true}) {
      yctest::Doc t;
      build(t, n, filtered, true);
      const uint32_t sh = t.sheet();
      const auto before = rules_of(t);
      yc::engine::ClipData clip = t.d.Copy(sh, Rect{1, 2, 1, 3});
      clip.carry_notes = true;
      t.d.Begin("paste");
      t.d.PasteRepeated(sh, 2, 2, n - 1, 2, clip);
      t.d.Commit();
      auto want = before;
      for (uint32_t r = 2; r <= n; ++r) {
        if (filtered && !shown_row(r)) continue;
        for (uint32_t c = 0; c < 4; ++c) {
          const auto from = before.find({1, 2 + c % 2});
          if (from == before.end()) want.erase({r, 2 + c});
          else want[{r, 2 + c}] = from->second;
        }
      }
      INFO(n << " rows, " << (filtered ? "filtered, " : "") << "two cells across and down");
      CHECK(rules_of(t) == want);
      for (const auto& r : *t.d.S(sh)->cond_formats) {
        const Rect& first = r.ranges.front();
        if (r.formula1.find("$B") != std::string::npos) CHECK(r.formula1 == "$B" + std::to_string(first.r0 + 1) + ">5");
        else CHECK(r.formula1 == yc::core::ColumnName(first.c0) + std::to_string(first.r0 + 1) + ">1");
      }
      CHECK(t.d.S(sh)->GetValue(n - 1, 4).AsDouble() == (!filtered || shown_row(n - 1) ? 1 % 9 + 2 : (n - 1) % 9 + 4));  // E takes C2's
      REQUIRE(t.d.Undo());
      CHECK(rules_of(t) == before);
    }
  }
  // and a long list in a moment
  yctest::Doc t;
  const uint32_t rows = 60000, sh = t.sheet();
  build(t, rows, true, false);
  yc::engine::ClipData clip = t.d.Copy(sh, Rect{1, 0, 1, 5});
  clip.carry_notes = true;
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("paste");
  t.d.PasteRepeated(sh, 2, 0, rows - 1, 1, clip);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(3.0));
  CHECK(t.d.S(sh)->GetValue(rows - 1, 1).AsDouble() == 2);                    // (a row the filter shows)
  CHECK(t.d.S(sh)->GetValue(rows - 2, 1).AsDouble() == (rows - 2) % 9 + 1);  // (and a hidden row as it was)
  REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
  CHECK(t.d.S(sh)->cond_formats->front().ranges == std::vector<Rect>{Rect{1, 0, rows, 5}});
}

TEST_CASE("The fill handle gives each filled cell its source cell's rules, a few cells or a long list") {
  // each filled cell was a paste of its own with its source cell's conditional formats, which asked every rule and
  // wrote its formulas for that cell: two rows of a list with a rule filled down its 300,000 rows took 15 s
  using yc::core::Rect;
  const auto build = [&](yctest::Doc& t, uint32_t n) {
    const uint32_t sh = t.sheet();
    std::vector<yc::core::Value> v;
    for (uint32_t r = 0; r <= n; ++r) {
      v.push_back(yc::core::Value::String(r == 0 ? "Side" : r % 2 ? "Buy" : "Sell"));
      for (uint32_t c = 1; c < 6; ++c) v.push_back(r ? yc::core::Value::Number(r % 9 + c) : yc::core::Value::String(std::string(1, static_cast<char>('a' + c))));
    }
    t.d.SetValues(sh, Rect{0, 0, n, 5}, v);
    yc::model::CfRule all, part;
    all.type = part.type = yc::model::CfType::Expression;
    all.ranges = {Rect{1, 0, n, 5}};
    all.formula1 = "$B2>5";
    part.ranges = {Rect{1, 2, 30, 3}};  // C2:D31
    part.formula1 = "C2>1";
    t.d.SetCondFormats(sh, {all, part});
    yc::model::DvRule list, custom;
    list.type = yc::model::DvType::List;
    list.formula1 = "1,2,3";
    custom.type = yc::model::DvType::Custom;
    custom.formula1 = "=$A2<>\"\"";
    t.d.SetValidation(sh, Rect{1, 1, 20, 2}, list);   // B2:C21
    t.d.SetValidation(sh, Rect{1, 4, n, 4}, custom);  // E2:E(n+1)
    t.d.Recalc();
  };
  const auto rules_of = [&](const yctest::Doc& t) {
    std::map<std::pair<uint32_t, uint32_t>, std::set<std::string>> out;
    const auto* s = t.d.S(t.sheet());
    for (const auto& r : *s->cond_formats) {
      const std::string name = r.formula1.find("$B") != std::string::npos ? "all" : "part";
      for (const Rect& x : r.ranges) {
        for (uint32_t rr = x.r0; rr <= x.r1; ++rr) {
          for (uint32_t cc = x.c0; cc <= x.c1; ++cc) out[{rr, cc}].insert(name);
        }
      }
    }
    for (const auto& r : *s->validations) {
      const std::string name = r.type == yc::model::DvType::List ? "list" : "custom";
      for (const Rect& x : r.ranges) {
        for (uint32_t rr = x.r0; rr <= x.r1; ++rr) {
          for (uint32_t cc = x.c0; cc <= x.c1; ++cc) out[{rr, cc}].insert(name);
        }
      }
    }
    return out;
  };
  struct Fill {
    const char* what;
    Rect src;
    bool down;       // else to the right
    uint32_t reach;  // the last row (column) filled, counted from the list's end: 0 = its last row
  };
  // 40 rows: a paste a cell (up to 256 cells); 150 and 700: the rules once for the fill
  for (const uint32_t n : {40u, 150u, 700u}) {
    const Fill fills[] = {
        {"a row down its list", Rect{1, 0, 1, 5}, true, 0},
        {"two rows down their list", Rect{1, 0, 2, 5}, true, 0},
        {"two rows under different rules", Rect{30, 0, 31, 5}, true, 0},  // (C31:D31 is the last row of the second rule)
        {"two columns to the right", Rect{1, 0, n, 1}, false, 0},
        {"a column out of the list", Rect{1, 5, n, 5}, false, 3},  // F into G:I, where no rule is
    };
    for (const Fill& f : fills) {
      for (const int type : {0, 1, 3, 4}) {  // the default, Copy Cells, Formatting Only, Without Formatting
        yctest::Doc t;
        build(t, n);
        const uint32_t sh = t.sheet();
        const auto before = rules_of(t);
        const std::vector<yc::model::CfRule> rules_before = *t.d.S(sh)->cond_formats;
        const Rect dest = f.down ? Rect{f.src.r0, f.src.c0, n, f.src.c1} : Rect{f.src.r0, f.src.c0, f.src.r1, f.reach ? f.src.c1 + f.reach : 5};
        t.d.Begin("fill");
        t.d.AutoFill(sh, f.src, dest, type);
        t.d.Commit();
        t.d.Recalc();
        auto want = before;
        for (uint32_t r = dest.r0; r <= dest.r1; ++r) {
          for (uint32_t c = dest.c0; c <= dest.c1; ++c) {
            if (f.src.Contains(r, c)) continue;
            const uint32_t sr = f.down ? f.src.r0 + (r - f.src.r0) % f.src.Rows() : r;
            const uint32_t sc = f.down ? c : f.src.c0 + (c - f.src.c0) % f.src.Cols();
            // Formatting Only brings the conditional formats, Without Formatting the validation, the others both
            std::set<std::string> now;
            const auto under = before.find({r, c}), from = before.find({sr, sc});
            for (const char* name : {"all", "part", "list", "custom"}) {
              const bool cf = name[0] == 'a' || name[0] == 'p';
              const auto& taken = (cf ? type != 4 : type != 3) ? from : under;
              if (taken != before.end() && taken->second.count(name)) now.insert(name);
            }
            if (now.empty()) want.erase({r, c});
            else want[{r, c}] = now;
          }
        }
        INFO(n << " rows, " << f.what << ", type " << type);
        CHECK(rules_of(t) == want);
        for (const auto& r : *t.d.S(sh)->cond_formats) {
          const Rect& first = r.ranges.front();
          if (r.formula1.find("$B") != std::string::npos) CHECK(r.formula1 == "$B" + std::to_string(first.r0 + 1) + ">5");
          else CHECK(r.formula1 == yc::core::ColumnName(first.c0) + std::to_string(first.r0 + 1) + ">1");
        }
        // down its own list every lane is under its source's rules already: they are the ranges they were
        if (f.src.r0 == 1 && f.down && f.src.Rows() == 1 && n > 64 && type != 4) {
          // (the first rule; the second one's C2:D31 takes the rows under it)
          CHECK(t.d.S(sh)->cond_formats->front().ranges == rules_before.front().ranges);
        }
        REQUIRE(t.d.Undo());
        CHECK(rules_of(t) == before);
        CHECK(*t.d.S(sh)->cond_formats == rules_before);
      }
    }
  }
  // and a long list in a moment
  yctest::Doc t;
  const uint32_t rows = 100000, sh = t.sheet();
  build(t, rows);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  t.d.AutoFill(sh, Rect{1, 0, 2, 5}, Rect{1, 0, rows, 5}, 0);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(3.0, 25));
  CHECK(std::string(t.d.S(sh)->GetValue(rows, 0).str()) == (rows % 2 ? "Buy" : "Sell"));
}

TEST_CASE("Merge Across over many rows takes the rules off its cells at once") {
  // a clear a row cut the rules' ranges around each row and walked what the rows before had left: 30,000 rows of a
  // list with a conditional format and a validation rule took 21 s, 300,000 never ended
  using yc::core::Rect;
  for (const uint32_t n : {8u, 300u, 30000u}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    std::vector<yc::core::Value> v;
    for (uint32_t r = 0; r < n; ++r) {
      for (uint32_t c = 0; c < 3; ++c) v.push_back(yc::core::Value::Number(r % 9 + c));
    }
    t.d.SetValues(sh, Rect{1, 0, n, 2}, v);
    yc::model::CfRule all;
    all.type = yc::model::CfType::Expression;
    all.ranges = {Rect{1, 0, n, 2}};
    all.formula1 = "$A2>5";
    t.d.SetCondFormats(sh, {all});
    yc::model::DvRule list;
    list.type = yc::model::DvType::List;
    list.formula1 = "1,2,3";
    t.d.SetValidation(sh, Rect{1, 0, n, 1}, list);  // A2:B(n+1)
    const auto t0 = std::chrono::steady_clock::now();
    t.d.Begin("merge");
    REQUIRE(t.d.Merge(sh, Rect{2, 0, n - 1, 2}, /*across=*/true));  // rows 3 to n
    t.d.Commit();
    INFO(n << " rows");
    CHECK(Seconds(t0) < Limit(3.0));
    CHECK(t.d.S(sh)->merges->size() == n - 2);
    // the first cell of each row keeps its rules, the others lose theirs; the rows around are as they were
    uint64_t cf = 0, dv = 0;
    for (const auto& r : *t.d.S(sh)->cond_formats) {
      for (const Rect& x : r.ranges) cf += x.Count();
      CHECK(r.formula1 == "$A" + std::to_string(r.ranges.front().r0 + 1) + ">5");
    }
    for (const auto& r : *t.d.S(sh)->validations) {
      for (const Rect& x : r.ranges) dv += x.Count();
    }
    CHECK(cf == 3 + 3 + (n - 2));  // A2:C2, the last row, and A3:A(n)
    CHECK(dv == 2 + 2 + (n - 2));
    REQUIRE(t.d.Undo());
    REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
    CHECK(t.d.S(sh)->cond_formats->front().ranges == all.ranges);
  }
}

TEST_CASE("A copy of the rows a filter shows brings each row's rules, taken once for all its runs") {
  // each run's copy asked every rule for its ranges: the rows a filter shows of a list whose rules had been left a
  // range a run (their cells cleared, or given a rule of their own, on the rows shown) were never copied
  using yc::core::Rect;
  const auto shown_row = [](uint32_t r) { return r >= 1 && r % 5 != 0 && r % 5 != 3; };  // (rows by their index: 0 is the header)
  const auto runs_of = [&](uint32_t n) {
    std::vector<Rect> runs;
    for (uint32_t r = 1; r <= n; ++r) {
      if (!shown_row(r)) continue;
      if (!runs.empty() && runs.back().r1 + 1 == r) runs.back().r1 = r;
      else runs.push_back(Rect{r, 0, r, 5});
    }
    return runs;
  };
  const auto names_at = [](const yc::model::Sheet& s, uint32_t r, uint32_t c) {
    std::set<std::string> out;
    for (const auto& x : *s.cond_formats) {
      if (std::any_of(x.ranges.begin(), x.ranges.end(), [&](const Rect& a) { return a.Contains(r, c); })) out.insert(x.formula1.find("$B") != std::string::npos ? "all" : "part");
    }
    for (const auto& x : *s.validations) {
      if (std::any_of(x.ranges.begin(), x.ranges.end(), [&](const Rect& a) { return a.Contains(r, c); })) out.insert(x.type == yc::model::DvType::List ? "list" : "custom");
    }
    return out;
  };
  for (const uint32_t n : {30u, 300u}) {  // a copy a run (up to 16 runs), and the rules once for all
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    std::vector<yc::core::Value> v;
    for (uint32_t r = 0; r <= n; ++r) {
      for (uint32_t c = 0; c < 6; ++c) v.push_back(yc::core::Value::Number(r * 10 + c));
    }
    t.d.SetValues(sh, Rect{0, 0, n, 5}, v);
    yc::model::CfRule all, part;
    all.type = part.type = yc::model::CfType::Expression;
    all.ranges = {Rect{1, 0, n, 5}};
    all.formula1 = "$B2>5";
    part.ranges = {Rect{1, 2, 25, 3}, Rect{28, 2, n, 2}};  // C2:D26 and C29:C(n+1)
    part.formula1 = "C2>1";
    t.d.SetCondFormats(sh, {all, part});
    yc::model::DvRule list, custom;
    list.type = yc::model::DvType::List;
    list.formula1 = "1,2,3";
    custom.type = yc::model::DvType::Custom;
    custom.formula1 = "=$A2<>\"\"";
    t.d.SetValidation(sh, Rect{1, 1, 20, 2}, list);
    t.d.SetValidation(sh, Rect{1, 4, n, 4}, custom);
    const std::vector<Rect> runs = runs_of(n);
    yc::engine::ClipData clip = t.d.CopyRuns(sh, runs);
    clip.carry_notes = true;
    const uint32_t other = t.d.AddSheet("Other");
    t.d.Begin("paste");
    t.d.Paste(other, 0, 0, clip);
    t.d.Commit();
    INFO(n << " rows, " << runs.size() << " runs");
    uint32_t k = 0;  // the row of the copy
    for (const Rect& run : runs) {
      for (uint32_t r = run.r0; r <= run.r1; ++r, ++k) {
        for (uint32_t c = 0; c < 6; ++c) {
          if (names_at(*t.d.S(other), k, c) != names_at(*t.d.S(sh), r, c)) FAIL("row " << r << " column " << c << " pasted in row " << k);
        }
        CHECK(t.d.S(other)->GetValue(k, 1).AsDouble() == r * 10 + 1);
      }
    }
    CHECK(names_at(*t.d.S(other), k, 0).empty());  // (nothing under the copy)
    // each rule's formulas are written for its first cell there
    for (const auto& x : *t.d.S(other)->cond_formats) {
      const Rect& first = x.ranges.front();
      if (x.formula1.find("$B") != std::string::npos) CHECK(x.formula1 == "$B" + std::to_string(first.r0 + 1) + ">5");
      else CHECK(x.formula1 == yc::core::ColumnName(first.c0) + std::to_string(first.r0 + 1) + ">1");
    }
  }
  // a long list whose rule holds a range for every run the filter hides: its shown rows are copied in a moment
  yctest::Doc t;
  const uint32_t rows = 100000, sh = t.sheet();
  std::vector<yc::core::Value> v;
  for (uint32_t r = 0; r <= rows; ++r) {
    for (uint32_t c = 0; c < 3; ++c) v.push_back(yc::core::Value::Number(r % 9 + c));
  }
  t.d.SetValues(sh, Rect{0, 0, rows, 2}, v);
  yc::model::CfRule all;
  all.type = yc::model::CfType::Expression;
  all.ranges = {Rect{1, 0, rows, 2}};
  all.formula1 = "$B2>5";
  t.d.SetCondFormats(sh, {all});
  std::vector<Rect> runs = runs_of(rows);
  for (Rect& run : runs) run.c1 = 2;
  yc::model::DvRule whole;
  whole.type = yc::model::DvType::WholeNumber;
  whole.formula1 = "0";
  whole.formula2 = "100";
  t.d.Begin("rules");
  t.d.ClearCondFormats(sh, runs);          // the rule stays on the rows between the runs
  t.d.SetValidationAreas(sh, runs, whole);  // and a rule of the runs' own
  t.d.Commit();
  REQUIRE(t.d.S(sh)->cond_formats->size() == 1);
  CHECK(t.d.S(sh)->cond_formats->front().ranges.size() > 30000);
  REQUIRE(t.d.S(sh)->validations->size() == 1);
  CHECK(t.d.S(sh)->validations->front().ranges.size() == runs.size());
  const auto t0 = std::chrono::steady_clock::now();
  const yc::engine::ClipData clip = t.d.CopyRuns(sh, runs);
  CHECK(Seconds(t0) < Limit(3.0));
  CHECK(clip.rules.empty());
  REQUIRE(clip.validations.size() == 1);
  CHECK(clip.validations.front().rule.ranges == std::vector<Rect>{Rect{0, 0, clip.rows - 1, 2}});
}

TEST_CASE("The set of waiting cells holds what a hash set of them holds") {
  // PendingSet: a bit a cell in the tiles that hold some, with the tiles and the columns that hold one known
  using yc::engine::PendingSet;
  uint64_t seed = 9;
  const auto next = [&](uint32_t n) {
    seed = seed * 6364136223846793005ull + 1442695040888963407ull;
    return static_cast<uint32_t>((seed >> 33) % n);
  };
  const auto key = [](uint32_t sheet, uint32_t r, uint32_t c) { return yc::core::CellKey(sheet, r, c); };
  PendingSet set;
  std::set<uint64_t> ref;
  const auto same = [&] {
    REQUIRE(set.size() == ref.size());
    REQUIRE(set.empty() == ref.empty());
    std::vector<uint64_t> got(set.begin(), set.end());
    REQUIRE(std::set<uint64_t>(got.begin(), got.end()).size() == got.size());  // each once
    std::sort(got.begin(), got.end());
    REQUIRE(got == std::vector<uint64_t>(ref.begin(), ref.end()));
    std::set<uint64_t> tiles, cols;
    for (const uint64_t k : ref) {
      tiles.insert(((k >> 48) << 48) | ((((k >> 16) & 0xFFFFFFFFu) / 256) << 16) | ((k & 0xFFFF) / 16));
      cols.insert(((k >> 48) << 32) | (k & 0xFFFF));
    }
    REQUIRE(set.tile_count() == tiles.size());
    size_t live = 0;
    for (const PendingSet::Tile& t : set.tiles()) {
      if (t.count == 0) continue;
      ++live;
      REQUIRE(tiles.count(t.key) == 1);
      REQUIRE(set.HasTile(t.key));
    }
    REQUIRE(live == tiles.size());
    for (uint32_t sheet = 1; sheet <= 2; ++sheet) {
      for (uint32_t c = 0; c < 40; ++c) REQUIRE(set.HasCol(sheet, c) == (cols.count((uint64_t{sheet} << 32) | c) == 1));
    }
  };
  same();
  for (int round = 0; round < 60; ++round) {
    // a list's columns marked down their rows, cells here and there, and what a calculation takes back, in runs
    const uint32_t sheet = 1 + next(2), c0 = next(36), r0 = next(3000);
    const uint32_t rows = 1 + next(700), cols = 1 + next(3);
    for (uint32_t r = r0; r < r0 + rows; ++r) {
      for (uint32_t c = c0; c < c0 + cols; ++c) {
        const uint64_t k = key(sheet, r, c);
        CHECK(set.insert(k) == ref.insert(k).second);
      }
    }
    for (int i = 0; i < 50; ++i) {
      const uint64_t k = key(1 + next(2), next(4000), next(40));
      CHECK(set.insert(k) == ref.insert(k).second);
      CHECK(set.count(k) == 1);
    }
    for (int i = 0; i < 300; ++i) {
      const uint64_t k = key(1 + next(2), next(4000), next(40));
      CHECK(set.count(k) == ref.count(k));
      CHECK(set.erase(k) == (ref.erase(k) == 1));
      CHECK(set.count(k) == 0);
    }
    if (round % 4 == 1) {  // a run of rows taken back, as their formulas are calculated
      const uint32_t e0 = next(3000), en = next(1500);
      for (uint32_t r = e0; r < e0 + en; ++r) {
        for (uint32_t c = 0; c < 40; ++c) {
          const uint64_t k = key(sheet, r, c);
          CHECK(set.erase(k) == (ref.erase(k) == 1));
        }
      }
    }
    if (round % 9 == 8) {  // every cell calculated: the set is empty and starts again
      const std::vector<uint64_t> all(ref.begin(), ref.end());
      for (const uint64_t k : all) CHECK(set.erase(k));
      ref.clear();
      CHECK(set.empty());
      CHECK(set.begin() == set.end());
      CHECK(set.tile_count() == 0);
    }
    if (round % 13 == 12) {
      set.clear();
      ref.clear();
    }
    same();
  }
  // the last rows and columns of a sheet, and a sheet's id at its largest
  for (const uint64_t k : {key(65535, yc::core::kMaxRows - 1, yc::core::kMaxCols - 1), key(1, 0, 0), key(1, 255, 15), key(1, 256, 16)}) {
    CHECK(set.insert(k) == ref.insert(k).second);
    CHECK(set.count(k) == 1);
  }
  same();
}

TEST_CASE("Rows of many runs hidden or shown at once are the rows a run at a time hides, in a moment") {
  // HideLineRuns hid each run through HideRows, a row or two at a time, each moving the entries after it: the 120,000
  // runs a filter shows of a 300,000-row list took 3 s
  using yc::core::Rect;
  const auto state = [](const yctest::Doc& t, uint32_t n, bool used = true) {
    std::string out;
    const auto* s = t.d.S(t.sheet());
    for (uint32_t r = 0; r < n; ++r) out += std::to_string(s->rows->Size(r)) + (s->rows->IsHidden(r) ? "h" : "") + (s->rows->IsCollapsed(r) ? "c" : "") + ",";
    return used ? out + "|" + std::to_string(s->used.r1) : out;  // (the used range only grows: Undo leaves it)
  };
  uint64_t seed = 77;
  const auto next = [&](uint32_t n) {
    seed = seed * 6364136223846793005ull + 1442695040888963407ull;
    return static_cast<uint32_t>((seed >> 33) % n);
  };
  for (int round = 0; round < 40; ++round) {
    const uint32_t n = 400;
    std::vector<std::pair<int64_t, bool>> lines;  // runs in any order, some hidden and some shown, some twice
    for (uint32_t k = 20 + next(120); k > 0; --k) {
      const uint32_t a = next(n - 4), len = 1 + next(3);
      const bool hide = next(4) != 0;
      for (uint32_t i = 0; i < len; ++i) lines.emplace_back(a + i, hide);
    }
    const auto make = [&](yctest::Doc& t) {
      const uint32_t sh = t.sheet();
      for (uint32_t r = 0; r < 60; r += 7) t.d.SetRowHeight(sh, r, r + 1, 30 + static_cast<int32_t>(r));
      t.d.HideRows(sh, 100, 130, true);
      if (round % 3 == 0) {  // an outline whose groups the hidden rows close
        t.d.GroupOutline(sh, true, 200, 240, true);
        t.d.GroupOutline(sh, true, 210, 220, true);
      }
      t.d.SetValue(sh, 5, 0, yc::core::Value::Number(1), yc::engine::kSrcPython);
    };
    yctest::Doc one, all;
    make(one);
    make(all);
    one.d.Begin("hide");
    for (size_t k = 0; k < lines.size();) {  // a run at a time, as HideLineRuns went
      size_t e = k;
      while (e + 1 < lines.size() && lines[e + 1].first == lines[e].first + 1 && lines[e + 1].second == lines[k].second) ++e;
      one.d.HideRows(one.sheet(), static_cast<uint32_t>(lines[k].first), static_cast<uint32_t>(lines[e].first), lines[k].second);
      k = e + 1;
    }
    one.d.Commit();
    const std::string before = state(all, n, false);
    all.d.Begin("hide");
    all.d.HideLineRuns(all.sheet(), true, lines);
    all.d.Commit();
    INFO("round " << round);
    CHECK(state(all, n) == state(one, n));
    REQUIRE(all.d.Undo());
    CHECK(state(all, n, false) == before);
  }
  // the rows a filter shows of a long list
  yctest::Doc t;
  const uint32_t rows = 300000, sh = t.sheet();
  t.d.SetValue(sh, rows, 0, yc::core::Value::Number(1), yc::engine::kSrcPython);
  std::vector<std::pair<int64_t, bool>> lines;
  for (uint32_t r = 1; r <= rows; ++r) {
    if (r % 5 != 0 && r % 5 != 3) lines.emplace_back(r, true);
  }
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("hide");
  t.d.HideLineRuns(sh, true, lines);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(1.5));
  CHECK(t.d.S(sh)->rows->IsHidden(1));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(3));
  CHECK(t.d.S(sh)->rows->IsHidden(rows - 1));
}

TEST_CASE("Paste: a merged cell pasted over 100,000 cells is done in a moment") {
  // each tile's paste removed the merged areas under it by walking every merged area, and added its own: the list
  // grew a tile at a time (the same shape as the rules' ranges)
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.d.Merge(sh, Rect{0, 0, 1, 0}));  // A1:A2
  const yc::engine::ClipData clip = t.d.Copy(sh, Rect{0, 0, 1, 0});
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("paste");
  t.d.PasteRepeated(sh, 0, 1, 50000, 1, clip);  // B1:B100000
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(3.0));
  CHECK(t.d.S(sh)->merges->size() == 50001);
}

TEST_CASE("50,000 formulas reading a whole column are calculated in a moment, beside it and after an edit in it") {
  // doc_fuzz --wide seed 23400083 (a calculated column of =COUNT(A:A) in a table as tall as the sheet): each formula
  // asked whether A:A was changed by walking the column's tiles (propagation), and whether it waited for a cell of
  // A:A by looking up each cell of tiles the formulas beside it kept pending: a step that never ended
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("A7", "2");
  REQUIRE(t.Set("D1", "=COUNT(A:A)"));
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  t.d.FillDown(sh, Rect{0, 3, 49999, 3});
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t0) < Limit(8.0));  // 0.8 s released; before the fix a minute
  CHECK(t.d.GetValue(sh, 49999, 3).AsDouble() == 2);
  const auto t1 = std::chrono::steady_clock::now();
  t.Set("A9", "3");
  t.d.Recalc();
  CHECK(Seconds(t1) < Limit(8.0));
  CHECK(t.d.GetValue(sh, 23456, 3).AsDouble() == 3);
}

TEST_CASE("Fill: Ctrl+D down a whole column from merged cells repeats them in a moment") {
  // doc_fuzz --wide seed 24120027: a line with merged cells was pasted a line at a time, each paste walking every
  // merged area for those under it while adding one (a million squared steps: a step that never ended)
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "7");
  REQUIRE(t.d.Merge(sh, Rect{0, 0, 0, 1}));  // A1:B1
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  t.d.FillDown(sh, Rect{0, 0, 1048575, 1});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.d.S(sh)->merges->size() == 1048576);
  CHECK(t.d.GetValue(sh, 700000, 0).AsDouble() == 7);
  const yc::core::Rect* m = t.d.S(sh)->MergeAt(700000, 1);
  REQUIRE(m);
  CHECK(*m == Rect{700000, 0, 700000, 1});
  REQUIRE(t.d.Undo());
  CHECK(t.d.S(sh)->merges->size() == 1);
  CHECK(t.d.GetValue(sh, 700000, 0).IsEmpty());
}

TEST_CASE("Fill: the fill handle down a whole column from merged cells repeats them in a moment") {
  // as Ctrl+D (doc_fuzz --wide seed 24120027): each merged area of the sheet was compared with every one the fill made
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "7");
  REQUIRE(t.d.Merge(sh, Rect{0, 0, 0, 1}));  // A1:B1
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  t.d.AutoFill(sh, Rect{0, 0, 0, 1}, Rect{0, 0, 299999, 1});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.d.S(sh)->merges->size() == 300000);
  const yc::core::Rect* m = t.d.S(sh)->MergeAt(200000, 1);
  REQUIRE(m);
  CHECK(*m == Rect{200000, 0, 200000, 1});
}

TEST_CASE("Undo steps share the set of #SPILL! anchors while it stays the same") {
  // doc_fuzz --wide --more seed 26000048: every undo entry kept its own copy of the blocked anchors (a whole sheet of
  // =SEQUENCE(3) filled down blocks a million of them: 64 MB a step, over 6 GB on the undo list)
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "=SEQUENCE(3)"));
  t.d.Begin("fill");
  t.d.FillDown(sh, Rect{0, 0, 199999, 0});  // each spill runs into the next anchor: 199,999 #SPILL!
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(t.d.spill_blocked().size() > 190000);
  auto private_mb = [] {
    PROCESS_MEMORY_COUNTERS_EX pmc{};
    GetProcessMemoryInfo(GetCurrentProcess(), reinterpret_cast<PROCESS_MEMORY_COUNTERS*>(&pmc), sizeof(pmc));
    return static_cast<double>(pmc.PrivateUsage) / (1024.0 * 1024.0);
  };
  const double before = private_mb();
  for (int i = 0; i < 60; ++i) {
    t.d.Begin("edit");
    t.d.SetInput(sh, 0, 5, std::to_string(i));  // F1, away from the anchors
    t.d.Commit();
    t.d.Recalc();
  }
  CHECK(private_mb() - before < 200);  // a copy a step was ~13 MB: 60 steps over 700 MB
  REQUIRE(t.d.Undo());
  CHECK(t.d.spill_blocked().size() > 190000);
}

TEST_CASE("Flash Fill's live preview beside a region of many rows reads the rows around the entry only") {
  // chaos seed 6821: the preview asked as a person types made text of every cell of the region (each keystroke),
  // the engine took a minute and the typing behind it waited
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  // a region 1,500 rows by 1,500 columns (the entry in B, the data in A and C onward)
  std::vector<yc::core::Value> col;
  for (int i = 0; i < 1500; ++i) col.push_back(yc::core::Value::String("Ann Lee " + std::to_string(i)));
  t.d.SetValues(sh, Rect{0, 0, 1499, 0}, col);
  std::vector<yc::core::Value> block(static_cast<size_t>(1500) * 1500, yc::core::Value::Number(7));
  t.d.SetValues(sh, Rect{0, 2, 1499, 1501}, block);
  t.Set("B1", "Ann");
  std::vector<std::pair<uint32_t, std::string>> got;
  std::string err;
  const auto t0 = std::chrono::steady_clock::now();
  CHECK(t.d.FlashFill(sh, 1, 1, &err, &got, true) > 0);
  CHECK(Seconds(t0) < Limit(0.4));  // 0.1 s; every cell made text was 0.85 s released, a minute on the debug build in chaos
  REQUIRE(!got.empty());
  CHECK(got.front().second == "Ann");
}

TEST_CASE("Trace Dependents of a cell an array formula over millions of cells reads gives the array as one range") {
  // the array's cells were listed one by one (a set entry and a cell each), then joined back into rectangles
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "3");
  std::string err;
  REQUIRE(t.d.SetArrayFormula(sh, Rect{0, 2, 999, 4001}, "$A$1*2", &err));  // C1:FXZ1000, 4,000,000 cells
  const auto t0 = std::chrono::steady_clock::now();
  const auto all = t.d.Dependents(sh, Rect::Cell(0, 0), false);
  const double took = Seconds(t0);
  uint64_t n = 0;
  for (const Rect& x : all) n += x.Count();
  CHECK(n == 4'000'000);
  CHECK(took < Limit(0.2));
}

TEST_CASE("Rows 1 to 1,048,576 of a formula are whole columns: inserted and deleted rows leave them") {
  // Excel 16, measured 2026-12-02
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("H8", "=SUM(A$1:A1048576)");
  t.Set("I8", "=SUM(B1:C1048576)");
  t.d.InsertRows(sh, 2, 1);
  CHECK(t.F("H9") == "=SUM(A$1:A1048576)");
  CHECK(t.F("I9") == "=SUM(B1:C1048576)");
  t.d.DeleteRows(sh, 2, 1);
  CHECK(t.F("H8") == "=SUM(A$1:A1048576)");
}

TEST_CASE("Showing and hiding the levels of a group of all 1,048,576 rows is fast") {
  // Outline.ShowLevels over the whole sheet's rows grouped hid and showed them a row at a time: 3 s and 8 s
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.GroupOutline(sh, true, 0, 1048575, true);
  t.d.GroupOutline(sh, true, 10, 20, true);
  auto t0 = std::chrono::steady_clock::now();
  t.d.ShowOutlineLevel(sh, true, 1);
  CHECK(Seconds(t0) < Limit(1.0));
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(0));
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(1048575));
  t0 = std::chrono::steady_clock::now();
  t.d.ShowOutlineLevel(sh, true, 2);
  CHECK(Seconds(t0) < Limit(1.0));
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(0));
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(15));  // the inner group, level 2, stays hidden
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(21));
  t.d.ShowOutlineLevel(sh, true, 1);
  t0 = std::chrono::steady_clock::now();
  t.d.SetGroupCollapsed(sh, true, 0, 1, false);  // expand the outer group: the inner one, closed by the level 2
  CHECK(Seconds(t0) < Limit(1.0));                 // button, stays closed (Excel 16, measured 2026-12-02)
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(1048575));
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(15));
  t.d.ShowOutlineLevel(sh, true, 2);  // the level 2 button closes the inner group: it stays closed
  t.d.SetGroupCollapsed(sh, true, 0, 1, true);
  t0 = std::chrono::steady_clock::now();
  t.d.SetGroupCollapsed(sh, true, 0, 1, false);
  CHECK(Seconds(t0) < Limit(1.0));
  CHECK_FALSE(t.d.wb().sheets[0]->rows->IsHidden(1048575));
  CHECK(t.d.wb().sheets[0]->rows->IsHidden(15));
}

TEST_CASE("A series down a table's column grows the table once, and a whole column's series is fast") {
  // Excel 16 (measured 2026-11-20): Range("B2:B20").DataSeries grows the table A1:D6 to A1:D20 and its calculated
  // column with it. A cell at a time, each cell below the table grew it by a row (its calculated column copied, its
  // headers synced), and Python's DataSeries over B2:XFD1048576 didn't answer in two minutes
  using yc::core::Rect;
  for (const bool whole : {false, true}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "Name");
    t.Set("B1", "Qty");
    t.Set("C1", "Price");
    t.Set("D1", "Total");
    for (int i = 2; i <= 6; ++i) {
      t.Set(("A" + std::to_string(i)).c_str(), "x" + std::to_string(i));
      t.Set(("B" + std::to_string(i)).c_str(), std::to_string(i * 10));
      t.Set(("C" + std::to_string(i)).c_str(), std::to_string(i));
      t.Set(("D" + std::to_string(i)).c_str(), "=B" + std::to_string(i) + "*C" + std::to_string(i));
    }
    REQUIRE(t.d.AddTable(sh, Rect{0, 0, 5, 3}, true, "") != 0);
    const uint32_t last = whole ? 1048575 : 19;
    const auto t0 = std::chrono::steady_clock::now();
    t.d.FillSeries(sh, Rect{1, 1, last, 1}, true, 0, 0, 1.0, false, 0.0);
    CHECK(Seconds(t0) < Limit(5.0));
    const auto& tables = *t.d.wb().sheets[0]->tables;
    REQUIRE(tables.size() == 1);
    CHECK(tables[0].range == Rect{0, 0, last, 3});
    CHECK(t.d.GetValue(sh, last, 1).AsDouble() == 20 + (last - 1));
    if (!whole) {
      CHECK(t.N("B20") == 38);
      CHECK(t.d.GetFormulaA1(sh, 19, 3) == "=B20*C20");
    }
  }
}

TEST_CASE("A data table past 20,000,000 cells is refused with a message") {
  // Range("B2:XFD1048576").Table(...) asked for 17 billion results at once and answered "bad allocation"
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("B2", "=A1*2");
  const yc::core::CellPos in{0, 0};
  std::string err;
  const auto t0 = std::chrono::steady_clock::now();
  CHECK_FALSE(t.d.AddDataTable(sh, Rect{1, 1, 1048575, yc::core::kMaxCols - 1}, nullptr, &in, &err));
  CHECK(err.find("too large") != std::string::npos);
  CHECK(Seconds(t0) < Limit(0.5));
  CHECK(t.d.wb().sheets[0]->data_tables->empty());
}

TEST_CASE("a change at the top of a chain of a million formulas marks them pending in a moment") {
  // basics seq430649: =G3 filled down a million rows read each other in a chain, and Ctrl+' over G3 took 7.5 s, nearly
  // all of it finding what to calculate: a round per cell, each scanning its tile's entries (Propagate)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("G1", "1");
  t.Set("G2", "=G1+1");
  t.d.FillDown(sh, yc::core::Rect{1, 6, 1048575, 6});
  t.d.Recalc();
  REQUIRE(t.N("G1048576") == 1048576);
  const auto t0 = std::chrono::steady_clock::now();
  t.Set("G1", "2");
  t.d.Recalc();
  CHECK(t.N("G1048576") == 1048577);
  CHECK(Seconds(t0) < Limit(5.0));  // 1.5 s here; 7.5 s and more before
}

TEST_CASE("a million formulas that each read their own cell are found circular in a moment") {
  // basics seq444742: =G1+1 in G1 filled down the column took 15 s, a thrown exception for each formula's read of
  // itself (EvaluatePendingSerial). What each shows doesn't change: the value it was filled with, and the cycle is
  // reported
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("G1", "=G1+1");
  t.d.Recalc();
  REQUIRE(t.N("G1") == 0);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.FillDown(sh, yc::core::Rect{0, 6, 1048575, 6});
  t.d.Recalc();
  CHECK(t.d.last_stats().self_reads >= 1048575);  // each found without an exception (a time limit can't tell 2.6 s from 5.5)
  CHECK(Seconds(t0) < Limit(10.0));
  CHECK(t.F("G1048576") == "=G1048576+1");
  CHECK(t.N("G1048576") == 0);
  CHECK(!t.d.circular_cells.empty());
}

TEST_CASE("Changed cells are found across a row's whole width without walking every column band") {
  // basics seq535050: AutoSum over B5:XFD1048576 wrote a million row totals reading B:XFC each, and finding which
  // of them a change reached walked 1,024 column bands per formula (18 s); a wide rectangle walks its row bands
  yc::engine::ChangedCells ch;
  ch.Add(0, 5, 5000);
  ch.Add(0, 70000, 3);
  ch.Finish();
  CHECK(ch.AnyIn(0, yc::core::Rect{5, 1, 5, 16382}));
  CHECK_FALSE(ch.AnyIn(0, yc::core::Rect{6, 1, 6, 16382}));
  CHECK_FALSE(ch.AnyIn(0, yc::core::Rect{5, 5001, 5, 16382}));
  CHECK(ch.AnyIn(0, yc::core::Rect{0, 4990, 300, 5010}));
  CHECK(ch.AnyIn(0, yc::core::Rect{69000, 0, 71000, 16383}));
  CHECK_FALSE(ch.AnyIn(1, yc::core::Rect{5, 1, 5, 16382}));
  // a change in every column band (row 0) and a million one-row rectangles across the sheet below it: each walked the
  // 1,024 column bands (seconds); along its row band it is one lookup
  yc::engine::ChangedCells wide;
  for (uint32_t c = 0; c < 16384; c += 16) wide.Add(0, 0, c);
  wide.Finish();
  const auto t0 = std::chrono::steady_clock::now();
  uint32_t hits = 0;
  for (uint32_t r = 256; r < 256 + 1000000; ++r) hits += wide.AnyIn(0, yc::core::Rect{r, 1, r, 16382}) ? 1 : 0;
  CHECK(hits == 0);
  CHECK(Seconds(t0) < Limit(0.5));
  CHECK(wide.AnyIn(0, yc::core::Rect{0, 1, 0, 16382}));
}

TEST_CASE("Fill: Ctrl+D under a merged block down to the sheet's end repeats it in a moment") {
  // basics seq547522: B9:C10 merged, Ctrl+Shift+Down, Ctrl+D (FillKeysOverMerges): half a million pastes of the block,
  // each walking every merged area for those under its tile while the list grew by one a tile (it froze; Excel 16
  // took over seven minutes, measured). PasteRepeated takes the merged areas under all its tiles out once.
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B9", "7");
  REQUIRE(t.d.Merge(sh, Rect{8, 1, 9, 2}));  // B9:C10
  const uint32_t last = t.d.S(sh)->row_limit - 1;
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("fill");
  REQUIRE(t.d.FillKeysOverMerges(sh, Rect{8, 1, last, 2}, 0));
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(10.0));
  CHECK(t.d.S(sh)->merges->size() == (last - 8 + 1) / 2);
  CHECK(t.d.GetValue(sh, 10, 1).AsDouble() == 7);           // B11
  CHECK(t.d.GetValue(sh, last - 1, 1).AsDouble() == 7);     // the last block, B1048575:C1048576
  CHECK(t.d.GetValue(sh, 11, 1).IsEmpty());                 // B12, the block's second row
  REQUIRE(t.d.Undo());
  CHECK(t.d.S(sh)->merges->size() == 1);
  CHECK(t.d.GetValue(sh, 10, 1).IsEmpty());
}

TEST_CASE("RowLimit set back after the sheet grew and was cleared") {
  // data_diff's reset: an insertion over the last row grew the sheet to 2,097,152 rows; cleared, RowLimit = 1048576 kept
  // 1,048,577 rows (the `used` bound only grows), and End(xlDown) in the next cases went past Excel's last row
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.SetInput(sh, 1048575, 0, "1");
  t.d.InsertRows(sh, 1048575, 1);
  REQUIRE(t.d.S(sh)->row_limit == 2097152u);
  t.d.ClearAll(sh, yc::core::Rect{0, 0, t.d.S(sh)->row_limit - 1, yc::core::kMaxCols - 1});
  t.d.SetRowLimit(sh, 1048576);
  CHECK(t.d.S(sh)->row_limit == 1048576u);
  t.d.SetInput(sh, 9, 0, "5");
  t.d.SetRowLimit(sh, 5);  // never below what the sheet holds
  CHECK(t.d.S(sh)->row_limit == 10u);
}

TEST_CASE("A circular reference with a million readers is not calculated again by rows and columns of another sheet") {
  // macro case 4324: A1 =$A$1 read by every cell of A:B made each row or column inserted anywhere take 9 s
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "=$A$1"));
  REQUIRE(t.Set("A2", "=$A$1+1"));
  t.d.FillDown(sh, yc::core::Rect{1, 0, 1000000, 0});
  t.d.Recalc();
  REQUIRE_FALSE(t.d.circular_cells.empty());
  CHECK(t.N("A500000") == 0);
  const uint32_t other = t.d.AddSheet("Other");
  REQUIRE(t.Set("A1", "5", other));
  REQUIRE(t.Set("B1", "=A1*2", other));
  const auto t0 = std::chrono::steady_clock::now();
  for (int i = 0; i < 3; ++i) {
    t.d.InsertCols(other, 0, 1);
    t.d.Recalc();
    t.d.DeleteRows(other, 5, 1);
    t.d.Recalc();
    t.d.DeleteCols(other, 0, 1);
    t.d.Recalc();
  }
  CHECK(Seconds(t0) < Limit(3.0));  // was 9 s for each
  CHECK(t.N("B1", other) == 10);
  CHECK_FALSE(t.d.circular_cells.empty());
  CHECK(t.N("A500000") == 0);
  // a cycle through the other sheet is found again: deleting the column it went through ends it, and its reader is
  // calculated
  yctest::Doc u;
  const uint32_t s1 = u.sheet(), s2 = u.d.AddSheet("Other");
  REQUIRE(u.Set("A1", "=Other!B1"));
  REQUIRE(u.Set("B1", "=Sheet1!A1", s2));
  REQUIRE(u.Set("C1", "=A1+1"));
  REQUIRE_FALSE(u.d.circular_cells.empty());
  u.d.DeleteCols(s2, 1, 1);
  u.d.Recalc();
  CHECK(u.d.circular_cells.empty());
  CHECK(u.V("A1", s1).IsError());
  CHECK(u.V("C1", s1).IsError());
}

TEST_CASE("a row inserted inside a table over the whole sheet fills its calculated columns in a moment") {
  // basics seq664604: Ctrl+T over the whole sheet (a value in its last cell), then Insert Sheet Rows at H8 counted each
  // column's formulas cell by cell, 17 billion cells (22 s); the column with a formula still gets it in the new row
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Qty"));
  REQUIRE(t.Set("B1", "Twice"));
  for (int r = 2; r <= 6; ++r) {
    const std::string a = "A" + std::to_string(r), b = "B" + std::to_string(r);
    REQUIRE(t.Set(a.c_str(), std::to_string(r)));
    REQUIRE(t.Set(b.c_str(), "=" + a + "*2"));
  }
  REQUIRE(t.d.AddTable(sh, yc::core::Rect{0, 0, yc::core::kMaxRows - 2, yc::core::kMaxCols - 1}, true, "") != 0);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Insert");
  t.d.InsertRows(sh, 3, 1);  // above row 4
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.F("B4") == "=A4*2");
  CHECK(t.F("B5") == "=A5*2");
}

TEST_CASE("Convert to Range of a table over the whole sheet keeps its look in a moment") {
  // a cell at a time, the look of a table over A1:XFD1048575 was 17 billion cells
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("A1", "Qty"));
  REQUIRE(t.Set("A2", "5"));
  const uint32_t id = t.d.AddTable(sh, yc::core::Rect{0, 0, yc::core::kMaxRows - 2, yc::core::kMaxCols - 1}, true, "TableStyleMedium2");
  REQUIRE(id != 0);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Convert");
  REQUIRE(t.d.DeleteTable(sh, id, true));
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(20.0));
  CHECK(t.d.S(sh)->tables->empty());
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, 0)).bold);  // the header's look stays
}

TEST_CASE("The used range takes a hidden or sized row above the cells as well as under them") {
  // Excel 16, measured 2026-12-10 (macro_diff seed 573): row 1 hidden or 30 points high over A2:D3 makes UsedRange
  // A1:D3, row 6 hidden A2:D6; only rows under the cells counted
  for (int how = 0; how < 3; ++how) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (const char* a : {"A2", "D3"}) t.Set(a, "1");
    const uint32_t row = how == 2 ? 5 : 0;
    if (how == 1) t.d.SetRowHeight(sh, row, row, 40);
    else t.d.HideRows(sh, row, row, true);
    yc::core::Rect u;
    REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u));
    INFO(how);
    CHECK(u == yctest::Doc::Range(how == 2 ? "A2:D6" : "A1:D3"));
  }
}

TEST_CASE("finder f21-2: rows of many runs deleted together are the rows deleted one run at a time") {
  using yc::core::Rect;
  auto build = [](yctest::Doc& t) {
    const uint32_t sh = t.sheet();
    for (uint32_t r = 0; r < 300; ++r) {
      t.d.SetValue(sh, r, 0, yc::core::Value::Number(r), yc::engine::kSrcPython);
      t.d.SetValue(sh, r, 2, yc::core::Value::String("s" + std::to_string(r)), yc::engine::kSrcPython);
      if (r % 7 == 0) t.d.ModifyStyle(sh, Rect::Cell(r, 1), [](yc::model::Style& s) { s.bold = true; });
    }
    t.d.SetValue(sh, 600, 5, yc::core::Value::Number(1), yc::engine::kSrcPython);
    return sh;
  };
  const std::vector<Rect> runs{Rect{10, 0, 12, 16383}, Rect{50, 0, 50, 16383}, Rect{100, 0, 149, 16383}, Rect{290, 0, 299, 16383}};
  yctest::Doc a, b;
  const uint32_t sa = build(a), sb = build(b);
  a.d.DeleteRowRuns(sa, runs);
  for (auto it = runs.rbegin(); it != runs.rend(); ++it) b.d.DeleteRows(sb, it->r0, static_cast<uint32_t>(it->Rows()));
  for (uint32_t r = 0; r < 700; ++r) {
    for (uint32_t c = 0; c < 6; ++c) {
      INFO(r << "," << c);
      CHECK(a.d.S(sa)->GetValue(r, c) == b.d.S(sb)->GetValue(r, c));
      CHECK(a.d.wb().styles->Get(a.d.S(sa)->GetStyle(r, c)).bold == b.d.wb().styles->Get(b.d.S(sb)->GetStyle(r, c)).bold);
    }
  }
  CHECK(a.N("A11") == 13);
  // with a formula on the moving rows the runs go one at a time, the same way
  yctest::Doc f;
  const uint32_t sf = build(f);
  f.Set("D200", "=A200*2");
  f.d.DeleteRowRuns(sf, runs);
  CHECK(f.N("D146") == 398);
  // the rows a filter hid follow, as one run at a time
  yctest::Doc h, k;
  const uint32_t sh = build(h), sk = build(k);
  for (auto* p : {&h, &k}) {
    p->d.SetAutoFilter(p->sheet(), Rect{0, 0, 299, 2});
    yc::model::FilterColumn fc;
    fc.field = 0;
    fc.kind = 2;
    fc.crit1 = "<120";
    p->d.SetFilterColumn(p->sheet(), fc);
  }
  REQUIRE_FALSE(h.d.S(sh)->autofilter->hidden.empty());
  h.d.DeleteRowRuns(sh, runs);
  for (auto it = runs.rbegin(); it != runs.rend(); ++it) k.d.DeleteRows(sk, it->r0, static_cast<uint32_t>(it->Rows()));
  CHECK(h.d.S(sh)->autofilter->hidden == k.d.S(sk)->autofilter->hidden);
  for (uint32_t r = 0; r < 700; ++r) CHECK(h.d.S(sh)->rows->IsHidden(r) == k.d.S(sk)->rows->IsHidden(r));
}

TEST_CASE("finder f36-3: lines hidden, then grouped, make a closed group; lines grouped while shown an open one") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  // rows 3:4 hidden by hand, then grouped: the summary row 5 is collapsed (Excel 16, measured 2026-12-12)
  t.d.HideRows(sh, 2, 3, true);
  t.d.GroupOutline(sh, true, 2, 3, true);
  CHECK(t.d.S(sh)->rows->IsCollapsed(4));
  // rows 8:9 grouped while shown: open (what hiding lines later does is replayed by tests.test_excel_lines)
  t.d.GroupOutline(sh, true, 7, 8, true);
  CHECK_FALSE(t.d.S(sh)->rows->IsCollapsed(9));
}

TEST_CASE("doc_fuzz seed 24025040173: Fill Down from row 4 to the last row under inside borders takes the columns' styles") {
  // inside vertical borders over C5:XFD1048576 give columns C:XFD styles of their own and C4:XFD4 none; Fill Down of
  // C4:XFD1048576 wrote row 4's style into each cell below it, 17 billion, and ran out of memory
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("D2", "above"));
  REQUIRE(t.Set("D4", "7"));
  t.d.Begin("b");
  t.d.SetBorders(sh, Rect{4, 2, yc::core::kDefaultRows - 1, yc::core::kMaxCols - 1}, yc::engine::BorderPreset::InsideV);
  t.d.Commit();
  const auto& styles0 = *t.d.wb().styles;
  const yc::model::Style d2_before = styles0.Get(t.d.S(sh)->GetStyle(1, 3));
  const yc::model::Style d4 = styles0.Get(t.d.S(sh)->GetStyle(3, 3));
  const yc::model::Style d9_before = styles0.Get(t.d.S(sh)->GetStyle(8, 3));
  REQUIRE_FALSE(d4 == d9_before);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("f");
  t.d.FillDown(sh, Rect{3, 2, yc::core::kDefaultRows - 1, yc::core::kMaxCols - 1});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  const auto& styles = *t.d.wb().styles;
  const auto* s = t.d.S(sh);
  CHECK(styles.Get(s->GetStyle(8, 3)) == d4);
  CHECK(styles.Get(s->GetStyle(yc::core::kDefaultRows - 1, yc::core::kMaxCols - 1)) == styles.Get(s->GetStyle(3, yc::core::kMaxCols - 1)));
  CHECK(styles.Get(s->GetStyle(1, 3)) == d2_before);  // above the fill: as it was
  CHECK(t.V("D9").AsDouble() == 7);
  REQUIRE(t.d.Undo());
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(8, 3)) == d9_before);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1, 3)) == d2_before);
  CHECK(t.V("D9").IsEmpty());
}

TEST_CASE("basics seq709815: Clear All out to the last column of a sheet grown past a million rows clears through the rows") {
  // D5:XFD1048576 struck through (columns D:XFD take the format), rows inserted over it with a value in the last row
  // (the sheet grows to 2,097,152 rows), then Clear All of D5:XFD1048576: refused as 17 billion cells
  using yc::core::Rect;
  constexpr uint32_t kLast = yc::core::kDefaultRows - 1;
  constexpr uint32_t kXfd = yc::core::kMaxCols - 1;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  REQUIRE(t.Set("XFD1048576", "far"));
  t.d.Begin("s");
  t.d.ModifyStyle(sh, Rect{4, 3, kLast, kXfd}, [](yc::model::Style& x) { x.strike = true; });
  t.d.Commit();
  t.d.Begin("i");
  t.d.InsertRows(sh, 4, kLast - 3);
  t.d.Commit();
  REQUIRE(t.d.S(sh)->row_limit > yc::core::kDefaultRows);
  REQUIRE(t.Set("B10", "left"));
  auto strike = [&](uint32_t r, uint32_t c) { return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)).strike; };
  const bool far_before = strike(kLast + 100, 5);
  const bool d10_before = strike(9, 3);
  const auto t0 = std::chrono::steady_clock::now();
  const uint32_t refused = t.d.protect_blocks();
  t.d.Begin("c");
  t.d.ClearAll(sh, Rect{4, 3, kLast, kXfd}, yc::engine::kSrcUser, true, false);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.d.protect_blocks() == refused);
  CHECK_FALSE(strike(9, 3));
  CHECK_FALSE(strike(kLast, kXfd));
  CHECK(strike(kLast + 100, 5) == far_before);  // past the cleared rows: as it was
  CHECK(t.T("B10") == "left");
  CHECK(strike(9, 1) == false);
  REQUIRE(t.d.Undo());
  CHECK(strike(9, 3) == d10_before);
}

TEST_CASE("key_diff seed 11801: the last cell stays where it was after lines are deleted, until the used range is read") {
  // Excel 16 (measured by keys 2026-12-17): rows 4:7 of A1:D6 deleted, Ctrl+End is still D6; columns B:D deleted, D6
  // too. Reading UsedRange (Python) works it out again
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 4; ++c) t.d.SetValue(sh, r, c, yc::core::Value::Number(r * 10 + c));
  }
  t.d.Begin("d");
  t.d.DeleteRows(sh, 3, 4);
  t.d.Commit();
  auto last = yc::engine::LastCell(*t.d.S(sh));
  CHECK(last.row == 5);
  CHECK(last.col == 3);
  t.d.DropFillRecord(sh);
  last = yc::engine::LastCell(*t.d.S(sh));
  CHECK(last.row == 2);
  CHECK(last.col == 3);
  t.d.Begin("c");
  t.d.DeleteCols(sh, 1, 3);
  t.d.Commit();
  last = yc::engine::LastCell(*t.d.S(sh));
  CHECK(last.row == 2);
  CHECK(last.col == 3);
}

TEST_CASE("key_diff seed 17001: lines formatted on their own make the last cell and the used range, to the sheet's edge too") {
  // Excel 16 (measured 2026-12-20, by keys and UsedRange): an empty sheet with row 8 bold is used at A8, column F at F1,
  // rows 1048570:1048576 at A1048570:A1048576; rows 3:1048576 struck through leave rows 1:2 a style of their own (A1:A2)
  // and Ctrl+End beside A1:D6 on D6; XFD3:XFD1048576 bold is the column's style, with XFD1:XFD2 recorded
  using yc::core::Rect;
  auto bold = [](yc::model::Style& s) { s.bold = true; };
  auto used = [](yctest::Doc& t, uint32_t sh) {
    Rect u{};
    return yc::engine::UsedArea(*t.d.S(sh), &u) ? u : Rect{UINT32_MAX, UINT32_MAX, UINT32_MAX, UINT32_MAX};
  };
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.ModifyStyle(sh, Rect{7, 0, 7, yc::core::kMaxCols - 1}, bold);
    CHECK(used(t, sh) == Rect::Cell(7, 0));
    const auto last = yc::engine::LastCell(*t.d.S(sh));
    CHECK(last.row == 7);
    CHECK(last.col == 0);
  }
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const uint32_t lr = t.d.S(sh)->row_limit - 1;
    t.d.ModifyStyle(sh, Rect{0, 5, lr, 5}, bold);
    CHECK(used(t, sh) == Rect::Cell(0, 5));
    const auto last = yc::engine::LastCell(*t.d.S(sh));
    CHECK(last.row == 0);
    CHECK(last.col == 5);
  }
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const uint32_t lr = t.d.S(sh)->row_limit - 1;
    t.d.ModifyStyle(sh, Rect{lr - 6, 0, lr, yc::core::kMaxCols - 1}, bold);
    CHECK(used(t, sh) == Rect{lr - 6, 0, lr, 0});
  }
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const uint32_t lr = t.d.S(sh)->row_limit - 1;
    t.d.ModifyStyle(sh, Rect{2, 0, lr, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.strike = true; });
    CHECK(used(t, sh) == Rect{0, 0, 1, 0});
    CHECK(t.d.S(sh)->GetOwnStyle(0, 5) == 0);
    for (uint32_t c : {0u, 3u, yc::core::kMaxCols - 1}) {
      CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, c)).strike == false);
      CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(2, c)).strike == true);
    }
  }
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (uint32_t r = 0; r < 6; ++r) {
      for (uint32_t c = 0; c < 4; ++c) t.d.SetValue(sh, r, c, yc::core::Value::Number(r * 10 + c));
    }
    const uint32_t lr = t.d.S(sh)->row_limit - 1;
    t.d.ModifyStyle(sh, Rect{2, 0, lr, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.strike = true; });
    const auto last = yc::engine::LastCell(*t.d.S(sh));
    CHECK(last.row == 5);
    CHECK(last.col == 3);
  }
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const uint32_t lr = t.d.S(sh)->row_limit - 1, lc = yc::core::kMaxCols - 1;
    t.d.ModifyStyle(sh, Rect{2, lc, lr, lc}, bold);
    CHECK(used(t, sh) == Rect{0, lc, 1, lc});
    CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(500000, lc)).bold == true);
    CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1, lc)).bold == false);
  }
}

TEST_CASE("Tiles: a walk over a sheet a whole-column fill reached reads only the columns ever written") {
  // B:C filled down a whole column made a page for each of the 4,096 row bands, and every walk read all 1,024 tile
  // pointers of each (64 MB), cleared or not: Clear and UsedRange took four times as long on that sheet for the rest of
  // the session (tests.test_excel_data's shard 4 went past its hour after case 1316)
  yc::model::TileDir<int> dir;
  for (uint32_t rt = 0; rt < 4096; ++rt) dir.Mutable(rt, 0) = static_cast<int>(rt);
  const auto t0 = std::chrono::steady_clock::now();
  size_t seen = 0;
  for (int k = 0; k < 300; ++k) dir.ForEach([&](uint32_t, uint32_t, const int&) { ++seen; });
  CHECK(Seconds(t0) < Limit(0.5));  // was about 4 s
  CHECK(seen == size_t{300} * 4096);
  // a tile far right is still visited, in a copy of the page too, and by a band's walk
  dir.Replace(7, 1023, std::make_shared<int>(-1));
  yc::model::TileDir<int> copy = dir;
  copy.Mutable(7, 0) = 70;  // copies the page
  int right = 0, band = 0;
  copy.ForEach([&](uint32_t rt, uint32_t ct, const int& v) {
    if (rt == 7 && ct == 1023) right = v;
  });
  copy.ForEachInBand(7, 0, 1023, [&](uint32_t, const int&) { ++band; });
  CHECK(right == -1);
  CHECK(band == 2);
  CHECK(*dir.Get(7, 0) == 7);
}

TEST_CASE("Tiles: Clear and the used range of a sheet whose filled columns were cleared skip the emptied tiles") {
  // after a fill down whole columns was cleared, Clear walked 16 million empty cells twice and UsedRange once more at
  // every call (the tiles stay, empty: a cell in each of the 4,096 row bands of four column tiles makes the same)
  using yc::core::Rect;
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (uint32_t r = 0; r < 1048576; r += 256) {
    for (uint32_t c : {1u, 17u, 33u, 49u}) t.d.SetValue(sh, r, c, yc::core::Value::Number(r));
  }
  t.d.Begin("c");
  t.d.ClearContents(sh, Rect{0, 0, 1048575, 16383}, yc::engine::kSrcUser);
  t.d.Commit();
  t.d.TakeChanges();
  const auto t0 = std::chrono::steady_clock::now();
  Rect u;
  int used = 0;
  for (int k = 0; k < 50; ++k) {
    t.d.Begin("c");
    t.d.ClearContents(sh, Rect{0, 0, 1048575, 16383}, yc::engine::kSrcUser);
    t.d.Commit();
    t.d.TakeChanges();
    used += yc::engine::UsedArea(*t.d.S(sh), &u) ? 1 : 0;
  }
  CHECK(Seconds(t0) < Limit(1.5));  // was 3.4 s, 0.7 s now
  CHECK(used == 0);
  t.d.SetValue(sh, 700000, 1, yc::core::Value::Number(1));
  REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u));
  CHECK(u == Rect::Cell(700000, 1));
}

TEST_CASE("Spills: a whole row of arrays each reading the next one's spill is calculated in a moment (chaos seed 9940)") {
  // =UNIQUE(B1:B20) Ctrl+Entered over row 12 reads the next column's rows 1:20, the next array's spill among them: each
  // spill that appeared walked the 16,384 formulas back in search of a cycle, 17 s a row (four rows 74 s, a debug
  // build's chaos round past 20 minutes). The walks share one budget a calculation (Document::meet_budget_)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 20; ++r) t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r % 7));
  t.Set("A12", "=UNIQUE(B1:B20)");
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Fill");
  t.d.FillFrom(sh, 11, 0, {yc::core::Rect{11, 0, 11, yc::core::kMaxCols - 1}});
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t0) < Limit(4.0));
  CHECK(t.d.S(sh)->GetFormula(11, 100) != 0);
}

TEST_CASE("Rows inserted or deleted on one sheet don't register a million formulas on another again (macro shard 11)") {
  // check_all 2026-12-20: beside three million formulas on another sheet every row inserted, table added or column
  // deleted rebuilt the whole workbook's dependency index (18 s each); only the sheet shifted and the formulas that read it
  // are registered again, and both still follow what they read
  yctest::Doc t;
  const uint32_t data = t.sheet();
  const uint32_t other = t.d.AddSheet("Other");
  t.Set("A1", "1", data);
  t.Set("B1", "=A1*2", data);
  t.d.FillEdge(data, yc::core::Rect{0, 0, 999999, 1}, 0);  // a million formulas
  t.Set("E1", "=B1+A2", data);  // and two million more, each reading two cells (case 7983 had four million)
  t.Set("F1", "=E1*A2", data);
  t.d.FillEdge(data, yc::core::Rect{0, 4, 999999, 5}, 0);
  t.Set("A10", "5", data);
  t.Set("D1", "=Other!B5", data);
  t.Set("B5", "3", other);
  t.Set("C4", "=Sheet1!B10+1", other);
  t.d.Recalc();
  REQUIRE(t.N("D1", data) == 3);
  REQUIRE(t.N("C4", other) == 11);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Insert");
  t.d.InsertRows(other, 1, 1);
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t0) < Limit(2.0));  // was 13 s
  CHECK(t.F("D1", data) == "=Other!B6");
  CHECK(t.F("C5", other) == "=Sheet1!B10+1");
  t.Set("B6", "8", other);
  CHECK(t.N("D1", data) == 8);
  t.Set("A10", "6", data);
  CHECK(t.N("C5", other) == 13);
  const auto t1 = std::chrono::steady_clock::now();
  t.d.Begin("Delete");
  t.d.DeleteRows(other, 0, 2);
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t1) < Limit(2.0));
  CHECK(t.F("D1", data) == "=Other!B4");
  t.Set("B4", "9", other);
  CHECK(t.N("D1", data) == 9);
  t.Set("A10", "7", data);
  CHECK(t.N("C3", other) == 15);
  // and the big sheet's own formulas still follow their cells
  t.Set("A999999", "4", data);
  CHECK(t.N("B999999", data) == 8);
  // a table made and resized there recalculated the whole workbook (20 s beside case 7983's column of a million cells):
  // what reads its sheet, a structured reference on another sheet among them, still follows it
  t.Set("K1", "v", other);
  t.Set("K2", "2", other);
  t.Set("K3", "3", other);
  t.Set("K4", "4", other);
  std::string err;
  const auto t2 = std::chrono::steady_clock::now();
  t.d.Begin("Table");
  const uint32_t tid = t.d.AddTable(other, yctest::Doc::Range("K1:K3"), true, "TableStyleMedium2", &err);
  t.d.Commit();
  t.d.Recalc();
  REQUIRE(tid != 0);
  t.Set("G1", "=SUM(Table1[v])", data);
  CHECK(t.N("G1", data) == 5);
  t.d.Begin("Resize");
  CHECK(t.d.ResizeTable(other, tid, yctest::Doc::Range("K1:K4"), &err));
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t2) < Limit(3.0));
  CHECK(t.N("G1", data) == 9);
  t.Set("K3", "10", other);
  CHECK(t.N("G1", data) == 16);
  // and so did cells cut and pasted there: what read them follows them
  t.Set("P1", "3", other);
  t.Set("H1", "=Other!P1*2", data);
  CHECK(t.N("H1", data) == 6);
  const auto t3 = std::chrono::steady_clock::now();
  t.d.Begin("Move");
  CHECK(t.d.MoveCells(other, yctest::Doc::Range("P1"), other, 0, 16));
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t3) < Limit(2.0));
  CHECK(t.F("H1", data) == "=Other!Q1*2");
  t.Set("Q1", "5", other);
  CHECK(t.N("H1", data) == 10);
}

TEST_CASE("macro_diff seed 801: a reference rows inserted above push past an empty last row is #REF!") {
  // Excel 16, measured 2026-12-21: =R[-1]C entered in A1 is =A1048576, and two rows inserted at 1 make it =#REF!; with
  // something in the last row the sheet grows (YCGrid's rows grow on demand) and the reference follows it
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "=A1048576");
  t.Set("B1", "=B1048576");
  t.d.InsertRows(sh, 0, 2);
  CHECK(t.F("A3") == "=#REF!");
  yctest::Doc u;
  const uint32_t sh2 = u.sheet();
  u.Set("A1048576", "7");
  u.Set("A1", "=A1048576");
  u.d.InsertRows(sh2, 0, 2);
  CHECK(u.F("A3") == "=A1048578");
}

TEST_CASE("macro_diff seed 801: rows deleted above a run of rows to the last row longer than the rows before it leave it") {
  // Excel 16, measured 2026-12-21 (Rows("7:1048576") hidden, sized or bold, then Rows("2:3").Delete)
  const uint32_t last = 1048575;
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.HideRows(sh, 6, last, true);
    t.d.DeleteRows(sh, 1, 2);
    const auto& rows = *t.d.S(sh)->rows;
    CHECK_FALSE(rows.IsHidden(4));  // rows 5:6 came up out of the run and show
    CHECK_FALSE(rows.IsHidden(5));
    CHECK(rows.IsHidden(6));
    CHECK(rows.IsHidden(last));
  }
  {
    // with rows 8:9 shown the run is 10:1048576, and row 7 moves up as any row does
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.HideRows(sh, 6, last, true);
    t.d.HideRows(sh, 7, 8, false);
    t.d.DeleteRows(sh, 1, 2);
    const auto& rows = *t.d.S(sh)->rows;
    CHECK(rows.IsHidden(4));
    for (uint32_t r = 5; r <= 8; ++r) CHECK_FALSE(rows.IsHidden(r));
    CHECK(rows.IsHidden(9));
    CHECK(rows.IsHidden(last));
  }
  {
    // rows deleted across the run's start (5:10) leave it from row 7
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.HideRows(sh, 6, last, true);
    t.d.DeleteRows(sh, 4, 6);
    const auto& rows = *t.d.S(sh)->rows;
    CHECK_FALSE(rows.IsHidden(5));
    CHECK(rows.IsHidden(6));
    CHECK(rows.IsHidden(last));
  }
  {
    // a run as long as the rows before it (524289:1048576) and a short one move up with the rest
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.HideRows(sh, 524288, last, true);
    t.d.DeleteRows(sh, 1, 2);
    CHECK(t.d.S(sh)->rows->IsHidden(524286));
    CHECK_FALSE(t.d.S(sh)->rows->IsHidden(last));
    t.d.HideRows(sh, 0, last, false);
    t.d.HideRows(sh, 1048569, last, true);
    t.d.DeleteRows(sh, 0, 5);
    CHECK(t.d.S(sh)->rows->IsHidden(1048564));
    CHECK(t.d.S(sh)->rows->IsHidden(1048570));
    CHECK_FALSE(t.d.S(sh)->rows->IsHidden(1048571));
    CHECK_FALSE(t.d.S(sh)->rows->IsHidden(last));
  }
  {
    // a height of its own goes on to the last row, the rows that came up keeping theirs
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.SetRowHeight(sh, 6, last, 40);
    t.d.DeleteRows(sh, 1, 2);
    const auto& rows = *t.d.S(sh)->rows;
    CHECK(rows.Size(4) == 40);
    CHECK(rows.Size(last) == 40);
    CHECK(rows.Size(3) == rows.default_size());
  }
  {
    // and so does a format of its own (rows 400000:1048576 bold)
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.d.ModifyStyle(sh, yc::core::Rect{399999, 0, last, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.bold = true; });
    t.d.DeleteRows(sh, 1, 2);
    CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(last, 0)).bold);
    CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(399997, 3)).bold);
    CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(399996, 3)).bold);
  }
}

TEST_CASE("A calculation beside many merged whole columns doesn't walk their tiles") {
  // every calculation asked each merged area of every sheet, tile by tile, whether a spill crossed it: 300 sheets with
  // A:B merged hashed 2.4 million tile keys a calculation, and a macro replay shard ran past its hour (2026-12-22)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("D1", "=SEQUENCE(3)");
  for (int i = 0; i < 300; ++i) {
    const uint32_t id = t.d.AddSheet();
    REQUIRE(t.d.Merge(id, yctest::Doc::Range("A:B")));
  }
  const auto t0 = std::chrono::steady_clock::now();
  for (int i = 0; i < 200; ++i) {
    t.d.SetInput(sh, 0, 5, std::to_string(i));
    t.d.Recalc();
  }
  CHECK(Seconds(t0) < Limit(1.0));
  CHECK(t.N("D3") == 3);
}

TEST_CASE("A format of a list of a million rows and 25 columns is made (feature walk f37-10)") {
  // past 20,000,000 cells a format did nothing, without a word
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B2", "1");
  const auto t0 = std::chrono::steady_clock::now();
  t.d.ModifyStyle(sh, Rect{1, 1, 1000000, 24}, [](yc::model::Style& s) { s.bold = true; });
  CHECK(Seconds(t0) < Limit(5.0));
  const auto bold = [&](uint32_t r, uint32_t c) { return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)).bold; };
  CHECK(bold(1, 1));
  CHECK(bold(1000000, 24));
  CHECK_FALSE(bold(0, 1));
  CHECK_FALSE(bold(1000001, 1));
  CHECK_FALSE(bold(5, 25));
  // far more over most of the rows: through the columns
  const auto t1 = std::chrono::steady_clock::now();
  t.d.ModifyStyle(sh, Rect{1, 1, 1048570, 16000}, [](yc::model::Style& s) { s.italic = true; });
  CHECK(Seconds(t1) < Limit(5.0));
  const auto italic = [&](uint32_t r, uint32_t c) { return t.d.wb().styles->Get(t.d.S(sh)->GetStyle(r, c)).italic; };
  CHECK(italic(1, 1));
  CHECK(bold(1, 1));
  CHECK(italic(1048570, 16000));
  CHECK_FALSE(italic(0, 5));
  CHECK_FALSE(italic(1048571, 5));
  CHECK_FALSE(italic(7, 0));
  // and what can be made neither way is refused with its reason
  const uint64_t blocked = t.d.protect_blocks();
  t.d.ModifyStyle(sh, Rect{1, 1, 400000, 16000}, [](yc::model::Style& s) { s.strike = true; });
  CHECK(t.d.protect_blocks() > blocked);
  CHECK(t.d.block_too_large());
}

TEST_CASE("Whether any cell of whole columns or rows shows a style is asked of the lines (feature walk f37-11)") {
  // Decrease Indent over a whole column asked cell by cell, gave up past a million of them and did nothing
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const auto flat = [&](const Rect& r) {
    return yc::engine::AnyCellShows(*t.d.S(sh), r, [&](uint32_t id) { return t.d.wb().styles->Get(id).indent == 0; });
  };
  const auto indent = [&](const Rect& r) { t.d.ModifyStyle(sh, r, [](yc::model::Style& s) { s.indent = 1; }); };
  const auto clear = [&](const Rect& r) { t.d.ModifyStyle(sh, r, [](yc::model::Style& s) { s.indent = 0; }); };
  const Rect col_b{0, 1, 1048575, 1}, rows{0, 0, 99, 16383};
  CHECK(flat(col_b));
  indent(col_b);
  CHECK_FALSE(flat(col_b));
  CHECK(flat(Rect{0, 1, 1048575, 2}));
  clear(Rect{6, 1, 6, 1});  // one cell of it back to none
  CHECK(flat(col_b));
  CHECK_FALSE(flat(Rect{0, 1, 5, 1}));
  indent(Rect{6, 1, 6, 1});
  CHECK_FALSE(flat(col_b));
  indent(rows);
  CHECK_FALSE(flat(rows));
  CHECK_FALSE(flat(col_b));
  CHECK(flat(Rect{0, 0, 100, 16383}));
  clear(Rect{3, 0, 3, 16383});  // a row's own style over the column's
  CHECK(flat(rows));
  CHECK(flat(col_b));
}

TEST_CASE("The whole sheet sorts with a value in its last cell (feature walk f37-17)") {
  // more than 20,000,000 cells: the copy the sort was made from came back empty, and nothing was sorted, without a word
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "Name");
  t.Set("B1", "Qty");
  const char* names[] = {"b", "a", "d", "c"};
  for (int i = 0; i < 4; ++i) {
    const std::string r = std::to_string(i + 2);
    t.Set(("A" + r).c_str(), names[i]);
    t.Set(("B" + r).c_str(), std::to_string(i + 1));
    t.Set(("E" + r).c_str(), "=B" + r + "*10");
  }
  t.d.ModifyStyle(sh, yctest::Doc::Range("B3"), [](yc::model::Style& s) { s.bold = true; });
  t.d.SetInput(sh, 1048575, 16383, "9");
  t.d.Recalc();
  const auto t0 = std::chrono::steady_clock::now();
  yc::engine::SortKey k;
  k.col = 0;
  t.d.Begin("Sort");
  t.d.Sort(sh, Rect{0, 0, 1048575, 16383}, {k}, true);
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.d.GetInputText(sh, 1, 0) == "a");
  CHECK(t.d.GetInputText(sh, 2, 0) == "b");
  CHECK(t.d.GetInputText(sh, 3, 0) == "c");
  CHECK(t.d.GetInputText(sh, 4, 0) == "d");
  CHECK(t.d.GetInputText(sh, 1, 1) == "2");
  CHECK(t.F("E2") == "=B2*10");
  CHECK(t.d.S(sh)->GetValue(1, 4).AsDouble() == 20);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1, 1)).bold);
  CHECK(t.d.GetInputText(sh, 1048575, 16383) == "9");  // its row has no name: it stays last
  t.d.Undo();
  CHECK(t.d.GetInputText(sh, 1, 0) == "b");
  CHECK(t.d.GetInputText(sh, 1, 1) == "1");
}

TEST_CASE("Remove Duplicates keeps the rows of a list larger than a copy holds (feature walk f37-18)") {
  // past 20,000,000 cells the kept rows were copied as nothing, the list was cleared and nothing came back
  for (const bool table : {false, true}) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const uint32_t rows = 1000000, cols = 21;
    std::vector<yc::core::Value> v(rows);
    for (uint32_t c = 0; c < cols; ++c) {
      for (uint32_t r = 0; r < rows; ++r) v[r] = yc::core::Value::Number(c == 0 ? r % 5 : c * 100 + r % 5);
      t.d.SetValues(sh, Rect{1, c, rows, c}, v);
      t.d.SetInput(sh, 0, c, "h" + std::to_string(c));
    }
    if (table) REQUIRE(t.d.AddTable(sh, Rect{0, 0, rows, cols - 1}, true, "TableStyleMedium2") != 0);
    t.d.Begin("Remove Duplicates");
    CHECK(t.d.RemoveDuplicates(sh, Rect{0, 0, rows, cols - 1}, {0}, true) == rows - 5);
    t.d.Commit();
    for (uint32_t r = 0; r < 5; ++r) {
      CHECK(t.d.S(sh)->GetValue(r + 1, 0).AsDouble() == r);
      CHECK(t.d.S(sh)->GetValue(r + 1, 20).AsDouble() == 2000 + r);
    }
    CHECK(t.d.S(sh)->IsEmptyCell(6, 0));
    CHECK(t.d.S(sh)->IsEmptyCell(6, 20));
    if (table) CHECK(t.d.S(sh)->tables->front().range == Rect{0, 0, 5, cols - 1});
  }
}

TEST_CASE("A cut of more cells than a copy holds arrives whole (feature walk f37-19)") {
  // past 20,000,000 cells the source was cleared and nothing was written at the destination
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const uint32_t rows = 1000000, cols = 21;
  std::vector<yc::core::Value> v(rows);
  for (uint32_t c = 0; c < cols; ++c) {
    for (uint32_t r = 0; r < rows; ++r) v[r] = yc::core::Value::Number(c * 10000000.0 + r);
    t.d.SetValues(sh, Rect{0, c, rows - 1, c}, v);
  }
  t.d.ModifyStyle(sh, Rect{5, 20, 5, 20}, [](yc::model::Style& s) { s.bold = true; });
  t.d.SetInput(sh, 3, 2, "=A1+1");
  t.d.SetInput(sh, 0, 60, "=U6");
  REQUIRE(t.d.Merge(sh, Rect{7, 4, 7, 5}));
  t.d.Recalc();
  t.d.Begin("Move");
  REQUIRE(t.d.MoveCells(sh, Rect{0, 0, rows - 1, cols - 1}, sh, 2, 30));
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.S(sh)->GetValue(2, 30).AsDouble() == 0);
  CHECK(t.d.S(sh)->GetValue(rows + 1, 50).AsDouble() == 200000000.0 + rows - 1);
  CHECK(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(7, 50)).bold);
  CHECK(t.d.GetInputText(sh, 5, 32) == "=AE3+1");
  CHECK(t.d.S(sh)->GetValue(5, 32).AsDouble() == 1);
  CHECK(t.d.GetInputText(sh, 0, 60) == "=AY8");
  CHECK(t.d.S(sh)->MergeAt(9, 34) != nullptr);
  CHECK(t.d.S(sh)->IsEmptyCell(0, 0));
  CHECK(t.d.S(sh)->IsEmptyCell(rows - 1, 20));
  t.d.Undo();
  CHECK(t.d.S(sh)->GetValue(rows - 1, 20).AsDouble() == 200000000.0 + rows - 1);
  CHECK(t.d.S(sh)->IsEmptyCell(2, 30));
}

TEST_CASE("Many runs of rows deleted at once leave what deleting them one by one leaves (feature walk f37-20)") {
  // the rows a filter shows, deleted: the rows' sizes, hidden states, outline, formats, notes and the last cell kept
  const auto build = [](yctest::Doc& t) {
    const uint32_t sh = t.sheet();
    for (uint32_t r = 0; r < 60; ++r) {
      t.d.SetInput(sh, r, 0, std::to_string(r));
      t.d.SetInput(sh, r, 2, "t" + std::to_string(r % 7));
      if (r % 5 == 0) t.d.SetRowHeight(sh, r, r, 30 + static_cast<int32_t>(r));
      if (r % 9 == 4) t.d.HideRows(sh, r, r, true);
      if (r % 11 == 3) t.d.ModifyStyle(sh, Rect{r, 0, r, 16383}, [](yc::model::Style& s) { s.italic = true; });
      if (r % 6 == 1) t.d.ModifyStyle(sh, Rect::Cell(r, 2), [](yc::model::Style& s) { s.bold = true; });
      if (r % 8 == 2) t.d.wb_mut().sheets[0].mut().notes.mut()[uint64_t{r} << 16] = yc::model::CellNote{"a", "n" + std::to_string(r)};
    }
    t.d.GroupOutline(sh, true, 20, 28, true);
    t.d.SetInput(sh, 1, 5, "=1+1");
    t.d.Recalc();
  };
  const std::vector<Rect> runs{Rect{3, 0, 3, 16383}, Rect{5, 0, 8, 16383}, Rect{12, 0, 12, 16383}, Rect{21, 0, 24, 16383}, Rect{26, 0, 26, 16383}, Rect{50, 0, 59, 16383}};
  yctest::Doc a, b;
  build(a);
  build(b);
  a.d.DeleteRowRuns(a.sheet(), runs);
  for (size_t i = runs.size(); i-- > 0;) b.d.DeleteRows(b.sheet(), runs[i].r0, static_cast<uint32_t>(runs[i].Rows()));
  a.d.Recalc();
  b.d.Recalc();
  CHECK(yc::io::ContentDump(a.d.wb()) == yc::io::ContentDump(b.d.wb()));
  const yc::core::CellPos la = yc::engine::LastCell(*a.d.S(a.sheet())), lb = yc::engine::LastCell(*b.d.S(b.sheet()));
  CHECK(la.row == lb.row);
  CHECK(la.col == lb.col);

  // and a long list goes in a moment: 50,000 runs among 350,000 rows, most of them hidden by the filter
  yctest::Doc t;
  const uint32_t sh = t.sheet(), rows = 350000;
  std::vector<yc::core::Value> v(rows);
  for (uint32_t r = 0; r < rows; ++r) v[r] = yc::core::Value::Number(r % 7);
  t.d.SetValues(sh, Rect{1, 0, rows, 0}, v);
  t.Set("A1", "h");
  REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, rows, 0}));
  yc::model::FilterColumn fc;
  fc.kind = 1;
  fc.values = {"3"};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);
  const std::vector<Rect> shown = yc::engine::FilterShownRuns(*t.d.S(sh), {Rect{1, 0, rows, 16383}});
  REQUIRE(shown.size() == rows / 7);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Delete");
  t.d.DeleteRowRuns(sh, shown);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.d.S(sh)->GetValue(3, 0).AsDouble() == 2);
  CHECK(t.d.S(sh)->GetValue(4, 0).AsDouble() == 4);  // the 3 is gone
  CHECK(t.d.S(sh)->IsEmptyCell(rows - rows / 7 + 1, 0));
  CHECK(t.d.S(sh)->rows->IsHidden(4));
}

TEST_CASE("The rows a filter shows of a long table are deleted in a moment") {
  // the everyday way to drop some trades: 10,000 rows took 10 s, 300,000 never ended
  yctest::Doc t;
  const uint32_t sh = t.sheet(), rows = 60000;
  t.Set("A1", "Side");
  t.Set("B1", "Qty");
  t.Set("C1", "Twice");
  std::vector<yc::core::Value> v;
  for (uint32_t r = 0; r < rows; ++r) {
    v.push_back(yc::core::Value::Number(r % 3));
    v.push_back(yc::core::Value::Number(r));
  }
  t.d.SetValues(sh, Rect{1, 0, rows, 1}, v);
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, rows, 2}, true, "");
  REQUIRE(t.d.RenameTable(sh, id, "Trades"));
  t.Set("C2", "=[@Qty]*2");
  t.d.FillDown(sh, Rect{1, 2, rows, 2});
  yc::model::CfRule e;
  e.type = yc::model::CfType::Expression;
  e.ranges = {Rect{1, 0, rows, 2}};
  e.formula1 = "$B2>100";
  t.d.SetCondFormats(sh, {e});
  t.Set("F1", "=SUM(Trades[Twice])");
  t.Set("H1", "=UNIQUE(Trades[Side])");
  t.d.Recalc();
  std::vector<Rect> shown;
  for (uint32_t r = 1; r <= rows; ++r) {
    if ((r - 1) % 3 == 1) shown.push_back(Rect{r, 0, r, 16383});
  }
  auto t0 = std::chrono::steady_clock::now();
  // and the rows shown are sorted in one: each line moved cut a hole into the rule
  for (uint32_t r = 1; r <= rows; ++r) {
    if ((r - 1) % 3 != 1) t.d.HideRows(sh, r, r, true);
  }
  t.d.Begin("Sort");
  yc::engine::SortKey by;
  by.col = 1;
  by.descending = true;
  t.d.Sort(sh, Rect{1, 0, rows, 2}, {by}, false, true);
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(5.0));
  CHECK(t.d.S(sh)->GetValue(2, 1).AsDouble() == rows - 2);
  CHECK(t.d.S(sh)->GetValue(1, 1).AsDouble() == 0);
  CHECK(t.d.S(sh)->cond_formats->front().ranges == e.ranges);
  t.d.Undo();
  t0 = std::chrono::steady_clock::now();
  t.d.Begin("Delete");
  t.d.DeleteRowRuns(sh, shown);
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t0) < Limit(5.0));
  const yc::model::Sheet& s = *t.d.S(sh);
  CHECK(s.tables->front().range == Rect{0, 0, rows / 3 * 2, 2});
  REQUIRE(s.cond_formats->size() == 1);
  CHECK(s.cond_formats->front().ranges == std::vector<Rect>{Rect{1, 0, rows / 3 * 2, 2}});
  double want = 0;
  for (uint32_t r = 0; r < rows; ++r) want += r % 3 == 1 ? 0 : 2.0 * r;
  CHECK(s.GetValue(0, 5).AsDouble() == want);
  CHECK(s.GetValue(1, 7).AsDouble() == 2);
  CHECK(s.IsEmptyCell(2, 7));
}

TEST_CASE("Rows deleted, or put in, in one shift equal the same rows a run at a time, over random sheets (feature walks f37-20, f37-41)") {
  // every reference, rule, name, merged area, note, break and print area mapped past all the runs at once
  const auto rnd = [](uint32_t& x, uint32_t n) {
    x = x * 1664525u + 1013904223u;
    return (x >> 8) % n;
  };
  // the lines of one dump that aren't in the other's place (the first few)
  const auto diff = [](const yctest::Doc& a, const yctest::Doc& b) {
    std::istringstream x(yc::io::ContentDump(a.d.wb())), y(yc::io::ContentDump(b.d.wb()));
    std::string out, l, m;
    int n = 0;
    while (true) {
      const bool p = static_cast<bool>(std::getline(x, l)), q = static_cast<bool>(std::getline(y, m));
      if (!p && !q) return out;
      if (!p) l.clear();
      if (!q) m.clear();
      if (l != m && ++n <= 4) out += "at once: " + l + "\none by one: " + m + "\n";
    }
  };
  for (uint32_t seed = 1; seed <= 150; ++seed) {
    const auto build = [&](yctest::Doc& t) {
      uint32_t x = seed * 7919u;
      const uint32_t sh = t.sheet();
      const uint32_t other = t.d.AddSheet("Other");
      const auto cell = [&](bool abs_ok) {
        std::string s;
        if (abs_ok && rnd(x, 3) == 0) s += "$";
        s += static_cast<char>('A' + rnd(x, 4));
        if (abs_ok && rnd(x, 3) == 0) s += "$";
        return s + std::to_string(1 + rnd(x, 40));
      };
      const auto ref = [&]() -> std::string {
        switch (rnd(x, 6)) {
          case 0: return "SUM(" + cell(true) + ":" + cell(true) + ")";
          case 1: return "SUM(B:B)";
          case 2: { const uint32_t r = 1 + rnd(x, 40); return "SUM(" + std::to_string(r) + ":" + std::to_string(r + rnd(x, 4)) + ")"; }
          case 3: return "COUNT(" + cell(true) + ":" + cell(true) + "," + cell(true) + ")";
          default: return cell(true);
        }
      };
      for (uint32_t r = 0; r < 40; ++r) {
        for (uint32_t c = 0; c < 4; ++c) {
          const uint32_t k = rnd(x, 6);
          if (k < 3) t.d.SetValue(sh, r, c, yc::core::Value::Number(r * 10 + c), yc::engine::kSrcPython);
          else if (k == 3) t.d.SetValue(sh, r, c, yc::core::Value::String("s" + std::to_string(r)), yc::engine::kSrcPython);
        }
        if (rnd(x, 2)) t.d.SetInput(sh, r, 5, "=" + ref() + "+ROW()");
        if (rnd(x, 3) == 0) t.d.SetInput(sh, r, 6, "=" + ref());
        if (rnd(x, 4) == 0) t.d.SetInput(other, r, 1, "=" + std::string("Sheet1!") + cell(true));
        if (rnd(x, 4) == 0) t.d.SetInput(other, r, 2, "=SUM(Sheet1!" + cell(true) + ":" + cell(true) + ")");
        if (rnd(x, 7) == 0) t.d.SetRowHeight(sh, r, r, 25 + static_cast<int32_t>(rnd(x, 30)));
        if (rnd(x, 9) == 0) t.d.HideRows(sh, r, r, true);
        if (rnd(x, 9) == 0) t.d.ModifyStyle(sh, Rect{r, 0, r, 16383}, [](yc::model::Style& s) { s.italic = true; });
        if (rnd(x, 6) == 0) t.d.ModifyStyle(sh, Rect::Cell(r, rnd(x, 7)), [](yc::model::Style& s) { s.bold = true; });
        if (rnd(x, 9) == 0) t.d.wb_mut().sheets[0].mut().notes.mut()[(uint64_t{r} << 16) | rnd(x, 5)] = yc::model::CellNote{"a", "n"};
      }
      for (int i = 0; i < 3; ++i) {
        const uint32_t r = rnd(x, 38), h = rnd(x, 3);
        t.d.Merge(sh, Rect{r, 8, r + h, 9});
        yc::model::NameDef n;
        n.name = "nm" + std::to_string(i);
        n.refers_to = "=Sheet1!$A$" + std::to_string(1 + rnd(x, 40)) + (i ? ":$C$" + std::to_string(1 + rnd(x, 40)) : std::string());
        t.d.DefineName(n);
        yc::model::DvRule dv;
        dv.type = yc::model::DvType::WholeNumber;
        dv.formula1 = "=$B$" + std::to_string(1 + rnd(x, 40));  // (a relative one: the test after this)
        dv.formula2 = "=$D$" + std::to_string(1 + rnd(x, 40));
        const uint32_t v0 = rnd(x, 38);
        t.d.SetValidation(sh, Rect{v0, static_cast<uint32_t>(10 + i), v0 + rnd(x, 6), static_cast<uint32_t>(10 + i)}, dv);
      }
      yc::model::CfRule cs;
      cs.type = yc::model::CfType::ColorScale;
      cs.ranges = {Rect{rnd(x, 20), 0, 20 + rnd(x, 20), 1}, Rect{rnd(x, 40), 3, 40, 3}};
      std::vector<yc::model::CfRule> cfs{cs};
      if (rnd(x, 2)) {  // formulas that read each cell's own row and fixed cells
        yc::model::CfRule e;
        e.type = yc::model::CfType::Expression;
        const uint32_t r0 = rnd(x, 20);
        e.ranges = {Rect{r0, 0, r0 + 5 + rnd(x, 15), 3}};
        e.formula1 = "$B" + std::to_string(r0 + 1) + ">" + (rnd(x, 2) ? "$C$" + std::to_string(1 + rnd(x, 40)) : std::string("5"));
        cfs.push_back(e);
      }
      t.d.SetCondFormats(sh, cfs);
      if (rnd(x, 2)) {  // dynamic arrays beside the list, one of them blocked now and then, and what reads them
        const uint32_t r0 = rnd(x, 30);
        t.d.SetInput(sh, r0, 25, "=UNIQUE(A1:A" + std::to_string(5 + rnd(x, 30)) + ")");
        t.d.SetInput(sh, rnd(x, 30), 26, "=SEQUENCE(" + std::to_string(2 + rnd(x, 6)) + ")");
        if (rnd(x, 3) == 0) t.d.SetInput(sh, std::min(39u, r0 + 2), 25, "7");
        t.d.SetInput(sh, rnd(x, 40), 28, "=SUM(Z1:AA45)");
        t.d.SetInput(sh, rnd(x, 40), 28, "=COUNT(" + std::string("Z") + std::to_string(r0 + 1) + "#)");
      }
      const bool table = rnd(x, 2) != 0;
      uint32_t head = 0;
      if (table) {  // beside the cells above, formulas that read it by name in it and on the other sheet
        const uint32_t r0 = rnd(x, 8), r1 = 25 + rnd(x, 12);
        for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, r0, 20 + c, std::string(1, static_cast<char>('p' + c)));
        for (uint32_t r = r0 + 1; r <= r1; ++r) t.d.SetInput(sh, r, 20, std::to_string(r));
        head = r0;
        const uint32_t id = t.d.AddTable(sh, Rect{r0, 20, r1, 22}, true, "");
        REQUIRE(id != 0);
        REQUIRE(t.d.RenameTable(sh, id, "Held"));
        for (uint32_t r = r0 + 1; r <= r1; ++r) t.d.SetInput(sh, r, 21, "=[@p]*2");
        if (rnd(x, 2)) t.d.UpdateTable(sh, id, [](yc::model::Table& tb) { tb.totals = true; });
        t.d.SetInput(other, 0, 5, "=SUM(Held[q])");
        t.d.SetInput(other, 1, 5, "=ROWS(Held)");
      }
      auto& ps = t.d.wb_mut().sheets[0].mut().page_setup.mut();
      ps.has_area = true;
      ps.area = Rect{rnd(x, 10), 0, 15 + rnd(x, 20), 6};
      ps.row_breaks = {5 + rnd(x, 5), 14 + rnd(x, 6), 30 + rnd(x, 6)};
      if (rnd(x, 2) && !table) t.d.SetAutoFilter(sh, Rect{rnd(x, 4), 0, 30 + rnd(x, 9), 3});
      if (rnd(x, 3) == 0) t.d.GroupOutline(sh, true, 8 + rnd(x, 5), 16 + rnd(x, 8), true);
      t.d.Recalc();
      std::vector<Rect> runs;
      for (uint32_t r = rnd(x, 6); r < 40;) {
        const uint32_t z = r + rnd(x, 4);
        // (rows with a table's headers are refused: all of them together, only that run one at a time)
        if (!table || head < r || head > z) runs.push_back(Rect{r, 0, z, 16383});
        r = z + 1 + rnd(x, 7);
      }
      return runs;
    };
    for (const bool insert : {false, true}) {
      yctest::Doc a, b;
      const std::vector<Rect> runs = build(a);
      build(b);
      INFO("seed " << seed << (insert ? " inserted" : " deleted"));
      REQUIRE(diff(a, b) == "");
      a.d.Begin("Delete");
      std::vector<uint32_t> at;
      for (const Rect& r : runs) at.push_back(r.r0);
      const int origin = static_cast<int>(seed % 3) - 1;  // no neighbor's formats, the row above's, the row below's
      if (insert) a.d.InsertRowsAt(a.sheet(), at, origin);
      else a.d.DeleteRowRuns(a.sheet(), runs);
      a.d.Commit();
      b.d.Begin("Delete");
      for (size_t i = runs.size(); i-- > 0;) {
        if (insert) b.d.InsertRows(b.sheet(), at[i], 1, origin);
        else b.d.DeleteRows(b.sheet(), runs[i].r0, static_cast<uint32_t>(runs[i].Rows()));
      }
      b.d.Commit();
      a.d.Recalc();
      b.d.Recalc();
      REQUIRE(*a.d.wb().names == *b.d.wb().names);
      const yc::model::Sheet &sa = *a.d.S(a.sheet()), &sb = *b.d.S(b.sheet());
      REQUIRE(*sa.page_setup == *sb.page_setup);
      const auto rules = [](const yc::model::Sheet& s) {
        std::string out;
        for (const auto& v : *s.validations) {
          for (const Rect& r : v.ranges) out += yc::core::CellA1(r.r0, r.c0) + ":" + yc::core::CellA1(r.r1, r.c1) + " ";
          out += v.formula1 + " | " + v.formula2 + "\n";
        }
        return out;
      };
      REQUIRE(rules(sa) == rules(sb));
      REQUIRE(*sa.cond_formats == *sb.cond_formats);
      REQUIRE(*sa.tables == *sb.tables);
      REQUIRE(sa.autofilter->on == sb.autofilter->on);
      REQUIRE(sa.autofilter->range == sb.autofilter->range);
      REQUIRE(sa.autofilter->base_end == sb.autofilter->base_end);
      REQUIRE(sa.autofilter->fixed_end == sb.autofilter->fixed_end);
      REQUIRE(sa.outline_last_row == sb.outline_last_row);
      REQUIRE(sa.row_limit == sb.row_limit);
      REQUIRE(sa.has_fill_record == sb.has_fill_record);
      REQUIRE(sa.fill_record == sb.fill_record);
      REQUIRE(yc::engine::LastCell(sa).row == yc::engine::LastCell(sb).row);
      const auto dims = [](const yc::model::Sheet& s) {
        std::string out;
        for (const auto& e : s.rows->Entries()) out += std::to_string(e.index) + "=" + std::to_string(e.size) + "/" + std::to_string(e.saved) + " ";
        for (const auto& [i, l] : s.rows->Levels()) out += "L" + std::to_string(i) + "=" + std::to_string(l) + " ";
        for (const auto& [i, l] : *s.row_styles) out += "S" + std::to_string(i) + "=" + std::to_string(l) + " ";
        return out;
      };
      REQUIRE(dims(sa) == dims(sb));
      REQUIRE(diff(a, b) == "");
      a.d.Undo();
      b.d.Undo();
      REQUIRE(diff(a, b) == "");
    }
  }
}

TEST_CASE("A rule whose first cell goes with other rows reads as the first cell left reads it (feature walk f37-20)") {
  // Excel 16 (measured 2026-12-22): validation on K5:K10, two rows deleted together
  struct Case {
    const char* formula;
    std::vector<uint32_t> rows;
    const char* first;
    const char* want;
  };
  const Case cases[] = {{"=$A7", {5, 8}, "K5", "=#REF!"}, {"=$A6", {5, 6, 8}, "K5", "=#REF!"}, {"=$A8", {5, 9}, "K5", "=#REF!"}, {"=$A3", {5, 3}, "K4", "=$A3"}, {"=$A3", {4, 5, 8}, "K4", "=#REF!"}};
  for (const Case& c : cases) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    for (int r = 1; r <= 20; ++r) t.Set(("A" + std::to_string(r)).c_str(), "1");
    yc::model::DvRule dv;
    dv.type = yc::model::DvType::WholeNumber;
    dv.formula1 = c.formula;
    dv.formula2 = "9";
    t.d.SetValidation(sh, yctest::Doc::Range("K5:K10"), dv);
    std::vector<Rect> runs;
    for (const uint32_t r : c.rows) runs.push_back(Rect{r - 1, 0, r - 1, 16383});
    t.d.DeleteRowRuns(sh, runs);
    INFO(c.formula << " " << c.rows.size());
    REQUIRE(t.d.S(sh)->validations->size() == 1);
    const auto& got = t.d.S(sh)->validations->front();
    CHECK(yc::core::CellA1(got.ranges[0].r0, got.ranges[0].c0) == c.first);
    CHECK(got.formula1 == c.want);
  }
}

TEST_CASE("Formulas over a million rows of eight columns are calculated (feature walk f37-26)") {
  // Excel 16 (measured 2026-12-22): 30,000,000 cells too; past 4,000,000 every array was #NUM!
  yctest::Doc t;
  t.d.SetValues(t.sheet(), Rect{0, 0, 999999, 7}, std::vector<yc::core::Value>(8000000, yc::core::Value::Number(1)));
  CHECK(t.Eval("SUMPRODUCT((A1:E1000000>0)*1)") == "5000000");
  CHECK(t.Eval("SUM(FILTER(A1:H1000000,A1:A1000000=1))") == "8000000");
  CHECK(t.Eval("SUM(SEQUENCE(1000000,8,1,0))") == "8000000");
  CHECK(t.Eval("ROWS(SORT(A1:H1000000))") == "1000000");
}

TEST_CASE("A few formulas that each read a long list are calculated side by side (feature walk f37-27)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.SetValues(sh, Rect{0, 0, 299999, 0}, std::vector<yc::core::Value>(300000, yc::core::Value::Number(3)));
  t.d.Begin("Enter");
  for (int i = 0; i < 20; ++i) t.d.SetInput(sh, static_cast<uint32_t>(i), 2, "=COUNTIF(A:A,ROW())+SUM(D$1:D$2)");
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.N("C3") == 300000);
  CHECK(t.N("C4") == 0);
  if (yc::core::WorkerCount() > 1) CHECK(t.d.last_stats().parallel == 20);
  // a few cheap ones aren't worth the threads
  t.Set("D1", "5");
  t.Set("F1", "=D1+1");
  t.Set("F2", "=D1+2");
  t.Set("D1", "6");
  CHECK(t.N("C4") == 6);
  CHECK(t.N("F2") == 8);
}

TEST_CASE("Hiding rows calculates only what asks which rows are hidden (feature walk f37-28)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 6; ++r) t.Set(("A" + std::to_string(r)).c_str(), "1");
  yc::model::NameDef shown;
  shown.name = "Shown";
  shown.refers_to = "SUBTOTAL(109,Sheet1!$A$1:$A$6)";
  REQUIRE(t.d.DefineName(shown));
  t.Set("C1", "=SUBTOTAL(109,A1:A6)");
  t.Set("C2", "=AGGREGATE(9,5,A1:A6)");
  t.Set("C3", "=Shown*1");
  t.Set("C4", "=C1*2");
  for (int r = 1; r <= 9; ++r) t.Set(("D" + std::to_string(r)).c_str(), "=SUM(A$1:A$6)");
  t.d.Begin("Hide");
  t.d.HideRows(sh, 1, 2, true);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.last_stats().evaluated == 4);
  for (const char* c : {"C1", "C2", "C3"}) CHECK(t.N(c) == 4);
  CHECK(t.N("C4") == 8);
  CHECK(t.N("D9") == 6);
  t.d.Undo();
  t.d.Recalc();
  for (const char* c : {"C1", "C2", "C3"}) CHECK(t.N(c) == 6);
}

TEST_CASE("The changed cells answer for a range as looking at each cell does (feature walk f37-31)") {
  std::mt19937 rng(37);
  const auto pick = [&](uint32_t n) { return static_cast<uint32_t>(rng() % n); };
  for (int round = 0; round < 60; ++round) {
    yc::engine::ChangedCells ch;
    std::set<std::pair<uint32_t, uint32_t>> cells;
    const uint32_t rows = round % 2 ? 700 : 5000, cols = round % 3 ? 40 : 6;
    for (uint32_t i = 0, n = 1 + pick(30); i < n; ++i) {
      const uint32_t r = pick(rows), c = pick(cols);
      ch.Add(1, r, c);
      cells.emplace(r, c);
    }
    ch.Finish();
    for (int i = 0; i < 20; ++i) {  // found while it is queried
      const uint32_t r = pick(rows), c = pick(cols);
      if (ch.Mark(1, r, c)) cells.emplace(r, c);
    }
    for (int i = 0; i < 400; ++i) {
      Rect a{pick(rows), pick(cols), pick(rows), pick(cols)};
      if (a.r0 > a.r1) std::swap(a.r0, a.r1);
      if (a.c0 > a.c1) std::swap(a.c0, a.c1);
      if (i % 4 == 0) a.c1 = a.c0;
      if (i % 5 == 0) a.r1 = std::min(a.r0 + 20, rows);
      const bool want = std::any_of(cells.begin(), cells.end(), [&](const auto& p) { return a.Contains(p.first, p.second); });
      REQUIRE(ch.AnyIn(1, a) == want);
      REQUIRE_FALSE(ch.AnyIn(2, a));
    }
  }
}

TEST_CASE("Formulas entered beside a long column of running sums take a moment (feature walk f37-31)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.SetValues(sh, Rect{0, 3, 59999, 3}, std::vector<yc::core::Value>(60000, yc::core::Value::Number(1)));
  std::string err;
  t.d.Begin("Enter");
  t.d.SetFormula(sh, 0, 5, "SUM(D$1:D1)", &err);
  t.d.Commit();
  t.d.FillDown(sh, Rect{0, 5, 59999, 5});
  t.d.Recalc();
  REQUIRE(t.N("F60000") == 60000);
  const auto start = std::chrono::steady_clock::now();
  for (int i = 0; i < 10; ++i) {
    t.d.SetFormula(sh, 0, 6, "D1+" + std::to_string(i), &err);
    t.d.FillDown(sh, Rect{0, 6, 59999, 6});
    t.d.Recalc();
  }
  CHECK(t.N("G60000") == 10);
  // 1 s a step before
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - start).count() < Limit(4));
}

TEST_CASE("Subtotal over a list nobody sorted, a total under every row, takes a moment (feature walk f37-41)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet(), n = 20000;
  std::vector<yc::core::Value> v;
  for (uint32_t r = 0; r <= n; ++r) {
    v.push_back(r ? yc::core::Value::String(r % 2 ? "AAPL" : "MSFT") : yc::core::Value::String("Name"));
    v.push_back(r ? yc::core::Value::Number(r) : yc::core::Value::String("Qty"));
  }
  t.d.SetValues(sh, Rect{0, 0, n, 1}, v);
  const auto start = std::chrono::steady_clock::now();
  std::string err;
  t.d.Begin("Subtotal");
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, n, 1}, 0, 9, {1}, true, false, true, &err));
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.F("B3") == "=SUBTOTAL(9,B2:B2)");
  CHECK(t.F(("B" + std::to_string(2 * n + 1)).c_str()) == "=SUBTOTAL(9,B" + std::to_string(2 * n) + ":B" + std::to_string(2 * n) + ")");
  CHECK(t.N(("B" + std::to_string(2 * n + 2)).c_str()) == n * (n + 1.0) / 2);
  t.d.Begin("Remove");
  CHECK(t.d.RemoveSubtotal(sh, Rect{0, 0, 2 * n + 1, 1}, false) == n + 1);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.N(("B" + std::to_string(n + 1)).c_str()) == n);
  // 33 s and 80 s before
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - start).count() < Limit(6));
}

TEST_CASE("A cell typed far away and cleared leaves whole rows and columns as large as the data for what copies them") {
  // the used range only grows, and keeps what Excel's last cell keeps: a cell typed in XFD3 by mistake and cleared left
  // every whole row 16,384 cells wide for what copies, charts or fills it. 200 rows copied held 500 MB, 5,000 were
  // refused as too large
  using yc::core::CellPos;
  for (const int how : {0, 1, 2}) {  // cleared, taken back with Undo, typed far down
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    std::vector<yc::core::Value> v;
    for (uint32_t r = 0; r < 300; ++r) {
      for (uint32_t c = 0; c < 3; ++c) v.push_back(yc::core::Value::Number(r * 3 + c));
    }
    t.d.SetValues(sh, Rect{0, 0, 299, 2}, v);
    const uint32_t far_r = how == 2 ? 1048575 : 2, far_c = how == 2 ? 1 : yc::core::kMaxCols - 1;
    t.d.Begin("Typing");
    REQUIRE(t.d.SetInput(sh, far_r, far_c, "x"));
    t.d.Commit();
    if (how == 1) {
      REQUIRE(t.d.Undo());
    } else {
      t.d.Begin("Clear");
      t.d.ClearContents(sh, Rect::Cell(far_r, far_c));
      t.d.Commit();
    }
    INFO("case " << how);
    const Rect used{0, 0, std::max<uint32_t>(299, far_r), std::max<uint32_t>(2, far_c)};
    CHECK(t.d.S(sh)->used == used);  // as Excel's last cell: Ctrl+End goes as far, and a filter's list reads it
    CHECK(yc::engine::LastCell(*t.d.S(sh)) == CellPos{used.r1, used.c1});
    const Rect whole_rows{49, 0, 248, yc::core::kMaxCols - 1}, whole_cols{0, 0, t.d.S(sh)->row_limit - 1, 1};
    const auto rows = t.d.CopyShown(sh, whole_rows);  // a person's copy of 200 whole rows
    CHECK(rows.rows == 200);
    CHECK(rows.cols == 3);
    CHECK(rows.cut_down);  // still whole rows for a paste
    const auto cols = t.d.CopyCut(sh, whole_cols);  // and a cut of two whole columns
    CHECK(cols.rows == 300);
    CHECK(cols.cols == 2);
    CHECK(t.d.CopyCellCount(sh, whole_rows) == 600);
    // the engine's own copies (a sort, a fill) are cut as they were: what calls them counts on it
    CHECK(t.d.Copy(sh, whole_rows).cols == used.c1 + 1);
    CHECK(yc::engine::CutToUsed(*t.d.S(sh), Rect{0, 0, t.d.S(sh)->row_limit - 1, yc::core::kMaxCols - 1}) == Rect{0, 0, 299, 2});
    // a few rows stay as the used range has them (nothing to gain), and a cell that holds something is always inside
    CHECK(yc::engine::CutToUsed(*t.d.S(sh), Rect{1, 0, 3, yc::core::kMaxCols - 1}) == Rect{1, 0, 3, used.c1});
    REQUIRE(t.Set("XFD250", "end"));
    CHECK(t.d.CopyShown(sh, Rect{49, 0, 249, yc::core::kMaxCols - 1}).cols == yc::core::kMaxCols);
  }
}

namespace {
// a list A1:C<n + 1> (Side, Qty and Amount = Qty * 2) whose filter shows the rows of `side`, with what reads it beside it
void FilteredList(yctest::Doc& t, uint32_t n, const char* side) {
  const uint32_t sh = t.sheet();
  std::vector<yc::core::Value> v;
  for (uint32_t r = 0; r <= n; ++r) {
    v.push_back(yc::core::Value::String(r == 0 ? "Side" : (r * 7 + r / 3) % 3 == 0 ? "Buy" : (r * 7 + r / 3) % 3 == 1 ? "Sell" : "Hold"));
    v.push_back(r ? yc::core::Value::Number(r) : yc::core::Value::String("Qty"));
  }
  t.d.SetValues(sh, Rect{0, 0, n, 1}, v);
  t.Set("C1", "Amount");
  std::string err;
  REQUIRE(t.d.SetFormula(sh, 1, 2, "B2*2", &err));
  t.d.FillDown(sh, Rect{1, 2, n, 2});
  REQUIRE(t.d.SetFormula(sh, 0, 4, "SUM(B2:B" + std::to_string(n + 1) + ")", &err));  // E1 reads the column's cells
  REQUIRE(t.d.SetFormula(sh, 1, 4, "B5+B9", &err));                                    // and two of them
  REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, n, 2}));
  yc::model::FilterColumn fc;
  fc.kind = 1;
  fc.values = {side};
  fc.blanks = false;
  t.d.SetFilterColumn(sh, fc);
  t.d.Recalc();
}
}  // namespace

TEST_CASE("Sizes set over runs of lines are what a line at a time gives") {
  std::mt19937 rng(11);
  for (int round = 0; round < 60; ++round) {
    DimIndex one(20), all(20);
    for (int k = 0; k < 40; ++k) {  // what the lines hold already: sizes of their own, hidden lines, lines set back
      const int64_t at = rng() % 300;
      const int kind = static_cast<int>(rng() % 4);
      for (DimIndex* d : {&one, &all}) {
        if (kind == 0) d->Set(at, 35);
        else if (kind == 1) d->Hide(at, true);
        else if (kind == 2) d->Set(at, 35), d->Hide(at, true);
        else d->Set(at, 35), d->Set(at, 20);
      }
    }
    std::vector<std::pair<int64_t, int64_t>> runs;
    for (int64_t at = static_cast<int64_t>(rng() % 6); at < 290; at += 2 + static_cast<int64_t>(rng() % 9)) {
      const int64_t last = at + static_cast<int64_t>(rng() % 5);
      runs.emplace_back(at, last);
      at = last;
    }
    const int32_t size = std::array<int32_t, 4>{20, 27, 0, 35}[round % 4];  // the default size, another, none, the old one
    for (const auto& [a, b] : runs) {
      for (int64_t i = a; i <= b; ++i) one.Set(i, size);
    }
    all.SetRuns(runs, size);
    if (round % 3 != 0) {  // and hidden or shown over other runs, long ones too
      std::vector<std::pair<int64_t, int64_t>> lines;
      for (int64_t at = static_cast<int64_t>(rng() % 20); at < 280; at += 3 + static_cast<int64_t>(rng() % 40)) {
        const int64_t last = std::min<int64_t>(299, at + static_cast<int64_t>(rng() % 90));
        lines.emplace_back(at, last);
        at = last;
      }
      for (const bool hide : {round % 3 == 1, round % 2 == 0}) {
        for (const auto& [a, b] : lines) {
          for (int64_t i = a; i <= b; ++i) one.Hide(i, hide);
        }
        all.HideRuns(lines, hide);
      }
    }
    INFO("round " << round << ", size " << size);
    bool same = one.custom_count() == all.custom_count();
    for (int64_t i = 0; i < 310 && same; ++i) {
      same = one.Size(i) == all.Size(i) && one.IsCustom(i) == all.IsCustom(i) && one.Offset(i) == all.Offset(i);
      if (same) {  // shown again, a line has the size it had before it was hidden
        DimIndex x = one, y = all;
        x.Hide(i, false);
        y.Hide(i, false);
        same = x.Size(i) == y.Size(i);
      }
    }
    CHECK(same);
  }
  // the rows a filter shows of a long list, among the rows it hides
  DimIndex d(20);
  std::vector<std::pair<int64_t, int64_t>> runs;
  for (int64_t r = 1; r < 300000; ++r) {
    if (r % 5 == 0 || r % 5 == 3) d.Hide(r, true);
    else if (!runs.empty() && runs.back().second + 1 == r) runs.back().second = r;
    else runs.emplace_back(r, r);
  }
  const auto t0 = std::chrono::steady_clock::now();
  d.SetRuns(runs, 24);
  CHECK(Seconds(t0) < Limit(0.5));  // a line at a time: 5 s
  CHECK(d.Size(1) == 24);
  CHECK(d.Size(3) == 0);
  CHECK(d.Size(299999) == 24);
  CHECK(d.custom_count() == 299999);
}

TEST_CASE("A filter that goes with its header row shows its rows to what counts the rows shown") {
  // rows deleted through a filter's header row take the filter away, and the rows it hid are shown: SUBTOTAL and
  // AGGREGATE over them kept what they gave while the rows were hidden, and so did what read those
  for (const bool cells : {false, true}) {  // whole rows deleted, or the header's cells with a shift up
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "Side");
    t.Set("B1", "Qty");
    for (int r = 2; r <= 9; ++r) {
      t.Set(("A" + std::to_string(r)).c_str(), r % 2 ? "Buy" : "Sell");
      t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r));
    }
    t.Set("D3", "=SUBTOTAL(109,B3:B10)");
    t.Set("D4", "=AGGREGATE(9,5,B3:B10)");
    t.Set("D5", "=D3+D4");        // what reads them
    t.Set("D6", "=SUM(B3:B10)");  // whatever is hidden
    REQUIRE(t.d.SetAutoFilter(sh, Rect{0, 0, 8, 1}));
    yc::model::FilterColumn fc;
    fc.kind = 1;
    fc.values = {"Buy"};
    fc.blanks = false;
    t.d.SetFilterColumn(sh, fc);
    t.d.Recalc();
    REQUIRE(t.d.S(sh)->rows->IsHidden(1));
    CHECK(t.N("D3") == 3 + 5 + 7 + 9);
    CHECK(t.N("D5") == 2 * (3 + 5 + 7 + 9));
    t.d.Begin("Delete");
    if (cells) t.d.DeleteCells(sh, Rect{0, 0, 0, 1}, true);
    else t.d.DeleteRows(sh, 0, 1);
    t.d.Commit();
    t.d.Recalc();
    INFO((cells ? "cells" : "rows"));
    REQUIRE_FALSE(t.d.S(sh)->autofilter->on);
    for (uint32_t r = 0; r < 12; ++r) CHECK_FALSE(t.d.S(sh)->rows->IsHidden(r));
    // (the formulas beside the list moved up with the rows, or stayed where the cells alone moved)
    const std::string at = cells ? "D3" : "D2";
    const std::string both = cells ? "D5" : "D4";
    const double seen = 3 + 4 + 5 + 6 + 7 + 8 + 9;  // (the range follows the cells it read: every row of them now)
    CHECK(t.N(at.c_str()) == seen);
    CHECK(t.N(both.c_str()) == 2 * seen);
    const std::string shown = t.T("D2") + " " + t.T("D3") + " " + t.T("D4") + " " + t.T("D5") + " " + t.T("D6");
    t.d.RebuildAll(true);
    t.d.Recalc();
    CHECK(t.T("D2") + " " + t.T("D3") + " " + t.T("D4") + " " + t.T("D5") + " " + t.T("D6") == shown);
    REQUIRE(t.d.Undo());
    t.d.Recalc();
    CHECK(t.d.S(sh)->autofilter->on);
    CHECK(t.N("D3") == 3 + 5 + 7 + 9);
    CHECK(t.N("D5") == 2 * (3 + 5 + 7 + 9));
  }
}

TEST_CASE("The rows a filter shows take a height, values and a formula, and are deleted, as a run at a time") {
  // from Python each run of shown rows was a request, or a shift of every row under it: on a list of 300,000 rows a
  // value took 10 s, a height 10 s, 200 rows deleted 20 s
  for (const char* side : {"Buy", "Hold"}) {
    yctest::Doc one, all;
    const uint32_t n = 60, sa = one.sheet(), sb = all.sheet();
    FilteredList(one, n, side);
    FilteredList(all, n, side);
    const std::vector<Rect> shown = yc::engine::FilterShownRuns(*one.d.S(sa), {Rect{4, 0, 40, 2}});
    REQUIRE(shown.size() > 5);
    INFO(side);
    // heights
    std::vector<std::pair<uint32_t, uint32_t>> lines;
    for (const Rect& r : shown) {
      one.d.SetRowHeight(sa, r.r0, r.r1, 31);
      lines.emplace_back(r.r0, r.r1);
    }
    all.d.SetRowHeights(sb, lines, 31);
    CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(one.d.wb()));
    CHECK(all.d.S(sb)->rows->Size(shown[1].r0) == 31);
    CHECK(all.d.S(sb)->rows->IsHidden(shown[0].r1 + 1));  // the rows between stay hidden
    // rows fitted together (a bigger font's): each as one at a time, hidden rows left hidden, the last height of a row
    std::vector<std::pair<uint32_t, int32_t>> fit;
    for (uint32_t r = 2; r <= 58; ++r) fit.emplace_back(r, r % 4 == 0 ? 40 : 26);
    fit.emplace_back(7, 33);
    one.d.Begin("Font Size");
    for (const auto& [row, px] : fit) one.d.FitRowHeight(sa, row, px);
    one.d.Commit();
    all.d.Begin("Font Size");
    all.d.FitRowHeights(sb, fit);
    all.d.Commit();
    CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(one.d.wb()));
    CHECK(all.d.S(sb)->rows->Size(7) == (all.d.S(sb)->rows->IsHidden(7) ? 0 : 33));
    REQUIRE(all.d.Undo());
    REQUIRE(one.d.Undo());
    CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(one.d.wb()));
    CHECK(all.d.S(sb)->rows->Size(shown[1].r0) == 31);
    // whole rows deleted by their cells: every run in one shift
    one.d.Begin("Delete");
    for (size_t i = shown.size(); i-- > 0;) one.d.DeleteRows(sa, shown[i].r0, static_cast<uint32_t>(shown[i].Rows()));
    one.d.Commit();
    one.d.Recalc();
    all.d.Begin("Delete");
    all.d.DeleteCellsShown(sb, Rect{4, 0, 40, 2}, true);
    all.d.Commit();
    all.d.Recalc();
    CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(one.d.wb()));
    CHECK(all.d.S(sb)->autofilter->range == one.d.S(sa)->autofilter->range);
    REQUIRE(all.d.Undo());
    yctest::Doc fresh;
    FilteredList(fresh, n, side);
    for (const auto& [a, b] : lines) fresh.d.SetRowHeight(fresh.sheet(), a, b, 31);
    CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(fresh.d.wb()));
  }
  // and a long list in a moment: 200 rows of 120,000, a third of them shown
  yctest::Doc t;
  const uint32_t n = 120000, sh = t.sheet();
  FilteredList(t, n, "Buy");
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Delete");
  t.d.DeleteCellsShown(sh, Rect{49, 0, 248, 2}, true);
  t.d.Commit();
  t.d.Recalc();
  CHECK(Seconds(t0) < Limit(2.0));  // a run at a time: 8 s
  std::vector<std::pair<uint32_t, uint32_t>> lines;
  for (const Rect& r : yc::engine::FilterShownRuns(*t.d.S(sh), {Rect{1, 0, n, 0}})) lines.emplace_back(r.r0, r.r1);
  REQUIRE(lines.size() > 30000);
  const auto t1 = std::chrono::steady_clock::now();
  t.d.SetRowHeights(sh, lines, 31);
  CHECK(Seconds(t1) < Limit(1.0));
  CHECK(t.d.S(sh)->rows->Size(lines[5].first) == 31);
  std::vector<std::pair<uint32_t, int32_t>> fit;
  for (const auto& [a, b] : lines) {
    for (uint32_t r = a; r <= b; ++r) fit.emplace_back(r, 26);
  }
  const auto t2 = std::chrono::steady_clock::now();
  t.d.Begin("Font Size");
  t.d.FitRowHeights(sh, fit);
  t.d.Commit();
  CHECK(Seconds(t2) < Limit(1.0));  // a row at a time: 20 s
  CHECK(t.d.S(sh)->rows->Size(lines[5].first) == 26);
  CHECK(t.d.S(sh)->rows->IsHidden(lines[5].second + 1));
}

TEST_CASE("Several runs of rows written beside a table at once grow nothing, one run grows it") {
  // Excel 16 (measured through Range.Value 2026-12-27): D2:D9 = 5 beside A1:C9 grows the table, also where its filter
  // shows one run of rows; D2,D5 and D2:D3,D6:D7 don't, nor D2:D4 where the filter hides row 3. YCGrid asked each
  // run on its own: Ctrl+Enter over a column beside a filtered table of 300,000 rows took 27 s
  const auto written = [](yctest::Doc& t, const std::vector<Rect>& runs) {
    t.d.defer_table_growth = true;  // as an entry over several areas writes them
    for (const Rect& r : runs) t.d.SetValues(t.sheet(), r, std::vector<yc::core::Value>(r.Count(), yc::core::Value::Number(5)));
    t.d.DropDeferredGrowth();
    t.d.NoteDeferredWrite(t.sheet(), runs);
    t.d.GrowDeferredTables();
    return t.d.S(t.sheet())->tables->front().range;
  };
  struct Case {
    std::vector<Rect> runs;
    uint32_t last_col;
  };
  for (const Case& c : {Case{{Rect{1, 3, 8, 3}}, 3}, Case{{Rect{3, 3, 4, 3}}, 3}, Case{{Rect{1, 3, 1, 3}, Rect{1, 3, 8, 3}}, 3},  // one run (the active cell noted apart)
                        Case{{Rect{1, 3, 1, 3}, Rect{4, 3, 4, 3}}, 2}, Case{{Rect{1, 3, 2, 3}, Rect{5, 3, 6, 3}}, 2},
                        Case{{Rect{1, 3, 1, 3}, Rect{3, 3, 4, 3}, Rect{6, 3, 7, 3}}, 2}}) {
    yctest::Doc t;
    std::vector<yc::core::Value> v;
    for (uint32_t r = 0; r < 9; ++r) {
      for (uint32_t k = 0; k < 3; ++k) v.push_back(r ? yc::core::Value::Number(r * 10 + k) : yc::core::Value::String(std::string(1, static_cast<char>('a' + k))));
    }
    t.d.SetValues(t.sheet(), Rect{0, 0, 8, 2}, v);
    REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 0, 8, 2}, true, "") != 0);
    INFO(c.runs.size() << " runs from row " << c.runs.front().r0 + 1);
    CHECK(written(t, c.runs) == Rect{0, 0, 8, c.last_col});
  }
  // the runs a filter leaves of a column beside a long table: asked once, not once a run
  yctest::Doc t;
  const uint32_t n = 60000;
  std::vector<yc::core::Value> v;
  for (uint32_t r = 0; r <= n; ++r) {
    v.push_back(r ? yc::core::Value::Number(r) : yc::core::Value::String("a"));
    v.push_back(r ? yc::core::Value::Number(r % 7) : yc::core::Value::String("b"));
  }
  t.d.SetValues(t.sheet(), Rect{0, 0, n, 1}, v);
  REQUIRE(t.d.AddTable(t.sheet(), Rect{0, 0, n, 1}, true, "") != 0);
  std::vector<Rect> runs;
  for (uint32_t r = 1; r + 1 <= n; r += 5) runs.push_back(Rect{r, 2, r + 1, 2});
  const auto t0 = std::chrono::steady_clock::now();
  CHECK(written(t, runs) == Rect{0, 0, n, 1});
  CHECK(Seconds(t0) < Limit(1.0));  // 4 s
}

TEST_CASE("Cells cleared one run at a time under a running total ask for its formulas once") {
  // Delete over the rows a filter shows: the readers of the first 64 runs were looked for run by run, and under a
  // running total each cell has the whole column's: 64 times 300,000 of them, 5 s
  yctest::Doc t;
  const uint32_t n = 150000, sh = t.sheet();
  std::vector<yc::core::Value> v(n);
  for (uint32_t r = 0; r < n; ++r) v[r] = yc::core::Value::Number(r % 9);
  t.d.SetValues(sh, Rect{1, 0, n, 0}, v);
  std::string err;
  REQUIRE(t.d.SetFormula(sh, 1, 1, "SUM(A$2:A2)", &err));
  t.d.FillDown(sh, Rect{1, 1, n, 1});
  t.d.Recalc();
  double all = 0;
  for (uint32_t r = 0; r < n; ++r) all += r % 9;
  REQUIRE(t.N(("B" + std::to_string(n + 1)).c_str()) == all);
  const auto t0 = std::chrono::steady_clock::now();
  t.d.Begin("Clear");
  for (uint32_t r = 1; r + 1 <= n; r += 5) t.d.ClearContents(sh, Rect{r, 0, r + 1, 0});
  t.d.Commit();
  CHECK(Seconds(t0) < Limit(0.5));  // 64 runs' readers one by one: 1.2 s
  t.d.Recalc();
  double left = 0;
  for (uint32_t r = 0; r < n; ++r) left += (r % 5 == 0 || r % 5 == 1) ? 0 : r % 9;
  CHECK(t.N(("B" + std::to_string(n + 1)).c_str()) == left);
  CHECK(t.N("B3") == 0);
  CHECK(t.N("B4") == 2);
}

namespace {
// a table A1:D<n + 1> (Name, Qty, Px and a calculated Amount), numbers beside it and a total under it that read it
uint32_t ListTable(yctest::Doc& t, uint32_t n, bool totals) {
  const uint32_t sh = t.sheet();
  std::vector<yc::core::Value> v;
  for (uint32_t r = 0; r <= n; ++r) {
    v.push_back(r ? yc::core::Value::String("S" + std::to_string(r % 7)) : yc::core::Value::String("Name"));
    v.push_back(r ? yc::core::Value::Number(r) : yc::core::Value::String("Qty"));
    v.push_back(r ? yc::core::Value::Number(1.5 + r % 9) : yc::core::Value::String("Px"));
    v.push_back(r ? yc::core::Value() : yc::core::Value::String("Amount"));
  }
  t.d.SetValues(sh, Rect{0, 0, n, 3}, v);
  std::string err;
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, n, 3}, true, "TableStyleMedium2", &err);
  REQUIRE(id != 0);
  REQUIRE(t.d.SetFormula(sh, 1, 3, "[@Qty]*[@Px]", &err));
  t.d.FillDown(sh, Rect{1, 3, n, 3});
  if (totals) REQUIRE(t.d.UpdateTable(sh, id, [](yc::model::Table& x) { x.totals = true; }));
  REQUIRE(t.d.SetFormula(sh, 2, 6, "SUM(B2:B" + std::to_string(n + 1) + ")", &err));  // G3 reads the column's cells
  REQUIRE(t.d.SetFormula(sh, 3, 6, "B4+B6", &err));                                    // and two of them
  t.d.Recalc();
  return id;
}
}  // namespace

TEST_CASE("Table rows inserted or deleted together are what one row at a time gives") {
  // the command did them one at a time; together they must leave the same table, formulas, formats and what reads them
  struct Case {
    bool insert, totals;
    uint32_t index, count;
  };
  for (const Case& c : {Case{true, false, 2, 3}, Case{true, false, 0, 4}, Case{true, true, 5, 2}, Case{true, false, 9, 5},
                        Case{false, false, 2, 3}, Case{false, false, 0, 4}, Case{false, true, 6, 4}, Case{false, false, 7, 3},
                        Case{false, false, 0, 10}, Case{false, true, 0, 10}, Case{false, false, 9, 1}, Case{true, true, 0, 1}}) {
    yctest::Doc one, all;
    const uint32_t ia = ListTable(one, 10, c.totals), ib = ListTable(all, 10, c.totals);
    one.d.Begin("rows");
    for (uint32_t k = 0; k < c.count; ++k) {
      // (as the command did: inserted above the first of them, deleted from the last one up)
      if (c.insert ? !one.d.TableInsertRow(one.sheet(), ia, c.index) : !one.d.TableDeleteRow(one.sheet(), ia, c.index + c.count - 1 - k)) break;
    }
    one.d.Commit();
    one.d.Recalc();
    all.d.Begin("rows");
    if (c.insert) all.d.TableInsertRows(all.sheet(), ib, c.index, c.count);
    else all.d.TableDeleteRows(all.sheet(), ib, c.index, c.count);
    all.d.Commit();
    all.d.Recalc();
    INFO((c.insert ? "insert " : "delete ") << c.count << " at " << c.index << (c.totals ? " with totals" : ""));
    CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(one.d.wb()));
    REQUIRE(all.d.Undo());
    yctest::Doc fresh;
    ListTable(fresh, 10, c.totals);
    CHECK(yc::io::ContentDump(all.d.wb()) == yc::io::ContentDump(fresh.d.wb()));
  }
}

TEST_CASE("Fifty rows of a long table are inserted and deleted in a moment") {
  // one at a time, each moved the rows under it and built again what reads the sheet: 50 rows of a 300,000-row table
  // took 25 s
  yctest::Doc t;
  const uint32_t n = 120000, id = ListTable(t, n, false), sh = t.sheet();
  const auto start = std::chrono::steady_clock::now();
  t.d.Begin("Delete Table Rows");
  REQUIRE(t.d.TableDeleteRows(sh, id, 100, 50));
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.TableById(sh, id)->Data().Rows() == n - 50);
  CHECK(t.N("B101") == 100);
  CHECK(t.N("B102") == 151);  // (data row 100 is the sheet's row 102)
  t.d.Begin("Insert Table Rows");
  REQUIRE(t.d.TableInsertRows(sh, id, 100, 50));
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.TableById(sh, id)->Data().Rows() == n);
  CHECK(t.T("B102").empty());
  CHECK(t.F("D102") == "=[@Qty]*[@Px]");  // the calculated column goes on in the new rows
  CHECK(t.T("B151").empty());
  CHECK(t.N("B152") == 151);
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - start).count() < Limit(2, 20));
}

TEST_CASE("The outline's level buttons take a long list's subtotals in a moment") {
  // the button for level 2 after Data > Subtotal: for each subtotal's group, the group around it was looked for again
  // through the whole outline (24 s for 300,000 rows under 3,000 subtotals)
  yctest::Doc t;
  const uint32_t sh = t.sheet(), n = 120000, per = 60, groups = n / per;
  std::vector<yc::core::Value> v;
  for (uint32_t r = 0; r <= n; ++r) {
    v.push_back(r ? yc::core::Value::String("S" + std::to_string((r - 1) / per)) : yc::core::Value::String("Name"));
    v.push_back(r ? yc::core::Value::Number(r) : yc::core::Value::String("Qty"));
  }
  t.d.SetValues(sh, Rect{0, 0, n, 1}, v);
  std::string err;
  t.d.Begin("Subtotal");
  REQUIRE(t.d.Subtotal(sh, Rect{0, 0, n, 1}, 0, 9, {1}, true, false, true, &err));
  t.d.Commit();
  const uint32_t total1 = per + 1, grand = n + groups + 1;  // the first group's total under its 60 rows, the grand total last
  REQUIRE(t.F(("B" + std::to_string(total1 + 1)).c_str()) == "=SUBTOTAL(9,B2:B61)");
  auto hidden = [&](uint32_t r) { return t.d.S(sh)->rows->IsHidden(r); };
  const auto start = std::chrono::steady_clock::now();
  t.d.Begin("Show Levels");
  t.d.ShowOutlineLevel(sh, true, 2);
  t.d.Commit();
  CHECK(hidden(1));
  CHECK(hidden(per));
  CHECK_FALSE(hidden(total1));
  CHECK(hidden(grand - 2));
  CHECK_FALSE(hidden(grand - 1));  // the last group's total
  CHECK_FALSE(hidden(grand));
  CHECK(t.d.S(sh)->rows->IsCollapsed(total1));
  t.d.Begin("Show Levels");
  t.d.ShowOutlineLevel(sh, true, 1);
  t.d.Commit();
  CHECK(hidden(total1));
  CHECK(hidden(grand - 1));
  CHECK_FALSE(hidden(grand));
  t.d.Begin("Show Levels");
  t.d.ShowOutlineLevel(sh, true, 2);
  t.d.Commit();
  CHECK(hidden(per));
  CHECK_FALSE(hidden(total1));
  t.d.Begin("Show Levels");
  t.d.ShowOutlineLevel(sh, true, 3);
  t.d.Commit();
  CHECK_FALSE(hidden(1));
  CHECK_FALSE(hidden(total1));
  CHECK_FALSE(t.d.S(sh)->rows->IsCollapsed(total1));
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - start).count() < Limit(1));  // 3 s before
  REQUIRE(t.d.Undo());
  CHECK(hidden(per));
}

TEST_CASE("A long line keeps every pixel column's first, lowest, highest and last point (feature walk f37-40)") {
  std::mt19937 rng(40);
  std::vector<double> x, y;
  double v = 100;
  for (int i = 0; i < 300000; ++i) {
    x.push_back(i + 1);
    v += (static_cast<double>(rng() % 2001) - 1000) / 10000;
    y.push_back(i > 1000 && i < 1100 ? std::nan("") : v);
  }
  const int n = static_cast<int>(x.size()), columns = 640;
  const std::vector<int> at = yc::engine::LinePixels(x.data(), y.data(), n, 0, 300001, columns);
  REQUIRE(at.size() > 640);
  CHECK(at.size() < 4 * 642 + 10);
  CHECK(std::is_sorted(at.begin(), at.end()));
  CHECK(std::adjacent_find(at.begin(), at.end()) == at.end());
  CHECK(at.front() == 0);
  CHECK(at.back() == n - 1);
  CHECK(std::count_if(at.begin(), at.end(), [&](int i) { return std::isnan(y[static_cast<size_t>(i)]); }) == 1);  // the gap stays one
  std::vector<double> low(642, 1e9), high(642, -1e9), low2 = low, high2 = high;
  const auto col = [&](int i) { return static_cast<size_t>((x[static_cast<size_t>(i)] - 0) * columns / 300001); };
  for (int i = 0; i < n; ++i) {
    const double q = y[static_cast<size_t>(i)];
    if (!std::isnan(q)) low[col(i)] = std::min(low[col(i)], q), high[col(i)] = std::max(high[col(i)], q);
  }
  for (const int i : at) {
    const double q = y[static_cast<size_t>(i)];
    if (!std::isnan(q)) low2[col(i)] = std::min(low2[col(i)], q), high2[col(i)] = std::max(high2[col(i)], q);
  }
  CHECK(low == low2);
  CHECK(high == high2);
  // short, or not going to the right: drawn as it is
  CHECK(yc::engine::LinePixels(x.data(), y.data(), 1000, 0, 1001, columns).empty());
  std::swap(x[5], x[50000]);
  CHECK(yc::engine::LinePixels(x.data(), y.data(), n, 0, 300001, columns).empty());
  // points on each other: the last of each cell
  const std::vector<int> top = yc::engine::PointPixels(10000, 99, 49, 10, [](int i, float* px, float* py) {
    *px = static_cast<float>(i % 100);
    *py = static_cast<float>(i / 100 % 50);
    return i != 9999;
  });
  CHECK(top.size() == 50);
  CHECK(top.back() == 9998);
}

TEST_CASE("Charts of parts and steps by the hundred thousand are laid out in a moment (feature walk f37-40)") {
  for (const auto type : {yc::model::ChartType::Treemap, yc::model::ChartType::Sunburst, yc::model::ChartType::Waterfall}) {
    yc::model::ChartObj ch;
    ch.type = type;
    ch.series.resize(1);
    yc::engine::ChartValues v;
    v.series.resize(1);
    for (int i = 0; i < 200000; ++i) {
      v.cats.push_back("item " + std::to_string(i));
      v.series[0].x.push_back(i + 1);
      v.series[0].y.push_back(type == yc::model::ChartType::Waterfall ? (i % 7 - 3) : 1 + i % 977);
    }
    v.points = 200000;
    yc::engine::ChartScene scene;
    const auto start = std::chrono::steady_clock::now();
    yc::engine::BuildChartScene(ch, v, 600, 360, 12, [](const std::string& s, float k) { return 6 * k * static_cast<float>(s.size()); }, &scene);
    INFO(static_cast<int>(type));
    CHECK(!scene.prims.empty());
    CHECK(scene.prims.size() < 12000);
    CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - start).count() < Limit(2));
  }
}

TEST_CASE("The outline's level over thousands of groups beside a formula column takes a moment (feature walk f37-43)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet(), n = 60000;
  t.d.SetValues(sh, Rect{0, 0, n - 1, 0}, std::vector<yc::core::Value>(n, yc::core::Value::Number(1)));
  std::string err;
  t.d.SetFormula(sh, 0, 1, "A1*2", &err);
  t.d.FillDown(sh, Rect{0, 1, n - 1, 1});
  t.Set("D1", "=SUBTOTAL(109,A:A)");
  t.d.Begin("Group");
  for (uint32_t r = 0; r + 20 < n; r += 20) t.d.GroupOutline(sh, true, r, r + 17, true);
  t.d.Commit();
  t.d.Recalc();
  const auto start = std::chrono::steady_clock::now();
  t.d.Begin("Level 1");
  t.d.ShowOutlineLevel(sh, true, 1);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.d.S(sh)->rows->IsHidden(0));
  CHECK_FALSE(t.d.S(sh)->rows->IsHidden(19));
  CHECK(t.N("D1") == 60000 - 2999 * 18);
  t.d.Begin("Level 2");
  t.d.ShowOutlineLevel(sh, true, 2);
  t.d.Commit();
  t.d.Recalc();
  CHECK(t.N("D1") == 60000);
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - start).count() < Limit(1.5));
}

TEST_CASE("Defining a name costs little beside sheets full of formulas that use none (feature walk f37-44)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet(), n = 1000000;
  std::string err;
  t.d.SetFormula(sh, 0, 1, "A1*2", &err);
  t.d.FillDown(sh, Rect{0, 1, n - 1, 1});
  t.Set("D1", "=Rate+1");
  t.Set("D2", "=Twice(4)");  // the name of a LAMBDA, as a function
  t.Set("D3", "=Outer(4)");
  t.d.Recalc();
  const auto start = std::chrono::steady_clock::now();
  for (int i = 0; i < 1000; ++i) REQUIRE(t.d.DefineName(yc::model::NameDef{"px_" + std::to_string(i), "Sheet1!$A$1", -1}, &err));
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - start).count() < Limit(1.5, 8));
  REQUIRE(t.d.DefineName(yc::model::NameDef{"Rate", "5", -1}, &err));
  CHECK(t.N("D1") == 6);
  REQUIRE(t.d.DefineName(yc::model::NameDef{"Twice", "=LAMBDA(x,x*2)", -1}, &err));
  CHECK(t.N("D2") == 8);
  REQUIRE(t.d.DefineName(yc::model::NameDef{"Outer", "=LAMBDA(x,Twice(x)+1)", -1}, &err));
  CHECK(t.N("D3") == 9);
  REQUIRE(t.d.DefineName(yc::model::NameDef{"Twice", "=LAMBDA(x,x*3)", -1}, &err));
  CHECK(t.N("D2") == 12);
  CHECK(t.N("D3") == 13);
}
