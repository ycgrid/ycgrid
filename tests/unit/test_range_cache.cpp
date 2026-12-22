// SPDX-License-Identifier: Apache-2.0
// What the formulas of a recalculation share of the long ranges they read (formula/range_cache.h): the same answers as
// reading the cells, in a moment.
#include <catch2/catch_test_macros.hpp>

#include "core/parallel.h"
#include "engine/document.h"
#include "io/xlsx.h"

#include <chrono>
#include <random>
#include <string>
#include <vector>

using yc::engine::Document;

namespace {

constexpr uint32_t kRows = 700;

// A: keys of every kind, B: numbers with gaps, C: symbols, D: formulas over B
void Data(Document& d, uint32_t sh, uint32_t seed) {
  std::mt19937 rng(seed);
  auto pick = [&](uint32_t n) { return static_cast<uint32_t>(rng() % n); };
  static const char* kTexts[] = {"AAPL", "aapl", "Msft", "BRK-B", "BRKB", "'7", "'007", "'1/2/2024", "\xC3\x89t\xC3\xA9", "\xC3\xA9t\xC3\xA9", "a*", "\xE5\x8F\xB0\xE7\xA9\x8D\xE9\x9B\xBB", " x", "TRUE", "'TRUE", "0", "-0"};
  for (uint32_t r = 0; r < kRows; ++r) {
    const std::string row = std::to_string(r + 1);
    const uint32_t k = pick(20);
    if (k < 9) d.SetInput(sh, r, 0, kTexts[pick(17)]);
    else if (k < 14) d.SetInput(sh, r, 0, std::to_string(pick(12)));
    else if (k < 15) d.SetInput(sh, r, 0, "=0.1*3");
    else if (k < 16) d.SetInput(sh, r, 0, "0.3");
    else if (k < 17) d.SetInput(sh, r, 0, seed % 3 == 0 && pick(9) == 0 ? "=1/0" : "=\"\"");
    else if (k < 19) d.SetInput(sh, r, 0, "ID" + std::to_string(pick(200)));
    if (pick(12)) d.SetInput(sh, r, 1, pick(15) ? std::to_string(static_cast<int>(pick(2000)) - 1000) + ".37" : "n/a");
    if (seed % 4 == 1 && pick(300) == 0) d.SetInput(sh, r, 1, "=NA()");
    if (pick(20)) d.SetInput(sh, r, 2, std::string(1, static_cast<char>('A' + pick(5))));
    d.SetInput(sh, r, 3, "=IF(ISNUMBER(B" + row + "),B" + row + "*2,\"\")");
  }
}

const std::vector<std::string>& Formulas() {
  static const std::vector<std::string> f = {
      "=COUNTIF($A$1:$A$700,A#)", "=COUNTIF(A$1:A#,A#)", "=COUNTIF(A:A,A#)", "=COUNTIF($A$1:$A$700,\"<>\"&A#)", "=COUNTIF($A$1:$A$700,\">=\"&A#)",
      "=COUNTIFS($A$1:$A$700,A#,$C$1:$C$700,C#)", "=COUNTIFS(C$1:C#,C#,B$1:B#,\">0\")", "=COUNTIFS(A:A,A#,C:C,\"<>\"&C#)",
      "=SUMIF($A$1:$A$700,A#,$B$1:$B$700)", "=SUMIF(C:C,C#,D:D)", "=SUMIF($C$1:$C$700,C#,$B$1)", "=SUMIF($B$1:$B$700,B#)",
      "=SUMIFS($B$1:$B$700,$C$1:$C$700,C#,$A$1:$A$700,A#)", "=SUMIFS(D$1:D#,C$1:C#,C#)", "=SUMIFS($B$1:$B$700,$C$1:$C$699,C#)",
      "=AVERAGEIF($C$1:$C$700,C#,$B$1:$B$700)", "=AVERAGEIFS($D$1:$D$700,$A$1:$A$700,A#)", "=MAXIFS($B$1:$B$700,$C$1:$C$700,C#)", "=MINIFS(B:B,C:C,C#,A:A,\"<>AAPL\")",
      "=MATCH(A#,$A$1:$A$700,0)", "=MATCH(A#,A:A,0)", "=MATCH(B#,$B$5:$B$600,0)", "=VLOOKUP(A#,$A$1:$C$700,3,FALSE)", "=VLOOKUP(7,A#:C$700,2,0)",
      "=XLOOKUP(A#,$A$1:$A$700,$B$1:$B$700,\"none\")", "=XLOOKUP(A#,A:A,C:C,,0,-1)", "=XMATCH(A#,$A$1:$A$700)", "=XMATCH(A#,$A$1:$A$700,-1)", "=INDEX($B$1:$B$700,MATCH(A#,$A$1:$A$700,0))",
      "=SUM(B$1:B#)", "=SUM(D$1:D#)", "=AVERAGE(B$1:B#)", "=COUNT(D$1:D#)", "=MAX(B$1:B#)", "=MIN(D$1:D#)", "=SUM(B$2:B$700)+B#", "=MAX($B$1:$D$700)-MEDIAN($B$1:$B$700)", "=STDEV(B$1:B$700)*ROW()",
      "=RANK(B#,$B$1:$B$700)", "=RANK.AVG(D#,$D$1:$D$700,1)", "=LARGE($B$1:$B$700,ROW())", "=SMALL($B$1:$D$700,ROW()/2)", "=PERCENTRANK($B$1:$B$700,B#)", "=PERCENTRANK.EXC($D$1:$D$700,D#)",
      "=IFERROR(VLOOKUP(A#&\"\",$A$1:$B$700,2,FALSE),COUNTIF($A$1:$A$700,A#&\"*\"))"};
  return f;
}

void Fill(Document& d, uint32_t sh) {
  const auto& f = Formulas();
  for (uint32_t r = 0; r < kRows; ++r) {
    for (size_t i = 0; i < f.size(); ++i) {
      std::string t = f[i];
      for (size_t at; (at = t.find('#')) != std::string::npos;) t.replace(at, 1, std::to_string(r + 1));
      d.SetInput(sh, r, 5 + static_cast<uint32_t>(i), t);
    }
  }
}

double Seconds(std::chrono::steady_clock::time_point t) { return std::chrono::duration<double>(std::chrono::steady_clock::now() - t).count(); }

}  // namespace

TEST_CASE("What formulas share of long ranges answers as the cells do") {
  for (uint32_t seed = 1; seed <= 6; ++seed) {
    Document one, many;
    one.calc_threads = 1;
    const uint32_t s1 = one.wb().sheets[0]->id, s2 = many.wb().sheets[0]->id;
    auto same = [&](const char* when) {
      for (uint32_t r = 0; r < kRows; ++r) {
        for (uint32_t c = 0; c < 5 + Formulas().size(); ++c) {
          const yc::core::Value a = one.GetValue(s1, r, c), b = many.GetValue(s2, r, c);
          if (a.SameAs(b)) continue;
          FAIL_CHECK("seed " << seed << " " << when << " row " << r + 1 << ": " << (c < 5 ? "data" : Formulas()[c - 5]) << " is " << yc::formula::Evaluator::ToText(b) << ", the cells say " << yc::formula::Evaluator::ToText(a));
          return;
        }
      }
    };
    Data(one, s1, seed), Data(many, s2, seed);
    Fill(one, s1), Fill(many, s2);
    one.RecalcAll(), many.RecalcAll();
    same("calculated");
    std::mt19937 rng(seed);
    for (int i = 0; i < 6; ++i) {  // (and the cells that wait while a part of a column is calculated)
      const uint32_t r = rng() % kRows, c = rng() % 3;
      const std::string text = i % 3 == 0 ? "" : i % 3 == 1 ? "=COUNTA(C1:C400)" : c == 2 ? "B" : "7";
      one.SetInput(s1, r, c, text), many.SetInput(s2, r, c, text);
      one.Recalc(), many.Recalc();
      same(("after " + text + " in row " + std::to_string(r + 1)).c_str());
    }
  }
}

TEST_CASE("A count, a lookup and a running total for each row of a long list are calculated in a moment") {
  if (yc::core::WorkerCount() < 2) return;
  constexpr uint32_t kLong = 30000;
  Document d;
  const uint32_t sh = d.wb().sheets[0]->id;
  const std::string last = std::to_string(kLong);
  for (uint32_t r = 0; r < kLong; ++r) {
    const std::string row = std::to_string(r + 1);
    d.SetInput(sh, r, 0, "ORDER-" + std::to_string((r * 7919ull) % kLong));
    d.SetInput(sh, r, 1, row + ".5");
    d.SetInput(sh, r, 3, "=COUNTIF($A$1:$A$" + last + ",A" + row + ")");
    d.SetInput(sh, r, 4, "=XLOOKUP(\"order-" + std::to_string(r) + "\",$A$1:$A$" + last + ",$B$1:$B$" + last + ")");
    d.SetInput(sh, r, 5, "=SUM(B$1:B" + row + ")");
    d.SetInput(sh, r, 6, "=MAX(B$1:B" + row + ")-B" + row);
    d.SetInput(sh, r, 7, "=SUMIFS(B:B,A:A,A" + row + ")");
  }
  const auto t = std::chrono::steady_clock::now();
  d.RecalcAll();
  // (reading the cells took 40 s in a release build)
  CHECK(Seconds(t) < 8);
  CHECK(d.GetValue(sh, 5, 3).number() == 1);
  CHECK(d.GetValue(sh, 7919, 4).number() == 2.5);
  CHECK(d.GetValue(sh, 3, 5).number() == 12);
  CHECK(d.GetValue(sh, 9, 6).number() == 0);
  CHECK(d.GetValue(sh, 9, 7).number() == 10.5);
  // and its .xlsx opens as quickly: every cell read marked all the formulas read before it
  const std::string bytes = yc::io::ExportXlsxBytes(d.wb());
  yc::model::Workbook back;
  std::string err;
  const auto t2 = std::chrono::steady_clock::now();
  REQUIRE(yc::io::ImportXlsxBytes(bytes, &back, &err, nullptr));
  CHECK(Seconds(t2) < 8);
  CHECK(back.sheets[0]->GetValue(3, 5).number() == 12);
}
