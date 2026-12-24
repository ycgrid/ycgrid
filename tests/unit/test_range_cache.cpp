// SPDX-License-Identifier: Apache-2.0
// What the formulas of a recalculation share of the long ranges they read (formula/range_cache.h): the same answers as
// reading the cells, in a moment.
#include <catch2/catch_test_macros.hpp>

#include "core/parallel.h"
#include "engine/document.h"
#include "engine/rule_eval.h"
#include "formula/range_cache.h"
#include "io/xlsx.h"
#include "test_helpers.h"

#include <algorithm>
#include <chrono>
#include <cmath>
#include <random>
#include <string>
#include <utility>
#include <vector>

using yc::engine::Document;

namespace {

constexpr uint32_t kRows = 260;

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
    if (seed % 4 == 1 && pick(100) == 0) d.SetInput(sh, r, 1, "=NA()");
    if (pick(20)) d.SetInput(sh, r, 2, std::string(1, static_cast<char>('A' + pick(5))));
    d.SetInput(sh, r, 3, "=IF(ISNUMBER(B" + row + "),B" + row + "*2,\"\")");
  }
}

const std::vector<std::string>& Formulas() {
  static const std::vector<std::string> f = {
      "=COUNTIF($A$1:$A$260,A#)", "=COUNTIF(A$1:A#,A#)", "=COUNTIF(A:A,A#)", "=COUNTIF($A$1:$A$260,\"<>\"&A#)", "=COUNTIF($A$1:$A$260,\">=\"&A#)",
      "=COUNTIF($B$1:$B$260,\">\"&B#)", "=COUNTIFS($B$1:$D$260,\"<=\"&B#)", "=COUNTIF($A$1:$A$260,\"<\"&ROW()/20)", "=COUNTIF(B:B,\">=0.3\")+ROW()",
      "=COUNTIFS($A$1:$A$260,A#,$C$1:$C$260,C#)", "=COUNTIFS(C$1:C#,C#,B$1:B#,\">0\")", "=COUNTIFS(A:A,A#,C:C,\"<>\"&C#)",
      "=COUNTIFS($B$1:$B$260,\">=\"&B#-90,$B$1:$B$260,\"<=\"&B#)", "=SUMIFS($D$1:$D$260,$B$1:$B$260,\">\"&B#-90,$B$1:$B$260,\"<\"&B#+90)", "=COUNTIFS(B:B,\">\"&B#,C:C,C#)", "=COUNTIFS(B$1:B#,\"<=\"&B#,D$1:D#,\">-500\")",
      "=SUMIF(B:B,\">\"&B#,D:D)", "=MAXIFS(D:D,B:B,\"<\"&B#)", "=AVERAGEIFS(B$1:B#,A$1:A#,\">=0.3\",B$1:B#,\"<\"&B#)", "=COUNTIFS(D:D,\"<\"&B#,D:D,\">\"&B#)",
      "=SUMIF($A$1:$A$260,A#,$B$1:$B$260)", "=SUMIF(C:C,C#,D:D)", "=SUMIF($C$1:$C$260,C#,$B$1)", "=SUMIF($B$1:$B$260,B#)",
      "=SUMIFS($B$1:$B$260,$C$1:$C$260,C#,$A$1:$A$260,A#)", "=SUMIFS(D$1:D#,C$1:C#,C#)", "=SUMIFS($B$1:$B$260,$C$1:$C$259,C#)",
      "=AVERAGEIF($C$1:$C$260,C#,$B$1:$B$260)", "=AVERAGEIFS($D$1:$D$260,$A$1:$A$260,A#)", "=MAXIFS($B$1:$B$260,$C$1:$C$260,C#)", "=MINIFS(B:B,C:C,C#,A:A,\"<>AAPL\")",
      "=MATCH(A#,$A$1:$A$260,0)", "=MATCH(A#,A:A,0)", "=MATCH(B#,$B$5:$B$240,0)", "=VLOOKUP(A#,$A$1:$C$260,3,FALSE)", "=VLOOKUP(7,A#:C$260,2,0)",
      "=XLOOKUP(A#,$A$1:$A$260,$B$1:$B$260,\"none\")", "=XLOOKUP(A#,A:A,C:C,,0,-1)", "=XMATCH(A#,$A$1:$A$260)", "=XMATCH(A#,$A$1:$A$260,-1)", "=INDEX($B$1:$B$260,MATCH(A#,$A$1:$A$260,0))",
      "=PRODUCT(B$1:B#)", "=PRODUCT(D$150:D#)", "=SUMSQ(B$1:B#)", "=SUMSQ(D$1:D#)", "=GEOMEAN(B$1:B#)", "=GEOMEAN(H$1:H#)", "=MEDIAN(B$1:B#)", "=MEDIAN(D$1:D#)", "=MEDIAN(A$1:A#)",
      "=STDEV.S(B$1:B#)", "=STDEV.P(D$1:D#)", "=VAR.S(D$1:D#)", "=VAR.P(A$1:A#)", "=STDEV(C$1:C#)", "=STDEV.S(B#:B$260)",
      "=SUM(B$1:B#)", "=SUM(D$1:D#)", "=AVERAGE(B$1:B#)", "=COUNT(D$1:D#)", "=MAX(B$1:B#)", "=MIN(D$1:D#)", "=SUM(B$2:B$260)+B#", "=MAX($B$1:$D$260)-MEDIAN($B$1:$B$260)", "=STDEV(B$1:B$260)*ROW()",
      "=RANK(B#,$B$1:$B$260)", "=RANK.AVG(D#,$D$1:$D$260,1)", "=LARGE($B$1:$B$260,ROW())", "=SMALL($B$1:$D$260,ROW()/2)", "=PERCENTRANK($B$1:$B$260,B#)", "=PERCENTRANK.EXC($D$1:$D$260,D#)",
      "=COUNTA(A$1:A#)", "=COUNTA(D:D)+ROW()", "=COUNTBLANK(A$1:A#)", "=COUNTBLANK(A#:A$260)", "=COUNTBLANK(D$5:D#)", "=SUBTOTAL(3,A$1:A#)", "=SUBTOTAL(103,A$1:A#)", "=SUBTOTAL(109,D$1:D#)",
      "=SUBTOTAL(9,B$1:B#)", "=SUBTOTAL(1,D$1:D#)", "=SUBTOTAL(2,A$1:A#)", "=SUBTOTAL(104,B$1:B#)", "=SUBTOTAL(5,D:D)-B#", "=AGGREGATE(9,7,B$1:B#)", "=AGGREGATE(3,6,A$1:A#)", "=AGGREGATE(4,5,A$1:A#)",
      "=XLOOKUP(B#-0.1,$B$1:$B$260,$C$1:$C$260,\"none\",-1)", "=XLOOKUP(B#+0.1,$B$1:$B$260,$C$1:$C$260,\"none\",1)", "=XMATCH(B#,$B$1:$B$260,-1,-1)", "=XMATCH(D#+1,$B$1:$B$260,1,-1)", "=XMATCH(B#+7,$D$20:$D#,-1)", "=XMATCH(B#-7,$D$20:$D#,1)", "=XMATCH(A#,$A$1:$A$260,1)",
      "=SUMPRODUCT(($C$1:$C$260=C#)*1)", "=SUMPRODUCT(--($C$1:$C$260=C#),$B$1:$B$260)", "=SUMPRODUCT(($A$1:$A$260=A#)*ISNUMBER($B$1:$B$260))", "=SUM(FILTER($B$1:$B$260,$C$1:$C$260=C#,0))", "=MAX(IF($C$1:$C$260=C#,$D$1:$D$260))",
      "=MATCH(1,($A$1:$A$260=A#)*($C$1:$C$260=C#),0)", "=SUM(IF($A$1:$A$260=A#,1,0))+COUNT(1/($C$1:$C$260=C#))", "=SUM(SUMIFS($B$1:$B$260,$C$1:$C$260,{\"A\",\"B\"}))", "=SUMPRODUCT(ROW($A$1:$A$260)*($C$1:$C$260=C#))",
      "=IF(C#=\"B\",SUMPRODUCT(1/COUNTIF($C$1:$C$260,$C$1:$C$260&\"\")),0)", "=IF(C#=\"B\",SUM(IFERROR(MATCH($A$1:$A$260,$A$1:$A$260,0),0)),0)", "=IF(C#=\"A\",SUM(IFERROR(XLOOKUP($B$1:$B$260+1,$B$1:$B$260,$D$1:$D$260,0,-1),0)),0)", "=IF(C#=\"A\",SUM(SUMIFS($D$1:$D$260,$A$1:$A$260,$A$1:$A$260)),0)",
      "=MEDIAN(B#:B$260)", "=PERCENTILE(B$1:B#,0.9)", "=QUARTILE(D#:D$260,1)", "=LARGE(B$1:B#,3)", "=RANK(B#,B$1:B#)", "=COUNTIF(B$1:B#,\">\"&B#)", "=MAX(B#:B$260)", "=SUM(D#:D$260)", "=PERCENTRANK(B$1:B#,B#)",
      "=SUMPRODUCT((C$1:C#=C#)*B$1:B#)", "=SUM((C$1:C#=C#)*1)", "=MAX(IF(C$1:C#=C#,B$1:B#))", "=MEDIAN(IF(C$1:C#=C#,D$1:D#))", "=COUNT(IF(A$1:A#=A#,B$1:B#))", "=AVERAGE(IF(C$1:C#=C#,B$1:B#))", "=SUMPRODUCT((A$1:A$260=A#)*(C$1:C$260=C#))",
      "=ROWS(UNIQUE(A$1:A#))", "=COUNTA(UNIQUE(C$1:C#))", "=SUM(FILTER(B$1:B#,C$1:C#=C#))", "=ROWS(FILTER(A$1:A#,C$1:C#=C#))", "=MAX(FILTER(D$1:D#,A$1:A#=A#))", "=LOOKUP(2,1/(C$1:C#=C#),B$1:B#)", "=LOOKUP(2,1/($A$1:$A$260=A#),$C$1:$C$260)",
      "=MATCH(A#&C#,$A$1:$A$260&$C$1:$C$260,0)", "=XLOOKUP(C#&A#,$C$1:$C$260&$A$1:$A$260,$B$1:$B$260)", "=AGGREGATE(15,6,$B$1:$B$260/($C$1:$C$260=C#),1)", "=FORECAST(ROW(),$B$1:$B$260,$D$1:$D$260)", "=LET(k,C#,COUNTIF($C$1:$C$260,k))",
      "=SUM(TAKE(SORT($B$1:$B$260),5))+ROW()", "=TEXTJOIN(\",\",TRUE,IF($C$1:$C$260=C#,$A$1:$A$260,\"\"))", "=CORREL($B$1:$B$260,$D$1:$D$260)+ROW()", "=PERCENTOF(B#,$B$1:$B$260)", "=INDEX(SORT($D$1:$D$260,,-1),ROW())",
      "=IFERROR(VLOOKUP(A#&\"\",$A$1:$B$260,2,FALSE),COUNTIF($A$1:$A$260,A#&\"*\"))"};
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

// (a debug build runs the same work a few times slower)
#ifdef NDEBUG
constexpr double kLimit = 8;
constexpr uint32_t kSeeds = 3, kLong = 30000;
#else
constexpr double kLimit = 60;
constexpr uint32_t kSeeds = 1, kLong = 8000;
#endif

double Seconds(std::chrono::steady_clock::time_point t) { return std::chrono::duration<double>(std::chrono::steady_clock::now() - t).count(); }

// a workbook with nothing in it, for the cache's own room
struct Nobody final : yc::formula::EvalHost {
  const yc::core::Value& Cell(int32_t, uint32_t, uint32_t) override { return none; }
  void ForEachCell(int32_t, const yc::core::Rect&, const std::function<bool(uint32_t, uint32_t, const yc::core::Value&)>&) override {}
  uint32_t RowLimit(int32_t) override { return yc::core::kMaxRows; }
  yc::core::Rect UsedRect(int32_t) override { return {0, 0, 0, 0}; }
  int32_t FindSheet(std::string_view) override { return -1; }
  std::string SheetName(int32_t) override { return {}; }
  int32_t SheetIndex(int32_t) override { return 1; }
  int32_t SheetCount() override { return 1; }
  bool ResolveName(std::string_view, int32_t, yc::core::CellPos, yc::formula::EV*) override { return false; }
  yc::formula::EV CallUdf(const std::string&, const std::vector<yc::formula::EV>&, int32_t, yc::core::CellPos) override { return {}; }
  yc::formula::EV Stream(const std::string&, const std::vector<yc::formula::EV>&, int32_t, yc::core::CellPos) override { return {}; }
  yc::core::Value none;
};

// A: one of three symbols (or as many as `symbols`), B: a side, C: integers, D: prices, E: a time that goes up, F: down, G: neither
void Trades(Document& d, uint32_t sh, uint32_t rows, uint32_t symbols, uint32_t seed) {
  std::mt19937 rng(seed);
  for (uint32_t r = 0; r < rows; ++r) {
    const uint32_t s = rng() % symbols;
    d.SetInput(sh, r, 0, s == 2 ? (rng() % 4 ? "2330" : "'2330") : s == 3 ? "'0050" : s % 2 ? "aapl" + std::to_string(s) : "MSFT" + std::to_string(s));
    d.SetInput(sh, r, 1, rng() % 9 == 0 ? "" : rng() % 2 ? "Buy" : "Sell");
    d.SetInput(sh, r, 2, std::to_string(static_cast<int>(rng() % 900) - 300));
    d.SetInput(sh, r, 3, std::to_string(rng() % 9000) + "." + std::to_string(rng() % 100));
    d.SetInput(sh, r, 4, std::to_string(46000 + r / 3) + (r % 3 ? ".25" : ""));
    d.SetInput(sh, r, 5, std::to_string(90000 - r / 2));
    d.SetInput(sh, r, 6, std::to_string(rng() % 5000) + ".5");
  }
}

// each read the rows of its symbol, or all above, again at every row
const std::vector<std::string>& Positions() {
  static const std::vector<std::string> f = {
      "=SUMIFS(C$1:C#,A$1:A#,A#)", "=SUMIFS(D$1:D#,A$1:A#,A#)", "=SUMIF(A$1:A#,A#,D$1:D#)", "=SUMIFS(C$1:C#,A$1:A#,A#,B$1:B#,\"Buy\")", "=COUNTIFS(A$1:A#,A#,B$1:B#,B#)",
      "=COUNTIFS(A$1:A#,A#,B$1:B#,\"<>Sell\")", "=COUNTIFS(A$1:A#,A#,B$1:B#,\"S*\")", "=COUNTIFS(A$1:A#,A#,B$1:B#,\"\")", "=AVERAGEIFS(D$1:D#,A$1:A#,A#)", "=MAXIFS(D$1:D#,A$1:A#,A#)", "=MINIFS(C$1:C#,A$1:A#,A#,B$1:B#,B#)",
      "=COUNTIFS(A$1:A$@,A#,D$1:D$@,\">\"&D#)+1", "=COUNTIFS(A:A,A#,G:G,\"<=\"&G#)", "=SUMIFS(C$1:C$@,A$1:A$@,A#,G$1:G$@,\">=\"&G#)", "=SUMIFS(D$1:D$@,A$1:A$@,A#,G$1:G$@,\">=\"&G#)",
      "=SUMIFS(C$1:C$@,E$1:E$@,\"<=\"&E#)", "=SUMIFS(D$1:D$@,A$1:A$@,A#,E$1:E$@,\"<=\"&E#)", "=SUMIFS(C$1:C$@,A$1:A$@,A#,E$1:E$@,\">\"&E#)", "=SUMIFS(D:D,A:A,A#,F:F,\"<\"&F#)", "=COUNTIFS(A$1:A$@,A#,E$1:E$@,\"<\"&E#)",
      "=SUMIFS(C$1:C#,A$1:A#,A#,F$1:F#,\"<=\"&F#+400,F$1:F#,\">\"&F#)", "=MAXIFS(D$1:D$@,A$1:A$@,A#,E$1:E$@,\"<\"&E#)", "=AVERAGEIFS(C$1:C$@,E$1:E$@,\"<=\"&E#,E$1:E$@,\">\"&E#-500)", "=SUMIFS(D$2:D$@,A$1:A$%,A#)",
      "=SUMIFS(C$1:C$@,A$1:A$@,A#,E$1:E$@,\"<=\"&E#,G$1:G$@,\">100\")", "=N(AG%)+IF(B#=\"Buy\",C#,-C#)", "=SUMIFS(AG$1:AG#,A$1:A#,A#)", "=IFERROR(SUMIFS(H$1:H#,A$1:A#,A#),-1)",
      "=SUMPRODUCT((A$1:A$@=A#)*(D$1:D$@>D#))+1", "=SUMPRODUCT((A$1:A#=A#)*(D$1:D#>=D#)*C$1:C#)", "=SUMPRODUCT(--(A$1:A$@=A#),--(E$1:E$@<=E#),D$1:D$@)", "=SUMPRODUCT((B$1:B$@<>B#)*(A$1:A$@=A#)*(E$1:E$@=E#))",
      "=MATCH(1,(A$1:A$@=A#)*(E$1:E$@>E#),0)", "=SUMPRODUCT((A$1:A$900=A#)*(G$1:G$900<G#))", "=SUMPRODUCT((E$1:E$900<=E#)*(A$1:A$900=A#)*C$1:C$900)", "=SUMPRODUCT((C$1:C$900>C#)*(F$1:F$900<F#))", "=SUMPRODUCT((B$1:B$900=B#)*(C$1:C$900>=C#))", "=MATCH(1,(A#=A$1:A$@)*(D#<D$1:D$@),0)", "=XLOOKUP(1,(A$1:A#=A#)*(B$1:B#=B#),D$1:D#,\"none\")", "=LOOKUP(2,1/((A$1:A#=A#)*(D$1:D#<D#)),C$1:C#)", "=LOOKUP(2,1/(A$1:A#=A#),D$1:D#)",
      "=ROWS(UNIQUE(A$1:A#))", "=SUM(FILTER(D$1:D#,A$1:A#=A#))", "=FORECAST(E#,D$1:D$@,E$1:E$@)", "=TREND(D$1:D$@,E$1:E$@,E#)", "=GROWTH(E$1:E$@,F$1:F$@,F#)", "=MEDIAN(D#:D$@)", "=PERCENTOF(C#,C$1:C$@)"};
  return f;
}

void FillPositions(Document& d, uint32_t sh, uint32_t rows, size_t from = 0, size_t to = SIZE_MAX) {
  const auto& f = Positions();
  for (uint32_t r = 0; r < rows; ++r) {
    for (size_t i = from; i < std::min(to, f.size()); ++i) {
      std::string t = f[i];
      for (const auto& [mark, n] : {std::pair{'#', r + 1}, std::pair{'@', rows}, std::pair{'%', i == 25 ? std::max(r, 1u) : rows - 1}}) {
        for (size_t at; (at = t.find(mark)) != std::string::npos;) t.replace(at, 1, std::to_string(n));
      }
      if (i == 25 && r == 0) t = "=C1";
      d.SetInput(sh, r, 7 + static_cast<uint32_t>(i), t);
    }
  }
}

}  // namespace

TEST_CASE("What a symbol's rows add up to so far, and a rank among them, answer as the cells do") {
#ifdef NDEBUG
  constexpr uint32_t kList = 600;
#else
  constexpr uint32_t kList = 300;
#endif
  for (uint32_t seed = 1; seed <= 3; ++seed) {
    Document one, many;
    one.calc_threads = 1;
    one.share_ranges = false;
    const uint32_t s1 = one.wb().sheets[0]->id, s2 = many.wb().sheets[0]->id;
    auto same = [&](const char* when) {
      for (uint32_t r = 0; r < kList + 2; ++r) {
        for (uint32_t c = 7; c < 7 + Positions().size(); ++c) {
          const yc::core::Value a = one.GetValue(s1, r, c), b = many.GetValue(s2, r, c);
          if (a.SameAs(b)) continue;
          FAIL_CHECK("seed " << seed << " " << when << " row " << r + 1 << ": " << Positions()[c - 7] << " is " << yc::formula::Evaluator::ToText(b) << ", the cells say " << yc::formula::Evaluator::ToText(a));
          return;
        }
      }
    };
    auto both = [&](uint32_t r, uint32_t c, const std::string& text) { one.SetInput(s1, r, c, text), many.SetInput(s2, r, c, text); };
    Trades(one, s1, kList, seed + 1, seed), Trades(many, s2, kList, seed + 1, seed);
    FillPositions(one, s1, kList), FillPositions(many, s2, kList);
    one.RecalcAll(), many.RecalcAll();
    same("calculated");
    std::mt19937 rng(seed);
    for (const char* text : {"12.5", "=1/0", "MSFT0", "", "=SUM(C1:C300)", "n/a"}) {
      const uint32_t r = rng() % kList, c = std::string(text) == "MSFT0" ? 0 : 2 + rng() % 2;
      both(r, c, text);
      one.Recalc(), many.Recalc();
      same((std::string("after ") + text + " in row " + std::to_string(r + 1)).c_str());
      if (std::string(text) == "=1/0") both(r, c, "3");
    }
    both(kList / 2, 4, "46001");  // a time out of its place, then an amount under the list
    both(kList, 0, "MSFT0"), both(kList, 2, "70000"), both(kList, 3, "0.7"), both(kList, 4, "1"), both(kList, 6, "2");
    one.Recalc(), many.Recalc();
    same("with a row out of order and one under the list");
  }
}

TEST_CASE("A position by symbol, a rank in it and a total by date for each row of a long list take a moment") {
  if (yc::core::WorkerCount() < 2) return;
  for (const auto& [from, to] : {std::pair{size_t{0}, size_t{28}}, std::pair{size_t{28}, SIZE_MAX}}) {
    Document d;
    const uint32_t sh = d.wb().sheets[0]->id;
    Trades(d, sh, kLong, 3, 1);
    FillPositions(d, sh, kLong, from, to);
    // read row by row: by a number in no order (14, 29, 35, 39), beside a blank to compare with (31, 38)
    for (uint32_t r = 0; r < kLong; ++r) {
      for (const uint32_t c : {14, 29, 31, 35, 38, 39}) d.SetInput(sh, r, 7 + c, "");
    }
    const auto t = std::chrono::steady_clock::now();
    d.RecalcAll();
    CHECK(Seconds(t) < yctest::TimeLimit(kLimit));  // (each read its symbol's rows again at every row)
  }
}

TEST_CASE("What formulas share of long ranges answers as the cells do") {
  for (uint32_t seed = 1; seed <= kSeeds; ++seed) {
    Document one, many;
    one.calc_threads = 1;
    one.share_ranges = false;
    if (seed % 2 == 0) many.calc_threads = 1;  // (what one formula shares with itself)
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
    for (uint32_t r = 7; r < kRows; r += 1 + r % 5) one.HideRows(s1, r, r, true), many.HideRows(s2, r, r, true);
    Fill(one, s1), Fill(many, s2);
    one.RecalcAll(), many.RecalcAll();
    same("calculated");
    std::mt19937 rng(seed);
    for (int i = 0; i < 3; ++i) {  // (and the cells that wait while a part of a column is calculated)
      const uint32_t r = rng() % kRows, c = rng() % 3;
      const std::string text = i % 3 == 0 ? "" : i % 3 == 1 ? "=COUNTA(C1:C150)" : c == 2 ? "B" : "7";
      one.SetInput(s1, r, c, text), many.SetInput(s2, r, c, text);
      one.Recalc(), many.Recalc();
      same(("after " + text + " in row " + std::to_string(r + 1)).c_str());
    }
    // manual calculation: cells that wait, the formulas entered again beside them, then a range, the sheet, everything
    one.auto_calc = many.auto_calc = false;
    for (uint32_t r = 3; r < kRows; r += 41) one.SetInput(s1, r, 1, "-3"), many.SetInput(s2, r, 1, "-3");
    Fill(one, s1), Fill(many, s2);
    one.CalcEntered(), many.CalcEntered();
    same("entered in manual calculation");
    for (uint32_t r = 5; r < kRows; r += 37) one.SetInput(s1, r, 1, "77"), many.SetInput(s2, r, 1, "77");
    const yc::core::Rect part{20, 5, 200, 30};
    one.RecalcRange(s1, part), many.RecalcRange(s2, part);
    same("a range calculated");
    one.RecalcSheet(s1), many.RecalcSheet(s2);
    same("the sheet calculated");
    one.Recalc(), many.Recalc();
    same("calculated at last");
  }
}

TEST_CASE("Formulas that go on from the results above them, one cell after the other") {
  static const std::vector<std::string> kDown = {"=MAX(D$1:D%)+1", "=IF(A#=\"\",\"\",COUNT(E$1:E%)+1)", "=IF(B#>0,B#,0)+SUM(F$1:F%)*0.5", "=MIN(G$1:G%)-B#", "=IFERROR(AVERAGE(H$1:H%),1)+C#", "=IF(MOD(B#,97)=0,1/0,SUM(I$1:I%)+1)",
                                                "=SUM(D$1:D%)-MAX(E$1:E%)", "=IF(B#=5,DECIMAL(1),MAX(K$1:K%)+1)"};
  constexpr uint32_t kN = 700;
  Document one, two;
  one.share_ranges = false;
  const uint32_t s1 = one.wb().sheets[0]->id, s2 = two.wb().sheets[0]->id;
  auto both = [&](uint32_t r, uint32_t c, const std::string& text) { one.SetInput(s1, r, c, text), two.SetInput(s2, r, c, text); };
  std::mt19937 rng(5);
  for (uint32_t r = 0; r < kN; ++r) {
    both(r, 0, rng() % 4 ? "x" : "");
    both(r, 1, std::to_string(static_cast<int>(rng() % 200) - 100));
    both(r, 2, std::to_string(rng() % 100) + ".1");
    for (size_t i = 0; i < kDown.size(); ++i) {
      std::string t = kDown[i];
      for (const auto& [mark, n] : {std::pair{'#', r + 1}, std::pair{'%', r}}) {
        for (size_t at; (at = t.find(mark)) != std::string::npos;) t.replace(at, 1, std::to_string(n));
      }
      both(r, 3 + static_cast<uint32_t>(i), r == 0 ? "1" : t);
    }
  }
  auto same = [&](const std::string& when) {
    for (uint32_t r = 0; r < kN; ++r) {
      for (uint32_t c = 3; c < 3 + kDown.size(); ++c) {
        const yc::core::Value a = one.GetValue(s1, r, c), b = two.GetValue(s2, r, c);
        if (a.SameAs(b)) continue;
        FAIL_CHECK(when << " row " << r + 1 << ": " << kDown[c - 3] << " is " << yc::formula::Evaluator::ToText(b) << ", the cells say " << yc::formula::Evaluator::ToText(a));
        return;
      }
    }
  };
  one.RecalcAll(), two.RecalcAll();
  same("calculated");
  for (int i = 0; i < 12; ++i) {
    const uint32_t r = rng() % kN, c = i % 4 == 3 ? 3 + rng() % 6 : rng() % 3;
    both(r, c, i % 3 ? std::to_string(rng() % 50) : i % 2 ? "" : "=SUM(B" + std::to_string(r + 2) + ":B" + std::to_string(r + 300) + ")");
    one.Recalc(), two.Recalc();
    same("after a change in row " + std::to_string(r + 1) + ", column " + std::to_string(c + 1));
  }
  both(300, 3, "=MAX(D$1:D400)");  // a circular reference in the middle of one
  one.Recalc(), two.Recalc();
  same("with a circular reference");
}

TEST_CASE("Manual calculation: a running total and a count filled down a long list, and the sheet calculated, take a moment") {
  Document d;
  d.auto_calc = false;
  const uint32_t sh = d.wb().sheets[0]->id;
  for (uint32_t r = 0; r < kLong; ++r) d.SetInput(sh, r, 0, "1");
  for (uint32_t r = 0; r < kLong; ++r) {
    const std::string row = std::to_string(r + 1);
    d.SetInput(sh, r, 1, "=SUM(A$1:A" + row + ")");
    d.SetInput(sh, r, 2, r ? "=C" + std::to_string(r) + "+A" + row : "=A1");
    d.SetInput(sh, r, 3, "=MAX(C$1:C" + row + ")-C" + row + "+COUNTIF($A$1:$A$" + std::to_string(kLong) + ",A" + row + ")");
  }
  auto t = std::chrono::steady_clock::now();
  d.CalcEntered();
  CHECK(Seconds(t) < yctest::TimeLimit(kLimit / 4));
  CHECK(d.GetValue(sh, kLong - 1, 1).number() == kLong);
  CHECK(d.GetValue(sh, kLong - 1, 3).number() == kLong);
  d.SetInput(sh, 0, 0, "11");
  CHECK(d.GetValue(sh, kLong - 1, 1).number() == kLong);  // (it waits for F9)
  t = std::chrono::steady_clock::now();
  d.RecalcSheet(sh);
  CHECK(Seconds(t) < yctest::TimeLimit(kLimit / 4));
  CHECK(d.GetValue(sh, kLong - 1, 1).number() == kLong + 10);
  CHECK(d.GetValue(sh, kLong - 1, 3).number() == kLong - 1);
}

TEST_CASE("A few totals over a running balance are calculated once it is, not again for each of its cells") {
  for (const int threads : {0, 1}) {
    Document d;
    d.calc_threads = threads;
    const uint32_t sh = d.wb().sheets[0]->id;
    constexpr uint32_t kBalance = 3000;
    for (uint32_t r = 0; r < kBalance; ++r) {
      const std::string row = std::to_string(r + 1);
      d.SetInput(sh, r, 0, std::to_string(1 + r % 5));
      d.SetInput(sh, r, 2, r ? "=C" + std::to_string(r) + "+A" + row : "=A1");
    }
    for (uint32_t r = 0; r < 5; ++r) {
      const std::string row = std::to_string(r + 1);
      d.SetInput(sh, r, 4, "=SUMIF(A$1:A$3000,A" + row + ",C$1:C$3000)");
      d.SetInput(sh, r, 5, "=SUMIFS(C:C,A:A,A" + row + ")");
      d.SetInput(sh, r, 6, "=SUMPRODUCT((A$1:A$3000=A" + row + ")*C$1:C$3000)");
      d.SetInput(sh, r, 7, "=INDEX(C$1:C$3000,MATCH(C" + row + ",C$1:C$3000,0))");
    }
    auto check = [&](double first) {
      double c = 0, total = 0;
      for (uint32_t r = 0; r < kBalance; ++r) {
        c += r ? 1 + r % 5 : first;
        if (r % 5 == 1) total += c;
      }
      for (const uint32_t col : {4u, 5u, 6u}) CHECK(d.GetValue(sh, 1, col).number() == total);
      CHECK(d.GetValue(sh, 0, 7).number() == first);
    };
    d.Recalc();
    check(1);
    d.SetInput(sh, 0, 0, "11");
    d.Recalc();
    check(11);
    if (threads == 1) CHECK(d.last_stats().retries < kBalance / 4);  // (the waves count every formula that waits)
  }
}

TEST_CASE("A count, a lookup and a running total for each row of a long list are calculated in a moment") {
  if (yc::core::WorkerCount() < 2) return;
  Document d;
  const uint32_t sh = d.wb().sheets[0]->id;
  const std::string last = std::to_string(kLong);
  for (uint32_t r = 0; r < kLong; ++r) {
    const std::string row = std::to_string(r + 1);
    d.SetInput(sh, r, 0, "ORDER-" + std::to_string((r * 7919ull) % kLong));
    d.SetInput(sh, r, 1, row + ".5");
  }
  for (uint32_t r = 0; r < kLong; ++r) {
    const std::string row = std::to_string(r + 1);
    d.SetInput(sh, r, 3, "=COUNTIF($A$1:$A$" + last + ",A" + row + ")");
    d.SetInput(sh, r, 4, "=XLOOKUP(\"order-" + std::to_string(r) + "\",$A$1:$A$" + last + ",$B$1:$B$" + last + ")");
    d.SetInput(sh, r, 5, "=SUM(B$1:B" + row + ")");
    d.SetInput(sh, r, 6, "=MAX(B$1:B" + row + ")-B" + row);
    d.SetInput(sh, r, 7, "=SUMIFS(B:B,A:A,A" + row + ")");
  }
  const auto t = std::chrono::steady_clock::now();
  d.RecalcAll();
  // (reading the cells took 40 s in a release build)
  CHECK(Seconds(t) < yctest::TimeLimit(kLimit));
  CHECK(d.GetValue(sh, 5, 3).number() == 1);
  CHECK(d.GetValue(sh, 7919 % kLong, 4).number() == 2.5);
  CHECK(d.GetValue(sh, 3, 5).number() == 12);
  CHECK(d.GetValue(sh, 9, 6).number() == 0);
  CHECK(d.GetValue(sh, 9, 7).number() == 10.5);
  // and its .xlsx opens as quickly: every cell read marked all the formulas read before it
  const std::string bytes = yc::io::ExportXlsxBytes(d.wb());
  yc::model::Workbook back;
  std::string err;
  const auto t2 = std::chrono::steady_clock::now();
  REQUIRE(yc::io::ImportXlsxBytes(bytes, &back, &err, nullptr));
  CHECK(Seconds(t2) < yctest::TimeLimit(kLimit));
  CHECK(back.sheets[0]->GetValue(3, 5).number() == 12);
}

TEST_CASE("A step that writes many cells marks what reads them in a moment, and all of it") {
  Document d;
  const uint32_t sh = d.wb().sheets[0]->id;
  for (uint32_t r = 0; r < kLong; ++r) d.SetInput(sh, r, 0, "1");
  for (uint32_t r = 0; r < kLong; ++r) d.SetInput(sh, r, 2, "=SUM(A$1:A" + std::to_string(r + 1) + ")");
  d.SetInput(sh, 0, 3, "=A" + std::to_string(kLong - 1) + "*10");
  d.SetInput(sh, 1, 3, "=B5+1");
  d.Recalc();
  const auto t = std::chrono::steady_clock::now();
  d.Begin("every other row");
  for (uint32_t r = 0; r < kLong; r += 2) d.SetInput(sh, r, 0, "3");
  d.SetInput(sh, 4, 1, "7");
  CHECK(d.has_pending());
  d.Commit();
  CHECK(Seconds(t) < yctest::TimeLimit(kLimit / 4));  // (asking for the readers of each cell took 40 s in a release build)
  CHECK(d.IsPendingCell(sh, 0, 3));
  d.Recalc();
  CHECK(d.GetValue(sh, kLong - 1, 2).number() == 2.0 * kLong);
  CHECK(d.GetValue(sh, 0, 3).number() == 30);
  CHECK(d.GetValue(sh, 1, 3).number() == 8);
  // the marks a shift of the rows meets are put where the formulas go
  d.Begin("write, then insert");
  for (uint32_t r = 0; r < kLong; r += 2) d.SetInput(sh, r, 0, "1");
  d.InsertRows(sh, 0, 1);
  d.Commit();
  d.Recalc();
  CHECK(d.GetValue(sh, kLong, 2).number() == kLong);
  CHECK(d.GetValue(sh, 1, 3).number() == 10);
}

TEST_CASE("A cell typed above a running balance beside a count for each row waits a moment") {
  Document d;
  const uint32_t sh = d.wb().sheets[0]->id;
  const std::string last = std::to_string(kLong);
  for (uint32_t r = 0; r < kLong; ++r) {
    const std::string row = std::to_string(r + 1);
    d.SetInput(sh, r, 0, "S" + std::to_string(r % 50));
    d.SetInput(sh, r, 1, "1");
    d.SetInput(sh, r, 2, "=COUNTIF($A$1:$A$" + last + ",A" + row + ")");
    d.SetInput(sh, r, 3, r ? "=D" + std::to_string(r) + "+B" + row : "=B1");
    d.SetInput(sh, r, 4, "=MAX(D$1:D" + row + ")-D" + row);
    d.SetInput(sh, r, 5, r ? "=MAX(F" + std::to_string(r) + ",E" + row + ")" : "=E1");
  }
  d.Recalc();
  const auto t = std::chrono::steady_clock::now();
  d.SetInput(sh, 0, 1, "101");
  d.Recalc();
  CHECK(Seconds(t) < yctest::TimeLimit(kLimit / 8));
  CHECK(d.GetValue(sh, kLong - 1, 3).number() == kLong + 100);
  d.SetInput(sh, 1, 1, "-200");
  d.Recalc();
  CHECK(d.GetValue(sh, 9, 4).number() == 192);
  CHECK(d.GetValue(sh, kLong - 1, 5).number() == 200);
}

TEST_CASE("A growth, a deviation and a median so far answer as the cells do, and in a moment") {
  // A: growth factors with gaps, B: prices, C: large numbers close together, D: a first number far from the others, E: one number
  const std::vector<std::string> f = {"=PRODUCT(A$1:A#)-1", "=SUMSQ(B$1:B#)", "=GEOMEAN(A$1:A#)", "=MEDIAN(B$1:B#)", "=MEDIAN(E$1:E#)", "=STDEV.S(A$1:A#)", "=STDEV.P(B$1:B#)",
                                      "=VAR.S(C$1:C#)", "=VAR.P(D$1:D#)", "=STDEV.S(E$1:E#)", "=STDEV.S(B#:B$@)", "=(B#-AVERAGE(B$1:B#))/STDEV.S(B$1:B#)"};
  auto fill = [&](Document& d, uint32_t rows) {
    const uint32_t sh = d.wb().sheets[0]->id;
    std::mt19937 rng(5);
    for (uint32_t r = 0; r < rows; ++r) {
      const int k = static_cast<int>(rng() % 201);
      if (k % 9) d.SetInput(sh, r, 0, std::to_string(1 + (k - 100) / 10000.0));
      d.SetInput(sh, r, 1, std::to_string(500 + k / 7.0));
      d.SetInput(sh, r, 2, std::to_string(1000000000 + k % 2));
      d.SetInput(sh, r, 3, r ? std::to_string(k / 10.0) : "1E+14");
      d.SetInput(sh, r, 4, "0.1");
      for (size_t i = 0; i < f.size(); ++i) {
        std::string t = f[i];
        for (size_t at; (at = t.find('#')) != std::string::npos;) t.replace(at, 1, std::to_string(r + 1));
        if (const size_t at = t.find('@'); at != std::string::npos) t.replace(at, 1, std::to_string(rows));
        d.SetInput(sh, r, 5 + static_cast<uint32_t>(i), t);
      }
    }
    return sh;
  };
  Document one, many;
  one.share_ranges = false;
  const uint32_t rows = 1200, s1 = fill(one, rows), s2 = fill(many, rows);
  one.RecalcAll(), many.RecalcAll();
  int wrong = 0;
  for (uint32_t r = 0; r < rows; ++r) {
    for (uint32_t c = 5; c < 5 + f.size(); ++c) {
      const yc::core::Value a = one.GetValue(s1, r, c), b = many.GetValue(s2, r, c);
      if (a.type() == b.type() && (a.IsNumber() ? a.number() == b.number() : a.SameAs(b))) continue;
      if (!wrong++) FAIL_CHECK(f[c - 5] << " in row " << r + 1 << " is " << yc::formula::Evaluator::ToText(b) << ", the cells say " << yc::formula::Evaluator::ToText(a));
    }
  }
  CHECK(wrong == 0);
  CHECK(many.GetValue(s2, rows - 1, 5 + 9).number() == 0);  // (one number again and again)
  double ones = 0;
  for (uint32_t r = 0; r < rows; ++r) ones += many.GetValue(s2, r, 2).number() - 1e9;
  const double share = ones / rows;
  CHECK(std::abs(many.GetValue(s2, rows - 1, 5 + 7).number() / (share * (1 - share) * rows / (rows - 1)) - 1) < 1e-14);
  if (yc::core::WorkerCount() < 2) return;
  Document d;
  const uint32_t sh = fill(d, kLong);
  for (uint32_t r = 0; r < kLong; ++r) d.SetInput(sh, r, 5 + 8, ""), d.SetInput(sh, r, 5 + 10, "");  // (the cells are read for the far number)
  const auto t = std::chrono::steady_clock::now();
  d.RecalcAll();
  CHECK(Seconds(t) < yctest::TimeLimit(kLimit / 4));
}

TEST_CASE("What thousands of formulas ask again stays remembered beside questions nobody asks twice") {
  // (=COUNTIF(A$2:A2,A2) for each row took all the room, and in a list sorted by symbol =SUMPRODUCT((A$2:A$300001=A2)*...)
  // read the list again at every row of the symbols that came later: minutes)
  Nobody host;
  yc::formula::RangeCache cache(host);
  yc::formula::EV v;
  int lost = 0;
  for (int symbol = 0; symbol < 8; ++symbol) {
    const std::string shared = "total of " + std::to_string(symbol);
    CHECK_FALSE(cache.Recall(shared, &v));
    cache.Remember(shared, yc::formula::EV::S(yc::core::Value::Number(symbol)));
    for (int row = 0; row < 40000; ++row) {
      const std::string own = "count " + std::to_string(symbol) + " " + std::to_string(row);
      if (cache.Recall(own, &v)) ++lost;
      cache.Remember(own, yc::formula::EV::S(yc::core::Value::Number(row)));
      if (row % 100 == 0 && !(cache.Recall(shared, &v) && v.s.number() == symbol)) ++lost;
    }
  }
  CHECK(lost == 0);
}

TEST_CASE("Windows that move down a list, each read by several formulas, leave room for the running total beside them") {
  // (every window made a form of its own to the list's end: 8 GB for 60,000 rows, and the running total read its cells)
  Document d;
  const uint32_t sh = d.wb().sheets[0]->id;
  for (uint32_t r = 0; r < kLong; ++r) d.SetInput(sh, r, 0, std::to_string((r * 7919) % 1000));
  for (uint32_t r = 199; r < kLong; ++r) {
    const std::string w = "A" + std::to_string(r - 198) + ":A" + std::to_string(r + 1), row = std::to_string(r + 1);
    d.SetInput(sh, r, 1, "=AVERAGE(" + w + ")");
    d.SetInput(sh, r, 2, "=(A" + row + "-MIN(" + w + "))/(MAX(" + w + ")-MIN(" + w + "))");
    d.SetInput(sh, r, 3, "=SUM(" + w + ")+COUNT(" + w + ")");
    d.SetInput(sh, r, 4, "=LARGE(" + w + ",5)+SMALL(" + w + ",5)+RANK(A" + row + "," + w + ")");
    d.SetInput(sh, r, 5, "=SUM(A$1:A" + row + ")");
  }
  const auto t = std::chrono::steady_clock::now();
  d.Recalc();
  CHECK(Seconds(t) < yctest::TimeLimit(kLimit / 2));
  double sum = 0, all = 0;
  for (uint32_t r = 0; r < kLong; ++r) {
    all += (r * 7919) % 1000;
    if (r >= kLong - 200) sum += (r * 7919) % 1000;
  }
  CHECK(d.GetValue(sh, kLong - 1, 5).number() == all);
  CHECK(d.GetValue(sh, kLong - 1, 3).number() == sum + 200);
}

TEST_CASE("A conditional format that counts a long list answers for every row in a moment, and follows an edit") {
  Document d;
  const uint32_t sh = d.wb().sheets[0]->id;
  for (uint32_t r = 0; r < kLong; ++r) d.SetInput(sh, r, 6, "ORD-" + std::to_string(r % (kLong - 3)));
  yc::model::CfRule rule;
  rule.type = yc::model::CfType::Expression;
  rule.ranges = {yc::core::Rect{0, 0, kLong - 1, 6}};
  rule.formula1 = "=COUNTIF($G$1:$G$" + std::to_string(kLong) + ",$G1)>1";
  rule.fmt.has_fill = true;
  d.SetCondFormats(sh, {rule});
  auto colored = [&](yc::engine::CondFormatEval& ev) {
    uint32_t n = 0;
    for (uint32_t r = 0; r < kLong; ++r) {
      yc::engine::CfVisual v;
      n += ev.Eval(r, 2, &v);
    }
    return n;
  };
  const auto t = std::chrono::steady_clock::now();
  yc::engine::CondFormatEval before(d.wb(), sh);
  CHECK(colored(before) == 6);
  d.SetInput(sh, 500, 6, "ORD-900");
  yc::engine::CondFormatEval after(d.wb(), sh);
  after.KeepStatsFrom(before);
  CHECK(colored(after) == 8);
  d.SetInput(sh, 500, 40, "elsewhere");  // (the same column of numbers: kept)
  yc::engine::CondFormatEval kept(d.wb(), sh);
  kept.KeepStatsFrom(after);
  CHECK(colored(kept) == 8);
  CHECK(Seconds(t) < yctest::TimeLimit(kLimit / 4));
}
