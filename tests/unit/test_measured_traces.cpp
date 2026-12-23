// SPDX-License-Identifier: Apache-2.0
// Precedents and dependents against Excel itself (excel_measured_traces.inc): which areas Ctrl+[, Ctrl+] and Range.Precedents
// give, and in which order, over 22 sheets of random formulas. The rule was wrong for years where a selection had several
// areas: dependents came area by area, precedents a column at a time (key_diff seed 18601).
#include <catch2/catch_test_macros.hpp>

#include "core/geometry.h"
#include "test_helpers.h"

#include <chrono>
#include <string>
#include <vector>

using yc::core::Rect;

namespace {

struct Asked {
  const char *kind, *from, *areas;
};
struct Traced {
  const char* sheet;
  std::vector<Asked> asked;
};

const std::vector<Traced>& Table() {
  static const std::vector<Traced> t = {
#include "excel_measured_traces.inc"
  };
  return t;
}

std::vector<std::string> Split(const std::string& s, char by) {
  std::vector<std::string> out;
  for (size_t i = 0; i <= s.size();) {
    const size_t e = std::min(s.find(by, i), s.size());
    if (e > i) out.push_back(s.substr(i, e - i));
    i = e + 1;
  }
  return out;
}

}  // namespace

TEST_CASE("Precedents and dependents are Excel's areas in Excel's order") {
  for (const Traced& c : Table()) {
    yctest::Doc t;
    for (const std::string& cell : Split(c.sheet, '|')) t.Set(cell.substr(0, cell.find('=')).c_str(), cell.substr(cell.find('=') + 1));
    t.d.Recalc();
    for (const Asked& a : c.asked) {
      std::vector<Rect> from;
      for (const std::string& r : Split(a.from, ',')) from.push_back(yctest::Doc::Range(r.c_str()));
      std::string got;
      for (const Rect& r : t.d.TraceAreas(t.sheet(), from, a.kind[0] == 'P' || a.kind[0] == 'p', a.kind[0] == 'p' || a.kind[0] == 'd')) {
        got += (got.empty() ? "" : ",") + yc::core::CellA1(r.r0, r.c0) + (r.IsCell() ? "" : ":" + yc::core::CellA1(r.r1, r.c1));
      }
      INFO(c.sheet << "  " << a.kind << " of " << a.from);
      CHECK(got == a.areas);
    }
  }
}

TEST_CASE("Every dependent of a long chain and of a value many rows read is listed") {
  yctest::Doc t;
  const uint32_t sh = t.sheet(), n = 300000;
  t.Set("A1", "1");
  std::string err;
  t.d.SetFormula(sh, 1, 0, "A1+1", &err);
  t.d.FillDown(sh, Rect{1, 0, n - 1, 0});
  t.d.SetFormula(sh, 0, 2, "$A$1*2", &err);
  t.d.FillDown(sh, Rect{0, 2, n - 1, 2});
  t.d.Recalc();
  const auto start = std::chrono::steady_clock::now();
  const std::vector<Rect> all = t.d.TraceAreas(sh, {Rect::Cell(0, 0)}, false, false);
  REQUIRE(all.size() == 2);
  // 200,000 cells was the most a trace visited, and the rest of the chain was left out without a word
  CHECK(all[0] == Rect{0, 2, n - 1, 2});
  CHECK(all[1] == Rect{1, 0, n - 1, 0});
  const std::vector<Rect> prec = t.d.TraceAreas(sh, {Rect::Cell(n - 1, 0)}, true, false);
  REQUIRE(prec.size() == 1);
  CHECK(prec[0] == Rect{0, 0, n - 2, 0});
#ifdef NDEBUG
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - start).count() < yctest::TimeLimit(5));
#endif
}
