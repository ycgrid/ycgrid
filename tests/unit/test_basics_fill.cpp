// SPDX-License-Identifier: Apache-2.0
// AutoFill as Excel 16 does it (measured through COM, Value2 read back): blanks among the source cells, dates by
// days, weekdays, months and years, times, uneven series. Each row is a source in column A (or row 1), the fill and
// the values Excel left in the whole destination, blank cells as "_".
#include <catch2/catch_test_macros.hpp>
#include <catch2/catch_approx.hpp>

#include "engine/navigate.h"
#include "engine/rule_eval.h"
#include "test_helpers.h"

#include <algorithm>
#include <cmath>
#include <cstdlib>
#include <memory>
#include <sstream>
#include <string>
#include <utility>
#include <vector>

using yc::core::Rect;
using yc::core::Value;
namespace model = yc::model;

namespace {

constexpr const char* D = "yyyy-mm-dd";

struct FillCase {
  const char* name;
  std::vector<std::string> seeds;  // "" blank; numbers as numbers, other text as text
  const char* fmt;                 // the seeds' number format, or nullptr
  int type;                        // XlAutoFillType
  const char* dir;                 // down, up, right, left
  int n;                           // cells in the destination
  const char* excel;               // what Excel left in the destination, cell by cell
};

std::vector<std::string> Fill(const FillCase& c) {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const bool vertical = std::string(c.dir) == "down" || std::string(c.dir) == "up";
  const bool back = std::string(c.dir) == "up" || std::string(c.dir) == "left";
  const uint32_t k = static_cast<uint32_t>(c.seeds.size()), n = static_cast<uint32_t>(c.n);
  const uint32_t first = back ? n - k : 0;
  auto cell = [&](uint32_t i) { return vertical ? std::make_pair(i, 0u) : std::make_pair(0u, i); };
  const uint32_t nf = c.fmt ? t.d.wb_mut().styles.mut().InternString(c.fmt) : 0;
  for (uint32_t i = 0; i < k; ++i) {
    const auto [r, col] = cell(first + i);
    if (c.fmt) t.d.ModifyStyle(sh, Rect::Cell(r, col), [nf](model::Style& s) { s.numfmt = nf; });
    const std::string& s = c.seeds[i];
    if (s.empty()) continue;
    char* end = nullptr;
    const double v = std::strtod(s.c_str(), &end);
    t.d.SetValue(sh, r, col, end && *end == 0 ? Value::Number(v) : Value::String(s));
  }
  const auto [r0, c0] = cell(first);
  const auto [r1, c1] = cell(first + k - 1);
  const auto [d0r, d0c] = cell(0);
  const auto [d1r, d1c] = cell(n - 1);
  t.d.AutoFill(sh, Rect{r0, c0, r1, c1}, Rect{d0r, d0c, d1r, d1c}, c.type);
  std::vector<std::string> out;
  for (uint32_t i = 0; i < n; ++i) {
    const auto [r, col] = cell(i);
    const Value& v = t.d.GetValue(sh, r, col);
    if (v.IsEmpty()) out.push_back("_");
    else if (v.IsNumber()) {
      std::ostringstream os;
      os.precision(15);
      os << v.number();
      out.push_back(os.str());
    } else if (v.IsBool()) out.push_back(v.boolean() ? "True" : "False");
    else out.push_back(std::string(v.str()));
  }
  return out;
}

bool Same(const std::string& got, const std::string& want) {
  if (got == want) return true;
  char* e1 = nullptr;
  char* e2 = nullptr;
  const double a = std::strtod(got.c_str(), &e1), b = std::strtod(want.c_str(), &e2);
  if (!e1 || *e1 || !e2 || *e2 || got == "_" || want == "_") return false;
  return std::fabs(a - b) <= 1e-9 * std::max(1.0, std::fabs(b));
}

void Check(const std::vector<FillCase>& cases) {
  for (const auto& c : cases) {
    std::vector<std::string> want;
    std::istringstream is(c.excel);
    for (std::string w; is >> w;) want.push_back(w);
    const auto got = Fill(c);
    bool ok = got.size() == want.size();
    for (size_t i = 0; ok && i < got.size(); ++i) ok = Same(got[i], want[i]);
    std::string g;
    for (const auto& s : got) g += s + " ";
    INFO(c.name << ": YCGrid " << g << "| Excel " << c.excel);
    CHECK(ok);
  }
}

}  // namespace

TEST_CASE("Basics fill: blanks repeat, and the cells around them form one series (measured)") {
  Check({
      {"1,_,5", {"1", "", "5"}, nullptr, 0, "down", 8, "1 _ 5 9 _ 13 17 _"},
      {"1,_,5 up", {"1", "", "5"}, nullptr, 0, "up", 8, "_ -11 -7 _ -3 1 _ 5"},
      {"1,_,5 right", {"1", "", "5"}, nullptr, 0, "right", 8, "1 _ 5 9 _ 13 17 _"},
      {"1,_,5 left", {"1", "", "5"}, nullptr, 0, "left", 8, "_ -11 -7 _ -3 1 _ 5"},
      {"1,_,5 series", {"1", "", "5"}, nullptr, 2, "down", 8, "1 _ 5 9 _ 13 17 _"},
      {"1,_,3,_", {"1", "", "3", ""}, nullptr, 0, "down", 8, "1 _ 3 _ 5 _ 7 _"},
      {"1,_,_,4", {"1", "", "", "4"}, nullptr, 0, "down", 10, "1 _ _ 4 7 _ _ 10 13 _"},
      {"_,1,3", {"", "1", "3"}, nullptr, 0, "down", 8, "_ 1 3 _ 5 7 _ 9"},
      {"_,1,_,3", {"", "1", "", "3"}, nullptr, 0, "down", 10, "_ 1 _ 3 _ 5 _ 7 _ 9"},
      {"1,_", {"1", ""}, nullptr, 0, "down", 8, "1 _ 2 _ 3 _ 4 _"},
      {"5,_,5", {"5", "", "5"}, nullptr, 0, "down", 8, "5 _ 5 5 _ 5 5 _"},
      {"1,_,3,_,5", {"1", "", "3", "", "5"}, nullptr, 0, "down", 10, "1 _ 3 _ 5 7 _ 9 _ 11"},
      // the best-fit line by order when the blanks are only after the numbers
      {"1,2,4,_", {"1", "2", "4", ""}, nullptr, 0, "down", 10,
       "1 2 4 _ 5.33333333333333 6.83333333333333 8.33333333333333 _ 9.83333333333333 11.3333333333333"},
      // on the line through their places when only that is straight
      {"1,2,_,4", {"1", "2", "", "4"}, nullptr, 0, "down", 10, "1 2 _ 4 5 6 _ 8 9 10"},
      // otherwise the best-fit line over the places, blank places filled too
      {"2,_,4,_,8", {"2", "", "4", "", "8"}, nullptr, 0, "down", 10,
       "2 _ 4 _ 8 9.16666666666667 10.6666666666667 12.1666666666667 13.6666666666667 15.1666666666667"},
      {"2,_,4,_,8 series", {"2", "", "4", "", "8"}, nullptr, 2, "down", 10,
       "2 _ 4 _ 8 9.16666666666667 10.6666666666667 12.1666666666667 13.6666666666667 15.1666666666667"},
      {"1,_,2,4", {"1", "", "2", "4"}, nullptr, 0, "down", 10,
       "1 _ 2 4 4.5 5.42857142857143 6.35714285714286 7.28571428571429 8.21428571428571 9.14285714285714"},
      {"1,3,_,5,7", {"1", "3", "", "5", "7"}, nullptr, 0, "down", 10, "1 3 _ 5 7 8.2 9.6 11 12.4 13.8"},
      {"1,_,3,5", {"1", "", "3", "5"}, nullptr, 0, "down", 10,
       "1 _ 3 5 6 7.28571428571429 8.57142857142857 9.85714285714286 11.1428571428571 12.4285714285714"},
      // linear and growth trends: the line (curve) over the places, every cell
      {"1,_,5 linear", {"1", "", "5"}, nullptr, 9, "down", 8, "1 _ 5 7 9 11 13 15"},
      {"1,_,5 growth", {"1", "", "5"}, nullptr, 10, "down", 8,
       "1 _ 5 11.1803398874989 25 55.9016994374947 125 279.508497187474"},
      {"1,_,5 days", {"1", "", "5"}, nullptr, 5, "down", 8, "1 _ 5 1 _ 5 1 _"},
      // text breaks a run of numbers, blanks don't
      {"1,a,_,3", {"1", "a", "", "3"}, nullptr, 0, "down", 8, "1 a _ 3 2 a _ 4"},
      {"1,_,5,a", {"1", "", "5", "a"}, nullptr, 0, "down", 8, "1 _ 5 a 9 _ 13 a"},
      {"1,_,5,_,x", {"1", "", "5", "", "x"}, nullptr, 0, "down", 10, "1 _ 5 _ x 9 _ 13 _ x"},
      {"1,a,3,_,5", {"1", "a", "3", "", "5"}, nullptr, 0, "down", 10, "1 a 3 _ 5 2 a 7 _ 9"},
      {"1,_,a,2", {"1", "", "a", "2"}, nullptr, 0, "down", 10, "1 _ a 2 2 _ a 3 3 _"},
      {"1,2,_,a", {"1", "2", "", "a"}, nullptr, 0, "down", 10, "1 2 _ a 3 4 _ a 5 6"},
      {"a,_,1", {"a", "", "1"}, nullptr, 0, "down", 8, "a _ 1 a _ 2 a _"},
  });
}

TEST_CASE("Basics fill: text series must be evenly spaced, blanks among them repeat (measured)") {
  Check({
      {"Item1,_,Item3", {"Item1", "", "Item3"}, nullptr, 0, "down", 8, "Item1 _ Item3 Item5 _ Item7 Item9 _"},
      {"Jan,_,Mar", {"Jan", "", "Mar"}, nullptr, 0, "down", 8, "Jan _ Mar May _ Jul Sep _"},
      {"Jan,_,Mar series", {"Jan", "", "Mar"}, nullptr, 2, "down", 8, "Jan _ Mar May _ Jul Sep _"},
      {"Jan,_", {"Jan", ""}, nullptr, 0, "down", 8, "Jan _ Feb _ Mar _ Apr _"},
      {"Item1,Item2,_,Item4", {"Item1", "Item2", "", "Item4"}, nullptr, 0, "down", 10,
       "Item1 Item2 _ Item4 Item5 Item6 _ Item8 Item9 Item10"},
      {"Item1,_,Item3,Item5", {"Item1", "", "Item3", "Item5"}, nullptr, 0, "down", 10,
       "Item1 _ Item3 Item5 Item1 _ Item3 Item5 Item1 _"},
      {"Item1,_,Item2,_,Item4", {"Item1", "", "Item2", "", "Item4"}, nullptr, 0, "down", 10,
       "Item1 _ Item2 _ Item4 Item1 _ Item2 _ Item4"},
      {"Item1,Item2,Item4", {"Item1", "Item2", "Item4"}, nullptr, 0, "down", 10,
       "Item1 Item2 Item4 Item1 Item2 Item4 Item1 Item2 Item4 Item1"},
      {"Jan,Feb,Apr", {"Jan", "Feb", "Apr"}, nullptr, 0, "down", 8, "Jan Feb Apr Jan Feb Apr Jan Feb"},
      {"Jan,Feb,Apr series", {"Jan", "Feb", "Apr"}, nullptr, 2, "down", 8, "Jan Feb Apr Jan Feb Apr Jan Feb"},
      {"Q1,Q2,Q4", {"Q1", "Q2", "Q4"}, nullptr, 0, "down", 8, "Q1 Q2 Q4 Q1 Q2 Q4 Q1 Q2"},
  });
}

TEST_CASE("Basics fill: times step by hours, dates repeat when they aren't a series (measured)") {
  Check({
      {"9:00 series", {"0.375"}, "h:mm", 2, "down", 8,
       "0.375 0.416666666666667 0.458333333333333 0.5 0.541666666666667 0.583333333333333 0.625 0.666666666666667"},
      {"9:00 series up", {"0.375"}, "h:mm", 2, "up", 8,
       "0.0833333333333333 0.125 0.166666666666667 0.208333333333333 0.25 0.291666666666667 0.333333333333333 0.375"},
      {"9:00 AM series", {"0.375"}, "h:mm AM/PM", 2, "down", 4, "0.375 0.416666666666667 0.458333333333333 0.5"},
      {"day 1 9:00 series", {"1.375"}, "h:mm", 2, "down", 3, "1.375 1.41666666666667 1.45833333333333"},
      {"9:00,_", {"0.375", ""}, "h:mm", 0, "down", 6, "0.375 _ 0.416666666666667 _ 0.458333333333333 _"},
      {"9:00 linear", {"0.375"}, "h:mm", 9, "down", 3, "0.375 0.375 0.375"},
      {"9:00 days", {"0.375"}, "h:mm", 5, "down", 3, "0.375 0.375 0.375"},
      {"9:00 months", {"0.375"}, "h:mm", 7, "down", 3, "0.375 0.375 0.375"},
      {"9:00 growth", {"0.375"}, "h:mm", 10, "down", 3, "0.375 0.375 0.375"},
      {"9:00,12:00,18:00", {"0.375", "0.5", "0.75"}, "h:mm", 0, "down", 8, "0.375 0.5 0.75 0.375 0.5 0.75 0.375 0.5"},
      {"date linear", {"45292"}, D, 9, "down", 3, "45292 45292 45292"},
      {"date growth", {"45292"}, D, 10, "down", 3, "45292 45292 45292"},
      {"two dates linear", {"45292", "45293"}, D, 9, "down", 4, "45292 45293 45292 45293"},
      {"Jan 1, Feb 1 linear", {"45292", "45323"}, D, 9, "down", 4, "45292 45323 45292 45323"},
      {"Jan 1, 2, 4", {"45292", "45293", "45295"}, D, 0, "down", 8, "45292 45293 45295 45292 45293 45295 45292 45293"},
      {"Jan 1, 2, 4 series", {"45292", "45293", "45295"}, D, 2, "down", 5, "45292 45293 45295 45292 45293"},
      {"Jan 1, Feb 1, Apr 1", {"45292", "45323", "45383"}, D, 0, "down", 5, "45292 45323 45383 45292 45323"},
      {"Jan 1,_,Jan 3", {"45292", "", "45294"}, D, 0, "down", 8, "45292 _ 45294 45296 _ 45298 45300 _"},
      {"Jan 1,2,_,4", {"45292", "45293", "", "45295"}, D, 0, "down", 10,
       "45292 45293 _ 45295 45296 45297 _ 45299 45300 45301"},
      {"Jan 1,_,3,5", {"45292", "", "45294", "45296"}, D, 0, "down", 10,
       "45292 _ 45294 45296 45292 _ 45294 45296 45292 _"},
      {"Jan 1,_,Feb 1", {"45292", "", "45323"}, D, 0, "down", 8, "45292 _ 45323 45352 _ 45383 45413 _"},
      {"Jan 1,_", {"45292", ""}, D, 0, "down", 6, "45292 _ 45293 _ 45294 _"},
      {"Apr 30,_ mmm-yy", {"45412", ""}, "mmm-yy", 0, "down", 6, "45412 _ 45443 _ 45473 _"},
      {"Apr 30, May 31", {"45412", "45443"}, D, 0, "down", 5, "45412 45443 45473 45504 45535"},
      // a date and time a month apart keeps the time; a day and three hours apart steps 1.125 days
      {"Jan 1 9:00, Feb 1 9:00", {"45292.375", "45323.375"}, "yyyy-mm-dd h:mm", 0, "down", 4,
       "45292.375 45323.375 45352.375 45383.375"},
      {"Jan 1 9:00, Jan 2 12:00", {"45292.375", "45293.5"}, "yyyy-mm-dd h:mm", 0, "down", 5,
       "45292.375 45293.5 45294.625 45295.75 45296.875"},
  });
}

TEST_CASE("Basics fill: a series is kept at 15 significant digits (measured)") {
  // Excel 16, measured 2026-12-14 through Range.AutoFill: 0.1, 0.2 fill exactly 0.3 ... 0.7 (the sums gave
  // 0.29999999999999993, and =INT(A4*10) was 2), and a growth trend from 2, 6 exactly 18, 54, 162
  struct Case {
    const char* src;
    std::vector<const char*> seeds;
    int type;
    std::vector<double> want;
  };
  const Case cases[] = {{"A1:A2", {"0.1", "0.2"}, 0, {0.3, 0.4, 0.5, 0.6, 0.7}},
                        {"B1:B2", {"1.1", "1.2"}, 0, {1.3, 1.4, 1.5, 1.6, 1.7}},
                        {"C1:C2", {"0.7", "0.8"}, 2, {0.9, 1.0, 1.1, 1.2, 1.3}},
                        {"D1:D2", {"1", "1.1"}, 9, {1.2, 1.3, 1.4, 1.5, 1.6}},
                        {"E1:E2", {"2", "6"}, 10, {18, 54, 162, 486, 1458}}};
  for (const auto& c : cases) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const char col = c.src[0];
    for (size_t i = 0; i < c.seeds.size(); ++i) t.Set((std::string(1, col) + std::to_string(i + 1)).c_str(), c.seeds[i]);
    t.d.AutoFill(sh, yctest::Doc::Range(c.src), yctest::Doc::Range((std::string(c.src) .substr(0, 2) + ":" + col + "7").c_str()), c.type);
    for (size_t i = 0; i < c.want.size(); ++i) {
      const std::string at = std::string(1, col) + std::to_string(i + 3);
      INFO(c.src << " " << at);
      CHECK(t.V(at.c_str()).number() == c.want[i]);
    }
  }
}

TEST_CASE("Basics fill: Fill Days, Weekdays, Months and Years of dates (measured)") {
  Check({
      // the time of day is dropped
      {"Jan 1 9:00 days", {"45292.375"}, "yyyy-mm-dd h:mm", 5, "down", 3, "45292.375 45293 45294"},
      {"Jan 1 9:00 months", {"45292.375"}, "yyyy-mm-dd h:mm", 7, "down", 3, "45292.375 45323 45352"},
      {"Jan 1 9:00 years", {"45292.375"}, "yyyy-mm-dd h:mm", 8, "down", 3, "45292.375 45658 46023"},
      {"Jan 1 9:00, Jan 2 9:00 weekdays", {"45292.375", "45293.375"}, "yyyy-mm-dd h:mm", 6, "down", 4,
       "45292.375 45293.375 45294 45295"},
      // one date
      {"Feb 29 months", {"45351"}, D, 7, "down", 8, "45351 45382 45412 45443 45473 45504 45535 45565"},
      {"Feb 29 months up", {"45351"}, D, 7, "up", 8, "45138 45169 45199 45230 45260 45291 45322 45351"},
      {"Feb 28 2023 months", {"44985"}, D, 7, "down", 4, "44985 45016 45046 45077"},
      {"Jan 30 months", {"45321"}, D, 7, "down", 4, "45321 45351 45381 45412"},
      {"Feb 28 2024 months", {"45350"}, D, 7, "down", 3, "45350 45379 45410"},
      {"Feb 28 2023 years", {"44985"}, D, 8, "down", 3, "44985 45350 45716"},
      {"Feb 29 years", {"45351"}, D, 8, "down", 5, "45351 45716 46081 46446 46812"},
      {"Sun weekdays", {"45298"}, D, 6, "down", 8, "45298 45299 45300 45301 45302 45303 45306 45307"},
      // two dates a day apart: each moves a month (year) a round
      {"Jan 1, 2 months", {"45292", "45293"}, D, 7, "down", 8, "45292 45293 45323 45324 45352 45353 45383 45384"},
      {"Jan 1, 2 months up", {"45292", "45293"}, D, 7, "up", 8, "45200 45201 45231 45232 45261 45262 45292 45293"},
      {"Jan 1, 2 years", {"45292", "45293"}, D, 8, "down", 8, "45292 45293 45658 45659 46023 46024 46388 46389"},
      {"Jan 1, 2, 3 months", {"45292", "45293", "45294"}, D, 7, "down", 8, "45292 45293 45294 45323 45324 45325 45352 45353"},
      {"Jan 1, 1 months", {"45292", "45292"}, D, 7, "down", 4, "45292 45292 45323 45323"},
      {"Jan 1, 1 years", {"45292", "45292"}, D, 8, "down", 4, "45292 45292 45658 45658"},
      {"Jan 2, 1 months", {"45293", "45292"}, D, 7, "down", 6, "45293 45292 45324 45323 45353 45352"},
      // a month apart: by months, Days keeps the 31 days, Years moves each a year a round
      {"Jan 1, Feb 1 days", {"45292", "45323"}, D, 5, "down", 8, "45292 45323 45354 45385 45416 45447 45478 45509"},
      {"Jan 1, Feb 1 years", {"45292", "45323"}, D, 8, "down", 8, "45292 45323 45658 45689 46023 46054 46388 46419"},
      {"Jan 1, Feb 1 years up", {"45292", "45323"}, D, 8, "up", 8, "44197 44228 44562 44593 44927 44958 45292 45323"},
      {"Feb 1, Jan 1 months", {"45323", "45292"}, D, 7, "down", 4, "45323 45292 45261 45231"},
      {"Jan 1, Feb 1, Mar 1 days", {"45292", "45323", "45352"}, D, 5, "down", 5, "45292 45323 45352 45383 45413"},
      {"Jan 1, 2, 4 months up", {"45292", "45293", "45295"}, D, 7, "up", 8, "45293 45295 45292 45293 45295 45292 45293 45295"},
      {"Jan 1, Feb 1, Apr 1 months", {"45292", "45323", "45383"}, D, 7, "down", 5, "45292 45323 45383 45292 45323"},
      {"Jan 1, 2, 4 days", {"45292", "45293", "45295"}, D, 5, "down", 5, "45292 45293 45295 45292 45293"},
      {"Jan 1, 3, 5 days", {"45292", "45294", "45296"}, D, 5, "down", 5, "45292 45294 45296 45298 45300"},
      {"Jan 1 2024, 2026 years", {"45292", "46023"}, D, 8, "down", 4, "45292 46023 46753 47484"},
      {"Jan 1 2024, Mar 1 2026 years", {"45292", "46082"}, D, 8, "down", 6, "45292 46082 45658 46447 46023 46813"},
      {"Jan 1, 2026, 2027 years", {"45292", "46023", "46388"}, D, 8, "down", 5, "45292 46023 46388 45292 46023"},
      {"Jan 31, Feb 29 years", {"45322", "45351"}, D, 8, "down", 6, "45322 45351 45688 45716 46053 46081"},
      // others move by as many days as the first did...
      {"Jan 15, Feb 1 months", {"45306", "45323"}, D, 7, "down", 8, "45306 45323 45337 45354 45366 45383 45397 45414"},
      {"Jan 31, Feb 1 months", {"45322", "45323"}, D, 7, "down", 8, "45322 45323 45351 45354 45382 45383 45412 45414"},
      {"Jan 31, Feb 28 months", {"45322", "45350"}, D, 7, "down", 6, "45322 45350 45351 45381 45382 45410"},
      {"Jan 1, Feb 29 months", {"45292", "45351"}, D, 7, "down", 8, "45292 45351 45323 45382 45352 45411 45383 45442"},
      {"Feb 29, Mar 15 months", {"45351", "45366"}, D, 7, "down", 8, "45351 45366 45382 45395 45412 45426 45443 45456"},
      {"Jan 1, Mar 10 months", {"45292", "45361"}, D, 7, "down", 6, "45292 45361 45323 45392 45352 45421"},
      {"Jan 1, Dec 31 months", {"45292", "45657"}, D, 7, "down", 8, "45292 45657 45323 45688 45352 45717 45383 45748"},
      {"Feb 20, Mar 10 years", {"45342", "45361"}, D, 8, "down", 4, "45342 45361 45708 45727"},
      {"Jan 1, Dec 31 years", {"45292", "45657"}, D, 8, "down", 6, "45292 45657 45658 46023 46023 46388"},
      {"Jan 1 2023, Feb 28 2023 years", {"44927", "44985"}, D, 8, "down", 6, "44927 44985 45292 45350 45658 45716"},
      // ...except a date in the first one's month, which moves as the first does
      {"Jan 1, Jan 31 months", {"45292", "45322"}, D, 7, "down", 8, "45292 45322 45323 45351 45352 45382 45383 45412"},
      {"Jan 15, Jan 31 months", {"45306", "45322"}, D, 7, "down", 4, "45306 45322 45337 45351"},
      {"Jan 1, Jan 30 months", {"45292", "45321"}, D, 7, "down", 8, "45292 45321 45323 45351 45352 45381 45383 45412"},
      {"Feb 1, Feb 29 months", {"45323", "45351"}, D, 7, "down", 8, "45323 45351 45352 45382 45383 45412 45413 45443"},
      {"Feb 10, Feb 28 2023 months", {"44967", "44985"}, D, 7, "down", 6, "44967 44985 44995 45016 45026 45046"},
      // others count as days of the first's month: Mar 1 after Feb 29 is Feb 30, and a day up to 30 the new month
      // lacks is its last day (Feb 28, 2025; Feb 29, 2028)...
      {"Feb 29, Mar 1 years", {"45351", "45352"}, D, 8, "down", 10, "45351 45352 45716 45716 46081 46081 46446 46446 46812 46812"},
      {"Feb 29, Mar 1 years up", {"45351", "45352"}, D, 8, "up", 10, "43890 43890 44255 44255 44620 44620 44985 44985 45351 45352"},
      {"Feb 28, Mar 1 years", {"45350", "45352"}, D, 8, "down", 10, "45350 45352 45716 45716 46081 46081 46446 46446 46811 46812"},
      {"Feb 28, 29, Mar 1 years", {"45350", "45351", "45352"}, D, 8, "down", 12,
       "45350 45351 45352 45716 45716 45716 46081 46081 46081 46446 46446 46446"},
      {"Feb 28, Mar 1 2023 years", {"44985", "44986"}, D, 8, "down", 10, "44985 44986 45350 45351 45716 45716 46081 46081 46446 46446"},
      {"Feb 27, Mar 1 2023 years up", {"44984", "44986"}, D, 8, "up", 10, "43523 43524 43888 43890 44254 44255 44619 44620 44984 44986"},
      {"Feb 27, Mar 2 2023 years", {"44984", "44987"}, D, 8, "down", 10, "44984 44987 45349 45351 45715 45716 46080 46081 46445 46446"},
      {"Feb 28, Mar 1 months", {"45350", "45352"}, D, 7, "down", 28,
       "45350 45352 45379 45381 45410 45412 45440 45442 45471 45473 45501 45503 45532 45534 45563 45565 45593 45595 45624 45626 "
       "45654 45656 45685 45687 45716 45716 45744 45746"},
      // ...and day 31 or later runs on into the next month (Feb 31, 2025 is Mar 3; Sep 31 is Oct 1)
      {"Feb 29, Mar 2 years", {"45351", "45353"}, D, 8, "down", 10, "45351 45353 45716 45719 46081 46084 46446 46449 46812 46814"},
      {"Feb 26, Mar 3 2023 years", {"44983", "44988"}, D, 8, "down", 10, "44983 44988 45348 45353 45714 45719 46079 46084 46444 46449"},
      {"Sep 30, Oct 1 years", {"45565", "45566"}, D, 8, "down", 10, "45565 45566 45930 45931 46295 46296 46660 46661 47026 47027"},
      {"Feb 29, Mar 2 months", {"45351", "45353"}, D, 7, "down", 10, "45351 45353 45382 45382 45412 45413 45443 45443 45473 45474"},
      // Fill Years of month ends keeps them month ends
      {"Jan 31, Feb 28 2023 years", {"44957", "44985"}, D, 8, "down", 10, "44957 44985 45322 45351 45688 45716 46053 46081 46418 46446"},
      {"Feb 28 2023, Feb 29 2024 years", {"44985", "45351"}, D, 8, "down", 10,
       "44985 45351 45716 46081 46446 46812 47177 47542 47907 48273"},
      // dates each whole months after the one before, without one step for them all, repeat whatever the fill
      {"Jan 31, Feb 29, Mar 29", {"45322", "45351", "45380"}, D, 0, "down", 12,
       "45322 45351 45380 45322 45351 45380 45322 45351 45380 45322 45351 45380"},
      {"Jan 31, Feb 29, Mar 29 days", {"45322", "45351", "45380"}, D, 5, "down", 12,
       "45322 45351 45380 45322 45351 45380 45322 45351 45380 45322 45351 45380"},
      {"Jan 31, Feb 29, Mar 29 months", {"45322", "45351", "45380"}, D, 7, "down", 12,
       "45322 45351 45380 45322 45351 45380 45322 45351 45380 45322 45351 45380"},
      {"Oct 31, Nov 30, Dec 30 years", {"45596", "45626", "45656"}, D, 8, "down", 12,
       "45596 45626 45656 45596 45626 45656 45596 45626 45656 45596 45626 45656"},
      {"Mar 31, Apr 30, May 30 weekdays", {"45382", "45412", "45442"}, D, 6, "down", 12,
       "45382 45412 45442 45382 45412 45442 45382 45412 45442 45382 45412 45442"},
      {"Jun 30, Jul 30, Sep 30 days up", {"45107", "45137", "45199"}, D, 5, "up", 12,
       "45107 45137 45199 45107 45137 45199 45107 45137 45199 45107 45137 45199"},
  });
}

TEST_CASE("Basics fill: Fill Weekdays from two dates steps days, weeks or months (measured)") {
  Check({
      {"Mon, Tue", {"45292", "45293"}, D, 6, "down", 8, "45292 45293 45294 45295 45296 45299 45300 45301"},
      {"Tue, Mon", {"45293", "45292"}, D, 6, "down", 8, "45293 45292 45289 45288 45287 45286 45285 45282"},
      {"Fri, Sat", {"45296", "45297"}, D, 6, "down", 8, "45296 45297 45300 45301 45302 45303 45306 45307"},
      {"Sat, Sun", {"45297", "45298"}, D, 6, "down", 8, "45297 45298 45300 45301 45302 45303 45306 45307"},
      {"Jan 1, 1", {"45292", "45292"}, D, 6, "down", 4, "45292 45292 45292 45292"},
      {"Mon, Wed", {"45292", "45294"}, D, 6, "down", 8, "45292 45294 45299 45301 45306 45308 45313 45315"},
      {"Mon, Wed up", {"45292", "45294"}, D, 6, "up", 8, "45271 45273 45278 45280 45285 45287 45292 45294"},
      {"Mon, Sat", {"45292", "45297"}, D, 6, "down", 8, "45292 45297 45299 45303 45306 45310 45313 45317"},
      {"Mon, Sun", {"45292", "45298"}, D, 6, "down", 6, "45292 45298 45299 45303 45306 45310"},
      {"Fri, Mon", {"45296", "45299"}, D, 6, "down", 8, "45296 45299 45303 45306 45310 45313 45317 45320"},
      {"Mon, Fri back", {"45299", "45296"}, D, 6, "down", 6, "45299 45296 45306 45303 45313 45310"},
      {"Mon, Mon", {"45292", "45299"}, D, 6, "down", 8, "45292 45299 45299 45306 45306 45313 45313 45320"},
      {"Jan 1, 3, 5", {"45292", "45294", "45296"}, D, 6, "down", 8, "45292 45294 45296 45299 45301 45303 45306 45308"},
      {"Jan 1, 2, 3", {"45292", "45293", "45294"}, D, 6, "down", 8, "45292 45293 45294 45295 45296 45299 45300 45301"},
      {"Jan 1, 9", {"45292", "45300"}, D, 6, "down", 8, "45292 45300 45323 45331 45352 45359 45383 45391"},
      {"Jan 1, 18", {"45292", "45309"}, D, 6, "down", 8, "45292 45309 45323 45338 45352 45369 45383 45400"},
      {"Jan 1, 31", {"45292", "45322"}, D, 6, "down", 10, "45292 45322 45323 45351 45352 45380 45383 45412 45413 45443"},
      {"Jan 1, Feb 10", {"45292", "45332"}, D, 6, "down", 8, "45292 45332 45323 45363 45352 45392 45383 45422"},
      {"Jan 1, Dec 23", {"45292", "45283"}, D, 6, "down", 8, "45292 45283 45323 45314 45352 45343 45383 45373"},
      {"Jan 1, Dec 31", {"45292", "45657"}, D, 6, "down", 8, "45292 45657 45323 45688 45352 45716 45383 45748"},
      {"Jan 15, Feb 1", {"45306", "45323"}, D, 6, "down", 8, "45306 45323 45337 45352 45366 45383 45397 45414"},
      {"Feb 29, Mar 15", {"45351", "45366"}, D, 6, "down", 8, "45351 45366 45380 45394 45412 45426 45443 45456"},
      {"Jan 31, Feb 15", {"45322", "45337"}, D, 6, "down", 8, "45322 45337 45351 45366 45380 45397 45412 45428"},
      // dates a month apart step by months, a weekend moved back to Friday
      {"Jan 1, Feb 1", {"45292", "45323"}, D, 6, "down", 8, "45292 45323 45352 45383 45413 45443 45474 45505"},
      {"Jan 1, Feb 1 up", {"45292", "45323"}, D, 6, "up", 8, "45107 45139 45170 45198 45231 45261 45292 45323"},
      {"Jul 1, Aug 1", {"45474", "45505"}, D, 6, "down", 10, "45474 45505 45534 45566 45597 45625 45658 45688 45716 45748"},
      {"Jan 15, Feb 15", {"45306", "45337"}, D, 6, "down", 8, "45306 45337 45366 45397 45427 45457 45488 45519"},
      {"Jan 1, Feb 1, Mar 1", {"45292", "45323", "45352"}, D, 6, "down", 8, "45292 45323 45352 45383 45413 45443 45474 45505"},
      {"Jan 1 2024, 2025, 2026", {"45292", "45658", "46023"}, D, 6, "down", 5, "45292 45658 46023 46388 46752"},
      {"Jan 1, 2, 4", {"45292", "45293", "45295"}, D, 6, "down", 5, "45292 45293 45295 45292 45293"},
      {"Jan 1,_,Jan 2", {"45292", "", "45293"}, D, 6, "down", 8, "45292 _ 45293 45294 _ 45295 45296 _"},
  });
}

TEST_CASE("AutoFill of seeds of several kinds, run by run, as Excel 16 does it (measured)") {
  struct Case {
    const char* dir;
    std::vector<std::string> seeds;  // typed into B1 down (B6 up from it)
    std::vector<std::string> want;   // the filled cells: a number, text, or "F" for a formula
    int type = 0;                    // XlAutoFillType
  };
  const Case cases[] = {
      {"down", {"Item0", "=NA()"}, {"Item1", "F", "Item2", "F", "Item3"}},
      {"down", {"5", "=A1"}, {"6", "F", "7", "F", "8"}},
      {"down", {"1", "2", "=A1"}, {"3", "4", "F", "5", "6"}},
      {"down", {"=1+1", "Mon"}, {"F", "Tue", "F", "Wed", "F"}},
      {"down", {"9:30", "a"}, {"0.4375", "a", "0.479166666666667", "a", "0.520833333333333"}},
      {"down", {"9:30", "a", "b"}, {"0.4375", "a", "b", "0.479166666666667", "a"}},
      {"down", {"1", "9:30"}, {"2", "0.4375", "3", "0.479166666666667", "4"}},
      {"down", {"9:30", "2024/1/1"}, {"0.4375", "45293", "0.479166666666667", "45294", "0.520833333333333"}},
      {"down", {"50%", "1,000"}, {"1.5", "1001", "2.5", "1002", "3.5"}},
      {"down", {"$5", "1,000"}, {"6", "1001", "7", "1002", "8"}},
      {"down", {"10%", "20.5%"}, {"0.31", "0.415", "0.52", "0.625", "0.73"}},
      {"down", {"1", "1,000"}, {"1999", "2998", "3997", "4996", "5995"}},
      {"down", {"1:00", "0:00"}, {"0.958333333333333", "0.916666666666667", "0.875", "0.833333333333334", "0.791666666666667"}},
      {"up", {"0:30", "a"}, {"0.9375", "a", "0.979166666666667", "a"}},
      {"down", {"12/2024", "a"}, {"45658", "a", "45689", "a", "45717"}},
      {"up", {"Item10", "Item2", "a99"}, {"Item18", "a98"}},
      {"down", {"Item-1", "1.5x", "1.5x"}, {"Item-2", "1.5x", "1.5x"}},
      {"down", {"1.5x", "=A1", "R2D2"}, {"1.6x", "F", "R2D3", "1.7x"}},
      // Fill Days (5), Weekdays (6), Months (7), Years (8), Linear (9), Growth (10), Values (4): texts repeat but the
      // day and month names the type steps; numbers among texts: by the unit (dates), by one (linear), or repeat
      {"down", {"Mon"}, {"Tue", "Wed", "Thu", "Fri", "Sat"}, 5},
      {"down", {"Mon"}, {"Tue", "Wed", "Thu", "Fri", "Mon"}, 6},
      {"down", {"Fri"}, {"Mon", "Tue", "Wed", "Thu", "Fri"}, 6},
      {"down", {"Mon", "Wed"}, {"Fri", "Tue", "Thu", "Mon", "Wed"}, 6},
      {"down", {"Jan"}, {"Feb", "Mar", "Apr", "May", "Jun"}, 7},
      {"down", {"Jan", "Mar"}, {"May", "Jul", "Sep", "Nov", "Jan"}, 7},
      {"down", {"Jan"}, {"Jan", "Jan", "Jan", "Jan", "Jan"}, 8},
      {"down", {"Jan"}, {"Jan", "Jan", "Jan", "Jan", "Jan"}, 5},
      {"down", {"Jan"}, {"Jan", "Jan", "Jan", "Jan", "Jan"}, 9},
      {"down", {"Monday"}, {"Monday", "Monday", "Monday", "Monday", "Monday"}, 7},
      {"down", {"Item1"}, {"Item1", "Item1", "Item1", "Item1", "Item1"}, 5},
      {"down", {"x-1"}, {"x-1", "x-1", "x-1", "x-1", "x-1"}, 5},
      {"down", {"Q4", "1a2"}, {"Q4", "1a2", "Q4", "1a2", "Q4"}, 7},
      {"down", {"Item1", "Item3"}, {"Item1", "Item3", "Item1", "Item3", "Item1"}, 9},
      {"down", {"5", "a"}, {"6", "a", "7", "a", "8"}, 9},
      {"down", {"1", "2", "a"}, {"3", "4", "a", "5", "6"}, 9},
      {"down", {"5", "a"}, {"5", "a", "5", "a", "5"}, 10},
      {"down", {"5", "a"}, {"5", "a", "5", "a", "5"}, 5},
      {"down", {"2024/1/31", "a"}, {"45351", "a", "45382", "a", "45412"}, 7},
      {"down", {"9:30", "a"}, {"0.395833333333333", "a", "0.395833333333333", "a", "0.395833333333333"}, 5},
      {"down", {"Item1", "a"}, {"Item2", "a", "Item3", "a", "Item4"}, 4},
      {"down", {"Item1", "a"}, {"Item2", "a", "Item3", "a", "Item4"}, 2},
      {"down", {"-5", "=ROW()"}, {"-4", "F", "-3", "F", "-2"}, 4},
      {"down", {"Mon", "Feb"}, {"Tue", "Feb", "Wed", "Feb", "Thu"}, 5},
      {"down", {"2023/12/31", "9:00"}, {"45292", "0.375"}, 6},
  };
  for (const Case& c : cases) {
    std::string name = std::string(c.dir) + " type " + std::to_string(c.type);
    for (const auto& sd : c.seeds) name += " " + sd;
    INFO(name);
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const bool up = std::string(c.dir) == "up";
    const uint32_t k = static_cast<uint32_t>(c.seeds.size()), n = k + static_cast<uint32_t>(c.want.size());
    const uint32_t first = up ? 10 - k : 0;  // the seeds' first row (0-based)
    for (uint32_t i = 0; i < k; ++i) t.Set(("B" + std::to_string(first + i + 1)).c_str(), c.seeds[i]);
    const Rect src{first, 1, first + k - 1, 1};
    const Rect dest = up ? Rect{10 - n, 1, 9, 1} : Rect{0, 1, n - 1, 1};
    t.d.AutoFill(sh, src, dest, c.type);
    t.d.Recalc();
    for (uint32_t i = 0; i < c.want.size(); ++i) {
      const uint32_t row = up ? 10 - n + i : k + i;
      const std::string at = "B" + std::to_string(row + 1);
      const std::string& w = c.want[i];
      INFO(at << " " << w);
      char* end = nullptr;
      const double num = std::strtod(w.c_str(), &end);
      if (w == "F") {
        CHECK(t.F(at.c_str()).rfind('=', 0) == 0);
      } else if (end && *end == 0) {
        REQUIRE(t.V(at.c_str()).IsNumber());
        CHECK(std::fabs(t.V(at.c_str()).number() - num) < 1e-9);
      } else {
        REQUIRE(t.V(at.c_str()).IsString());
        CHECK(std::string(t.V(at.c_str()).str()) == w);
      }
    }
  }
}

TEST_CASE("Fill Down, Fill Right and the fill handle carry data validation and no notes (Excel 16, measured)") {
  // measured 2026-11-19 through FillRight, FillDown and AutoFill: a list rule comes with the cell, its note doesn't;
  // a source without a rule takes the destination's away; two source cells, one with a rule, repeat that way; a
  // relative list =G1:G2 filled from H1 to H3 is =G3:G4 there. YCGrid's fills left the rules behind
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  model::DvRule list;
  list.type = model::DvType::List;
  list.formula1 = "Buy,Sell";
  auto dv = [&](const char* a1) {
    const auto p = yctest::Doc::P(a1);
    return yc::engine::FindValidation(*t.d.S(sh), p.row, p.col);
  };
  for (const char* a : {"A6", "A10", "A14"}) {
    t.Set(a, "5");
    t.d.SetValidation(sh, yctest::Doc::Range(a), list);
    const auto p = yctest::Doc::P(a);
    t.d.SetNote(sh, p.row, p.col, "me", "n");
  }
  t.d.FillRight(sh, yctest::Doc::Range("A6:C6"));
  REQUIRE(dv("C6"));
  CHECK(dv("C6")->formula1 == "Buy,Sell");
  CHECK(t.d.S(sh)->notes->count((uint64_t{5} << 16) | 2) == 0);
  t.d.FillDown(sh, yctest::Doc::Range("A10:A12"));
  CHECK(dv("A12"));
  t.d.AutoFill(sh, yctest::Doc::Range("A14"), yctest::Doc::Range("A14:A16"));
  CHECK(dv("A16"));
  // a source without a rule takes the destination's away
  model::DvRule whole;
  whole.type = model::DvType::WholeNumber;
  whole.formula1 = "0";
  whole.formula2 = "9";
  t.d.SetValidation(sh, yctest::Doc::Range("C20"), whole);
  t.Set("C19", "1");
  t.d.FillDown(sh, yctest::Doc::Range("C19:C20"));
  CHECK_FALSE(dv("C20"));
  // a pattern of two source cells repeats
  t.d.SetValidation(sh, yctest::Doc::Range("E1"), list);
  t.Set("E1", "1");
  t.Set("E2", "2");
  t.d.AutoFill(sh, yctest::Doc::Range("E1:E2"), yctest::Doc::Range("E1:E6"));
  CHECK(dv("E3"));
  CHECK_FALSE(dv("E4"));
  CHECK(dv("E5"));
  CHECK_FALSE(dv("E6"));
  // a relative list moves with the cells: H3's items are G3:G4's
  t.Set("G1", "a");
  t.Set("G2", "b");
  t.Set("G3", "c");
  t.Set("G4", "d");
  model::DvRule rel;
  rel.type = model::DvType::List;
  rel.formula1 = "=G1:G2";
  t.d.SetValidation(sh, yctest::Doc::Range("H1"), rel);
  t.d.FillDown(sh, yctest::Doc::Range("H1:H3"));
  REQUIRE(dv("H3"));
  const auto items = yc::engine::ValidationList(t.d.wb(), sh, *dv("H3"), 2, 7);
  CHECK(items == std::vector<std::string>{"c", "d"});
  // one rule each: the rules grew, none was added (C20's went with its cell)
  CHECK(t.d.S(sh)->validations->size() == 5);
}

TEST_CASE("feature walk f2-27: AutoFill without formatting carries data validation, formats only doesn't (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  model::DvRule list;
  list.type = model::DvType::List;
  list.formula1 = "10,20,30,40,50";
  for (const char* a : {"B2", "B3", "B4", "D2", "D3", "D4"}) t.Set(a, "10");
  t.d.SetValidation(sh, yctest::Doc::Range("B2:B4"), list);
  t.d.SetValidation(sh, yctest::Doc::Range("D2:D4"), list);
  t.d.AutoFill(sh, yctest::Doc::Range("B2:B4"), yctest::Doc::Range("B2:B6"), 4);  // xlFillValues
  t.d.AutoFill(sh, yctest::Doc::Range("D2:D4"), yctest::Doc::Range("D2:D6"), 3);  // xlFillFormats
  CHECK(yc::engine::FindValidation(*t.d.S(sh), 5, 1));
  CHECK_FALSE(yc::engine::FindValidation(*t.d.S(sh), 5, 3));
}

namespace {

struct BlockFill {
  const char* dir;
  int type;
  const char* src;
  const char* excel;
};

const BlockFill kBlockFills[] = {
#include "excel_measured_fills.inc"
};

std::vector<std::vector<std::string>> Rows(const std::string& text) {
  std::vector<std::vector<std::string>> out;
  std::stringstream rows(text + ";");
  for (std::string row; std::getline(rows, row, ';');) {
    out.emplace_back();
    std::stringstream cells(row + "|");
    for (std::string x; std::getline(cells, x, '|');) out.back().push_back(x);
  }
  return out;
}

}  // namespace

TEST_CASE("autofill: blocks of several lanes as Excel 16 fills them") {
  for (const BlockFill& c : kBlockFills) {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    const auto src = Rows(c.src), want = Rows(c.excel);
    const std::string dir = c.dir;
    const uint32_t n = static_cast<uint32_t>(src.size()), m = static_cast<uint32_t>(src[0].size());
    for (uint32_t r = 0; r < n; ++r) {
      for (uint32_t k = 0; k < m; ++k) {
        if (!src[r][k].empty()) t.d.SetInput(sh, 2 + r, 2 + k, src[r][k]);
      }
    }
    const Rect from{2, 2, 1 + n, 1 + m};
    Rect to = from;
    if (dir == "down") to.r1 += 3;
    else if (dir == "right") to.c1 += 3;
    else if (dir == "up") to.r0 -= 2;
    else to.c0 -= 2;
    t.d.AutoFill(sh, from, to, c.type);
    std::string got;
    for (uint32_t r = to.r0; r <= to.r1; ++r) {
      if (r > to.r0) got += ";";
      for (uint32_t k = to.c0; k <= to.c1; ++k) {
        if (k > to.c0) got += "|";
        const std::string f = t.d.GetFormulaA1(sh, r, k);
        const Value& v = t.d.GetValue(sh, r, k);
        if (!f.empty()) got += f;
        else if (v.IsNumber()) {
          std::ostringstream o;
          o.precision(15);
          o << v.number();
          got += o.str();
        } else if (v.IsBool()) got += v.boolean() ? "TRUE" : "FALSE";
        else if (v.IsString()) got += v.str();
      }
    }
    INFO(c.dir << " " << c.type << " " << c.src);
    CHECK(got == c.excel);
  }
}

TEST_CASE("Basics fill: a growth that goes down, a date with no such year and a filter's rows given by their cells (Excel 16, measured)") {
  yctest::Doc t;
  t.Set("A1", "2");
  t.d.FillSeries(t.sheet(), yctest::Doc::Range("A1:A8"), true, 1, 0, 0.5, true, 46100);  // Growth, step 0.5, stop 46100
  CHECK(t.V("A2").IsEmpty());
  t.d.FillSeries(t.sheet(), yctest::Doc::Range("A1:A4"), true, 1, 0, 0.5, true, 0.3);
  CHECK(t.N("A2") == 1);
  CHECK(t.N("A3") == 0.5);
  CHECK(t.V("A4").IsEmpty());
  t.Set("B1", "3");
  t.d.FillSeries(t.sheet(), yctest::Doc::Range("B1:B8"), true, 2, 3, -1, true, 46100);  // Date, Year, step -1: before 1900
  CHECK(t.V("B2").IsEmpty());
  t.Set("D1", "h");
  t.Set("D2", "1");
  t.d.SetAutoFilter(t.sheet(), yctest::Doc::Range("D1:D4"));
  // up to the sheet's last cell, row 3 here (Range("A1:A11").AutoFilter over A1:A8 is A1:A8: Excel 16, measured
  // 2026-12-08 on fresh sheets, data_diff seed 930; B3:C6 "kept" before was measured with row 6 used beside it)
  CHECK(t.d.S(t.sheet())->autofilter->range == yctest::Doc::Range("D1:D3"));
}

TEST_CASE("Basics: a table's header that looks like a number is edited without an apostrophe (Excel 16, measured)") {
  yctest::Doc t;
  t.Set("A1", "7");
  t.Set("A2", "1");
  std::string err;
  REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:A2"), true, "TableStyleMedium2", &err) != 0);
  CHECK(t.F("A1") == "7");
}

TEST_CASE("Goal Seek solves what Excel 16's solves (measured), from starts far from the solution too") {
  struct Case {
    const char* formula;
    double target, start, want;
  };
  static const Case kCases[] = {
      {"=EXP(A1)", 50, 0, 3.91201}, {"=A1^3-5", 25, 0.05, 3.10723}, {"=1/A1", 10, 5, 0.1},      {"=A1^3", 3.3, 0.05, 1.48881},
      {"=SQRT(A1)+1", 25, 100, 576}, {"=A1*(1+2/10)^5", 3.3, 0, 1.3262}, {"=-3*A1+5", 3.3, 1, 0.566667}, {"=EXP(A1)", 0.5, 5, -0.692},
      {"=A1^3", -5, 100, -1.71}, {"=SQRT(A1)-3", 10, 0.05, 169},
  };
  for (const Case& c : kCases) {
    INFO(c.formula << " = " << c.target << " from " << c.start);
    yctest::Doc t;
    t.Set("A1", std::to_string(c.start));
    t.Set("B1", c.formula);
    const auto r = t.d.GoalSeek(t.sheet(), 0, 1, c.target, t.sheet(), 0, 0);
    CHECK(r.found);
    CHECK(std::fabs(t.N("A1") - c.want) < std::max(0.02, std::fabs(c.want) * 0.001));
    CHECK(std::fabs(t.N("B1") - c.target) <= 0.001);
  }
  yctest::Doc t;  // no solution: the closest value found stays
  t.Set("A1", "1");
  t.Set("B1", "=SQRT(A1)+2");
  CHECK_FALSE(t.d.GoalSeek(t.sheet(), 0, 1, 0, t.sheet(), 0, 0).found);
}

TEST_CASE("Consolidate puts a later source's new label before the one that follows it there (Excel 16, measured)") {
  struct Case {
    const char* a;
    const char* b;
    const char* want;
  };
  static const Case kCases[] = {{"fc", "dce", "fdce"}, {"cab", "afcc", "fcab"}, {"dcac", "fbca", "dfbca"}, {"fda", "aefd", "efda"}, {"cce", "daec", "cdae"}, {"bf", "adfb", "badf"}};
  for (const Case& c : kCases) {
    INFO(c.a << " and " << c.b);
    yctest::Doc t;
    auto put = [&](const char* s, uint32_t col) {
      uint32_t n = 0;
      for (; s[n]; ++n) {
        t.d.SetInput(t.sheet(), n, col, std::string(1, s[n]));
        t.d.SetInput(t.sheet(), n, col + 1, "1");
      }
      return yc::core::Rect{0, col, n - 1, col + 1};
    };
    const auto a = put(c.a, 0), b = put(c.b, 3);
    std::string err;
    REQUIRE(t.d.Consolidate(t.sheet(), 0, 10, {{t.sheet(), a}, {t.sheet(), b}}, 0, false, true, &err, false));
    std::string got;
    for (uint32_t r = 0; r < 12; ++r) got += t.d.GetInputText(t.sheet(), r, 10);
    CHECK(got == c.want);
  }
}

TEST_CASE("a series works each value out from its start, to Excel 16's last bit; fractional steps of months and weekdays (measured)") {
  struct Case {
    int type, unit;
    double step, start;
    std::vector<double> want;
  };
  const std::vector<Case> cases = {
      {0, 0, 0.1, 3, {3.1, 3.2, 3.3, 3.4, 3.5, 3.6, 3.7, 3.8, 3.9, 4.0, 4.1}},
      {0, 0, 1.1, 3, {4.1, 5.2, 6.300000000000001, 7.4, 8.5, 9.600000000000001, 10.700000000000001, 11.8}},
      {1, 0, 0.3, 0.1, {0.03, 0.009, 0.0027, 0.00081, 0.000243, 7.29e-05, 2.187e-05, 6.5609999999999995e-06}},
      {2, 0, 2.7, 46000, {46002.7, 46005.4, 46008.1, 46010.8, 46013.5}},
      {2, 1, 1.5, 46000, {46001, 46003, 46006, 46008, 46009, 46013, 46014}},
      {2, 1, 0.5, 46053, {46055, 46055, 46055, 46056, 46056, 46057, 46057}},
      {2, 1, -1.5, 46000, {45996, 45995, 45993, 45992, 45988}},
      {2, 2, 1.5, 46053, {46081, 46142, 46173, 46234, 46265}},
      {2, 2, -0.5, 46053, {46022, 46022, 45991, 45991, 45961}},
      {2, 3, 2.7, 45351, {46081, 47177, 48273, 49003}},
  };
  for (const Case& c : cases) {
    yctest::Doc t;
    t.d.SetValue(t.sheet(), 0, 0, yc::core::Value::Number(c.start), yc::engine::kSrcUser);
    t.d.Begin("Series");
    t.d.FillSeries(t.sheet(), yc::core::Rect{0, 0, static_cast<uint32_t>(c.want.size()), 0}, true, c.type, c.unit, c.step, false, 0);
    t.d.Commit();
    for (size_t k = 0; k < c.want.size(); ++k) {
      INFO(c.type << " unit " << c.unit << " step " << c.step << " from " << c.start << ", value " << k + 1);
      CHECK(t.d.GetValue(t.sheet(), static_cast<uint32_t>(k + 1), 0).AsDouble() == c.want[k]);
    }
  }
  yctest::Doc t;  // before 1900: #NUM!
  t.d.SetValue(t.sheet(), 0, 0, yc::core::Value::Number(4), yc::engine::kSrcUser);
  t.d.FillSeries(t.sheet(), yc::core::Rect{0, 0, 3, 0}, true, 2, 2, -1, false, 0);
  CHECK(t.d.GetValue(t.sheet(), 1, 0).IsError());
}

TEST_CASE("A series of months or years from a time alone ends each month, and a block's line without a number empties (Excel 16, measured 2026-12-05)") {
  const double t830 = 8.5 / 24;
  struct Case {
    int unit;
    double step;
    std::vector<double> days;  // the whole days of values 2, 3, ...
  };
  for (const Case& c : {Case{2, 7, {182, 397, 609, 821, 1035, 1247, 1461}}, Case{3, 0.5, {0, 335, 335, 700, 700, 1065, 1065}}}) {
    yctest::Doc t;
    t.d.SetValue(t.sheet(), 0, 0, yc::core::Value::Number(t830), yc::engine::kSrcUser);
    t.d.FillSeries(t.sheet(), yc::core::Rect{0, 0, static_cast<uint32_t>(c.days.size()), 0}, true, 2, c.unit, c.step, false, 0);
    for (size_t k = 0; k < c.days.size(); ++k) {
      INFO("unit " << c.unit << ", value " << k + 2);
      CHECK(t.d.GetValue(t.sheet(), static_cast<uint32_t>(k + 1), 0).AsDouble() == Catch::Approx(c.days[k] + t830));
    }
  }
  // by months: day 0 a month on, then January's and Excel's February 29th (serial 60), March's (measured 2026-12-06)
  {
    yctest::Doc m;
    m.d.SetValue(m.sheet(), 0, 0, yc::core::Value::Number(t830), yc::engine::kSrcUser);
    m.d.FillSeries(m.sheet(), yctest::Doc::Range("A1:A5"), true, 2, 2, 1, false, 0);
    const double want[] = {0, 31, 60, 91};
    for (int k = 0; k < 4; ++k) CHECK(m.d.GetValue(m.sheet(), static_cast<uint32_t>(k + 1), 0).AsDouble() == Catch::Approx(want[k] + t830));
  }
  // A1:B8 by columns: a, 5, 3 beside 4, 4, 4 (data_diff seed 909)
  yctest::Doc t;
  t.Set("A1", "a");
  t.Set("A2", "5");
  t.Set("A3", "3");
  for (const char* b : {"B1", "B2", "B3"}) t.Set(b, "4");
  t.d.FillSeries(t.sheet(), yctest::Doc::Range("A1:B8"), true, 0, 0, 2, false, 0);
  CHECK(t.V("A1").str() == "a");
  CHECK(t.V("A2").IsEmpty());
  CHECK(t.V("A3").IsEmpty());
  CHECK(t.N("B8") == 18);
  // no line goes anywhere (a growth by -1 toward 46100): the line stays
  yctest::Doc u;
  u.Set("A1", "a");
  u.Set("A2", "8:30");
  u.Set("B1", "4");
  u.Set("B2", "4");
  u.d.FillSeries(u.sheet(), yctest::Doc::Range("A1:B8"), true, 1, 0, -1, true, 46100);
  CHECK(u.N("A2") == Catch::Approx(t830));
  // a line of numbers that stops at once (4 halved is under the Stop value 20) is emptied too, as far as the other went
  // (data_diff seed 910, measured in an Excel of its own)
  yctest::Doc g;
  g.Set("A1", "46027");
  g.Set("A2", "46027");
  g.Set("A3", "3");
  for (const char* b : {"B1", "B2", "B3"}) g.Set(b, "4");
  g.d.FillSeries(g.sheet(), yctest::Doc::Range("A1:B8"), true, 1, 0, 0.5, true, 20);
  CHECK(g.N("A2") == 23013.5);
  CHECK(g.N("B1") == 4);
  CHECK(g.V("B2").IsEmpty());
  CHECK(g.V("B3").IsEmpty());
  // a month on from day 0 is December 1899: with a Stop value the series ends there, and what follows stays
  yctest::Doc h;
  h.Set("A1", "8:30");
  h.Set("A2", "8:30");
  h.Set("A3", "5");
  h.d.FillSeries(h.sheet(), yctest::Doc::Range("A1:A8"), true, 2, 2, 0.5, true, 20);
  CHECK(h.N("A3") == 5);
  CHECK(h.V("A4").IsEmpty());
  // with a Stop value a series that doesn't move fills nothing, and so empties nothing beside it (data_diff seed 912)
  yctest::Doc k;
  k.Set("A1", "46053");
  k.Set("A3", "5");
  for (const char* b : {"B1", "B2", "B3"}) k.Set(b, "4");
  k.d.FillSeries(k.sheet(), yctest::Doc::Range("A1:B8"), true, 1, 0, 1, true, 20);
  CHECK(k.V("A2").IsEmpty());
  CHECK(k.N("A3") == 5);
  CHECK(k.N("B3") == 4);
  // one line alone keeps its text and numbers
  yctest::Doc w;
  w.Set("A1", "a");
  w.Set("A2", "5");
  w.d.FillSeries(w.sheet(), yctest::Doc::Range("A1:A8"), true, 0, 0, 2, false, 0);
  CHECK(w.N("A2") == 5);
}

TEST_CASE("A series of months or years with a Stop value takes the whole months between the start and the Stop value over the step (Excel 16, measured 2026-12-06)") {
  // each list: the start, then what Excel 16 wrote (data_diff seed 913 and its matrix, macro lines L325)
  auto run = [](const char* range, std::vector<double> starts, int unit, double step, double stop) {
    yctest::Doc t;
    const yc::core::Rect r = yctest::Doc::Range(range);
    for (size_t i = 0; i < starts.size(); ++i)
      t.d.SetValue(t.sheet(), r.r0 + static_cast<uint32_t>(i), r.c0, yc::core::Value::Number(starts[i]), yc::engine::kSrcUser);
    t.d.FillSeries(t.sheet(), r, false, 2, unit, step, true, stop);
    std::vector<std::vector<double>> out;
    for (uint32_t i = r.r0; i <= r.r1; ++i) {
      out.emplace_back();
      for (uint32_t c = r.c0; c <= r.c1 && !t.d.GetValue(t.sheet(), i, c).IsEmpty(); ++c) out.back().push_back(t.d.GetValue(t.sheet(), i, c).AsDouble());
    }
    return out;
  };
  using V = std::vector<double>;
  // one line: 1/5/2026 by half a month up to 3/19/2026: two whole months, four steps, though 3/5 is before the Stop value
  CHECK(run("A1:H1", {46027}, 2, 0.5, 46100)[0] == V{46027, 46027, 46058, 46058, 46086});
  // 1/31/2026: four steps allowed, the fourth (3/31) past the Stop value
  CHECK(run("A1:H1", {46053}, 2, 0.5, 46100)[0] == V{46053, 46053, 46081, 46081});
  // a value that doesn't move goes on (2 by half a month: the series the last round's rule stopped at once)
  CHECK(run("A1:H1", {2}, 2, 0.5, 46100)[0] == V{2, 2, 33, 33, 62, 62, 93, 93});
  CHECK(run("A1:H1", {4}, 2, 0.25, 46100)[0] == V{4, 4, 4, 4, 35, 35, 35, 35});
  // no whole month to the Stop value: nothing, though 4 is under 20
  CHECK(run("A1:H1", {4}, 2, 0.5, 20)[0] == V{4});
  // years: 1/5/2024 by half a year up to 3/19/2026 is four steps; 1/5/2026 none
  CHECK(run("A1:H1", {45296}, 3, 0.5, 46100)[0] == V{45296, 45296, 45662, 45662, 46027});
  CHECK(run("A1:H1", {46027}, 3, 0.5, 46100)[0] == V{46027});
  // back by half a month from 3/25/2026 to 1/5/2026
  CHECK(run("A1:H1", {46106}, 2, -0.5, 46027)[0] == V{46106, 46078, 46078, 46047, 46047});
  // by one and a half months: nine whole months, six steps, the last on the Stop value
  CHECK(run("A1:H1", {46027}, 2, 1.5, 46300)[0] == V{46027, 46058, 46117, 46147, 46208, 46239, 46300});
  // a block: the line that may take the most steps sets the limit, each line ends past the Stop value on its own
  const auto b = run("A1:H2", {4, 46027}, 2, 0.5, 46100);
  CHECK(b[0] == V{4, 4, 35, 35, 64, 64, 95, 95});
  CHECK(b[1] == V{46027, 46027, 46058, 46058, 46086, 46086});
  // a block of 1900 dates up to 20: no line has a whole month
  const auto c = run("A1:H2", {2, 4}, 2, 0.5, 20);
  CHECK(c[0] == V{2});
  CHECK(c[1] == V{4});
  // a time alone counts from January 1900: up to 31 nothing, up to 40 one step (day 0)
  CHECK(run("A1:H1", {8.5 / 24}, 2, 1, 31)[0].size() == 1);
  CHECK(run("A1:H1", {8.5 / 24}, 2, 1, 40)[0].size() == 2);
  // a step of 0 with a Stop value fills nothing (Excel's DataSeries raises), without one it repeats the start
  CHECK(run("A1:H1", {46027}, 2, 0, 46100)[0] == V{46027});
  CHECK(run("A1:H1", {46027}, 0, 0, 46100)[0] == V{46027});
  yctest::Doc z;
  z.Set("A1", "5");
  z.d.FillSeries(z.sheet(), yctest::Doc::Range("A1:H1"), false, 0, 0, 0, true, 20);
  CHECK(z.V("B1").IsEmpty());
  z.d.FillSeries(z.sheet(), yctest::Doc::Range("A1:H1"), false, 0, 0, 0, false, 0);
  CHECK(z.N("H1") == 5);
}

TEST_CASE("A run of numbers among other seeds goes on from its trend line, not from its seeds (Excel 16, measured 2026-12-03)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("G7", "20");
  t.Set("G8", "5");
  t.Set("G9", "$5");
  t.Set("G10", "x");
  t.d.AutoFill(sh, yctest::Doc::Range("G7:G10"), yctest::Doc::Range("G7:G13"), 0);
  t.d.Recalc();
  CHECK(t.N("G11") == -5);  // the fit of 20, 5, 5 at its next places
  CHECK(t.N("G12") == -12.5);
  CHECK(t.N("G13") == -20);
}

TEST_CASE("A flat run of numbers among other seeds goes on at its trend line, not as its seeds (Excel 16, data_diff seed 915)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("G7", "20");
  t.Set("G8", "10");
  t.Set("G9", "20");
  t.Set("G10", "ab");
  t.d.AutoFill(sh, yctest::Doc::Range("G7:G10"), yctest::Doc::Range("G7:G14"), 0);
  t.d.Recalc();
  for (const char* a : {"G11", "G12", "G13"}) CHECK(t.N(a) == Catch::Approx(50.0 / 3));  // the fit of 20, 10, 20 has no slope
  CHECK(t.T("G14") == "ab");
  // Fill Days repeats the numbers among other cells, flat or not
  t.d.AutoFill(sh, yctest::Doc::Range("G7:G10"), yctest::Doc::Range("G7:G14"), 5);
  t.d.Recalc();
  CHECK(t.N("G11") == 20);
  CHECK(t.N("G12") == 10);
}

TEST_CASE("A run of numbers with blanks inside among other seeds goes on as that run alone would (Excel 16, macro_diff seed 437)") {
  // h, 1.5, 2.5, blank, 4.5: on its line through its places, blanks repeating (5.5, 6.5, blank, 8.5); h, 1, 2, blank, 3:
  // the trend through its places fills the blank too (3.714..., 4.357..., 5, 5.642...); a fit of the numbers in order
  // gave 5.83 and 7.33 (measured 2026-12-04, 16 lanes down, up and across)
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "h");
    t.Set("A2", "1.5");
    t.Set("A3", "2.5");
    t.Set("A5", "4.5");
    t.d.AutoFill(sh, yctest::Doc::Range("A1:A5"), yctest::Doc::Range("A1:A13"), 0);
    t.d.Recalc();
    CHECK(t.d.GetValue(sh, 5, 0).str() == "h");
    CHECK(t.N("A7") == 5.5);
    CHECK(t.N("A8") == 6.5);
    CHECK(t.d.GetValue(sh, 8, 0).IsEmpty());
    CHECK(t.N("A10") == 8.5);
    CHECK(t.N("A12") == 9.5);
  }
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A1", "h");
    t.Set("A2", "1");
    t.Set("A3", "2");
    t.Set("A5", "3");
    t.d.AutoFill(sh, yctest::Doc::Range("A1:A5"), yctest::Doc::Range("A1:A10"), 0);
    t.d.Recalc();
    CHECK(std::abs(t.N("A7") - 26.0 / 7) < 1e-12);  // 3.714...
    CHECK(std::abs(t.N("A9") - 5.0) < 1e-12);
    CHECK(std::abs(t.N("A10") - 79.0 / 14) < 1e-12);  // 5.642..., in the blank's place
  }
  // blanks before or after the numbers repeat in their places, the series is the numbers' span: _, 1, 2, _, 4 goes on
  // with _, 5, 6, _, 8, _, 9 (by their places in the whole lane it went on by 5 a round, 6, 7, _, 9)
  {
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    t.Set("A2", "1");
    t.Set("A3", "2");
    t.Set("A5", "4");
    t.d.AutoFill(sh, yctest::Doc::Range("A1:A5"), yctest::Doc::Range("A1:A12"), 0);
    t.d.Recalc();
    CHECK(t.d.GetValue(sh, 5, 0).IsEmpty());
    CHECK(t.N("A7") == 5);
    CHECK(t.N("A8") == 6);
    CHECK(t.d.GetValue(sh, 8, 0).IsEmpty());
    CHECK(t.N("A10") == 8);
    CHECK(t.d.GetValue(sh, 10, 0).IsEmpty());
    CHECK(t.N("A12") == 9);
  }
}

TEST_CASE("A fill whose source cuts a merged cell on the side away from it repeats the part in the source (Excel 16, data_diff seed 908)") {
  // B3:D5 merged: A3:B4 filled up to A1:B4 makes B1:B2 merged with B3's value; filled down it is refused (the cells
  // written cut the merged cell), and one row up (a repeat that isn't whole) too (measured 2026-12-04, 24 fills)
  auto fresh = [] {
    auto t = std::make_unique<yctest::Doc>();
    for (int r = 1; r <= 8; ++r) {
      for (int c = 0; c < 6; ++c) t->Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), std::to_string((r - 1) * 10 + c));
    }
    t->d.Merge(t->sheet(), yctest::Doc::Range("B3:D5"));
    return t;
  };
  {
    auto t = fresh();
    const uint32_t sh = t->sheet();
    t->d.AutoFill(sh, yctest::Doc::Range("A3:B4"), yctest::Doc::Range("A1:B4"), 0);
    t->d.Recalc();
    CHECK(t->N("B1") == 21);
    CHECK(t->d.GetValue(sh, 1, 1).IsEmpty());
    const auto& mg = *t->d.S(sh)->merges;
    CHECK(std::find(mg.begin(), mg.end(), yctest::Doc::Range("B1:B2")) != mg.end());
    CHECK(std::find(mg.begin(), mg.end(), yctest::Doc::Range("B3:D5")) != mg.end());
  }
  for (const auto& [src, dst] : {std::pair{"A3:B4", "A3:B8"}, std::pair{"A3:B4", "A2:B4"}}) {
    auto t = fresh();
    t->d.AutoFill(t->sheet(), yctest::Doc::Range(src), yctest::Doc::Range(dst), 0);
    t->d.Recalc();
    CHECK(t->N("A1") == 0);
    CHECK(t->N("A2") == 10);
    CHECK(t->N("A6") == 50);
  }
  // a merged cell that starts before a fill down or right isn't repeated: C3:D4 merged, C4:D4 filled down to C8:D8
  // merges nothing more (Excel 16, measured 2026-12-06, data_diff seed 913); YCGrid repeated C4:D4 on every row
  for (const auto& [m, src, dst] : {std::tuple{"C3:D4", "C4:D4", "C4:D8"}, std::tuple{"B3:C4", "C3:C4", "C3:G4"}}) {
    yctest::Doc t;
    t.d.Merge(t.sheet(), yctest::Doc::Range(m));
    t.d.AutoFill(t.sheet(), yctest::Doc::Range(src), yctest::Doc::Range(dst), 0);
    INFO(m << " " << src << " -> " << dst);
    CHECK(t.d.S(t.sheet())->merges->size() == 1);
  }
}

TEST_CASE("A run of texts with numbers not evenly spaced among other seeds repeats (Excel 16, data_diff seed 916)") {
  // Jan, Item7, Item1, Item7 across: Feb, Item7, Item1, Item7 (measured 2026-12-06), as Item7, Item1, Item7 alone
  // repeats; an evenly spaced run still counts on (Jan, Item1, Item3: Feb, Item5, Item7)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("G7", "Jan");
  t.Set("H7", "Item7");
  t.Set("I7", "Item1");
  t.Set("J7", "Item7");
  t.d.AutoFill(sh, yctest::Doc::Range("G7:J7"), yctest::Doc::Range("G7:N7"), 0);
  CHECK(t.T("K7") == "Feb");
  CHECK(t.T("L7") == "Item7");
  CHECK(t.T("M7") == "Item1");
  CHECK(t.T("N7") == "Item7");
  t.Set("G9", "Jan");
  t.Set("H9", "Item1");
  t.Set("I9", "Item3");
  t.d.AutoFill(sh, yctest::Doc::Range("G9:I9"), yctest::Doc::Range("G9:L9"), 0);
  CHECK(t.T("J9") == "Feb");
  CHECK(t.T("K9") == "Item5");
  CHECK(t.T("L9") == "Item7");
}

TEST_CASE("feature walk f9-30: Fill Series leaves a line of text after a line of numbers as it was") {
  // Excel 16, measured 2026-12-10 in fresh Excels: 0 in A1 and h, 7, 8 in B1:B3, A1:B5 by columns: A2:A5 1..4, B kept;
  // 4s in A1:A3 and a, 5, 3 in B1:B3 by 2 over A1:B8: B kept (a, 5, 3 in A beside 4s in B is emptied: seed 909 above)
  yctest::Doc t;
  t.Set("A1", "0");
  t.Set("B1", "h");
  t.Set("B2", "7");
  t.Set("B3", "8");
  t.d.FillSeries(t.sheet(), yctest::Doc::Range("A1:B5"), true, 0, 0, 1, false, 0);
  CHECK(t.N("A5") == 4);
  CHECK(t.T("B1") == "h");
  CHECK(t.N("B2") == 7);
  CHECK(t.N("B3") == 8);
  yctest::Doc u;
  for (const char* a : {"A1", "A2", "A3"}) u.Set(a, "4");
  u.Set("B1", "a");
  u.Set("B2", "5");
  u.Set("B3", "3");
  u.d.FillSeries(u.sheet(), yctest::Doc::Range("A1:B8"), true, 0, 0, 2, false, 0);
  CHECK(u.N("A8") == 18);
  CHECK(u.N("B2") == 5);
  CHECK(u.N("B3") == 3);
  CHECK(u.V("B4").IsEmpty());
}

TEST_CASE("feature walk f3-16: the fill handle goes on from Jan. and Mon. without the period, and 1st Q wraps after 4th Q (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* seeds[] = {"Jan.", "mon.", "Monday.", "1st Q", "4th Q", "1ST Q", "Sept.", "1st Qtr"};
  for (int i = 0; i < 8; ++i) {
    const std::string at = std::string(1, static_cast<char>('A' + i)) + "1";
    REQUIRE(t.Set(at.c_str(), seeds[i]));
    const std::string to = at + ":" + std::string(1, static_cast<char>('A' + i)) + "6";
    t.d.AutoFill(sh, yctest::Doc::Range(at.c_str()), yctest::Doc::Range(to.c_str()));
  }
  auto col = [&](char c) {
    std::vector<std::string> v;
    for (int r = 2; r <= 6; ++r) v.push_back(t.T((std::string(1, c) + std::to_string(r)).c_str()));
    return v;
  };
  CHECK(col('A') == std::vector<std::string>{"Feb", "Mar", "Apr", "May", "Jun"});
  CHECK(col('B') == std::vector<std::string>{"Tue", "Wed", "Thu", "Fri", "Sat"});
  CHECK(col('C') == std::vector<std::string>{"Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"});
  CHECK(col('D') == std::vector<std::string>{"2nd Q", "3rd Q", "4th Q", "1st Q", "2nd Q"});
  CHECK(col('E') == std::vector<std::string>{"1st Q", "2nd Q", "3rd Q", "4th Q", "1st Q"});
  CHECK(col('F').front() == "2nd Q");
  CHECK(col('G') == std::vector<std::string>{"Sept.", "Sept.", "Sept.", "Sept.", "Sept."});  // not a list item: copied
  CHECK(col('H') == std::vector<std::string>{"2nd Qtr", "3rd Qtr", "4th Qtr", "5th Qtr", "6th Qtr"});
}

TEST_CASE("feature walk f3-4: a growth series from a negative start goes the way its first step takes it (Excel 16, measured 2026-12-10)") {
  auto fill = [](const char* start, double step, double stop) {
    yctest::Doc t;
    REQUIRE(t.Set("A1", start));
    t.d.FillSeries(t.sheet(), yctest::Doc::Range("A1:A12"), true, 1, 0, step, true, stop);
    std::vector<double> v;
    for (int r = 2; r <= 12 && t.V(("A" + std::to_string(r)).c_str()).IsNumeric(); ++r) v.push_back(t.N(("A" + std::to_string(r)).c_str()));
    return v;
  };
  CHECK(fill("-100", 0.5, -1) == std::vector<double>{-50, -25, -12.5, -6.25, -3.125, -1.5625});
  CHECK(fill("-100", 2, -1000) == std::vector<double>{-200, -400, -800});
  CHECK(fill("-1", 3, -100) == std::vector<double>{-3, -9, -27, -81});
  CHECK(fill("-1", 3, 100).empty());
  CHECK(fill("-1", 2, 0).empty());
  CHECK(fill("-1", -1, 0).empty());
  CHECK(fill("1", 2, 100) == std::vector<double>{2, 4, 8, 16, 32, 64});  // positive starts as before
  CHECK(fill("100", 0.5, 1) == std::vector<double>{50, 25, 12.5, 6.25, 3.125, 1.5625});
}

TEST_CASE("feature walk f3-15: Consolidate's Sum and Average show an error among a label's values, Count counts it (Excel 16, measured 2026-12-10)") {
  for (const int func : {0, 2, 1}) {
    yctest::Doc t;
    const char* rows[6][2] = {{"Sym", "Q"}, {"AAPL", "10"}, {"MSFT", "=1/0"}, {"AAPL", "7"}, {"GOOG", "4"}, {"MSFT", "2"}};
    for (int r = 0; r < 6; ++r) {
      REQUIRE(t.Set(("A" + std::to_string(r + 1)).c_str(), rows[r][0]));
      REQUIRE(t.Set(("B" + std::to_string(r + 1)).c_str(), rows[r][1]));
    }
    std::string err;
    REQUIRE(t.d.Consolidate(t.sheet(), 0, 3, {{t.sheet(), yctest::Doc::Range("A1:B6")}}, func, true, true, &err));
    CAPTURE(func);
    // D1:E4: Sym/Q header, AAPL, MSFT, GOOG
    CHECK(t.T("D3") == "MSFT");
    if (func == 1) CHECK(t.N("E3") == 2);
    else CHECK(t.T("E3") == "#DIV/0!");
    CHECK(t.N("E2") == (func == 0 ? 17 : func == 2 ? 8.5 : 2));
  }
}

TEST_CASE("feature walk f8-30: Consolidate with links writes a detail row for each row of a source that holds the label (Excel 16, measured 2026-12-10)") {
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  const uint32_t s2 = t.d.AddSheet("Src2");
  const char* a[4][2] = {{"Sym", "Qty"}, {"a", "1"}, {"b", "2"}, {"a", "3"}};
  for (int r = 0; r < 4; ++r) {
    t.d.SetInput(s1, static_cast<uint32_t>(r), 0, a[r][0]);
    t.d.SetInput(s1, static_cast<uint32_t>(r), 1, a[r][1]);
  }
  const char* b[3][2] = {{"Sym", "Qty"}, {"c", "10"}, {"a", "30"}};
  for (int r = 0; r < 3; ++r) {
    t.d.SetInput(s2, static_cast<uint32_t>(r), 0, b[r][0]);
    t.d.SetInput(s2, static_cast<uint32_t>(r), 1, b[r][1]);
  }
  const uint32_t out = t.d.AddSheet("Out");
  std::string err;
  REQUIRE(t.d.Consolidate(out, 0, 0, {{s1, Rect{0, 0, 3, 1}}, {s2, Rect{0, 0, 2, 1}}}, 0, true, true, &err, true));
  t.d.Recalc();
  // label a: three linked rows (Src1 B2, Src1 B4, Src2 B3) and their total 34; b and c: one row each, =SUM(C2)
  double a_total = -1;
  std::string single;
  for (uint32_t r = 0; r < 12; ++r) {
    if (t.d.GetInputText(out, r, 0) == "a") a_total = t.d.S(out)->GetValue(r, 2).AsDouble();
    if (t.d.GetInputText(out, r, 0) == "b") single = t.d.GetInputText(out, r, 2);
  }
  CHECK(a_total == 34);
  CHECK(single.find(':') == std::string::npos);
}

TEST_CASE("feature walk f1-3: whole rows filled down or up take the source row's style across the row (Excel 16, measured 2026-12-10)") {
  using yc::core::kMaxCols;
  auto italic = [](yctest::Doc& t, uint32_t r, uint32_t c) {
    return t.d.wb().styles->Get(t.d.S(t.sheet())->GetStyle(r, c)).italic;
  };
  {
    yctest::Doc t;
    for (const char* a : {"A1", "B1", "A2", "B2"}) t.Set(a, "1");
    t.d.ModifyStyle(t.sheet(), Rect{0, 0, 0, kMaxCols - 1}, [](yc::model::Style& s) { s.italic = true; });  // row 1
    t.d.FillDown(t.sheet(), Rect{0, 0, 1, kMaxCols - 1});  // Rows(2).FillDown
    CHECK(italic(t, 1, 0));
    CHECK(italic(t, 1, 6));   // G2, past the used columns
    CHECK(italic(t, 1, 25));  // Z2
  }
  {
    yctest::Doc t;
    for (const char* a : {"A1", "B1", "A2", "B2"}) t.Set(a, "1");
    t.d.ModifyStyle(t.sheet(), Rect{0, 0, 0, kMaxCols - 1}, [](yc::model::Style& s) { s.italic = true; });  // row 1
    t.d.FillEdge(t.sheet(), Rect{0, 0, 1, kMaxCols - 1}, 2);  // Rows(1).FillUp from a plain row 2
    CHECK_FALSE(italic(t, 0, 6));
  }
}

TEST_CASE("Ctrl+D of a blank cell leaves a record in the cells it fills (key_diff seed 9801)") {
  // Excel 16, measured by keys 2026-12-15: Ctrl+D over A5:C6 with A5:A6 empty beside B2:E6, then Ctrl+Shift+L, filters
  // A5:C6 (column A is in the used range); without the fill, or after Ctrl+R from column A, it filters B5:C6
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("B5", "9");
  t.Set("C5", "10");
  t.Set("B6", "13");
  t.Set("E2", "4");
  Rect u;
  REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u));
  CHECK(u.c0 == 1);
  t.d.Begin("Fill Down");
  t.d.FillDown(sh, yctest::Doc::Range("A5:C6"));
  t.d.Commit();
  REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u));
  CHECK(u.c0 == 0);
  CHECK(t.d.S(sh)->IsEmptyCell(5, 0));
  // the object model's UsedRange leaves the record out, and the cells keep no format of their own (Excel 16, measured
  // 2026-12-15, macro_diff seed 607: Range("F2").FillDown() under A1:E6 leaves UsedRange A1:E6, the last cell F6)
  REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u, /*records=*/false));
  CHECK(u.c0 == 1);
  CHECK(t.d.S(sh)->GetStyle(5, 0) == 0);
  CHECK(yc::engine::LastCell(*t.d.S(sh)).col == 4);
  t.d.Undo();
  REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u));
  CHECK(u.c0 == 1);
}

TEST_CASE("Ctrl+R over a whole column leaves Ctrl+End where the cells end (key_diff seed 10201)") {
  // Excel 16, measured by keys 2026-12-15: B:B selected beside A1:D6, Ctrl+R, then Ctrl+End goes to D6; YCGrid went to
  // D1048576, the blank lanes the fill cleared counted as written
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 1; r <= 6; ++r) {
    for (const char* col : {"A", "B", "C", "D"}) t.Set((std::string(col) + std::to_string(r)).c_str(), std::to_string(r));
  }
  t.d.Begin("Fill Right");
  t.d.FillEdge(sh, Rect{0, 0, t.d.S(sh)->row_limit - 1, 1}, 1);
  t.d.Commit();
  const auto last = yc::engine::LastCell(*t.d.S(sh));
  CHECK(last.row == 5);
  CHECK(last.col == 3);
}

TEST_CASE("A data series keeps a record of the block it wrote, as a fill does (macro_diff seed 726)") {
  // Excel 16, measured 2026-12-19: 4 in E3, DataSeries over E3:G7 makes the last cell G7 (UsedRange stays E3:E7), and
  // RemoveDuplicates by the range's second column then removes E5:E7; with a Stop value reached at E5 the last cell is E5
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("E3", "4");
  t.d.Begin("Series");
  t.d.FillSeries(sh, yctest::Doc::Range("E3:G7"), true, 0, 0, 1.0, false, 0.0);
  t.d.Commit();
  auto last = yc::engine::LastCell(*t.d.S(sh));
  CHECK(last.row == 6);
  CHECK(last.col == 6);
  yc::core::Rect u;
  REQUIRE(yc::engine::UsedArea(*t.d.S(sh), &u, /*records=*/false));
  CHECK(u.c1 == 4);
  t.d.Begin("RemoveDuplicates");
  CHECK(t.d.RemoveDuplicates(sh, yctest::Doc::Range("E3:G7"), {5}, true) == 3);
  t.d.Commit();
  CHECK(t.N("E4") == 5);
  CHECK(t.V("E5").IsEmpty());
  yctest::Doc s;
  s.Set("E3", "4");
  s.d.FillSeries(s.sheet(), yctest::Doc::Range("E3:E9"), true, 0, 0, 1.0, true, 6.0);
  last = yc::engine::LastCell(*s.d.S(s.sheet()));
  CHECK(last.row == 4);
  CHECK(last.col == 4);
}

TEST_CASE("AutoFill and a data series from a table's rows past its last row make room as Fill Down does (macro_diff seed 726)") {
  // Excel 16, measured 2026-12-19: a table over A1:D5 with rows 6:9 under it; D4 filled down to D7 inserts table rows 6:7
  // and the rows under move down (e 5 6 7 to row 8); DataSeries over D4:D7 the same; DataSeries over D5:D7, from the
  // table's last row, writes over rows 6:7
  auto make = [](yctest::Doc& t) {
    const char* rows[] = {"k,q,p,t", "a,1,2,3", "b,2,3,4", "c,3,4,5", "d,4,5,6", "e,5,6,7", "f,6,7,8", "g,7,8,9"};
    for (int r = 0; r < 8; ++r) {
      std::string line = rows[r];
      for (int c = 0; c < 4; ++c) {
        const size_t at = line.find(',');
        t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r + 1)).c_str(), line.substr(0, at));
        line = at == std::string::npos ? "" : line.substr(at + 1);
      }
    }
    std::string err;
    REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:D5"), true, "TableStyleMedium2", &err) != 0);
  };
  {
    yctest::Doc t;
    make(t);
    t.d.Begin("AutoFill");
    t.d.AutoFill(t.sheet(), yctest::Doc::Range("D4"), yctest::Doc::Range("D4:D7"), 0);
    t.d.Commit();
    CHECK(t.T("A8") == "e");
    CHECK(t.N("D8") == 7);
    CHECK(t.V("A6").IsEmpty());
  }
  {
    yctest::Doc t;
    make(t);
    t.d.Begin("Series");
    t.d.FillSeries(t.sheet(), yctest::Doc::Range("D4:D7"), true, 0, 0, 1.0, false, 0.0);
    t.d.Commit();
    CHECK(t.T("A8") == "e");
    CHECK(t.N("D6") == 7);
    CHECK(t.N("D7") == 8);
  }
  {
    yctest::Doc t;
    make(t);
    t.d.Begin("Series");
    t.d.FillSeries(t.sheet(), yctest::Doc::Range("D5:D7"), true, 0, 0, 1.0, false, 0.0);
    t.d.Commit();
    CHECK(t.T("A6") == "e");
    CHECK(t.N("D7") == 8);
    CHECK(t.T("A8") == "g");
  }
  // under a table that starts further right AutoFill and DataSeries write over the cells, where FillDown makes room
  // (Excel 16, measured 2026-12-20, basics case tblfill_autofill: C1:D5 over C1:D9, D4:D5 filled to D7 leaves D8 9)
  auto make_c = [](yctest::Doc& t) {
    for (int r = 1; r <= 9; ++r) {
      t.Set(("C" + std::to_string(r)).c_str(), r == 1 ? std::string("p") : std::to_string(r));
      t.Set(("D" + std::to_string(r)).c_str(), r == 1 ? std::string("t") : std::to_string(r + 1));
    }
    std::string err;
    REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("C1:D5"), true, "TableStyleMedium2", &err) != 0);
  };
  {
    yctest::Doc t;
    make_c(t);
    t.d.Begin("AutoFill");
    t.d.AutoFill(t.sheet(), yctest::Doc::Range("D4:D5"), yctest::Doc::Range("D4:D7"), 0);
    t.d.Commit();
    CHECK(t.N("D8") == 9);
    CHECK(t.N("C8") == 8);
    CHECK(t.N("D7") == 8);
  }
  {
    yctest::Doc t;
    make_c(t);
    t.d.Begin("Series");
    t.d.FillSeries(t.sheet(), yctest::Doc::Range("D4:D7"), true, 0, 0, 3.0, false, 0.0);
    t.d.Commit();
    CHECK(t.N("D6") == 11);
    CHECK(t.N("D7") == 14);
    CHECK(t.N("D8") == 9);
  }
  {
    yctest::Doc t;
    make_c(t);
    t.d.Begin("Fill");
    t.d.FillEdge(t.sheet(), yctest::Doc::Range("D5:D7"), 0);
    t.d.Commit();
    CHECK(t.N("D8") == 7);
  }
}

TEST_CASE("A data series whose lines start with no number does nothing, merged cells or not (macro_diff seed 725)") {
  // Excel 16, measured 2026-12-19: A2:D3 merged, C1 empty or text, DataSeries over C1:D9 raises nothing and writes
  // nothing; with 1 in C1 it raises (the merged cell is cut)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.Merge(sh, yctest::Doc::Range("A2:D3"));
  t.Set("C1", "a");
  const auto before = t.d.protect_blocks();
  t.d.FillSeries(sh, yctest::Doc::Range("C1:D9"), true, 0, 0, 1.0, false, 0.0);
  CHECK(t.d.protect_blocks() == before);
  t.Set("C1", "1");
  t.d.FillSeries(sh, yctest::Doc::Range("C1:D9"), true, 0, 0, 1.0, false, 0.0);
  CHECK(t.d.protect_blocks() > before);
  CHECK(t.V("C4").IsEmpty());
}

TEST_CASE("Cells cut out of a table take its look with them, as a copy does (macro_diff seed 726)") {
  // Excel 16, measured 2026-12-19: A2:C5 of a table over A1:C5 cut to F4 fills F4:H4 and F6:H6 with the bands' color as
  // the cells' own; the table cut whole moves and its cells take nothing
  auto make = [](yctest::Doc& t) {
    t.Set("A1", "a"), t.Set("B1", "b"), t.Set("C1", "c");
    for (int r = 2; r <= 5; ++r) {
      for (const char* col : {"A", "B", "C"}) t.Set((std::string(col) + std::to_string(r)).c_str(), std::to_string(r));
    }
    std::string err;
    REQUIRE(t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:C5"), true, "TableStyleMedium2", &err) != 0);
  };
  auto filled = [](yctest::Doc& t, uint32_t r, uint32_t c) {
    const uint32_t sid = t.d.S(t.sheet())->GetStyle(r, c);
    return sid != 0 && t.d.wb().styles->Get(sid).HasFill();
  };
  {
    yctest::Doc t;
    make(t);
    t.d.Begin("Cut");
    REQUIRE(t.d.MoveCells(t.sheet(), yctest::Doc::Range("A2:C5"), t.sheet(), 3, 5));  // to F4
    t.d.Commit();
    CHECK(filled(t, 3, 5));   // F4
    CHECK(filled(t, 3, 7));   // H4
    CHECK(!filled(t, 4, 5));  // F5
    CHECK(filled(t, 5, 5));   // F6
  }
  {
    yctest::Doc t;
    make(t);
    t.d.Begin("Cut");
    REQUIRE(t.d.MoveCells(t.sheet(), yctest::Doc::Range("A1:C5"), t.sheet(), 3, 5));
    t.d.Commit();
    CHECK(!filled(t, 4, 5));  // F5: the table's first data row, its own look only
    CHECK(t.d.S(t.sheet())->tables->size() == 1);
  }
}
