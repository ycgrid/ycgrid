// SPDX-License-Identifier: Apache-2.0
// test_column_view.cpp - the Data View's columns (engine/column_view.h): every filter, sort and statistic against a
// plain loop over the same values, for every type, with missing values, blocks the ranges skip and filters typed on.
#include <catch2/catch_test_macros.hpp>

#include <algorithm>
#include <cmath>
#include <limits>
#include <memory>
#include <numeric>
#include <random>
#include <string>
#include <vector>

#include "engine/column_view.h"

namespace cv = yc::engine::cols;

namespace {

template <class T>
cv::Column Make(std::vector<T> v, cv::Type type, std::vector<uint8_t> valid = {}) {
  cv::Column c;
  c.type = type;
  c.rows = v.size();
  auto keep = std::make_shared<std::pair<std::vector<T>, std::vector<uint8_t>>>(std::move(v), std::move(valid));
  c.data = keep->first.data();
  c.valid = keep->second.empty() ? nullptr : keep->second.data();
  c.owner = keep;
  return c;
}

std::vector<uint8_t> Bitmap(const std::vector<bool>& has) {
  std::vector<uint8_t> b((has.size() + 7) / 8, 0);
  for (size_t i = 0; i < has.size(); ++i)
    if (has[i]) b[i / 8] |= static_cast<uint8_t>(1u << (i % 8));
  return b;
}

std::vector<uint32_t> Brute(const cv::Table& t, const std::vector<std::string>& filters) {
  std::vector<cv::Pred> p;
  for (size_t c = 0; c < t.cols.size(); ++c) p.push_back(cv::Compile(t.cols[c], filters[c]));
  // the same rule row by row: a filter on one row is a filter of a one-row slice; here through Filter over the
  // narrowing path, which tests rows one at a time
  auto all = std::make_shared<std::vector<uint32_t>>(t.rows);
  std::iota(all->begin(), all->end(), 0u);
  std::vector<cv::Pred> none(t.cols.size());
  return *cv::Filter(t, p, all, &none);
}

std::vector<uint32_t> Fast(const cv::Table& t, const std::vector<std::string>& filters) {
  std::vector<cv::Pred> p;
  for (size_t c = 0; c < t.cols.size(); ++c) p.push_back(cv::Compile(t.cols[c], filters[c]));
  return *cv::Filter(t, p, nullptr, nullptr);
}

// a stable sort by a plain comparison, missing values last either way
std::vector<uint32_t> SortBrute(const cv::Column& c, bool desc) {
  std::vector<uint32_t> r(c.rows);
  std::iota(r.begin(), r.end(), 0u);
  std::stable_sort(r.begin(), r.end(), [&](uint32_t a, uint32_t b) {
    const bool ma = c.Missing(a), mb = c.Missing(b);
    if (ma || mb) return !ma && mb;
    if (c.type == cv::Type::Dict) {
      const std::string& x = c.dict[static_cast<size_t>(static_cast<const int32_t*>(c.data)[a])];
      const std::string& y = c.dict[static_cast<size_t>(static_cast<const int32_t*>(c.data)[b])];
      return desc ? y < x : x < y;
    }
    if (c.type == cv::Type::Time || c.type == cv::Type::I64) {
      const int64_t x = static_cast<const int64_t*>(c.data)[a], y = static_cast<const int64_t*>(c.data)[b];
      return desc ? y < x : x < y;
    }
    if (c.type == cv::Type::U64) {
      const uint64_t x = static_cast<const uint64_t*>(c.data)[a], y = static_cast<const uint64_t*>(c.data)[b];
      return desc ? y < x : x < y;
    }
    const double x = c.Number(a), y = c.Number(b);
    return desc ? y < x : x < y;
  });
  return r;
}

}  // namespace

TEST_CASE("Data View columns: a sort of every type matches a plain stable sort, both ways, missing values last") {
  std::mt19937_64 rng(7);
  const size_t n = 200'000;  // past a block and the radix sort's threshold
  std::vector<cv::Column> cols;
  {
    std::vector<double> v(n);
    for (auto& x : v) x = static_cast<double>(rng() % 1000) / 8.0 - 60;  // many equal values
    for (size_t i = 0; i < n; i += 97) v[i] = std::nan("");
    v[5] = -0.0, v[6] = 0.0;
    cols.push_back(Make(v, cv::Type::F64));
  }
  {
    std::vector<float> v(n);
    for (auto& x : v) x = static_cast<float>(static_cast<int64_t>(rng() % 100000) - 50000) * 0.25f;
    cols.push_back(Make(v, cv::Type::F32));
  }
  {
    std::vector<int64_t> v(n);
    for (auto& x : v) x = static_cast<int64_t>(rng());
    v[0] = std::numeric_limits<int64_t>::max(), v[1] = std::numeric_limits<int64_t>::min() + 1;
    cols.push_back(Make(v, cv::Type::I64));
  }
  {
    std::vector<int8_t> v(n);
    std::vector<bool> has(n);
    for (size_t i = 0; i < n; ++i) v[i] = static_cast<int8_t>(rng()), has[i] = rng() % 10 != 0;
    cols.push_back(Make(v, cv::Type::I8, Bitmap(has)));
  }
  {
    std::vector<uint64_t> v(n);
    for (auto& x : v) x = rng();
    cols.push_back(Make(v, cv::Type::U64));
  }
  {
    std::vector<int64_t> v(n);
    for (size_t i = 0; i < n; ++i) v[i] = 1'767'340'800'000'000'000 + static_cast<int64_t>(rng() % 5000) * 1'000'000;
    v[3] = std::numeric_limits<int64_t>::min();  // NaT
    cv::Column c = Make(v, cv::Type::Time);
    c.tick_ns = 1;
    cols.push_back(c);
  }
  {
    std::vector<int32_t> v(n);
    for (auto& x : v) x = static_cast<int32_t>(rng() % 5) - 1;  // -1: missing
    cv::Column c = Make(v, cv::Type::Dict);
    c.dict = {"S", "B", "b", ""};
    cols.push_back(c);
  }
  for (const cv::Column& c : cols) {
    for (bool desc : {false, true}) {
      INFO("type " << static_cast<int>(c.type) << (desc ? " descending" : " ascending"));
      const cv::Rows got = cv::Sorted(c, desc);
      REQUIRE(got);
      CHECK(*got == SortBrute(c, desc));
    }
  }
}

TEST_CASE("Data View columns: values already in order, or in the opposite order, sort without a sort and keep equal ones in place") {
  std::vector<int64_t> v(300'000);
  for (size_t i = 0; i < v.size(); ++i) v[i] = static_cast<int64_t>(i / 3);  // runs of three equal ticks
  cv::Column c = Make(v, cv::Type::Time);
  c.tick_ns = 1'000'000;
  CHECK(*cv::Sorted(c, false) == SortBrute(c, false));
  CHECK(*cv::Sorted(c, true) == SortBrute(c, true));
}

TEST_CASE("Data View columns: the radix sort is a stable sort of its keys") {
  std::mt19937_64 rng(11);
  for (size_t n : {size_t{10}, size_t{70'000}, size_t{500'000}}) {
    for (uint64_t mask : {~0ull, 0xFFull, 0xFFFF0000ull, 0x8000000000000001ull}) {
      std::vector<uint64_t> k(n);
      std::vector<uint32_t> r(n);
      for (size_t i = 0; i < n; ++i) k[i] = rng() & mask, r[i] = static_cast<uint32_t>(i);
      std::vector<size_t> idx(n);
      std::iota(idx.begin(), idx.end(), size_t{0});
      std::stable_sort(idx.begin(), idx.end(), [&](size_t a, size_t b) { return k[a] < k[b]; });
      std::vector<uint64_t> k2 = k;
      std::vector<uint32_t> r2 = r;
      cv::RadixSort(k2, r2);
      bool same = true;
      for (size_t i = 0; i < n && same; ++i) same = r2[i] == idx[i] && k2[i] == k[idx[i]];
      CHECK(same);
    }
  }
}

TEST_CASE("Data View columns: filters over blocks a range skips agree with a row-by-row filter") {
  std::mt19937_64 rng(3);
  const size_t n = 300'000;
  cv::Table t;
  t.rows = n;
  {
    std::vector<double> v(n);
    double x = 23000;
    for (auto& y : v) y = x += static_cast<double>(static_cast<int>(rng() % 3) - 1);  // a random walk: blocks apart
    for (size_t i = 0; i < n; i += 1001) v[i] = std::nan("");
    t.cols.push_back(Make(v, cv::Type::F64));
  }
  {
    std::vector<int64_t> v(n);
    for (size_t i = 0; i < n; ++i) v[i] = 1'767'343'500'000 + static_cast<int64_t>(i) * 37;  // ms ticks in time order
    cv::Column c = Make(v, cv::Type::Time);
    c.tick_ns = 1'000'000;
    REQUIRE(cv::Prepare(&c, nullptr));
    CHECK(c.digits == 3);
    t.cols.push_back(c);
  }
  {
    std::vector<int32_t> v(n);
    for (auto& x : v) x = static_cast<int32_t>(rng() % 3);
    cv::Column c = Make(v, cv::Type::Dict);
    c.dict = {"Buy", "Sell", "bulk"};
    t.cols.push_back(c);
  }
  {
    std::vector<uint16_t> v(n);
    std::vector<bool> has(n);
    for (size_t i = 0; i < n; ++i) v[i] = static_cast<uint16_t>(rng() % 50), has[i] = rng() % 7 != 0;
    t.cols.push_back(Make(v, cv::Type::U16, Bitmap(has)));
  }
  const std::vector<std::vector<std::string>> specs = {
      {">23000", "", "", ""},
      {"23000..23010", "", "", ""},
      {"!=23000", "", "bu", ""},
      {"", ">2026-01-02 08:45:30", "", ""},
      {"", "2026-01-02 08:45:00.5..2026-01-02 08:46:00", "", "<=10"},
      {"", "=2026-01-02 08:45:00.037", "", ""},
      {"", "=2026-01-02 08:45:00.0375", "", ""},  // no tick equals it
      {"", "!=2026-01-02 08:45:00.037", "s", ""},
      {"<22990", "", "", ">48"},
      {"", "", "", "=7"},
      {"abc", "", "", ""},  // text over numbers: contains in what they show
      {"", "", "zzz", ""},
  };
  for (const auto& f : specs) {
    INFO(f[0] << " | " << f[1] << " | " << f[2] << " | " << f[3]);
    CHECK(Fast(t, f) == Brute(t, f));
  }
}

TEST_CASE("Data View columns: a filter typed on narrows the rows shown, a changed one starts again") {
  std::vector<double> v(100'000);
  for (size_t i = 0; i < v.size(); ++i) v[i] = static_cast<double>(i % 1000);
  cv::Table t;
  t.rows = v.size();
  t.cols.push_back(Make(v, cv::Type::F64));
  auto run = [&](const std::string& f, const cv::Rows& before, const std::vector<cv::Pred>* bp) {
    std::vector<cv::Pred> p{cv::Compile(t.cols[0], f)};
    return cv::Filter(t, p, before, bp);
  };
  std::vector<cv::Pred> p5{cv::Compile(t.cols[0], ">5")}, p500{cv::Compile(t.cols[0], ">500")};
  CHECK(cv::Narrows(p500[0], p5[0]));
  CHECK_FALSE(cv::Narrows(p5[0], p500[0]));
  CHECK(cv::Narrows(cv::Compile(t.cols[0], "10..20"), cv::Compile(t.cols[0], ">=10")));
  CHECK_FALSE(cv::Narrows(cv::Compile(t.cols[0], ">=10"), cv::Compile(t.cols[0], ">10")));
  CHECK(cv::Narrows(cv::Compile(t.cols[0], ">10"), cv::Compile(t.cols[0], ">=10")));
  const cv::Rows r5 = run(">5", nullptr, nullptr);
  CHECK(*run(">500", r5, &p5) == *run(">500", nullptr, nullptr));
  // ">500" after ">5" is narrower; "<3" isn't: the full filter runs and finds rows ">5" had left out
  CHECK(run("<3", r5, &p5)->size() == 300);
}

TEST_CASE("Data View columns: a sorted list keeps the filtered rows in its order") {
  std::vector<double> v{5, 3, 9, 1, 7};
  cv::Column c = Make(v, cv::Type::F64);
  const cv::Rows sorted = cv::Sorted(c, false);  // 3, 1, 0, 4, 2
  auto filtered = std::make_shared<const std::vector<uint32_t>>(std::vector<uint32_t>{0, 2, 3});
  CHECK(*cv::Keep(sorted, filtered, 5) == std::vector<uint32_t>{3, 0, 2});
}

TEST_CASE("Data View columns: texts and statistics") {
  std::vector<int64_t> t{0, -1, 1'767'343'500'123'000'000, std::numeric_limits<int64_t>::min()};
  cv::Column c = Make(t, cv::Type::Time);
  c.tick_ns = 1;
  REQUIRE(cv::Prepare(&c, nullptr));
  CHECK(c.digits == 9);
  CHECK(cv::Text(c, 0) == "1970-01-01 00:00:00.000000000");
  CHECK(cv::Text(c, 1) == "1969-12-31 23:59:59.999999999");
  CHECK(cv::Text(c, 2) == "2026-01-02 08:45:00.123000000");
  CHECK(cv::Text(c, 3).empty());
  std::vector<int64_t> ids{1234567890123, -5};
  CHECK(cv::Text(Make(ids, cv::Type::I64), 0) == "1234567890123");  // whole, not 1.23456789e+12
  int64_t ns = 0;
  CHECK(cv::ParseWall("2026-01-02 08:45:00.000000001", &ns));
  CHECK(ns == 1'767'343'500'000'000'001);
  CHECK(cv::ParseWall("2026-01-02", &ns));
  CHECK_FALSE(cv::ParseWall("2026-13-02", &ns));
  CHECK_FALSE(cv::ParseWall("2026-01-02 25:00", &ns));
  std::vector<double> v{1, 2, std::nan(""), 6};
  const cv::Stats s = cv::StatsOf(Make(v, cv::Type::F64), nullptr);
  CHECK(s.n == 3);
  CHECK(s.mean == 3);
  CHECK(s.lo == 1);
  CHECK(s.hi == 6);
  std::vector<int32_t> bad{0, 3};
  cv::Column d = Make(bad, cv::Type::Dict);
  d.dict = {"a"};
  CHECK_FALSE(cv::Prepare(&d, nullptr));  // a code past the dictionary
}
