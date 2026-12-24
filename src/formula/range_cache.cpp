// SPDX-License-Identifier: Apache-2.0
// range_cache.cpp - see range_cache.h
#include "formula/range_cache.h"

#include "formula/fn_util.h"
#include "formula/numfmt.h"

#include <algorithm>
#include <bit>
#include <cmath>
#include <cstring>
#include <functional>

namespace yc::formula {
namespace {

// two numbers are equal at 15 digits (Compare15) exactly when these bits are the same
uint64_t NumberKey(double x) {
  if (!(std::floor(x) == x && std::fabs(x) < 1e15)) x = Round15(x);
  return std::bit_cast<uint64_t>(x == 0 ? 0.0 : x);  // (-0 is 0)
}

std::string PlaceKey(int32_t sheet, uint32_t a, uint32_t b = 0, uint32_t c = 0, uint32_t d = 0) {
  const uint32_t v[5] = {static_cast<uint32_t>(sheet), a, b, c, d};
  std::string s(sizeof(v), '\0');
  std::memcpy(s.data(), v, sizeof(v));
  return s;
}

// the last row of [r0, r1] with anything in it
uint32_t LastRow(EvalHost& host, int32_t sheet, uint32_t r0, uint32_t r1) { return std::max(r0, std::min(r1, host.UsedRect(sheet).r1)); }

}  // namespace

void RunSoFar::Add(double x) {
  before = sum;
  sum += x;
  if (count == 0 || Compare15(x, most) > 0) most = x;  // (as MAX and MIN compare)
  if (count == 0 || Compare15(x, least) < 0) least = x;
  ++count;
}

ColumnKeys::ColumnKeys(EvalHost& host, int32_t sheet, uint32_t col) {
  Make([&](const auto& row) {
    host.ForEachCell(sheet, core::Rect{0, col, LastRow(host, sheet, 0, UINT32_MAX), col}, [&](uint32_t r, uint32_t, const Value& v) {
      row(r, v);
      return true;
    });
  });
}

ColumnKeys::ColumnKeys(const Array& column) {
  Make([&](const auto& row) {
    for (uint32_t r = 0; r < column.rows; ++r) row(r, column.At(r, 0));
  });
}

void ColumnKeys::Make(const std::function<void(const std::function<void(uint32_t, const Value&)>&)>& each) {
  std::vector<std::pair<uint32_t, uint32_t>> at;  // (list, row), rows ascending
  uint32_t lists = 0;
  auto put = [&](auto& map, const auto& key, uint32_t row) {
    const auto [it, fresh] = map.try_emplace(key, lists);
    if (fresh) ++lists;
    at.emplace_back(it->second, row);
  };
  each([&](uint32_t r, const Value& v) {
    if (v.IsNumeric()) {
      put(numbers_, NumberKey(v.AsDouble()), r);
    } else if (v.IsString()) {
      put(texts_, fn::Lower(v.str()), r);
      const InputParse p = ParseInput(v.str());  // (as Criteria::Match reads it)
      if (p.value.IsNumeric() && !p.typed_only) put(numbers_, NumberKey(p.value.AsDouble()), r), texts_as_numbers_ = true;
    }
  });
  start_.assign(lists + 1, 0);
  for (const auto& [l, r] : at) ++start_[l + 1];
  for (size_t i = 1; i < start_.size(); ++i) start_[i] += start_[i - 1];
  rows_.resize(at.size());
  std::vector<uint32_t> next(start_.begin(), start_.end() - 1);
  for (const auto& [l, r] : at) rows_[next[l]++] = r;
}

std::span<const uint32_t> ColumnKeys::Number(double x) const {
  const auto it = numbers_.find(NumberKey(x));
  if (it == numbers_.end()) return {};
  return std::span(rows_).subspan(start_[it->second], start_[it->second + 1] - start_[it->second]);
}

std::span<const uint32_t> ColumnKeys::Text(const std::string& low) const {
  const auto it = texts_.find(low);
  if (it == texts_.end()) return {};
  return std::span(rows_).subspan(start_[it->second], start_[it->second + 1] - start_[it->second]);
}

std::span<const uint32_t> ColumnKeys::Within(std::span<const uint32_t> rows, uint32_t r0, uint32_t r1) {
  const auto a = std::lower_bound(rows.begin(), rows.end(), r0), b = std::upper_bound(a, rows.end(), r1);
  return {a, b};
}

RunningSums::RunningSums(EvalHost& host, int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  const core::Rect rect{r0, col, r1, col};
  const size_t rows = rect.Rows();
  sum.reserve(rows), before.reserve(rows), most.reserve(rows), least.reserve(rows), count.reserve(rows);
  double s = 0, b = 0, hi = 0, lo = 0;
  uint32_t n = 0;
  auto fill_to = [&](uint32_t row) {  // the rows before `row` with nothing to add
    while (sum.size() < row - r0) sum.push_back(s), before.push_back(b), most.push_back(hi), least.push_back(lo), count.push_back(n);
  };
  host.ForEachCell(sheet, rect, [&](uint32_t r, uint32_t, const Value& v) {
    if (v.IsError() || v.IsPending()) {
      error = v;
      error_row = r;
      return false;
    }
    if (v.IsDecimal()) {
      usable = false;
      return false;
    }
    if (!v.IsNumeric()) return true;
    fill_to(r);
    const double x = v.AsDouble();
    b = s;
    s += x;
    if (n == 0 || Compare15(x, hi) > 0) hi = x;  // (as MAX and MIN compare)
    if (n == 0 || Compare15(x, lo) < 0) lo = x;
    ++n;
    return true;
  });
  fill_to(rect.r1 + 1);
}

// (Dekker, Knuth: the sum and the product of two doubles, and what rounding took from them)
Deviations::Pair Deviations::Plus(Pair a, Pair b) {
  const double s = a.hi + b.hi, t = s - a.hi;
  const double lo = (a.hi - (s - t)) + (b.hi - t) + a.lo + b.lo, hi = s + lo;
  return {hi, lo - (hi - s)};
}

Deviations::Pair Deviations::Times(Pair a, Pair b) {
  auto split = [](double x) {
    const double c = 134217729.0 * x, h = c - (c - x);
    return Pair{h, x - h};
  };
  const double p = a.hi * b.hi;
  const Pair x = split(a.hi), y = split(b.hi);
  const double lo = ((x.hi * y.hi - p) + x.hi * y.lo + x.lo * y.hi) + x.lo * y.lo + a.hi * b.lo + a.lo * b.hi, hi = p + lo;
  return {hi, lo - (hi - p)};
}

void Deviations::Add(double x) {
  if (n_++ == 0) first_ = x;
  const Pair d = Plus({x, 0}, {-first_, 0});
  sum_ = Plus(sum_, d);
  squares_ = Plus(squares_, Times(d, d));
}

double Deviations::Sum() const {
  const double n = static_cast<double>(n_);
  if (n_ < 2 || squares_.hi == 0) return 0;
  // the mean in pairs: a quotient, and what it leaves
  const double q = sum_.hi / n;
  const Pair left = Plus(sum_, Times({q, 0}, {-n, 0}));
  const Pair of_mean = Times(sum_, Plus({q, 0}, {left.hi / n, 0}));
  const double s = Plus(squares_, {-of_mean.hi, -of_mean.lo}).hi;
  return s > squares_.hi * 1e-12 && std::isfinite(s) ? s : std::nan("");
}

double MiddleOf(double a, double b) {
  // two values past half the double limit overflow their sum: halve them first (MEDIAN(1E+308,1E+308) is 1E+308, Excel
  // 16, measured; feature walk f6-16)
  const double s = a + b;
  return std::isfinite(s) ? s / 2 : a / 2 + b / 2;
}

ValuesSoFar::ValuesSoFar(EvalHost& host, int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1, SoFar what) {
  const size_t rows = r1 - r0 + 1;
  v.reserve(rows), count.reserve(rows);
  uint32_t n = 0;
  double at = what == SoFar::Product ? 1 : 0;
  Deviations deviations;
  auto fill_to = [&](uint32_t row) {  // the rows before `row` with nothing to add
    while (v.size() < row - r0) v.push_back(at), count.push_back(n);
  };
  host.ForEachCell(sheet, core::Rect{r0, col, r1, col}, [&](uint32_t r, uint32_t, const Value& x) {
    if (x.IsError() || x.IsPending()) {
      error_row = r;
      return false;
    }
    if (!x.IsNumeric()) return true;
    fill_to(r);
    const double d = x.AsDouble();
    ++n;
    switch (what) {
      case SoFar::Product: at *= d; break;
      case SoFar::Squares: at += d * d; break;
      case SoFar::Logs: at = d > 0 ? at + std::log(d) : std::nan(""); break;
      case SoFar::Deviations:
        deviations.Add(d);
        at = deviations.Sum();
        break;
    }
    return true;
  });
  fill_to(r1 + 1);
}

ColumnNumbers::ColumnNumbers(EvalHost& host, int32_t sheet, uint32_t col) {
  const uint32_t end = LastRow(host, sheet, 0, UINT32_MAX) + 1;
  above.reserve(end + 1);
  auto fill_to = [&](uint32_t row) { above.resize(row + 1, static_cast<uint32_t>(v.size())); };
  host.ForEachCell(sheet, core::Rect{0, col, end - 1, col}, [&](uint32_t r, uint32_t, const Value& x) {
    if (x.IsError() || x.IsPending()) errors.push_back(r);
    if (!x.IsNumeric()) return true;
    fill_to(r);
    v.push_back(x.AsDouble()), decimals = decimals || x.IsDecimal();
    return true;
  });
  fill_to(end);
  double t = 0;
  total.reserve(v.size() + 1), total.push_back(0);
  for (const double x : v) {
    t += x;
    if (std::floor(x) != x || std::fabs(x) >= 9e15 || std::fabs(t) >= 9e15) {
      total.clear();
      return;
    }
    total.push_back(t);
  }
}

size_t NumberOrder::Level::Ones(size_t i) const {
  const size_t rest = i % 64;
  return ones[i / 64] + (rest ? static_cast<size_t>(std::popcount(bits[i / 64] & ((uint64_t{1} << rest) - 1))) : 0);
}

NumberOrder::NumberOrder(const ColumnNumbers& numbers) : different_(numbers.v) {
  std::sort(different_.begin(), different_.end());
  different_.erase(std::unique(different_.begin(), different_.end()), different_.end());
  const size_t n = numbers.v.size();
  std::vector<uint32_t> rank(n), next(n);
  for (size_t i = 0; i < n; ++i) rank[i] = static_cast<uint32_t>(std::lower_bound(different_.begin(), different_.end(), numbers.v[i]) - different_.begin());
  for (int bit = std::bit_width(different_.empty() ? 0 : different_.size() - 1); bit-- > 0;) {
    Level& l = levels_.emplace_back();
    l.bits.assign(n / 64 + 1, 0), l.ones.reserve(n / 64 + 1);
    size_t at = 0;
    for (size_t i = 0; i < n; ++i) {
      if (rank[i] >> bit & 1) l.bits[i / 64] |= uint64_t{1} << (i % 64);
      else next[at++] = rank[i];
    }
    l.zeros = at;
    for (size_t i = 0; i < n; ++i) {
      if (rank[i] >> bit & 1) next[at++] = rank[i];
    }
    uint32_t ones = 0;
    for (const uint64_t w : l.bits) l.ones.push_back(ones), ones += static_cast<uint32_t>(std::popcount(w));
    rank.swap(next);
  }
}

double NumberOrder::Kth(size_t a, size_t b, size_t k) const {
  size_t rank = 0;
  for (const Level& l : levels_) {
    const size_t a1 = l.Ones(a), b1 = l.Ones(b), zeros = (b - a) - (b1 - a1);
    rank <<= 1;
    if (k < zeros) {
      a -= a1, b -= b1;
    } else {
      k -= zeros, rank |= 1;
      a = l.zeros + a1, b = l.zeros + b1;
    }
  }
  return different_[rank];
}

size_t NumberOrder::Below(size_t a, size_t b, size_t rank) const {
  if (rank >= different_.size()) return b - a;
  size_t n = 0;
  for (size_t i = 0; i < levels_.size(); ++i) {
    const Level& l = levels_[i];
    const size_t a1 = l.Ones(a), b1 = l.Ones(b);
    if (rank >> (levels_.size() - 1 - i) & 1) {
      n += (b - a) - (b1 - a1);
      a = l.zeros + a1, b = l.zeros + b1;
    } else {
      a -= a1, b -= b1;
    }
  }
  return n;
}

SortedNumbers::SortedNumbers(EvalHost& host, int32_t sheet, const core::Rect& rect) {
  host.ForEachCell(sheet, rect, [&](uint32_t, uint32_t, const Value& x) {
    if (x.IsError()) usable = false;
    else if (x.IsNumeric()) v.push_back(x.AsDouble());
    return usable;
  });
  std::sort(v.begin(), v.end());
}

bool RangeCache::Worth(uint64_t hash, uint64_t cells, uint64_t enough) {
  constexpr uint64_t kCount = (uint64_t{1} << 40) - 1;  // below it the count, above it which form the slot counts for
  std::atomic<uint64_t>& slot = asked_[hash % asked_.size()];
  const uint64_t was = slot.load(std::memory_order_relaxed), form = hash & ~kCount;
  const uint64_t n = std::min(kCount, ((was & ~kCount) == form ? was & kCount : 0) + cells);
  slot.store(form | n, std::memory_order_relaxed);  // (a count two threads add to at once may lose one of them)
  return n > enough;
}

NumbersByRow::NumbersByRow(EvalHost& host, int32_t sheet, uint32_t col) {
  host.ForEachCell(sheet, core::Rect{0, col, LastRow(host, sheet, 0, UINT32_MAX), col}, [&](uint32_t r, uint32_t, const Value& x) {
    if (x.IsNumeric()) v.emplace_back(x.AsDouble(), r), first = std::min(first, r), last = r, decimals = decimals || x.IsDecimal();
    return true;
  });
  std::stable_sort(v.begin(), v.end(), [](const auto& a, const auto& b) { return a.first < b.first; });
}

FilledRows::FilledRows(EvalHost& host, int32_t sheet, uint32_t col) {
  host.ForEachCell(sheet, core::Rect{0, col, LastRow(host, sheet, 0, UINT32_MAX), col}, [&](uint32_t r, uint32_t, const Value& x) {
    if (!x.IsEmpty()) filled.push_back(r);
    if (x.IsString() && x.str().empty()) empty_texts.push_back(r);
    return true;
  });
}

template <class T, class Make>
const T* RangeCache::Get(Shelf<T>& shelf, const std::string& key, uint64_t reads, uint64_t cells, Make&& make, uint64_t room) {
  Entry<T>* e = nullptr;
  {
    std::shared_lock lk(shelf.mu);
    if (const auto it = shelf.held.find(key); it != shelf.held.end()) e = it->second.get();
  }
  if (!e) {
    if (cells != 0) {
      // twice as many asks for each sixteenth of the room taken: what a few formulas share fills no more than a part of
      // it, and what thousands read always finds room
      const uint64_t full = std::min<uint64_t>(shelf.cells.load(std::memory_order_relaxed) * 16 / shelf.most, 20);
      const uint64_t hash = std::hash<std::string>{}(key) * 0x9E3779B97F4A7C15ull + reinterpret_cast<uintptr_t>(&shelf);
      if (!Worth(hash ^ (hash >> 29), reads, (kFirstAsks * cells) << full)) return nullptr;
    }
    std::unique_lock lk(shelf.mu);
    auto& at = shelf.held[key];
    if (!at) {
      at = std::make_unique<Entry<T>>();
      shelf.cells += room ? room : cells;
    }
    e = at.get();
  }
  std::call_once(e->made, [&] { e->held = make(); });
  return e->held.get();
}

const RangeCache::Waiting* RangeCache::WaitingIn(int32_t sheet, uint32_t col) {
  return Get(waiting_, PlaceKey(sheet, col), 0, 0, [&] {
    auto made = std::make_unique<Waiting>();
    made->known = reader_.WaitingRows(sheet, col, &made->rows);
    return made;
  });
}

std::vector<std::pair<int32_t, uint32_t>> RangeCache::Columns() const {
  std::shared_lock lk(waiting_.mu);
  std::vector<std::pair<int32_t, uint32_t>> out;
  for (const auto& [key, e] : waiting_.held) {
    uint32_t v[2];
    std::memcpy(v, key.data(), sizeof(v));
    out.emplace_back(static_cast<int32_t>(v[0]), v[1]);
  }
  return out;
}

bool RangeCache::Waits(EvalHost& host, int32_t sheet, const core::Rect& rect) {
  if (rect.Rows() < kWorthIt || rect.Cols() > 64) return false;
  for (uint32_t c = rect.c0; c <= rect.c1; ++c) {
    const Waiting* w = WaitingIn(sheet, c);
    if (!w || !w->known) continue;
    const auto it = std::lower_bound(w->rows.begin(), w->rows.end(), rect.r0);
    if (it == w->rows.end() || *it > rect.r1) continue;
    host.Cell(sheet, *it, c);
    return true;
  }
  return false;
}

bool RangeCache::Settled(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  const Waiting* w = WaitingIn(sheet, col);
  if (!w || !w->known) return false;
  const auto it = std::lower_bound(w->rows.begin(), w->rows.end(), r0);
  return it == w->rows.end() || *it > r1;
}

const ColumnKeys* RangeCache::Keys(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  if (!Settled(sheet, col, r0, r1)) return nullptr;
  const uint64_t reads = LastRow(reader_, sheet, r0, r1) - r0 + 1, cells = LastRow(reader_, sheet, 0, UINT32_MAX) + 1;
  return Get(keys_, PlaceKey(sheet, col), reads, cells, [&] { return std::make_unique<ColumnKeys>(reader_, sheet, col); });
}

const RunningSums* RangeCache::Sums(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  if (!Settled(sheet, col, r0, r1)) return nullptr;
  // the rows up to the next power of two: the totals of a group that starts at r0 don't read the list to its end
  const uint64_t reads = LastRow(reader_, sheet, r0, r1) - r0 + 1, upto = std::bit_ceil(reads);
  if (upto > kMostRows) return nullptr;
  const uint32_t end = LastRow(reader_, sheet, r0, r0 + static_cast<uint32_t>(upto) - 1);
  const RunningSums* s = Get(sums_, PlaceKey(sheet, col, r0, static_cast<uint32_t>(upto)), reads, end - r0 + 1,
                             [&] { return std::make_unique<RunningSums>(reader_, sheet, col, r0, end); });
  return s && s->usable ? s : nullptr;
}

const ValuesSoFar* RangeCache::UpTo(SoFar what, int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  if (!Settled(sheet, col, r0, r1)) return nullptr;
  const uint64_t reads = LastRow(reader_, sheet, r0, r1) - r0 + 1, upto = std::bit_ceil(reads);  // (as Sums)
  if (upto > kMostRows) return nullptr;
  const uint32_t end = LastRow(reader_, sheet, r0, r0 + static_cast<uint32_t>(upto) - 1);
  return Get(so_far_, PlaceKey(sheet, col, r0, static_cast<uint32_t>(upto), static_cast<uint32_t>(what)), reads, end - r0 + 1,
             [&] { return std::make_unique<ValuesSoFar>(reader_, sheet, col, r0, end, what); });
}

const ColumnNumbers* RangeCache::Numbers(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  if (!Settled(sheet, col, r0, r1)) return nullptr;
  const uint64_t reads = LastRow(reader_, sheet, r0, r1) - r0 + 1, cells = LastRow(reader_, sheet, 0, UINT32_MAX) + 1;
  return Get(numbers_, PlaceKey(sheet, col), reads, cells, [&] { return std::make_unique<ColumnNumbers>(reader_, sheet, col); });
}

const NumberOrder* RangeCache::Order(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  const ColumnNumbers* numbers = Numbers(sheet, col, r0, r1);
  if (!numbers) return nullptr;
  const uint64_t reads = LastRow(reader_, sheet, r0, r1) - r0 + 1;
  return Get(orders_, PlaceKey(sheet, col), reads, numbers->above.size(), [&] { return std::make_unique<NumberOrder>(*numbers); });
}

const ShownRuns* RangeCache::Expression(const std::string& key, uint64_t reads, uint64_t cells, const std::function<std::unique_ptr<ShownRuns>(EvalHost&)>& make) {
  // (most keep the rows of one symbol among many)
  return Get(expressions_, key, reads, cells, [&] { return make(reader_); }, cells / 8 + 1);
}

const EV* RangeCache::KeptArray(const std::string& key, uint64_t cells, const std::function<EV()>& make) {
  return Get(arrays_, key, cells, cells, [&] {
    EV e = make();
    if (e.k != EV::K::Array || !e.a || e.refs) return std::unique_ptr<EV>();
    std::unique_lock lk(kept_mu_);
    kept_.insert(e.a.get());
    return std::make_unique<EV>(std::move(e));
  });
}

const ColumnKeys* RangeCache::KeysOf(const Array* kept) {
  {
    std::shared_lock lk(kept_mu_);
    if (!kept_.count(kept)) return nullptr;
  }
  const uint64_t at = reinterpret_cast<uintptr_t>(kept);
  return Get(array_keys_, PlaceKey(0, static_cast<uint32_t>(at >> 32), static_cast<uint32_t>(at)), kept->rows, kept->rows, [&] { return std::make_unique<ColumnKeys>(*kept); });
}

const SortedNumbers* RangeCache::Sorted(int32_t sheet, const core::Rect& rect) {
  if (rect.Cols() > 64) return nullptr;
  for (uint32_t c = rect.c0; c <= rect.c1; ++c) {
    if (!Settled(sheet, c, rect.r0, rect.r1)) return nullptr;
  }
  const uint64_t cells = (LastRow(reader_, sheet, rect.r0, rect.r1) - rect.r0 + 1) * rect.Cols();
  const SortedNumbers* s =
      Get(sorted_, PlaceKey(sheet, rect.r0, rect.c0, rect.r1, rect.c1), cells, 2 * cells, [&] { return std::make_unique<SortedNumbers>(reader_, sheet, rect); });
  return s && s->usable ? s : nullptr;
}

const NumbersByRow* RangeCache::ByRow(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  if (!Settled(sheet, col, r0, r1)) return nullptr;
  const uint64_t reads = LastRow(reader_, sheet, r0, r1) - r0 + 1, cells = LastRow(reader_, sheet, 0, UINT32_MAX) + 1;
  return Get(by_row_, PlaceKey(sheet, col), reads, cells, [&] { return std::make_unique<NumbersByRow>(reader_, sheet, col); });
}

const FilledRows* RangeCache::Filled(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  if (!Settled(sheet, col, r0, r1)) return nullptr;
  const uint64_t reads = LastRow(reader_, sheet, r0, r1) - r0 + 1, cells = LastRow(reader_, sheet, 0, UINT32_MAX) + 1;
  return Get(filled_, PlaceKey(sheet, col), reads, cells, [&] { return std::make_unique<FilledRows>(reader_, sheet, col); });
}

const ShownRuns* RangeCache::Shown(const std::string& key, uint64_t reads, uint64_t cells, const std::function<std::unique_ptr<ShownRuns>(EvalHost&)>& make) {
  return Get(shown_, key, reads, cells, [&] { return make(reader_); });
}

const MetRows* RangeCache::Met(const std::string& key, uint64_t reads, uint64_t cells, const std::function<std::unique_ptr<MetRows>(EvalHost&)>& make) {
  return Get(met_, key, reads, cells, [&] { return make(reader_); });
}

bool RangeCache::Recall(const std::string& key, EV* out) {
  auto give = [&](const Answers::Answer& x) { *out = x.range ? EV::R(x.r) : EV::S(x.v); };
  Answers& a = answers_[std::hash<std::string>{}(key) % answers_.size()];
  std::lock_guard lk(a.mu);
  if (const auto it = a.held.find(key); it != a.held.end()) {
    give(it->second);
    return true;
  }
  auto was = a.before.extract(key);
  if (was.empty()) return false;
  give(was.mapped());
  a.Put(std::move(was.key()), std::move(was.mapped()));
  return true;
}

void RangeCache::Answers::Put(std::string key, Answer v) {
  if (held.size() >= 1024) {
    before = std::move(held);
    held.clear();
  }
  held.emplace(std::move(key), std::move(v));
}

void RangeCache::Remember(const std::string& key, const EV& e) {
  if (e.k != EV::K::Range && (e.k != EV::K::Scalar || e.s.IsPending())) return;
  Answers& a = answers_[std::hash<std::string>{}(key) % answers_.size()];
  std::lock_guard lk(a.mu);
  a.Put(key, e.k == EV::K::Range ? Answers::Answer{{}, e.r, true} : Answers::Answer{e.s, {}, false});
}

}  // namespace yc::formula
