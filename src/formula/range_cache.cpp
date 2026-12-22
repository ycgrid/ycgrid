// SPDX-License-Identifier: Apache-2.0
// range_cache.cpp - see range_cache.h
#include "formula/range_cache.h"

#include "formula/fn_util.h"
#include "formula/numfmt.h"

#include <algorithm>
#include <bit>
#include <cmath>
#include <cstring>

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

core::Rect ColumnRect(EvalHost& host, int32_t sheet, uint32_t col, uint32_t r0 = 0) { return core::Rect{r0, col, std::max(r0, host.UsedRect(sheet).r1), col}; }

}  // namespace

ColumnKeys::ColumnKeys(EvalHost& host, int32_t sheet, uint32_t col) {
  std::vector<std::pair<uint32_t, uint32_t>> at;  // (list, row), rows ascending
  uint32_t lists = 0;
  auto put = [&](auto& map, const auto& key, uint32_t row) {
    const auto [it, fresh] = map.try_emplace(key, lists);
    if (fresh) ++lists;
    at.emplace_back(it->second, row);
  };
  host.ForEachCell(sheet, ColumnRect(host, sheet, col), [&](uint32_t r, uint32_t, const Value& v) {
    if (v.IsNumeric()) {
      put(numbers_, NumberKey(v.AsDouble()), r);
    } else if (v.IsString()) {
      put(texts_, fn::Lower(v.str()), r);
      const InputParse p = ParseInput(v.str());  // (as Criteria::Match reads it)
      if (p.value.IsNumeric() && !p.typed_only) put(numbers_, NumberKey(p.value.AsDouble()), r);
    }
    return true;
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

RunningSums::RunningSums(EvalHost& host, int32_t sheet, uint32_t col, uint32_t r0) {
  const core::Rect rect = ColumnRect(host, sheet, col, r0);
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

SortedNumbers::SortedNumbers(EvalHost& host, int32_t sheet, const core::Rect& rect) {
  host.ForEachCell(sheet, rect, [&](uint32_t, uint32_t, const Value& x) {
    if (x.IsError()) usable = false;
    else if (x.IsNumeric()) v.push_back(x.AsDouble());
    return usable;
  });
  std::sort(v.begin(), v.end());
}

template <class T>
RangeCache::Entry<T>* RangeCache::Shelf<T>::At(const std::string& key) {
  {
    std::shared_lock lk(mu);
    if (const auto it = held.find(key); it != held.end()) return it->second.get();
    if (held.size() >= kMostHeld) return nullptr;
  }
  std::unique_lock lk(mu);
  auto& e = held[key];
  if (!e) e = std::make_unique<Entry<T>>();
  return e.get();
}

template <class T, class Make>
const T* RangeCache::Get(Shelf<T>& shelf, const std::string& key, int first_asks, Make&& make) {
  Entry<T>* e = shelf.At(key);
  if (!e) return nullptr;
  if (e->asks.load(std::memory_order_relaxed) < first_asks && e->asks.fetch_add(1, std::memory_order_relaxed) < first_asks) return nullptr;
  std::call_once(e->made, [&] { e->held = make(); });
  return e->held.get();
}

const RangeCache::Waiting* RangeCache::WaitingIn(int32_t sheet, uint32_t col) {
  return Get(waiting_, PlaceKey(sheet, col), 0, [&] {
    auto made = std::make_unique<Waiting>();
    made->known = reader_.WaitingRows(sheet, col, &made->rows);
    return made;
  });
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
  return Get(keys_, PlaceKey(sheet, col), kFirstAsks, [&] { return std::make_unique<ColumnKeys>(reader_, sheet, col); });
}

const RunningSums* RangeCache::Sums(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1) {
  if (!Settled(sheet, col, r0, r1)) return nullptr;
  const RunningSums* s = Get(sums_, PlaceKey(sheet, col, r0), kFirstAsks, [&] { return std::make_unique<RunningSums>(reader_, sheet, col, r0); });
  return s && s->usable ? s : nullptr;
}

const SortedNumbers* RangeCache::Sorted(int32_t sheet, const core::Rect& rect) {
  if (rect.Cols() > 64) return nullptr;
  for (uint32_t c = rect.c0; c <= rect.c1; ++c) {
    if (!Settled(sheet, c, rect.r0, rect.r1)) return nullptr;
  }
  const SortedNumbers* s =
      Get(sorted_, PlaceKey(sheet, rect.r0, rect.c0, rect.r1, rect.c1), kFirstAsks, [&] { return std::make_unique<SortedNumbers>(reader_, sheet, rect); });
  return s && s->usable ? s : nullptr;
}

bool RangeCache::Recall(const std::string& key, Value* out) {
  Answers& a = answers_[std::hash<std::string>{}(key) % answers_.size()];
  std::lock_guard lk(a.mu);
  const auto it = a.held.find(key);
  if (it == a.held.end()) return false;
  *out = it->second;
  return true;
}

void RangeCache::Remember(const std::string& key, const Value& v) {
  Answers& a = answers_[std::hash<std::string>{}(key) % answers_.size()];
  std::lock_guard lk(a.mu);
  if (a.held.size() < 512) a.held.emplace(key, v);  // (criteria that never come back fill it and stop there)
}

}  // namespace yc::formula
