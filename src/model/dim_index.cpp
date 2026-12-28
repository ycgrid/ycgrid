// SPDX-License-Identifier: Apache-2.0
#include "model/dim_index.h"

#include <algorithm>

namespace yc::model {

size_t DimIndex::Find(int64_t index) const {
  return static_cast<size_t>(std::lower_bound(idx_.begin(), idx_.end(), index) - idx_.begin());
}

int32_t DimIndex::Size(int64_t index) const {
  const size_t j = Find(index);
  if (j < idx_.size() && idx_[j] == index) return size_[j];
  return default_;
}

bool DimIndex::IsCustom(int64_t index) const {
  const size_t j = Find(index);
  return j < idx_.size() && idx_[j] == index && size_[j] != 0 && !Stale(j);
}

void DimIndex::Compact() {
  size_t k = 0;
  for (size_t j = 0; j < idx_.size(); ++j) {
    if (Stale(j)) continue;
    idx_[k] = idx_[j];
    size_[k] = size_[j];
    saved_[k] = saved_[j];
    ++k;
  }
  idx_.resize(k);
  size_.resize(k);
  saved_.resize(k);
  stale_ = 0;
  dirty_ = true;
}

void DimIndex::Set(int64_t index, int32_t size) {
  const size_t j = Find(index);
  const bool exists = j < idx_.size() && idx_[j] == index;
  if (size == default_) {
    if (exists && !Stale(j)) {  // left in place, dropped by Compact once half the entries are stale
      size_[j] = default_;
      saved_[j] = -1;
      if (++stale_ > 64 && stale_ * 2 > idx_.size()) Compact();
    }
  } else if (exists) {
    if (Stale(j)) --stale_;
    size_[j] = size;
    saved_[j] = 0;
  } else {
    idx_.insert(idx_.begin() + static_cast<std::ptrdiff_t>(j), index);
    size_.insert(size_.begin() + static_cast<std::ptrdiff_t>(j), size);
    saved_.insert(saved_.begin() + static_cast<std::ptrdiff_t>(j), 0);
  }
  dirty_ = true;
}

void DimIndex::SetRuns(const std::vector<std::pair<int64_t, int64_t>>& runs, int32_t size) {
  if (runs.empty()) return;
  size_t lines = 0;
  for (const auto& [a, b] : runs) lines += static_cast<size_t>(b - a + 1);
  if (lines <= 64) {  // (a row or two: no pass over every entry for them)
    for (const auto& [a, b] : runs) {
      for (int64_t i = a; i <= b; ++i) Set(i, size);
    }
    return;
  }
  if (stale_) Compact();
  const size_t more = size != default_ ? lines : 0;
  std::vector<int64_t> idx;
  std::vector<int32_t> sizes, saved;
  idx.reserve(idx_.size() + more);
  sizes.reserve(idx_.size() + more);
  saved.reserve(idx_.size() + more);
  size_t j = 0;
  const auto keep_until = [&](int64_t line) {  // the entries before `line` stay
    for (; j < idx_.size() && idx_[j] < line; ++j) idx.push_back(idx_[j]), sizes.push_back(size_[j]), saved.push_back(saved_[j]);
  };
  for (const auto& [a, b] : runs) {
    keep_until(a);
    while (j < idx_.size() && idx_[j] <= b) ++j;  // (replaced, or back at the default)
    if (size == default_) continue;
    for (int64_t i = a; i <= b; ++i) idx.push_back(i), sizes.push_back(size), saved.push_back(0);
  }
  keep_until(INT64_MAX);
  idx_.swap(idx);
  size_.swap(sizes);
  saved_.swap(saved);
  dirty_ = true;
}

void DimIndex::HideRuns(const std::vector<std::pair<int64_t, int64_t>>& runs, bool hidden) {
  size_t lines = 0;
  for (const auto& [a, b] : runs) lines += static_cast<size_t>(b - a + 1);
  if (lines <= 64) {
    for (const auto& [a, b] : runs) {
      for (int64_t i = a; i <= b; ++i) Hide(i, hidden);
    }
    return;
  }
  if (stale_) Compact();
  const size_t more = hidden ? lines : 0;
  std::vector<int64_t> idx;
  std::vector<int32_t> sizes, saved;
  idx.reserve(idx_.size() + more);
  sizes.reserve(idx_.size() + more);
  saved.reserve(idx_.size() + more);
  const auto put = [&](int64_t line, int32_t size, int32_t was) { idx.push_back(line), sizes.push_back(size), saved.push_back(was); };
  size_t j = 0;
  const auto keep_until = [&](int64_t line) {
    for (; j < idx_.size() && idx_[j] < line; ++j) put(idx_[j], size_[j], saved_[j]);
  };
  for (const auto& [a, b] : runs) {
    keep_until(a);
    if (hidden) {  // every line hidden, with the size it had; one hidden already as it is
      for (int64_t i = a; i <= b; ++i) {
        if (j < idx_.size() && idx_[j] == i) {
          put(i, 0, size_[j] == 0 ? saved_[j] : size_[j]);
          ++j;
        } else {
          put(i, 0, default_);
        }
      }
    } else {  // the hidden lines back at the size they had (at the default: no entry)
      for (; j < idx_.size() && idx_[j] <= b; ++j) {
        if (size_[j] != 0) put(idx_[j], size_[j], saved_[j]);
        else if (saved_[j] && saved_[j] != default_) put(idx_[j], saved_[j], 0);
      }
    }
  }
  keep_until(INT64_MAX);
  idx_.swap(idx);
  size_.swap(sizes);
  saved_.swap(saved);
  dirty_ = true;
}

void DimIndex::Hide(int64_t index, bool hidden) {
  const size_t j = Find(index);
  const bool exists = j < idx_.size() && idx_[j] == index;
  if (hidden) {
    const int32_t cur = exists ? size_[j] : default_;
    if (cur == 0) return;
    if (exists) {
      if (Stale(j)) --stale_;
      saved_[j] = cur;
      size_[j] = 0;
    } else {
      idx_.insert(idx_.begin() + static_cast<std::ptrdiff_t>(j), index);
      size_.insert(size_.begin() + static_cast<std::ptrdiff_t>(j), 0);
      saved_.insert(saved_.begin() + static_cast<std::ptrdiff_t>(j), default_);
    }
  } else if (exists && size_[j] == 0) {
    const int32_t restore = saved_[j] ? saved_[j] : default_;
    Set(index, restore);
  }
  dirty_ = true;
}

void DimIndex::Rebuild() const {
  before_.resize(idx_.size());
  int64_t acc = 0;
  for (size_t j = 0; j < idx_.size(); ++j) {
    before_[j] = acc;
    acc += static_cast<int64_t>(size_[j]) - default_;
  }
  dirty_ = false;
}

int64_t DimIndex::Offset(int64_t index) const {
  if (dirty_) Rebuild();
  const size_t j = Find(index);
  int64_t delta = 0;
  if (j > 0) delta = before_[j - 1] + (static_cast<int64_t>(size_[j - 1]) - default_);
  return index * default_ + delta;
}

int64_t DimIndex::IndexAt(int64_t px) const {
  if (px <= 0) return 0;
  if (dirty_) Rebuild();
  size_t lo = 0, hi = idx_.size();
  while (lo < hi) {
    const size_t mid = (lo + hi) / 2;
    const int64_t off = idx_[mid] * default_ + before_[mid];
    if (off <= px) lo = mid + 1;
    else hi = mid;
  }
  if (lo == 0) return px / default_;
  const size_t j = lo - 1;
  const int64_t off = idx_[j] * default_ + before_[j];
  if (px < off + size_[j]) return idx_[j];
  return idx_[j] + 1 + (px - (off + size_[j])) / default_;
}

int64_t DimIndex::NextVisible(int64_t index, int dir, int64_t limit) const {
  if (index < 0 || index >= limit) return -1;
  const size_t j = Find(index);
  if (j >= idx_.size() || idx_[j] != index || size_[j] > 0) return index;
  // a hidden line: the lines hidden around it stand at the same place, so the entries say where they end without a
  // step for each (the rows under a report hidden to the sheet's end: a million searches for each line asked)
  if (dirty_) Rebuild();
  auto place = [&](size_t k) { return idx_[k] * default_ + before_[k]; };
  const int64_t at = place(j);
  if (dir > 0) {
    size_t lo = j, hi = idx_.size();  // the last entry at that place: every line up to it is hidden
    while (lo + 1 < hi) {
      const size_t mid = lo + (hi - lo) / 2;
      if (place(mid) <= at) lo = mid;
      else hi = mid;
    }
    const int64_t next = size_[lo] > 0 ? idx_[lo] : idx_[lo] + 1;
    return next < limit ? next : -1;
  }
  size_t lo = 0, hi = j;  // the first entry at that place: the line before it is shown, when there is one
  while (lo < hi) {
    const size_t mid = lo + (hi - lo) / 2;
    if (place(mid) < at) lo = mid + 1;
    else hi = mid;
  }
  return idx_[lo] - 1;  // (-1: hidden from the first line on)
}

void DimIndex::SetLevel(int64_t index, int level) {
  auto it = levels_.find(index);
  if (it != levels_.end()) --level_count_[static_cast<size_t>(Slot(it->second))];
  if (level <= 0) {
    if (it != levels_.end()) levels_.erase(it);
    return;
  }
  const uint8_t l = static_cast<uint8_t>(level > kMaxOutline ? kMaxOutline : level);
  if (it != levels_.end()) it->second = l;
  else levels_.emplace(index, l);
  ++level_count_[l];
}

int DimIndex::MaxLevel() const {
  for (int l = kMaxOutline; l > 0; --l) {
    if (level_count_[static_cast<size_t>(l)] > 0) return l;
  }
  return 0;
}

void DimIndex::CountLevels() {
  level_count_.fill(0);
  for (const auto& [i, l] : levels_) ++level_count_[static_cast<size_t>(Slot(l))];
}

void DimIndex::Insert(int64_t at, int64_t count) {
  for (auto& i : idx_) {
    if (i >= at) i += count;
  }
  if (!levels_.empty()) {
    // inserted rows inside a group join it (the level of the row above, like Excel)
    std::map<int64_t, uint8_t> o;
    for (const auto& [i, l] : levels_) o.emplace_hint(o.end(), i >= at ? i + count : i, l);  // in order: no search
    const int inherit = at > 0 && Level(at - 1) && Level(at) ? std::min(Level(at - 1), Level(at)) : 0;
    if (inherit) {
      for (int64_t k = at; k < at + count; ++k) o[k] = static_cast<uint8_t>(inherit);
    }
    levels_ = std::move(o);
    CountLevels();
  }
  if (!collapsed_.empty()) {
    std::set<int64_t> o;
    for (const int64_t i : collapsed_) o.emplace_hint(o.end(), i >= at ? i + count : i);
    collapsed_ = std::move(o);
  }
  dirty_ = true;
}

void DimIndex::Remove(int64_t at, int64_t count) {
  std::vector<int64_t> ni;
  std::vector<int32_t> ns, nsv;
  for (size_t j = 0; j < idx_.size(); ++j) {
    if ((idx_[j] >= at && idx_[j] < at + count) || Stale(j)) continue;  // the stale ones go too
    ni.push_back(idx_[j] >= at + count ? idx_[j] - count : idx_[j]);
    ns.push_back(size_[j]);
    nsv.push_back(saved_[j]);
  }
  idx_.swap(ni);
  size_.swap(ns);
  saved_.swap(nsv);
  stale_ = 0;
  if (!levels_.empty()) {
    std::map<int64_t, uint8_t> o;
    for (const auto& [i, l] : levels_) {
      if (i >= at && i < at + count) continue;
      o.emplace_hint(o.end(), i >= at + count ? i - count : i, l);  // in order: no search
    }
    levels_ = std::move(o);
    CountLevels();
  }
  if (!collapsed_.empty()) {
    std::set<int64_t> o;
    for (const int64_t i : collapsed_) {
      if (i < at || i >= at + count) o.emplace_hint(o.end(), i >= at + count ? i - count : i);
    }
    collapsed_ = std::move(o);
  }
  dirty_ = true;
}

void DimIndex::RemoveRuns(const std::vector<std::pair<int64_t, int64_t>>& runs) {
  // the entries are in order, as the runs are: one walk along both (a Remove a run copied every entry each time, and the
  // rows a filter shows of a long list are thousands of runs among as many hidden rows)
  auto walk = [&](const auto& items, auto index_of, auto keep) {
    size_t k = 0;
    int64_t gone = 0;  // lines deleted before the entry
    for (const auto& x : items) {
      const int64_t i = index_of(x);
      while (k < runs.size() && runs[k].second < i) gone += runs[k].second - runs[k].first + 1, ++k;
      if (k < runs.size() && i >= runs[k].first) continue;
      keep(x, i - gone);
    }
  };
  const std::vector<Entry> was = Entries();
  std::vector<Entry> now;
  now.reserve(was.size());
  walk(was, [](const Entry& e) { return e.index; }, [&](const Entry& e, int64_t i) { now.push_back({i, e.size, e.saved}); });
  std::map<int64_t, uint8_t> levels;
  walk(levels_, [](const auto& e) { return e.first; }, [&](const auto& e, int64_t i) { levels.emplace_hint(levels.end(), i, e.second); });
  std::set<int64_t> collapsed;
  walk(collapsed_, [](int64_t i) { return i; }, [&](int64_t, int64_t i) { collapsed.emplace_hint(collapsed.end(), i); });
  Load(default_, now);
  LoadLevels(std::move(levels));
  collapsed_ = std::move(collapsed);
}

void DimIndex::InsertRuns(const std::vector<std::pair<int64_t, int64_t>>& runs) {
  auto walk = [&](const auto& items, auto index_of, auto keep) {
    size_t k = 0;
    int64_t put = 0;  // lines put in before the entry
    for (const auto& x : items) {
      const int64_t i = index_of(x);
      while (k < runs.size() && runs[k].first <= i) put += runs[k].second, ++k;
      keep(x, i + put);
    }
  };
  const std::vector<Entry> was = Entries();
  std::vector<Entry> now;
  now.reserve(was.size());
  walk(was, [](const Entry& e) { return e.index; }, [&](const Entry& e, int64_t i) { now.push_back({i, e.size, e.saved}); });
  std::map<int64_t, uint8_t> levels;
  walk(levels_, [](const auto& e) { return e.first; }, [&](const auto& e, int64_t i) { levels.emplace_hint(levels.end(), i, e.second); });
  std::set<int64_t> collapsed;
  walk(collapsed_, [](int64_t i) { return i; }, [&](int64_t, int64_t i) { collapsed.emplace_hint(collapsed.end(), i); });
  Load(default_, now);
  LoadLevels(std::move(levels));
  collapsed_ = std::move(collapsed);
}

std::vector<DimIndex::Entry> DimIndex::Entries() const {
  std::vector<Entry> out;
  out.reserve(idx_.size() - stale_);
  for (size_t j = 0; j < idx_.size(); ++j) {
    if (!Stale(j)) out.push_back({idx_[j], size_[j], saved_[j]});
  }
  return out;
}

void DimIndex::CopyRange(const DimIndex& from, int64_t a, int64_t b) {
  std::vector<Entry> in;
  for (const Entry& e : from.Entries()) {
    if (e.index >= a && e.index <= b) in.push_back(e);
  }
  PutRange(a, b, in);
}

void DimIndex::PutRange(int64_t a, int64_t b, const std::vector<Entry>& in) {
  std::vector<Entry> out;
  for (const Entry& e : Entries()) {
    if (e.index < a || e.index > b) out.push_back(e);
  }
  out.insert(out.end(), in.begin(), in.end());
  std::sort(out.begin(), out.end(), [](const Entry& x, const Entry& y) { return x.index < y.index; });
  Load(default_, out);
}

void DimIndex::Load(int32_t default_size, const std::vector<Entry>& entries) {
  default_ = default_size > 0 ? default_size : 1;
  idx_.clear();
  size_.clear();
  saved_.clear();
  stale_ = 0;
  for (const Entry& e : entries) {
    idx_.push_back(e.index);
    size_.push_back(e.size);
    saved_.push_back(e.saved > 0 ? e.saved : 0);
  }
  dirty_ = true;
}

}  // namespace yc::model
