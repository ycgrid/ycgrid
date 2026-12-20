// SPDX-License-Identifier: Apache-2.0
// column_view.h - [YC] columns of tens of millions of rows in their own types (the Data View's data): filters that
// work a column at a time and skip blocks by their range, sorts that keep their result, statistics, and the texts the
// window shows. The data stay where they were handed over (a shared memory section, a mapped .npy file, a vector):
// a Column points at them and keeps their owner alive. Everything here is safe to call from several threads at once.
#pragma once

#include <atomic>
#include <cstdint>
#include <memory>
#include <mutex>
#include <string>
#include <vector>

namespace yc::engine::cols {

enum class Type : uint8_t { I8, I16, I32, I64, U8, U16, U32, U64, F32, F64, Bool, Time, Dict };

constexpr size_t kBlock = 1 << 16;  // rows a block (the range kept for each, the unit of parallel work)

using Rows = std::shared_ptr<const std::vector<uint32_t>>;

// each block's range of values (numbers as doubles, times as ticks) and how many lack one: a filter skips a block that
// can't pass or passes whole (a time range over ticks in time order looks at a few blocks)
struct Zones {
  std::vector<double> lo, hi;
  std::vector<int64_t> tlo, thi;
  std::vector<uint32_t> missing;
};

// what a column works out once and keeps: its block ranges and its sorted orders
struct Caches {
  std::mutex mu;
  std::shared_ptr<const Zones> zones;
  Rows asc, desc;
};

struct Column {
  std::string name;
  Type type = Type::F64;
  size_t rows = 0;
  const void* data = nullptr;      // rows values of the type; Bool one byte a value; Dict int32 codes (-1: missing)
  const uint8_t* valid = nullptr;  // an Arrow validity bitmap (bit r of byte r / 8, 1: has a value), null: all have
  int64_t tick_ns = 1;             // Time: nanoseconds a tick (a naive datetime64's unit: the wall-clock time it holds)
  int digits = 0;                  // Time: the digits of a second its values need (0, 3, 6, 9), set by Prepare
  std::vector<std::string> dict;   // Dict: the distinct texts
  std::shared_ptr<const void> owner;  // keeps data, valid alive (a mapped view, a vector)
  std::shared_ptr<Caches> caches = std::make_shared<Caches>();

  bool Missing(size_t r) const;
  double Number(size_t r) const;  // NaN when missing; Time: seconds; Bool 0 / 1; Dict: NaN
  bool IsText() const { return type == Type::Dict; }
  bool IsTime() const { return type == Type::Time; }
};

struct Table {
  std::vector<Column> cols;
  size_t rows = 0;
};

// what has to be worked out once a column (a Time column's digits); false with the reason when the column can't be
// used (rows over 4,294,967,295, a code past the dictionary)
bool Prepare(Column* c, std::string* why);

// the text a cell shows: numbers with up to 10 significant digits, times "2026-01-02 08:45:00.123", "" when missing
std::string Text(const Column& c, size_t r);
std::string NumberText(const Column& c, double v);  // a statistic of the column (a mean of times is a time)
std::string WallText(int64_t sec, int64_t ns, int digits);
// "2026-01-02", "2026-01-02 09:30", "2026-01-02T09:30:15.123456789": nanoseconds since 1970 of that wall-clock time
bool ParseWall(const std::string& t, int64_t* ns);
void Civil(int64_t days, int* y, int* m, int* d);

// a filter box's text compiled for its column: ">5", ">=5", "<5", "<=5", "=5", "!=5", "a..b" (times as ParseWall or
// Unix seconds of the wall-clock time), text otherwise (contains, case-insensitive); "" passes every row
struct Pred {
  enum Kind : uint8_t { None, Range, NotEqual, Contains, Empty } kind = None;
  double lo = 0, hi = 0;                // Range over numbers
  bool lo_open = false, hi_open = false;
  int64_t tlo = 0, thi = 0;             // Range over times: ticks, closed
  double ne = 0;                        // NotEqual (times: ticks as a number)
  std::string text;                     // Contains, lower case
  std::vector<uint8_t> codes;           // Contains over a Dict column: whether each entry passes
  bool time = false;                    // over a Time column (tlo, thi, ne in ticks)
};
Pred Compile(const Column& c, const std::string& filter);
// whether every row now passes passed before too (typing more of a filter): the rows shown before are enough to test
bool Narrows(const Pred& now, const Pred& before);

// the rows (in the data's order) every filter lets through. before / before_preds: the last result and the filters it
// was made for, used when the new ones only narrow them. Null when cancelled.
Rows Filter(const Table& t, const std::vector<Pred>& preds, const Rows& before, const std::vector<Pred>* before_preds,
            const std::atomic<bool>* cancel = nullptr);

// every row of a column in order (equal values in the data's order, missing ones last either way), kept by the column
// once made; null when cancelled
Rows Sorted(const Column& c, bool descending, const std::atomic<bool>* cancel = nullptr);
// the rows of a sorted list that a filtered list holds, in the sorted order
Rows Keep(const Rows& sorted, const Rows& filtered, size_t rows, const std::atomic<bool>* cancel = nullptr);

struct Stats {
  size_t n = 0;
  double mean = 0, lo = 0, hi = 0;
};
Stats StatsOf(const Column& c, const Rows& rows);  // rows null: every row

// stable sort of (key, row) by key, keys of up to 64 bits, on all cores (exposed for its tests)
void RadixSort(std::vector<uint64_t>& keys, std::vector<uint32_t>& rows);

}  // namespace yc::engine::cols
