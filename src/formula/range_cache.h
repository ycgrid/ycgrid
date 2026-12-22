// SPDX-License-Identifier: Apache-2.0
// range_cache.h - what thousands of formulas over the same long ranges share while none of the cells they read changes
//
// A column of =COUNTIFS($B$2:$B$300001,B2) or =XLOOKUP(H2,Orders[ID],Orders[Qty]) read the whole list at every row:
// 40,000 rows took 27 s and 300,000 a quarter of an hour. One wave of a parallel recalculation (Document::RecalcWaves)
// only reads the workbook, so what is worked out from a range holds until the wave ends, when all of it goes.
#pragma once

#include "formula/eval.h"

#include <array>
#include <atomic>
#include <memory>
#include <mutex>
#include <shared_mutex>
#include <span>
#include <string>
#include <unordered_map>
#include <vector>

namespace yc::formula {

// the rows of a column by what their cells hold. A list holds every cell the criteria (COUNTIF "=") and the lookup
// functions take for equal to the value; the lookups, which compare numbers exactly, check each of them again
class ColumnKeys {
 public:
  ColumnKeys(EvalHost& host, int32_t sheet, uint32_t col);
  std::span<const uint32_t> Number(double x) const;             // ascending; equal at 15 digits, texts that read as it too
  std::span<const uint32_t> Text(const std::string& low) const;  // low: lowercased
  static std::span<const uint32_t> Within(std::span<const uint32_t> rows, uint32_t r0, uint32_t r1);

 private:
  std::unordered_map<uint64_t, uint32_t> numbers_;  // the bits of the number at 15 digits -> its list
  std::unordered_map<std::string, uint32_t> texts_;
  std::vector<uint32_t> start_;  // list i is rows_[start_[i], start_[i + 1])
  std::vector<uint32_t> rows_;
};

// SUM(D$2:D2), SUM(D$2:D3)... and AVERAGE, COUNT, MAX and MIN: a column from one row down, up to each of its rows
struct RunningSums {
  RunningSums(EvalHost& host, int32_t sheet, uint32_t col, uint32_t r0);
  bool usable = true;                // no Decimals (SUM adds those exactly)
  std::vector<double> sum, before;   // as SUM adds, and without the last number
  std::vector<double> most, least;
  std::vector<uint32_t> count;
  core::Value error;                 // the first error, at row error_row
  uint32_t error_row = UINT32_MAX;
};

// the numbers of a range in order (RANK)
struct SortedNumbers {
  SortedNumbers(EvalHost& host, int32_t sheet, const core::Rect& rect);
  bool usable = true;  // no error among them
  std::vector<double> v;
};

class RangeCache {
 public:
  static constexpr uint64_t kWorthIt = 128;  // cells: a shorter range is read as quickly

  // reader: reads the cells for every thread (it has nothing of a formula's own)
  explicit RangeCache(EvalHost& reader) : reader_(reader) {}

  // null: read the cells (few formulas asked for it so far, or a cell of the range still waits to be calculated)
  const ColumnKeys* Keys(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  const RunningSums* Sums(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  const SortedNumbers* Sorted(int32_t sheet, const core::Rect& rect);
  bool Settled(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);  // no cell of these waits
  // a cell of these waits, and the formula calculated through `host` with them: whatever it makes of the rest is thrown
  // away (told to the host; no reading of 300,000 cells first)
  bool Waits(EvalHost& host, int32_t sheet, const core::Rect& rect);

  // the answers of whole calls (=E2/MAX(E$2:E$300001), a list of 300,000 rows with 97 symbols): key says all it reads
  bool Recall(const std::string& key, core::Value* out);
  void Remember(const std::string& key, const core::Value& v);

 private:
  static constexpr int kFirstAsks = 4;       // read cell by cell before a shared form is made
  static constexpr size_t kMostHeld = 4096;  // of a kind (a window that moves down the list asks for another at each row)
  template <class T>
  struct Entry {
    std::atomic<int> asks{0};
    std::once_flag made;
    std::unique_ptr<T> held;
  };
  template <class T>
  struct Shelf {
    std::shared_mutex mu;
    std::unordered_map<std::string, std::unique_ptr<Entry<T>>> held;
    Entry<T>* At(const std::string& key);
  };
  struct Waiting {
    bool known = false;
    std::vector<uint32_t> rows;
  };
  const Waiting* WaitingIn(int32_t sheet, uint32_t col);
  template <class T, class Make>
  const T* Get(Shelf<T>& shelf, const std::string& key, int first_asks, Make&& make);

  EvalHost& reader_;
  Shelf<ColumnKeys> keys_;
  Shelf<RunningSums> sums_;
  Shelf<SortedNumbers> sorted_;
  Shelf<Waiting> waiting_;
  struct Answers {
    std::mutex mu;
    std::unordered_map<std::string, core::Value> held;
  };
  std::array<Answers, 64> answers_;
};

}  // namespace yc::formula
