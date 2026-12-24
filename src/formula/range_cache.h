// SPDX-License-Identifier: Apache-2.0
// range_cache.h - what thousands of formulas over the same long ranges share while none of the cells they read changes
//
// A column of =COUNTIFS($B$2:$B$300001,B2) or =XLOOKUP(H2,Orders[ID],Orders[Qty]) read the whole list at every row:
// 40,000 rows took 27 s and 300,000 a quarter of an hour. One wave of a parallel recalculation (Document::RecalcWaves)
// only reads the workbook, so what is worked out from a range holds until the wave ends, when all of it goes. The
// conditional formats read a snapshot, which never changes (CondFormatEval).
#pragma once

#include "formula/eval.h"

#include <array>
#include <atomic>
#include <functional>
#include <memory>
#include <mutex>
#include <shared_mutex>
#include <span>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace yc::formula {

// the rows of a column by what their cells hold. A list holds every cell the criteria (COUNTIF "=") and the lookup
// functions take for equal to the value; the lookups, which compare numbers exactly, check each of them again
class ColumnKeys {
 public:
  ColumnKeys(EvalHost& host, int32_t sheet, uint32_t col);
  explicit ColumnKeys(const Array& column);  // (rows count from its first)
  std::span<const uint32_t> Number(double x) const;             // ascending; equal at 15 digits, texts that read as it too
  std::span<const uint32_t> Text(const std::string& low) const;  // low: lowercased
  static std::span<const uint32_t> Within(std::span<const uint32_t> rows, uint32_t r0, uint32_t r1);
  bool TextsAsNumbers() const { return texts_as_numbers_; }  // a text of the column reads as a number ('2330)

 private:
  bool texts_as_numbers_ = false;
  void Make(const std::function<void(const std::function<void(uint32_t, const Value&)>&)>& each);
  std::unordered_map<uint64_t, uint32_t> numbers_;  // the bits of the number at 15 digits -> its list
  std::unordered_map<std::string, uint32_t> texts_;
  std::vector<uint32_t> start_;  // list i is rows_[start_[i], start_[i + 1])
  std::vector<uint32_t> rows_;
};

// SUM(D$2:D2), SUM(D$2:D3)... and AVERAGE, COUNT, MAX and MIN: a column from one row down, up to each of its rows
struct RunningSums {
  RunningSums(EvalHost& host, int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  bool usable = true;                // no Decimals (SUM adds those exactly)
  std::vector<double> sum, before;   // as SUM adds, and without the last number
  std::vector<double> most, least;
  std::vector<uint32_t> count;
  core::Value error;                 // the first error, at row error_row
  uint32_t error_row = UINT32_MAX;
};

// PRODUCT(D$2:D2), SUMSQ, GEOMEAN (the logarithms' sum), STDEV and VAR (the squares of the distances from the mean, summed):
// the same of a column up to each of its rows. NaN: the numbers so far have none
enum class SoFar : uint8_t { Product, Squares, Logs, Deviations };
struct ValuesSoFar {
  ValuesSoFar(EvalHost& host, int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1, SoFar what);
  std::vector<double> v;
  std::vector<uint32_t> count;
  uint32_t error_row = UINT32_MAX;  // the first error ends the list
};

// The squares of the distances from the mean, summed a number at a time, in pairs of doubles: exact to the last digits
// however long the list, so what it comes to at a row doesn't depend on whether it was gone on from
class Deviations {
 public:
  void Add(double x);
  double Sum() const;  // NaN: too little of it is left beside the squares (the first number is far from all others)

 private:
  struct Pair {
    double hi = 0, lo = 0;
  };
  static Pair Plus(Pair a, Pair b);
  static Pair Times(Pair a, Pair b);
  double first_ = 0;  // subtracted from each number
  Pair sum_, squares_;
  uint64_t n_ = 0;
};

double MiddleOf(double a, double b);  // MEDIAN's of an even number of values

// the numbers of a column in the order of the rows: a part of it is read without a visit to each cell
struct ColumnNumbers {
  ColumnNumbers(EvalHost& host, int32_t sheet, uint32_t col);
  std::vector<double> v;
  std::vector<uint32_t> above;   // how many of them lie above each row
  std::vector<uint32_t> errors;  // the rows with an error
  bool decimals = false;         // among them: v has them rounded
  std::vector<double> total;     // of the first n numbers, when they are integers: a part of it is the difference of two
};

// Which of any part of ColumnNumbers is the k-th smallest, and how many of it lie below a number, in a few steps (a wavelet
// matrix): MEDIAN(D$2:D2), PERCENTILE(D2:D$900,0.9), COUNTIF(D$2:D2,">"&D2)
class NumberOrder {
 public:
  explicit NumberOrder(const ColumnNumbers& numbers);
  double Kth(size_t a, size_t b, size_t k) const;        // of numbers a..b (b not in it), k from 0
  size_t Below(size_t a, size_t b, size_t rank) const;  // how many of them are one of the first `rank` different numbers
  const std::vector<double>& Different() const { return different_; }  // ascending

 private:
  struct Level {
    std::vector<uint64_t> bits;
    std::vector<uint32_t> ones;  // before each word
    size_t zeros = 0;
    size_t Ones(size_t i) const;
  };
  std::vector<Level> levels_;  // the highest bit of the ranks first
  std::vector<double> different_;
};

// the numbers of a range in order (RANK)
struct SortedNumbers {
  SortedNumbers(EvalHost& host, int32_t sheet, const core::Rect& rect);
  bool usable = true;  // no error among them
  std::vector<double> v;
};

// the numbers of a column in order, each with its row (SUMIFS(..., Time, ">="&A2-0.01, Time, "<="&A2): a window of time)
struct NumbersByRow {
  NumbersByRow(EvalHost& host, int32_t sheet, uint32_t col);
  std::vector<std::pair<double, uint32_t>> v;
  bool decimals = false;                  // among them: v has them rounded
  uint32_t first = UINT32_MAX, last = 0;  // the rows they lie between
};

// the cells of a column that hold something (COUNTA(B$2:B2), COUNTBLANK), and those of them with an empty text, by row
struct FilledRows {
  FilledRows(EvalHost& host, int32_t sheet, uint32_t col);
  std::vector<uint32_t> filled, empty_texts;
};

// SUBTOTAL(3,B$2:B2), the numbers of the rows a filter shows: the cells it counts from one row down, and what they add
// up to so far
struct ShownRuns {
  std::vector<uint32_t> rows;
  std::vector<RunSoFar> runs;       // beside the rows
  uint32_t error_row = UINT32_MAX;  // an error among them ends the list
};

// the rows below a first one that meet criteria (SUMIFS(C$2:C2,A$2:A2,A2), a position by symbol; COUNTIFS(A:A,A2,D:D,">"&D2),
// a rank in its symbol), and what the values beside them come to up to each. Rows count from the first one
struct MetRows {
  std::vector<uint32_t> rows;     // ascending; in the order of `by` when order is 2
  std::vector<double> by;         // the numbers of a column that criteria compare by size, beside the rows
  int order = 0;                  // of by: 1 ascending with the rows, -1 descending, 2 neither
  std::vector<double> total;      // the sum, the most or the least so far, added from the top
  std::vector<uint32_t> numbers;  // how many so far
  bool whole = true;              // integers only: the sum of a part is the difference of two
  core::Value error;              // the first among the values, beside rows[error_at]
  size_t error_at = SIZE_MAX;
  uint32_t last = 0;              // the last of the rows
};

class RangeCache {
 public:
  static constexpr uint64_t kWorthIt = 128;  // cells: a shorter range is read as quickly
  static constexpr size_t kFewRows = 64;     // that meet a criterion: walked as quickly as looked up

  // reader: reads the cells for every thread (it has nothing of a formula's own)
  explicit RangeCache(EvalHost& reader) : reader_(reader) {}

  // null: read the cells (the formulas asked for few of them so far, or a cell of the range still waits to be calculated)
  const ColumnKeys* Keys(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  const RunningSums* Sums(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  const ValuesSoFar* UpTo(SoFar what, int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  const ColumnNumbers* Numbers(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  const NumberOrder* Order(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);  // (of Numbers)
  // what an expression of long columns comes to down to each row (SUMPRODUCT((A$2:A2=A2)*C$2:C2)); rows from the first one
  const ShownRuns* Expression(const std::string& key, uint64_t reads, uint64_t cells, const std::function<std::unique_ptr<ShownRuns>(EvalHost&)>& make);
  // the array of an expression that is the same in every formula ($A$2:$A$900&$B$2:$B$900), and its values by row
  const EV* KeptArray(const std::string& key, uint64_t cells, const std::function<EV()>& make);
  const ColumnKeys* KeysOf(const Array* kept);  // null: not a kept one
  const SortedNumbers* Sorted(int32_t sheet, const core::Rect& rect);
  const NumbersByRow* ByRow(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  const FilledRows* Filled(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);
  const ShownRuns* Shown(const std::string& key, uint64_t reads, uint64_t cells, const std::function<std::unique_ptr<ShownRuns>(EvalHost&)>& make);
  // key says what is asked for; reads, cells: as Get's
  const MetRows* Met(const std::string& key, uint64_t reads, uint64_t cells, const std::function<std::unique_ptr<MetRows>(EvalHost&)>& make);
  bool Settled(int32_t sheet, uint32_t col, uint32_t r0, uint32_t r1);  // no cell of these waits
  // a cell of these waits, and the formula calculated through `host` with them: whatever it makes of the rest is thrown
  // away (told to the host; no reading of 300,000 cells first)
  bool Waits(EvalHost& host, int32_t sheet, const core::Rect& rect);

  std::vector<std::pair<int32_t, uint32_t>> Columns() const;  // the (sheet, column) of the ranges asked for so far

  // the answers of whole calls (=E2/MAX(E$2:E$300001), a list of 300,000 rows with 97 symbols): key says all it reads
  // (a value, or the one cell or range a lookup gives)
  bool Recall(const std::string& key, EV* out);
  void Remember(const std::string& key, const EV& e);

 private:
  static constexpr uint64_t kFirstAsks = 4;  // a shared form is made once formulas read this many times its cells
  static constexpr uint64_t kMostRows = 1 << 23;  // of a running total
  template <class T>
  struct Entry {
    std::once_flag made;
    std::unique_ptr<T> held;
  };
  template <class T>
  struct Shelf {
    explicit Shelf(uint64_t cells) : most(cells) {}
    const uint64_t most;             // cells of it to hold: the fuller, the more a form must be asked for to join
    std::atomic<uint64_t> cells{0};
    mutable std::shared_mutex mu;
    std::unordered_map<std::string, std::unique_ptr<Entry<T>>> held;
  };
  // the cells formulas read of each form not made yet. A window that moves down the list (=AVERAGE(B2:B201) for each row)
  // asks for another form at every row, and each is read a few times: they were all made, 8 GB for 60,000 rows of six
  // columns, and left no room for the running total beside them. The counts of two forms that meet in a slot start again
  std::array<std::atomic<uint64_t>, 1 << 14> asked_{};
  bool Worth(uint64_t hash, uint64_t cells, uint64_t enough);
  struct Waiting {
    bool known = false;
    std::vector<uint32_t> rows;
  };
  const Waiting* WaitingIn(int32_t sheet, uint32_t col);
  // reads: the cells the formula reads without the form; cells: those the form is made of (0: made at once)
  // room: of the shelf, where a form takes less of it than the cells it is made of
  template <class T, class Make>
  const T* Get(Shelf<T>& shelf, const std::string& key, uint64_t reads, uint64_t cells, Make&& make, uint64_t room = 0);

  EvalHost& reader_;
  Shelf<ColumnKeys> keys_{1 << 26};
  Shelf<RunningSums> sums_{1 << 24};
  Shelf<ValuesSoFar> so_far_{1 << 24};
  Shelf<ColumnNumbers> numbers_{1 << 26};
  Shelf<NumberOrder> orders_{1 << 26};
  Shelf<ShownRuns> expressions_{1 << 26};
  Shelf<EV> arrays_{1 << 24};
  Shelf<ColumnKeys> array_keys_{1 << 24};
  std::shared_mutex kept_mu_;
  std::unordered_set<const Array*> kept_;
  Shelf<SortedNumbers> sorted_{1 << 26};
  Shelf<NumbersByRow> by_row_{1 << 26};
  Shelf<MetRows> met_{1 << 23};
  Shelf<FilledRows> filled_{1 << 26};
  Shelf<ShownRuns> shown_{1 << 23};
  Shelf<Waiting> waiting_{1};
  // when `held` is full it becomes `before`, and an answer asked for again comes back from there: the ones nobody asks
  // for twice (=COUNTIF(A$2:A2,A2) in each row) make room for those that thousands of rows share
  struct Answers {
    std::mutex mu;
    struct Answer {
      core::Value v;
      RangeRef r;
      bool range = false;
    };
    std::unordered_map<std::string, Answer> held, before;
    void Put(std::string key, Answer v);
  };
  std::array<Answers, 64> answers_;
};

// While one is alive the calls made for each element of an array (XLOOKUP(A2:A9000,...), SUMPRODUCT(1/COUNTIF(A2:A9000,A2:A9000)))
// share the ranges they read, as the formulas of a wave do: each read the list to its end
class SharedReads {
 public:
  SharedReads(EvalHost& host, uint64_t calls) : host_(host), on_(calls >= 64 && host.ShareReads(true)) {}
  ~SharedReads() {
    if (on_) host_.ShareReads(false);
  }
  SharedReads(const SharedReads&) = delete;
  SharedReads& operator=(const SharedReads&) = delete;

 private:
  EvalHost& host_;
  const bool on_;
};

}  // namespace yc::formula
