// SPDX-License-Identifier: Apache-2.0
// fn_util.h - small helpers shared by the function implementations (only for formula/fn_*.cpp)
#pragma once

#include "formula/eval.h"
#include "formula/functions.h"

#include <algorithm>
#include <cmath>
#include <functional>
#include <span>
#include <string>
#include <vector>

namespace yc::formula {
enum class SoFar : uint8_t;  // (range_cache.h)
struct ColumnNumbers;
class NumberOrder;
}

namespace yc::formula::fn {

using core::Err;

inline EV Er(Err e) { return EV::Err(e); }
inline EV Num(double d) { return EV::S(Value::Number(d)); }
inline EV Bool(bool b) { return EV::S(Value::Bool(b)); }
inline EV Str(std::string s) { return EV::S(Value::String(s)); }

inline int Argc(const Node& call) { return static_cast<int>(call.kids.size()); }
inline bool Has(const Node& call, int i) { return i < Argc(call) && call.kids[static_cast<size_t>(i)].kind != NK::Missing; }

#define YC_NUM(var, i)                                  \
  double var = 0;                                       \
  {                                                     \
    Value _e;                                           \
    if (!ev.ArgNumber(call.kids[(i)], &var, &_e)) return EV::S(_e); \
  }
#define YC_NUM_OPT(var, i, def)                         \
  double var = (def);                                   \
  if (Has(call, (i))) {                                 \
    Value _e;                                           \
    if (!ev.ArgNumber(call.kids[(i)], &var, &_e)) return EV::S(_e); \
  }
#define YC_TEXT(var, i)                                 \
  std::string var;                                      \
  {                                                     \
    Value _e;                                           \
    if (!ev.ArgText(call.kids[(i)], &var, &_e)) return EV::S(_e); \
  }
#define YC_BOOL_OPT(var, i, def)                        \
  bool var = (def);                                     \
  if (Has(call, (i))) {                                 \
    Value _e;                                           \
    if (!ev.ArgBool(call.kids[(i)], &var, &_e)) return EV::S(_e); \
  }
// YC_NUM_OPT and YC_BOOL_OPT keep the default for an argument left empty as well as for one that isn't there
// (MID("abc",2,) and INDEX(C1:C10,3,) in Excel). For other arguments Excel takes the default only when the argument
// isn't there and reads one left empty as 0 / FALSE: MATCH(5,C1:C10,) is an exact match, VLOOKUP(6,C1:D10,2,) #N/A,
// LOG(100,) #NUM! and NORM.S.DIST(1,) the density (Excel 16, measured per function). These two read it so.
#define YC_NUM_OPT_BLANK0(var, i, def)                  \
  double var = (def);                                   \
  if ((i) < Argc(call)) {                               \
    Value _e;                                           \
    if (!ev.ArgNumber(call.kids[(i)], &var, &_e)) return EV::S(_e); \
  }
#define YC_BOOL_OPT_BLANK0(var, i, def)                 \
  bool var = (def);                                     \
  if ((i) < Argc(call)) {                               \
    Value _e;                                           \
    if (!ev.ArgBool(call.kids[(i)], &var, &_e)) return EV::S(_e); \
  }

// A blank given directly as an argument (one left empty, IF's empty branch, +A8 of an empty cell, a lookup that
// found an empty cell) is the number 0 to the functions that read numbers, while a reference to an empty cell isn't
// there for them: AVERAGE(,4) is 2, COUNT(IF(TRUE,,1)) 1 and LARGE(,1) 0, but COUNT(A8) is 0 and AVERAGE(A8)
// #DIV/0! (Excel 16, measured).
inline EV BlankArgAsZero(EV e) {
  if (e.k == EV::K::Scalar && e.s.IsEmpty()) e.s = Value::Number(0);
  return e;
}

// what CollectNumbers reads besides numbers (its mode)
enum NumsMode : int {
  kNumsPlain = 0,
  // MAXA, MINA, VARA, STDEVA...: in a reference a logical is 1 / 0 and text 0; in an array both are left out
  // (Excel 16, measured: STDEVA({1,TRUE,3}) and VARA({1,"a",3}) see 1 and 3 only)
  kNumsA = 1,
  // AVERAGEA: as kNumsA, but text in an array is 0 as well (AVERAGEA({1,"2"}) is 0.5, AVERAGEA({1,FALSE}) 1)
  kNumsAverageA = 2,
  // PRODUCT: an argument left empty isn't there (PRODUCT(2,,3) is 6), where the others read 0
  kNumsSkipBlankArgs = 4,
};

// argument rules of SUM, AVERAGE etc.: numeric text and logicals given directly are converted, a blank given directly
// is 0 (BlankArgAsZero); ranges and arrays only contribute numbers
// false means an error was found (*err is set)
bool CollectNumbers(Evaluator& ev, const Node& call, std::vector<double>* out, Value* err, int first_arg = 0, int mode = kNumsPlain);

// The numbers MODE, MODE.SNGL and MODE.MULT read: a logical or a text given directly is left out, never read as a
// number (MODE(1,TRUE,TRUE) and MODE(1,"1") are #N/A), and a blank, given directly or as a reference to one empty
// cell, is #VALUE! (MODE(,0), MODE(1,A8,1) with A8 empty; Excel 16, measured).
bool CollectModeNumbers(Evaluator& ev, const Node& call, std::vector<double>* out, Value* err);

// exact SUM: accumulates as Decimal when there are Decimals
EV SumValues(Evaluator& ev, const Node& call);
// the call's only argument is a long range of one column: what the formulas share of it (RangeCache), and the range's
// numbers added up. false: read the cells
bool Running(Evaluator& ev, const Node& call, RunSoFar* run, bool extremes = false);  // extremes: the most and the least are asked for
bool OneLongColumn(Evaluator& ev, const Node& call, EV* range);  // the call's one argument is a range of a column, long enough to share
// PRODUCT(D$2:D2), STDEV, MEDIAN... of a long column, and how many numbers it has. false: read the cells
bool UpToRow(Evaluator& ev, const Node& call, SoFar what, double* v, uint32_t* count);
// the numbers of a long range in order; null: read the cells
struct Ordered {
  size_t size() const { return v ? v->size() : b - a; }
  double operator[](size_t i) const;             // the i-th smallest
  size_t Before(const std::function<bool(double)>& is_before) const;  // how many come before the first that isn't
  const std::vector<double>* v = nullptr;        // all of them, or a part of a column
  const NumberOrder* order = nullptr;
  size_t a = 0, b = 0;
};
bool InOrder(Evaluator& ev, const EV& range, Ordered* out);
// the numbers of a long part of a column without errors, in the order of its rows. false: read the cells
bool NumbersIn(Evaluator& ev, const EV& range, std::span<const double>* out, const ColumnNumbers** of = nullptr);

// the sum of numbers as SUM adds them: plain additions, and the last one is 0 when it cancels (CancelsToZero, with
// the sum before the last number as its left side). SUM(0.1,0.2,-0.3) is 0, not 5.55E-17, while SUM(0.1,0.2,-0.3,0)
// keeps the 5.55E-17 and SUM(1+2^-50,-1,1) is 1.0000000000000009 (Excel 16, measured: a check at every step gave 0
// and 1). AVERAGE, SUBTOTAL 1 / 9 and AGGREGATE 1 / 9 too.
inline double ExcelSum(const std::vector<double>& v) {
  double s = 0, before = 0;
  for (const double x : v) {
    before = s;
    s += x;
  }
  return CancelsToZero(before, s) ? 0 : s;
}

// criteria of the COUNTIF family
struct Criteria {
  int op = 0;  // 0 =, 1 <>, 2 <, 3 <=, 4 >, 5 >=
  Value target;
  bool wildcard = false;
  bool exact = false;  // a number isn't equal to a text that reads as it: a comparison in a formula, not a criterion
  // an operator with nothing after it: "" matches empty cells and empty texts, "=" truly empty cells only, "<>"
  // everything but truly empty cells (a ="" cell counts), "<" ">" "<=" ">=" nothing (Excel)
  bool blank = false;
  int blank_mode = 0;  // 0 "", 1 "=", 2 "<>", 3 a comparison
  std::string pattern;  // lowercase (wildcards)
  std::string low;      // a text target, lowercase
  bool Match(const Value& v) const;
};
Criteria ParseCriteria(const Value& c);
bool SameText(std::string_view a, std::string_view low);  // Lower(a) == low: how texts are equal ignoring case (Evaluator::Compare)

// a criterion's range and the values of the call as one column each, all as long, and every other formula asking the same:
// the rows that meet the criteria, found through the column's index (RangeCache). ranges[i] goes with criteria[i]; values:
// a range read at those rows (null: none). false: read the cells instead. fn(offset from the ranges' first row) stops
// the walk with false
// met: set in place of the calls when what they come to is known without walking the rows
struct Met {
  enum Want { kCount, kSum, kMost, kLeast } want = kCount;
  bool done = false;
  size_t rows = 0;
  double total = 0;    // of the values, as `want` says
  size_t numbers = 0;  // among them
  Value error;         // the first among them
  bool where = false;  // asked for: the first and the last of the rows, done and rows with them
  size_t first = 0, last = 0;
};
bool RowsMeeting(Evaluator& ev, const std::vector<EV>& ranges, const std::vector<Criteria>& criteria, const EV* values, const std::function<bool(uint32_t)>& fn,
                 Met* met);

// (A$2:A$900=A2)*(D$2:D$900>D2)*C$2:C$900, as SUMPRODUCT and MATCH(1,...,0) are given conditions: the comparisons as
// criteria, where both take the same cells (no blanks, texts and numbers side by side or errors where it would matter)
struct Conditions {
  std::vector<EV> ranges;
  std::vector<Criteria> criteria;
  EV values;  // a Range: the column multiplied by them
};
// product: what the expression comes to is a number (a comparison by itself is TRUE or FALSE)
bool ReadConditions(Evaluator& ev, const Node& n, bool product, Conditions* out);
bool AsCriteria(Evaluator& ev, Conditions* c);  // (free rows under the list are cut off)
// the first row that meets the conditions, or the last, from 0; -1: none does. false: read the cells
bool RowWhere(Evaluator& ev, const Node& conditions, bool product, bool last, uint64_t rows, int64_t* row);
// SUMPRODUCT((A$2:A$900=A2)*(D$2:D$900>D2))+1, a rank in its symbol: another question in each row, answered as COUNTIFS.
// false: read the cells
bool SumOfConditions(Evaluator& ev, const Node& call, EV* out);
// ROWS(UNIQUE(A$2:A2)): the different values of a long column so far. false: read the cells
bool DifferentSoFar(Evaluator& ev, const Node& unique, double* n);
// a few numbers (or an error, first) worked out from whole columns, which every formula with them shares: the line
// FORECAST and TREND take their points from. what: names the kind. null: work them out here
const Array* SharedFigures(Evaluator& ev, char what, const std::vector<EV>& columns, const std::function<std::vector<Value>()>& make);

// the arguments of SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS and MINIFS from `first` on
struct IfsArgs {
  std::vector<EV> ranges;
  std::vector<Criteria> criteria;
};
IfsArgs EvalIfs(Evaluator& ev, const Node& call, int first);
// the cells that meet every criterion
// past: the cells each range has past the rows its array keeps (whole columns cut to their data, all alike), when every
// criterion takes an empty cell: they are rows every criterion passes (COUNTIFS(A:A,"",B:B,"") counts them, Excel 16)
// shape: the criteria ranges' rows and columns, which every range of the call has (a column against a row of as many cells
// is #VALUE!, Excel 16, measured; feature walk f6-14)
bool IfsMask(Evaluator& ev, const IfsArgs& args, std::vector<char>* ok, Value* err, uint64_t* past = nullptr, std::pair<size_t, size_t>* shape = nullptr);
bool WildcardMatch(std::string_view pattern, std::string_view text);  // * ? ~, case-insensitive

// visit every cell of a range in order (blanks included), for functions that need aligned positions (SUMIF, COUNTIFS...)
// fn(i, value), i is the row-major index
void ForEachCellAll(Evaluator& ev, const EV& e, const std::function<void(size_t, const Value&)>& fn, size_t* count);

bool TypeEq(const Value& a, const Value& b);  // both numbers / text / logicals
std::string Lower(std::string_view s);
std::string Upper(std::string_view s);
std::string ProperCase(std::string_view s);  // PROPER beyond ASCII (functions.cpp)
size_t Utf16Length(std::string_view s);  // text functions count UTF-16 code units
std::string Utf16Substr(std::string_view s, size_t start, size_t len);  // start is 0-based

void RegisterMath(std::vector<FuncInfo>& t);
void RegisterStat(std::vector<FuncInfo>& t);
void RegisterLogic(std::vector<FuncInfo>& t);
void RegisterLookup(std::vector<FuncInfo>& t);
void RegisterText(std::vector<FuncInfo>& t);
void RegisterDate(std::vector<FuncInfo>& t);
void RegisterInfo(std::vector<FuncInfo>& t);
void RegisterYc(std::vector<FuncInfo>& t);
void RegisterFinancial(std::vector<FuncInfo>& t);
void RegisterDist(std::vector<FuncInfo>& t);
void RegisterArray(std::vector<FuncInfo>& t);
void RegisterLambda(std::vector<FuncInfo>& t);
void RegisterEngineering(std::vector<FuncInfo>& t);
void RegisterDatabase(std::vector<FuncInfo>& t);
void RegisterFinancial2(std::vector<FuncInfo>& t);
void RegisterMath2(std::vector<FuncInfo>& t);
void RegisterGroup(std::vector<FuncInfo>& t);
void RegisterText2(std::vector<FuncInfo>& t);
void RegisterOnline(std::vector<FuncInfo>& t);

// YEARFRAC by day-count basis 0-4 (fn_date.cpp); -1 for an invalid basis
double YearFraction(double start, double end, int basis);

// standard normal distribution (fn_stat.cpp)
double StdNormCdf(double z);
double StdNormPdf(double z);
double StdNormInv(double p);
// numeric pairs of the first two arguments (same-size ranges; pairs with a text, a logical or a blank are skipped);
// false = #N/A in *err for ranges of other sizes, or the first error either range holds (Excel 16: an error in the
// data is the result of CORREL, SLOPE, COVAR..., measured; feature walk f6-2)
bool CollectPairs(Evaluator& ev, const Node& call, std::vector<double>* xs, std::vector<double>* ys, Value* err);
// the first error value an array holds in reading order, nullptr for none: a statistic over data with an error in it is
// that error, where text, logicals and blanks are skipped (PERCENTILE, QUARTILE, F.TEST, T.TEST...; feature walk f6-2)
const Value* FirstErrorIn(const Array& a);

}  // namespace yc::formula::fn
