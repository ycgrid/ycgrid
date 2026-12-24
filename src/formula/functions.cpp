// SPDX-License-Identifier: Apache-2.0
#include "formula/functions.h"

#include "formula/collate.h"
#include "formula/fn_util.h"
#include "formula/numfmt.h"
#include "formula/range_cache.h"

#include <algorithm>
#include <cmath>
#include <memory>
#include <tuple>
#include <unordered_map>

namespace yc::formula {

namespace {

struct Registry {
  std::vector<FuncInfo> list;
  std::unordered_map<std::string, int32_t> by_name;
};

// which arguments are lifted over arrays (see FuncInfo::lift); functions not listed take ranges / arrays as they are
void ApplyLifting(std::vector<FuncInfo>& list) {
  constexpr uint32_t kAll = ~0u;
  auto bits = [](std::initializer_list<int> v) {
    uint32_t m = 0;
    for (int i : v) m |= 1u << i;
    return m;
  };
  constexpr uint32_t kEven2 = 0x55555554u;  // criteria of SUMIFS-like functions: arguments 2, 4, 6...
  constexpr uint32_t kOdd1 = 0xAAAAAAAAu;   // criteria of COUNTIFS: arguments 1, 3, 5...
  struct L {
    const char* names;  // space separated
    uint32_t mask;
    bool rest;
  };
  const L table[] = {
      // math & trig
      {"ABS SIGN INT TRUNC ROUND ROUNDUP ROUNDDOWN MROUND MOD QUOTIENT SQRT POWER EXP LN LOG LOG10 RANDBETWEEN CEILING FLOOR "
       "CEILING.MATH FLOOR.MATH EVEN ODD FACT COMBIN SIN COS TAN ASIN ACOS ATAN ATAN2 DEGREES RADIANS SINH COSH TANH ASINH ACOSH ATANH",
       kAll, false},
      // text
      {"LEN LEFT RIGHT MID FIND SEARCH SUBSTITUTE REPLACE UPPER LOWER PROPER TRIM CLEAN TEXT VALUE NUMBERVALUE CONCATENATE REPT EXACT "
       "CHAR CODE UNICHAR UNICODE FIXED DOLLAR LENB LEFTB RIGHTB MIDB FINDB SEARCHB REPLACEB ASC DBCS HYPERLINK",
       kAll, false},
      {"TEXTBEFORE TEXTAFTER", bits({0, 2, 3, 4, 5}), false},  // the delimiter may be a list of delimiters
      // date & time
      {"DATE TIME YEAR MONTH DAY HOUR MINUTE SECOND WEEKDAY WEEKNUM ISOWEEKNUM EDATE EOMONTH DATEVALUE TIMEVALUE DAYS DAYS360 DATEDIF YEARFRAC "
       "EPOCH_TO_DATE DATE_TO_EPOCH TS_PART TS_FROM_PARTS DECIMAL ISDECIMAL",
       kAll, false},
      {"NETWORKDAYS WORKDAY", bits({0, 1}), false},
      {"NETWORKDAYS.INTL WORKDAY.INTL", bits({0, 1, 2}), false},
      // information and logical
      {"ISNUMBER ISTEXT ISNONTEXT ISBLANK ISLOGICAL ISERROR ISERR ISNA ISEVEN ISODD ERROR.TYPE NOT ADDRESS", kAll, false},
      {"IF IFERROR IFNA CHOOSE", bits({0}), true},
      // SWITCH compares each value of an array of case values and spills (SWITCH("a",{"b","a"},1,0) is {0,1}, Excel 16,
      // measured; feature walk f6-11): the expression and the case values (arguments 0, 1, 3, 5...)
      {"SWITCH", 0xAAAAAAABu, true},
      {"IFS", 0x55555555u, true},
      // financial and distributions
      {"PV FV PMT NPER RATE IPMT PPMT", kAll, false},
      {"NORM.DIST NORMDIST NORM.S.DIST NORMSDIST NORM.INV NORMINV NORM.S.INV NORMSINV STANDARDIZE T.DIST T.DIST.2T T.DIST.RT TDIST T.INV "
       "T.INV.2T TINV CHISQ.DIST CHISQ.DIST.RT CHIDIST CHISQ.INV CHISQ.INV.RT CHIINV F.DIST F.DIST.RT FDIST F.INV F.INV.RT FINV GAMMA.DIST "
       "GAMMADIST GAMMA.INV GAMMAINV GAMMALN GAMMALN.PRECISE GAMMA BINOM.DIST BINOMDIST POISSON.DIST POISSON EXPON.DIST EXPONDIST "
       "WEIBULL.DIST WEIBULL LOGNORM.DIST LOGNORMDIST LOGNORM.INV LOGINV CONFIDENCE.NORM CONFIDENCE CONFIDENCE.T",
       kAll, false},
      // a single value next to ranges
      {"SUMIF COUNTIF AVERAGEIF LARGE SMALL PERCENTILE PERCENTILE.INC PERCENTILE.EXC QUARTILE QUARTILE.INC TRIMMEAN", bits({1}), false},
      {"PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC", bits({1, 2}), false},
      {"SUMIFS AVERAGEIFS MAXIFS MINIFS", kEven2, false},
      {"COUNTIFS", kOdd1, false},
      {"VLOOKUP HLOOKUP", bits({0, 2}), false},
      {"MATCH XMATCH XLOOKUP LOOKUP RANK RANK.EQ RANK.AVG FORECAST FORECAST.LINEAR", bits({0}), false},
      {"INDEX", bits({1, 2}), false},
      // engineering
      {"BIN2DEC BIN2HEX BIN2OCT DEC2BIN DEC2HEX DEC2OCT HEX2BIN HEX2DEC HEX2OCT OCT2BIN OCT2DEC OCT2HEX BITAND BITOR BITXOR BITLSHIFT "
       "BITRSHIFT DELTA GESTEP ERF ERF.PRECISE ERFC ERFC.PRECISE BESSELI BESSELJ BESSELK BESSELY CONVERT COMPLEX IMREAL IMAGINARY IMABS "
       "IMARGUMENT IMCONJUGATE IMSQRT IMEXP IMLN IMLOG10 IMLOG2 IMSIN IMCOS IMTAN IMSINH IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMPOWER "
       "IMDIV IMSUB",
       kAll, false},
      // financial (scalar arguments)
      {"COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD PRICE YIELD DURATION MDURATION ODDLPRICE ODDLYIELD ODDFPRICE ODDFYIELD "
       "ACCRINT ACCRINTM PRICEDISC YIELDDISC DISC INTRATE RECEIVED PRICEMAT YIELDMAT TBILLPRICE TBILLYIELD TBILLEQ SLN SYD DB DDB VDB "
       "AMORLINC AMORDEGRC EFFECT NOMINAL ISPMT PDURATION RRI CUMIPMT CUMPRINC DOLLARDE DOLLARFR",
       kAll, false},
      {"FVSCHEDULE", bits({0}), false},
      {"MIRR", bits({1, 2}), false},
      // math, statistics and text with scalar arguments
      {"ACOT ACOTH COT COTH CSC CSCH SEC SECH ROMAN ARABIC BASE CEILING.PRECISE ISO.CEILING FLOOR.PRECISE COMBINA FACTDOUBLE SQRTPI MUNIT "
       "BETA.DIST BETADIST BETA.INV BETAINV BINOM.DIST.RANGE BINOM.INV CRITBINOM FISHER FISHERINV GAUSS PHI HYPGEOM.DIST HYPGEOMDIST "
       "NEGBINOM.DIST NEGBINOMDIST PERMUT PERMUTATIONA BAHTTEXT VALUETOTEXT REGEXTEST REGEXEXTRACT REGEXREPLACE ENCODEURL FILTERXML "
       "WEBSERVICE IMAGE TRANSLATE DETECTLANGUAGE",
       kAll, false},
      {"SERIESSUM", bits({0, 1, 2}), false},
      {"QUARTILE.EXC", bits({1}), false},
      {"Z.TEST ZTEST", bits({1, 2}), false},
      {"T.TEST TTEST", bits({2, 3}), false},
      {"PROB", bits({2, 3}), false},
      {"FORECAST.ETS FORECAST.ETS.CONFINT", bits({0}), false},
  };
  std::unordered_map<std::string, size_t> idx;
  for (size_t i = 0; i < list.size(); ++i) idx.emplace(list[i].name, i);
  for (const L& l : table) {
    std::string_view s = l.names;
    while (!s.empty()) {
      const size_t sp = s.find(' ');
      const std::string name(s.substr(0, sp));
      s = sp == std::string_view::npos ? std::string_view() : s.substr(sp + 1);
      auto it = idx.find(name);
      if (it == idx.end()) continue;
      list[it->second].lift = l.mask;
      list[it->second].lift_rest = l.rest;
    }
  }
  // the Analysis ToolPak functions measured to refuse a range of several cells where a value goes (feature walk f6-6;
  // ISOWEEKNUM, GCD, DAYS, DATEDIF and EFFECT take ranges, measured too)
  for (const char* name : {"EDATE", "EOMONTH", "WORKDAY", "WORKDAY.INTL", "NETWORKDAYS", "NETWORKDAYS.INTL", "YEARFRAC", "WEEKNUM",
                           "MROUND", "QUOTIENT", "ISEVEN", "ISODD", "DEC2BIN", "CONVERT"}) {
    if (auto it = idx.find(name); it != idx.end()) list[it->second].range_value = true;
  }
}

const Registry& Reg() {
  static const Registry r = [] {
    Registry g;
    fn::RegisterMath(g.list);
    fn::RegisterStat(g.list);
    fn::RegisterLogic(g.list);
    fn::RegisterLookup(g.list);
    fn::RegisterText(g.list);
    fn::RegisterDate(g.list);
    fn::RegisterInfo(g.list);
    fn::RegisterYc(g.list);
    fn::RegisterFinancial(g.list);
    fn::RegisterDist(g.list);
    fn::RegisterArray(g.list);
    fn::RegisterLambda(g.list);
    fn::RegisterEngineering(g.list);
    fn::RegisterDatabase(g.list);
    fn::RegisterFinancial2(g.list);
    fn::RegisterMath2(g.list);
    fn::RegisterGroup(g.list);
    fn::RegisterText2(g.list);
    fn::RegisterOnline(g.list);
    ApplyLifting(g.list);
    for (size_t i = 0; i < g.list.size(); ++i) g.by_name.emplace(g.list[i].name, static_cast<int32_t>(i));
    // what each function does with an array of references (OFFSET(A1,{0,1},0)), as measured in Excel 16; the rest
    // (COUNT, MEDIAN, LARGE, CONCAT, + ...) see #VALUE! in every element
    auto mode = [&](std::string_view names, uint8_t m) {
      while (!names.empty()) {
        const size_t sp = names.find(' ');
        const auto it = g.by_name.find(std::string(names.substr(0, sp)));
        if (it != g.by_name.end()) g.list[static_cast<size_t>(it->second)].ref_mode = m;
        names = sp == std::string_view::npos ? std::string_view() : names.substr(sp + 1);
      }
    };
    mode("N T SUBTOTAL COUNTIF COUNTIFS SUMIF SUMIFS AVERAGEIF AVERAGEIFS MAXIFS MINIFS COUNTBLANK ROW COLUMN CELL AREAS", 1);
    mode("SUM AVERAGE MIN MAX PRODUCT SUMSQ STDEV STDEV.S STDEV.P STDEVP STDEVA STDEVPA VAR VAR.S VAR.P VARP VARA "
         "AVERAGEA MINA MAXA GEOMEAN AVEDEV DEVSQ NPV", 2);
    mode("SUMPRODUCT", 3);
    mode("AND OR XOR", 4);
    mode("SUMX2MY2 SUMX2PY2 SUMXMY2", 5);
    // the Analysis ToolPak's functions that read their numbers through ArgNumber: a logical there is #VALUE!
    // (each one measured in Excel 16; PDURATION, RRI, ISPMT, the BIT functions and Z.TEST take logicals, and the
    // date functions of the add-in check theirs in ArgDate)
    auto no_logical = [&](std::string_view names) {
      while (!names.empty()) {
        const size_t sp = names.find(' ');
        const auto it = g.by_name.find(std::string(names.substr(0, sp)));
        if (it != g.by_name.end()) g.list[static_cast<size_t>(it->second)].no_logical = true;
        names = sp == std::string_view::npos ? std::string_view() : names.substr(sp + 1);
      }
    };
    no_logical("QUOTIENT MROUND SQRTPI RANDBETWEEN FACTDOUBLE SERIESSUM "
               "BESSELJ BESSELY BESSELI BESSELK CONVERT DELTA ERF ERFC ERF.PRECISE ERFC.PRECISE GESTEP COMPLEX IMPOWER "
               "BIN2HEX BIN2OCT DEC2BIN DEC2HEX DEC2OCT HEX2BIN HEX2OCT OCT2BIN OCT2HEX "
               "EFFECT NOMINAL DOLLARDE DOLLARFR FVSCHEDULE CUMIPMT CUMPRINC XNPV XIRR PRICE YIELD ACCRINT ACCRINTM DISC "
               "DURATION MDURATION COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD TBILLPRICE TBILLYIELD TBILLEQ "
               "AMORLINC AMORDEGRC ODDLPRICE ODDLYIELD ODDFPRICE ODDFYIELD INTRATE RECEIVED PRICEDISC PRICEMAT "
               "YIELDDISC YIELDMAT");
    return g;
  }();
  return r;
}

}  // namespace

int32_t FindFunction(std::string_view upper_name) {
  const auto& r = Reg();
  auto it = r.by_name.find(std::string(upper_name));
  return it == r.by_name.end() ? -1 : it->second;
}

const FuncInfo& GetFunction(int32_t id) { return Reg().list[static_cast<size_t>(id)]; }
const std::vector<FuncInfo>& AllFunctions() { return Reg().list; }

std::vector<std::string> FunctionNames() {
  std::vector<std::string> out;
  for (const auto& f : Reg().list) out.emplace_back(f.name);
  std::sort(out.begin(), out.end());
  return out;
}

namespace fn {

std::string CaseMapUtf8(std::string_view s, bool upper);

// LOWER / UPPER and every comparison that ignores case: ASCII in place; other text by code point (accented Latin,
// Greek, Cyrillic, full-width letters), as Excel does: UPPER of a full-width a is a full-width A
std::string Lower(std::string_view s) {
  for (char c : s) {
    if (static_cast<unsigned char>(c) >= 0x80) return CaseMapUtf8(s, false);
  }
  std::string o(s);
  for (char& c : o) {
    if (c >= 'A' && c <= 'Z') c = static_cast<char>(c + 32);
  }
  return o;
}

std::string Upper(std::string_view s) {
  for (char c : s) {
    if (static_cast<unsigned char>(c) >= 0x80) return CaseMapUtf8(s, true);
  }
  std::string o(s);
  for (char& c : o) {
    if (c >= 'a' && c <= 'z') c = static_cast<char>(c - 32);
  }
  return o;
}

namespace {
// UTF-8 -> code points
std::vector<uint32_t> Decode(std::string_view s) {
  std::vector<uint32_t> out;
  for (size_t i = 0; i < s.size();) {
    const unsigned char c = static_cast<unsigned char>(s[i]);
    uint32_t cp;
    size_t n;
    if (c < 0x80) { cp = c; n = 1; }
    else if (c < 0xE0) { cp = c & 0x1F; n = 2; }
    else if (c < 0xF0) { cp = c & 0x0F; n = 3; }
    else { cp = c & 0x07; n = 4; }
    for (size_t k = 1; k < n && i + k < s.size(); ++k) cp = (cp << 6) | (static_cast<unsigned char>(s[i + k]) & 0x3F);
    out.push_back(cp);
    i += n;
  }
  return out;
}
void Encode(uint32_t cp, std::string& o) {
  if (cp < 0x80) o += static_cast<char>(cp);
  else if (cp < 0x800) { o += static_cast<char>(0xC0 | (cp >> 6)); o += static_cast<char>(0x80 | (cp & 0x3F)); }
  else if (cp < 0x10000) { o += static_cast<char>(0xE0 | (cp >> 12)); o += static_cast<char>(0x80 | ((cp >> 6) & 0x3F)); o += static_cast<char>(0x80 | (cp & 0x3F)); }
  else { o += static_cast<char>(0xF0 | (cp >> 18)); o += static_cast<char>(0x80 | ((cp >> 12) & 0x3F)); o += static_cast<char>(0x80 | ((cp >> 6) & 0x3F)); o += static_cast<char>(0x80 | (cp & 0x3F)); }
}
}  // namespace

namespace {
// one code point's other case (itself when it has none)
uint32_t CaseOf(uint32_t c, bool upper) {
  auto in = [&](uint32_t lo, uint32_t hi) { return c >= lo && c <= hi; };
  if (upper) {
    if (in('a', 'z') || (in(0xE0, 0xFE) && c != 0xF7) || (in(0x3B1, 0x3C9) && c != 0x3C2) || in(0x430, 0x44F) || in(0xFF41, 0xFF5A)) {
      return c - 32;
    }
    if (c == 0xFF) return 0x178;
    if (c == 0x3C2) return 0x3A3;  // final sigma
    if (in(0x450, 0x45F)) return c - 80;
    // Latin Extended-A: pairs, the upper case first (0x139-0x148 and 0x179-0x17E start one later)
    if ((in(0x101, 0x137) || in(0x14B, 0x177)) && (c & 1)) return c - 1;
    if ((in(0x13A, 0x148) || in(0x17A, 0x17E)) && !(c & 1)) return c - 1;
    return c;
  }
  if (in('A', 'Z') || (in(0xC0, 0xDE) && c != 0xD7) || (in(0x391, 0x3A9) && c != 0x3A2) || in(0x410, 0x42F) || in(0xFF21, 0xFF3A)) {
    return c + 32;
  }
  if (c == 0x178) return 0xFF;
  if (in(0x400, 0x40F)) return c + 80;
  if ((in(0x100, 0x136) || in(0x14A, 0x176)) && !(c & 1)) return c + 1;
  if ((in(0x139, 0x147) || in(0x179, 0x17D)) && (c & 1)) return c + 1;
  return c;
}
}  // namespace

std::string CaseMapUtf8(std::string_view s, bool upper) {
  std::string out;
  out.reserve(s.size());
  for (uint32_t cp : Decode(s)) Encode(CaseOf(cp, upper), out);
  return out;
}

// PROPER: a letter after a letter is lowered, any other is raised. Letters are the characters that have a case, so
// digits, a non-breaking or ideographic space and CJK characters start a word, as in Excel ("2nd" is "2Nd")
std::string ProperCase(std::string_view s) {
  std::string out;
  out.reserve(s.size());
  bool prev_letter = false;
  for (uint32_t cp : Decode(s)) {
    const uint32_t up = CaseOf(cp, true), lo = CaseOf(cp, false);
    const bool letter = up != cp || lo != cp || cp == 0xDF;  // sharp s has no upper case of its own
    Encode(letter ? (prev_letter ? lo : up) : cp, out);
    prev_letter = letter;
  }
  return out;
}

}  // namespace fn

std::string FoldCase(std::string_view s) { return fn::Lower(s); }

namespace fn {

size_t Utf16Length(std::string_view s) {
  size_t n = 0;
  for (uint32_t cp : Decode(s)) n += cp >= 0x10000 ? 2 : 1;
  return n;
}

std::string Utf16Substr(std::string_view s, size_t start, size_t len) {
  std::string out;
  size_t pos = 0;
  for (uint32_t cp : Decode(s)) {
    const size_t w = cp >= 0x10000 ? 2 : 1;
    if (pos >= start && pos < start + len) Encode(cp, out);
    pos += w;
    if (pos >= start + len) break;
  }
  return out;
}

bool CollectNumbers(Evaluator& ev, const Node& call, std::vector<double>* out, Value* err, int first_arg, int mode) {
  const bool a_variant = (mode & (kNumsA | kNumsAverageA)) != 0;
  for (size_t i = static_cast<size_t>(first_arg); i < call.kids.size(); ++i) {
    const EV e = ev.Eval(call.kids[i]);  // an argument left empty is a blank
    if (e.k == EV::K::Scalar) {
      const Value& v = e.s;
      if (v.IsError()) {
        *err = v;
        return false;
      }
      if (v.IsEmpty()) {
        if (!(mode & kNumsSkipBlankArgs)) out->push_back(0);  // BlankArgAsZero's rule
        continue;
      }
      double d;
      Err er = Err::None;
      if (!Evaluator::ToNumber(v, &d, &er)) {
        *err = Value::Error(er);
        return false;
      }
      out->push_back(d);
      continue;
    }
    bool ok = true;
    // the ...A functions read logicals and text in references only; AVERAGEA alone reads an array's text (NumsMode)
    const bool logicals = a_variant && e.k == EV::K::Range;
    const bool texts = a_variant && (e.k == EV::K::Range || (mode & kNumsAverageA));
    if (std::span<const double> v; !logicals && !texts && NumbersIn(ev, e, &v)) {
      out->insert(out->end(), v.begin(), v.end());
      continue;
    }
    ev.ForEachValue(e, [&](const Value& v) {
      if (v.IsError()) {
        *err = v;
        ok = false;
        return false;
      }
      if (v.IsPending()) {
        *err = v;
        ok = false;
        return false;
      }
      if (v.IsNumeric()) out->push_back(v.AsDouble());
      else if (logicals && v.IsBool()) out->push_back(v.boolean() ? 1 : 0);
      else if (texts && v.IsString()) out->push_back(0);
      return true;
    });
    if (!ok) return false;
  }
  return true;
}

bool CollectModeNumbers(Evaluator& ev, const Node& call, std::vector<double>* out, Value* err) {
  auto fail = [&](const Value& v) {
    *err = v;
    return false;
  };
  for (const Node& k : call.kids) {
    const EV e = ev.Eval(k);
    if (e.k == EV::K::Scalar) {
      if (e.s.IsError() || e.s.IsPending()) return fail(e.s);
      if (e.s.IsEmpty()) return fail(Value::Error(Err::Value));
      if (e.s.IsNumeric()) out->push_back(e.s.AsDouble());
      continue;
    }
    if (e.k == EV::K::Range && e.r.sheet2 < 0 && e.r.rect.IsCell() && ev.host().Cell(e.r.sheet, e.r.rect.r0, e.r.rect.c0).IsEmpty()) {
      return fail(Value::Error(Err::Value));
    }
    bool ok = true;
    ev.ForEachValue(e, [&](const Value& v) {
      if (v.IsError() || v.IsPending()) {
        *err = v;
        ok = false;
        return false;
      }
      if (v.IsNumeric()) out->push_back(v.AsDouble());
      return true;
    });
    if (!ok) return false;
  }
  return true;
}

bool OneLongColumn(Evaluator& ev, const Node& call, EV* range) {
  if (call.kids.size() != 1) return false;
  const Node& k = call.kids[0];  // (evaluated once more by the caller when there is nothing to share)
  const auto moved = [&] { return k.func_id >= 0 && (GetFunction(k.func_id).name == std::string_view("OFFSET") || GetFunction(k.func_id).name == std::string_view("INDIRECT")); };
  if (k.kind != NK::Ref && k.kind != NK::StructRef && !(k.kind == NK::Binary && k.op == ':') && !(k.kind == NK::Func && moved())) return false;
  *range = ev.Eval(k);
  return range->k == EV::K::Range && range->r.sheet2 < 0 && range->r.rect.Cols() == 1 && range->r.rect.Rows() >= RangeCache::kWorthIt;
}

bool UpToRow(Evaluator& ev, const Node& call, SoFar what, double* v, uint32_t* count) {
  RangeCache* shared = ev.host().Shared();
  EV e;
  if (!shared || !OneLongColumn(ev, call, &e)) return false;
  const ValuesSoFar* s = shared->UpTo(what, e.r.sheet, e.r.rect.c0, e.r.rect.r0, e.r.rect.r1);
  if (!s || s->error_row <= e.r.rect.r1) return false;  // (an error ends the reading where it is)
  ev.host().Note(e.r.sheet, e.r.rect);
  const size_t last = std::min<size_t>(e.r.rect.Rows(), s->v.size()) - 1;
  *v = s->v[last], *count = s->count[last];
  return true;
}

bool Running(Evaluator& ev, const Node& call, RunSoFar* run, bool extremes) {
  EV e;
  if (!OneLongColumn(ev, call, &e)) return false;
  RangeCache* shared = ev.host().Shared();
  if (!shared) {
    const RunSoFar* s = ev.host().RunDown(e.r.sheet, e.r.rect.c0, e.r.rect.r0, e.r.rect.r1);
    if (s) *run = *s;
    return s != nullptr;
  }
  const RunningSums* s = shared->Sums(e.r.sheet, e.r.rect.c0, e.r.rect.r0, e.r.rect.r1);
  if (!s) {  // a range that starts at another row in each formula (D2:D$900): the numbers are added again, not the cells read
    std::span<const double> v;
    const ColumnNumbers* of;
    if (!NumbersIn(ev, e, &v, &of) || of->decimals) return false;
    *run = {};
    if (extremes) {
      for (const double x : v) run->Add(x);
    } else {
      run->count = static_cast<uint32_t>(v.size());
      if (!of->total.empty()) {
        const size_t a = static_cast<size_t>(v.data() - of->v.data()), n = v.size();
        run->sum = of->total[a + n] - of->total[a], run->before = n ? run->sum - v.back() : 0;
      } else {
        for (const double x : v) run->before = run->sum, run->sum += x;
      }
    }
    return true;
  }
  if (s->error_row <= e.r.rect.r1) return false;  // (an error ends the reading where it is)
  ev.host().Note(e.r.sheet, e.r.rect);
  const size_t last = std::min<size_t>(e.r.rect.Rows(), s->sum.size()) - 1;
  *run = {s->sum[last], s->before[last], s->most[last], s->least[last], s->count[last]};
  return true;
}

double Ordered::operator[](size_t i) const { return v ? (*v)[i] : order->Kth(a, b, i); }

size_t Ordered::Before(const std::function<bool(double)>& is_before) const {
  const std::vector<double>& all = v ? *v : order->Different();
  const size_t n = static_cast<size_t>(std::partition_point(all.begin(), all.end(), is_before) - all.begin());
  return v ? n : order->Below(a, b, n);
}

bool NumbersIn(Evaluator& ev, const EV& range, std::span<const double>* out, const ColumnNumbers** of) {
  RangeCache* shared = ev.host().Shared();
  if (!shared || range.k != EV::K::Range || range.r.sheet2 >= 0 || range.r.rect.Cols() != 1 || range.r.rect.Rows() < RangeCache::kWorthIt) return false;
  const core::Rect& r = range.r.rect;
  const ColumnNumbers* c = shared->Numbers(range.r.sheet, r.c0, r.r0, r.r1);
  if (!c) return false;
  if (const auto e = std::lower_bound(c->errors.begin(), c->errors.end(), r.r0); e != c->errors.end() && *e <= r.r1) return false;
  ev.host().Note(range.r.sheet, r);
  const size_t end = c->above.size() - 1, a = c->above[std::min<size_t>(r.r0, end)], b = c->above[std::min<size_t>(size_t{r.r1} + 1, end)];
  *out = std::span(c->v).subspan(a, b - a);
  if (of) *of = c;
  return true;
}

bool InOrder(Evaluator& ev, const EV& range, Ordered* out) {
  RangeCache* shared = ev.host().Shared();
  if (!shared || range.k != EV::K::Range || range.r.sheet2 >= 0 || range.r.rect.Count() < RangeCache::kWorthIt) return false;
  const core::Rect& r = range.r.rect;
  if (r.Cols() == 1) {
    std::span<const double> v;
    const ColumnNumbers* of;
    if (!NumbersIn(ev, range, &v, &of)) return false;
    out->order = shared->Order(range.r.sheet, r.c0, r.r0, r.r1);
    out->a = static_cast<size_t>(v.data() - of->v.data()), out->b = out->a + v.size();
    return out->order != nullptr;
  }
  const SortedNumbers* s = shared->Sorted(range.r.sheet, r);
  if (!s) return false;
  ev.host().Note(range.r.sheet, r);
  out->v = &s->v;
  return true;
}

EV SumValues(Evaluator& ev, const Node& call) {
  if (RunSoFar run; Running(ev, call, &run)) return Num(CancelsToZero(run.before, run.sum) ? 0 : run.sum);
  double sum = 0, before = 0;  // before: the sum without the last number (ExcelSum's rule)
  core::Dec dsum{core::Int128(0), 0};
  bool any_dec = false, dec_ok = true;
  Value err;
  bool failed = false;
  auto add = [&](const Value& v) {
    // the sum in doubles holds every number, the Decimals too: it is the result when a number that isn't exact
    // joins them (SUM(DECIMAL("1.5"), 0.5) was 0.5, the Decimals left out)
    const double x = v.AsDouble();
    before = sum;
    sum += x;
    if (v.IsDecimal()) {
      any_dec = true;
      core::Dec d = core::DecFromValue(v);
      if (!core::DecAdd(dsum, d, &dsum)) dec_ok = false;
    } else {
      if (std::floor(x) == x && std::fabs(x) < 1e15) {
        core::Int128 m;
        if (core::Int128::FromDouble(x, &m)) {
          if (!core::DecAdd(dsum, core::Dec{m, 0}, &dsum)) dec_ok = false;
        }
      } else {
        dec_ok = false;
      }
    }
  };
  for (const Node& k : call.kids) {
    if (k.kind == NK::Missing) continue;
    const EV e = ev.Eval(k);
    if (e.k == EV::K::Scalar) {
      const Value& v = e.s;
      if (v.IsError() || v.IsPending()) return EV::S(v);
      if (v.IsEmpty()) continue;
      if (v.IsNumeric()) {
        add(v);
        continue;
      }
      double d;
      Err er = Err::None;
      if (!Evaluator::ToNumber(v, &d, &er)) return Er(er);
      add(Value::Number(d));
      continue;
    }
    ev.ForEachValue(e, [&](const Value& v) {
      if (v.IsError() || v.IsPending()) {
        err = v;
        failed = true;
        return false;
      }
      if (v.IsNumeric()) add(v);
      return true;
    });
    if (failed) return EV::S(err);
  }
  if (any_dec && dec_ok) return EV::S(core::DecToValue(dsum));
  return Num(CancelsToZero(before, sum) ? 0 : sum);
}

bool WildcardMatch(std::string_view p, std::string_view t) {
  // iterative wildcard matching (* ? ~ escape); the caller has lowercased already. ? is one character, not one
  // byte, and * gives back whole characters: COUNTIF(A:A,"?" & a Chinese character) finds a two-character text
  auto char_len = [&](size_t i) {
    const unsigned char c = static_cast<unsigned char>(t[i]);
    const size_t n = c < 0x80 ? 1 : (c >> 5) == 6 ? 2 : (c >> 4) == 14 ? 3 : (c >> 3) == 30 ? 4 : 1;
    return std::min(n, t.size() - i);
  };
  // the pattern's * and ? are wildcards even where the text holds the same character (a* matches the text a*c), and
  // a ~ ending the pattern is dropped (Excel: ab~ matches ab)
  size_t tildes = 0;
  for (size_t i = p.size(); i > 0 && p[i - 1] == '~'; --i) ++tildes;
  if (tildes % 2 == 1) p.remove_suffix(1);
  size_t pi = 0, ti = 0, star = std::string_view::npos, mark = 0;
  while (ti < t.size()) {
    if (pi < p.size() && p[pi] == '~' && pi + 1 < p.size()) {
      if (p[pi + 1] == t[ti]) {
        pi += 2;
        ++ti;
        continue;
      }
    } else if (pi < p.size() && p[pi] == '*') {
      star = pi++;
      mark = ti;
      continue;
    } else if (pi < p.size() && p[pi] == '?') {
      ++pi;
      ti += char_len(ti);
      continue;
    } else if (pi < p.size() && p[pi] == t[ti]) {
      ++pi;
      ++ti;
      continue;
    }
    if (star != std::string_view::npos) {
      pi = star + 1;
      mark += char_len(mark);
      ti = mark;
      continue;
    }
    return false;
  }
  while (pi < p.size() && p[pi] == '*') ++pi;
  return pi == p.size();
}

Criteria ParseCriteria(const Value& c) {
  Criteria cr;
  if (!c.IsString()) {
    cr.target = c.IsEmpty() ? Value::Number(0) : c;
    return cr;
  }
  std::string s(c.str());
  size_t k = 0;
  if (s.rfind("<>", 0) == 0) { cr.op = 1; k = 2; }
  else if (s.rfind("<=", 0) == 0) { cr.op = 3; k = 2; }
  else if (s.rfind(">=", 0) == 0) { cr.op = 5; k = 2; }
  else if (s.rfind("<", 0) == 0) { cr.op = 2; k = 1; }
  else if (s.rfind(">", 0) == 0) { cr.op = 4; k = 1; }
  else if (s.rfind("=", 0) == 0) { cr.op = 0; k = 1; }
  const std::string rest = s.substr(k);
  if (rest.empty()) {
    cr.blank = true;
    cr.blank_mode = k == 0 ? 0 : cr.op == 0 ? 1 : cr.op == 1 ? 2 : 3;
    return cr;
  }
  const InputParse p = ParseInput(rest);
  if ((p.value.IsNumeric() && !p.typed_only) || p.value.IsBool() || p.value.IsError()) {
    cr.target = p.value;
  } else {
    cr.target = Value::String(rest);
    cr.low = Lower(rest);
    // a pattern only with * or ?: without them a ~ is itself ("~~" matches ~~, not ~; Excel 16, measured)
    if ((cr.op == 0 || cr.op == 1) && rest.find_first_of("*?") != std::string::npos) {
      cr.wildcard = true;
      cr.pattern = Lower(rest);
    }
  }
  return cr;
}

bool SameText(std::string_view a, std::string_view low) {
  for (size_t i = 0; i < a.size(); ++i) {
    const unsigned char x = static_cast<unsigned char>(a[i]);
    if (x >= 0x80) return Lower(a) == low;
    if (i >= low.size() || (x >= 'A' && x <= 'Z' ? x + 32 : x) != static_cast<unsigned char>(low[i])) {
      return false;
    }
  }
  return a.size() == low.size();
}

namespace {

// how many of the numbers in order lie before those a criterion takes (<, <=: after the last of them)
template <class It, class Number>
size_t Cut(It first, It last, const Criteria& cr, Number number) {
  const double x = cr.target.AsDouble();
  return static_cast<size_t>(std::partition_point(first, last, [&](const auto& y) {
                               const int c = Compare15(number(y), x);
                               return c < 0 || (c == 0 && (cr.op == 3 || cr.op == 4));
                             }) - first);
}

bool BySize(const Criteria& cr) { return cr.op >= 2 && !cr.blank && !cr.wildcard && cr.target.IsNumeric(); }

// The rows that meet the criteria, off a list the formulas of a column share: the criteria that compare the range `by` by
// size (SIZE_MAX: none does) are looked up in it, the others make it. base: the criterion with the fewest rows, base_rows
// of them (SIZE_MAX: none, every row of `by`). false: walk the rows
bool MetTogether(Evaluator& ev, const std::vector<EV>& ranges, const std::vector<Criteria>& criteria, const EV* values, size_t by, size_t base, uint64_t base_rows,
                 const std::function<bool(uint32_t)>& fn, Met* met) {
  RangeCache* shared = ev.host().Shared();
  const uint64_t rows = ranges[0].r.rect.Rows();
  auto sized = [&](size_t i) {
    return by != SIZE_MAX && BySize(criteria[i]) && ranges[i].r.sheet == ranges[by].r.sheet && ranges[i].r.rect == ranges[by].r.rect;
  };
  std::string key;
  auto add = [&](const auto& x) { key.append(reinterpret_cast<const char*>(&x), sizeof(x)); };
  auto place = [&](const EV& e) { add(e.r.sheet), add(e.r.rect.c0), add(e.r.rect.r0); };
  add(static_cast<int>(met->want));
  if (values) place(*values);
  for (size_t i = 0; i < ranges.size(); ++i) {
    const Criteria& cr = criteria[i];
    if (i == by) key += 'b', place(ranges[i]);
    if (sized(i)) continue;
    key += 'c', place(ranges[i]);
    add(cr.op), add(cr.wildcard), add(cr.exact), add(cr.blank ? cr.blank_mode : -1);
    add(cr.target.type());
    if (cr.target.IsNumeric()) add(cr.target.AsDouble());
    else if (cr.target.IsBool()) add(cr.target.boolean());
    else if (cr.target.IsError()) add(cr.target.error());
    else if (cr.target.IsString()) add(cr.target.str().size()), key += cr.target.str();
  }
  const MetRows* list = shared->Met(key, std::min(base_rows, rows), base_rows, [&](EvalHost& host) {
    auto made = std::make_unique<MetRows>();
    MetRows& m = *made;
    uint64_t past = core::kMaxRows;  // the rows every range has below its first
    for (const EV& e : ranges) past = std::min<uint64_t>(past, core::kMaxRows - e.r.rect.r0);
    if (values) past = std::min<uint64_t>(past, core::kMaxRows - values->r.rect.r0);
    auto take = [&](uint32_t off) {
      for (size_t i = 0; i < ranges.size(); ++i) {
        if ((i != base || criteria[i].exact) && !sized(i) && !criteria[i].Match(host.Cell(ranges[i].r.sheet, ranges[i].r.rect.r0 + off, ranges[i].r.rect.c0))) return;
      }
      if (by != SIZE_MAX) {
        const Value& x = host.Cell(ranges[by].r.sheet, ranges[by].r.rect.r0 + off, ranges[by].r.rect.c0);
        if (!x.IsNumeric()) return;
        m.by.push_back(x.AsDouble());
      }
      m.rows.push_back(off);
    };
    if (base != SIZE_MAX) {
      const core::Rect& r = ranges[base].r.rect;
      const Criteria& cr = criteria[base];
      const ColumnKeys* keys = shared->Keys(ranges[base].r.sheet, r.c0, r.r0, r.r1);  // (made: base came from it)
      if (!keys) return std::unique_ptr<MetRows>();
      for (const uint32_t row : ColumnKeys::Within(cr.target.IsString() ? keys->Text(cr.low) : keys->Number(cr.target.AsDouble()), r.r0, UINT32_MAX)) {
        if (row - r.r0 < past) take(row - r.r0);
      }
    } else {
      const core::Rect& r = ranges[by].r.rect;
      host.ForEachCell(ranges[by].r.sheet, core::Rect{r.r0, r.c0, r.r0 + static_cast<uint32_t>(past) - 1, r.c0}, [&](uint32_t row, uint32_t, const Value&) {
        take(row - r.r0);
        return true;
      });
    }
    if (!m.rows.empty()) m.last = m.rows.back();
    if (by != SIZE_MAX) {
      m.order = std::is_sorted(m.by.begin(), m.by.end()) ? 1 : std::is_sorted(m.by.rbegin(), m.by.rend()) ? -1 : 2;
      if (m.order == 2) {
        std::vector<std::pair<double, uint32_t>> v(m.by.size());
        for (size_t i = 0; i < v.size(); ++i) v[i] = {m.by[i], m.rows[i]};
        std::sort(v.begin(), v.end());
        for (size_t i = 0; i < v.size(); ++i) std::tie(m.by[i], m.rows[i]) = v[i];
      }
    }
    if (!values) return made;
    double t = 0;
    uint32_t n = 0;
    m.total.reserve(m.rows.size()), m.numbers.reserve(m.rows.size());
    for (const uint32_t off : m.rows) {
      const Value& v = host.Cell(values->r.sheet, values->r.rect.r0 + off, values->r.rect.c0);
      if (v.IsError() || v.IsPending()) {
        m.error = v;
        m.error_at = m.total.size();
        break;
      }
      if (v.IsNumeric()) {
        const double x = v.AsDouble();
        t = met->want == Met::kSum ? t + x : n == 0 ? x : met->want == Met::kMost ? std::max(t, x) : std::min(t, x);
        m.whole = m.whole && std::floor(x) == x && std::fabs(t) < 9e15 && std::fabs(x) < 9e15;
        ++n;
      }
      m.total.push_back(t), m.numbers.push_back(n);
    }
    return made;
  });
  if (!list) return false;
  size_t a = 0, b = list->rows.size();
  if (list->order != 2) {
    b = static_cast<size_t>(std::lower_bound(list->rows.begin(), list->rows.end(), rows, [](uint32_t off, uint64_t n) { return off < n; }) - list->rows.begin());
  } else if (list->last >= rows || (values && !(met->want == Met::kSum && list->whole && list->error_at == SIZE_MAX))) {
    return false;  // (rows under the range are in it, or the values add up in another order)
  }
  for (size_t i = 0; i < criteria.size(); ++i) {
    if (!sized(i)) continue;
    const Criteria& cr = criteria[i];
    const bool below = cr.op <= 3;
    if (list->order == -1) {
      const size_t from = list->rows.size() - Cut(list->by.rbegin(), list->by.rend(), cr, [](double y) { return y; });
      if (below) a = std::max(a, from);
      else b = std::min(b, from);
    } else {
      const size_t cut = Cut(list->by.begin(), list->by.end(), cr, [](double y) { return y; });
      if (below) b = std::min(b, cut);
      else a = std::max(a, cut);
    }
  }
  b = std::max(a, b);
  met->rows = b - a;
  if (met->where && a < b) {
    const auto [first, last] = std::minmax_element(list->rows.begin() + static_cast<std::ptrdiff_t>(a), list->rows.begin() + static_cast<std::ptrdiff_t>(b));
    met->first = list->order == 2 ? *first : list->rows[a], met->last = list->order == 2 ? *last : list->rows[b - 1];
  }
  if (!values || a == b) {
    met->done = true;
    return true;
  }
  if (list->error_at < b && list->error_at >= a) {
    met->error = list->error;
    met->done = true;
    return true;
  }
  if (list->error_at >= b && (a == 0 || (met->want == Met::kSum && list->whole))) {
    met->total = list->total[b - 1] - (a ? list->total[a - 1] : 0);
    met->numbers = list->numbers[b - 1] - (a ? list->numbers[a - 1] : 0);
    met->done = true;
    return true;
  }
  for (size_t i = a; i < b && fn(list->rows[i]); ++i) {
  }
  return true;
}

}  // namespace

bool RowsMeeting(Evaluator& ev, const std::vector<EV>& ranges, const std::vector<Criteria>& criteria, const EV* values, const std::function<bool(uint32_t)>& fn,
                 Met* met) {
  RangeCache* shared = ev.host().Shared();
  if (!shared || ranges.empty()) return false;
  const uint64_t rows = ranges[0].k == EV::K::Range ? ranges[0].r.rect.Rows() : 0;
  if (rows < RangeCache::kWorthIt) return false;
  auto column = [&](const EV& e) { return e.k == EV::K::Range && e.r.sheet2 < 0 && e.r.rect.Cols() == 1 && e.r.rect.Rows() == rows; };
  if (values && !column(*values)) return false;
  for (const EV& e : ranges) {
    if (!column(e)) return false;
  }
  if (values && shared->Waits(ev.host(), values->r.sheet, values->r.rect)) return true;
  for (const EV& e : ranges) {
    if (shared->Waits(ev.host(), e.r.sheet, e.r.rect)) return true;
  }
  size_t best = SIZE_MAX;
  std::span<const uint32_t> least;
  for (size_t i = 0; i < ranges.size(); ++i) {
    const Criteria& cr = criteria[i];
    if (cr.op != 0 || cr.wildcard || cr.blank || !(cr.target.IsNumeric() || cr.target.IsString())) continue;
    const core::Rect& r = ranges[i].r.rect;
    const ColumnKeys* keys = shared->Keys(ranges[i].r.sheet, r.c0, r.r0, r.r1);
    if (!keys) return false;
    const auto at = ColumnKeys::Within(cr.target.IsString() ? keys->Text(cr.low) : keys->Number(cr.target.AsDouble()), r.r0, r.r1);
    if (best == SIZE_MAX || at.size() < least.size()) best = i, least = at;
  }
  // numbers between two others (a window of time or price): the column's numbers in order, from the first that meets every
  // criterion on it to the last
  std::vector<uint32_t> between;
  size_t fewest = best == SIZE_MAX ? SIZE_MAX : least.size(), within = SIZE_MAX, on_it = 0;
  const NumbersByRow* numbers = nullptr;
  size_t from = 0, to = 0;
  for (size_t i = 0; i < ranges.size() && fewest > RangeCache::kFewRows; ++i) {
    if (!BySize(criteria[i])) continue;
    const core::Rect& r = ranges[i].r.rect;
    const NumbersByRow* s = shared->ByRow(ranges[i].r.sheet, r.c0, r.r0, r.r1);
    if (!s) {
      if (best == SIZE_MAX) return false;
      continue;
    }
    size_t a = 0, b = s->v.size(), used = 0;
    for (size_t j = 0; j < ranges.size(); ++j) {
      const Criteria& cr = criteria[j];
      if (!BySize(cr) || ranges[j].r.sheet != ranges[i].r.sheet || !(ranges[j].r.rect == r)) continue;
      const size_t cut = Cut(s->v.begin(), s->v.end(), cr, [](const auto& y) { return y.first; });
      if (cr.op <= 3) b = std::min(b, cut);
      else a = std::max(a, cut);
      ++used;
    }
    b = std::max(a, b);
    if (b - a < fewest) fewest = b - a, within = i, numbers = s, from = a, to = b, on_it = used;
  }
  if (best == SIZE_MAX && within == SIZE_MAX) return false;
  for (const EV& e : ranges) {
    if (!shared->Settled(e.r.sheet, e.r.rect.c0, e.r.rect.r0, e.r.rect.r1)) return false;
  }
  if (values && !shared->Settled(values->r.sheet, values->r.rect.c0, values->r.rect.r0, values->r.rect.r1)) return false;
  for (const EV& e : ranges) ev.host().Note(e.r.sheet, e.r.rect);
  if (values) ev.host().Note(values->r.sheet, values->r.rect);
  if (fewest > RangeCache::kFewRows && !(best != SIZE_MAX && !values && ranges.size() == 1 && !criteria[best].exact)) {
    const uint64_t of = best == SIZE_MAX ? numbers->v.size() : least.size();
    // two columns compared by size (up to this date, over 100): the one whose criterion stays the same makes the list
    bool any = false;
    for (size_t i = 0; i < ranges.size(); ++i) {
      if (!BySize(criteria[i])) continue;
      any = true;
      if (MetTogether(ev, ranges, criteria, values, i, best, of, fn, met)) return true;
    }
    if (!any && MetTogether(ev, ranges, criteria, values, SIZE_MAX, best, of, fn, met)) return true;
  }
  if (within != SIZE_MAX) {
    const core::Rect& r = ranges[within].r.rect;
    if (!values && !met->where && on_it == ranges.size() && r.r0 <= numbers->first && r.r1 >= numbers->last) {
      met->rows = to - from, met->done = true;
      return true;
    }
    between.reserve(to - from);
    for (size_t k = from; k < to; ++k) {
      if (const uint32_t row = numbers->v[k].second; row >= r.r0 && row <= r.r1) between.push_back(row);
    }
    if (!std::is_sorted(between.begin(), between.end())) std::sort(between.begin(), between.end());  // (a sum adds from the top)
    best = within, least = between;
  }
  if (!values && best != SIZE_MAX && within == SIZE_MAX && ranges.size() == 1 && !criteria[best].exact) {
    met->rows = least.size(), met->done = true;
    if (!least.empty()) met->first = least.front() - ranges[best].r.rect.r0, met->last = least.back() - ranges[best].r.rect.r0;
    return true;
  }
  for (const uint32_t row : least) {
    const uint32_t off = row - ranges[best].r.rect.r0;
    bool ok = true;
    for (size_t i = 0; i < ranges.size() && ok; ++i) {
      if (i != best || criteria[i].exact) ok = criteria[i].Match(ev.host().Cell(ranges[i].r.sheet, ranges[i].r.rect.r0 + off, ranges[i].r.rect.c0));
    }
    if (ok && !fn(off)) break;
  }
  return true;
}

namespace {

const Node& Unparen(const Node& n) { return n.kind == NK::Paren && !n.kids.empty() ? Unparen(n.kids[0]) : n; }

bool IsColumn(const EV& e) { return e.k == EV::K::Range && e.r.sheet2 < 0 && e.r.rect.Cols() == 1 && e.r.rect.Rows() >= RangeCache::kWorthIt; }

bool OneValue(Evaluator& ev, const Node& n) {
  switch (n.kind) {
    case NK::Num:
    case NK::Str: return true;
    case NK::Ref:
    case NK::StructRef:
    case NK::Name: {
      const EV e = ev.Eval(n);
      return e.k == EV::K::Scalar || (e.k == EV::K::Range && e.r.sheet2 < 0 && e.r.rect.IsCell());
    }
    case NK::Binary:
      if (n.op == ':' || n.op == ',' || n.op == ' ') return false;
      break;
    case NK::Unary:
    case NK::Paren:
    case NK::Percent: break;
    case NK::Func:
      if (n.kids.empty()) return false;
      break;
    default: return false;
  }
  return std::all_of(n.kids.begin(), n.kids.end(), [&](const Node& k) { return OneValue(ev, k); });
}

bool IsReference(const Node& n) { return n.kind == NK::Ref || n.kind == NK::StructRef || n.kind == NK::Name; }

}  // namespace

bool ReadConditions(Evaluator& ev, const Node& n, bool product, Conditions* out) {
  const Node& u = Unparen(n);
  if (IsReference(u)) {
    if (out->values.k == EV::K::Range) return false;
    out->values = ev.Eval(u);
    return IsColumn(out->values);
  }
  if (u.kind == NK::Unary && u.op == '-') {
    const Node& v = Unparen(u.kids[0]);
    return v.kind == NK::Unary && v.op == '-' && ReadConditions(ev, v.kids[0], true, out);
  }
  if (u.kind != NK::Binary) return false;
  if (u.op == '*') return ReadConditions(ev, u.kids[0], true, out) && ReadConditions(ev, u.kids[1], true, out);
  static constexpr std::string_view kOps = "=N<L>G", kTurned = "=N>G<L";  // (as Criteria::op; A2>D$2:D$900 the other way round)
  size_t op = kOps.find(u.op);
  if (op == std::string_view::npos || !product) return false;
  const Node *column = &Unparen(u.kids[0]), *value = &Unparen(u.kids[1]);
  EV range = IsReference(*column) ? ev.Eval(*column) : EV{};
  if (!IsColumn(range)) {
    std::swap(column, value), op = kTurned.find(u.op);
    range = IsReference(*column) ? ev.Eval(*column) : EV{};
  }
  if (!IsColumn(range) || !OneValue(ev, *value)) return false;
  Criteria cr;
  cr.op = static_cast<int>(op);
  cr.target = ev.ToScalar(ev.Eval(*value));
  if (cr.target.IsString()) cr.low = Lower(cr.target.str());
  out->ranges.push_back(std::move(range)), out->criteria.push_back(std::move(cr));
  return true;
}

bool AsCriteria(Evaluator& ev, Conditions* conditions) {
  Conditions& c = *conditions;
  RangeCache* shared = ev.host().Shared();
  if (!shared || c.ranges.empty()) return false;
  const uint64_t rows = c.ranges[0].r.rect.Rows();
  if (std::any_of(c.ranges.begin(), c.ranges.end(), [&](const EV& e) { return e.r.rect.Rows() != rows; })) return false;
  const bool values = c.values.k == EV::K::Range;
  if (values && c.values.r.rect.Rows() != rows) return false;
  auto filled = [&](const EV& e) {
    const core::Rect& r = e.r.rect;
    const FilledRows* f = shared->Filled(e.r.sheet, r.c0, r.r0, r.r1);
    return f ? ColumnKeys::Within(f->filled, r.r0, r.r1) : std::span<const uint32_t>{};
  };
  // the rows kept free under the list: a condition that no blank meets ends the ranges where its column does
  for (size_t i = 0; i < c.ranges.size(); ++i) {
    const Criteria& cr = c.criteria[i];
    if (cr.op != 0 || !(cr.target.IsString() ? !cr.target.str().empty() : cr.target.IsNumeric() && cr.target.AsDouble() != 0)) continue;
    const auto cells = filled(c.ranges[i]);
    if (cells.empty()) return false;
    const uint32_t left = c.ranges[i].r.rect.r1 - cells.back();
    for (EV& e : c.ranges) ev.host().Note(e.r.sheet, e.r.rect), e.r.rect.r1 -= left;
    if (values) ev.host().Note(c.values.r.sheet, c.values.r.rect), c.values.r.rect.r1 -= left;
    break;
  }
  auto usable = [&](const EV& e, bool numbers_only) {  // no errors and no Decimals; numbers_only: numbers and blanks
    std::span<const double> v;
    const ColumnNumbers* of;
    return NumbersIn(ev, e, &v, &of) && !of->decimals && (!numbers_only || v.size() == e.r.rect.Rows() || v.size() == filled(e).size());
  };
  for (size_t i = 0; i < c.ranges.size(); ++i) {
    const Value& x = c.criteria[i].target;
    const int op = c.criteria[i].op;
    const core::Rect& r = c.ranges[i].r.rect;
    if (x.IsString()) {
      if (op > 1 || x.str().empty() || !usable(c.ranges[i], false)) return false;  // (a blank is an empty text)
      continue;
    }
    if (!x.IsNumeric() || x.IsDecimal()) return false;
    const double n = x.AsDouble();
    if (op <= 1 && n != 0) {  // (a code among names: 2330 beside AAPL)
      const ColumnKeys* keys = shared->Keys(c.ranges[i].r.sheet, r.c0, r.r0, r.r1);
      if (!keys || !usable(c.ranges[i], false)) return false;
      c.criteria[i].exact = keys->TextsAsNumbers();
      continue;
    }
    // a blank is 0 to a comparison, and nothing to a criterion
    const bool blank_meets = op == 0 || op == 1 ? true : op == 2 ? 0 < n : op == 3 ? 0 <= n : op == 4 ? 0 > n : 0 >= n;
    if (!usable(c.ranges[i], true) || (blank_meets && filled(c.ranges[i]).size() != r.Rows())) return false;
  }
  return !values || usable(c.values, true);
}

bool RowWhere(Evaluator& ev, const Node& conditions, bool product, bool last, uint64_t rows, int64_t* row) {
  const Node& u = Unparen(conditions);
  if (!ev.host().Shared() || u.kind != NK::Binary || (!product && u.op != '*')) return false;
  Conditions c;
  if (!ReadConditions(ev, u, product, &c) || c.values.k == EV::K::Range || c.ranges.empty() || (rows && c.ranges[0].r.rect.Rows() != rows) || !AsCriteria(ev, &c)) return false;
  Met met;
  met.where = true;
  *row = -1;
  if (!RowsMeeting(ev, c.ranges, c.criteria, nullptr, [&](uint32_t i) { return *row = i, last; }, &met)) return false;
  if (met.done) *row = met.rows ? static_cast<int64_t>(last ? met.last : met.first) : -1;
  return true;
}

bool SumOfConditions(Evaluator& ev, const Node& call, EV* out) {
  Conditions c;
  if (!std::all_of(call.kids.begin(), call.kids.end(), [&](const Node& k) { return ReadConditions(ev, k, false, &c); }) || !AsCriteria(ev, &c)) return false;
  const EV* values = c.values.k == EV::K::Range ? &c.values : nullptr;
  Met met{values ? Met::kSum : Met::kCount};
  double s = 0;
  auto add = [&](uint32_t i) { return s += values ? ev.host().Cell(values->r.sheet, values->r.rect.r0 + i, values->r.rect.c0).AsDouble() : 1, true; };
  if (!RowsMeeting(ev, c.ranges, c.criteria, values, add, &met)) return false;
  *out = Num(!met.done ? s : values ? met.total : static_cast<double>(met.rows));
  return true;
}

const Array* SharedFigures(Evaluator& ev, char what, const std::vector<EV>& columns, const std::function<std::vector<Value>()>& make) {
  RangeCache* shared = ev.host().Shared();
  if (!shared || !ev.host().Clean()) return nullptr;
  std::string key(1, what);
  uint64_t cells = 0;
  for (const EV& e : columns) {
    if (!IsColumn(e) || !shared->Settled(e.r.sheet, e.r.rect.c0, e.r.rect.r0, e.r.rect.r1)) return nullptr;
    const uint32_t at[4] = {static_cast<uint32_t>(e.r.sheet), e.r.rect.c0, e.r.rect.r0, e.r.rect.r1};
    key.append(reinterpret_cast<const char*>(at), sizeof(at));
    cells += e.r.rect.Rows();
  }
  const EV* kept = shared->KeptArray(key, cells, [&] {
    auto a = std::make_shared<Array>();
    a->v = make();
    a->rows = static_cast<uint32_t>(a->v.size()), a->cols = 1;
    return EV::A(std::move(a));
  });
  if (!kept) return nullptr;
  for (const EV& e : columns) ev.host().Note(e.r.sheet, e.r.rect);
  return kept->a.get();
}

IfsArgs EvalIfs(Evaluator& ev, const Node& call, int first) {
  IfsArgs a;
  for (int i = first; i + 1 < Argc(call); i += 2) {
    a.ranges.push_back(ev.Eval(call.kids[static_cast<size_t>(i)]));
    a.criteria.push_back(ParseCriteria(ev.Scalar(call.kids[static_cast<size_t>(i + 1)])));
  }
  return a;
}

bool IfsMask(Evaluator& ev, const IfsArgs& args, std::vector<char>* ok, Value* err, uint64_t* past, std::pair<size_t, size_t>* shape) {
  size_t n = 0;
  std::pair<size_t, size_t> dims{0, 0};
  uint64_t cut = UINT64_MAX;
  bool blanks = true;
  for (size_t i = 0; i < args.ranges.size(); ++i) {
    const EV& e = args.ranges[i];
    if (e.k == EV::K::Scalar && e.s.IsError()) {  // (INDIRECT finding no cells: its #REF!, finder f32-10)
      *err = e.s;
      return false;
    }
    auto a = ev.ToArray(e);
    if (!a) {
      *err = Value::Error(Err::Num);
      return false;
    }
    const Criteria& cr = args.criteria[i];
    const uint64_t left = e.k == EV::K::Range && e.r.sheet2 < 0 ? ev.ClampRect(e.r.sheet, e.r.rect).Count() - a->v.size() : 0;
    cut = cut == UINT64_MAX || cut == left ? left : 0;
    blanks = blanks && cr.Match(Value());
    if (past) *past = blanks && cut != UINT64_MAX ? cut : 0;
    if (i == 0) {
      ok->assign(a->v.size(), 1);
      n = a->v.size();
      dims = {a->rows, a->cols};
    } else if (a->v.size() != n || std::pair<size_t, size_t>{a->rows, a->cols} != dims) {
      *err = Value::Error(Err::Value);
      return false;
    }
    for (size_t k = 0; k < n; ++k) {
      if ((*ok)[k] && !cr.Match(a->v[k])) (*ok)[k] = 0;
    }
  }
  if (shape) *shape = dims;
  return true;
}

bool Criteria::Match(const Value& v) const {
  if (blank) {
    switch (blank_mode) {
      case 0: return v.IsEmpty() || (v.IsString() && v.str().empty());
      case 1: return v.IsEmpty();
      case 2: return !v.IsEmpty();
      default: return false;
    }
  }
  if (wildcard) {
    const bool m = v.IsString() && WildcardMatch(pattern, Lower(v.str()));
    return op == 1 ? !m : m;
  }
  // types must match (numbers and text are not compared by size); except <>
  const bool num_target = target.IsNumeric();
  if (num_target) {
    double x;
    if (v.IsNumeric()) x = v.AsDouble();
    else if (v.IsString()) {
      if (exact) return op == 1;
      const InputParse p = ParseInput(v.str());
      if (!p.value.IsNumeric() || p.typed_only || op != 0) return op == 1;
      x = p.value.AsDouble();
    } else {
      return op == 1;
    }
    // compared at 15 digits, as Excel's criteria do: COUNTIF(A1, 0.3) counts =0.1*3 (0.30000000000000004), and
    // ">0.3" doesn't (the lookup functions compare exactly instead)
    const int c = Compare15(x, target.AsDouble());
    switch (op) {
      case 0: return c == 0;
      case 1: return c != 0;
      case 2: return c < 0;
      case 3: return c <= 0;
      case 4: return c > 0;
      default: return c >= 0;
    }
  }
  // TRUE and FALSE among themselves (FALSE < TRUE), and errors by their number (#NULL! first, #N/A after #NUM!):
  // COUNTIF(r, "<=TRUE") counts both, "<=#N/A" #DIV/0! too (Excel 16, measured)
  auto by_order = [this](int c) {
    switch (op) {
      case 0: return c == 0;
      case 1: return c != 0;
      case 2: return c < 0;
      case 3: return c <= 0;
      case 4: return c > 0;
      default: return c >= 0;
    }
  };
  if (target.IsBool()) {
    if (!v.IsBool()) return op == 1;
    return by_order(static_cast<int>(v.boolean()) - static_cast<int>(target.boolean()));
  }
  if (target.IsError()) {
    if (!v.IsError()) return op == 1;
    return by_order(static_cast<int>(v.error()) - static_cast<int>(target.error()));
  }
  // text
  if (!v.IsString()) return op == 1;
  if (op <= 1) return SameText(v.str(), low) == (op == 0);
  const std::string a = Lower(v.str());
  const std::string& b = low;
  const int c = CollateLowered(a, b);  // Excel's text order: COUNTIF(r, ">BRK-B") skips BRKB
  switch (op) {
    case 0: return c == 0;
    case 1: return c != 0;
    case 2: return c < 0;
    case 3: return c <= 0;
    case 4: return c > 0;
    default: return c >= 0;
  }
}

void ForEachCellAll(Evaluator& ev, const EV& e, const std::function<void(size_t, const Value&)>& fn, size_t* count) {
  auto a = ev.ToArray(e);
  if (!a) {
    *count = 0;
    return;
  }
  *count = a->v.size();
  for (size_t i = 0; i < a->v.size(); ++i) fn(i, a->v[i]);
}

}  // namespace fn
}  // namespace yc::formula
