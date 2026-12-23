// SPDX-License-Identifier: Apache-2.0
#include "engine/result_format.h"

#include "formula/numfmt.h"
#include "formula/parser.h"

#include <algorithm>
#include <cmath>
#include <set>

namespace yc::engine {

using formula::NK;
using formula::Node;

std::string DateFormatCode(bool with_time) {
  static const std::string date = formula::ParseInput("2024/1/5").format;
  const std::string d = date.empty() ? std::string("yyyy/m/d") : date;
  return with_time ? d + " h:mm" : d;
}

namespace {

// functions that pass on the format of their first formatted argument, wherever they stand
bool PassesFormat(const std::string& f) {
  static const std::set<std::string> k = {"SUM", "AVERAGE", "MIN", "MAX", "MEDIAN", "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC", "MOD"};
  return k.count(f) > 0;
}

// the format a function gives of its own: dates and times, payments and depreciation, rates
std::string OwnFormat(const std::string& f) {
  static const std::set<std::string> kMoney = {"PMT", "PV", "FV", "NPV", "IPMT", "PPMT", "SLN", "DDB", "SYD", "DB"};
  if (kMoney.count(f)) return "$#,##0.00_);[Red]($#,##0.00)";
  if (f == "RATE" || f == "IRR" || f == "MIRR") return "0%";
  if (f == "DATE" || f == "TODAY") return DateFormatCode(false);
  if (f == "NOW") return DateFormatCode(true);
  if (f == "TIME") return "h:mm AM/PM";
  return "";
}

// the first cell a reference names
std::string CellFormat(const Node& n, core::CellPos at, const FormatSources& src) {
  std::string code;
  if (n.kind == NK::Ref) {
    formula::ResolvedRef ref;
    if (n.ref.bad || n.ref.sheet2 >= 0 || !formula::ResolveRef(n.ref, at, &ref)) return "";
    code = src.format_at(ref.sheet, ref.rect.r0, ref.rect.c0);
  } else if (n.kind == NK::StructRef) {
    // a table reference passes its first cell's format on, as a cell reference does (Excel 16, measured by keys
    // 2026-12-15, key_diff seed 11701: =Table1[[#Headers],[12.50%]] pointed at in A2 shows 0.00% as the header)
    int32_t sh = -1;
    uint32_t r = 0, c = 0;
    if (src.struct_at && src.struct_at(n, &sh, &r, &c)) code = src.format_at(sh, r, c);
  }
  return code == "General" ? std::string() : code;
}

// ---- Written by code (Range.Formula) ----
// A reference passes its cell's format on (a range its first cell's), and so do + and -, unary signs and PassesFormat's
// functions' first formatted argument; constants and General cells pass nothing on; anything else (* / ^ & %, the
// other functions) gives General, and so do two dates added or subtracted (=A2-A1 counts days). (Excel 16, measured)
struct ResultFormat {
  enum Kind : uint8_t { None, General, Code } kind = None;
  std::string code;
};

ResultFormat CombineFormats(ResultFormat a, ResultFormat b) {
  if (a.kind == ResultFormat::General || b.kind == ResultFormat::General) return {ResultFormat::General, {}};
  if (a.kind == ResultFormat::None) return b;
  if (b.kind == ResultFormat::None) return a;
  if (formula::FormatShowsDate(a.code) && formula::FormatShowsDate(b.code)) return {ResultFormat::General, {}};
  return a;
}

ResultFormat WrittenFormat(const Node& n, core::CellPos at, const FormatSources& src) {
  switch (n.kind) {
    case NK::Num:
    case NK::Str:
    case NK::Bool:
    case NK::Err:
    case NK::Missing:
    case NK::Name:
      return {};
    case NK::Ref:
    case NK::StructRef: {
      std::string code = CellFormat(n, at, src);
      if (code.empty()) return {};
      return {ResultFormat::Code, std::move(code)};
    }
    case NK::Unary:
      if (n.op == '@') return {ResultFormat::General, {}};  // (=@A1:A4 over $5: General, measured 2026-12-22)
      return n.kids.empty() ? ResultFormat{} : WrittenFormat(n.kids[0], at, src);
    case NK::Paren:
      return n.kids.empty() ? ResultFormat{} : WrittenFormat(n.kids[0], at, src);
    case NK::Binary:
      if ((n.op == '+' || n.op == '-') && n.kids.size() == 2) return CombineFormats(WrittenFormat(n.kids[0], at, src), WrittenFormat(n.kids[1], at, src));
      return {ResultFormat::General, {}};
    case NK::Func: {
      if (PassesFormat(n.str)) {
        ResultFormat r;
        for (const Node& k : n.kids) r = CombineFormats(r, WrittenFormat(k, at, src));
        return r;
      }
      if (std::string own = OwnFormat(n.str); !own.empty()) return {ResultFormat::Code, std::move(own)};
      // any other function gives no format of its own and takes none away: =A2+NETWORKDAYS(A2,A13) shows A2's date,
      // =LEN(B2)+C2 C2's currency (Excel 16, measured 2026-12-12, finder f18-1; General wiped the reference's format out)
      return {};
    }
    default:
      return {ResultFormat::General, {}};
  }
}

// ---- Typed ----
// Excel 16, 760 formulas measured by keys 2026-12-22 (key_diff seed 18401). A product and a quotient typed take a format
// of their factors': =A1*2 over $5 shows $10, over 8:30 a time, over 50% a plain number, over 50% twice 25.00%. Money and
// dates win over the others, then powers of ten, then percents, then fractions; money or a date with money or a date is a
// plain number, and so is a percent with a number. The decimals come from what is multiplied and from the result: $5*1.05
// shows cents, $100*5% doesn't, 12.5%*5% is 0.62500%.
struct Term {
  enum Kind : uint8_t { None, Number, Fraction, PercentConst, Percent, Power, Money, Date } kind = None;
  std::string code;
  int d = 0;               // decimals of the codes and constants in it
  int consts = 0;          // of the constants alone
  int codes = 0;           // of the percent codes alone
  bool product = false;    // a product, a quotient or a power is in it
  bool times = false;      // ... a product or a quotient: a number's format is gone
  bool weak = false;       // a function's own format (TODAY, PMT): it holds alone and beside numbers only
  bool valued = false;     // a percent whose decimals are the result's
  bool pct_const = false;  // a constant such as 10% is in it
  bool parts = false;      // money added up with a product that isn't a whole number
  enum Shape : uint8_t { Own, Product, Sum } shape = Own;
  const Node* node = nullptr;
};

// the decimals v is written with (0.0625: 4), of its 15 digits
int DecimalsOf(double v) {
  if (!std::isfinite(v)) return 0;
  const std::string s = formula::NumberToText(std::fabs(v));
  const size_t dot = s.find('.'), e = s.find('E');
  int n = dot == std::string::npos ? 0 : static_cast<int>((e == std::string::npos ? s.size() : e) - dot - 1);
  if (e != std::string::npos) n -= std::atoi(s.c_str() + e + 1);
  return std::clamp(n, 0, 30);
}

Term ClassOf(std::string code) {
  Term t;
  if (code.empty()) return t;
  if (formula::IsDateFormat(code)) {
    t.kind = Term::Date;
    t.code = std::move(code);
    return t;
  }
  // the first section without its quoted texts
  std::string bare;
  bool quoted = false;
  for (size_t i = 0; i < code.size() && (quoted || code[i] != ';'); ++i) {
    if (code[i] == '"') quoted = !quoted;
    else if (code[i] == '\\') ++i;
    else if (!quoted) bare += code[i];
  }
  if (bare.find_first_of("0#?") == std::string::npos) return t;  // text, or no digits
  if (const size_t dot = bare.find('.'); dot != std::string::npos) {
    while (dot + 1 + static_cast<size_t>(t.d) < bare.size() && std::string_view("0#?").find(bare[dot + 1 + static_cast<size_t>(t.d)]) != std::string_view::npos) ++t.d;
  }
  const auto has = [&](const char* s) { return bare.find(s) != std::string::npos; };
  t.kind = has("%")                                                                      ? Term::Percent
           : has("E+") || has("E-")                                                      ? Term::Power
           : has("$") || has("\xE2\x82\xAC") || has("\xC2\xA3") || has("\xC2\xA5")         ? Term::Money
           : has("/")                                                                    ? Term::Fraction
                                                                                         : Term::Number;
  if (t.kind == Term::Percent) t.codes = t.d;
  t.code = std::move(code);
  return t;
}

class Typed {
 public:
  Typed(core::CellPos at, const FormatSources& src) : at_(at), src_(src) {}

  std::string Format(const Node& root) {
    const Term t = Of(root, true);
    if (t.kind == Term::None || t.kind == Term::PercentConst) return "";
    if (t.weak || t.shape == Term::Own) return t.code;
    const std::optional<double> v = Value(*t.node);
    if (t.shape == Term::Product && v && !std::isfinite(*v)) return "";  // an error, or a text
    const bool whole = !v || !std::isfinite(*v) || DecimalsOf(*v) == 0;
    if (t.kind == Term::Money) {
      const int own = ClassOf(t.code).d;
      int d = std::max(own, t.d);
      if (!whole && (t.shape == Term::Product || t.parts || t.d > 0)) d = std::max(d, 2);
      std::string code = t.code;
      for (int i = own; i < d; ++i) code = formula::ShiftCodeDecimals(code, 1);
      return code;
    }
    if (t.kind == Term::Percent) {
      int d = std::max(t.codes, t.consts);
      if (t.valued && v && std::isfinite(*v)) d = t.pct_const ? DecimalsOf(*v) : std::max(d, DecimalsOf(*v));
      if (!t.code.empty() && ClassOf(t.code).d == d) return t.code;
      return "0" + (d ? "." + std::string(static_cast<size_t>(d), '0') : std::string()) + "%";
    }
    return t.code;
  }

 private:
  std::optional<double> Value(const Node& n) const { return src_.value ? src_.value(n) : std::nullopt; }

  // top: the formula itself, its parentheses and signs aside
  Term Of(const Node& n, bool top) {
    switch (n.kind) {
      case NK::Paren:
        return n.kids.empty() ? Term{} : Of(n.kids[0], top);
      case NK::Num: {
        Term t;
        t.d = t.consts = DecimalsOf(n.num);
        return t;
      }
      case NK::Percent: {
        Term t;
        if (n.kids.empty() || n.kids[0].kind != NK::Num) {
          t.product = t.times = true;  // =B1% is B1/100
          return t;
        }
        if (DecimalsOf(n.kids[0].num) == 0) {
          t.kind = Term::PercentConst;
          t.pct_const = true;
        } else {
          t.d = std::max(DecimalsOf(n.kids[0].num / 100) - 2, 0);
        }
        return t;
      }
      case NK::Ref:
      case NK::StructRef:
        return ClassOf(CellFormat(n, at_, src_));
      case NK::Unary: {
        if (n.kids.empty()) return {};
        if (n.op == '@') return {};
        Term t = Of(n.kids[0], top);
        if (n.op == '-' && (t.shape == Term::Product || t.kind == Term::PercentConst)) return {};  // =-(A1*2): General
        return t;
      }
      case NK::Func: return Function(n, top);
      case NK::Binary:
        if (n.kids.size() != 2) return {};
        if (n.op == '*' || n.op == '/') return Product(n);
        if (n.op == '^') return Raised(n);
        if (n.op == '+' || n.op == '-') return Sum(n);
        if (n.op == '&') return Joined(n);
        return {};
      default:
        return {};
    }
  }

  Term Function(const Node& n, bool top) {
    if (PassesFormat(n.str)) {
      Term r;
      for (const Node& k : n.kids) {
        const Term t = Of(k, false);
        if (t.kind == Term::None || t.kind == Term::PercentConst) continue;
        if (t.shape == Term::Product && n.str != "SUM") return {};  // =ROUND(A1/3,2): General, =SUM(A1*B1) isn't
        if (r.kind == Term::None) r = t;
        else if (formula::FormatShowsDate(r.code) && formula::FormatShowsDate(t.code)) return {};
      }
      Term out = ClassOf(r.code);
      out.weak = r.weak;
      return out;
    }
    if (std::string own = OwnFormat(n.str); !own.empty()) {
      Term t = ClassOf(std::move(own));
      t.weak = true;
      return t;
    }
    // any other function is General, but inside a product or a sum it stands for its first argument (=ABS(A1) over $5 is
    // General, =ABS(A1)*2 is $10; =SUMIF(B1:B4,1,A1:A4)*2 is General, as B1 is)
    if (top || n.kids.empty()) return {};
    const Term a = Of(n.kids[0], false);
    Term t = a.weak || a.product ? Term{} : ClassOf(a.code);
    for (const Node& k : n.kids) {
      if (k.kind == NK::Num) t.d = std::max(t.d, DecimalsOf(k.num));
    }
    return t;
  }

  Term Factor(const Node& n) {
    const Node* k = &n;
    while (k->kind == NK::Paren && !k->kids.empty()) k = &k->kids[0];
    if (k->kind == NK::Unary && k->op == '-' && !k->kids.empty() && k->kids[0].kind != NK::Num) return {};  // =-A1*B1: General
    Term t = Of(n, false);
    if (t.weak) return {};
    return t;
  }

  // =A1^2 over $5 is $25, and a number keeps its format too (=A1^2 over 1,234.50, where =A1*2 is General); a percent is
  // General, as =B1^2 is
  Term Raised(const Node& n) {
    Term t = Factor(n.kids[0]);
    if (t.kind == Term::Percent || t.kind == Term::PercentConst) t = Term{};
    t.shape = Term::Product;
    t.product = true;
    t.node = &n;
    return t;
  }

  Term Product(const Node& n) {
    if (n.kids[0].kind == NK::Array || n.kids[1].kind == NK::Array) return {};
    const Term a = Factor(n.kids[0]), b = Factor(n.kids[1]);
    Term t;
    t.shape = Term::Product;
    t.product = t.times = true;
    t.node = &n;
    t.d = std::max(a.d, b.d);
    t.consts = std::max(a.consts, b.consts);
    const auto strong = [](const Term& x) { return x.kind == Term::Money || x.kind == Term::Date; };
    const auto percent = [](const Term& x) { return x.kind == Term::Percent || x.kind == Term::PercentConst; };
    const auto take = [&](const Term& x) { t.kind = x.kind, t.code = x.code; };
    if (strong(a) || strong(b)) {
      if (strong(a) && strong(b)) t.d = 0;
      else take(strong(a) ? a : b);
    } else if (a.kind == Term::Power || b.kind == Term::Power) {
      take(a.kind == Term::Power ? a : b);
    } else if ((percent(a) && (percent(b) || b.kind == Term::Fraction)) || (percent(b) && a.kind == Term::Fraction)) {
      t.kind = Term::Percent;
      t.valued = true;
      t.pct_const = a.pct_const || b.pct_const;
      t.codes = std::max(a.codes, b.codes);
      t.consts = 0;
    } else if (!percent(a) && !percent(b) && (a.kind == Term::Fraction || b.kind == Term::Fraction)) {
      take(a.kind == Term::Fraction ? a : b);
    }
    return t;
  }

  Term Sum(const Node& n) {
    const Term a = Of(n.kids[0], false), b = Of(n.kids[1], false);
    Term t;
    if (a.weak || b.weak) {
      const Term& w = a.weak ? a : b;
      const Term& o = a.weak ? b : a;
      if (o.kind == Term::None) return o.product ? Term{} : w;  // =TODAY()+30 is a date, =TODAY()+1/24 isn't
      if (o.weak) return formula::FormatShowsDate(a.code) && formula::FormatShowsDate(b.code) ? Term{} : a;
      // beside a cell's format it is a number: =TODAY()-A1 over a date is a date (typed; by code it is General)
      t = o;
      t.shape = Term::Sum;
      t.node = &n;
      t.d = std::max(a.d, b.d);
      return t;
    }
    t.shape = Term::Sum;
    t.node = &n;
    t.d = std::max(a.d, b.d);
    t.consts = std::max(a.consts, b.consts);
    t.product = a.product || b.product;
    t.times = a.times || b.times;
    t.parts = a.parts || b.parts;
    t.pct_const = a.pct_const || b.pct_const;
    if (a.kind == Term::Money || b.kind == Term::Money) {
      if (a.kind == Term::PercentConst || b.kind == Term::PercentConst) return {};  // =A1+10% over $5: General
      for (const Term* x : {&a, &b}) {
        if (x->shape != Term::Product || t.parts) continue;
        const std::optional<double> v = Value(*x->node);
        t.parts = v && std::isfinite(*v) && DecimalsOf(*v) > 0;
      }
    }
    if (a.kind == Term::Date && b.kind == Term::Date) {
      const bool da = formula::FormatShowsDate(a.code), db = formula::FormatShowsDate(b.code);
      if (da && db) return {};  // =A2-A1 counts days
      t.kind = Term::Date;
      t.code = da != db ? DateFormatCode(true) : a.code;  // a day and a time are a moment
      return t;
    }
    const auto take = [&](const Term& x) { t.kind = x.kind, t.code = x.code, t.codes = x.codes, t.valued = x.valued; };
    const auto plain = [](const Term& x) { return x.kind == Term::None || x.kind == Term::Number || x.kind == Term::PercentConst; };
    if (!plain(a)) take(a);
    else if (!plain(b)) take(b);
    else if (t.pct_const) t.kind = Term::Percent, t.valued = true, t.consts = 0;  // =1-10% shows 90.0%
    else if (!t.times) take(a.kind == Term::Number ? a : b);  // a number with a product added is General
    if (t.kind == Term::Percent) t.valued = t.valued || t.product || t.pct_const;
    return t;
  }

  // & passes on the format its operands share, each a reference, a function that passes one on or another & (Excel 16,
  // measured by keys 2026-12-19, key_diff seed 16001: over A1:C1 in 0%, =A1&B1, =(A1&B1), =A1&B1&C1, =SUM(A1)&B1 are 0%;
  // =A1&B1&D1 with D1 General, =A1&"x", =-A1&B1 and =A1&B1+0 are General)
  Term Joined(const Node& n) {
    const std::function<std::string(const Node&)> operand = [&](const Node& k) -> std::string {
      if (k.kind == NK::Paren && !k.kids.empty()) return operand(k.kids[0]);
      if (k.kind == NK::Binary && k.op == '&' && k.kids.size() == 2) return Joined(k).code;
      if (k.kind == NK::Ref || k.kind == NK::StructRef || k.kind == NK::Func) return Of(k, true).code;
      return "";
    };
    const std::string a = operand(n.kids[0]);
    if (a.empty() || a != operand(n.kids[1])) return {};
    Term t;
    t.kind = Term::Number;
    t.code = a;
    return t;
  }

  core::CellPos at_;
  const FormatSources& src_;
};

}  // namespace

std::string InferResultFormat(const Node& root, core::CellPos at, const FormatSources& src, bool typed) {
  if (typed) return Typed(at, src).Format(root);
  const ResultFormat f = WrittenFormat(root, at, src);
  return f.kind == ResultFormat::Code ? f.code : std::string();
}

}  // namespace yc::engine
