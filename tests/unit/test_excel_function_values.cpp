// SPDX-License-Identifier: Apache-2.0
// Every function's value for ordinary arguments, against Excel itself: the everyday calls of the functions that
// excel_measured_formulas.inc leaves out or has few cases of (statistics, finance, dates, the database functions),
// measured in Excel by scripts/measure_excel_functions.py, where YCGrid gives Excel's value. A change that moves one of
// them fails here. Numbers are compared to 9 digits (the distributions' last places differ between runtime libraries).
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include <algorithm>
#include <cmath>
#include <cstdlib>
#include <string>
#include <string_view>

namespace {

using V = yc::core::Value;

struct Cell {
  const char* cell;
  const char* typed;
};

struct Case {
  const char* formula;
  char kind;  // n number, s text, c a complex number's text, b logical, e error, - not compared
  const char* excel;
};

const Cell kCells[] = {
#define YC_CELL(cell, typed) {cell, typed},
#define YC_VALUE(formula, kind, excel)
#define YC_DIFFERS(formula)
#include "excel_function_values.inc"
#undef YC_CELL
#undef YC_VALUE
#undef YC_DIFFERS
};

const Case kCases[] = {
#define YC_CELL(cell, typed)
#define YC_VALUE(formula, kind, excel) {formula, kind, excel},
#define YC_DIFFERS(formula) {formula, '-', ""},
#include "excel_function_values.inc"
#undef YC_CELL
#undef YC_VALUE
#undef YC_DIFFERS
};

constexpr uint32_t kColAD = 29;

bool Close(double got, double want) { return got == want || std::fabs(got - want) <= 1e-9 * std::max({std::fabs(got), std::fabs(want), 1e-300}); }

// "3+4i", "-2.5j", "7": the two parts of a complex number's text
bool Parts(std::string s, double* re, double* im) {
  *re = *im = 0;
  if (s.empty()) return false;
  auto number = [](const std::string& t, double* out) {
    char* end = nullptr;
    *out = std::strtod(t.c_str(), &end);
    return !t.empty() && end == t.c_str() + t.size();
  };
  if (s.back() != 'i' && s.back() != 'j') return number(s, re);
  s.pop_back();
  size_t at = std::string::npos;  // the last sign that isn't an exponent's begins the imaginary part
  for (size_t k = s.size(); k-- > 1;) {
    if ((s[k] == '+' || s[k] == '-') && s[k - 1] != 'E' && s[k - 1] != 'e') {
      at = k;
      break;
    }
  }
  const std::string imag = at == std::string::npos ? s : s.substr(at);
  if (at != std::string::npos && !number(s.substr(0, at), re)) return false;
  if (imag.empty() || imag == "+") *im = 1;
  else if (imag == "-") *im = -1;
  else if (!number(imag, im)) return false;
  return true;
}

bool Agrees(const V& v, const Case& c) {
  const std::string_view excel = c.excel;
  switch (c.kind) {
    case 'n':
      return v.IsNumeric() && Close(v.AsDouble(), std::strtod(c.excel, nullptr));
    case 's':
      return (v.IsString() && v.str() == excel) || (v.IsEmpty() && excel.empty());
    case 'c': {
      double a, b, x, y;
      return v.IsString() && Parts(std::string(v.str()), &a, &b) && Parts(c.excel, &x, &y) && Close(a, x) && Close(b, y);
    }
    case 'b':
      return v.IsBool() && v.boolean() == (excel == "1");
    case 'e':
      return v.IsError() && excel == yc::core::ErrorText(v.error());
    default:
      return false;
  }
}

}  // namespace

TEST_CASE("Functions: the everyday calls measured in Excel give Excel's values") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const Cell& g : kCells) {
    yc::core::CellPos p;
    REQUIRE(yc::core::ParseCellA1(g.cell, &p));
    t.d.SetInput(sh, p.row, p.col, g.typed);
  }
  uint32_t row = 0;
  for (const Case& c : kCases) t.d.SetInput(sh, row++, kColAD, std::string("=") + c.formula);
  t.d.RecalcAll();
  size_t compared = 0, failed = 0;
  row = 0;
  for (const Case& c : kCases) {
    const V& v = t.d.GetValue(sh, row++, kColAD);
    if (c.kind == '-') continue;
    ++compared;
    if (Agrees(v, c)) continue;
    if (++failed <= 40) {
      INFO("=" << c.formula << "  Excel: " << c.excel << "  YCGrid: " << yc::engine::DisplayTextOf(v, "General"));
      CHECK(false);
    }
  }
  REQUIRE(compared > 450);
  CHECK(failed == 0);
}
