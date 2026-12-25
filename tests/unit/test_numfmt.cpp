// SPDX-License-Identifier: Apache-2.0
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "core/decimal.h"
#include "formula/datetime.h"
#include "formula/numfmt.h"

using namespace yc;
using core::Value;

namespace {
std::string F(double v, const char* code) { return formula::FormatValue(Value::Number(v), code).text; }
}  // namespace

TEST_CASE("數值格式") {
  CHECK(F(1234.567, "General") == "1234.567");
  CHECK(F(1234.567, "0.00") == "1234.57");
  CHECK(F(1234567.891, "#,##0") == "1,234,568");
  CHECK(F(-5, "0;(0)") == "(5)");
  CHECK(F(0, "0;-0;\"零\"") == "零");
  CHECK(F(0.256, "0.0%") == "25.6%");
  CHECK(F(12345.678, "0.00E+00") == "1.23E+04");
  CHECK(F(0.5, "# ?/?") == " 1/2");
  CHECK(F(1500000, "#,##0,\"K\"") == "1,500K");
  CHECK(F(45953, "yyyy/m/d") == "2025/10/23");
  CHECK(F(45953.5, "hh:mm:ss") == "12:00:00");
  CHECK(F(1.25, "[h]:mm") == "30:00");
  CHECK(formula::FormatValue(Value::Number(-3), "[Red]0").color != 0);
  CHECK(F(-0.1, "0.0%;[Red]-0.0%") == "-10.0%");
  CHECK(formula::FormatValue(Value::Number(-0.1), "0.0%;[Red]-0.0%").color != 0);
  CHECK(F(-5, "0;-0") == "-5");
}

TEST_CASE("Number formats round half away from zero on 15 digits, like Excel") {
  CHECK(F(2.5, "0") == "3");
  CHECK(F(-2.5, "0") == "-3");
  CHECK(F(0.5, "0") == "1");
  CHECK(F(1234.5, "#,##0") == "1,235");
  CHECK(F(1.005, "0.00") == "1.01");  // the binary value is 1.00499999...
  CHECK(F(0.125, "0.00") == "0.13");
  CHECK(F(9.995, "0.00") == "10.00");
  CHECK(F(99.5, "0") == "100");
  CHECK(F(0.0004, "0.00") == "0.00");
  CHECK(F(0.005, "0.00%") == "0.50%");
  CHECK(F(1e20, "0") == "100000000000000000000");
  CHECK(F(0.1 + 0.2, "0.0000000000000000") == "0.3000000000000000");
  CHECK(F(2.675, "0.00") == "2.68");
}

TEST_CASE("[epoch] 奈秒時間戳逐位精確") {
  core::Dec d;
  REQUIRE(core::DecParse("1729658400.123456789", &d));
  const Value v = core::DecToValue(d);
  CHECK(formula::FormatValue(v, "[epoch][utc]yyyy-mm-dd hh:mm:ss.000000000").text == "2024-10-23 04:40:00.123456789");
  CHECK(formula::FormatValue(v, "[epoch][tz=+08:00]yyyy-mm-dd hh:mm:ss.000000000").text == "2024-10-23 12:40:00.123456789");
  CHECK(formula::FormatValue(v, "0.000000000").text == "1729658400.123456789");
  CHECK(formula::FormatValue(v, "[epoch][utc]hh:mm:ss.000").text == "04:40:00.123");
}

TEST_CASE("輸入解析") {
  auto p = formula::ParseInput("50%");
  CHECK(p.value.number() == 0.5);
  CHECK(p.format == "0%");
  p = formula::ParseInput("1,234");
  CHECK(p.value.number() == 1234);
  // a thousands separator after a number that isn't 0 and before three digits or more (Excel 16, measured)
  CHECK(formula::ParseInput("1,234,567.5").value.AsDouble() == 1234567.5);
  CHECK(formula::ParseInput("-12,345").value.AsDouble() == -12345);
  CHECK(formula::ParseInput("2024,05,06").value.IsString());
  CHECK(formula::ParseInput("1,23").value.IsString());
  CHECK(formula::ParseInput("1234,567").value.AsDouble() == 1234567);
  CHECK(formula::ParseInput("1,2345").value.AsDouble() == 12345);
  p = formula::ParseInput("2026/10/23");
  CHECK(p.value.IsNumber());
  CHECK_FALSE(p.format.empty());
  p = formula::ParseInput("1729658400.123456789");
  CHECK(p.value.IsDecimal());
  p = formula::ParseInput("1729658400.123456789", true);  // Excel-compatible: 15 digits
  CHECK(p.value.IsNumber());
  p = formula::ParseInput("abc");
  CHECK(p.value.IsString());
  p = formula::ParseInput("TRUE");
  CHECK(p.value.IsBool());
}

TEST_CASE("Typed fractions become numbers with a fraction format, like Excel") {
  auto p = formula::ParseInput("0 1/2");
  CHECK(p.value.number() == 0.5);
  CHECK(p.format == "# ?/?");
  p = formula::ParseInput("-1 3/16");
  CHECK(p.value.number() == -1.1875);
  CHECK(p.format == "# ??/??");
  CHECK(F(1.25, "# ?/?") == "1 1/4");
  // a lone fraction is a date of this year, shown as month and day (Excel's Taiwan edition: 3月4日)
  p = formula::ParseInput("3/4");
  CHECK(p.format == "m\"月\"d\"日\"");
  // not a fraction
  CHECK(formula::ParseInput("1 2/x").value.IsString());
}

TEST_CASE("General: small numbers switch to scientific notation when that keeps more digits (like Excel)") {
  using formula::FormatGeneral;
  CHECK(FormatGeneral(0.0001234567, 11) == "0.000123457");
  CHECK(FormatGeneral(0.00001234567, 11) == "1.23457E-05");
  CHECK(FormatGeneral(0.00001, 11) == "0.00001");
  CHECK(FormatGeneral(8.842135729107509e-09, 11) == "8.84214E-09");
  CHECK(FormatGeneral(8.842135729107509e-09, 8) == "8.84E-09");
  CHECK(FormatGeneral(0.25, 11) == "0.25");
  CHECK(FormatGeneral(-0.00001234567, 11) == "-1.2346E-05");
}

TEST_CASE("General: a whole number too wide for its column is shown in scientific notation, as Excel's") {
  // Excel 16, measured (Range.Text in columns of these widths): 1234567890 is 1E+09 in 5 and 1.23E+09 in 8, 100000
  // 1E+05 and 99999 itself in 5, -1234567 -1E+06 in 6; it showed ####. A default cell (11) keeps its digits
  using formula::FormatGeneral;
  CHECK(FormatGeneral(1234567890, 5) == "1E+09");
  CHECK(FormatGeneral(1234567890, 8) == "1.23E+09");
  CHECK(FormatGeneral(100000, 5) == "1E+05");
  CHECK(FormatGeneral(99999, 5) == "99999");
  CHECK(FormatGeneral(-1234567, 6) == "-1E+06");
  CHECK(FormatGeneral(12345.678, 5) == "12346");
  CHECK(FormatGeneral(1234567890, 11) == "1234567890");
}

TEST_CASE("General: a three-digit exponent takes a decimal less instead of ##### (a regression's p-value)") {
  auto W = [](double v, double chars) { return formula::FormatValue(core::Value::Number(v), "General", chars).text; };
  CHECK(W(1.234e-251, 8.43) == "1.2E-251");
  CHECK(W(-1.234e-251, 8.43) == "-1E-251");
  CHECK(W(1.5e300, 8.43) == "1.5E+300");
  CHECK(W(9.99e99, 8.43) == "9.99E+99");
  CHECK(W(9.999e99, 8.43) == "1E+100");
  CHECK(W(1.234e-251, 11) == "1.234E-251");
  CHECK(W(1.234e-12, 8.43) == "1.23E-12");
}

TEST_CASE("General shows at most 11 characters in a wide column, fewer in a narrow one (like Excel)") {
  auto W = [](double v, double chars) { return formula::FormatValue(core::Value::Number(v), "General", chars).text; };
  CHECK(W(1.0 / 3.0, 50) == "0.333333333");
  CHECK(W(123456789.123456, 50) == "123456789.1");
  CHECK(W(0.521561782828453, 50) == "0.521561783");
  CHECK(W(1.0 / 3.0, 7) == "0.33333");
  CHECK(W(23000, 50) == "23000");
}

TEST_CASE("Fraction formats pick the closest denominator without scanning them all") {
  CHECK(F(3.14159265358979, "# ?/?") == "3 1/7");
  CHECK(F(3.14159265358979, "# ?/??") == "3 1/7 ");  // Excel 16: the last convergent that fits, not 14/99 (measured)
  CHECK(F(0.75, "?/?") == "3/4");
  CHECK(F(0.2, "?/??") == "1/5 ");  // the ?? slot pads the denominator
  CHECK(F(0.0, "?/?") == "0/1");
  CHECK_FALSE(F(3.14159265358979, "# ?/?????????").empty());  // 1e9 denominators: finishes at once
  CHECK_FALSE(F(2.718281828, "# ?/????????????????????").empty());  // more slots than fit in 64 bits: still fine
}

TEST_CASE("Typing a number beyond the double range keeps the text, as Excel does") {
  CHECK(formula::ParseInput("1e309").value.IsString());
  CHECK(formula::ParseInput("1e309").value.str() == "1e309");
  CHECK(formula::ParseInput("-1e309").value.IsString());
  CHECK(formula::ParseInput("1e308").value.IsString());  // past Excel's largest, 9.99999999999999E+307 (measured)
  CHECK(formula::ParseInput("9.99999999999999e307").value.AsDouble() == 9.99999999999999e307);
  yctest::Doc t;
  t.Set("A1", "1e309");
  CHECK(t.V("A1").IsString());
  CHECK(t.T("A1") == "1e309");
}

TEST_CASE("Dates typed with a month's name are dates in Excel's formats") {
  struct Case {
    const char* text;
    double serial;
    const char* format;
  };
  const Case cases[] = {
      {"15-Jan-2024", 45306, "d-mmm-yy"},       {"15 Jan 2024", 45306, "d-mmm-yy"},
      {"Jan 15, 2024", 45306, "d-mmm-yy"},      {"January 15 2024", 45306, "d-mmm-yy"},
      {"Monday, January 15, 2024", 45306, "d-mmm-yy"}, {"15-JAN-24", 45306, "d-mmm-yy"},
      {"2024-Jan-15", 45306, "d-mmm-yy"},       {"Sept 1, 2024", 45536, "d-mmm-yy"},
      {"Jan-2024", 45292, "mmm-yy"},            {"Jan 2024", 45292, "mmm-yy"},
      {"Jan 32", 11689, "mmm-yy"},              {"Feb 29, 1900", 60, "d-mmm-yy"},
  };
  for (const Case& c : cases) {
    INFO(c.text);
    const auto p = formula::ParseInput(c.text);
    REQUIRE(p.value.IsNumber());
    CHECK(p.value.AsDouble() == c.serial);
    CHECK(p.format == c.format);
  }
  // a time after the date
  auto p = formula::ParseInput("15-Jan-2024 6:30 PM");
  REQUIRE(p.value.IsNumber());
  CHECK(p.value.AsDouble() == 45306.0 + 18.5 / 24);
  // a day and a month: this year's
  p = formula::ParseInput("15-Jan");
  REQUIRE(p.value.IsNumber());
  CHECK(p.format == "d-mmm");
  int y = 0, m = 0, d = 0;
  REQUIRE(formula::SerialToYmd(p.value.AsDouble(), &y, &m, &d));
  CHECK((m == 1 && d == 15 && y >= 2026));
  // words that only look like dates stay text
  for (const char* text : {"Jan", "May 5 people", "Q1 Jan", "Jan 15 2024 x", "Mon 15", "Jan Feb", "Jan 0 2024", "Feb 30, 2024"}) {
    INFO(text);
    CHECK(formula::ParseInput(text).value.IsString());
  }
  // the date functions read them too
  double v = 0;
  CHECK(formula::ParseDateTime("22-MAY-2011", &v));
  CHECK(v == 40685);
  CHECK(formula::ParseDateTime("22-Aug-2011 6:35 AM", &v));
  CHECK(v - 40777 > 0.274);
}

TEST_CASE("Negative numbers that round to zero lose their sign, as in Excel") {
  // measured against Excel 16: a negative number whose digits all show as 0 has no minus
  CHECK(F(-0.4, "0") == "0");
  CHECK(F(-0.004, "0.00") == "0.00");
  CHECK(F(-0.001, "0%") == "0%");
  CHECK(F(-0.4, "#") == "");
  CHECK(F(-0.4, "0.0") == "-0.4");
  CHECK(F(-1, "#,##0,") == "0");
  CHECK(F(-600, "0,") == "-1");
  CHECK(F(-1, "0.000,") == "-0.001");
  CHECK(F(-0.4, "0;-0") == "-0");  // the minus of the format itself stays
  CHECK(F(-5, "\"a\"") == "-a");   // no digits: the sign stays
  CHECK(F(-0.01, "# ?/?") == "-0    ");  // a fraction keeps it
  CHECK(F(-0.4, "0;(0)") == "(0)");  // a negative section shows no sign of its own
  CHECK(F(0.4, "0") == "0");
}

TEST_CASE("A date outside the calendar fills the cell with #, and TEXT gives #VALUE!") {
  const formula::FormatResult neg = formula::FormatValue(Value::Number(-1), "yyyy-mm-dd");
  CHECK(neg.bad_date);
  CHECK(neg.hashes);
  CHECK(neg.text.find_first_not_of('#') == std::string::npos);
  CHECK(formula::FormatValue(Value::Number(-0.5), "h:mm").bad_date);
  CHECK(formula::FormatValue(Value::Number(3000000), "yyyy").bad_date);
  CHECK(formula::FormatValue(Value::Number(-1), "yyyy-mm-dd", 12).text == std::string(12, '#'));
  CHECK_FALSE(formula::FormatValue(Value::Number(0), "yyyy-mm-dd").bad_date);
  yctest::Doc d;
  d.Set("A1", "=TEXT(-1,\"yyyy-mm-dd\")");
  d.Set("A2", "=TEXT(-0.4,\"0\")");
  CHECK(d.V("A1").IsError());
  CHECK(d.T("A2") == "0");
}

TEST_CASE("Typed times keep Excel's look: AM/PM and hours past 24") {
  auto p = formula::ParseInput("10:30 pm");
  REQUIRE(p.value.IsNumber());
  CHECK(p.format == "h:mm AM/PM");
  CHECK(formula::FormatValue(p.value, p.format).text == "10:30 PM");
  CHECK(formula::ParseInput("9:15:30 AM").format == "h:mm:ss AM/PM");
  p = formula::ParseInput("25:00");
  REQUIRE(p.value.IsNumber());
  CHECK(p.format == "[h]:mm:ss");
  CHECK(formula::FormatValue(p.value, p.format).text == "25:00:00");
  CHECK(formula::ParseInput("12:00").format == "h:mm");
  CHECK(formula::ParseInput("1:30:15").format == "h:mm:ss");
}

TEST_CASE("Chinese number formats: [DBNum1] / [DBNum2] numerals, aaa / aaaa day names, Chinese month names") {
  CHECK(F(1234, "[DBNum1]") == "一千二百三十四");
  CHECK(F(1234, "[DBNum2]") == "壹仟貳佰參拾肆");
  CHECK(F(10, "[DBNum1]") == "一十");  // measured against Excel 16
  CHECK(F(15, "[DBNum1]") == "一十五");
  CHECK(F(10, "[DBNum2]") == "壹拾");
  CHECK(F(105, "[DBNum1]") == "一百○五");
  CHECK(F(1005, "[DBNum1]") == "一千○五");
  CHECK(F(10050, "[DBNum1]") == "一萬○五十");
  CHECK(F(100000, "[DBNum1]") == "一十萬");
  CHECK(F(20000, "[DBNum1]") == "二萬");
  CHECK(F(1000001, "[DBNum1]") == "一百萬○一");
  CHECK(F(0, "[DBNum1]") == "○");  // U+25CB, as NUMBERSTRING(0,1)
  CHECK(F(1234.5, "[DBNum1]") == "一千二百三十四.五");
  CHECK(F(-7, "[DBNum1]") == "-七");
  CHECK(F(1234, "[DBNum1]#,##0") == "一,二三四");  // digit placeholders: digit by digit (Excel)
  CHECK(F(1234, "[DBNum3]0") == "１２３４");
  CHECK(!F(5, "[DBNum1]").empty());  // it showed nothing at all
  const double monday = 45306;  // 2024-01-15
  CHECK(F(monday, "aaaa") == "星期一");
  CHECK(F(monday, "aaa") == "週一");  // Excel's Taiwan edition
  CHECK(F(monday + 6, "aaaa") == "星期日");
  CHECK(F(monday, "yyyy/m/d aaa") == "2024/1/15 週一");
  CHECK(F(monday, "[$-404]mmmm") == "一月");
  CHECK(F(monday, "[$-zh-TW]mmmm") == "一月");
  CHECK(F(monday, "[$-404]mmm") == "一月");
  CHECK(F(monday + 300, "[$-404]mmmm") == "十一月");
  CHECK(F(monday, "[$-zh-TW]dddd") == "星期一");
  CHECK(F(0.75, "AM/PM h:mm") == "PM 6:00");  // a's of AM/PM aren't day names
}

TEST_CASE("A format code of modifiers only shows the value as General; an empty section still hides it") {
  CHECK(F(5, "[Red]") == "5");
  CHECK(formula::FormatValue(Value::Number(-5), "[Red]").color != 0);
  CHECK(F(5, "[$-404]") == "5");
  CHECK(F(5, "[Blue][>3]") == "5");
  CHECK(F(5, ";;;").empty());
  CHECK(F(-5, "0;").empty());
}

// General in columns too narrow for a number, measured in Excel 16 (Range.Text of Calibri 11 in columns of 12 widths, 2026-12-01):
// the number, the characters the column holds (the minus counted as one) and what it shows (# for ####)
TEST_CASE("General fits a number to its column as Excel 16 does (measured)") {
  struct Case {
    double v;
    int chars;
    const char* text;
  };
  static const Case kCases[] = {
      {1.0, 1, "1"}, {12.0, 1, "#"}, {123.0, 1, "#"}, {1234.0, 1, "#"}, {12345.0, 1, "#"}, {123456.0, 1, "#"}, {1234567.0, 1, "#"},
      {12345678.0, 1, "#"}, {123456789.0, 1, "#"}, {1234567890.0, 1, "#"}, {12345678901.0, 1, "#"}, {123456789012.0, 1, "#"},
      {0.1, 1, "0"}, {0.12, 1, "0"}, {0.123, 1, "0"}, {0.1234, 1, "0"}, {0.12345678, 1, "0"}, {1.0/3, 1, "0"}, {2.0/3, 1, "1"},
      {12.345678, 1, "#"}, {123.456789, 1, "#"}, {1234.56789, 1, "#"}, {0.00001234, 1, "0"}, {0.000001, 1, "0"}, {1e-10, 1, "0"},
      {1e20, 1, "#"}, {1.5e100, 1, "#"}, {99999.5, 1, "#"}, {999999.5, 1, "#"}, {0.5, 1, "1"}, {1.005, 1, "1"}, {1.0, 3, "1"},
      {12.0, 3, "12"}, {123.0, 3, "123"}, {1234.0, 3, "#"}, {12345.0, 3, "#"}, {123456.0, 3, "#"}, {1234567.0, 3, "#"},
      {12345678.0, 3, "#"}, {123456789.0, 3, "#"}, {1234567890.0, 3, "#"}, {12345678901.0, 3, "#"}, {123456789012.0, 3, "#"},
      {0.1, 3, "0.1"}, {0.12, 3, "0.1"}, {0.123, 3, "0.1"}, {0.1234, 3, "0.1"}, {0.12345678, 3, "0.1"}, {1.0/3, 3, "0.3"},
      {2.0/3, 3, "0.7"}, {12.345678, 3, "12"}, {123.456789, 3, "123"}, {1234.56789, 3, "#"}, {0.00001234, 3, "0"}, {0.000001, 3, "0"},
      {1e-10, 3, "0"}, {1e20, 3, "#"}, {1.5e100, 3, "#"}, {-1.0, 3, "-1"}, {-12.5, 3, "-13"}, {-123456.789, 3, "#"}, {-0.000123, 3, "-0"},
      {99999.5, 3, "#"}, {999999.5, 3, "#"}, {0.5, 3, "0.5"}, {1.005, 3, "1"}, {1.0, 4, "1"}, {12.0, 4, "12"}, {123.0, 4, "123"},
      {1234.0, 4, "1234"}, {12345.0, 4, "#"}, {123456.0, 4, "#"}, {1234567.0, 4, "#"}, {12345678.0, 4, "#"}, {123456789.0, 4, "#"},
      {1234567890.0, 4, "#"}, {12345678901.0, 4, "#"}, {123456789012.0, 4, "#"}, {0.1, 4, "0.1"}, {0.12, 4, "0.12"}, {0.123, 4, "0.12"},
      {0.1234, 4, "0.12"}, {0.12345678, 4, "0.12"}, {1.0/3, 4, "0.33"}, {2.0/3, 4, "0.67"}, {12.345678, 4, "12.3"},
      {123.456789, 4, "123"}, {1234.56789, 4, "1235"}, {0.00001234, 4, "0"}, {0.000001, 4, "0"}, {1e-10, 4, "0"}, {1e20, 4, "#"},
      {1.5e100, 4, "#"}, {-1.0, 4, "-1"}, {-12.5, 4, "-13"}, {-123456.789, 4, "#"}, {-0.000123, 4, "-0"}, {99999.5, 4, "#"},
      {999999.5, 4, "#"}, {0.5, 4, "0.5"}, {1.005, 4, "1.01"}, {1.0, 5, "1"}, {12.0, 5, "12"}, {123.0, 5, "123"}, {1234.0, 5, "1234"},
      {12345.0, 5, "12345"}, {123456.0, 5, "1E+05"}, {1234567.0, 5, "1E+06"}, {12345678.0, 5, "1E+07"}, {123456789.0, 5, "1E+08"},
      {1234567890.0, 5, "1E+09"}, {12345678901.0, 5, "1E+10"}, {123456789012.0, 5, "1E+11"}, {0.1, 5, "0.1"}, {0.12, 5, "0.12"},
      {0.123, 5, "0.123"}, {0.1234, 5, "0.123"}, {0.12345678, 5, "0.123"}, {1.0/3, 5, "0.333"}, {2.0/3, 5, "0.667"},
      {12.345678, 5, "12.35"}, {123.456789, 5, "123.5"}, {1234.56789, 5, "1235"}, {0.00001234, 5, "1E-05"}, {0.000001, 5, "1E-06"},
      {1e-10, 5, "1E-10"}, {1e20, 5, "1E+20"}, {1.5e100, 5, "#"}, {-1.0, 5, "-1"}, {-12.5, 5, "-12.5"}, {-123456.789, 5, "#"},
      {-0.000123, 5, "-0"}, {99999.5, 5, "1E+05"}, {999999.5, 5, "1E+06"}, {0.5, 5, "0.5"}, {1.005, 5, "1.005"}, {-1.0, 6, "-1"},
      {-12.5, 6, "-12.5"}, {-123456.789, 6, "-1E+05"}, {-0.000123, 6, "-1E-04"}, {1.0, 6, "1"}, {12.0, 6, "12"}, {123.0, 6, "123"},
      {1234.0, 6, "1234"}, {12345.0, 6, "12345"}, {123456.0, 6, "123456"}, {1234567.0, 6, "1E+06"}, {12345678.0, 6, "1E+07"},
      {123456789.0, 6, "1E+08"}, {1234567890.0, 6, "1E+09"}, {12345678901.0, 6, "1E+10"}, {123456789012.0, 6, "1E+11"}, {0.1, 6, "0.1"},
      {0.12, 6, "0.12"}, {0.123, 6, "0.123"}, {0.1234, 6, "0.1234"}, {0.12345678, 6, "0.1235"}, {1.0/3, 6, "0.3333"},
      {2.0/3, 6, "0.6667"}, {12.345678, 6, "12.346"}, {123.456789, 6, "123.46"}, {1234.56789, 6, "1234.6"}, {0.00001234, 6, "1E-05"},
      {0.000001, 6, "1E-06"}, {1e-10, 6, "1E-10"}, {1e20, 6, "1E+20"}, {1.5e100, 6, "2E+100"}, {-1.0, 7, "-1"}, {-12.5, 7, "-12.5"},
      {-123456.789, 7, "-123457"}, {-0.000123, 7, "-0.0001"}, {99999.5, 6, "100000"}, {999999.5, 6, "1E+06"}, {0.5, 6, "0.5"},
      {1.005, 6, "1.005"}, {1.0, 7, "1"}, {12.0, 7, "12"}, {123.0, 7, "123"}, {1234.0, 7, "1234"}, {12345.0, 7, "12345"},
      {123456.0, 7, "123456"}, {1234567.0, 7, "1234567"}, {12345678.0, 7, "1.2E+07"}, {123456789.0, 7, "1.2E+08"},
      {1234567890.0, 7, "1.2E+09"}, {12345678901.0, 7, "1.2E+10"}, {123456789012.0, 7, "1.2E+11"}, {0.1, 7, "0.1"}, {0.12, 7, "0.12"},
      {0.123, 7, "0.123"}, {0.1234, 7, "0.1234"}, {0.12345678, 7, "0.12346"}, {1.0/3, 7, "0.33333"}, {2.0/3, 7, "0.66667"},
      {12.345678, 7, "12.3457"}, {123.456789, 7, "123.457"}, {1234.56789, 7, "1234.57"}, {0.00001234, 7, "1.2E-05"},
      {0.000001, 7, "1E-06"}, {1e-10, 7, "1E-10"}, {1e20, 7, "1E+20"}, {1.5e100, 7, "2E+100"}, {99999.5, 7, "99999.5"},
      {999999.5, 7, "1000000"}, {0.5, 7, "0.5"}, {1.005, 7, "1.005"}, {1.0, 8, "1"}, {12.0, 8, "12"}, {123.0, 8, "123"},
      {1234.0, 8, "1234"}, {12345.0, 8, "12345"}, {123456.0, 8, "123456"}, {1234567.0, 8, "1234567"}, {12345678.0, 8, "12345678"},
      {123456789.0, 8, "1.23E+08"}, {1234567890.0, 8, "1.23E+09"}, {12345678901.0, 8, "1.23E+10"}, {123456789012.0, 8, "1.23E+11"},
      {0.1, 8, "0.1"}, {0.12, 8, "0.12"}, {0.123, 8, "0.123"}, {0.1234, 8, "0.1234"}, {0.12345678, 8, "0.123457"}, {1.0/3, 8, "0.333333"},
      {2.0/3, 8, "0.666667"}, {12.345678, 8, "12.34568"}, {123.456789, 8, "123.4568"}, {1234.56789, 8, "1234.568"},
      {0.00001234, 8, "1.23E-05"}, {0.000001, 8, "0.000001"}, {1e-10, 8, "1E-10"}, {1e20, 8, "1E+20"}, {1.5e100, 8, "1.5E+100"},
      {-1.0, 8, "-1"}, {-12.5, 8, "-12.5"}, {-123456.789, 8, "-123457"}, {-0.000123, 8, "-0.00012"}, {99999.5, 8, "99999.5"},
      {999999.5, 8, "999999.5"}, {0.5, 8, "0.5"}, {1.005, 8, "1.005"}, {-1.0, 9, "-1"}, {-12.5, 9, "-12.5"},
      {-123456.789, 9, "-123456.8"}, {-0.000123, 9, "-0.000123"}, {1.0, 9, "1"}, {12.0, 9, "12"}, {123.0, 9, "123"}, {1234.0, 9, "1234"},
      {12345.0, 9, "12345"}, {123456.0, 9, "123456"}, {1234567.0, 9, "1234567"}, {12345678.0, 9, "12345678"},
      {123456789.0, 9, "123456789"}, {1234567890.0, 9, "1.235E+09"}, {12345678901.0, 9, "1.235E+10"}, {123456789012.0, 9, "1.235E+11"},
      {0.1, 9, "0.1"}, {0.12, 9, "0.12"}, {0.123, 9, "0.123"}, {0.1234, 9, "0.1234"}, {0.12345678, 9, "0.1234568"},
      {1.0/3, 9, "0.3333333"}, {2.0/3, 9, "0.6666667"}, {12.345678, 9, "12.345678"}, {123.456789, 9, "123.45679"},
      {1234.56789, 9, "1234.5679"}, {0.00001234, 9, "1.234E-05"}, {0.000001, 9, "0.000001"}, {1e-10, 9, "1E-10"}, {1e20, 9, "1E+20"},
      {1.5e100, 9, "1.5E+100"}, {99999.5, 9, "99999.5"}, {999999.5, 9, "999999.5"}, {0.5, 9, "0.5"}, {1.005, 9, "1.005"}, {1.0, 10, "1"},
      {12.0, 10, "12"}, {123.0, 10, "123"}, {1234.0, 10, "1234"}, {12345.0, 10, "12345"}, {123456.0, 10, "123456"},
      {1234567.0, 10, "1234567"}, {12345678.0, 10, "12345678"}, {123456789.0, 10, "123456789"}, {1234567890.0, 10, "1234567890"},
      {12345678901.0, 10, "1.2346E+10"}, {123456789012.0, 10, "1.2346E+11"}, {0.1, 10, "0.1"}, {0.12, 10, "0.12"}, {0.123, 10, "0.123"},
      {0.1234, 10, "0.1234"}, {0.12345678, 10, "0.12345678"}, {1.0/3, 10, "0.33333333"}, {2.0/3, 10, "0.66666667"},
      {12.345678, 10, "12.345678"}, {123.456789, 10, "123.456789"}, {1234.56789, 10, "1234.56789"}, {0.00001234, 10, "0.00001234"},
      {0.000001, 10, "0.000001"}, {1e-10, 10, "1E-10"}, {1e20, 10, "1E+20"}, {1.5e100, 10, "1.5E+100"}, {-1.0, 10, "-1"},
      {-12.5, 10, "-12.5"}, {-123456.789, 10, "-123456.79"}, {-0.000123, 10, "-0.000123"}, {99999.5, 10, "99999.5"},
      {999999.5, 10, "999999.5"}, {0.5, 10, "0.5"}, {1.005, 10, "1.005"}, {1.0, 11, "1"}, {12.0, 11, "12"}, {123.0, 11, "123"},
      {1234.0, 11, "1234"}, {12345.0, 11, "12345"}, {123456.0, 11, "123456"}, {1234567.0, 11, "1234567"}, {12345678.0, 11, "12345678"},
      {123456789.0, 11, "123456789"}, {1234567890.0, 11, "1234567890"}, {12345678901.0, 11, "12345678901"},
      {123456789012.0, 11, "1.23457E+11"}, {0.1, 11, "0.1"}, {0.12, 11, "0.12"}, {0.123, 11, "0.123"}, {0.1234, 11, "0.1234"},
      {0.12345678, 11, "0.12345678"}, {1.0/3, 11, "0.333333333"}, {2.0/3, 11, "0.666666667"}, {12.345678, 11, "12.345678"},
      {123.456789, 11, "123.456789"}, {1234.56789, 11, "1234.56789"}, {0.00001234, 11, "0.00001234"}, {0.000001, 11, "0.000001"},
      {1e-10, 11, "1E-10"}, {1e20, 11, "1E+20"}, {1.5e100, 11, "1.5E+100"}, {-1.0, 11, "-1"}, {-12.5, 11, "-12.5"},
      {-123456.789, 11, "-123456.789"}, {-0.000123, 11, "-0.000123"}, {99999.5, 11, "99999.5"}, {999999.5, 11, "999999.5"},
      {0.5, 11, "0.5"}, {1.005, 11, "1.005"},
  };
  for (const Case& c : kCases) {
    const yc::formula::FormatResult r = yc::formula::FormatValue(yc::core::Value::Number(c.v), "General", c.chars);
    INFO(c.v << " in " << c.chars);
    if (c.text[0] == '#') CHECK(r.hashes);
    else CHECK(r.text == c.text);
  }
}

TEST_CASE("a number past the largest is shown, never read for its exponent (the status bar's sum over =A1*25 filled down ended YCGrid)") {
  const double inf = std::numeric_limits<double>::infinity();
  for (const double v : {inf, -inf, std::numeric_limits<double>::quiet_NaN()}) {
    CHECK(yc::formula::FormatGeneral(v, 15) == "#NUM!");
    for (const char* code : {"General", "0.00", "0.00E+00", "# ?/?", "yyyy/m/d", "h:mm:ss", "#,##0", "0%", "@", "##0.0E+0", "[h]:mm"}) yc::engine::DisplayTextOf(yc::core::Value::Number(v), code);
  }
}

TEST_CASE("finder f19-13: a locale tag's AM / PM marker and day names") {
  // Excel 16, measured 2026-12-12: 2026/1/5 13:30
  using yc::formula::FormatValue;
  const yc::core::Value v = yc::core::Value::Number(46027.5625);
  CHECK(FormatValue(v, "[$-404]h:mm AM/PM").text == "1:30 \344\270\213\345\215\210");
  CHECK(FormatValue(v, "[$-404]A/P h:mm").text == "\344\270\213\345\215\210 1:30");
  CHECK(FormatValue(v, "[$-412]AM/PM h:mm").text == "\354\230\244\355\233\204 1:30");
  CHECK(FormatValue(v, "[$-409]h:mm AM/PM").text == "1:30 PM");
  CHECK(FormatValue(v, "[$-804]dddd").text == "\346\230\237\346\234\237\344\270\200");
}

TEST_CASE("finder f27-3: [DBNum3]General reads the number out in full-width digits") {
  // Excel 16 (measured 2026-12-12): [DBNum1]'s reading with each Chinese digit written full-width
  CHECK(F(1234, "[DBNum3]General") == "１千２百３十４");
  CHECK(F(-56.789, "[DBNum3]General") == "-５十６.７８９");
  CHECK(F(100000, "[DBNum3]General") == "１十萬");
  CHECK(F(1010, "[DBNum3]General") == "１千０１十");
  CHECK(F(10, "[DBNum3]General") == "１十");
  CHECK(F(100.05, "[DBNum3]General") == "１百.０５");
  CHECK(F(12345678, "[DBNum3]General") == "１千２百３十４萬５千６百７十８");
  CHECK(F(0, "[DBNum3]General") == "０");
  CHECK(F(0.5, "[DBNum3]General") == "０.５");
  CHECK(F(1234, "[DBNum3]0") == "１２３４");
}

TEST_CASE("finder f27-4: a [DBNum] code with a percent, an exponent or a fraction is refused") {
  // Excel 16 (measured 2026-12-12)
  using yc::formula::ValidFormatCode;
  CHECK_FALSE(ValidFormatCode("[DBNum1]0%"));
  CHECK_FALSE(ValidFormatCode("[DBNum1]0.00E+00"));
  CHECK_FALSE(ValidFormatCode("[DBNum1]# ?/?"));
  CHECK(ValidFormatCode("[DBNum1]0\"%\""));
  CHECK(ValidFormatCode("[DBNum1]0\\%"));
  CHECK(ValidFormatCode("[$-404]0%"));
  CHECK(ValidFormatCode("[DBNum1]General"));
}

TEST_CASE("numfmt: a code as an Excel workbook holds it") {
  // Excel calls a whole workbook damaged for one number format code its reader doesn't take. Each line was measured
  // in Excel 16, one code a workbook (scripts/excel_opens_copy.py does it again): the code on the left is refused or
  // read as something else, the one on the right is opened. `less`: the cell shows something else there.
  struct Case {
    const char* code;
    const char* excel;
    bool less;
  };
  const Case cases[] = {
      // text that Excel's reader takes for a code goes between quotes (N and n end the workbook wherever they are)
      {"NT$ #,##0", "\"NT\"$ #,##0", false},
      {"R$ #,##0.00", "\"R\"$ #,##0.00", false},
      {"0.0 x", "0.0 \"x\"", false},
      {"#,##0 pt", "#,##0 \"pt\"", false},
      {"0 \"k\"pc", "0 \"kpc\"", false},
      {"0:00", "0\":\"00", false},
      {"/0", "\"/\"0", false},
      {"#,##0 \xE5\x85\x83", "#,##0 \"\xE5\x85\x83\"", false},
      {"yyyy\xE5\xB9\xB4m\xE6\x9C\x88" "d\xE6\x97\xA5", "yyyy\"\xE5\xB9\xB4\"m\"\xE6\x9C\x88\"d\"\xE6\x97\xA5\"", false},
      {"yyyy-mm-ddThh:mm:ss", "yyyy-mm-dd\"T\"hh:mm:ss", false},
      {"h:mm:ss1", "h:mm:ss\"1\"", false},
      {"0\xEF\xBC\x85", "0\"\xEF\xBC\x85\"", false},
      // what only YCGrid has
      {"[epoch][utc]yyyy-mm-dd hh:mm:ss.000000000", "General", true},
      {"[EPOCH]hh:mm:ss", "General", true},
      {"[mul=10000]0.0\"bp\"", "General", true},
      {"[tz=+08:00]yyyy/m/d h:mm", "yyyy/m/d h:mm", false},
      {"[utc]h:mm:ss.000", "h:mm:ss.000", false},
      {"h:mm:ss.000000", "h:mm:ss.000", true},
      {"[utc]", "General", false},
      // a modifier Excel doesn't know is left out, as it does nothing here; the last of two colors is the one shown
      {"[Purple]0.0", "0.0", false},
      {"[foo]", "General", false},
      {"[Red][Blue]0", "[Blue]0", false},
      {"[red]0;[COLOR5]-0", "[Red]0;[Color5]-0", false},
      {"0[Red]", "[Red]0", false},
      {"[\xE7\xB4\x85\xE8\x89\xB2]0", "[Red]0", false},
      {"[DBNum1][>5]0", "[>5][DBNum1]0", false},
      {"bbbb/mm", "yyyy/mm", false},
      // what has no form there is General
      {"[>0]0;[<0]-0;[=0]\"-\"", "General", true},
      {"0;0;[>5]0", "General", true},
      {"0 kg", "General", true},
      {"0.00 USD", "General", true},
      {"0General", "General", true},
      {"General General", "General", true},
      {"0%0%", "General", true},
      {"0.0E+0E+0", "General", true},
      {"0/0/0", "General", true},
      {"# ?/100000", "General", true},
      {"0/", "General", true},
      {"[h]:[mm]", "General", true},
      {"[h]:mm AM/PM", "General", true},
      {"[$-404][$-409]0", "General", true},
      {"*\xE5\x85\x83" "0", "General", true},
      {"0-0-0-0-0-0-0-0-0-0-0-0", "General", true},
      {"[>abc]0", "General", true},
      {"0E+\"x\"0", "General", true},
      {"ddd[utc]dddd", "General", true},  // (without what is left out, the two parts would be one)
      {"ddd\"\"dddd", "General", true},
      {"bbyy", "General", true},
      {"yy-mm-dd-hh-mm-ss-yy-mm-dd-hh-mm-ss-yy-mm-dd-hh", "General", true},
      {"\"" "xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" "\"0", "General", true},
      // a code Excel refuses when it is typed shows as General here too
      {"0;0;0;0;0", "General", false},
      {"@;0", "General", false},
      // what Excel writes itself stays as it is
      {"General", "General", false},
      {"0.00", "0.00", false},
      {"#,##0.00;[Red]-#,##0.00", "#,##0.00;[Red]-#,##0.00", false},
      {"#,##0_);[Red](#,##0)", "#,##0_);[Red](#,##0)", false},
      {"_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)", "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)", false},
      {"_-[$NT$-404]* #,##0.00_-;-[$NT$-404]* #,##0.00_-;_-[$NT$-404]* \"-\"??_-;_-@_-", "_-[$NT$-404]* #,##0.00_-;-[$NT$-404]* #,##0.00_-;_-[$NT$-404]* \"-\"??_-;_-@_-", false},
      {"[>=1000000]0.0,,\"M\";[>=1000]0.0,\"K\";0", "[>=1000000]0.0,,\"M\";[>=1000]0.0,\"K\";0", false},
      {"[Green]\"+\"0.00%;[Red]-0.00%;\"-\"", "[Green]\"+\"0.00%;[Red]-0.00%;\"-\"", false},
      {"0.0\"[epoch]\"", "0.0\"[epoch]\"", false},
      {"m/d/yyyy h:mm AM/PM", "m/d/yyyy h:mm AM/PM", false},
      {"[$-404]e/m/d", "[$-404]e/m/d", false},
      {"[$-F800]dddd, mmmm dd, yyyy", "[$-F800]dddd, mmmm dd, yyyy", false},
      {"[DBNum1][$-404]General", "[DBNum1][$-404]General", false},
      {"yyyy\"\xE5\xB9\xB4\"m\"\xE6\x9C\x88\"d\"\xE6\x97\xA5\"", "yyyy\"\xE5\xB9\xB4\"m\"\xE6\x9C\x88\"d\"\xE6\x97\xA5\"", false},
      {"\xE4\xB8\x8A\xE5\x8D\x88/\xE4\xB8\x8B\xE5\x8D\x88hh\"\xE6\x99\x82\"mm\"\xE5\x88\x86\"", "\xE4\xB8\x8A\xE5\x8D\x88/\xE4\xB8\x8B\xE5\x8D\x88hh\"\xE6\x99\x82\"mm\"\xE5\x88\x86\"", false},
      {"[h]:mm:ss", "[h]:mm:ss", false},
      {"mm:ss.0", "mm:ss.0", false},
      {"0.00E+00", "0.00E+00", false},
      {"##0.0E+0", "##0.0E+0", false},
      {"# ??/??", "# ??/??", false},
      {"# ?/8", "# ?/8", false},
      {"@", "@", false},
      {"0;-0;;@", "0;-0;;@", false},
      {";;;", ";;;", false},
      {"[Red]General;[Blue]-General", "[Red]General;[Blue]-General", false},
      {"(000) 000-0000", "(000) 000-0000", false},
      {"0000-0000-0000-0000", "0000-0000-0000-0000", false},
      {"\\N\\T$ 0", "\\N\\T$ 0", false},
  };
  for (const Case& c : cases) {
    INFO(c.code);
    const formula::ExcelCode x = formula::ExcelFormatCode(c.code);
    CHECK(x.code == std::string(c.excel));
    CHECK(x.less == c.less);
    CHECK(formula::ExcelFormatCode(x.code).code == x.code);
    if (x.less) continue;
    // ... and the form shows here what the code shows
    for (const double v : {1234.5678, -0.5, 0.0, 45000.75}) {
      CHECK(formula::FormatValue(Value::Number(v), x.code).text == formula::FormatValue(Value::Number(v), c.code).text);
    }
    CHECK(formula::FormatValue(Value::String("text"), x.code).text == formula::FormatValue(Value::String("text"), c.code).text);
  }
}

TEST_CASE("numfmt: a code with a decimal point and a fraction reads no digit past the numerator's") {
  // 0.0 0/0 has more digit placeholders before its slash than the numerator has: the formatter read two characters
  // past a string's end for them (a debug build's runtime ends there; a release build showed a NUL and what followed)
  for (const char* code : {"0.0 0/0", "0.00 $/u", "0.0E +00#N/A", "0.000 ?/?", "#.## #/#", "0.0 0/0E+0"}) {
    for (const double v : {1234.5678, -0.5, 0.0, 1e300}) {
      INFO(code);
      const std::string shown = F(v, code);
      CHECK(shown.find('\0') == std::string::npos);
    }
  }
}
