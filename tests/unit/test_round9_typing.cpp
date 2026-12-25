// SPDX-License-Identifier: Apache-2.0
// Round 9 (typing, measured against Excel 16 by posting the same keys to a hidden Excel): a percent cell's automatic
// percent entry and entries that start with a sign
#include <catch2/catch_test_macros.hpp>

#include "formula/datetime.h"
#include "formula/numfmt.h"
#include "formula/parser.h"
#include "test_helpers.h"

#include <cmath>
#include <string>

namespace formula = yc::formula;

TEST_CASE("Round9: which formats make a typed number a percentage") {
  for (const char* code : {"0%", "0.00%", "0.0%;[Red]-0.0%", "#,##0.00%", "0 %", "[Red]0%", "%0", "0.0%;-0.0%;\"-\""}) {
    INFO(code);
    CHECK(formula::IsPercentFormat(code));
  }
  // a literal percent sign isn't a percent format (measured: 7 typed into 0"%" stays 7)
  for (const char* code : {"0\"%\"", "0\\%", "0.0\" pct\"", "General", "0.00", "m/d/yyyy", "@"}) {
    INFO(code);
    CHECK_FALSE(formula::IsPercentFormat(code));
  }
}

TEST_CASE("Round9: a number typed into a percent cell gets its percent sign") {
  CHECK(formula::PercentEntry("7", "0%") == "7%");
  CHECK(formula::PercentEntry(".5", "0%") == ".5%");
  CHECK(formula::PercentEntry("-5", "0%") == "-5%");
  CHECK(formula::PercentEntry("(5)", "0%") == "(5)%");
  CHECK(formula::PercentEntry("1,234.5", "0.00%") == "1,234.5%");
  CHECK(formula::PercentEntry("1e2", "0%") == "1e2%");
  // a fraction is that many percent: 1/2, with the % automatic percent entry put after it, is 0.5% (Excel 16, measured
  // by keys 2026-11-29: 0.005 in 0% and 0.00% cells); it was the text 1/2%
  CHECK(formula::PercentEntry("1/2%", "0%") == "0.5%");
  CHECK(formula::PercentEntry("3/4%", "0.00%") == "0.75%");
  CHECK(formula::PercentEntry("1/2%", "General") == "1/2%");
  // already a percentage, a formula, text, or not a percent cell: as typed
  CHECK(formula::PercentEntry("5%", "0%") == "5%");
  CHECK(formula::PercentEntry("=5", "0%") == "=5");
  CHECK(formula::PercentEntry("abc", "0%") == "abc");
  CHECK(formula::PercentEntry("5a%", "0%") == "5a%");
  CHECK(formula::PercentEntry("7", "General") == "7");
  CHECK(formula::PercentEntry("7", "0\"%\"") == "7");
  // the values the cell then holds
  yctest::Doc t;
  t.Set("A1", formula::PercentEntry("7", "0%"));
  CHECK(t.N("A1") == 0.07);
  t.Set("A2", formula::PercentEntry("12.345", "0%"));
  CHECK(std::fabs(t.N("A2") - 0.12345) < 1e-15);
}

TEST_CASE("Round9: an entry that starts with a sign is a formula unless it is an amount") {
  for (const char* text : {"+1+2", "-1-2", "+1/2", "-2^2", "+1&2", "+1=1", "+2024/1/5", "+1e3+1", "+1%+1", "+B2", "-A1"}) {
    INFO(text);
    CHECK(formula::LooksLikeFormula(text));
  }
  for (const char* text : {"-5", "+5", "+.5", "-.5", "-$5", "-5%", "- 5", "-1 1/2", "+1e3", "-1,234.5", "+", "-"}) {
    INFO(text);
    CHECK_FALSE(formula::LooksLikeFormula(text));
  }
  yctest::Doc t;
  t.Set("A1", "+1+2");
  CHECK(t.F("A1") == "=1+2");  // the + goes, as in Excel
  CHECK(t.N("A1") == 3);
  t.Set("A2", "-1-2");
  CHECK(t.F("A2") == "=-1-2");
  t.Set("A3", "-2^2");
  CHECK(t.N("A3") == 4);  // Excel negates first
  t.Set("B1", "5");
  t.Set("A4", "+B1*2");
  CHECK(t.F("A4") == "=+B1*2");  // a + before a reference stays (measured)
  CHECK(t.N("A4") == 10);
  t.Set("A5", "-5");
  CHECK(t.F("A5") == "-5");  // an amount stays a number
  CHECK(t.N("A5") == -5);
  // one that doesn't read is a formula with a problem, as typed with =: refused with the reason, for Formula AutoCorrect
  // to offer its fix (-3+ is -3, -1 2 is -12; Excel 16, measured by keys 2026-12-19, key_diff seed 15701); a script's
  // write keeps it as text, as Excel's Range.Formula does
  for (const char* text : {"-3+", "+1+", "-1)", "+(1", "-A1:", "-1 2", "+2x3", "-B2*", "-SUM(B2"}) {
    INFO(text);
    std::string err;
    CHECK_FALSE(t.d.SetInput(t.sheet(), 9, 0, text, &err, yc::engine::kSrcUser));
    CHECK_FALSE(err.empty());
    CHECK(t.d.SetInput(t.sheet(), 9, 0, text, nullptr, yc::engine::kSrcPython));
    CHECK(t.T("A10") == text);
  }
  // a lone = typed is the text = (Excel 16, measured by keys: = Enter, key_diff seed 15701 #5)
  CHECK(t.d.SetInput(t.sheet(), 10, 0, "=", nullptr, yc::engine::kSrcUser));
  CHECK(t.T("A11") == "=");
  CHECK(formula::ProposeFormulaFix("=-3+") == "=-3");
  // an = typed after the sign goes (key_diff seed 17901): +=1 is +1, =+=1 is =+1, -=2 is -2, +==1 is +1; += alone stays
  CHECK(formula::ProposeFormulaFix("=+=1") == "=+1");
  CHECK(formula::ProposeFormulaFix("=-=2") == "=-2");
  CHECK(formula::ProposeFormulaFix("=+==1") == "=+1");
  CHECK(formula::ProposeFormulaFix("=+=2*3") == "=+2*3");
  CHECK(formula::ProposeFormulaFix("=+=A1") == "=+A1");
  CHECK(formula::ProposeFormulaFix("=+=").empty());
  CHECK(formula::ProposeFormulaFix("=-1 2") == "=-12");
  CHECK(formula::ProposeFormulaFix("=+(1") == "=+(1)");
  CHECK(formula::ProposeFormulaFix("=+2x3") == "=+2*3");
  CHECK(formula::ProposeFormulaFix("=-A1:").empty());
  // letters typed after a cell no name can be (C3x reads as R1C1's C3), and a word after a parenthesis (Excel 16,
  // measured by keys 2026-12-20, key_diff seed 17101; Ctrl+' then x in D4 of a list entered =B3*C3)
  CHECK(formula::ProposeFormulaFix("=B3*C3x") == "=B3*C3");
  CHECK(formula::ProposeFormulaFix("=C3x") == "=C3");
  CHECK(formula::ProposeFormulaFix("=B3+C3x") == "=B3+C3");
  CHECK(formula::ProposeFormulaFix("=B3*C3x9") == "=B3*C3*9");
  CHECK(formula::ProposeFormulaFix("=B3*C3xy") == "=B3*CXY3");
  CHECK(formula::ProposeFormulaFix("=B3*C3q") == "=B3*CQ3");
  CHECK(formula::ProposeFormulaFix("=1+C3z") == "=1+CZ3");
  CHECK(formula::ProposeFormulaFix("=C3x*2") == "=CX3*2");
  CHECK(formula::ProposeFormulaFix("=SUM(B2:B3)x").empty());
  CHECK(formula::ProposeFormulaFix("=(B3)x").empty());
  CHECK(formula::ProposeFormulaFix("=PI()x").empty());
  CHECK(formula::ProposeFormulaFix("=(2)A1") == "=(2)*A1");
  CHECK(formula::ProposeFormulaFix("=B3*2x") == "=B3*2");
}

TEST_CASE("Round9: Formula AutoCorrect proposes Excel's corrections") {
  // Excel 16, measured by keys posted to a hidden Excel 2026-11-29: the correction its "We found a typo in your
  // formula" offers for each entry
  const std::pair<const char*, const char*> cases[] = {
      {"=12+", "=12"},
      {"=12*", "=12"},
      {"=12-", "=12"},
      {"=12^", "=12"},
      {"=12=", "=12"},
      {"=12<", "=12"},
      {"=12>", "=12"},
      {"=1/", "=1"},
      {"=A1+B1-", "=A1+B1"},
      {"=A1&", "=A1"},
      {"=A1<>", "=A1"},
      {"=A1++", "=A1"},
      {"=1+-", "=1"},
      {"=1 + ", "=1"},
      {"=+1+", "=+1"},
      {"=1+2+", "=1+2"},
      {"=1+2=", "=1+2"},
      {"=SUM(A1:B1)+", "=SUM(A1:B1)"},
      {"=2x3", "=2*3"},
      {"=2X3", "=2*3"},
      {"=2 x 3", "=2*3"},
      {"=3x", "=3"},
      {"=2x", "=2"},
      {"=A1=<B1", "=A1<=B1"},
      {"=A1=>B1", "=A1>=B1"},
      {"=1=<2", "=1<=2"},
      {"=SUM(A1:B1))", "=SUM(A1:B1)"},
      {"=1+2)", "=1+2"},
      {"=(1+2))", "=(1+2)"},
      {"=((1+2)", "=((1+2))"},
      {"=(1+2", "=(1+2)"},
      {"=2*(3+4", "=2*(3+4)"},
      {"=SUM((1+2)", "=SUM((1+2))"},
      {"=SUM(1,(2+3", "=SUM(1,(2+3))"},
      {"=SUM(A1,SUM(B1", "=SUM(A1,SUM(B1))"},
      {"=1 2", "=12"},
      {"=12 34", "=1234"},
      {"=A 1", "=A1"},
      {"=1..2", "=1.2"},
      {"=1.2.3", "=1.23"},
      {"=1A", "=A1"},
      // a digit typed before a reference goes into its row (Excel 16, measured by keys 2026-12-02)
      {"=B6*1C6", "=B6*C16"},
      {"=1B6*C6", "=B16*C6"},
      {"=SUM(B2:1B6)+12.5", "=SUM(B2:B16)+12.5"},
      {"=1AB12+1", "=AB112+1"},
      {"=(B2+1C2)*3", "=(B2+C12)*3"},
      {"=IF(1A1>2,1,0)", "=IF(A11>2,1,0)"},
      {"==1+2", "=1+2"},
      // a value against a parenthesis multiplies (Excel 16, measured by keys 2026-12-07, key_diff seed 7934)
      {"=SEQUENCE(3)5", "=SEQUENCE(3)*5"},
      {"=(1+2)5", "=(1+2)*5"},
      {"=SUM(1,2)5", "=SUM(1,2)*5"},
      {"=2(3)", "=2*(3)"},
      {"=(1)(2)", "=(1)*(2)"},
      {"=(2)A1", "=(2)*A1"},
      {"=(2)2.5", "=(2)*2.5"},
      {"=SUM((1)5)", "=SUM((1)*5)"},
  };
  for (const auto& [typed, fixed] : cases) {
    INFO(typed);
    CHECK(formula::ProposeFormulaFix(typed) == fixed);
  }
  // nothing a typo explains: Excel says what the problem is (measured) and nothing is offered
  for (const char* typed : {"=1)+2", "=1*/2", "=A1:B1:", "=-", "=(", "=SUM(", "=A1", "=SUM(A1:B1)", "=\"a+\"", "=\"open", "=1E+5",
                            "=A1 B1", "=Sheet1!A1", "=A1x2", "=A1(2)", "=(2)-5", "=(1+2) 5"}) {
    INFO(typed);
    CHECK(formula::ProposeFormulaFix(typed).empty());
  }
}

TEST_CASE("key_diff seed 17301: a lone = typed is text that F2 shows without an apostrophe") {
  // Excel 16 (measured by keys 2026-12-21): = typed in B4 is the text =, and F2, +, F2, Left points at A4 (=+A4); YCGrid
  // gave the editor '= as for a text that reads as a formula, and the entry stayed the text =+
  yctest::Doc t;
  t.Set("B4", "=");
  CHECK(t.T("B4") == "=");
  CHECK(t.d.GetInputText(t.sheet(), 3, 1) == "=");
  t.Set("B5", "'=1");
  CHECK(t.d.GetInputText(t.sheet(), 4, 1) == "'=1");  // a text that reads as a formula keeps its apostrophe
  t.Set("B6", "'==");
  CHECK(t.d.GetInputText(t.sheet(), 5, 1) == "'==");
}

TEST_CASE("key_diff seed 17301: an entry refused over an array of one cell keeps the array") {
  // Excel 16 (measured by keys 2026-12-21): -A1: typed over {=A1:A2*2} in F4 says what the problem is, and Escape leaves
  // the array; YCGrid emptied the cell before the entry was read. An entry taken still replaces it (key_diff seed 7901)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const char* bad : {"-A1:", "=A1:", "+SUM(", "=SUM(1"}) {
    INFO(bad);
    REQUIRE(t.d.SetArrayFormula(sh, yctest::Doc::Range("F4"), "A1:A2*2"));
    t.d.Recalc();
    t.d.Begin("Enter");
    std::string err;
    CHECK_FALSE(t.d.SetInput(sh, 3, 5, bad, &err));
    t.d.Commit();
    CHECK_FALSE(err.empty());
    const yc::model::SpillRange* sp = t.d.wb().SheetById(sh)->SpillAt(3, 5, nullptr, nullptr);
    REQUIRE(sp);
    CHECK(sp->cse);
    CHECK(t.F("F4") == "=A1:A2*2");
  }
  REQUIRE(t.Set("F4", "7"));
  CHECK(t.d.wb().SheetById(sh)->SpillAt(3, 5, nullptr, nullptr) == nullptr);
  CHECK(t.N("F4") == 7);
}

TEST_CASE("key_diff seed 17901: a plus written against a number is part of it, and signs alone are text") {
  // Excel 16, measured by keys 2026-12-21
  yctest::Doc t;
  const std::pair<const char*, const char*> typed[] = {
      {"=+1", "=1"}, {"++1", "=+1"}, {"+++1", "=++1"}, {"-+1", "=-1"}, {"-++1", "=-+1"}, {"=1++1", "=1+1"},
      {"=2*+3", "=2*3"}, {"=SUM(+1)", "=SUM(1)"}, {"=+1.5", "=1.5"}, {"=1-+1", "=1-1"}, {"+(+1)", "=+(1)"},
      {"=+1%", "=1%"}, {"=-+1%", "=-1%"}, {"=1+(+2)*+3", "=1+(2)*3"},
      // a plus before anything else stays
      {"=+A1", "=+A1"}, {"=+(1)", "=+(1)"}, {"=+\"a\"", "=+\"a\""}, {"=+TRUE", "=+TRUE"}, {"++A1", "=++A1"},
      {"+-1", "=+-1"}, {"--1", "=--1"}};
  for (const auto& [in, want] : typed) {
    INFO(in);
    t.Set("C3", in);
    CHECK(t.F("C3") == want);
  }
  for (const char* text : {"--", "---", "++", "+++"}) {
    INFO(text);
    CHECK_FALSE(formula::LooksLikeFormula(text));
    t.Set("C4", text);
    CHECK(t.T("C4") == text);
  }
  for (const char* text : {"+-", "-+", "+--", "-+-"}) {
    INFO(text);
    CHECK(formula::LooksLikeFormula(text));
  }
}

TEST_CASE("Typing: half-width katakana and other text with a full-width letter's first bytes stays text") {
  // "\uff83\uff7d\uff84" (a Japanese name in half-width katakana) written into a cell ended the program: the date
  // reader folds full-width letters and read the folded text again, and these have the same first bytes, are not
  // folded, and went round without an end (found by yc_open_fuzz in the AddressSanitizer build)
  yctest::Doc t;
  for (const char* text : {"\357\276\203\357\275\275\357\276\204", "\357\275\245", "\357\275\237", "\357\275\261\357\274\221", "abc\357\274",
                           "\357\275\261 2026/1/5", "\357\274\200"}) {
    INFO(text);
    t.Set("A1", text);
    CHECK(t.V("A1").IsString());
    CHECK(t.T("A1") == text);
    double serial = 0;
    CHECK_FALSE(formula::ParseDateText(text, &serial));
  }
  CHECK(t.Eval("DATEVALUE(\"\357\276\203\357\275\275\357\276\204\")") == "#VALUE!");
  CHECK(t.Eval("TIMEVALUE(\"\357\275\261\357\274\231\357\274\232\357\274\223\357\274\220\")") == "#VALUE!");
  // the full-width dates and times beside them are still read
  CHECK(t.Eval("DATEVALUE(\"\357\274\222\357\274\220\357\274\222\357\274\226/1/5\")") == t.Eval("DATEVALUE(\"2026/1/5\")"));
  CHECK(t.Eval("TIMEVALUE(\"\357\274\231\357\274\232\357\274\223\357\274\220\")") == t.Eval("TIMEVALUE(\"9:30\")"));
}
