// SPDX-License-Identifier: Apache-2.0
// Copied cells as bytes (io/clip_bytes.h): what one YCGrid window gives another through Windows' clipboard
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "engine/document.h"
#include "io/clip_bytes.h"

#include <string>
#include <vector>

using yc::core::Rect;
using yc::engine::ClipData;
using yc::engine::PasteMode;
namespace io = yc::io;
namespace model = yc::model;

namespace {

// the copy of `rect` in `from`, as another workbook's paste reads it
ClipData Across(yctest::Doc& from, const Rect& rect, yctest::Doc& to, bool* ok = nullptr) {
  ClipData copied = from.d.Copy(from.sheet(), rect);
  copied.carry_notes = true;
  const std::string bytes = io::ClipToBytes(copied, io::ClipSourceOf(from.d.wb()));
  ClipData out;
  const bool read = io::ClipFromBytes(bytes, to.d.wb_mut().styles.mut(), &out);
  if (ok) *ok = read;
  else REQUIRE(read);
  out.src_sheet = 0;  // no sheet of this workbook
  return out;
}

// what a cell is, with its format's names in place of their numbers, which are each workbook's own
std::string Cell(yctest::Doc& t, uint32_t s, uint32_t r, uint32_t c) {
  const auto& tbl = *t.d.wb().styles;
  const yc::model::Sheet* sh = t.d.S(s);
  std::string out = t.d.GetInputText(s, r, c);
  for (const uint32_t id : {sh->GetStyle(r, c), sh->LineStyleAt(r, c)}) {
    model::Style st = tbl.Get(id);
    out += " | " + yc::engine::DisplayTextOf(t.d.GetValue(s, r, c), tbl.NumberFormat(st)) + " | " + tbl.FontName(st) + " | " + tbl.NumberFormat(st) + " | " +
           tbl.Str(st.cell_style);
    st.font_name = st.numfmt = st.cell_style = 0;
    out += " | " + std::to_string(st.Hash());
  }
  return out;
}

}  // namespace

TEST_CASE("clip bytes: a copy pasted into another workbook is what the cells hold, not what they show") {
  yctest::Doc a, b;
  const uint32_t sa = a.sheet();
  const uint32_t other = a.d.AddSheet("Other");
  a.d.SetInput(other, 0, 0, "7");
  REQUIRE(a.d.AddName("Rate", "Sheet1!$H$1"));
  a.Set("H1", "3");
  a.Set("A1", "1234.5678");
  a.d.ModifyStyle(sa, yctest::Doc::Range("A1"), [&](model::Style& x) { x.numfmt = a.d.wb_mut().styles.mut().InternString("0.00"); });
  a.Set("A2", "'0050");
  a.Set("A3", "2024-03-05");
  a.d.ModifyStyle(sa, yctest::Doc::Range("A3"), [&](model::Style& x) { x.numfmt = a.d.wb_mut().styles.mut().InternString("d-mmm"); });
  a.Set("A4", "=A1*2");
  a.Set("A5", "=Other!A1+1");
  a.Set("A6", "=Rate*2");
  a.Set("A7", "TRUE");
  a.Set("A8", "12345678901234567890");
  a.Set("A9", "=LET(x,A1,x*2)");
  a.Set("A10", "'=not a formula");
  a.Set("A11", "0.1234567");
  a.d.ModifyStyle(sa, yctest::Doc::Range("A11"), [&](model::Style& x) { x.numfmt = a.d.wb_mut().styles.mut().InternString("0.0%"); });
  a.Set("B1", "bold");
  a.d.ModifyStyle(sa, yctest::Doc::Range("B1"), [&](model::Style& x) {
    x.bold = true;
    x.font_name = a.d.wb_mut().styles.mut().InternString("Arial");
    x.font_size = 14;
    x.fill_color = 0xFFFFFF00;
  });
  a.d.Recalc();
  REQUIRE(a.T("A1") == "1234.57");
  REQUIRE(a.T("A3") == "5-Mar");

  const ClipData clip = Across(a, yctest::Doc::Range("A1:B11"), b);
  b.d.Paste(b.sheet(), 4, 3, clip);  // at D5
  b.d.Recalc();
  CHECK(b.N("D5") == 1234.5678);  // every digit, where the text gave 1234.57
  CHECK(b.T("D5") == "1234.57");  // and its format
  CHECK(b.V("D6").IsString());    // a text stays a text, where typing 0050 again made the number 50
  CHECK(b.V("D6").str() == "0050");
  CHECK(b.N("D7") == a.N("A3"));  // the date with its year, where "5-Mar" typed again is this year's
  CHECK(b.T("D7") == "5-Mar");
  CHECK(b.F("D8") == "=D5*2");    // a formula that reads its own sheet moves as a copy inside one workbook moves it
  CHECK(b.N("D8") == 2469.1356);
  CHECK(b.F("D9") == "8");        // one that reads another sheet, or a name, is the value it showed
  CHECK(b.F("D10") == "6");
  CHECK(b.V("D11").IsBool());
  CHECK(b.F("D12") == "12345678901234567890");
  CHECK(b.F("D13") == "=LET(x,D5,x*2)");  // LET's own names aren't the workbook's
  CHECK(b.V("D14").IsString());
  CHECK(b.V("D14").str() == "=not a formula");
  CHECK(b.N("D15") == 0.1234567);
  CHECK(b.T("D15") == "12.3%");
  const model::Style& st = b.d.wb().styles->Get(b.d.S(b.sheet())->GetStyle(4, 4));
  CHECK(st.bold);
  CHECK(b.d.wb().styles->FontName(st) == "Arial");
  CHECK(st.font_size == 14);
  CHECK(st.fill_color == 0xFFFFFF00);
}

TEST_CASE("clip bytes: what a copy brings besides the cells comes across as in a paste inside one workbook") {
  auto make = [](yctest::Doc& a) {
  const uint32_t sa = a.sheet();
  for (int r = 0; r < 6; ++r) {
    for (int c = 0; c < 4; ++c) a.d.SetInput(sa, static_cast<uint32_t>(r), static_cast<uint32_t>(c), std::to_string(r * 10 + c));
  }
  a.Set("E1", "=SUM($A1:D1)");
  a.Set("E2", "=A$1+$B2+C2");
  a.Set("E3", "=SUM(A:A)+SUM(2:2)");
  a.d.Merge(sa, yctest::Doc::Range("A5:B5"));
  a.d.SetColWidth(sa, 2, 2, 150);
  a.d.SetNote(sa, 0, 1, "me", "a note");
  model::Hyperlink link;
  link.address = "https://example.com/";
  link.tip = "tip";
  REQUIRE(a.d.SetHyperlink(sa, 1, 1, link));
  a.Set("C3", "rich text");
  model::RichText rt;
  rt.text = "rich text";
  rt.runs.push_back(model::RichRun{});
  model::RichRun bold;
  bold.start = 5;
  bold.bold = 1;
  bold.font = "Arial";
  rt.runs.push_back(bold);
  a.d.SetRichText(sa, 2, 2, rt);
  model::CfRule cf;
  cf.ranges = {yctest::Doc::Range("A1:D6")};
  cf.type = model::CfType::Expression;
  cf.formula1 = "$A1>20";
  cf.fmt.has_fill = true;
  cf.fmt.fill_color = 0xFFFF0000;
  cf.fmt.numfmt = "0.000";
  a.d.AddCondFormat(sa, cf);
  model::DvRule dv;
  dv.type = model::DvType::List;
  dv.formula1 = "yes,no";
  a.d.SetValidation(sa, yctest::Doc::Range("D1:D6"), dv);
  a.d.ModifyStyle(sa, yctest::Doc::Range("A1:D1"), [&](model::Style& x) {
    x.bold = true;
    x.numfmt = a.d.wb_mut().styles.mut().InternString("#,##0.00");
    x.font_name = a.d.wb_mut().styles.mut().InternString("Consolas");
  });
  a.d.Recalc();
  };
  yctest::Doc a;
  make(a);

  const Rect src = yctest::Doc::Range("A1:E6");
  for (const PasteMode mode : {PasteMode::All, PasteMode::Values, PasteMode::Formulas, PasteMode::Formats, PasteMode::ValuesAndFormats,
                               PasteMode::FormulasAndFormats, PasteMode::ColumnWidths, PasteMode::Comments, PasteMode::Validation}) {
    // inside the workbook: onto a second sheet; across: into another workbook's first, at the same cells
    yctest::Doc inside;
    make(inside);
    const uint32_t s2 = inside.d.AddSheet("Two");
    ClipData own = inside.d.Copy(inside.sheet(), src);
    own.carry_notes = true;
    inside.d.Paste(s2, 7, 2, own, mode);
    inside.d.Recalc();
    yctest::Doc across;
    const ClipData clip = Across(a, src, across);
    across.d.Paste(across.sheet(), 7, 2, clip, mode);
    across.d.Recalc();
    const yc::model::Sheet* x = inside.d.S(s2);
    const yc::model::Sheet* y = across.d.S(across.sheet());
    INFO("paste mode " << static_cast<int>(mode));
    for (uint32_t r = 7; r < 13; ++r) {
      for (uint32_t c = 2; c < 7; ++c) {
        INFO("row " << r << " column " << c);
        CHECK(Cell(inside, s2, r, c) == Cell(across, across.sheet(), r, c));
        CHECK(inside.d.GetValue(s2, r, c) == across.d.GetValue(across.sheet(), r, c));
      }
    }
    CHECK(*x->merges == *y->merges);
    CHECK(*x->notes == *y->notes);
    CHECK(*x->links == *y->links);
    CHECK(*x->rich == *y->rich);
    CHECK(x->cols->Size(4) == y->cols->Size(4));
    REQUIRE(x->cond_formats->size() == y->cond_formats->size());
    for (size_t i = 0; i < x->cond_formats->size(); ++i) {
      CHECK((*x->cond_formats)[i].ranges == (*y->cond_formats)[i].ranges);
      CHECK((*x->cond_formats)[i].formula1 == (*y->cond_formats)[i].formula1);
      CHECK((*x->cond_formats)[i].fmt == (*y->cond_formats)[i].fmt);
    }
    REQUIRE(x->validations->size() == y->validations->size());
    for (size_t i = 0; i < x->validations->size(); ++i) {
      CHECK((*x->validations)[i].ranges == (*y->validations)[i].ranges);
      CHECK((*x->validations)[i].formula1 == (*y->validations)[i].formula1);
    }
  }
}

TEST_CASE("clip bytes: whole rows and whole columns bring their sizes and formats") {
  auto make = [](yctest::Doc& a) {
    const uint32_t sa = a.sheet();
    a.Set("A1", "1");
    a.Set("C3", "x");
    a.d.SetColWidth(sa, 1, 1, 200);
    a.d.SetRowHeight(sa, 2, 2, 40);
    a.d.ModifyStyle(sa, Rect{0, 1, a.d.S(sa)->row_limit - 1, 1}, [](model::Style& x) { x.italic = true; });
    a.d.ModifyStyle(sa, Rect{2, 0, 2, yc::core::kMaxCols - 1}, [](model::Style& x) { x.bold = true; });
  };
  yctest::Doc a;
  make(a);
  const uint32_t rows = a.d.S(a.sheet())->row_limit;
  for (const Rect& src : {Rect{0, 0, rows - 1, 2}, Rect{1, 0, 3, yc::core::kMaxCols - 1}}) {
    yctest::Doc inside;
    make(inside);
    const uint32_t s2 = inside.d.AddSheet("Two");
    ClipData own = inside.d.Copy(inside.sheet(), src);
    own.carry_notes = true;
    const uint32_t r = src.r0 ? 5 : 0, c = src.c0 ? 0 : 4;
    inside.d.Paste(s2, r, c, own);
    yctest::Doc across;
    const ClipData clip = Across(a, src, across);
    CHECK(clip.area == own.area);
    CHECK(clip.cut_down == own.cut_down);
    across.d.Paste(across.sheet(), r, c, clip);
    const yc::model::Sheet* x = inside.d.S(s2);
    const yc::model::Sheet* y = across.d.S(across.sheet());
    for (uint32_t i = 0; i < 12; ++i) {
      INFO("line " << i);
      CHECK(x->cols->Size(i) == y->cols->Size(i));
      CHECK(x->rows->Size(i) == y->rows->Size(i));
      for (uint32_t j = 0; j < 12; ++j) {
        INFO("column " << j);
        CHECK(Cell(inside, s2, i, j) == Cell(across, across.sheet(), i, j));
      }
    }
  }
}

TEST_CASE("clip bytes: every way a formula is written comes back the same formula") {
  const std::vector<std::string> formulas = {
      "=A1", "=$A$1", "=A$1+$A1", "=SUM(A1:B2)", "=SUM($A1:B$2)", "=SUM(A:A)", "=SUM($B:C)", "=SUM(2:2)", "=SUM($3:4)", "=A1#", "=SUM((A1,B2))",
      "=SUM(A1:B2 B1:C3)", "=-A1%", "=+A1", "=A1^2*3/4-5&\"x\"", "=IF(A1>=1,\"a\"\"b\",\"\")", "={1,2;3,4}", "=SUM({1,2;3,\"x\"})", "=#N/A",
      "=IFERROR(1/0,#DIV/0!)", "=LET(x,A1,y,B2,x+y)", "=LAMBDA(x,x+1)(A1)", "=@A1:A3", "=TRUE", "=1E+20", "=0.1", "=\"text\"", "=A1=B1", "=A1<>B1",
      "=A1<=B1", "=VLOOKUP(A1,$C$1:$D$9,2,FALSE)", "=IF(A1,,1)", "=(A1+B1)*2", "=SUM(A1:INDEX(B:B,3))", "=OFFSET(A1,1,1)", "=INDIRECT(\"A\"&ROW())",
      "=TEXT(A1,\"yyyy-mm-dd\")", "=NoSuchName+1", "=NOSUCHFUNCTION(A1)", "=A1048576", "=XFD1", "=SUM(A1:XFD1048576)", "=R1C1", "=RC", "=C+R",
  };
  yctest::Doc a;
  for (const std::string& f : formulas) {
    INFO(f);
    for (const char* at : {"E5", "A1", "J20"}) {
      a.Set(at, f);
      const auto p = yctest::Doc::P(at);
      const std::string here = a.F(at);
      // the same cell of another workbook: the same text
      yctest::Doc b;
      b.d.Paste(b.sheet(), p.row, p.col, Across(a, Rect::Cell(p.row, p.col), b));
      CHECK(b.F(at) == here);
      // and another cell: what a paste inside the workbook makes of it there
      yctest::Doc c;
      c.d.Paste(c.sheet(), 30, 6, Across(a, Rect::Cell(p.row, p.col), c));
      a.d.Paste(a.sheet(), 30, 6, a.d.Copy(a.sheet(), Rect::Cell(p.row, p.col)));
      CHECK(c.F("G31") == a.F("G31"));
      a.d.ClearAll(a.sheet(), Rect::Cell(p.row, p.col));
      a.d.ClearAll(a.sheet(), Rect::Cell(30, 6));
    }
  }
}

TEST_CASE("clip bytes: a column of one formula is written once and read once") {
  yctest::Doc a, b;
  const uint32_t sa = a.sheet();
  for (uint32_t r = 0; r < 20000; ++r) a.d.SetInput(sa, r, 0, std::to_string(r));
  a.Set("B1", "=A1*2");
  a.d.Paste(sa, 1, 1, a.d.Copy(sa, Rect::Cell(0, 1)));
  ClipData one = a.d.Copy(sa, Rect::Cell(0, 1));
  a.d.PasteRepeated(sa, 1, 1, 19999, 1, one, PasteMode::All, false, false, yc::engine::PasteOp::None);
  a.d.Recalc();
  ClipData copied = a.d.Copy(sa, Rect{0, 0, 19999, 1});
  const std::string bytes = io::ClipToBytes(copied, io::ClipSourceOf(a.d.wb()));
  CHECK(bytes.size() < 20000 * 2 * 24);
  ClipData out;
  REQUIRE(io::ClipFromBytes(bytes, b.d.wb_mut().styles.mut(), &out));
  CHECK(out.cells[1].formula == out.cells[2 * 19999 + 1].formula);  // one formula for the column, as the copy had
  b.d.Paste(b.sheet(), 0, 0, out);
  b.d.Recalc();
  CHECK(b.N("B20000") == 19999 * 2);
  CHECK(b.F("B20000") == "=A20000*2");
}

TEST_CASE("clip bytes: damaged bytes are refused or read as a copy a paste can take, never more") {
  yctest::Doc a;
  const uint32_t sa = a.sheet();
  a.Set("A1", "1.5");
  a.Set("B1", "=A1*2");
  a.Set("A2", "text");
  a.d.SetNote(sa, 0, 0, "me", "note");
  a.d.Merge(sa, yctest::Doc::Range("A3:B3"));
  model::CfRule cf;
  cf.ranges = {yctest::Doc::Range("A1:B3")};
  cf.type = model::CfType::Expression;
  cf.formula1 = "$A1>1";
  a.d.AddCondFormat(sa, cf);
  ClipData copied = a.d.Copy(sa, yctest::Doc::Range("A1:B3"));
  copied.carry_notes = true;
  const std::string bytes = io::ClipToBytes(copied, io::ClipSourceOf(a.d.wb()));
  int read = 0;
  auto take = [&](const std::string& damaged) {
    yctest::Doc b;
    ClipData out;
    if (!io::ClipFromBytes(damaged, b.d.wb_mut().styles.mut(), &out)) {
      CHECK(out.cells.empty());
      return;
    }
    ++read;
    out.src_sheet = 0;
    b.d.Paste(b.sheet(), 2, 2, out);
    b.d.Recalc();
  };
  for (size_t n = 0; n < bytes.size(); ++n) take(bytes.substr(0, n));
  for (size_t i = 0; i < bytes.size(); ++i) {
    for (const int v : {0x00, 0xFF, 0x7F, 0x80, 0xDD, 0xDF, 0x93}) {
      std::string damaged = bytes;
      damaged[i] = static_cast<char>(v);
      take(damaged);
    }
  }
  CHECK(read > 0);
  // a later YCGrid's copy that this one can't read is refused whole: its text is pasted instead
  ClipData out;
  yctest::Doc b;
  CHECK_FALSE(io::ClipFromBytes("", b.d.wb_mut().styles.mut(), &out));
  CHECK_FALSE(io::ClipFromBytes("not a copy", b.d.wb_mut().styles.mut(), &out));
}
