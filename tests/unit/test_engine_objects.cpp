// SPDX-License-Identifier: Apache-2.0
// Document operations behind the object model and the ribbon that had no unit test: sheets hidden and shown, controls,
// charts and panels updated and deleted, names added and deleted, table rows and columns inserted and deleted; and
// formula pieces: number format sections, conditions and colors, INDIRECT, MATCH, the coercions between types.
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "engine/engine.h"
#include "engine/rule_eval.h"
#include "formula/numfmt.h"

#include <atomic>
#include <memory>

using yc::core::Rect;
namespace engine = yc::engine;
namespace model = yc::model;
namespace formula = yc::formula;

namespace {
Rect R(const char* a1) {
  Rect r;
  yc::core::ParseRectA1(a1, &r);
  return r;
}
std::string F(double v, const char* code) { return formula::FormatValue(yc::core::Value::Number(v), code).text; }
uint32_t Color(double v, const char* code) { return formula::FormatValue(yc::core::Value::Number(v), code).color; }
}  // namespace

TEST_CASE("Sheets hidden and shown; at least one stays visible") {
  yctest::Doc t;
  const uint32_t s1 = t.sheet(), s2 = t.d.AddSheet("Two");
  t.d.SetSheetVisible(s2, false);
  CHECK_FALSE(t.d.S(s2)->visible);
  t.d.SetSheetVisible(s1, false);  // the last visible one: refused
  CHECK(t.d.S(s1)->visible);
  t.d.SetSheetVisible(s2, true);
  CHECK(t.d.S(s2)->visible);
  t.d.SetSheetVisible(999999, false);  // no such sheet: nothing happens
  t.d.wb_mut().protect_structure = true;
  t.d.SetSheetVisible(s2, false);  // a protected structure keeps it
  CHECK(t.d.S(s2)->visible);
}

TEST_CASE("Controls, charts and panels are updated and deleted") {
  yctest::Doc t;
  model::Control c;
  c.caption = "Go";
  const uint32_t id = t.d.AddControl(t.sheet(), c);
  REQUIRE(id);
  CHECK((*t.d.S(t.sheet())->controls)[0].name == "CommandButton1");
  CHECK(t.d.UpdateControl(t.sheet(), id, [](model::Control& x) {
    x.caption = "Run";
    x.width = 100;
  }));
  CHECK((*t.d.S(t.sheet())->controls)[0].caption == "Run");
  CHECK_FALSE(t.d.UpdateControl(t.sheet(), id + 100, [](model::Control&) {}));
  CHECK(t.d.DeleteControl(t.sheet(), id));
  CHECK(t.d.S(t.sheet())->controls->empty());
  CHECK_FALSE(t.d.DeleteControl(t.sheet(), id));
  model::ChartObj ch;
  ch.title = "Px";
  const uint32_t cid = t.d.AddChart(t.sheet(), ch);
  REQUIRE(cid);
  CHECK(t.d.UpdateChart(t.sheet(), cid, [](model::ChartObj& x) { x.title = "Price"; }));
  CHECK((*t.d.S(t.sheet())->charts)[0].title == "Price");
  CHECK_FALSE(t.d.UpdateChart(t.sheet(), cid + 7, [](model::ChartObj&) {}));
  CHECK(t.d.DeleteChart(t.sheet(), cid));
  CHECK(t.d.S(t.sheet())->charts->empty());
  model::Panel p;
  p.name = "Orders";
  p.caption = "Orders";
  t.d.UpsertPanel(p);
  REQUIRE(t.d.wb().panels->size() == 1);
  CHECK(t.d.UpdatePanel("Orders", [](model::Panel& x) { x.caption = "Order entry"; }));
  CHECK((*t.d.wb().panels)[0].caption == "Order entry");
  CHECK_FALSE(t.d.UpdatePanel("Nope", [](model::Panel&) {}));
  p.dock = "left";
  t.d.UpsertPanel(p);  // the same name replaces it
  REQUIRE(t.d.wb().panels->size() == 1);
  CHECK((*t.d.wb().panels)[0].dock == "left");
  CHECK(t.d.DeletePanel("Orders"));
  CHECK(t.d.wb().panels->empty());
  CHECK_FALSE(t.d.DeletePanel("Orders"));
}

TEST_CASE("Names added and deleted, workbook and sheet scope") {
  yctest::Doc t;
  t.Set("A1", "4");
  std::string err;
  REQUIRE(t.d.AddName("Qty", "=Sheet1!$A$1", -1, &err));
  t.Set("B1", "=Qty*2");
  CHECK(t.N("B1") == 8);
  CHECK_FALSE(t.d.AddName("1bad", "=1", -1, &err));  // not a valid name
  CHECK_FALSE(err.empty());
  REQUIRE(t.d.AddName("Qty", "=10", static_cast<int32_t>(t.sheet()), &err));  // the sheet's own Qty wins on its sheet
  t.d.Recalc();
  CHECK(t.N("B1") == 20);
  CHECK(t.d.DeleteName("Qty", static_cast<int32_t>(t.sheet())));
  t.d.Recalc();
  CHECK(t.N("B1") == 8);
  CHECK(t.d.DeleteName("qty"));
  t.d.Recalc();
  CHECK(t.T("B1") == "#NAME?");
  CHECK_FALSE(t.d.DeleteName("Qty"));
}

TEST_CASE("Table rows and columns inserted and deleted keep the table whole") {
  yctest::Doc t;
  t.Set("A1", "Sym");
  t.Set("B1", "Qty");
  t.Set("A2", "TXF");
  t.Set("B2", "1");
  t.Set("A3", "MXF");
  t.Set("B3", "2");
  t.Set("D1", "beside");
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), R("A1:B3"), true, "TableStyleMedium2", &err);
  REQUIRE(id);
  auto table = [&]() { return (*t.d.S(t.sheet())->tables)[0]; };
  REQUIRE(t.d.TableInsertRow(t.sheet(), id, 0));  // above the first data row
  CHECK(table().range == R("A1:B4"));
  CHECK(t.V("A2").IsEmpty());
  CHECK(t.T("A3") == "TXF");
  CHECK(t.T("D1") == "beside");  // only the table's columns shift
  REQUIRE(t.d.TableInsertRow(t.sheet(), id, -1));  // at the end
  CHECK(table().range == R("A1:B5"));
  REQUIRE(t.d.TableInsertColumn(t.sheet(), id, 1));  // between Sym and Qty
  CHECK(table().range == R("A1:C5"));
  REQUIRE(table().columns.size() == 3);
  CHECK(table().columns[0].name == "Sym");
  CHECK(table().columns[2].name == "Qty");
  CHECK_FALSE(table().columns[1].name.empty());  // a new header (Column1)
  REQUIRE(t.d.TableInsertColumn(t.sheet(), id, -1));
  CHECK(table().range == R("A1:D5"));
  REQUIRE(t.d.TableDeleteColumn(t.sheet(), id, 1));
  CHECK(table().range == R("A1:C5"));
  CHECK(table().columns[1].name == "Qty");
  CHECK(t.T("B4") == "2");
  CHECK_FALSE(t.d.TableInsertRow(t.sheet(), id + 50, 0));
  CHECK_FALSE(t.d.TableDeleteColumn(t.sheet(), id, 99));
}

TEST_CASE("macro_diff seed 620: deleting a table's only column deletes its cells and the table (Excel 16, measured 2026-12-15)") {
  yctest::Doc t;
  for (const char* a : {"A1", "A2", "A3"}) t.Set(a, a);
  t.Set("B1", "beside");
  t.Set("B2", "7");
  std::string err;
  const uint32_t id = t.d.AddTable(t.sheet(), yctest::Doc::Range("A1:A3"), true, "TableStyleMedium2", &err);
  REQUIRE(id != 0);
  REQUIRE(t.d.TableDeleteColumn(t.sheet(), id, 0));
  CHECK(t.d.S(t.sheet())->tables->empty());
  CHECK(t.T("A1") == "beside");  // the cells beside it moved left
  CHECK(t.T("A2") == "7");
  CHECK(t.T("A3").empty());
}

TEST_CASE("The engine's user commands, publish interval and Call") {
  engine::Engine eng(model::Workbook::NewDefault("Sheet"));
  eng.Start();
  const uint32_t sheet = eng.Current()->wb.sheets[0]->id;
  eng.SetPublishInterval(0);
  CHECK(eng.PublishInterval() == 0);
  eng.PostUser("Typing", [sheet](engine::Document& d) { d.SetInput(sheet, 0, 0, "5"); });
  eng.Sync();
  const auto snap = eng.Current();
  CHECK(snap->wb.sheets[0]->GetValue(0, 0).AsDouble() == 5);
  CHECK(snap->can_undo);
  CHECK(snap->undo_label == "Typing");  // a user command is one named undo step
  CHECK(eng.Call([](engine::Document& d) { return d.Undo(); }));
  eng.Sync();
  CHECK(eng.Current()->wb.sheets[0]->GetValue(0, 0).IsEmpty());
  eng.SetPublishInterval(100);
  eng.Stop();
}

TEST_CASE("The version a command started from lives until the command ends, whatever the undo list drops") {
  engine::Engine eng(model::Workbook::NewDefault("Sheet"));
  eng.Start();
  const uint32_t first = eng.Current()->wb.sheets[0]->id;
  std::weak_ptr<const model::Sheet> held;
  size_t steps = 0;
  const bool alive = eng.Call([&](engine::Document& d) {
    // two steps: the second, on another sheet and taken back with its whole version, is then the only other owner
    // of the first sheet as it is now
    d.Begin("Typing");
    d.SetInput(first, 0, 0, "1");
    d.Commit();
    const uint32_t second = d.AddSheet("Other");
    d.Begin("Insert");
    d.InsertRows(second, 0, 1);
    d.Commit();
    steps = d.UndoDepth();
    held = d.wb().sheets[0].share();
    const model::Sheet* s = d.S(first);
    // a script's write: the sheet is copied for it and the steps go, and with them the sheet's last owner
    d.SetValue(first, 1, 0, yc::core::Value::Number(2), engine::kSrcPython);
    engine::WaitForReleases();
    return !held.expired() && s->GetValue(0, 0).AsDouble() == 1;
  });
  CHECK(steps >= 1);
  CHECK(alive);
  eng.Sync();
  engine::WaitForReleases();
  CHECK(held.expired());  // and is freed once it has
  eng.Stop();
}

TEST_CASE("Number formats: conditions, colors, sections and text") {
  CHECK(F(150, "[>100]\"big\";[<=100]\"small\"") == "big");  // conditions pick the section
  CHECK(F(50, "[>100]\"big\";[<=100]\"small\"") == "small");
  CHECK(F(5, "[<0]\"neg\";[=5]\"five\";0") == "five");
  CHECK(F(7, "[>=10]0.0;0") == "7");
  CHECK(F(-3, "0;[Red]-0") == "-3");
  CHECK(Color(-3, "0;[Red]-0") != 0);  // a color for the negative section
  CHECK(Color(3, "0;[Red]-0") == 0);
  CHECK(Color(1, "[Blue]0") != Color(1, "[Green]0"));
  CHECK(Color(1, "[Color10]0") != 0);
  CHECK(Color(1, "[Magenta]0") != 0);
  CHECK(F(1234.5, "#,##0.00;(#,##0.00);\"zero\"") == "1,234.50");
  CHECK(F(-1234.5, "#,##0.00;(#,##0.00);\"zero\"") == "(1,234.50)");
  CHECK(F(0, "#,##0.00;(#,##0.00);\"zero\"") == "zero");
  CHECK(formula::FormatValue(yc::core::Value::String("abc"), "0;-0;0;\"<\"@\">\"").text == "<abc>");  // the text section
  CHECK(formula::FormatValue(yc::core::Value::String("abc"), "0.00").text == "abc");
  CHECK(F(0.125, "0.0%") == "12.5%");
  CHECK(F(1234567, "#,##0,\"K\"") == "1,235K");  // a comma at the end divides by 1000
  CHECK(F(1234567, "0.0,,\"M\"") == "1.2M");
  CHECK(F(3.5, "# ?/?") == "3 1/2");
  CHECK(F(12345.678, "0.00E+00") == "1.23E+04");
  CHECK(F(5, "000") == "005");
  CHECK(F(1.5, "\"$\"* #0.00").find("1.50") != std::string::npos);
  CHECK(F(46331.75, "yyyy-mm-dd hh:mm") == "2026-11-05 18:00");
  CHECK(F(46331.75, "ddd, mmm d") == "Thu, Nov 5");
  CHECK(F(46331.75, "dddd mmmm yy") == "Thursday November 26");
  CHECK(F(46331.75, "h:mm AM/PM") == "6:00 PM");
  CHECK(F(46331.0, "h:mm a/p") == "12:00 a");  // the marker in the code's case (Excel)
  CHECK(F(46331.75, "h:mm A/P") == "6:00 P");
  CHECK(F(46331.75, "h:mm am/pm") == "6:00 pm");
  CHECK(F(46331.25, "hh AM/PM") == "06 AM");
  CHECK(F(1.5, "[h]:mm") == "36:00");  // elapsed hours past 24
  CHECK(F(0.000694444444, "[mm]:ss") == "01:00");
  CHECK(F(0.5, "hh:mm:ss.00") == "12:00:00.00");
}

TEST_CASE("INDIRECT and MATCH in their less common forms") {
  yctest::Doc t;
  const uint32_t s2 = t.d.AddSheet("Data Sheet");
  t.d.SetInput(s2, 1, 2, "42");  // 'Data Sheet'!C2
  t.Set("A1", "1");
  t.Set("A2", "3");
  t.Set("A3", "5");
  t.Set("B1", "apple");
  t.Set("B2", "banana");
  t.Set("B3", "cherry");
  CHECK(t.Eval("INDIRECT(\"'Data Sheet'!C2\")") == "42");
  CHECK(t.Eval("INDIRECT(\"R2C3\",FALSE)") == "0");  // R1C1 on this sheet: C2 is empty
  CHECK(t.Eval("INDIRECT(\"'Data Sheet'!R2C3\",FALSE)") == "42");
  CHECK(t.Eval("SUM(INDIRECT(\"A1:A3\"))") == "9");
  CHECK(t.Eval("SUM(INDIRECT(\"A:A\"))") == "9");
  CHECK(t.Eval("INDIRECT(\"nonsense!!\")") == "#REF!");
  CHECK(t.Eval("INDIRECT(\"'No Such'!A1\")") == "#REF!");
  CHECK(t.Eval("MATCH(4,A1:A3,1)") == "2");     // the largest value <= 4 (ascending)
  CHECK(t.Eval("MATCH(4,A1:A3)") == "2");
  CHECK(t.Eval("MATCH(0,A1:A3,1)") == "#N/A");
  CHECK(t.Eval("MATCH(\"b*\",B1:B3,0)") == "2");  // wildcards with an exact match
  CHECK(t.Eval("MATCH(\"?herry\",B1:B3,0)") == "3");
  CHECK(t.Eval("MATCH(\"BANANA\",B1:B3,0)") == "2");  // any case
  t.Set("C1", "9");
  t.Set("C2", "6");
  t.Set("C3", "2");
  CHECK(t.Eval("MATCH(5,C1:C3,-1)") == "2");  // the smallest value >= 5 (descending)
  CHECK(t.Eval("MATCH(10,C1:C3,-1)") == "#N/A");
  CHECK(t.Eval("MATCH(3,A1:C1,0)") == "#N/A");  // across a row
  CHECK(t.Eval("MATCH(\"apple\",B1:B3,0)") == "1");
  CHECK(t.Eval("ROWS(A1:C3)") == "3");
  CHECK(t.Eval("COLUMNS(A1:C3)") == "3");
  CHECK(t.Eval("ROWS({1,2;3,4;5,6})") == "3");
  CHECK(t.Eval("COLUMNS(5)") == "1");
}

TEST_CASE("Coercions between text, numbers, booleans and arrays") {
  yctest::Doc t;
  t.Set("A1", "TRUE");
  t.Set("A2", "'5");  // text that looks like a number
  t.Set("A3", "x");
  CHECK(t.Eval("IF(\"TRUE\",1,2)") == "1");
  CHECK(t.Eval("IF(\"false\",1,2)") == "2");
  CHECK(t.Eval("IF(\"maybe\",1,2)") == "#VALUE!");
  CHECK(t.Eval("IF(0.5,1,2)") == "1");
  CHECK(t.Eval("AND(A1,1)") == "TRUE");
  CHECK(t.Eval("NOT(\"x\")") == "#VALUE!");
  CHECK(t.Eval("A2+1") == "6");          // text in a cell is read as a number in arithmetic
  CHECK(t.Eval("A3+1") == "#VALUE!");
  CHECK(t.Eval("TRUE+TRUE") == "2");
  CHECK(t.Eval("\"1/2/2026\"+0") == std::to_string(46023 + 1));  // a date in text
  CHECK(t.Eval("-\"3\"") == "-3");
  CHECK(t.Eval("\"a\"&TRUE&1.5") == "aTRUE1.5");
  CHECK(t.Eval("\"x\"&1/0") == "#DIV/0!");
  CHECK(t.Eval("SUM({1,2,3}*2)") == "12");    // an operation over an array
  CHECK(t.Eval("SUM({1,2,3}+{10;20})") == "102");  // a row and a column broadcast to 2 x 3
  CHECK(t.Eval("SUM(-{1,2})") == "-3");
  CHECK(t.Eval("SUM(({1,2,3}>1)*1)") == "2");
  CHECK(t.Eval("SUM(IFERROR(1/{0,1,2},0))") == "1.5");
  CHECK(t.Eval("{1,2}=\"1\"") == "FALSE");    // a number never equals text
  CHECK(t.Eval("\"b\">\"a\"") == "TRUE");
  CHECK(t.Eval("\"a\"<1") == "FALSE");          // text sorts after numbers
  CHECK(t.Eval("TRUE>\"z\"") == "TRUE");         // and booleans after text
  CHECK(t.Eval("#N/A=1") == "#N/A");
  CHECK(t.Eval("1%") == "0.01");
  CHECK(t.Eval("(1+2)%") == "0.03");
}

TEST_CASE("Renaming a sheet rewrites the references kept as text: names, chart series, rules and validation lists") {
  yctest::Doc t;
  const uint32_t data = t.d.AddSheet("Data");
  t.Set("A1", "1", data);
  t.Set("A2", "2", data);
  std::string err;
  REQUIRE(t.d.AddName("Nums", "=Data!$A$1:$A$2", -1, &err));
  const std::string first = t.d.S(t.sheet())->name;  // "Sheet1" in English
  REQUIRE(t.d.AddName("Other", "='" + first + "'!$B$1", -1, &err));
  model::ChartObj ch;
  model::ChartSeries se;
  se.values = "Data!$A$1:$A$2";
  ch.series.push_back(se);
  ch.source = "Data!$A$1:$A$2";
  t.d.AddChart(t.sheet(), ch);
  model::CfRule cf;
  cf.ranges.push_back(R("C1:C2"));
  cf.type = model::CfType::Expression;
  cf.formula1 = "C1>Data!$A$1";
  t.d.AddCondFormat(t.sheet(), cf);
  model::DvRule list;
  list.ranges.push_back(R("D1"));
  list.type = model::DvType::List;
  list.formula1 = "=Data!$A$1:$A$2";
  t.d.SetValidation(t.sheet(), R("D1"), list);
  model::DvRule words = list;
  words.ranges = {R("D2")};
  words.formula1 = "Data,Other";  // a list of values, not a reference: kept as typed
  t.d.SetValidation(t.sheet(), R("D2"), words);
  t.Set("E1", "=SUM(Nums)");
  REQUIRE(t.N("E1") == 3);

  REQUIRE(t.d.RenameSheet(data, "Quotes 2026", &err));
  const auto& names = *t.d.wb().names;
  auto refers = [&](const char* n) {
    for (const auto& x : names) {
      if (x.name == n) return x.refers_to;
    }
    return std::string("?");
  };
  CHECK(refers("Nums").find("'Quotes 2026'!$A$1:$A$2") != std::string::npos);
  CHECK(refers("Nums").find("Data") == std::string::npos);
  CHECK(refers("Other").find("!$B$1") != std::string::npos);  // names of other sheets keep their text
  const auto& chart = t.d.S(t.sheet())->charts->front();
  CHECK(chart.series[0].values == "'Quotes 2026'!$A$1:$A$2");
  CHECK(chart.source == "'Quotes 2026'!$A$1:$A$2");
  CHECK(t.d.S(t.sheet())->cond_formats->front().formula1 == "C1>'Quotes 2026'!$A$1");
  std::string f1, f2;
  for (const auto& dv : *t.d.S(t.sheet())->validations) {
    if (dv.ranges.front() == R("D1")) f1 = dv.formula1;
    if (dv.ranges.front() == R("D2")) f2 = dv.formula1;
  }
  CHECK(f1 == "='Quotes 2026'!$A$1:$A$2");
  CHECK(f2 == "Data,Other");
  t.Set("A1", "10", data);
  CHECK(t.N("E1") == 12);  // the name still refers to the cells
}

TEST_CASE("A chart's texts linked to cells follow them as its ranges do: inserts, renames, moves, a copied sheet") {
  yctest::Doc t;
  const uint32_t sh = t.d.AddSheet("Data");
  t.Set("A1", "Price", sh);
  t.Set("A2", "1", sh);
  t.Set("A3", "2", sh);
  model::ChartObj ch;
  ch.title = "=Data!$C$1";
  ch.val_axis.title = "=Data!$C$2";
  model::ChartSeries se;
  se.name = "=Data!$A$1";
  se.values = "Data!$A$2:$A$3";
  se.err_plus = "Data!$B$2:$B$3";
  model::ChartPointFormat pf;
  pf.label_text = "=Data!$D$1";
  se.points.push_back(pf);
  model::ChartSeries plain;
  plain.name = "A1";  // a typed name, not a reference: kept as typed
  plain.values = "Data!$A$2:$A$3";
  ch.series = {se, plain};
  t.d.AddChart(sh, ch);
  auto chart = [&](uint32_t sheet) { return t.d.S(sheet)->charts->front(); };
  // rows inserted above (Excel 16: =SERIES(Data!$A$2,,Data!$A$3:$A$4,1))
  t.d.InsertRows(sh, 0, 1);
  CHECK(chart(sh).series[0].name == "=Data!$A$2");
  CHECK(chart(sh).series[0].values == "Data!$A$3:$A$4");
  CHECK(chart(sh).series[0].err_plus == "Data!$B$3:$B$4");
  CHECK(chart(sh).series[0].points[0].label_text == "=Data!$D$2");
  CHECK(chart(sh).title == "=Data!$C$2");
  CHECK(chart(sh).val_axis.title == "=Data!$C$3");
  CHECK(chart(sh).series[1].name == "A1");
  // the sheet renamed
  std::string err;
  REQUIRE(t.d.RenameSheet(sh, "Quotes", &err));
  CHECK(chart(sh).series[0].name == "=Quotes!$A$2");
  CHECK(chart(sh).title == "=Quotes!$C$2");
  // the name's cell moved (cut and paste)
  REQUIRE(t.d.MoveCells(sh, Rect::Cell(1, 0), sh, 9, 5));
  CHECK(chart(sh).series[0].name == "=Quotes!$F$10");
  // a copy of the sheet: its chart shows the copy's cells
  const uint32_t cp = t.d.CopySheet(sh, -1);
  REQUIRE(cp);
  const std::string cn = t.d.S(cp)->name;
  CHECK(chart(cp).series[0].name == "='" + cn + "'!$F$10");
  CHECK(chart(cp).series[0].values == "'" + cn + "'!$A$3:$A$4");
  CHECK(chart(sh).series[0].values == "Quotes!$A$3:$A$4");
}

TEST_CASE("A copied sheet's table formulas, controls, rules and validation point at the copy (Excel 16, measured)") {
  yctest::Doc t;
  const uint32_t sh = t.d.AddSheet("S");
  auto set = [&](uint32_t sheet, uint32_t r, uint32_t c, const char* v) { t.d.SetInput(sheet, r, c, v); };
  set(sh, 0, 0, "k"), set(sh, 0, 1, "v"), set(sh, 1, 0, "a"), set(sh, 1, 1, "1"), set(sh, 2, 0, "b"), set(sh, 2, 1, "2");
  REQUIRE(t.d.AddTable(sh, Rect{0, 0, 2, 1}, true, "TableStyleMedium2"));
  const std::string table = t.d.S(sh)->tables->front().name;
  set(sh, 0, 3, ("=SUM(" + table + "[v])").c_str());  // D1
  model::Control box;
  box.kind = model::ControlKind::CheckBox;
  box.form = true;
  box.linked_cell = "S!$F$2";
  t.d.AddControl(sh, box);
  model::CfRule cf;
  cf.type = model::CfType::Expression;
  cf.ranges = {Rect{0, 7, 2, 7}};
  cf.formula1 = "S!$B1>1";
  t.d.AddCondFormat(sh, cf);
  model::DvRule dv;
  dv.type = model::DvType::List;
  dv.formula1 = "=S!$A$2:$A$3";
  dv.ranges = {Rect::Cell(0, 6)};
  t.d.SetValidation(sh, dv.ranges[0], dv);
  const uint32_t cp = t.d.CopySheet(sh, -1);
  REQUIRE(cp);
  const model::Sheet* c = t.d.S(cp);
  const std::string copy_table = c->tables->front().name;
  REQUIRE(copy_table != table);
  // the copy's formula sums the copy's table (Excel: =SUM(Table1_2[v]) there); it summed the source's
  CHECK(t.d.GetFormulaA1(cp, 0, 3) == "=SUM(" + copy_table + "[v])");
  CHECK(t.d.GetFormulaA1(sh, 0, 3) == "=SUM(" + table + "[v])");
  t.d.SetInput(cp, 1, 1, "10");
  t.d.Recalc();
  CHECK(t.d.S(cp)->GetValue(0, 3).AsDouble() == 12);
  CHECK(t.d.S(sh)->GetValue(0, 3).AsDouble() == 3);
  // a control's linked cell: 'S (2)'!$F$2; a rule and a validation name no sheet then (=$B1>1, =$A$2:$A$3)
  c = t.d.S(cp);
  CHECK(c->controls->front().linked_cell == "'" + c->name + "'!$F$2");
  CHECK(c->cond_formats->front().formula1 == "$B1>1");
  CHECK(c->validations->front().formula1 == "=$A$2:$A$3");
  CHECK(t.d.S(sh)->controls->front().linked_cell == "S!$F$2");
  CHECK(t.d.S(sh)->cond_formats->front().formula1 == "S!$B1>1");
}

TEST_CASE("A control's linked cell and list range follow their cells: inserts, deletes, renames and moves") {
  yctest::Doc t;
  const uint32_t sh = t.d.AddSheet("Data");
  const uint32_t other = t.sheet();
  model::Control box;
  box.kind = model::ControlKind::CheckBox;
  box.form = true;
  box.linked_cell = "$A$5";
  t.d.AddControl(sh, box);
  model::Control list;
  list.kind = model::ControlKind::ComboBox;
  list.form = true;
  list.list_fill_range = "$B$1:$B$3";
  list.linked_cell = "Data!$C$1";
  t.d.AddControl(other, list);
  auto ctl = [&](uint32_t sheet) { return t.d.S(sheet)->controls->front(); };
  t.d.InsertRows(sh, 0, 1);  // Excel 16: LinkedCell $A$6
  CHECK(ctl(sh).linked_cell == "$A$6");
  CHECK(ctl(other).linked_cell == "Data!$C$2");     // a link to the sheet that moved
  CHECK(ctl(other).list_fill_range == "$B$1:$B$3");  // its own sheet didn't
  t.d.InsertRows(other, 0, 2);
  CHECK(ctl(other).list_fill_range == "$B$3:$B$5");
  std::string err;
  REQUIRE(t.d.RenameSheet(sh, "Inputs", &err));
  CHECK(ctl(other).linked_cell == "Inputs!$C$2");
  REQUIRE(t.d.MoveCells(sh, Rect::Cell(5, 0), sh, 9, 3));  // the linked cell cut and pasted
  CHECK(ctl(sh).linked_cell == "$D$10");
  t.d.DeleteCols(sh, 3, 1);
  CHECK(ctl(sh).linked_cell == "#REF!");
}

TEST_CASE("Data labels from cells, bubble sizes and a sparkline's date axis follow their cells") {
  yctest::Doc t;
  const uint32_t sh = t.d.AddSheet("Data");
  model::ChartObj ch;
  model::ChartSeries se;
  se.values = "Data!$A$2:$A$4";
  se.label_range = "Data!$C$2:$C$4";
  se.bubble_sizes = "Data!$D$2:$D$4";
  ch.series = {se};
  t.d.AddChart(sh, ch);
  model::SparklineGroup g;
  g.items.push_back(model::Sparkline{0, 7, sh, Rect{1, 0, 3, 0}});
  g.date_range = "$E$2:$E$4";
  t.d.AddSparklineGroup(sh, g);
  t.d.InsertRows(sh, 0, 1);
  const auto& c = t.d.S(sh)->charts->front().series[0];
  CHECK(c.values == "Data!$A$3:$A$5");
  CHECK(c.label_range == "Data!$C$3:$C$5");
  CHECK(c.bubble_sizes == "Data!$D$3:$D$5");
  CHECK(t.d.S(sh)->sparklines->front().date_range == "$E$3:$E$5");
  REQUIRE(t.d.MoveCells(sh, Rect{2, 4, 4, 4}, sh, 2, 6));  // the dates cut to G3:G5
  CHECK(t.d.S(sh)->sparklines->front().date_range == "$G$3:$G$5");
}

TEST_CASE("A Solver model's cells follow inserts, renames and moves, as Excel's solver_* names do") {
  yctest::Doc t;
  const uint32_t sh = t.d.AddSheet("Model");
  model::SolverModel m;
  m.defined = true;
  m.objective = "$D$10";
  m.changing = "$B$2:$B$5,$C$7";
  m.constraints.push_back(model::SolverConstraint{"$B$2:$B$5", 1, "$E$1"});
  m.constraints.push_back(model::SolverConstraint{"$C$7", 3, "10"});
  t.d.SetSolverModel(sh, m);
  t.d.InsertRows(sh, 0, 2);
  const model::SolverModel& a = *t.d.S(sh)->solver;
  CHECK(a.objective == "$D$12");
  CHECK(a.changing == "$B$4:$B$7,$C$9");
  CHECK(a.constraints[0].ref == "$B$4:$B$7");
  CHECK(a.constraints[0].rhs == "$E$3");
  CHECK(a.constraints[1].rhs == "10");
  t.d.InsertCols(sh, 0, 1);
  CHECK(t.d.S(sh)->solver->objective == "$E$12");
  REQUIRE(t.d.MoveCells(sh, Rect::Cell(11, 4), sh, 0, 9));  // the objective cut to J1
  CHECK(t.d.S(sh)->solver->objective == "$J$1");
}

TEST_CASE("A scenario's changing cells move with inserted and deleted rows and columns, as Excel's do") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  model::Scenario sc;
  sc.name = "Best";
  sc.cells = {yctest::Doc::P("B2"), yctest::Doc::P("C5")};
  sc.values = {yc::core::Value::Number(1), yc::core::Value::Number(2)};
  std::string err;
  REQUIRE(t.d.AddScenario(sh, sc, &err));
  t.d.InsertRows(sh, 0, 1);
  const auto& a = t.d.S(sh)->scenarios->front();
  REQUIRE(a.cells.size() == 2);
  CHECK(a.cells[0].row == 2);
  CHECK(a.cells[1].row == 5);
  t.d.InsertCols(sh, 0, 2);
  CHECK(t.d.S(sh)->scenarios->front().cells[0].col == 3);
  // Show puts the values in the cells where they are now
  REQUIRE(t.d.ShowScenario(sh, "Best"));
  CHECK(t.N("D3") == 1);
  CHECK(t.N("E6") == 2);
  t.d.DeleteRows(sh, 2, 1);  // B2's row: the scenario keeps its other cell
  REQUIRE(t.d.S(sh)->scenarios->front().cells.size() == 1);
  CHECK(t.d.S(sh)->scenarios->front().cells[0].row == 4);
  CHECK(t.d.S(sh)->scenarios->front().values[0].AsDouble() == 2);
}

TEST_CASE("A data table and its input cell move with inserted rows and columns, as in Excel") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "2");
  t.Set("D2", "=A1*10");
  t.Set("C3", "1");
  t.Set("C4", "2");
  t.Set("C5", "3");
  const yc::core::CellPos in = yctest::Doc::P("A1");
  std::string err;
  REQUIRE(t.d.AddDataTable(sh, Rect{1, 2, 4, 3}, nullptr, &in, &err));
  t.d.Recalc();
  REQUIRE(t.N("D4") == 20);
  t.d.InsertRows(sh, 0, 1);  // Excel 16: {=TABLE(,A2)} over D4:D6
  t.d.Recalc();
  CHECK(t.F("D4") == "{=TABLE(,A2)}");
  CHECK(t.F("D3") == "=A2*10");
  t.Set("C5", "7");
  CHECK(t.N("D5") == 70);
  CHECK(t.N("D4") == 10);
  CHECK(t.N("D6") == 30);
  t.d.InsertCols(sh, 0, 1);
  t.Set("D4", "5");
  CHECK(t.N("E4") == 50);
  CHECK(t.F("E4") == "{=TABLE(,B2)}");
}

TEST_CASE("Cells shifted across a table's edge are refused, an insertion down as wide as the table goes in") {
  // Excel 16 (measured 2026-11-28, table A1:E6): E1:E9, A5:E8, D2:F3 and A6:E7 deleted up or left and inserted right
  // are refused, E1:E9 and D2:F3 inserted down too; A5:E8 inserted down grows the table. A5:E8 deleted left took in the
  // table's whole height and deleted the table
  auto make = [](yctest::Doc& t) {
    for (int r = 1; r <= 6; ++r) {
      for (int c = 0; c < 5; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), r == 1 ? "h" + std::to_string(c) : std::to_string(r * 10 + c));
    }
    std::string err;
    REQUIRE(t.d.AddTable(t.sheet(), R("A1:E6"), true, "TableStyleMedium2", &err));
  };
  auto table = [](yctest::Doc& t) { return t.d.S(t.sheet())->tables->empty() ? Rect{} : (*t.d.S(t.sheet())->tables)[0].range; };
  for (const char* rg : {"E1:E9", "A5:E8", "D2:F3", "A6:E7"}) {
    for (const bool up : {true, false}) {
      INFO(rg << (up ? " up" : " left"));
      yctest::Doc t;
      make(t);
      t.d.DeleteCells(t.sheet(), R(rg), up);
      CHECK(table(t) == R("A1:E6"));
      CHECK(t.T("A5") == "50");
    }
    INFO(rg << " right");
    yctest::Doc t;
    make(t);
    CHECK_FALSE(t.d.InsertCells(t.sheet(), R(rg), false));
    CHECK(table(t) == R("A1:E6"));
  }
  for (const char* rg : {"E1:E9", "D2:F3"}) {
    INFO(rg << " down");
    yctest::Doc t;
    make(t);
    CHECK_FALSE(t.d.InsertCells(t.sheet(), R(rg), true));
  }
  yctest::Doc t;
  make(t);
  CHECK(t.d.InsertCells(t.sheet(), R("A5:E8"), true));
  CHECK(table(t) == R("A1:E10"));
}

TEST_CASE("A formula that would fall off the sheet in some row doesn't fill a calculated column") {
  // Excel 16 (measured 2026-11-28, table A1:D6 with D =[@Qty]*[@Px]): =C1 typed in D6 or D3 and =SUM(C2:C4) in D4 stay in
  // their cell; =C3+C2 in D3 and =C5 in D6 fill the column. Filled, the first rows showed #REF!
  auto make = [](yctest::Doc& t) {
    t.Set("A1", "Name");
    t.Set("B1", "Qty");
    t.Set("C1", "Px");
    t.Set("D1", "Tot");
    for (int r = 2; r <= 6; ++r) {
      t.Set(("A" + std::to_string(r)).c_str(), ("n" + std::to_string(r)).c_str());
      t.Set(("B" + std::to_string(r)).c_str(), std::to_string(r).c_str());
      t.Set(("C" + std::to_string(r)).c_str(), std::to_string(10 * r).c_str());
    }
    std::string err;
    REQUIRE(t.d.AddTable(t.sheet(), R("A1:D6"), true, "TableStyleMedium2", &err));
    t.Set("D2", "=[@Qty]*[@Px]");
  };
  auto col = [](yctest::Doc& t) {
    std::string out;
    for (uint32_t r = 1; r <= 5; ++r) out += t.d.GetFormulaA1(t.sheet(), r, 3) + ";";
    return out;
  };
  const std::string calc = "=[@Qty]*[@Px];";
  struct Case {
    const char* cell;
    const char* f;
    std::string want;
  } cases[] = {
      {"D6", "=C1", calc + calc + calc + calc + "=C1;"},
      {"D3", "=C1", calc + "=C1;" + calc + calc + calc},
      {"D4", "=SUM(C2:C4)", calc + calc + "=SUM(C2:C4);" + calc + calc},
      {"D3", "=C3+C2", "=C2+C1;=C3+C2;=C4+C3;=C5+C4;=C6+C5;"},
      {"D6", "=C5", "=C1;=C2;=C3;=C4;=C5;"},
  };
  for (const Case& k : cases) {
    INFO(k.cell << " " << k.f);
    yctest::Doc t;
    make(t);
    t.Set(k.cell, k.f);
    CHECK(col(t) == k.want);
  }
}

TEST_CASE("Cells of a table's header row deleted left, short of its height, are refused") {
  // Excel 16 (measured 2026-11-28, table A1:E6): A1, B1, A1:A3 and A1:E1 deleted left raise; A1:A6 and A2 delete the
  // table's column. The header's cell was taken with the column's data cells and the table lost a column
  for (const char* rg : {"A1", "B1", "A1:A3", "A1:E1", "A1:A6", "A2"}) {
    INFO(rg);
    yctest::Doc t;
    for (int r = 1; r <= 6; ++r) {
      for (int c = 0; c < 5; ++c) t.Set((std::string(1, static_cast<char>('A' + c)) + std::to_string(r)).c_str(), r == 1 ? "h" + std::to_string(c) : std::to_string(r * 10 + c));
    }
    std::string err;
    REQUIRE(t.d.AddTable(t.sheet(), R("A1:E6"), true, "TableStyleMedium2", &err));
    t.d.DeleteCells(t.sheet(), R(rg), false);
    const bool goes = std::string(rg) == "A1:A6" || std::string(rg) == "A2";
    CHECK((*t.d.S(t.sheet())->tables)[0].range == (goes ? R("A1:D6") : R("A1:E6")));
  }
}

TEST_CASE("feature walks f9-8, f1-34: a copied sheet's table keeps its name with a number after it") {
  // Excel 16 (measured 2026-12-10): Prices is Prices3, Px Px_3 (Px3 is a cell), Table4 Table4_6, Sales2 Sales26; the
  // number is Excel's own count, the workbook's table count here
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  auto table = [&](const char* name, uint32_t col) {
    t.d.SetInput(sh, 0, col, "h");
    t.d.SetInput(sh, 1, col, "1");
    const uint32_t id = t.d.AddTable(sh, Rect{0, col, 1, col}, true, "");
    REQUIRE(id);
    if (*name) REQUIRE(t.d.RenameTable(sh, id, name));
  };
  table("Prices", 0);
  table("Px", 2);
  table("Sales2", 4);
  table("", 6);  // a default name
  const std::string deflt = t.d.S(sh)->tables->back().name;
  const uint32_t cp = t.d.CopySheet(sh, -1);
  REQUIRE(cp);
  std::vector<std::string> names;
  for (const model::Table& x : *t.d.S(cp)->tables) names.push_back(x.name);
  REQUIRE(names.size() == 4);
  CHECK(names[0].rfind("Prices", 0) == 0);
  CHECK(names[0].find('_') == std::string::npos);
  CHECK(names[1].rfind("Px_", 0) == 0);
  CHECK(names[2].rfind("Sales2", 0) == 0);
  CHECK(names[2].find('_') == std::string::npos);
  CHECK(names[3].rfind(deflt + "_", 0) == 0);
  for (size_t i = 0; i < names.size(); ++i) {
    for (size_t j = i + 1; j < names.size(); ++j) CHECK(names[i] != names[j]);
  }
}

TEST_CASE("feature walk f9-9: formulas naming a table on a deleted sheet are #REF!, and stay so") {
  // Excel 16 (measured 2026-12-10): =SUM(#REF!) and =COUNT(#REF!); a later table named tblW changes nothing
  yctest::Doc t;
  const uint32_t a = t.d.AddSheet("Ul_b");
  t.d.SetInput(a, 0, 0, "p");
  for (uint32_t r = 1; r <= 4; ++r) t.d.SetInput(a, r, 0, "1");
  const uint32_t id = t.d.AddTable(a, Rect{0, 0, 4, 0}, true, "");
  REQUIRE(id);
  REQUIRE(t.d.RenameTable(a, id, "tblW"));
  const uint32_t c = t.d.AddSheet("Ul_c");
  t.d.SetInput(c, 0, 0, "=SUM(tblW[p])");
  t.d.SetInput(c, 1, 0, "=COUNT(tblW)");
  t.d.Recalc();
  CHECK(t.d.S(c)->GetValue(0, 0).AsDouble() == 4);
  REQUIRE(t.d.DeleteSheet(a));
  t.d.Recalc();
  CHECK(t.d.GetFormulaA1(c, 0, 0) == "=SUM(#REF!)");
  CHECK(t.d.GetFormulaA1(c, 1, 0) == "=COUNT(#REF!)");
  const uint32_t b = t.d.AddSheet("Ul_d");
  t.d.SetInput(b, 0, 0, "p");
  t.d.SetInput(b, 1, 0, "2");
  t.d.SetInput(b, 2, 0, "2");
  const uint32_t id2 = t.d.AddTable(b, Rect{0, 0, 2, 0}, true, "");
  REQUIRE(id2);
  REQUIRE(t.d.RenameTable(b, id2, "tblW"));
  t.d.Recalc();
  CHECK(t.d.S(c)->GetValue(0, 0).IsError());
}

TEST_CASE("feature walk f5-15: a value typed beside a table's totals row grows the table and is the totals' text") {
  // Excel 16 (measured by keys 2026-12-10): the table grows to A1:E7 and E7 is the text "7"
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* hdr[4] = {"Sym", "Qty", "Px", "Side"};
  for (uint32_t c = 0; c < 4; ++c) t.d.SetInput(sh, 0, c, hdr[c]);
  for (uint32_t r = 1; r <= 5; ++r) {
    for (uint32_t c = 0; c < 4; ++c) t.d.SetInput(sh, r, c, c == 0 || c == 3 ? "x" : std::to_string(r * 10).c_str());
  }
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, 5, 3}, true, "");
  REQUIRE(id);
  t.d.SetInput(sh, 6, 1, "=SUBTOTAL(109,B2:B6)");  // a formula under it: the totals row
  REQUIRE(t.d.S(sh)->tables->front().totals);
  REQUIRE(t.d.S(sh)->tables->front().range.r1 == 6);
  t.d.SetInput(sh, 6, 4, "7");  // E7
  t.d.GrowDeferredTables();
  REQUIRE(t.d.S(sh)->tables->front().range.c1 == 4);
  CHECK(t.d.S(sh)->GetValue(6, 4).IsString());
  CHECK(t.d.S(sh)->GetValue(6, 4).str() == "7");
}

TEST_CASE("feature walk f8-37: cells cut from a table's last row and around it don't go into the table") {
  // Excel 16 (measured 2026-12-10): C6:F7 cut to B6 raises and nothing moves; cut to B9 they move
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[6][4] = {{"h1", "h2", "h3", "h4"}, {"b", "3", "1.5", "x"}, {"a", "1", "2.5", ""},
                            {"c", "2", "", "y"},       {"a", "5", "4.5", "z"}, {"d", "4", "5.5", "x"}};
  for (uint32_t r = 0; r < 6; ++r) {
    for (uint32_t c = 0; c < 4; ++c) {
      if (*rows[r][c]) t.d.SetInput(sh, r, c, rows[r][c]);
    }
  }
  REQUIRE(t.d.AddTable(sh, Rect{0, 0, 5, 3}, true, ""));
  CHECK_FALSE(t.d.MoveCells(sh, yctest::Doc::Range("C6:F7"), sh, 5, 1));
  CHECK(t.N("B6") == 4);
  CHECK(t.N("C6") == 5.5);
  CHECK(t.d.MoveCells(sh, yctest::Doc::Range("C6:F7"), sh, 8, 1));
  CHECK(t.N("B9") == 5.5);
}

TEST_CASE("feature walk f1-23: a column whose formulas stop before the table's last row isn't continued by a new row") {
  // Excel 16 (measured 2026-12-10): D7 stays empty after ListRows.Add over a table A1:D6 with =A2*2 in D2:D4 only
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* hdr[4] = {"a", "b", "c", "d"};
  for (uint32_t c = 0; c < 4; ++c) t.d.SetInput(sh, 0, c, hdr[c]);
  for (uint32_t r = 1; r <= 3; ++r) {
    for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, r, c, std::to_string(r * 3 + c).c_str());
    t.d.SetInput(sh, r, 3, ("=A" + std::to_string(r + 1) + "*2").c_str());
  }
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, 5, 3}, true, "");
  REQUIRE(id);
  CHECK(t.d.GetFormulaA1(sh, 4, 3).empty());  // (no formula made in the empty rows)
  CHECK(t.d.GetFormulaA1(sh, 5, 3).empty());
  REQUIRE(t.d.TableInsertRow(sh, id, -1));
  CHECK(t.d.S(sh)->tables->front().range.r1 == 6);
  CHECK(t.d.GetFormulaA1(sh, 6, 3).empty());
}

TEST_CASE("finder f17-1: a fill down into a table's totals row adds data rows and moves the totals row down") {
  // Excel 16 (measured 2026-12-12): B5:B6 filled to B9 over a totals row in row 7 gives B7:B9 60, 70, 80 as data,
  // D7:D9 the calculated column, and the totals row in row 10
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* hdr[4] = {"Name", "Qty", "Price", "Total"};
  for (uint32_t c = 0; c < 4; ++c) t.d.SetInput(sh, 0, c, hdr[c]);
  for (uint32_t r = 1; r <= 5; ++r) {
    t.d.SetInput(sh, r, 0, ("n" + std::to_string(r)).c_str());
    t.d.SetInput(sh, r, 1, std::to_string(r * 10).c_str());
    t.d.SetInput(sh, r, 2, "2");
    t.d.SetInput(sh, r, 3, ("=B" + std::to_string(r + 1) + "*C" + std::to_string(r + 1)).c_str());
  }
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, 5, 3}, true, "");
  REQUIRE(id);
  REQUIRE(t.d.UpdateTable(sh, id, [](yc::model::Table& x) { x.totals = true; }));
  REQUIRE(t.d.S(sh)->tables->front().range.r1 == 6);
  t.d.AutoFill(sh, yctest::Doc::Range("B5:B6"), yctest::Doc::Range("B5:B9"));
  t.d.Recalc();
  const auto& tb = t.d.S(sh)->tables->front();
  CHECK(tb.range.r1 == 9);
  CHECK(tb.totals);
  CHECK(t.N("B7") == 60);
  CHECK(t.N("B9") == 80);
  CHECK(!t.d.GetFormulaA1(sh, 6, 3).empty());
}

TEST_CASE("finder f17-2: cells copied out of a table take its look as their own formats") {
  // Excel 16 (measured 2026-12-12): A1:B3 of a TableStyleMedium2 table copied to F1: F1 bold white on a fill, F2 filled
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* rows[3][2] = {{"Name", "Qty"}, {"a", "1"}, {"b", "2"}};
  for (uint32_t r = 0; r < 3; ++r) {
    for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, r, c, rows[r][c]);
  }
  REQUIRE(t.d.AddTable(sh, Rect{0, 0, 2, 1}, true, "TableStyleMedium2"));
  t.d.Paste(sh, 0, 5, t.d.Copy(sh, Rect{0, 0, 2, 1}));
  const auto& f1 = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(0, 5));
  CHECK(f1.bold);
  CHECK(f1.fill_color != 0);
  const auto& f2 = t.d.wb().styles->Get(t.d.S(sh)->GetStyle(1, 5));
  CHECK(f2.fill_color != 0);
  // the table keeps its own cells' formats: nothing was written into it
  CHECK(t.d.S(sh)->GetStyle(0, 0) == 0);
}

TEST_CASE("basics seq698902: a table's cell pasted over many cells gives each of them the table's look") {
  // Ctrl+V of one cell of a table over a selection of 300 by 2 goes in blocks of tiles (PasteRepeated): the look the
  // copy carries (ClipData::look) was left one cell long while the cells were laid out for the blocks, and every pasted
  // cell past the first read past its end, storing what it found there as a style (a font of 1E-43 points)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.d.SetInput(sh, 0, 0, "Name");
  t.d.SetInput(sh, 1, 0, "a");
  REQUIRE(t.d.AddTable(sh, Rect{0, 0, 1, 0}, true, "TableStyleMedium2"));
  const auto clip = t.d.Copy(sh, Rect::Cell(0, 0));
  REQUIRE(clip.look.size() == 1);
  t.d.PasteRepeated(sh, 4, 3, 300, 2, clip);
  const auto& styles = *t.d.wb().styles;
  const auto first = styles.Get(t.d.S(sh)->GetStyle(4, 3));
  CHECK(first.bold);
  CHECK(first.font_size == 0.0f);
  for (uint32_t r = 4; r < 304; ++r) {
    for (uint32_t c = 3; c <= 4; ++c) {
      INFO("row " << r << " column " << c);
      REQUIRE(styles.Get(t.d.S(sh)->GetStyle(r, c)) == first);
    }
  }
}

TEST_CASE("finder f17-10: a structured reference without its table's name copied out of the table takes the name") {
  // Excel 16 (measured by keys 2026-12-12): D7's =SUBTOTAL(109,[Total]) filled to D8 under the table is
  // =SUBTOTAL(109,Table1[Total])
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* hdr[2] = {"Qty", "Total"};
  for (uint32_t c = 0; c < 2; ++c) t.d.SetInput(sh, 0, c, hdr[c]);
  for (uint32_t r = 1; r <= 3; ++r) {
    t.d.SetInput(sh, r, 0, std::to_string(r).c_str());
    t.d.SetInput(sh, r, 1, std::to_string(r * 10).c_str());
  }
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, 3, 1}, true, "");
  REQUIRE(id);
  const std::string name = t.d.S(sh)->tables->front().name;
  REQUIRE(t.d.UpdateTable(sh, id, [](yc::model::Table& x) { x.totals = true; }));
  t.d.SetInput(sh, 4, 1, "=SUBTOTAL(109,[Total])");
  REQUIRE(t.d.GetFormulaA1(sh, 4, 1).find("[Total]") != std::string::npos);
  t.d.Paste(sh, 6, 1, t.d.Copy(sh, Rect::Cell(4, 1)));
  t.d.Recalc();
  CHECK(t.d.GetFormulaA1(sh, 6, 1) == "=SUBTOTAL(109," + name + "[Total])");
  CHECK(t.N("B7") == 60);
}

TEST_CASE("finder f18-20: =[@Px]*[@Q] copied out of its table takes the table's name and calculates") {
  // Excel 16 (measured 2026-12-12): the copy reads =T[@Px]*T[@Q]
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* hdr[3] = {"Px", "Q", "V"};
  for (uint32_t c = 0; c < 3; ++c) t.d.SetInput(sh, 0, c, hdr[c]);
  t.d.SetInput(sh, 1, 0, "2");
  t.d.SetInput(sh, 1, 1, "3");
  const uint32_t id = t.d.AddTable(sh, Rect{0, 0, 1, 2}, true, "");
  REQUIRE(id);
  REQUIRE(t.d.RenameTable(sh, id, "T"));
  t.d.SetInput(sh, 1, 2, "=[@Px]*[@Q]");
  t.d.Recalc();
  REQUIRE(t.N("C2") == 6);
  t.d.Paste(sh, 1, 5, t.d.Copy(sh, Rect::Cell(1, 2)));  // F2, same row, outside the table
  t.d.Recalc();
  CHECK(t.d.GetFormulaA1(sh, 1, 5) == "=T[@Px]*T[@Q]");
  CHECK(t.N("F2") == 6);
}

TEST_CASE("finder f25-6: INDIRECT of a spill reference text is the spill range") {
  // Excel 16 (measured 2026-12-12): =SUM(INDIRECT("A1#")) over =SEQUENCE(3) is 6
  yctest::Doc t;
  t.Set("A1", "=SEQUENCE(3)");
  t.Set("C1", "=SUM(INDIRECT(\"A1#\"))");
  t.Set("C2", "=ROWS(INDIRECT(\"R1C1#\",FALSE))");
  t.d.Recalc();
  CHECK(t.V("C1").AsDouble() == 6);
  CHECK(t.V("C2").AsDouble() == 3);
}

TEST_CASE("finder f27-1: full-width commas, parentheses and operators in a formula are half-width") {
  // Excel 16 (measured 2026-12-12)
  yctest::Doc t;
  t.Set("A1", "5");
  t.Set("B1", "=IF(A1>3\xEF\xBC\x8C\"y\"\xEF\xBC\x8C\"n\")");
  t.Set("B2", "=SUM\xEF\xBC\x88" "A1\xEF\xBC\x89");
  t.Set("B3", "=A1\xEF\xBC\x8A" "2");
  t.d.Recalc();
  CHECK(t.V("B1").IsString());
  CHECK(t.N("B2") == 5);
  CHECK(t.N("B3") == 10);
}

TEST_CASE("finder f27-15, f27-16: full-width sheet and defined names stay, full-width quotes close their text") {
  // Excel 16 (measured 2026-12-12)
  yctest::Doc t;
  const uint32_t month = t.d.AddSheet("１月");
  const uint32_t abc = t.d.AddSheet("ＡＢＣ");
  t.d.SetInput(month, 0, 0, "7");
  t.d.SetInput(abc, 0, 0, "8");
  REQUIRE(t.d.AddName("ＰＥ", "=15"));
  t.Set("A1", "3");
  t.Set("B1", "='１月'!A1");
  t.Set("B2", "=ＡＢＣ!A1");
  t.Set("B3", "=ＰＥ+1");
  t.Set("B4", "=A1&＂ＡＢ＂");
  t.Set("B5", "=SUM（Ａ１，ＡＢＣ！Ａ１）");
  t.d.Recalc();
  CHECK(t.N("B1") == 7);
  CHECK(t.N("B2") == 8);
  CHECK(t.N("B3") == 16);
  CHECK(t.T("B4") == "3ＡＢ");
  CHECK(t.F("B4") == "=A1&\"ＡＢ\"");
  CHECK(t.N("B5") == 11);
  // a full-width error value is no error value: the formula is refused
  CHECK_FALSE(t.d.SetInput(t.sheet(), 5, 1, "=＃Ｎ／Ａ"));
}

TEST_CASE("finder f27-17: a full-width name follows the name rules of its half-width form") {
  // Excel 16 (measured 2026-12-12): refused as 1A, A1, rc, R1C1, a name with ( ) or ! or %
  yctest::Doc t;
  for (const char* bad : {"１Ａ", "Ａ１", "ｒｃ", "Ｒ１Ｃ１", "價格（元）", "股價！", "價％"}) CHECK_FALSE(t.d.AddName(bad, "=1"));
  CHECK(t.d.AddName("ＰＥ", "=1"));
  CHECK(t.d.AddName("價格", "=1"));
}

TEST_CASE("finder f27-7: Chinese dates with a two-digit year and times with the morning or afternoon mark first") {
  // Excel 16 (measured 2026-12-12)
  using yc::formula::ParseInput;
  CHECK(ParseInput("26年1月5日").value.AsDouble() == 46027);
  CHECK(ParseInput("29年1月5日").value.AsDouble() == 47123);
  CHECK(ParseInput("30年1月5日").value.AsDouble() == 10963);
  CHECK(ParseInput("99年1月5日").value.AsDouble() == 36165);
  CHECK(ParseInput("0年1月5日").value.AsDouble() == 36530);
  CHECK(ParseInput("2026年1月5日").value.AsDouble() == 46027);
  CHECK(ParseInput("民國115年1月5日").value.IsString());
  const auto am = ParseInput("上午9時30分");
  REQUIRE(am.value.IsNumber());
  CHECK(std::abs(am.value.AsDouble() - 0.395833) < 1e-6);
  CHECK(am.format == "上午/下午h\"時\"mm\"分\"");
  CHECK(std::abs(ParseInput("下午3時30分").value.AsDouble() - 0.645833) < 1e-6);
  CHECK(ParseInput("25時0分").value.IsString());
  CHECK(ParseInput("9時60分").value.IsString());
  CHECK(ParseInput("9時5分").value.IsNumber());
  yctest::Doc t;
  t.Set("A1", "=DATEVALUE(\"26年1月5日\")");
  t.Set("A2", "=TIMEVALUE(\"下午3時30分\")");
  t.Set("A3", "=TIMEVALUE(\"25時0分\")");
  t.d.Recalc();
  CHECK(t.N("A1") == 46027);
  CHECK(std::abs(t.N("A2") - 0.645833) < 1e-6);
  CHECK(t.T("A3") == "#VALUE!");
}

TEST_CASE("finder f27-8: the Chinese morning or afternoon mark before h:mm is no time for TIMEVALUE either") {
  // Excel 16 (measured 2026-12-12): #VALUE! for all four
  yctest::Doc t;
  t.Set("A1", "=TIMEVALUE(\"上午9:30\")");
  t.Set("A2", "=TIMEVALUE(\"下午3:00\")");
  t.Set("A3", "=TIMEVALUE(\"2026/1/5 下午 3:00\")");
  t.Set("A4", "=DATEVALUE(\"2026/1/5 下午 3:00\")");
  t.d.Recalc();
  for (const char* a : {"A1", "A2", "A3", "A4"}) CHECK(t.T(a) == "#VALUE!");
}

TEST_CASE("finder f27-2: DATEVALUE and TIMEVALUE read full-width digits") {
  // Excel 16 (measured 2026-12-12): 46027 and 9:30
  yctest::Doc t;
  t.Set("A1", "=DATEVALUE(\"\xEF\xBC\x92\xEF\xBC\x90\xEF\xBC\x92\xEF\xBC\x96" "/1/5\")");
  t.Set("A2", "=TIMEVALUE(\"\xEF\xBC\x99" ":30\")");
  t.d.Recalc();
  CHECK(t.N("A1") == 46027);
  CHECK(std::abs(t.N("A2") - 9.5 / 24) < 1e-9);
}

TEST_CASE("finder f30-3: Extend data range formats extends a format only to a value of the column's kind") {
  // Excel 16 (measured by keys 2026-12-12): a number under bold names stays plain, a name under them is bold
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (const char* a : {"A1", "A2", "A3", "A4"}) t.Set(a, "AAPL");
  t.d.ModifyStyle(sh, yctest::Doc::Range("A1:A4"), [](yc::model::Style& x) { x.bold = true; });
  t.Set("A5", "7");
  t.d.ExtendList(sh, 4, 0);
  CHECK_FALSE(t.d.wb().styles->Get(t.d.S(sh)->GetStyle(4, 0)).bold);
  yctest::Doc u;
  const uint32_t sh2 = u.sheet();
  for (const char* a : {"A1", "A2", "A3", "A4"}) u.Set(a, "AAPL");
  u.d.ModifyStyle(sh2, yctest::Doc::Range("A1:A4"), [](yc::model::Style& x) { x.bold = true; });
  u.Set("A5", "MSFT");
  u.d.ExtendList(sh2, 4, 0);
  CHECK(u.d.wb().styles->Get(u.d.S(sh2)->GetStyle(4, 0)).bold);
}

TEST_CASE("finder f34-2: a rule over whole columns stays whole when rows go in or out") {
  // Excel 16 (measured 2026-12-12): Columns("B")'s rule is still $B:$B after Rows(1).Insert
  for (const uint32_t end : {0xFFFFFFFFu}) {  // (Columns("B") sends the end marker)
    yctest::Doc t;
    const uint32_t sh = t.sheet();
    yc::model::DvRule rule;
    rule.type = yc::model::DvType::WholeNumber;
    rule.formula1 = "1";
    rule.formula2 = "9";
    t.d.SetValidation(sh, yc::core::Rect{0, 1, end, 1}, rule);
    t.d.InsertRows(sh, 0, 1);
    REQUIRE(t.d.S(sh)->validations->size() == 1);
    const yc::core::Rect r = t.d.S(sh)->validations->front().ranges.front();
    CHECK(r.r0 == 1);
    CHECK(r.r1 >= yc::core::kMaxRows - 1);
    t.d.DeleteRows(sh, 4, 2);
    CHECK(t.d.S(sh)->validations->front().ranges.front().r1 >= yc::core::kMaxRows - 1);
  }
}

TEST_CASE("finder f34-9: a list from more than 10,000 cells takes its later items") {
  // Excel 16 (measured 2026-12-12): S10001 is in the list
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  std::vector<yc::core::Value> col;
  for (int i = 1; i <= 10005; ++i) col.push_back(yc::core::Value::String("S" + std::to_string(i)));
  t.d.SetValues(sh, yc::core::Rect{0, 7, 10004, 7}, col);
  yc::model::DvRule rule;
  rule.type = yc::model::DvType::List;
  rule.formula1 = "=$H$1:$H$10005";
  rule.ranges = {yc::core::Rect::Cell(0, 0)};
  std::string msg;
  CHECK(yc::engine::ValidateInput(t.d.wb(), sh, 0, 0, "S10001", rule, &msg));
  CHECK_FALSE(yc::engine::ValidateInput(t.d.wb(), sh, 0, 0, "S20000", rule, &msg));
}

TEST_CASE("finder f34-4: a dependent list whose parent cell is empty takes any entry") {
  // Excel 16 (measured 2026-12-12): =INDIRECT(B1) with B1 empty lets x in
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  yc::model::DvRule rule;
  rule.type = yc::model::DvType::List;
  rule.formula1 = "=INDIRECT($B$1)";
  rule.ranges = {yc::core::Rect::Cell(0, 0)};
  std::string msg;
  CHECK(yc::engine::ValidateInput(t.d.wb(), sh, 0, 0, "x", rule, &msg));
}

TEST_CASE("finder f34-3: a row inserted at a table's first data row takes the column's rule") {
  // Excel 16 (measured 2026-12-12): Rows(2).Insert in a table over A1:B4 with a rule on B2:B4 gives B2 the rule
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "k");
  t.Set("B1", "v");
  for (const char* a : {"A2", "A3", "A4", "B2", "B3", "B4"}) t.Set(a, "1");
  REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A1:B4"), true, "TableStyleMedium2"));
  yc::model::DvRule rule;
  rule.type = yc::model::DvType::WholeNumber;
  rule.formula1 = "1";
  rule.formula2 = "9";
  t.d.SetValidation(sh, yctest::Doc::Range("B2:B4"), rule);
  t.d.InsertRows(sh, 1, 1);
  CHECK(yc::engine::FindValidation(*t.d.S(sh), 1, 1) != nullptr);
}

TEST_CASE("finders f34-5, f34-6: a validation rule Excel can't hold is refused before it is made") {
  using yc::model::DvRule;
  using yc::model::DvType;
  using yc::model::CmpOp;
  auto problem = [](DvType type, CmpOp op, const char* f1, const char* f2) {
    DvRule r;
    r.type = type;
    r.op = op;
    r.formula1 = f1;
    r.formula2 = f2;
    return !yc::engine::DvRuleProblem(r).empty();
  };
  CHECK(problem(DvType::List, CmpOp::Between, "", ""));
  CHECK_FALSE(problem(DvType::List, CmpOp::Between, "BUY,SELL", ""));
  CHECK(problem(DvType::WholeNumber, CmpOp::Between, "", ""));
  CHECK(problem(DvType::WholeNumber, CmpOp::Between, "abc", "1"));
  CHECK(problem(DvType::WholeNumber, CmpOp::Greater, "1.5", ""));
  CHECK_FALSE(problem(DvType::WholeNumber, CmpOp::Greater, "1", ""));
  CHECK_FALSE(problem(DvType::WholeNumber, CmpOp::Between, "=$H$1", "=$H$2"));
  CHECK(problem(DvType::TextLength, CmpOp::Greater, "-1", ""));
  CHECK(problem(DvType::Time, CmpOp::Greater, "1.5", ""));
  CHECK_FALSE(problem(DvType::Decimal, CmpOp::Greater, "1.5", ""));
  CHECK_FALSE(problem(DvType::Any, CmpOp::Between, "", ""));
}

TEST_CASE("a row typed under a table that looks its first column up grows the table") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  for (int r = 2; r <= 7; ++r) {
    t.Set(("A" + std::to_string(r)).c_str(), "AAPL");
    t.Set(("B" + std::to_string(r)).c_str(), "=A" + std::to_string(r) + "&\" Inc\"");
  }
  t.Set("A1", "Symbol");
  t.Set("B1", "Name");
  REQUIRE(t.d.AddTable(sh, yctest::Doc::Range("A1:B7"), true, "") != 0);
  t.d.Recalc();
  t.d.defer_table_growth = true;  // as the UI types
  t.Set("A8", "MSFT");
  t.d.ExtendList(sh, 7, 0);
  t.d.defer_table_growth = false;
  t.d.GrowDeferredTables();
  t.d.Recalc();
  CHECK(t.d.S(sh)->tables->front().range == Rect{0, 0, 7, 1});
  CHECK(t.d.S(sh)->GetValue(7, 1).str() == "MSFT Inc");
}
