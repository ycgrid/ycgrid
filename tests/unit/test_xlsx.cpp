// SPDX-License-Identifier: Apache-2.0
// .xlsx: the ZIP container, and a workbook saved as xlsx and read back
#include <catch2/catch_test_macros.hpp>

#include "test_helpers.h"

#include "engine/document.h"
#include "io/xlsx.h"
#include "core/i18n.h"

#include <algorithm>
#include <chrono>

using yc::core::Rect;
namespace io = yc::io;

TEST_CASE("xlsx: ZIP entries round-trip (stored and deflated)") {
  std::vector<io::ZipEntry> in = {{"a.txt", "hello"}, {"dir/big.xml", std::string(100000, 'x') + "end"}, {"empty", ""}};
  const std::string zip = io::WriteZip(in);
  CHECK(zip.size() < 2000);  // the repeated text is deflated
  std::vector<io::ZipEntry> out;
  std::string err;
  REQUIRE(io::ReadZip(zip, &out, &err));
  REQUIRE(out.size() == 3);
  CHECK(out[0].data == "hello");
  CHECK(out[1].name == "dir/big.xml");
  CHECK(out[1].data == in[1].data);
  CHECK(out[2].data.empty());
  CHECK_FALSE(io::ReadZip("not a zip at all, definitely not", &out, &err));
}

TEST_CASE("xlsx: values, formulas, styles, merges, sizes and names survive save and open") {
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  t.Set("A1", "Item");
  t.Set("B1", "Qty");
  t.Set("A2", "Apple");
  t.Set("B2", "3");
  t.Set("A3", "Pear");
  t.Set("B3", "4.5");
  t.Set("B4", "=SUM(B2:B3)");
  t.Set("C2", "=B2*2");
  t.Set("C3", "=B3*2");
  t.Set("D2", "=XLOOKUP(\"Pear\",A2:A3,B2:B3)");
  t.Set("E2", "TRUE");
  t.Set("F2", "=1/0");
  t.d.ModifyStyle(s1, Rect{0, 0, 0, 1}, [](yc::model::Style& s) {
    s.bold = true;
    s.fill_color = yc::model::Rgb(255, 255, 0);
    s.border[yc::model::kBottom].style = yc::model::LineStyle::Double;
  });
  t.d.ModifyStyle(s1, Rect{1, 1, 3, 1}, [&](yc::model::Style& s) { s.numfmt = t.d.wb_mut().styles.mut().InternString("0.00"); });
  t.d.ModifyStyle(s1, Rect::Cell(5, 0), [&](yc::model::Style& s) { s.numfmt = t.d.wb_mut().styles.mut().InternString("yyyy-mm-dd;@"); });
  t.Set("A6", "45306");
  t.d.Merge(s1, Rect{7, 0, 7, 2});
  t.d.SetColWidth(s1, 0, 0, 120);
  t.d.SetRowHeight(s1, 2, 2, 40);
  REQUIRE(t.d.AddName("Total", "Sheet1!$B$4"));
  const uint32_t s2 = t.d.AddSheet("Data Two");
  t.d.SetInput(s2, 0, 0, "=Sheet1!B4+1");
  t.d.Recalc();

  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, &warnings));
  CHECK(warnings.empty());
  yc::engine::Document d(std::move(wb));
  REQUIRE(d.wb().sheets.size() == 2);
  const uint32_t a = d.wb().sheets[0]->id, b = d.wb().sheets[1]->id;
  CHECK(d.wb().sheets[1]->name == "Data Two");
  CHECK(d.GetValue(a, 0, 0).str() == "Item");
  CHECK(d.GetValue(a, 3, 1).AsDouble() == 7.5);
  CHECK(d.GetFormulaA1(a, 3, 1) == "=SUM(B2:B3)");
  CHECK(d.GetFormulaA1(a, 2, 2) == "=B3*2");
  CHECK(d.GetFormulaA1(a, 1, 3) == "=XLOOKUP(\"Pear\",A2:A3,B2:B3)");  // _xlfn. added on save, dropped on open
  CHECK(d.GetValue(a, 1, 3).AsDouble() == 4.5);
  CHECK(d.GetValue(a, 1, 4).IsBool());
  CHECK(d.GetValue(a, 1, 4).boolean());  // TRUE stayed TRUE (it was written as 0)
  CHECK(d.GetValue(a, 1, 5).IsError());
  CHECK(d.GetValue(b, 0, 0).AsDouble() == 8.5);
  const auto& sh = *d.wb().sheets[0];
  const auto& st = d.wb().styles->Get(sh.GetStyle(0, 1));
  CHECK(st.bold);
  CHECK(st.fill_color == yc::model::Rgb(255, 255, 0));
  CHECK(st.border[yc::model::kBottom].style == yc::model::LineStyle::Double);
  CHECK(d.wb().styles->NumberFormat(d.wb().styles->Get(sh.GetStyle(2, 1))) == "0.00");
  CHECK(d.wb().styles->NumberFormat(d.wb().styles->Get(sh.GetStyle(5, 0))) == "yyyy-mm-dd;@");
  REQUIRE(sh.merges->size() == 1);
  CHECK((*sh.merges)[0] == Rect{7, 0, 7, 2});
  CHECK(std::abs(sh.cols->Size(0) - 120) <= 1);
  CHECK(std::abs(sh.rows->Size(2) - 40) <= 1);
  REQUIRE(d.wb().names->size() == 1);
  CHECK((*d.wb().names)[0].name == "Total");
}

TEST_CASE("xlsx: shared formulas are moved to every cell of their range") {
  // a minimal workbook as Excel writes it: B1:B3 share the formula of B1
  const std::string sheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">A1*10</f><v>10</v></c></row>"
      "<row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><f t=\"shared\" si=\"0\"/><v>20</v></c></row>"
      "<row r=\"3\"><c r=\"A3\"><v>3</v></c><c r=\"B3\"><f t=\"shared\" si=\"0\"/><v>30</v></c><c r=\"C3\" t=\"inlineStr\"><is><t>hi</t></is></c></row>"
      "</sheetData></worksheet>";
  const std::string wbx =
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
      "<sheets><sheet name=\"S\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>";
  const std::string rels =
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" "
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>";
  const std::string zip = io::WriteZip({{"xl/workbook.xml", wbx}, {"xl/_rels/workbook.xml.rels", rels}, {"xl/worksheets/sheet1.xml", sheet}});
  yc::model::Workbook wb;
  std::string err;
  REQUIRE(io::ImportXlsxBytes(zip, &wb, &err, nullptr));
  yc::engine::Document d(std::move(wb));
  const uint32_t s = d.wb().sheets[0]->id;
  CHECK(d.GetFormulaA1(s, 2, 1) == "=A3*10");
  CHECK(d.GetValue(s, 2, 1).AsDouble() == 30);
  CHECK(d.GetValue(s, 2, 2).str() == "hi");
}

TEST_CASE("xlsx: dynamic arrays come back as arrays, not as values that block them") {
  yctest::Doc t;
  t.Set("A1", "3");
  t.Set("A2", "1");
  t.Set("A3", "2");
  t.Set("C1", "=SEQUENCE(2,2)");
  t.Set("F1", "=SORT(A1:A3)");
  t.Set("H1", "=TRUE");
  REQUIRE(t.N("D2") == 4);
  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  CHECK(bytes.find("xl/metadata.xml") != std::string::npos);  // Excel reads cm="1" as a dynamic array through it
  yc::model::Workbook wb;
  std::string err;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, nullptr));
  yc::engine::Document d(std::move(wb));
  d.RecalcAll();
  d.Recalc();
  const uint32_t a = d.wb().sheets[0]->id;
  CHECK(d.GetFormulaA1(a, 0, 2) == "=SEQUENCE(2,2)");
  CHECK(d.GetValue(a, 0, 2).AsDouble() == 1);  // not #SPILL!
  CHECK(d.GetValue(a, 1, 3).AsDouble() == 4);
  CHECK(d.GetFormulaA1(a, 1, 3).empty());      // a spilled value, not a typed one
  CHECK(d.GetValue(a, 0, 5).AsDouble() == 1);
  CHECK(d.GetValue(a, 2, 5).AsDouble() == 3);
  CHECK(d.GetValue(a, 0, 7).boolean());
  // the members are free again when the array shrinks
  d.SetInput(a, 0, 2, "=SEQUENCE(1,1)");
  d.Recalc();
  CHECK(d.GetValue(a, 1, 3).IsEmpty());
}

TEST_CASE("xlsx: an array formula of one cell (Ctrl+Shift+Enter) comes back as one, not as a spill") {
  // doc_fuzz --xlsx seed 70021: {=A1:B3*2} in F1 opened as a dynamic array and filled F1:G3
  yctest::Doc t;
  const uint32_t sh = t.d.wb().sheets[0]->id;
  t.Set("A1", "5");
  REQUIRE(t.d.SetArrayFormula(sh, yc::core::Rect{0, 5, 0, 5}, "A1:B3*2"));
  t.d.Recalc();
  REQUIRE(t.N("F1") == 10);
  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  yc::model::Workbook wb;
  std::string err;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, nullptr));
  yc::engine::Document d(std::move(wb));
  d.RecalcAll();
  d.Recalc();
  const uint32_t a = d.wb().sheets[0]->id;
  CHECK(d.GetValue(a, 0, 5).AsDouble() == 10);
  CHECK(d.GetValue(a, 0, 6).IsEmpty());  // G1: nothing spilled
  CHECK(d.GetValue(a, 2, 5).IsEmpty());  // F3
  uint32_t ar = 0, ac = 0;
  const yc::model::SpillRange* sp = d.wb().sheets[0]->SpillAt(0, 5, &ar, &ac);
  REQUIRE(sp != nullptr);
  CHECK(sp->cse);
  CHECK(sp->rect == yc::core::Rect{0, 5, 0, 5});
}

TEST_CASE("xlsx: of two dynamic arrays that meet, the one that held the cells still holds them") {
  // doc_fuzz --more seed 110480: =TRANSPOSE(A1:B2) in B3 held B3:C4 and =SEQUENCE(3) in C2 showed #SPILL!; opened
  // from the Excel copy, C2 was calculated first (reading order) and spilled, and B3 showed #SPILL!
  yctest::Doc t;
  t.Set("A1", "1");
  t.Set("B1", "52");
  t.Set("B3", "=TRANSPOSE(A1:B2)");
  t.Set("C2", "=SEQUENCE(3)");
  REQUIRE(t.T("C2") == "#SPILL!");
  REQUIRE(t.T("B4") == "52");
  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  yc::model::Workbook wb;
  std::string err;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, nullptr));
  CHECK(wb.sheets[0]->spills->size() == 1);  // B3:C4, as the file says
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  std::string all;
  for (const auto& [k, sp] : *d.wb().sheets[0]->spills) all += yc::core::RectA1(sp.rect) + ";";
  CHECK(all == "B3:C4;");
  CHECK(d.GetValue(a, 1, 2).IsError());          // C2: #SPILL!
  CHECK(d.GetValue(a, 3, 1).AsDouble() == 52);    // B4: B3's spill
  CHECK(d.GetFormulaA1(a, 3, 1).empty());
}

TEST_CASE("xlsx: a sheet-level name keeps hiding the workbook name of the same name on its sheet") {
  // doc_fuzz --more --xlsx seed 22032116: a copied sheet's twin of Rate (its own =Copy!$B$2) lost to the workbook's
  // Rate (three cells) once the Excel copy was opened, and =Rate*2 there spilled
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  const uint32_t s2 = t.d.AddSheet("Sheet1 (2)");
  yc::model::NameDef g;
  g.name = "Rate";
  g.refers_to = "=Sheet1!B11:C13";  // relative, as names often are
  t.d.DefineName(g);
  yc::model::NameDef l = g;
  l.sheet_scope = static_cast<int32_t>(s2);
  l.refers_to = "='Sheet1 (2)'!$B$2";
  t.d.DefineName(l);
  REQUIRE(t.d.SetFormula(s2, 1, 0, "Rate*2"));
  REQUIRE(t.d.SetFormula(s1, 1, 0, "Rate*2"));
  t.d.Recalc();
  REQUIRE(t.d.GetValue(s2, 1, 0).AsDouble() == 0);  // its own B2, empty
  REQUIRE(t.d.GetValue(s2, 2, 0).IsEmpty());
  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  yc::model::Workbook wb;
  std::string err;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, nullptr));
  yc::engine::Document d(std::move(wb));
  const uint32_t b = d.wb().sheets[1]->id;
  CHECK(d.GetValue(b, 1, 0).AsDouble() == 0);
  CHECK(d.GetValue(b, 2, 0).IsEmpty());  // no spill
  CHECK(d.GetValue(d.wb().sheets[0]->id, 3, 0).AsDouble() == 0);  // the workbook's Rate spills on Sheet1
}

TEST_CASE("xlsx: an automatic font color comes back automatic, not as the theme's Text 1") {
  // doc_fuzz --xlsx seed 76000: written <color theme="1"/>, it opened as a theme color of its own
  yctest::Doc t;
  const uint32_t sh = t.d.wb().sheets[0]->id;
  t.Set("A1", "x");
  t.d.ModifyStyle(sh, yc::core::Rect::Cell(0, 0), [](yc::model::Style& st) { st.bold = true; });
  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  yc::model::Workbook wb;
  std::string err;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, nullptr));
  const yc::model::Style& st = yc::engine::StyleOf(wb, *wb.sheets[0], 0, 0);
  CHECK(st.bold);
  CHECK(st.font_color == yc::model::kColorAuto);
}

TEST_CASE("xlsx: a ZIP directory that lies about sizes or offsets is an error, not a crash") {
  const std::string zip = io::WriteZip({{"a.txt", std::string(1000, 'x')}});
  const size_t cd = zip.find("PK\x01\x02");
  REQUIRE(cd != std::string::npos);
  std::vector<io::ZipEntry> out;
  std::string err;
  const auto lang = yc::i18n::Current();
  yc::i18n::SetCurrent(yc::i18n::Lang::En);  // the message is checked in English (the machine may show Chinese)
  {  // an entry claiming 4 GB uncompressed: refused before any allocation
    std::string lie = zip;
    lie[cd + 24] = lie[cd + 25] = lie[cd + 26] = lie[cd + 27] = '\xFF';
    CHECK_FALSE(io::ReadZip(lie, &out, &err));
    CHECK(err.find("too large") != std::string::npos);
  }
  {  // a local header offset near 4 GB (32-bit arithmetic wrapped past the check and read outside the buffer)
    std::string lie = zip;
    lie[cd + 42] = '\xF0';
    lie[cd + 43] = lie[cd + 44] = lie[cd + 45] = '\xFF';
    CHECK_FALSE(io::ReadZip(lie, &out, &err));
  }
  REQUIRE(io::ReadZip(zip, &out, &err));  // the honest file still opens
  CHECK(out[0].data.size() == 1000);
  yc::i18n::SetCurrent(lang);
}

TEST_CASE("xlsx: what an Excel workbook holds that isn't carried over is counted, kind by kind, so the person is told") {
  const auto lang = yc::i18n::Current();
  yc::i18n::SetCurrent(yc::i18n::Lang::En);
  const std::string ns = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                         "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
                         "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"";
  const std::string xdr = "xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
                          "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
                          "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
                          "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
                          "xmlns:sle=\"http://schemas.microsoft.com/office/drawing/2010/slicer\"";
  const std::string chart_frame = "<xdr:twoCellAnchor><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id=\"rId1\"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>";
  std::vector<io::ZipEntry> files = {
      {"xl/workbook.xml", "<workbook " + ns + "><sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"Chart1\" sheetId=\"2\" r:id=\"rId2\"/></sheets></workbook>"},
      {"xl/_rels/workbook.xml.rels",
       "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
       "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
       "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet\" Target=\"chartsheets/sheet1.xml\"/>"
       "</Relationships>"},
      {"xl/worksheets/sheet1.xml",
       "<worksheet " + ns + ">"
       "<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" state=\"frozen\"/></sheetView></sheetViews>"
       "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
       "<sheetProtection sheet=\"1\"/>"
       "<conditionalFormatting sqref=\"A1:A9\"><cfRule type=\"cellIs\" priority=\"1\" operator=\"greaterThan\"><formula>5</formula></cfRule>"
       "<cfRule type=\"dataBar\" priority=\"2\"><dataBar/></cfRule></conditionalFormatting>"
       "<dataValidations count=\"1\"><dataValidation type=\"whole\" sqref=\"B1\"><formula1>1</formula1><formula2>9</formula2></dataValidation></dataValidations>"
       "<hyperlinks><hyperlink ref=\"C1\" r:id=\"rId9\"/></hyperlinks>"
       "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\"><x14:conditionalFormattings><x14:conditionalFormatting>"
       "<x14:cfRule type=\"dataBar\" id=\"{1}\"/><x14:cfRule type=\"iconSet\" priority=\"3\"/>"  // the data bar is the plain rule's twin: not a rule of its own
       "</x14:conditionalFormatting></x14:conditionalFormattings></ext>"
       "<ext uri=\"{05C60535-1F16-4fd2-B633-F4F36F0B64E0}\"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline/><x14:sparkline/></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"
       "</worksheet>"},
      {"xl/chartsheets/sheet1.xml", "<chartsheet " + ns + "><drawing r:id=\"rId1\"/></chartsheet>"},
      {"xl/drawings/drawing1.xml",
       "<xdr:wsDr " + xdr + ">" + chart_frame +
       "<xdr:twoCellAnchor><xdr:pic><xdr:blipFill/></xdr:pic></xdr:twoCellAnchor>"
       "<xdr:twoCellAnchor><xdr:sp><xdr:spPr/></xdr:sp></xdr:twoCellAnchor>"
       "<xdr:twoCellAnchor><xdr:cxnSp/></xdr:twoCellAnchor>"
       // a form control: a shape with a macro attribute (its ctrlProps part is what counts it)
       "<mc:AlternateContent><mc:Choice Requires=\"x14\"><xdr:twoCellAnchor><xdr:sp macro=\"\" textlink=\"\"><xdr:spPr/></xdr:sp></xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>"
       // a slicer: counted from its own part, and its Fallback shape is a copy for older programs
       "<mc:AlternateContent><mc:Choice Requires=\"sle15\"><xdr:twoCellAnchor><xdr:graphicFrame><a:graphic><a:graphicData><sle:slicer name=\"S\"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor></mc:Choice>"
       "<mc:Fallback><xdr:twoCellAnchor><xdr:sp><xdr:spPr/></xdr:sp></xdr:twoCellAnchor></mc:Fallback></mc:AlternateContent>"
       "</xdr:wsDr>"},
      {"xl/drawings/drawing2.xml", "<xdr:wsDr " + xdr + ">" + chart_frame + "</xdr:wsDr>"},  // the chart sheet's chart
      {"xl/pivotTables/pivotTable1.xml", "<pivotTableDefinition/>"},
      {"xl/tables/table1.xml", "<table/>"},
      {"xl/slicers/slicer1.xml", "<slicers><slicer name=\"a\"/><slicer name=\"b\"/></slicers>"},
      {"xl/comments1.xml", "<comments><commentList><comment ref=\"A1\"/><comment ref=\"A2\"/></commentList></comments>"},
      {"xl/threadedComments/threadedComment1.xml", "<ThreadedComments><threadedComment id=\"{a}\"/><threadedComment id=\"{b}\" parentId=\"{a}\"/></ThreadedComments>"},
      {"xl/ctrlProps/ctrlProp1.xml", "<formControlPr/>"},
      {"xl/vbaProject.bin", std::string(64, '\0')},
      {"xl/externalLinks/externalLink1.xml", "<externalLink/>"},
      {"xl/connections.xml", "<connections><connection id=\"1\" name=\"Query - prices\"/></connections>"},
  };
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  io::XlsxSkipped k;
  REQUIRE(io::ImportXlsxBytes(io::WriteZip(files), &wb, &err, &warnings, &k));
  CHECK(wb.sheets.size() == 2);
  CHECK(wb.sheets[0]->GetValue(0, 0).number() == 1);  // the cells came along
  CHECK(k.charts == 2);  // the sheet's and the chart sheet's
  CHECK(k.pictures == 1);
  CHECK(k.shapes == 2);  // the shape and the connector: not the control, the slicer or the slicer's fallback
  CHECK(k.controls == 1);
  CHECK(k.pivot_tables == 1);
  CHECK(k.slicers == 2);
  CHECK(k.tables == 1);
  CHECK(k.cond_formats == 3);  // two plain rules and the icon set of the extension
  CHECK(k.validations == 1);
  CHECK(k.comments == 2);  // the threaded one has a legacy twin: not counted twice
  CHECK(k.hyperlinks == 1);
  CHECK(k.sparklines == 1);  // one group of two sparklines
  CHECK(k.frozen_sheets == 1);
  CHECK(k.protected_sheets == 1);
  CHECK(k.external_links == 1);
  CHECK(k.queries == 1);
  CHECK(k.macros);
  CHECK(k.Any());
  const std::vector<std::string> lines = k.Lines();
  CHECK(lines.size() == 17);
  CHECK(lines[0] == "Charts: 2");
  CHECK(std::find(lines.begin(), lines.end(), "Conditional formatting rules: 3") != lines.end());
  CHECK(std::find(lines.begin(), lines.end(), "Comments and notes: 2") != lines.end());
  CHECK(lines.back() == "Excel macros (YCGrid runs Python instead)");
  yc::i18n::SetCurrent(lang);
}

TEST_CASE("xlsx: what a workbook holds that a saved copy leaves out is counted, and the copy itself has nothing to skip") {
  const auto lang = yc::i18n::Current();
  yc::i18n::SetCurrent(yc::i18n::Lang::En);
  yctest::Doc t;
  const uint32_t s1 = t.sheet();
  t.Set("A1", "1");
  t.Set("A2", "2");
  CHECK_FALSE(io::XlsxExportSkipped(t.d.wb()).Any());  // cells, formulas and formats all go into the copy
  t.d.AddChart(s1, yc::model::ChartObj{});
  yc::model::ShapeObj pic;
  pic.kind = yc::model::ShapeKind::Picture;
  t.d.AddShape(s1, pic);
  t.d.AddShape(s1, yc::model::ShapeObj{});  // a rectangle
  t.d.SetNote(s1, 0, 0, "me", "a note");
  yc::model::Hyperlink h;
  h.address = "https://example.com";
  t.d.SetHyperlink(s1, 1, 0, h);
  yc::model::CfRule r;
  r.ranges = {Rect{0, 0, 1, 0}};
  r.type = yc::model::CfType::Expression;
  r.formula1 = "A1>0";
  t.d.AddCondFormat(s1, r);
  yc::model::DvRule v;
  v.ranges = {Rect::Cell(0, 1)};
  v.type = yc::model::DvType::WholeNumber;
  v.formula1 = "1";
  v.formula2 = "9";
  t.d.SetValidation(s1, Rect::Cell(0, 1), v);
  t.d.wb_mut().MutSheetById(s1)->view.freeze_row = 1;
  const io::XlsxSkipped k = io::XlsxExportSkipped(t.d.wb());
  CHECK(k.charts == 1);
  CHECK(k.pictures == 1);
  CHECK(k.shapes == 1);
  CHECK(k.comments == 1);
  CHECK(k.hyperlinks == 1);
  CHECK(k.cond_formats == 1);
  CHECK(k.validations == 1);
  CHECK(k.frozen_sheets == 1);
  CHECK(k.Lines().size() == 8);
  CHECK(k.Lines()[0] == "Charts: 1");
  // the copy opened again: what it holds is what YCGrid reads, so nothing is reported skipped
  yc::model::Workbook wb;
  std::string err;
  io::XlsxSkipped again;
  REQUIRE(io::ImportXlsxBytes(io::ExportXlsxBytes(t.d.wb()), &wb, &err, nullptr, &again));
  CHECK_FALSE(again.Any());
  CHECK(wb.sheets[0]->GetValue(0, 0).number() == 1);
  yc::i18n::SetCurrent(lang);
}

TEST_CASE("feature walk f11-15: a worksheet YCGrid writes has its sheetViews, or Excel reads row heights at 2/3") {
  // Excel 16, measured 2026-12-10: the same file without <sheetViews> opened 30 pt rows at 20, with an empty one at 30
  yctest::Doc t;
  t.Set("A1", "x");
  t.d.SetRowHeight(t.sheet(), 0, 0, 40);  // 30 pt
  std::vector<io::ZipEntry> parts;
  std::string err;
  REQUIRE(io::ReadZip(io::ExportXlsxBytes(t.d.wb()), &parts, &err));
  const auto it = std::find_if(parts.begin(), parts.end(), [](const io::ZipEntry& e) { return e.name == "xl/worksheets/sheet1.xml"; });
  REQUIRE(it != parts.end());
  const size_t views = it->data.find("<sheetViews>"), fmt = it->data.find("<sheetFormatPr");
  CHECK(views != std::string::npos);
  CHECK(views < fmt);
  CHECK(it->data.find("ht=\"30\"") != std::string::npos);
}

TEST_CASE("xlsx: the formats of whole rows and columns come along, past the cells that hold something") {
  // (Excel's workbooks and YCGrid's swapped with it, 2026-12-22: a column colored whole came in plain under its data)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "1");
  t.Set("B2", "x");
  using yc::core::Rect;
  t.d.Begin("Formats");
  t.d.ModifyStyle(sh, Rect{0, 1, yc::core::kRowEnd, 3}, [](yc::model::Style& s) { s.fill_color = yc::model::Rgb(255, 200, 0); });  // B:D
  t.d.ModifyStyle(sh, Rect{8, 0, 8, yc::core::kMaxCols - 1}, [](yc::model::Style& s) { s.bold = true; });                              // row 9
  t.d.ModifyStyle(sh, yctest::Doc::Range("C5"), [](yc::model::Style& s) { s = yc::model::Style{}; });                                 // a plain cell in them
  t.d.Commit();
  std::string err;
  yc::model::Workbook wb;
  std::vector<std::string> warnings;
  REQUIRE(yc::io::ImportXlsxBytes(yc::io::ExportXlsxBytes(t.d.wb()), &wb, &err, &warnings));
  const yc::model::Sheet& s = *wb.sheets[0];
  const yc::model::Sheet& was = *t.d.wb().sheets[0];
  for (const char* a : {"A1", "B2", "B900", "C5", "C6", "D1000000", "E3", "A9", "C9", "Z9", "XFD9", "A10"}) {
    const Rect r = yctest::Doc::Range(a);
    INFO(a);
    const yc::model::Style &now = wb.styles->Get(s.GetStyle(r.r0, r.c0)), &before = t.d.wb().styles->Get(was.GetStyle(r.r0, r.c0));
    CHECK(now.fill_color == before.fill_color);
    CHECK(now.bold == before.bold);
  }
  CHECK(wb.styles->Get(s.GetStyle(899, 1)).fill_color == yc::model::Rgb(255, 200, 0));
  CHECK(wb.styles->Get(s.GetStyle(8, 500)).bold);
  CHECK(wb.styles->Get(s.GetStyle(4, 2)).fill_color == 0);
}

TEST_CASE("xlsx: formulas that name a table's columns keep their values in a copy, and in Excel's own workbooks") {
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "Symbol");
  t.Set("B1", "Qty");
  t.Set("C1", "Twice");
  t.Set("A2", "AAPL");
  t.Set("A3", "MSFT");
  t.Set("B2", "10");
  t.Set("B3", "5");
  const uint32_t id = t.d.AddTable(sh, yctest::Doc::Range("A1:C3"), true, "");
  std::string err;
  REQUIRE(t.d.RenameTable(sh, id, "Trades", &err));
  t.Set("C2", "=[@Qty]*2");
  t.Set("C3", "=[@Qty]*2");
  const uint32_t s2 = t.d.AddSheet("Sum");
  REQUIRE(t.d.SetInput(s2, 0, 0, "=SUMIFS(Trades[Qty],Trades[Symbol],\"AAPL\")", &err));
  REQUIRE(t.d.SetInput(s2, 1, 0, "=ROWS(Trades)", &err));
  yc::model::NameDef n;
  n.name = "Qtys";
  n.refers_to = "=Trades[Qty]";
  REQUIRE(t.d.DefineName(n, &err));
  REQUIRE(t.d.SetInput(s2, 2, 0, "=SUM(Qtys)", &err));
  t.d.Recalc();
  yc::model::Workbook wb;
  REQUIRE(io::ImportXlsxBytes(io::ExportXlsxBytes(t.d.wb()), &wb, &err, nullptr));
  CHECK(wb.sheets[0]->tables->empty());
  CHECK(wb.sheets[0]->GetValue(2, 2).number() == 10);
  CHECK(yc::engine::FormulaTextOf(wb, wb.sheets[0]->id, 2, 2) == "=$B3*2");
  CHECK(wb.sheets[1]->GetValue(0, 0).number() == 10);
  CHECK(wb.sheets[1]->GetValue(1, 0).number() == 2);
  CHECK(wb.sheets[1]->GetValue(2, 0).number() == 15);

  // a workbook as Excel writes it, the table in a part of its own
  const std::string ns = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                         "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
  const std::string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
  auto text = [](const std::string& a, const std::string& v) { return "<c r=\"" + a + "\" t=\"inlineStr\"><is><t>" + v + "</t></is></c>"; };
  const std::vector<io::ZipEntry> files = {
      {"xl/workbook.xml", "<workbook " + ns + "><sheets><sheet name=\"Sum\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"Data\" sheetId=\"2\" r:id=\"rId2\"/></sheets></workbook>"},
      {"xl/_rels/workbook.xml.rels", "<Relationships><Relationship Id=\"rId1\" Type=\"" + rel + "worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"" + rel +
                                         "worksheet\" Target=\"worksheets/sheet2.xml\"/></Relationships>"},
      {"xl/worksheets/sheet1.xml", "<worksheet " + ns + "><sheetData><row r=\"1\"><c r=\"A1\"><f>SUM(Trades[Last\nqty])</f></c></row></sheetData></worksheet>"},
      {"xl/worksheets/sheet2.xml", "<worksheet " + ns + "><sheetData><row r=\"1\">" + text("A1", "Symbol") + text("B1", "Last\nqty") + text("C1", "Twice") + "</row><row r=\"2\">" + text("A2", "AAPL") +
                                       "<c r=\"B2\"><v>7</v></c><c r=\"C2\"><f>Trades[[#This Row],[Last\nqty]]*2</f></c></row></sheetData></worksheet>"},
      {"xl/worksheets/_rels/sheet2.xml.rels", "<Relationships><Relationship Id=\"rId1\" Type=\"" + rel + "table\" Target=\"../tables/table1.xml\"/></Relationships>"},
      {"xl/tables/table1.xml", "<table " + ns + " id=\"1\" name=\"Trades\" displayName=\"Trades\" ref=\"A1:C2\"><autoFilter ref=\"A1:C2\"/><tableColumns count=\"3\">"
                               "<tableColumn id=\"1\" name=\"Symbol\"/><tableColumn id=\"2\" name=\"Last_x000a_qty\"/><tableColumn id=\"3\" name=\"Twice\"/></tableColumns>"
                               "<tableStyleInfo name=\"TableStyleLight9\" showRowStripes=\"1\"/></table>"}};
  yc::model::Workbook xl;
  io::XlsxSkipped skipped;
  REQUIRE(io::ImportXlsxBytes(io::WriteZip(files), &xl, &err, nullptr, &skipped));
  CHECK(skipped.tables == 0);
  CHECK(xl.sheets[0]->GetValue(0, 0).number() == 7);
  CHECK(xl.sheets[1]->GetValue(1, 2).number() == 14);
  REQUIRE(xl.sheets[1]->tables->size() == 1);
  const yc::model::Table& tb = xl.sheets[1]->tables->front();
  CHECK(tb.name == "Trades");
  CHECK(tb.range == Rect{0, 0, 1, 2});
  CHECK(tb.style == "TableStyleLight9");
}

TEST_CASE("xlsx: a copy of a sheet with a few cells far apart is written at once, each cell in its place") {
  // a value in XFD1 and one in the sheet's last row: every cell between them was asked for, a minute for two cells
  // (found by yc_open_fuzz, whose changed files have cells anywhere)
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  t.Set("A1", "start");
  t.d.SetInput(sh, 0, 16383, "7");                 // XFD1
  t.d.SetInput(sh, 1048575, 0, "last");            // A1048576
  t.d.SetInput(sh, 1048575, 16383, "=XFD1*2");     // XFD1048576
  t.d.SetInput(sh, 70000, 300, "=A1&\"!\"");
  t.d.SetInput(sh, 300, 17, "2.5");
  t.d.ModifyStyle(sh, Rect::Cell(900000, 9000), [](yc::model::Style& s) { s.bold = true; });  // a format alone
  t.d.Recalc();
  const auto t0 = std::chrono::steady_clock::now();
  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  CHECK(std::chrono::duration<double>(std::chrono::steady_clock::now() - t0).count() < yctest::TimeLimit(3.0));
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  CHECK(d.GetValue(a, 0, 0).str() == "start");
  CHECK(d.GetValue(a, 0, 16383).AsDouble() == 7);
  CHECK(d.GetValue(a, 1048575, 0).str() == "last");
  CHECK(d.GetFormulaA1(a, 1048575, 16383) == "=XFD1*2");
  CHECK(d.GetValue(a, 1048575, 16383).AsDouble() == 14);
  CHECK(d.GetFormulaA1(a, 70000, 300) == "=A1&\"!\"");
  CHECK(d.GetValue(a, 70000, 300).str() == "start!");
  CHECK(d.GetValue(a, 300, 17).AsDouble() == 2.5);
  CHECK(d.wb().styles->Get(d.wb().sheets[0]->GetStyle(900000, 9000)).bold);
  CHECK(d.wb().sheets[0]->used.r1 == 1048575);
  CHECK(d.wb().sheets[0]->used.c1 == 16383);
}

TEST_CASE("xlsx: a long part is deflated in pieces that read back as one, and a part past the zip's 4 GB is refused") {
  // 9.5 MB of text that doesn't repeat itself much: three pieces of 4 MB, deflated side by side
  std::string big;
  big.reserve(10 << 20);
  uint64_t x = 88172645463325252ull;
  while (big.size() < 9'500'000) {
    x ^= x << 13, x ^= x >> 7, x ^= x << 17;
    big += "<c r=\"A" + std::to_string(x % 1048576) + "\"><v>" + std::to_string(static_cast<double>(x % 100000) / 7) + "</v></c>";
  }
  const std::vector<io::ZipEntry> in = {{"xl/worksheets/sheet1.xml", big}, {"small.xml", "<a/>"}, {"edge", std::string(size_t{4} << 20, 'e')}};
  const std::string zip = io::WriteZip(in);
  REQUIRE_FALSE(zip.empty());
  CHECK(zip.size() < big.size() / 2);
  std::vector<io::ZipEntry> out;
  std::string err;
  REQUIRE(io::ReadZip(zip, &out, &err));
  REQUIRE(out.size() == 3);
  CHECK(out[0].data == big);
  CHECK(out[1].data == "<a/>");
  CHECK(out[2].data == in[2].data);
  // (the limit is 4 GB; the test gives a smaller one)
  CHECK(io::WriteZip(in, 1'000'000).empty());
  CHECK(io::WriteZip({{"a", std::string(5000, 'a')}, {"b", std::string(5000, 'b')}}, 5001).size() > 0);  // each deflates to a few bytes
  CHECK(io::WriteZip({{"a", std::string(5000, 'a')}}, 5000).empty());
}

TEST_CASE("xlsx: a cell past row 1,048,576 is left out, and the person is told how many were") {
  // no .xlsx has one (Excel refuses the file); a damaged one's came in, and a sheet two thousand million rows tall
  yctest::Doc t;
  t.Set("A1", "1");
  t.Set("B2", "x");
  std::vector<io::ZipEntry> parts;
  std::string err;
  REQUIRE(io::ReadZip(io::ExportXlsxBytes(t.d.wb()), &parts, &err));
  for (io::ZipEntry& e : parts) {
    if (e.name != "xl/worksheets/sheet1.xml") continue;
    const size_t at = e.data.find("</sheetData>");
    REQUIRE(at != std::string::npos);
    e.data.insert(at, "<row r=\"1048577\"><c r=\"A1048577\"><v>5</v></c><c r=\"B1048577\"><v>6</v></c></row>"
                      "<row r=\"7\"><c r=\"C2000000000\"><v>7</v></c><c r=\"D7\"><v>8</v></c></row>");
  }
  yc::model::Workbook wb;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(io::WriteZip(parts), &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  CHECK(d.GetValue(a, 0, 0).AsDouble() == 1);
  CHECK(d.GetValue(a, 6, 3).AsDouble() == 8);
  CHECK(d.wb().sheets[0]->used.r1 == 6);
  REQUIRE(warnings.size() == 1);
  CHECK(warnings[0].rfind("3", 0) == 0);  // (three cells)
}

namespace {
// a workbook of one sheet as another program writes it: the sheet's XML (and the workbook's, when given)
std::string OneSheetXlsx(const std::string& sheet_xml, const std::string& workbook_xml = {}, const std::string& shared_strings = {}) {
  const std::string main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const std::string rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  std::vector<io::ZipEntry> parts = {
      {"[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"application/xml\"/></Types>"},
      {"_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"" + rel_ns +
                          "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"},
      {"xl/workbook.xml", workbook_xml.empty() ? "<workbook xmlns=\"" + main_ns + "\" xmlns:r=\"" + rel_ns + "\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"
                                               : workbook_xml},
      {"xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"" + rel_ns +
                                         "/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                                         (shared_strings.empty() ? "" : "<Relationship Id=\"rId2\" Type=\"" + rel_ns + "/sharedStrings\" Target=\"sharedStrings.xml\"/>") + "</Relationships>"},
      {"xl/worksheets/sheet1.xml", sheet_xml}};
  if (!shared_strings.empty()) parts.push_back({"xl/sharedStrings.xml", shared_strings});
  return io::WriteZip(parts);
}
const char kMainNs[] = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
}  // namespace

TEST_CASE("xlsx: a workbook whose elements have a prefix opens (the Open XML SDK's x:, ClosedXML)") {
  // <x:workbook xmlns:x="...main">: "The workbook has no sheets." The relationships' prefix may be another than r too
  const std::string ns = kMainNs;
  const std::string wbx = "<x:workbook xmlns:x=\"" + ns + "\" xmlns:rel=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><x:sheets>"
                          "<x:sheet name=\"Report\" sheetId=\"1\" rel:id=\"rId1\"/></x:sheets></x:workbook>";
  const std::string sheet = "<x:worksheet xmlns:x=\"" + ns + "\"><x:sheetData><x:row r=\"1\"><x:c r=\"A1\"><x:v>7</x:v></x:c><x:c r=\"B1\" t=\"inlineStr\"><x:is><x:t>text</x:t></x:is></x:c>"
                            "<x:c r=\"C1\"><x:f>A1*2</x:f><x:v>14</x:v></x:c></x:row></x:sheetData><x:mergeCells count=\"1\"><x:mergeCell ref=\"A3:B3\"/></x:mergeCells></x:worksheet>";
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(OneSheetXlsx(sheet, wbx), &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  REQUIRE(d.wb().sheets.size() == 1);
  CHECK(d.wb().sheets[0]->name == "Report");
  const uint32_t a = d.wb().sheets[0]->id;
  CHECK(d.GetValue(a, 0, 0).AsDouble() == 7);
  CHECK(d.GetValue(a, 0, 1).str() == "text");
  CHECK(d.GetFormulaA1(a, 0, 2) == "=A1*2");
  CHECK(d.GetValue(a, 0, 2).AsDouble() == 14);
  CHECK(d.wb().sheets[0]->merges->size() == 1);
}

TEST_CASE("xlsx: rows written without their number follow the row before") {
  // the format lets r be left out of a row as of a cell: such rows were left out, and the sheet came in empty
  const std::string sheet = std::string("<worksheet xmlns=\"") + kMainNs +
                            "\"><sheetData><row><c><v>1</v></c><c><v>2</v></c></row><row><c t=\"inlineStr\"><is><t>x</t></is></c></row>"
                            "<row r=\"5\"><c><v>5</v></c><c r=\"D5\"><v>6</v></c><c><v>7</v></c></row><row><c><v>8</v></c></row></sheetData></worksheet>";
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(OneSheetXlsx(sheet), &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  CHECK(d.GetValue(a, 0, 0).AsDouble() == 1);
  CHECK(d.GetValue(a, 0, 1).AsDouble() == 2);
  CHECK(d.GetValue(a, 1, 0).str() == "x");
  CHECK(d.GetValue(a, 4, 0).AsDouble() == 5);
  CHECK(d.GetValue(a, 4, 3).AsDouble() == 6);
  CHECK(d.GetValue(a, 4, 4).AsDouble() == 7);
  CHECK(d.GetValue(a, 5, 0).AsDouble() == 8);
}

TEST_CASE("xlsx: _x000D_ and the other escapes of a text are read as Excel writes them, and written the same way") {
  // Excel writes a carriage return as _x000D_ (a text with Windows line ends), and an underscore before what reads
  // like an escape as _x005F_: the cell showed line1_x000D_, and a CR written here came back as a line feed or not at all
  const std::string sst = std::string("<sst xmlns=\"") + kMainNs +
                          "\"><si><t>line1_x000D_\nline2</t></si><si><t>_x0041__x005F_x0041_</t></si><si><r><t>a_x0009_b</t></r><r><t>_x4E2D_</t></r></si>"
                          "<si><t>_xD83D__xDE00_ _x12 _xZZZZ_ _x005f_</t></si></sst>";
  const std::string sheet = std::string("<worksheet xmlns=\"") + kMainNs +
                            "\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\"><v>1</v></c><c r=\"C1\" t=\"s\"><v>2</v></c><c r=\"D1\" t=\"s\"><v>3</v></c>"
                            "<c r=\"E1\" t=\"str\"><f>\"a\"&amp;CHAR(13)</f><v>a_x000D_</v></c></row></sheetData></worksheet>";
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(OneSheetXlsx(sheet, {}, sst), &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  CHECK(d.GetValue(a, 0, 0).str() == "line1\r\nline2");
  CHECK(d.GetValue(a, 0, 1).str() == "A_x0041_");
  CHECK(d.GetValue(a, 0, 2).str() == "a\tb\344\270\255");
  CHECK(d.GetValue(a, 0, 3).str() == "\360\237\230\200 _x12 _xZZZZ_ _");
  CHECK(d.GetValue(a, 0, 4).str() == "a\r");
  // written again and read again: every text as it was
  yctest::Doc t;
  const char* texts[] = {"line1\r\nline2", "cr\ronly", "A_x0041_", "_x000D_ as text", "bell\a and \x01", "plain _x and _xyz_ and _x12345_", "tab\tand\nfeed", "\344\270\255_x4E2D_",
                         "\xEF\xBF\xBE and \xEF\xBF\xBF, which XML can't hold either"};
  uint32_t row = 0;
  for (const char* text : texts) t.d.SetValue(t.sheet(), row++, 0, yc::core::Value::String(text));
  yc::model::Workbook back;
  REQUIRE(io::ImportXlsxBytes(io::ExportXlsxBytes(t.d.wb()), &back, &err, &warnings));
  yc::engine::Document again(std::move(back));
  row = 0;
  for (const char* text : texts) {
    INFO(text);
    CHECK(again.GetValue(again.wb().sheets[0]->id, row++, 0).str() == text);
  }
}

TEST_CASE("xlsx: a copy holds only number formats Excel takes, so Excel opens it") {
  // Excel calls a workbook damaged for one format code its reader doesn't take: a copy of any workbook with YCGrid's
  // own timestamp formats ([epoch], a time zone, seconds to nine places) or [mul=], or with NT$ #,##0, didn't open in
  // Excel (measured in Excel 16). The copy holds each code as formula::ExcelFormatCode gives it, and says how many
  // of them show something else there. The values are the same.
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const char* codes[] = {"[epoch][utc]yyyy-mm-dd hh:mm:ss.000000000", "[EPOCH]hh:mm:ss", "[mul=10000]0.0\"bp\"", "[tz=+08:00]yyyy/m/d h:mm", "h:mm:ss.000000",
                         "[utc]h:mm:ss.000", "yyyy-mm-dd hh:mm:ss.000", "#,##0.00;[Red]-#,##0.00", "0.0\"[epoch]\"", "[h]:mm:ss", "[$-404]e/m/d",
                         "NT$ #,##0", "[>0]0;[<0]-0;[=0]\"-\"", "[Purple]0.0"};
  for (uint32_t i = 0; i < std::size(codes); ++i) {
    t.d.SetValue(sh, i, 0, yc::core::Value::Number(1729658400.125 + i));
    const uint32_t nf = t.d.wb_mut().styles.mut().InternString(codes[i]);
    t.d.ModifyStyle(sh, Rect::Cell(i, 0), [nf](yc::model::Style& s) { s.numfmt = nf; });
  }
  CHECK(io::XlsxExportSkipped(t.d.wb()).own_formats == 5);  // (the two timestamps, the multiplier, the six places, the three conditions)
  CHECK(io::XlsxExportSkipped(t.d.wb()).Any());
  std::vector<io::ZipEntry> parts;
  std::string err;
  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  REQUIRE(io::ReadZip(bytes, &parts, &err));
  std::string styles;
  for (const io::ZipEntry& e : parts) {
    if (e.name == "xl/styles.xml") styles = e.data;
  }
  CHECK(styles.find("[epoch]&quot;") != std::string::npos);  // (quoted: text, as it was)
  CHECK(styles.find("formatCode=\"[epoch") == std::string::npos);
  CHECK(styles.find("[EPOCH]") == std::string::npos);
  CHECK(styles.find("mul=") == std::string::npos);
  CHECK(styles.find("tz=") == std::string::npos);
  CHECK(styles.find("[utc]") == std::string::npos);
  CHECK(styles.find("ss.0000") == std::string::npos);
  CHECK(styles.find("[=0]") == std::string::npos);
  CHECK(styles.find("Purple") == std::string::npos);
  CHECK(styles.find("formatCode=\"NT$") == std::string::npos);
  CHECK(styles.find("formatCode=\"&quot;NT&quot;$ #,##0\"") != std::string::npos);
  CHECK(styles.find("formatCode=\"yyyy/m/d h:mm\"") != std::string::npos);
  CHECK(styles.find("formatCode=\"h:mm:ss.000\"") != std::string::npos);
  CHECK(styles.find("formatCode=\"yyyy-mm-dd hh:mm:ss.000\"") != std::string::npos);
  CHECK(styles.find("[$-404]e/m/d") != std::string::npos);
  yc::model::Workbook wb;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  for (uint32_t i = 0; i < std::size(codes); ++i) CHECK(d.GetValue(a, i, 0).AsDouble() == 1729658400.125 + i);
  const auto code_of = [&](uint32_t row) { return d.wb().styles->NumberFormat(d.wb().styles->Get(d.wb().sheets[0]->GetStyle(row, 0))); };
  CHECK(code_of(0) == "General");
  CHECK(code_of(4) == "h:mm:ss.000");
  CHECK(code_of(7) == "#,##0.00;[Red]-#,##0.00");
  CHECK(code_of(8) == "0.0\"[epoch]\"");
  CHECK(code_of(9) == "[h]:mm:ss");  // (a built-in one: by its number)
  CHECK(code_of(11) == "\"NT\"$ #,##0");
  CHECK(code_of(12) == "General");
  CHECK(code_of(13) == "0.0");
}

TEST_CASE("xlsx: a copy holds only formulas Excel takes, so Excel opens it") {
  // Excel calls a workbook damaged for one formula past its limits (measured in Excel 16, one formula a workbook):
  // a text of more than 255 characters, which a script in =PY("...") or a long address has, is written as pieces
  // joined with &; an error value the file format doesn't have is #VALUE!; and where Excel has no form for the
  // formula (more than 64 functions deep, a link to a workbook by its number) the cell's value goes alone.
  yctest::Doc t;
  const uint32_t sh = t.sheet();
  const std::string long_text = std::string(300, 'a') + "\"\"" + std::string(300, 'b') + "\xE5\xAD\x97";  // 602 characters
  std::string deep = "1";
  for (int i = 0; i < 70; ++i) deep = "IF(TRUE," + deep + ",0)";
  REQUIRE(t.d.SetFormula(sh, 0, 0, "LEN(\"" + long_text + "\")"));
  REQUIRE(t.d.SetFormula(sh, 1, 0, "IF(FALSE,#CALC!,5)"));
  REQUIRE(t.d.SetFormula(sh, 2, 0, "[1]Sheet1!A1+1"));
  REQUIRE(t.d.SetFormula(sh, 3, 0, "" + deep));
  REQUIRE(t.d.SetFormula(sh, 4, 0, "LEN(INDEX({\"" + std::string(300, 'c') + "\",\"d\"},1))"));
  REQUIRE(t.d.SetFormula(sh, 5, 0, "LEN(\"" + std::string(255, 'e') + "\")"));
  REQUIRE(t.d.SetFormula(sh, 6, 0, "SUM('[2]Other sheet'!A1:A2)"));
  yc::model::NameDef linked;
  linked.name = "Linked";
  linked.refers_to = "=[1]Sheet1!$A$1";
  std::string err;
  REQUIRE(t.d.DefineName(linked, &err));
  yc::model::NameDef kept;
  kept.name = "Kept";
  kept.refers_to = "=LEN(\"" + std::string(260, 'k') + "\")";
  REQUIRE(t.d.DefineName(kept, &err));
  t.d.Recalc();
  CHECK(t.d.GetValue(sh, 0, 0).AsDouble() == 602);
  CHECK(t.d.GetValue(sh, 3, 0).AsDouble() == 1);
  std::vector<io::ZipEntry> parts;
  const std::string bytes = io::ExportXlsxBytes(t.d.wb());
  REQUIRE(io::ReadZip(bytes, &parts, &err));
  std::string sheet, book;
  for (const io::ZipEntry& e : parts) {
    if (e.name == "xl/worksheets/sheet1.xml") sheet = e.data;
    if (e.name == "xl/workbook.xml") book = e.data;
  }
  // no text of more than 255 characters between quotes
  size_t longest = 0;
  for (size_t at = sheet.find("&quot;"); at != std::string::npos;) {
    const size_t end = sheet.find("&quot;", at + 6);
    if (end == std::string::npos) break;
    longest = std::max(longest, end - at - 6);
    at = sheet.find("&quot;", end + 6);
  }
  CHECK(longest <= 255);
  CHECK(sheet.find("&quot;&amp;&quot;") != std::string::npos);
  CHECK(sheet.find("#CALC!") == std::string::npos);
  CHECK(sheet.find("IF(FALSE,#VALUE!,5)") != std::string::npos);
  CHECK(sheet.find("[1]") == std::string::npos);
  CHECK(sheet.find("[2]") == std::string::npos);
  CHECK(sheet.find("IF(TRUE,IF(TRUE,") == std::string::npos);
  CHECK(sheet.find("ccc") == std::string::npos);
  CHECK(sheet.find(std::string(255, 'e')) != std::string::npos);
  CHECK(book.find("Linked") == std::string::npos);
  CHECK(book.find("Kept") != std::string::npos);
  yc::model::Workbook wb;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(bytes, &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  d.Recalc();
  CHECK(d.GetValue(a, 0, 0).AsDouble() == 602);  // (the pieces are the text)
  CHECK_FALSE(d.GetFormulaA1(a, 0, 0).empty());
  CHECK(d.GetValue(a, 1, 0).AsDouble() == 5);
  CHECK(d.GetFormulaA1(a, 2, 0).empty());
  CHECK(d.GetValue(a, 3, 0).AsDouble() == 1);
  CHECK(d.GetFormulaA1(a, 3, 0).empty());
  CHECK(d.GetValue(a, 4, 0).AsDouble() == 300);
  CHECK(d.GetFormulaA1(a, 4, 0).empty());
  CHECK(d.GetValue(a, 5, 0).AsDouble() == 255);
  CHECK_FALSE(d.GetFormulaA1(a, 5, 0).empty());
  CHECK(d.GetFormulaA1(a, 6, 0).empty());
}

TEST_CASE("xlsx: a formula that reads another workbook keeps the value the file has") {
  // Excel writes a link to another workbook by its number ([1]Sheet1!A1) and keeps what that workbook held in a part
  // of its own, which isn't read here. The formula calculated as if the other workbook were empty: =[1]Sheet1!A1+4
  // showed 4 where the file, and Excel, had 5, and so did every cell that reads it. Such a cell keeps the file's
  // value, and what is said after the open counts them.
  const std::string main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const std::string rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const std::string wbx = "<workbook xmlns=\"" + main_ns + "\" xmlns:r=\"" + rel_ns + "\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
                          "<definedNames><definedName name=\"Twice\">Linked*2</definedName><definedName name=\"Linked\">[1]Sheet1!$A$3</definedName>"
                          "<definedName name=\"Local\">Sheet1!$A$1</definedName></definedNames></workbook>";
  const std::string sheet =
      "<worksheet xmlns=\"" + main_ns + "\"><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>[1]Sheet1!A1+4</f><v>5</v></c><c r=\"C1\"><f>B1*10</f><v>50</v></c>"
      "<c r=\"D1\"><f>Linked*2</f><v>6</v></c><c r=\"E1\"><f>Twice+1</f><v>13</v></c><c r=\"F1\" t=\"str\"><f>\"[1]x\"&amp;A1</f><v>[1]x1</v></c>"
      "<c r=\"G1\"><f>Local+1</f><v>2</v></c></row>"
      "<row r=\"2\"><c r=\"B2\"><f>'C:\\data\\[other.xlsx]Sheet 1'!A1+7</f><v>8</v></c><c r=\"C2\"><f>SUM('[2]Data'!A1:A3)</f><v>60</v></c>"
      "<c r=\"D2\"><f>[1]!Total</f><v>9</v></c><c r=\"E2\" t=\"e\"><f>[3]Gone!A1</f><v>#REF!</v></c>"
      "<c r=\"F2\" t=\"str\"><f>[1]Sheet1!B1&amp;\"\"</f><v>text</v></c></row>"
      "<row r=\"3\"><c r=\"A3\"><f t=\"shared\" ref=\"A3:A5\" si=\"0\">[1]Sheet1!A3*2</f><v>10</v></c></row>"
      "<row r=\"4\"><c r=\"A4\"><f t=\"shared\" si=\"0\"/><v>12</v></c></row>"
      "<row r=\"5\"><c r=\"A5\"><f t=\"shared\" si=\"0\"/><v>14</v></c></row>"
      "<row r=\"6\"><c r=\"B6\"><f>SUM(A3:A5)</f><v>36</v></c></row>"
      "</sheetData></worksheet>";
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(OneSheetXlsx(sheet, wbx), &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  d.Recalc();
  struct Cell {
    uint32_t r, c;
    double value;
    bool formula;
  };
  for (const Cell& x : {Cell{0, 1, 5, false}, Cell{0, 2, 50, true}, Cell{0, 3, 6, false}, Cell{0, 4, 13, false}, Cell{0, 6, 2, true}, Cell{1, 1, 8, false},
                        Cell{1, 2, 60, false}, Cell{1, 3, 9, false}, Cell{2, 0, 10, false}, Cell{3, 0, 12, false}, Cell{4, 0, 14, false}, Cell{5, 1, 36, true}}) {
    INFO("row " << x.r << " column " << x.c);
    CHECK(d.GetValue(a, x.r, x.c).AsDouble() == x.value);
    CHECK(d.GetFormulaA1(a, x.r, x.c).empty() != x.formula);
  }
  CHECK(d.GetValue(a, 0, 5).str() == "[1]x1");  // (a text with a bracket in it reads no workbook)
  CHECK_FALSE(d.GetFormulaA1(a, 0, 5).empty());
  CHECK(d.GetValue(a, 1, 4).IsError());
  CHECK(d.GetFormulaA1(a, 1, 4).empty());
  CHECK(d.GetValue(a, 1, 5).str() == "text");
  CHECK(d.GetFormulaA1(a, 1, 5).empty());
  bool said = false;
  for (const std::string& w : warnings) said = said || w.rfind("11", 0) == 0;
  CHECK(said);
}

TEST_CASE("xlsx: a cell of type d holds an ISO date, as Excel writes the dates of a Strict Open XML workbook") {
  // Excel's Strict Open XML Spreadsheet format writes every date as text (2026-12-25T09:30:00.000) in a cell of type
  // "d", and some programs write theirs that way. Read as a number, such a cell was its year (2026), and a formula
  // that reads it calculated from that. The values are what Excel wrote for these serials (Excel 16).
  const std::string strict = "http://purl.oclc.org/ooxml/spreadsheetml/main";
  const std::string sheet =
      "<worksheet xmlns=\"" + strict + "\"><sheetData>"
      "<row r=\"1\"><c r=\"A1\" t=\"d\"><v>2026-12-25</v></c><c r=\"B1\" t=\"d\"><v>2026-12-25T09:30:00.00000020954757600</v></c>"
      "<c r=\"C1\" t=\"d\"><v>18:00:00.000</v></c><c r=\"D1\" t=\"d\"><f>A1+1</f><v>2026-12-26</v></c><c r=\"E1\" t=\"d\"><v>1899-12-31</v></c>"
      "<c r=\"F1\" t=\"d\"><v>1900-02-28</v></c><c r=\"G1\" t=\"d\"><v>1900-03-01</v></c><c r=\"H1\" t=\"d\"><v>2026-12-25T23:59:58.99999976623803075</v></c>"
      "<c r=\"I1\" t=\"d\"><v>2026-12-25T09:30:00Z</v></c><c r=\"J1\" t=\"d\"><v>2026-12-25T09:30:00+08:00</v></c><c r=\"K1\" t=\"d\"><v>not a date</v></c>"
      "<c r=\"L1\" t=\"d\"><v>2026-12-25T09:30</v></c><c r=\"M1\"><v>2026</v></c></row>"
      "</sheetData></worksheet>";
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(OneSheetXlsx(sheet), &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  d.Recalc();
  const auto near = [&](uint32_t c, double want) { return std::abs(d.GetValue(a, 0, c).AsDouble() - want) < 1e-9; };
  CHECK(d.GetValue(a, 0, 0).AsDouble() == 46381);
  CHECK(near(1, 46381.395833333336));
  CHECK(d.GetValue(a, 0, 2).AsDouble() == 0.75);
  CHECK(d.GetValue(a, 0, 3).AsDouble() == 46382);  // (the formula, from the date)
  CHECK(d.GetValue(a, 0, 4).AsDouble() == 1);
  CHECK(d.GetValue(a, 0, 5).AsDouble() == 60);
  CHECK(d.GetValue(a, 0, 6).AsDouble() == 61);
  CHECK(near(7, 46381.999988425923));
  CHECK(near(8, 46381.395833333336));
  CHECK(near(9, 46381.395833333336));
  CHECK(d.GetValue(a, 0, 10).str() == "not a date");
  CHECK(near(11, 46381.395833333336));
  CHECK(d.GetValue(a, 0, 12).AsDouble() == 2026);
}

TEST_CASE("xlsx: a formula that isn't written as an array formula means one value, as Excel reads it") {
  // Excel before 365, and most libraries still, write every formula plain. Such a formula means one value: where a
  // single value is expected and a reference of several cells stands, Excel takes the cell of the formula's own row
  // or column, and shows an @ there. Read as array formulas, =VLOOKUP(A:A,...), =A:A&B:B and =Qty*Price (names of
  // columns) spilled over the sheet or were #VALUE!: 131 of 176 measured cells differed from Excel. The table is what
  // Excel 16 makes of each formula in a row among the data's and in one outside them.
  struct Plain {
    const char* formula;
    int row;
    const char* excel;
    char kind;
    const char* value;
  };
  static const Plain kPlain[] = {
#include "excel_plain_formulas.inc"
  };
  const std::string main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const std::string rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  std::map<int, std::map<int, std::string>> cells;  // row, column: the cell
  const auto text = [&](int row, int col, const char* s) {
    cells[row][col] = "<c r=\"" + yc::core::CellA1(static_cast<uint32_t>(row - 1), static_cast<uint32_t>(col)) + "\" t=\"inlineStr\"><is><t>" + s + "</t></is></c>";
  };
  const auto number = [&](int row, int col, double v) {
    char b[40];
    std::snprintf(b, sizeof b, "%.17g", v);
    cells[row][col] = "<c r=\"" + yc::core::CellA1(static_cast<uint32_t>(row - 1), static_cast<uint32_t>(col)) + "\"><v>" + b + "</v></c>";
  };
  const auto formula = [&](int row, int col, std::string f) {
    for (size_t at = 0; (at = f.find_first_of("&<>", at)) != std::string::npos;) {
      const char* e = f[at] == '&' ? "&amp;" : f[at] == '<' ? "&lt;" : "&gt;";
      f.replace(at, 1, e);
      at += std::strlen(e);
    }
    cells[row][col] = "<c r=\"" + yc::core::CellA1(static_cast<uint32_t>(row - 1), static_cast<uint32_t>(col)) + "\"><f>" + f + "</f></c>";
  };
  // the cells the formulas read (the GRID of scripts/measure_excel_functions.py)
  int c = 0;
  for (const char* h : {"Symbol", "Side", "Qty", "Price"}) text(1, c++, h);
  struct Trade {
    const char* symbol;
    const char* side;
    double qty, price;
  };
  int row = 2;
  for (const Trade& tr : {Trade{"S1", "Buy", 100, 320.5}, Trade{"S2", "Sell", 250, 410.25}, Trade{"S1", "Sell", 50, 322}, Trade{"S3", "Buy", 300, 150.75},
                          Trade{"S2", "Buy", 120, 408.5}, Trade{"S1", "Buy", 80, 325.25}, Trade{"S3", "Sell", 60, 152}, Trade{"S2", "Sell", 90, 412},
                          Trade{"S1", "Sell", 40, 318.75}, Trade{"S3", "Buy", 500, 149.5}}) {
    text(row, 0, tr.symbol);
    text(row, 1, tr.side);
    number(row, 2, tr.qty);
    number(row, 3, tr.price);
    ++row;
  }
  text(1, 5, "Symbol"), text(1, 6, "Qty"), text(2, 5, "S1"), text(2, 6, "&gt;80"), text(4, 5, "Symbol"), text(4, 6, "Qty"), text(5, 5, "S3"), number(5, 6, 500);
  formula(1, 12, "1+1");
  const double xs[] = {2, 4, 4, 5, 7, 9, 10, 12, 15, 18}, ys[] = {1.5, 3.9, 4.1, 5.5, 6.8, 9.4, 9.9, 12.7, 14.6, 18.2};
  const double rs[] = {0.012, -0.008, 0.021, -0.015, 0.004, 0.017, -0.022, 0.009, 0.013, -0.005};
  for (int i = 0; i < 10; ++i) number(i + 2, 7, xs[i]), number(i + 2, 8, ys[i]), number(i + 2, 9, rs[i]);
  const double months[] = {112, 118, 132, 129, 121, 135, 148, 148, 136, 119, 104, 118};
  for (int i = 0; i < 12; ++i) number(i + 2, 10, months[i]), number(i + 2, 11, i + 1);
  for (size_t k = 0; k < std::size(kPlain); ++k) formula(kPlain[k].row, 26 + static_cast<int>(k / 2), kPlain[k].formula);
  std::string rows;
  for (const auto& [r, line] : cells) {
    rows += "<row r=\"" + std::to_string(r) + "\">";
    for (const auto& [col, cell] : line) rows += cell;
    rows += "</row>";
  }
  const std::string wbx = "<workbook xmlns=\"" + main_ns + "\" xmlns:r=\"" + rel_ns + "\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
                          "<definedNames><definedName name=\"One\">Sheet1!$H$2</definedName><definedName name=\"Price\">Sheet1!$D:$D</definedName>"
                          "<definedName name=\"Qty\">Sheet1!$C:$C</definedName><definedName name=\"Rate\">0.05</definedName>"
                          "<definedName name=\"Sym\">Sheet1!$A$2:$A$11</definedName></definedNames></workbook>";
  yc::model::Workbook wb;
  std::string err;
  std::vector<std::string> warnings;
  REQUIRE(io::ImportXlsxBytes(OneSheetXlsx("<worksheet xmlns=\"" + main_ns + "\"><sheetData>" + rows + "</sheetData></worksheet>", wbx), &wb, &err, &warnings));
  yc::engine::Document d(std::move(wb));
  const uint32_t a = d.wb().sheets[0]->id;
  d.Recalc();
  size_t failed = 0;
  for (size_t k = 0; k < std::size(kPlain); ++k) {
    const Plain& x = kPlain[k];
    const uint32_t r = static_cast<uint32_t>(x.row - 1), col = 26 + static_cast<uint32_t>(k / 2);
    const yc::core::Value v = d.GetValue(a, r, col);
    bool same = true;
    switch (x.kind) {
      case 'n': {
        const double want = std::atof(x.value);
        same = v.IsNumeric() && std::abs(v.AsDouble() - want) <= 1e-9 * std::max(1.0, std::abs(want));
        break;
      }
      case 's': same = v.IsString() && v.str() == x.value; break;
      case 'b': same = v.IsBool() && v.boolean() == (std::string(x.value) == "True"); break;
      case 'e': same = v.IsError() && std::string(yc::core::ErrorText(v.error())) == x.value; break;
      default: same = v.IsEmpty() || (v.IsNumeric() && v.AsDouble() == 0) || (v.IsString() && v.str().empty());
    }
    // (an intersection of two references is written with brackets here: @(A1:A3 A2:C2))
    const bool as_excel = std::strchr(x.excel, ' ') != nullptr || d.GetFormulaA1(a, r, col) == std::string("=") + x.excel;
    if ((!same || !as_excel) && ++failed <= 12) {
      INFO("=" << x.formula << " in row " << x.row << ": Excel reads =" << x.excel << " and has " << x.value << "; here " << d.GetFormulaA1(a, r, col) << " is "
               << yc::engine::DisplayTextOf(v, "General"));
      CHECK(same);
      CHECK(as_excel);
    }
  }
  CHECK(failed == 0);
  // ... and a formula many cells share (a column Excel filled down) is read the same way
  const std::string shared =
      "<worksheet xmlns=\"" + main_ns + "\"><sheetData>"
      "<row r=\"1\"><c r=\"A1\"><v>10</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">A:A*2</f><v>20</v></c></row>"
      "<row r=\"2\"><c r=\"A2\"><v>11</v></c><c r=\"B2\"><f t=\"shared\" si=\"0\"/><v>22</v></c></row>"
      "<row r=\"3\"><c r=\"A3\"><v>12</v></c><c r=\"B3\"><f t=\"shared\" si=\"0\"/><v>24</v></c></row>"
      "</sheetData></worksheet>";
  yc::model::Workbook wb2;
  REQUIRE(io::ImportXlsxBytes(OneSheetXlsx(shared), &wb2, &err, &warnings));
  yc::engine::Document d2(std::move(wb2));
  d2.Recalc();
  const uint32_t a2 = d2.wb().sheets[0]->id;
  for (uint32_t r = 0; r < 3; ++r) {
    CHECK(d2.GetFormulaA1(a2, r, 1) == "=@A:A*2");
    CHECK(d2.GetValue(a2, r, 1).AsDouble() == (10 + r) * 2);
  }
  // an array formula is as it was: Excel wrote it that way because it is one
  const std::string array =
      "<worksheet xmlns=\"" + main_ns + "\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"C1\" cm=\"1\"><f t=\"array\" ref=\"C1:C2\">A1:A2*2</f><v>2</v></c></row>"
      "<row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"C2\"><v>4</v></c></row></sheetData></worksheet>";
  yc::model::Workbook wb3;
  REQUIRE(io::ImportXlsxBytes(OneSheetXlsx(array), &wb3, &err, &warnings));
  yc::engine::Document d3(std::move(wb3));
  d3.Recalc();
  CHECK(d3.GetFormulaA1(d3.wb().sheets[0]->id, 0, 2) == "=A1:A2*2");
  CHECK(d3.GetValue(d3.wb().sheets[0]->id, 1, 2).AsDouble() == 4);
}
