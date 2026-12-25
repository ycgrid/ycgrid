# SPDX-License-Identifier: Apache-2.0
r"""Workbooks as other programs write them, opened in a hidden YCGrid and compared with what was written.

    <YCGrid>\runtime\python\python.exe -E -s scripts\xlsx_from_others.py [--packages DIR] [--exe path]

YCGrid's own copies and Excel's files are what the other tools open; a trader's files also come from a broker's .NET
back end, a Java report server, or a colleague's pandas. Made by hand here, with the zip and the XML each of them
writes: sizes after the data (Java's ZipOutputStream, Apache POI), zip64 fields on small parts, inline strings, rows
and cells without their r, shared strings with runs, phonetic text and _x000D_, shared formulas, every element with a
prefix (the Open XML SDK, ClosedXML), targets from the root, the strict namespace, the 1904 date system, _xlfn.
prefixes, cells out of order. With --packages DIR (pip install openpyxl XlsxWriter --target DIR; YCGrid's Python has
pandas), also the files openpyxl, XlsxWriter and pandas.to_excel write. Every cell's value and the formulas named are
compared; exit code 1 when a file doesn't open or a cell differs.
"""
import argparse, sys, os, io, zipfile, datetime, math, time
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
ap.add_argument("--packages", default="", help="a folder with openpyxl and XlsxWriter (pip install --target)")
ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
a = ap.parse_args()
exe = a.exe
sys.path.insert(0, os.path.join(os.path.dirname(exe), "python"))
if a.packages:
    sys.path.append(a.packages)
import yc
import tempfile
out = tempfile.mkdtemp(prefix="yc_xlsx_others_")
bad = []


def opened(path, sheet=None):
    """{'A1': value} of the used range, and the formulas, of a sheet of the file."""
    p = yc.launch(path, hidden=True, exe=exe, lang="en", timeout=60)
    try:
        X = yc.excel
        ws = X.Worksheets(sheet) if sheet else X.ActiveSheet
        ur = ws.UsedRange
        r0, c0 = ur.Row, ur.Column
        vals, forms, texts = ur.Value2, ur.Formula, None
        if not isinstance(vals, list): vals, forms = [[vals]], [[forms]]
        got = {}
        for i, row in enumerate(vals):
            for j, v in enumerate(row):
                if v is not None and v != "":
                    got[f"{chr(64 + c0 + j)}{r0 + i}"] = (v if isinstance(v, (int, float, str, bool)) else str(v), forms[i][j])
        names = [X.Worksheets(k + 1).Name for k in range(X.Worksheets.Count)]
        return got, names, ws
    finally:
        p.terminate()

def same(a, b):
    if isinstance(a, bool) or isinstance(b, bool): return a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)): return a == b or abs(a - b) <= 1e-12 * max(abs(a), abs(b))
    return a == b

def check(name, path, want, sheet=None, formulas=None, sheets=None):
    try:
        got, names, _ = opened(path, sheet)
    except Exception as e:
        bad.append(name); print(f"FAIL {name}: doesn't open: {type(e).__name__}: {str(e)[:160]}"); return
    diffs = []
    for cell, v in want.items():
        g = got.get(cell, (None, None))[0]
        if not same(g, v): diffs.append(f"{cell}: wrote {v!r}, got {g!r}")
    for cell in got:
        if cell not in want: diffs.append(f"{cell}: nothing written, got {got[cell][0]!r}")
    for cell, f in (formulas or {}).items():
        g = got.get(cell, (None, None))[1]
        if g != f: diffs.append(f"{cell} formula: wrote {f!r}, got {g!r}")
    if sheets and names != sheets: diffs.append(f"sheets: wrote {sheets!r}, got {names!r}")
    if diffs:
        bad.append(name); print(f"FAIL {name}: " + "; ".join(diffs[:6]) + (f" (+{len(diffs) - 6} more)" if len(diffs) > 6 else ""))
    else:
        print(f"ok   {name} ({len(want)} cells)")

def serial(d):
    if isinstance(d, datetime.datetime): return (d - datetime.datetime(1899, 12, 30)).total_seconds() / 86400
    return (d - datetime.date(1899, 12, 30)).days

# ---------------- real libraries ----------------
try:
    import openpyxl, xlsxwriter
    import pandas as pd, numpy as np
    LIBRARIES = True
except ImportError:
    LIBRARIES = False

def lib_openpyxl():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Data \u4e00"
    rows = [["Symbol", "Qty", "Price", "When", "Flag", "Note"],
            ["2330", 1000, 1052.5, datetime.datetime(2026, 12, 25, 9, 30), True, "\u53f0\u7a4d\u96fb"],
            ["0050", -5, 0.1 + 0.2, datetime.date(2026, 1, 5), False, "line1\nline2"],
            ["AAPL", 0, 1e-12, None, None, "  spaces  "],
            ["x", 2**53, -1e300, datetime.time(13, 45, 30), True, "=not a formula"]]
    for r in rows: ws.append(r)
    ws["A8"] = "=SUM(B2:B5)"; ws["B8"] = "=B2*C2"; ws["C8"] = '=IF(E2,"y","n")'
    ws.merge_cells("A10:C10"); ws["A10"] = "merged"
    ws.column_dimensions["A"].width = 20
    ws2 = wb.create_sheet("it's 2"); ws2["B2"] = 5; ws2["B3"] = "=B2+'Data \u4e00'!B2"
    p = os.path.join(out, "openpyxl.xlsx"); wb.save(p)
    want = {"A1": "Symbol", "B1": "Qty", "C1": "Price", "D1": "When", "E1": "Flag", "F1": "Note",
            "A2": "2330", "B2": 1000, "C2": 1052.5, "D2": serial(datetime.datetime(2026, 12, 25, 9, 30)), "E2": True, "F2": "\u53f0\u7a4d\u96fb",
            "A3": "0050", "B3": -5, "C3": 0.1 + 0.2, "D3": serial(datetime.date(2026, 1, 5)), "E3": False, "F3": "line1\nline2",
            "A4": "AAPL", "B4": 0, "C4": 1e-12, "F4": "  spaces  ",
            "A5": "x", "B5": 2**53, "C5": -1e300, "D5": (13 * 3600 + 45 * 60 + 30) / 86400, "E5": True, "F5": "#NAME?",
            "A8": 2**53 + 995, "B8": 1052500, "C8": "y", "A10": "merged"}
    check("openpyxl: values, dates, formulas (no cached values)", p, want, sheet=1, formulas={"A8": "=SUM(B2:B5)", "B8": "=B2*C2"}, sheets=["Data \u4e00", "it's 2"])
    check("openpyxl: second sheet, a formula across sheets", p, {"B2": 5, "B3": 1005}, sheet=2)
    # write-only mode (pandas' way for big frames): inline? shared strings; 20,000 rows
    wb = openpyxl.Workbook(write_only=True); ws = wb.create_sheet("big")
    for i in range(20000): ws.append([i, f"s{i % 50}", i * 0.5, datetime.date(2026, 1, 1) + datetime.timedelta(days=i % 300)])
    p = os.path.join(out, "openpyxl_writeonly.xlsx"); wb.save(p)
    got, names, _ = opened(p)
    okv = got.get("A1", (None,))[0] == 0 and got.get("A20000", (None,))[0] == 19999 and got.get("B20000", (None,))[0] == "s49" and got.get("C20000", (None,))[0] == 9999.5 and len(got) == 80000
    print(("ok   " if okv else "FAIL ") + f"openpyxl write-only: 20,000 rows ({len(got)} cells, last {got.get('A20000')}, {got.get('D20000')})")
    if not okv: bad.append("openpyxl write-only")

def lib_xlsxwriter():
    p = os.path.join(out, "xlsxwriter.xlsx")
    wb = xlsxwriter.Workbook(p); ws = wb.add_worksheet("\u5831\u8868")
    money = wb.add_format({"num_format": "#,##0.00"}); date = wb.add_format({"num_format": "yyyy-mm-dd"}); bold = wb.add_format({"bold": True})
    ws.write_row(0, 0, ["Symbol", "Qty", "Price", "When", "OK"], bold)
    ws.write(1, 0, "2330"); ws.write_number(1, 1, 1000); ws.write_number(1, 2, 1052.5, money); ws.write_datetime(1, 3, datetime.datetime(2026, 12, 25), date); ws.write_boolean(1, 4, True)
    ws.write_string(2, 0, "0050"); ws.write(2, 1, -5); ws.write(2, 2, 1 / 3, money); ws.write_blank(2, 3, None, date); ws.write(2, 4, False)
    ws.write_formula(4, 1, "=SUM(B2:B3)", None, 995); ws.write_formula(4, 2, "=AVERAGE(C2:C3)", money, (1052.5 + 1 / 3) / 2)
    ws.write_array_formula("E5:E5", "{=SUM(B2:B3*C2:C3)}", None, 1000 * 1052.5 - 5 / 3)
    ws.write_dynamic_array_formula("G1", "=UNIQUE(A2:A3)", None, "2330")
    ws.write_rich_string(6, 0, "plain ", bold, "bold", " tail")
    ws.write_url(7, 0, "https://example.com/", string="link text")
    ws.write(8, 0, "x" * 5000); ws.write(9, 0, "tab\there"); ws.write(10, 0, "\xe9 \xfc \xdf \U0001f600 \ud55c")
    ws.merge_range("A13:C13", "merged text"); ws.freeze_panes(1, 0); ws.autofilter("A1:E3")
    ws.add_table("I1:J3", {"data": [["a", 1], ["b", 2]], "columns": [{"header": "K"}, {"header": "V"}]})
    ws2 = wb.add_worksheet("hidden one"); ws2.hide(); ws2.write(0, 0, 42)
    wb.define_name("Total", "='\u5831\u8868'!$B$5")
    wb.close()
    want = {"A1": "Symbol", "B1": "Qty", "C1": "Price", "D1": "When", "E1": "OK", "A2": "2330", "B2": 1000, "C2": 1052.5, "D2": serial(datetime.date(2026, 12, 25)), "E2": True,
            "A3": "0050", "B3": -5, "C3": 1 / 3, "E3": False, "B5": 995, "C5": (1052.5 + 1 / 3) / 2, "E5": 1000 * 1052.5 - 5 / 3, "G1": "2330", "G2": "0050",
            "A7": "plain bold tail", "A8": "link text", "A9": "x" * 5000, "A10": "tab\there", "A11": "\xe9 \xfc \xdf \U0001f600 \ud55c", "A13": "merged text",
            "I1": "K", "J1": "V", "I2": "a", "J2": 1, "I3": "b", "J3": 2}
    check("XlsxWriter: formats, formulas, arrays, rich text, a table", p, want, sheet=1, formulas={"B5": "=SUM(B2:B3)", "G1": "=UNIQUE(A2:A3)"}, sheets=["\u5831\u8868", "hidden one"])

def lib_pandas():
    df = pd.DataFrame({"sym": ["2330", "0050", "2454", None], "qty": [1000, -5, 0, 7], "px": [1052.5, np.nan, 1e-9, np.inf],
                       "when": pd.to_datetime(["2026-12-25 09:30", "2026-01-05", None, "1999-12-31 23:59:59"], format="mixed"), "ok": [True, False, True, None]})
    for engine in ("openpyxl", "xlsxwriter"):
        p = os.path.join(out, f"pandas_{engine}.xlsx")
        try:
            df.to_excel(p, engine=engine, index=False, sheet_name="frame")
        except Exception as e:
            print(f"     (pandas with {engine} couldn't write: {str(e)[:80]})"); continue
        want = {"A1": "sym", "B1": "qty", "C1": "px", "D1": "when", "E1": "ok", "A2": "2330", "B2": 1000, "C2": 1052.5, "D2": serial(datetime.datetime(2026, 12, 25, 9, 30)), "E2": True,
                "A3": "0050", "B3": -5, "D3": serial(datetime.datetime(2026, 1, 5)), "E3": False, "A4": "2454", "B4": 0, "C4": 1e-9, "E4": True,
                "B5": 7, "D5": serial(datetime.datetime(1999, 12, 31, 23, 59, 59))}
        got, _, _ = opened(p)
        inf = got.pop("C5", None)   # (pandas writes inf as the text "inf", or 1.797e308, by engine)
        diffs = [f"{c}: wrote {v!r}, got {got.get(c, (None,))[0]!r}" for c, v in want.items() if not same(got.get(c, (None,))[0], v)] + [f"{c}: extra {got[c][0]!r}" for c in got if c not in want]
        print(("ok   " if not diffs else "FAIL ") + f"pandas.to_excel with {engine}" + (": " + "; ".join(diffs[:5]) if diffs else f" (inf came as {inf and inf[0]!r})"))
        if diffs: bad.append(f"pandas {engine}")

# ---------------- hand-made XML ----------------
CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>{more}</Types>'
RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="{wb}"/></Relationships>'
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
def WB(sheets='<sheet name="Sheet1" sheetId="1" r:id="rId1"/>', pr="", ns=NS, extra=""):
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="{ns}" xmlns:r="{RNS}">{pr}<sheets>{sheets}</sheets>{extra}</workbook>'
def WBRELS(target="worksheets/sheet1.xml", more=""):
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RNS}/worksheet" Target="{target}"/>{more}</Relationships>'
def SHEET(data, ns=NS, pre=""):
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{ns}" xmlns:r="{RNS}">{pre}<sheetData>{data}</sheetData></worksheet>'
def SST(items):
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{NS}" count="{len(items)}" uniqueCount="{len(items)}">' + "".join(items) + "</sst>"
SSTREL = f'<Relationship Id="rId9" Type="{RNS}/sharedStrings" Target="sharedStrings.xml"/>'
STYREL = f'<Relationship Id="rId8" Type="{RNS}/styles" Target="styles.xml"/>'

def make(name, parts, descriptors=False, zip64=False):
    p = os.path.join(out, name + ".xlsx")
    base = {"[Content_Types].xml": CT.format(more=""), "_rels/.rels": RELS.format(wb="xl/workbook.xml"), "xl/workbook.xml": WB(), "xl/_rels/workbook.xml.rels": WBRELS()}
    base.update(parts)
    base = {k: v for k, v in base.items() if v is not None}
    if descriptors:   # a writer that can't seek back (Java's ZipOutputStream, as Apache POI uses): sizes after the data
        class NoSeek(io.RawIOBase):
            def __init__(self): self.b = io.BytesIO()
            def writable(self): return True
            def write(self, d): return self.b.write(d)
        raw = NoSeek()
        with zipfile.ZipFile(raw, "w", zipfile.ZIP_DEFLATED) as z:
            for k, v in base.items(): z.writestr(k, v)
        open(p, "wb").write(raw.b.getvalue())
    else:
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            for k, v in base.items():
                if zip64:
                    with z.open(k, "w", force_zip64=True) as f: f.write(v.encode("utf-8") if isinstance(v, str) else v)
                else:
                    z.writestr(k, v)
    return p

def handmade():
    plain = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2.5</v></c></row><row r="2"><c r="A2" t="b"><v>1</v></c><c r="B2" t="e"><v>#N/A</v></c><c r="C2" t="str"><f>A1&amp;"x"</f><v>1x</v></c></row>'
    base_want = {"A1": 1, "B1": 2.5, "A2": True, "B2": "#N/A", "C2": "1x"}
    check("hand: the smallest workbook", make("plain", {"xl/worksheets/sheet1.xml": SHEET(plain)}), base_want)
    check("hand: sizes after the data (Java, Apache POI)", make("descriptors", {"xl/worksheets/sheet1.xml": SHEET(plain)}, descriptors=True), base_want)
    check("hand: zip64 fields on small parts (openpyxl's streams)", make("zip64", {"xl/worksheets/sheet1.xml": SHEET(plain)}, zip64=True), base_want)
    check("hand: inline strings", make("inline", {"xl/worksheets/sheet1.xml": SHEET('<row r="1"><c r="A1" t="inlineStr"><is><t>hello</t></is></c><c r="B1" t="inlineStr"><is><r><t>rich </t></r><r><rPr><b/></rPr><t>text</t></r></is></c></row>')}),
          {"A1": "hello", "B1": "rich text"})
    check("hand: rows and cells without r", make("no_r", {"xl/worksheets/sheet1.xml": SHEET('<row><c><v>1</v></c><c><v>2</v></c></row><row><c t="inlineStr"><is><t>x</t></is></c></row><row r="5"><c><v>5</v></c><c r="D5"><v>6</v></c><c><v>7</v></c></row>')}),
          {"A1": 1, "B1": 2, "A2": "x", "A5": 5, "D5": 6, "E5": 7})
    sst = SST(['<si><t>plain</t></si>', '<si><r><rPr><b/></rPr><t>bold</t></r><r><t xml:space="preserve"> and plain</t></r></si>',
               '<si><t>\u6771\u4eac</t><rPh sb="0" eb="2"><t>\u30c8\u30a6\u30ad\u30e7\u30a6</t></rPh><phoneticPr fontId="1"/></si>', '<si><t xml:space="preserve">  kept  </t></si>',
               '<si><t>line1_x000D_\nline2</t></si>', '<si><t>a &amp; b &lt; c &#x4E2D; &#65;</t></si>', '<si><t>_x0041__x005F_x0041_</t></si>', '<si><t/></si>'])
    cells = "".join(f'<row r="{i + 1}"><c r="A{i + 1}" t="s"><v>{i}</v></c></row>' for i in range(8))
    check("hand: shared strings (runs, phonetic, spaces, _x000D_, entities)", make("sst", {"xl/worksheets/sheet1.xml": SHEET(cells), "xl/sharedStrings.xml": sst, "xl/_rels/workbook.xml.rels": WBRELS(more=SSTREL)}),
          {"A1": "plain", "A2": "bold and plain", "A3": "\u6771\u4eac", "A4": "  kept  ", "A5": "line1\r\nline2", "A6": "a & b < c \u4e2d A", "A7": "A_x0041_"})
    check("hand: shared formulas", make("shared", {"xl/worksheets/sheet1.xml": SHEET('<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2+$A$1</f><v>3</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>5</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>7</v></c></row>')}),
          {"A1": 1, "B1": 3, "A2": 2, "B2": 5, "A3": 3, "B3": 7}, formulas={"B2": "=A2*2+$A$1", "B3": "=A3*2+$A$1"})
    pfx = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<x:worksheet xmlns:x="{NS}"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c><x:c r="B1" t="inlineStr"><x:is><x:t>pre</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>'
    pwb = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<x:workbook xmlns:x="{NS}" xmlns:r="{RNS}"><x:sheets><x:sheet name="Sheet1" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>'
    check("hand: every element with a prefix (the Open XML SDK's x:)", make("prefix", {"xl/worksheets/sheet1.xml": pfx, "xl/workbook.xml": pwb}), {"A1": 1, "B1": "pre"})
    check("hand: targets from the root (/xl/worksheets/sheet1.xml)", make("abs", {"xl/worksheets/sheet1.xml": SHEET(plain), "xl/_rels/workbook.xml.rels": WBRELS(target="/xl/worksheets/sheet1.xml")}), base_want)
    check("hand: another folder and name for the sheet", make("names", {"xl/worksheets/sheet1.xml": None, "xl/ws/Blatt 1.xml": SHEET(plain), "xl/_rels/workbook.xml.rels": WBRELS(target="ws/Blatt 1.xml"),
                                                                       "[Content_Types].xml": CT.format(more="").replace("/xl/worksheets/sheet1.xml", "/xl/ws/Blatt 1.xml")}), base_want)
    strict = "http://purl.oclc.org/ooxml/spreadsheetml/main"
    srns = "http://purl.oclc.org/ooxml/officeDocument/relationships"
    swb = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="{strict}" xmlns:r="{srns}" conformance="strict"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    srel = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{srns}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
    check("hand: the strict namespace (Excel's Strict Open XML)", make("strict", {"xl/worksheets/sheet1.xml": SHEET(plain, ns=strict), "xl/workbook.xml": swb, "xl/_rels/workbook.xml.rels": srel,
                                                                              "_rels/.rels": RELS.format(wb="xl/workbook.xml").replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", srns + "/officeDocument")}), base_want)
    check("hand: the 1904 date system", make("d1904", {"xl/worksheets/sheet1.xml": SHEET('<row r="1"><c r="A1"><v>0</v></c><c r="B1"><f>A1+1</f><v>1</v></c></row>'), "xl/workbook.xml": WB(pr='<workbookPr date1904="1"/>')}), {"A1": 0, "B1": 1})
    check("hand: numbers as other programs print them", make("nums", {"xl/worksheets/sheet1.xml": SHEET('<row r="1"><c r="A1"><v>1E+3</v></c><c r="B1"><v>-0</v></c><c r="C1"><v>0.30000000000000004</v></c><c r="D1"><v> 42 </v></c><c r="E1" t="n"><v>1.7976931348623157E308</v></c><c r="F1"><v>12345678901234567890</v></c></row>')}),
          {"A1": 1000, "B1": 0, "C1": 0.30000000000000004, "D1": 42, "E1": 1.7976931348623157e308, "F1": 12345678901234567890})
    check("hand: functions with their prefixes", make("xlfn", {"xl/worksheets/sheet1.xml": SHEET('<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>_xlfn.XLOOKUP(3,A1:A1,A1:A1)</f><v>3</v></c><c r="C1"><f>_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)</f><v>6</v></c><c r="D1"><f>_xlfn.CONCAT(A1,"a")</f><v>3a</v></c><c r="E1"><f>_xlfn.SINGLE(A1)</f><v>3</v></c><c r="F1"><f>_xlfn.IFS(A1&gt;2,"big",TRUE,"small")</f><v>big</v></c></row>')}),
          {"A1": 3, "B1": 3, "C1": 6, "D1": "3a", "E1": 3, "F1": "big"})
    check("hand: cells and rows out of order", make("order", {"xl/worksheets/sheet1.xml": SHEET('<row r="3"><c r="B3"><v>32</v></c><c r="A3"><v>31</v></c></row><row r="1"><c r="C1"><v>13</v></c><c r="A1"><v>11</v></c></row>')}),
          {"A1": 11, "C1": 13, "A3": 31, "B3": 32})
    check("hand: a shared string asked for that isn't there", make("no_sst", {"xl/worksheets/sheet1.xml": SHEET('<row r="1"><c r="A1" t="s"><v>5</v></c><c r="B1"><v>9</v></c></row>')}), {"B1": 9})
    many = WB(sheets='<sheet name="a b" sheetId="1" r:id="rId1"/><sheet name="\u5de5\u4f5c\u8868" sheetId="7" state="hidden" r:id="rId2"/><sheet name="it\'s" sheetId="3" r:id="rId3"/>')
    mrel = WBRELS(more=f'<Relationship Id="rId2" Type="{RNS}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="{RNS}/worksheet" Target="worksheets/sheet3.xml"/>')
    check("hand: three sheets, ids that skip, one hidden", make("sheets", {"xl/worksheets/sheet1.xml": SHEET('<row r="1"><c r="A1"><v>1</v></c></row>'), "xl/worksheets/sheet2.xml": SHEET('<row r="1"><c r="A1"><v>2</v></c></row>'),
                                                                          "xl/worksheets/sheet3.xml": SHEET("<row r=\"1\"><c r=\"A1\"><f>'a b'!A1+\u5de5\u4f5c\u8868!A1</f><v>3</v></c></row>"), "xl/workbook.xml": many, "xl/_rels/workbook.xml.rels": mrel}),
          {"A1": 3}, sheet=3, sheets=["a b", "\u5de5\u4f5c\u8868", "it's"])

if not LIBRARIES:
    print("     (openpyxl and XlsxWriter aren't here: the hand-made files only; see --packages)")
for fn in ((lib_openpyxl, lib_xlsxwriter, lib_pandas, handmade) if LIBRARIES else (handmade,)):
    try:
        fn()
    except Exception as e:
        import traceback
        bad.append(fn.__name__); print(f"FAIL {fn.__name__} stopped: {type(e).__name__}: {str(e)[:300]}"); traceback.print_exc(limit=2)
print(f"xlsx_from_others: {len(bad)} problems{': ' + ', '.join(bad) if bad else ''}")
sys.exit(1 if bad else 0)
