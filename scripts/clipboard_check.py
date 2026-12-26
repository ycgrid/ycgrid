# SPDX-License-Identifier: Apache-2.0
r"""Windows' clipboard as two YCGrid windows and other programs use it, in a window station of the script's own.

    <YCGrid>\runtime\python\python.exe -E -s scripts\clipboard_check.py [--only between,large,others,busy] [--rows 300000] [--exe path]

Every workbook is a YCGrid of its own, so a copy pasted into another workbook crosses Windows' clipboard, as does
anything copied to or from another program. A hidden YCGrid keeps a clipboard of its own, since Windows' is the
person's: no tool ever ran that way. This one moves to a window station of its own first (scripts\own_station.py), where
Windows' clipboard is nobody's, starts its YCGrids there, and is itself the other program.

  between  a trade list copied in one window (Ctrl+C) and pasted in another (Ctrl+V, Paste Special, at another cell):
           every cell holds what the copied one holds, not what it showed (codes with their zeros, every digit, dates
           with their year), the formulas that read their own sheet are formulas, the formats came along; also after
           Esc, of a cut, and once the first window has closed
  large    --rows rows copied between two windows: all of them arrive, and neither window stands still for 3 s
  others   the text a copy gives another program is what the cells show; text another program copied is typed into the cells
  busy     another program holds the clipboard for a moment while cells are copied: the copy waits for it; held longer,
           the person is told, the clipboard keeps what it had and the window still pastes its own copy

Exits 1 when a check fails.
"""
from __future__ import annotations

import argparse
import csv
import io
import os
import sys
import threading
import time
from contextlib import contextmanager

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import own_station  # noqa: E402

HEAD = ["Date", "Code", "Side", "Qty", "Price", "Amount", "Weight", "Fee", "Ref", "Time", "Day", "Id", "Flag", "Note", "Text", "Err", "Memo", "Tag"]
CODES = ["0050", "00878", "2330", "006208", "0056"]
# what each column's formula is in another workbook: itself, or the value it showed (it reads what only its workbook has)
KEPT, AS_VALUE = (5, 15), (7, 8)


class Check:
    def __init__(self):
        self.bad: list[str] = []
        self.count = 0

    def __call__(self, what: str, ok, detail=""):
        self.count += 1
        if not ok:
            self.bad.append(what)
            print(f"  FAIL {what}" + (f": {detail}" if detail != "" else ""), flush=True)
        return bool(ok)


class Win:
    """A hidden YCGrid of the script's station."""

    def __init__(self, yc, exe):
        self.yc = yc
        self.p = yc.launch(hidden=True, exe=exe, lang="en", timeout=90)
        self.c = yc.connect(target=self.p.pid)

    def keys(self, script: str, seconds: float = 20):
        return self.c.request("ui.input", {"script": script, "timeout_ms": int(seconds * 1000)}, timeout=seconds + 15)

    def errors(self) -> list:
        return list(self.c.request("errors.list", {}) or [])

    def quit(self):
        """Closed as a person closes it: a window that ends this way writes what it promised the clipboard."""
        try:
            self.c.request("ui.input", {"script": "x:FileClose|w:5", "timeout_ms": 5000}, timeout=15)
        except Exception:  # noqa: BLE001 (it went as it answered)
            pass
        try:
            self.p.wait(15)
        except Exception:  # noqa: BLE001
            self.close()

    def close(self):
        try:
            self.p.terminate()
            self.p.wait(10)
        except Exception:  # noqa: BLE001
            try:
                self.p.kill()
            except Exception:  # noqa: BLE001
                pass


class Run:
    def __init__(self, a):
        self.a = a
        sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
        import yc
        from yc import _conn, excel

        self.yc, self._conn, self.X = yc, _conn, excel
        self.check = Check()
        self.wins: list[Win] = []

    def win(self) -> Win:
        w = Win(self.yc, self.a.exe)
        self.wins.append(w)
        return w

    @contextmanager
    def on(self, w: Win):
        """yc.excel talks to that window."""
        self._conn.set_current(w.c)
        yield self.X

    # ---- the list ----
    def build(self, w: Win, rows: int) -> str:
        with self.on(w) as X:
            ws = X.Worksheets(1)
            ws.Name = "Trades"
            other = X.Worksheets.Add(After=ws)
            other.Name = "Prices"
            other.Range("A1").Value = 7
            ws.Activate()
            X.ThisWorkbook.Names.Add("Rate", "=Trades!$T$1")
            ws.Range("T1").Value = 0.001425
            n = rows
            ws.Range("A1").Resize(1, len(HEAD)).Value = [HEAD]
            ws.Range("B2").Resize(n, 1).NumberFormat = "@"
            ws.Range("O2").Resize(n, 1).NumberFormat = "@"
            data = []
            for i in range(n):
                r = i + 2
                data.append([45000 + i * 37, CODES[i % len(CODES)], "Buy" if i % 3 else "Sell", (i % 9 + 1) * 1000, 100 + i * 1.23456789,
                             f"=D{r}*E{r}", 0.123456 + i / 1000, f"=F{r}*Rate", f"=Prices!$A$1+D{r}", 0.396006944444 + i / 100000, 45356 + i * 3,
                             None, i % 2 == 0, None, "1-2", "=NA()", 'a "b"\nc', "t"])
            ws.Range("A2").Resize(n, len(HEAD)).Formula = data
            ws.Range("L2").Resize(n, 1).Formula = [[str(12345678901234567890 + i)] for i in range(n)]
            ws.Range("N2").Resize(n, 1).Formula = [["'=x+1"] for _ in range(n)]
            for col, fmt in (("A", "yyyy/m/d"), ("E", "#,##0.00"), ("F", "#,##0"), ("G", "0.0%"), ("J", "h:mm"), ("K", "d-mmm")):
                ws.Range(f"{col}2").Resize(n, 1).NumberFormat = fmt
            hdr = ws.Range("A1").Resize(1, len(HEAD))
            hdr.Font.Bold = True
            hdr.Interior.Color = 0xD9B28F
            ws.Range("E1").Font.Name = "Arial"
            ws.Range("B2").AddComment("checked")
            ws.Range("C2").Resize(n, 1).Validation.Add(3, 1, 1, "Buy,Sell")
            ws.Range("D2").Resize(n, 1).FormatConditions.AddColorScale(3)
            ws.Range("R2:R3").Merge()
            ws.Columns("E").ColumnWidth = 14
            X.Application.Calculate()
            return f"A1:R{n + 1}"

    def read(self, w: Win, sheet, addr: str) -> dict:
        with self.on(w) as X:
            rg = X.Worksheets(sheet).Range(addr)
            cols = rg.Columns.Count
            first = rg.Cells(1, 1)
            return {
                "values": [list(r) for r in rg.Value2],
                "formulas": [list(r) for r in rg.Formula],
                "formats": [first.Offset(1, c).NumberFormat for c in range(cols)],
                "any_formula": rg.HasFormula is not False,
                "bold": [bool(first.Offset(0, c).Font.Bold) for c in range(cols)],
                "fill": first.Interior.Color,
                "font": first.Offset(0, 4).Font.Name,
            }

    def same_cells(self, what: str, src: dict, got: dict, formulas: bool = True, formats: bool = True):
        ck = self.check
        bad = []
        for i, (x, y) in enumerate(zip(src["values"], got["values"])):
            for j, (u, v) in enumerate(zip(x, y)):
                if type(u) is not type(v) or u != v:
                    bad.append((i + 1, HEAD[j], u, v))
        ck(f"{what}: every cell holds what the copied one holds", not bad and len(src["values"]) == len(got["values"]),
           f"{len(bad)} cells differ, first (row, column, copied, pasted): {bad[:6]}; rows {len(src['values'])} and {len(got['values'])}")
        if formulas:
            kept = [(i, j) for i, row in enumerate(src["formulas"]) for j in KEPT if i and not str(got["formulas"][i][j]).startswith("=")]
            ck(f"{what}: formulas that read their own sheet are formulas", not kept, f"{len(kept)} aren't, first {kept[:5]}")
            links = [(i, j, got["formulas"][i][j]) for i, row in enumerate(src["formulas"]) for j in AS_VALUE if i and str(got["formulas"][i][j]).startswith("=")]
            ck(f"{what}: formulas that read another sheet or a name are the values they showed", not links, f"{links[:5]}")
        else:
            ck(f"{what}: no formula was pasted", not got["any_formula"])
        if formats:
            ck(f"{what}: the number formats came along", src["formats"] == got["formats"], f"{src['formats']} | {got['formats']}")
            ck(f"{what}: the header's bold, fill and font came along",
               src["bold"] == got["bold"] and src["fill"] == got["fill"] and src["font"] == got["font"],
               f"{got['bold'][:3]} {got['fill']} {got['font']!r}")

    # ---- between two windows ----
    def part_between(self):
        ck = self.check
        A, B = self.win(), self.win()
        addr = self.build(A, 40)
        src = self.read(A, 1, addr)
        ck("the list is as built", src["values"][1][1] == "0050" and src["formulas"][1][5] == "=D2*E2" and isinstance(src["values"][1][7], float),
           f"{src['values'][1]}")
        A.keys(f"g:{addr}|k:c-C|w:4")
        fmts = own_station.formats()
        ck("a copy offers its cells to another YCGrid window, and its text to any program", "YCGrid.Cells" in fmts and "CF_13" in fmts, f"{fmts}")
        B.keys("g:A1|k:c-V|w:6")
        got = self.read(B, 1, addr)
        self.same_cells("Ctrl+C, Ctrl+V in another window", src, got)
        with self.on(B) as X:
            ws = X.Worksheets(1)
            ck("the note came along", ws.Range("B2").Comment is not None and ws.Range("B2").Comment.Text() == "checked")
            ck("the validation came along", ws.Range("C5").Validation.Formula1 == "Buy,Sell", f"{ws.Range('C5').Validation.Formula1!r}")
            ck("the conditional format came along", ws.Range("D5").FormatConditions.Count == 1, f"{ws.Range('D5').FormatConditions.Count}")
            ck("the merged cell came along", ws.Range("R2").MergeCells is True and ws.Range("R2").MergeArea.Address == "$R$2:$R$3")
            ck("nothing was put in the Error Log", not B.errors(), f"{B.errors()}")
        with self.on(A) as X:
            ck("the copied cells are still outlined in the first window", bool(A.c.request("ui.state", {}).get("copy_mode")))

        # at another cell of another sheet: relative references follow
        with self.on(B) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Moved"
        B.keys("g:C5|k:c-V|w:6")
        with self.on(B) as X:
            ws = X.Worksheets("Moved")
            ck("pasted at another cell, a formula reads the cells beside it there", ws.Range("H6").Formula == "=F6*G6", f"{ws.Range('H6').Formula!r}")
            ck("and gives what it gave", ws.Range("H6").Value2 == src["values"][1][5], f"{ws.Range('H6').Value2!r} {src['values'][1][5]!r}")
            ck("a code keeps its zeros there too", ws.Range("D6").Value2 == "0050", f"{ws.Range('D6').Value2!r}")

        # Paste Special > Values
        with self.on(B) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Values"
            X.Worksheets("Values").Range("A1").PasteSpecial(-4163)  # xlPasteValues
        vals = self.read(B, "Values", addr)
        self.same_cells("Paste Special > Values in another window", src, vals, formulas=False, formats=False)
        ck("values alone bring no format", vals["formats"][4] == "General" and not any(vals["bold"]), f"{vals['formats'][4]!r} {vals['bold'][:2]}")

        # Paste Special > Formats, then the column widths
        with self.on(B) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Formats"
            ws = X.Worksheets("Formats")
            ws.Range("A1").PasteSpecial(-4122)  # xlPasteFormats
            ck("formats alone bring the formats and no value", ws.Range("E2").NumberFormat == "#,##0.00" and ws.Range("E2").Value2 is None and ws.Range("A1").Font.Bold is True,
               f"{ws.Range('E2').NumberFormat!r} {ws.Range('E2').Value2!r}")
            ws.Range("A1").PasteSpecial(8)  # xlPasteColumnWidths
            ck("column widths come with Paste Special > Column widths", abs(ws.Columns("E").ColumnWidth - 14) < 0.01, f"{ws.Columns('E').ColumnWidth}")

        # the Paste Special dialog offers what it offers for copied cells, not the short list for text; Home > Paste > Values
        with self.on(B) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Dialog"
        B.keys("g:A1|x:PasteSpecial|w:8")
        st = B.c.request("ui.state", {})
        labels = [i.get("label") for i in (B.c.request("ui.items", {"window": "Paste Special"}) or [])] or \
                 [i.get("label") for i in (B.c.request("ui.items", {"window": "Paste Special"}) or [])]
        ck("Paste Special offers the choices for copied cells", "Formulas and number formats" in labels and "Column widths" in labels,
           f"dialog {st.get('dialog')!r}: {labels[:12]}")
        B.keys("k:R|k:Enter|w:6")  # Formulas and number formats
        with self.on(B) as X:
            ws = X.Worksheets("Dialog")
            ck("its Formulas and number formats pastes them and no other format",
               ws.Range("F2").Formula == "=D2*E2" and ws.Range("E2").NumberFormat == "#,##0.00" and ws.Range("A1").Font.Bold is not True,
               f"{ws.Range('F2').Formula!r} {ws.Range('E2').NumberFormat!r} {ws.Range('A1').Font.Bold!r}")
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Menu"
        B.keys("g:A1|x:PasteValues|w:6")
        self.same_cells("Home > Paste > Values in another window", src, self.read(B, "Menu", addr), formulas=False, formats=False)

        # a filtered list: the rows it shows, closed up
        with self.on(A) as X:
            ws = X.Worksheets(1)
            ws.Range(addr).AutoFilter(3, "Sell")
            shown = [r for r in src["values"] if r[2] in ("Side", "Sell")]
        A.keys(f"g:{addr}|k:c-C|w:4")
        with self.on(B) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Filtered"
        B.keys("g:A1|k:c-V|w:6")
        with self.on(B) as X:
            ws = X.Worksheets("Filtered")
            got_rows = [list(r) for r in ws.Range("A1").Resize(len(shown) + 2, len(HEAD)).Value2]
            ck("a filtered list copied to another window brings the rows it shows", got_rows[:len(shown)] == shown and not any(got_rows[len(shown)]),
               f"{len(shown)} rows shown; pasted first rows {got_rows[:3]}")
        with self.on(A) as X:
            X.Worksheets(1).AutoFilterMode = False
        A.keys("k:Escape|w:2")
        A.keys(f"g:{addr}|k:c-C|w:4")

        # after Esc the first window's copy is still on the clipboard for others (its text was, before)
        A.keys("k:Escape|w:3")
        with self.on(B) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "AfterEsc"
        B.keys("g:A1|k:c-V|w:6")
        self.same_cells("pasted after Esc in the first window", src, self.read(B, "AfterEsc", addr))

        # a cut: pasted as a copy; the cut cells are the first window's to move
        A.keys(f"g:{addr}|k:c-X|w:4")
        with self.on(B) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Cut"
        B.keys("g:A1|k:c-V|w:6")
        self.same_cells("a cut pasted in another window", src, self.read(B, "Cut", addr))
        still = self.read(A, 1, addr)
        ck("the cut cells stay where they were", still["values"] == src["values"])
        A.keys("k:Escape|w:3")

        # the first window closes: its copy can still be pasted
        A.keys(f"g:{addr}|k:c-C|w:4")
        A.quit()
        ck("the first window closed", A.p.poll() is not None)
        fmts = own_station.formats()
        ck("a window that closes leaves its copy on the clipboard", "YCGrid.Cells" in fmts and "CF_13" in fmts, f"{fmts}")
        with self.on(B) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Closed"
        B.keys("g:A1|k:c-V|w:6")
        self.same_cells("pasted after the first window closed", src, self.read(B, "Closed", addr))
        B.close()

    # ---- a long list ----
    def part_large(self):
        ck = self.check
        n = self.a.rows
        A, B = self.win(), self.win()
        with self.on(A) as X:
            ws = X.Worksheets(1)
            ws.Range("A1:F1").Value = [["Date", "Code", "Qty", "Price", "Amount", "Flag"]]
            ws.Range("B2").Resize(n, 1).NumberFormat = "@"
            step = 50000
            for at in range(0, n, step):
                m = min(step, n - at)
                ws.Range(f"A{at + 2}").Resize(m, 6).Formula = [[45000 + (at + i) % 2000, CODES[(at + i) % 5], (at + i) % 97 + 1, 10 + ((at + i) % 1000) / 7,
                                                               f"=C{at + i + 2}*D{at + i + 2}", (at + i) % 2 == 0] for i in range(m)]
            ws.Range("D2").Resize(n, 1).NumberFormat = "#,##0.00"
            X.Application.Calculate()
            want = (X.WorksheetFunction.Sum(ws.Range("C:C")), X.WorksheetFunction.Sum(ws.Range("D:D")), X.WorksheetFunction.Sum(ws.Range("E:E")),
                    ws.Range(f"B{n + 1}").Value2, ws.Range(f"D{n + 1}").Value2)
        # both windows are asked a small thing all along: the longest wait for an answer is how long one stood still
        waits = {"A": 0.0, "B": 0.0}
        stop = threading.Event()

        def ask(name, w):
            c = self.yc.connect(target=w.p.pid)
            while not stop.is_set():
                t0 = time.monotonic()
                try:
                    c.request("ui.ping", {}, timeout=60)
                except Exception:  # noqa: BLE001
                    waits[name] = max(waits[name], 60.0)
                    return
                waits[name] = max(waits[name], time.monotonic() - t0)
                time.sleep(0.05)

        threads = [threading.Thread(target=ask, args=(k, w), daemon=True) for k, w in (("A", A), ("B", B))]
        for t in threads:
            t.start()
        t0 = time.monotonic()
        A.keys("g:A:F|k:c-C|w:4", 60)
        copied = time.monotonic() - t0
        t0 = time.monotonic()
        B.keys("g:A1|k:c-V|w:4", 120)
        got = None
        with self.on(B) as X:
            ws = X.Worksheets(1)
            while time.monotonic() - t0 < 180:
                if ws.Range(f"E{n + 1}").Value2 is not None:
                    X.Application.Calculate()
                    got = (X.WorksheetFunction.Sum(ws.Range("C:C")), X.WorksheetFunction.Sum(ws.Range("D:D")), X.WorksheetFunction.Sum(ws.Range("E:E")),
                           ws.Range(f"B{n + 1}").Value2, ws.Range(f"D{n + 1}").Value2)
                    break
                time.sleep(0.2)
            pasted = time.monotonic() - t0
            stop.set()
            for t in threads:
                t.join(70)
            ck(f"{n:,} rows copied to another window all arrive, with every digit", got == want, f"{got} | {want}")
            if got:
                ck("their formulas are formulas", ws.Range(f"E{n + 1}").Formula == f"=C{n + 1}*D{n + 1}", f"{ws.Range(f'E{n + 1}').Formula!r}")
                ck("their format came along", ws.Range(f"D{n + 1}").NumberFormat == "#,##0.00")
        ck("neither window stood still for 3 s", max(waits.values()) < 3.0, f"the first {waits['A']:.1f} s, the second {waits['B']:.1f} s")
        print(f"  {n:,} rows: copied in {copied:.1f} s, pasted in {pasted:.1f} s; longest wait for an answer {waits['A']:.2f} s and {waits['B']:.2f} s", flush=True)
        A.close()
        B.close()

    # ---- other programs ----
    def part_others(self):
        ck = self.check
        A = self.win()
        addr = self.build(A, 12)
        A.keys(f"g:{addr}|k:c-C|w:4")
        text = own_station.get_text() or ""
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter="\t", quotechar='"'))
        with self.on(A) as X:
            ws = X.Worksheets(1)
            shown = [[str(ws.Cells(r, c).Text) for c in range(1, len(HEAD) + 1)] for r in range(1, 14)]
            ids = [ws.Cells(r, 12).Formula for r in range(2, 14)]
        for r in range(1, 13):
            shown[r][11] = ids[r - 1]  # a number of more than 15 digits is given with all of them
        ck("the text another program pastes is what the cells show, a line for each row", rows == shown and text.endswith("\r\n"),
           f"{len(rows)} rows; first difference: " + next((f"row {i + 1}: {a} | {b}" for i, (a, b) in enumerate(zip(rows, shown)) if a != b), "none"))
        A.keys("k:Escape")

        # text another program copied: typed into the cells, a field each
        own_station.set_text("Code\tQty\tPrice\tDate\tNote\r\n0050\t1,000\t12.50\t2026/12/26\tplain\r\n\"a \"\"q\"\"\nline 2\"\t50%\t(5)\tTRUE\t=1+1\r\n\t\t\t\tlast\r\n")
        with self.on(A) as X:
            X.Worksheets.Add(After=X.Worksheets(X.Worksheets.Count)).Name = "Text"
        A.keys("g:B2|k:c-V|w:6")
        with self.on(A) as X:
            ws = X.Worksheets("Text")
            got = [list(r) for r in ws.Range("B2:F5").Value2]
            want = [["Code", "Qty", "Price", "Date", "Note"], [50.0, 1000.0, 12.5, 46382.0, "plain"], ['a "q"\nline 2', 0.5, -5.0, True, 2.0],
                    [None, None, None, None, "last"]]
            ck("text from another program is typed into the cells, a field each", got == want, f"{got}")
            ck("a pasted amount takes the format typing gives it", ws.Range("C3").NumberFormat == "#,##0" and ws.Range("C4").NumberFormat == "0%",
               f"{ws.Range('C3').NumberFormat!r} {ws.Range('C4').NumberFormat!r}")
        A.close()

    # ---- another program holds the clipboard ----
    def part_busy(self):
        ck = self.check
        A = self.win()
        with self.on(A) as X:
            ws = X.Worksheets(1)
            ws.Range("A1:B2").Value = [["a", 1], ["b", 2]]
        t = own_station.hold(0.12)
        A.keys("g:A1:B2|k:c-C|w:4")
        t.join(5)
        ck("a copy waits for a program that holds the clipboard for a moment", "YCGrid.Cells" in own_station.formats() and own_station.get_text() == "a\t1\r\nb\t2\r\n",
           f"{own_station.formats()} {own_station.get_text()!r}")
        A.keys("k:Escape")
        own_station.set_text("copied before")
        before = len(A.errors())
        t = own_station.hold(1.5)
        A.keys("g:A1:B2|k:c-C|w:4")
        t.join(5)
        ck("held longer, the clipboard keeps what it had", own_station.get_text() == "copied before" and "YCGrid.Cells" not in own_station.formats(),
           f"{own_station.get_text()!r} {own_station.formats()}")
        errs = A.errors()[before:]
        ck("and the person is told", len(errs) == 1 and "clipboard" in str(errs[0]), f"{errs}")
        A.keys("g:D1|k:c-V|w:6")
        with self.on(A) as X:
            ck("the window still pastes its own copy", [list(r) for r in X.Worksheets(1).Range("D1:E2").Value2] == [["a", 1.0], ["b", 2.0]],
               f"{X.Worksheets(1).Range('D1:E2').Value2}")
        A.close()

    def run(self) -> int:
        parts = [p for p in ("between", "large", "others", "busy") if not self.a.only or p in self.a.only.split(",")]
        try:
            for p in parts:
                t0 = time.monotonic()
                done = self.check.count
                failed = len(self.check.bad)
                print(f"{p}:", flush=True)
                try:
                    getattr(self, "part_" + p)()
                except Exception as e:  # noqa: BLE001
                    import traceback

                    traceback.print_exc()
                    self.check(f"{p} ran to its end", False, repr(e)[:300])
                finally:
                    for w in self.wins:
                        w.close()
                    self.wins.clear()
                print(f"  {self.check.count - done} checks, {len(self.check.bad) - failed} failed, {time.monotonic() - t0:.0f} s", flush=True)
        finally:
            for w in self.wins:
                w.close()
        print(f"clipboard_check: {self.check.count} checks, {len(self.check.bad)} failed" + ("" if not self.check.bad else ": " + "; ".join(self.check.bad[:8])))
        return 1 if self.check.bad else 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--only", default="")
    ap.add_argument("--rows", type=int, default=300000)
    a = ap.parse_args()
    # before anything starts a YCGrid: they are on the station this process is on when it starts them
    station = own_station.enter()
    print(f"window station {station}: its clipboard is this run's own", flush=True)
    return Run(a).run()


if __name__ == "__main__":
    sys.exit(main())
