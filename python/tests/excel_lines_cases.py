# SPDX-License-Identifier: Apache-2.0
"""Whole rows and columns, and the outline: what is run in Excel (its answers are data/excel_lines.json, measured
2026-12-02) and by tests.test_excel_lines in YCGrid. Every function takes an open workbook (Excel's through COM, or
YCGrid's) and gives the lines of text it read."""
import random

COLS = "ABCDEF"


def _sheet(wb, rows=0, cols=1):
    w = wb.Worksheets.Add()
    for i in range(rows):
        for j in range(cols):
            w.Cells(1 + i, 1 + j).Value2 = 100 * (i + 1) + j
    return w


def _lines(x, n):
    levels = "".join(str(int(x(q).OutlineLevel)) for q in range(1, n + 1))
    return levels + " " + "".join("h" if x(q).Hidden else "." for q in range(1, n + 1))


GROUPS = [("4:6",), ("3:9", "4:6"), ("2:10", "3:5", "7:9"), ("2:8", "3:7", "4:6"), ("2:4", "6:8"), ("3:9", "5:9"), ("2:9", "2:5"),
          ("3:10", "3:5", "8:10"), ("2:10", "4:8", "5:6", "8:9")]


def outline(wb):
    """Random groups, hidden and shown rows, level buttons, ShowDetail set and read."""
    out = []
    for case in range(260):
        r = random.Random(8000 + case)
        w = wb.Worksheets.Add()
        above = r.random() < .3
        if above:
            w.Outline.SummaryRow = 0
        gs = r.choice(GROUPS)
        for x in gs:
            w.Rows(x).Group()
        log = [("up " if above else "dn ") + "|".join(gs)]
        for _ in range(r.randint(3, 6)):
            k, a = r.choice("hhusfftt"), r.randint(1, 11)
            b = min(12, a + r.randint(0, 5))
            if k == "h" and r.random() < .5:
                a, b = map(int, r.choice(gs).split(":"))
            lv = r.choice([1, 2, 3])
            n = {"h": f"hide {a}:{b}", "u": f"unhide {a}:{b}", "s": f"show {lv}", "f": f"d0 {a}", "t": f"d1 {a}"}[k]
            try:
                if k in "hu":
                    w.Rows(f"{a}:{b}").Hidden = k == "h"
                elif k == "s":
                    w.Outline.ShowLevels(lv)
                else:
                    w.Rows(a).ShowDetail = k == "t"
            except Exception:  # noqa: BLE001
                n += "!E"
            log.append(n + " " + _lines(w.Rows, 12).split()[1] + " " + "".join("1" if w.Rows(i).ShowDetail else "0" for i in range(1, 13)))
        out.append("; ".join(log))
        w.Delete()
    return out


def inserts(wb):
    """The outline level of inserted rows and columns."""
    out = []
    for gs in (("5:6",), ("4:7", "5:6"), ("2:4", "6:8")):
        for hidden in ("", "6:6", "5:6", "4:7"):
            for at in ("1:1", "2:3", "4:4", "5:5", "6:6", "7:7", "7:10", "8:8", "9:9"):
                for origin in (0, 1):
                    w = wb.Worksheets.Add()
                    for g in gs:
                        w.Rows(g).Group()
                    if hidden:
                        w.Rows(hidden).Hidden = True
                    w.Rows(at).Insert(-4121, origin)
                    out.append(f"rows {gs} {hidden} {at} {origin}: " + _lines(w.Rows, 16))
                    w.Delete()
    for gs in (("E:F",), ("D:G", "E:F"), ("B:D", "F:H")):
        for at in ("D:D", "E:E", "F:F", "G:G", "H:I"):
            for origin in (0, 1):
                w = wb.Worksheets.Add()
                for g in gs:
                    w.Columns(g).Group()
                w.Columns(at).Insert(-4161, origin)
                out.append(f"cols {gs} {at} {origin}: " + _lines(w.Columns, 12))
                w.Delete()
    return out


def sizes(wb):
    """What copying, cutting and filling whole rows and columns does to sizes, hidden states and outline levels."""
    out = []

    def made():
        w = _sheet(wb, 10, 8)
        w.Rows(2).RowHeight = 30
        w.Columns(2).ColumnWidth = 20
        w.Rows(3).Hidden = True
        w.Columns(3).Hidden = True
        w.Rows(4).Group()
        w.Columns(4).Group()
        return w

    def read(w):
        h, d = w.Rows(5000).RowHeight, w.Columns(200).ColumnWidth

        def one(v, std, line):
            return ("s" if abs(v - std) < .01 else f"{v:g}") + ("h" if line.Hidden else "") + f"L{int(line.OutlineLevel)}"
        return ("R " + " ".join(one(w.Rows(q).RowHeight, h, w.Rows(q)) for q in range(1, 11)) +
                " C " + " ".join(one(w.Columns(q).ColumnWidth, d, w.Columns(q)) for q in range(1, 11)))

    def run(name, f):
        w = made()
        try:
            f(w)
        except Exception:  # noqa: BLE001
            name += " raises"
        out.append(f"{name}: {read(w)}")
        w.Delete()

    for s, d in (("2:2", "6:6"), ("1:4", "6:9"), ("6:6", "2:2"), ("2:2", "6:8"), ("3:3", "7:7"), ("7:7", "3:3"), ("2:3", "4:4"), ("4:4", "8:8"), ("8:8", "4:4")):
        run(f"copy rows {s} {d}", lambda w, s=s, d=d: w.Rows(s).Copy(w.Rows(d)))
    run("copy rows to a cell", lambda w: w.Rows("1:4").Copy(w.Range("A6")))
    for s, d in (("B:B", "F:F"), ("A:D", "F:I"), ("F:F", "B:B"), ("B:B", "F:H"), ("C:C", "G:G"), ("G:G", "C:C"), ("D:D", "H:H"), ("H:H", "D:D")):
        run(f"copy cols {s} {d}", lambda w, s=s, d=d: w.Columns(s).Copy(w.Columns(d)))
    run("copy cols to a cell", lambda w: w.Columns("A:B").Copy(w.Range("F1")))
    run("copy part of a row", lambda w: w.Range("A2:H2").Copy(w.Range("A7")))
    for s, d in (("2:2", "7:7"), ("2:4", "7:9")):
        run(f"cut rows {s}", lambda w, s=s, d=d: w.Rows(s).Cut(w.Rows(d)))
    for s, d in (("B:B", "G:G"), ("B:D", "G:I")):
        run(f"cut cols {s}", lambda w, s=s, d=d: w.Columns(s).Cut(w.Columns(d)))
    for a in ("2:5", "3:6", "4:6", "6:8", "1:4"):
        run(f"FillDown {a}", lambda w, a=a: w.Range(a).FillDown())
        run(f"FillUp {a}", lambda w, a=a: w.Range(a).FillUp())
    for a in ("B:E", "C:F", "D:F", "F:H", "A:D"):
        run(f"FillRight {a}", lambda w, a=a: w.Range(a).FillRight())
        run(f"FillLeft {a}", lambda w, a=a: w.Range(a).FillLeft())
    for kind in (0, 1, 3, 4, 10):
        for s, d in (("2:2", "2:6"), ("2:3", "2:8"), ("4:4", "2:4"), ("6:6", "2:6"), ("B:B", "B:E"), ("B:C", "B:H"), ("D:D", "B:D")):
            run(f"AutoFill {kind} {s} {d}", lambda w, s=s, d=d, kind=kind: w.Range(s).AutoFill(w.Range(d), kind))

    def whole(w):
        w2 = wb.Worksheets.Add()
        w.Cells.Copy(w2.Cells)
        out.append("the whole sheet: " + read(w2))
        w2.Delete()
    run("copy Cells", whole)
    return out


def pastes(wb):
    """The cells whole rows and columns are pasted on, on their own sheet and on one with more data and formats."""
    out = []

    def read(w):
        rows = []
        for i in range(1, 23):
            vs = [w.Cells(i, j).Value2 for j in range(1, 20)]
            rows.append(",".join("" if v is None else f"{v:g}" for v in vs).rstrip(","))
        fills = " ".join(f"{a}={int(w.Range(a).Interior.Color)}" for a in ("B2", "B30", "J3", "J15", "J30", "K15", "T15", "B15"))
        return "/".join(rows).rstrip("/") + " " + fills + f" {w.Cells(1048576, 1).Value2} {w.Cells(2, 16384).Value2} {w.Cells(6, 16384).Value2}"

    def run(name, f, other=False):
        a = _sheet(wb, 5, 8)
        a.Range("B2").Interior.Color = 255
        a.Columns(5).Interior.Color = 65280
        a.Rows(4).Interior.Color = 16711680
        b = a
        if other:
            b = _sheet(wb, 20, 12)
            b.Rows(15).Interior.Color = 65535
            b.Columns(10).Interior.Color = 65535
        try:
            f(a, b)
        except Exception:  # noqa: BLE001
            name += " raises"
        out.append(f"{name}: {read(b)}")
        a.Delete()
        if other:
            b.Delete()

    for s, d in (("2:2", "6:8"), ("2:3", "6:9"), ("2:3", "6:8"), ("4:4", "7:7"), ("4:5", "7:12")):
        run(f"rows {s} {d}", lambda a, b, s=s, d=d: a.Rows(s).Copy(a.Rows(d)))
    for s, d in (("B:B", "J:L"), ("B:C", "J:M"), ("B:C", "J:L"), ("E:E", "J:J"), ("E:F", "J:M")):
        run(f"cols {s} {d}", lambda a, b, s=s, d=d: a.Columns(s).Copy(a.Columns(d)))
    for s, d in (("B:B", "J1:L1"), ("B:C", "J1:M1"), ("B:B", "J1:L5"), ("2:2", "A7:A9"), ("2:2", "A7:H9"), ("2:2", "A7:P9"), ("B2", "J:J"),
                 ("B2:B3", "J:J"), ("B2:C2", "8:8"), ("B2:C3", "10:13"), ("B2", "J:K"), ("B2:C3", "J:K")):
        run(f"{s} to {d}", lambda a, b, s=s, d=d: a.Range(s).Copy(a.Range(d)))
    for s, d in (("B:B", "B:B"), ("B:C", "J1"), ("E:E", "J:J"), ("2:2", "15:15"), ("4:4", "15:15"), ("2:2", "A15:A16"), ("Z:Z", "B:B"), ("99:99", "15:15"),
                 ("Y:Z", "B:C"), ("E:E", "L:M"), ("3:5", "14:16")):
        run(f"other {s} {d}", lambda a, b, s=s, d=d: a.Range(s).Copy(b.Range(d)), True)
    run("other Cells", lambda a, b: a.Cells.Copy(b.Cells), True)
    run("other Cells to A1", lambda a, b: a.Cells.Copy(b.Range("A1")), True)
    run("other cut B:B", lambda a, b: a.Columns("B").Cut(b.Columns("B")), True)
    run("other cut 2:2", lambda a, b: a.Rows("2").Cut(b.Rows("15")), True)
    run("other cut Cells", lambda a, b: a.Cells.Cut(b.Cells), True)
    return out


def areas(wb):
    """One area pasted on several, several pasted on one: repeated, closed up or refused."""
    out = []

    def run(src, dst):
        w = wb.Worksheets.Add()
        for i in range(8):
            for j in range(8):
                w.Cells(1 + i, 1 + j).Value2 = 10 * (i + 1) + j
        e = ""
        try:
            w.Range(src).Copy(w.Range(dst))
        except Exception:  # noqa: BLE001
            e = " raises"
        rows = []
        for i in range(1, 15):
            vs = [w.Cells(i, j).Value2 for j in range(1, 14)]
            rows.append(",".join("" if v is None else f"{v:g}" for v in vs).rstrip(","))
        out.append(f"{src} to {dst}{e}: " + "/".join(rows).rstrip("/"))
        w.Delete()

    for s in ("A1,A3", "B2:C2,B4:C4", "A1:B1,D1:E1", "A1:A2,C1:C2"):
        for d in ("A1", "A3", "A4", "B1", "B2", "B3", "C1", "B4", "J1", "J1:J2", "J1:J4", "J1:K3", "J1:M4", "B10:C13", "J1,J5", "J1:J2,L1:L2"):
            run(s, d)
    for s in ("A1", "A1:A2", "A1:B2"):
        for d in ("J1,J5", "J1:J2,L1:L2", "J1:J3,L1:L2", "J1:J3,L1:L3", "A3,A5", "A2,A5", "B1,B2", "J1:K1,J3:K4", "J:J,L:L", "10:10,12:12"):
            run(s, d)
    return out


PARTS = {"outline": outline, "inserts": inserts, "sizes": sizes, "pastes": pastes, "areas": areas}
