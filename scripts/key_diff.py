# SPDX-License-Identifier: Apache-2.0
r"""Random sequences of the keys a person presses, in a hidden Excel of the script's own and in a hidden YCGrid, compared.

    <YCGrid>\runtime\python\python.exe -E -s scripts\key_diff.py excel  OUT.json --comtypes DIR [--seed S] [--cases N] [--ops K]
    <YCGrid>\runtime\python\python.exe -E -s scripts\key_diff.py ycgrid OUT.json [--seed S] [--cases N] [--ops K]
    <YCGrid>\runtime\python\python.exe -E -s scripts\key_diff.py compare EXCEL.json YCGRID.json
    <YCGrid>\runtime\python\python.exe -E -s scripts\key_diff.py fixture tests\data\excel_keys_measured.json EXCEL.json...

Each case is a sheet set up in a state (SHEETS) and a sequence of operations (OPS: a key, an entry typed and ended with
Enter, Tab or Ctrl+Enter, a formula made by pointing with the arrows). After every operation both sides record the
formulas and values of A1:J16, the selection, the active cell, which rows and columns are hidden and the bold cells, so
`compare` names the first operation that differs. Excel gets its keys posted to its sheet window (EXCEL7) with the
modifiers in the shared keyboard state, as docs/pitfalls.md describes; no operation copies, cuts or pastes, since Windows'
clipboard is the user's. A sequence is drawn from the seed and the case's number only, so `--only N` repeats one case
on either side, and `--keys "op,op"` runs operations given by name over each sheet (`--sheets a,b`) instead.

The Excel side needs comtypes in --comtypes (pip install comtypes --target DIR). The Excel is killed by its own
process id at the end. What differs by design (docs/excel-parity-backlog.md) is noise to set aside.
"""
from __future__ import annotations

import argparse
import ctypes
import json
import os
import random
import re
import sys
import threading
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "python"))

LIST = [["Name", "Qty", "Price", "Total"], ["AAPL", 10, 1.5, "=B2*C2"], ["MSFT", 20, 2.25, "=B3*C3"],
        ["TSMC", 30, 3, "=B4*C4"], ["NVDA", 40, 4.75, "=B5*C5"], ["AMZN", 50, 5, "=B6*C6"]]


def put(ws, rows, r0=1, c0=1):
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            if v is not None:
                ws.Cells(r0 + i, c0 + j).Formula = v


def sheet_list(ws):
    put(ws, LIST)


def sheet_gaps(ws):  # two blocks with gaps, numbers only
    put(ws, [[1, 2, None, 4], [5, None, None, 8], [None, None, None, None], [9, 10, 11, None], [13, "x", None, "=A1+A2"]], 2, 2)


def sheet_holes(ws):  # a block B2:E6 whose corners, an edge cell and a middle cell are blank
    put(ws, [[None, 2, 3, None], [5, 6, None, 8], [9, None, 11, 12], [13, 14, 15, 16], [None, 18, 19, None]], 2, 2)


def sheet_merged(ws):
    put(ws, LIST)
    ws.Range("B3:C4").Merge()
    ws.Range("F2:G3").Merge()


def sheet_hidden(ws):
    put(ws, LIST)
    ws.Rows(4).Hidden = True
    ws.Columns(3).Hidden = True


def sheet_filter(ws):
    put(ws, LIST)
    ws.Range("A1:D6").AutoFilter(2, ">15")


def sheet_table(ws):
    put(ws, LIST)
    # the case's table is Table1, as in the new workbook Excel measured each case in: YCGrid's replay makes every case's
    # table in one workbook, whose default names count on (feature walk f8-23)
    ws.ListObjects.Add(1, ws.Range("A1:D6"), MISSING, 1).Name = "Table1"


def sheet_arrays(ws):
    put(ws, [[1, 2], [3, 4], [5, 6], [7, 8]])
    ws.Range("D1:D4").FormulaArray = "=A1:A4*2"
    ws.Range("F1").Formula2 = "=SEQUENCE(3)"


def sheet_empty(ws):
    pass


def sheet_protected(ws):  # an order sheet: only B2:C4 may be typed into
    put(ws, LIST)
    ws.Range("B2:C4").Locked = False
    ws.Protect()


DATE_FORMATS = ["m/d/yyyy", "h:mm", "mmm-yy", "yyyy/m/d", "h:mm:ss", "d-mmm", "m/d/yy h:mm", "mm:ss", "0.00", "[h]:mm"]


def sheet_dates(ws):  # empty cells B2:B11 in date, time and number formats, to type into
    for i, f in enumerate(DATE_FORMATS):
        ws.Cells(2 + i, 2).NumberFormat = f


def sheet_validated(ws):  # a list and a range to type into
    put(ws, LIST)
    ws.Range("A2:A6").Validation.Add(3, 1, 1, "AAPL,MSFT,TSMC")
    ws.Range("B2:B6").Validation.Add(1, 1, 1, "1", "100")


SHEETS = {"list": sheet_list, "gaps": sheet_gaps, "holes": sheet_holes, "merged": sheet_merged, "hidden": sheet_hidden, "filter": sheet_filter,
          "table": sheet_table, "arrays": sheet_arrays, "empty": sheet_empty}
# not drawn by seed (Excel answers a refused key with a message): given by --sheets
def sheet_tfilter(ws):  # the table filtered by Qty < 35 (its last two rows hidden): a table's edge counts for End where a list's doesn't
    sheet_table(ws)
    ws.Range("A1:D6").AutoFilter(2, "<35")


def sheet_audit(ws):  # formulas that read formulas, levels apart: Ctrl+Shift+[ joins the areas of every level
    for addr, f in (("A1", "1"), ("A2", "1"), ("A3", "=A1+1"), ("C3", "5"), ("A4", "=SUM(A1:A3)"), ("B4", "=A4*2"),
                    ("C4", "=B4+C3"), ("E3", "1"), ("E4", "1"), ("F4", "=E4"), ("G4", "=F4+E3"), ("H5", "3"),
                    ("I5", "2"), ("H6", "=H5*1"), ("J6", "=H6+I5"), ("E8", "1"), ("F8", "=E8"), ("G8", "=F8"),
                    ("H8", "=G8+E9"), ("E9", "2"), ("B10", "1"), ("B11", "=B10"), ("C11", "=B11"), ("C12", "=C11+B12"),
                    ("B12", "4")):
        ws.Range(addr).Formula = f


MORE_SHEETS = {"protected": sheet_protected, "validated": sheet_validated, "dates": sheet_dates, "tfilter": sheet_tfilter,
               "audit": sheet_audit}

MOVES = {
    "Down": "Down", "Up": "Up", "Left": "Left", "Right": "Right", "c-Down": "c-Down", "c-Up": "c-Up", "c-Left": "c-Left",
    "c-Right": "c-Right", "s-Down": "s-Down", "s-Up": "s-Up", "s-Left": "s-Left", "s-Right": "s-Right",
    "c-s-Down": "c-s-Down", "c-s-Up": "c-s-Up", "c-s-Left": "c-s-Left", "c-s-Right": "c-s-Right", "Home": "Home",
    "c-Home": "c-Home", "c-End": "c-End", "c-s-Home": "c-s-Home", "c-s-End": "c-s-End", "s-Home": "s-Home", "Tab": "Tab",
    "s-Tab": "s-Tab", "Enter": "Enter", "s-Enter": "s-Enter", "c-A": "c-A", "c-Space": "c-Space", "s-Space": "s-Space",
    "c-s-8": "c-s-8", "c-Period": "c-Period", "s-Backspace": "s-Backspace", "End Down": "End Down", "End Right": "End Right",
    "End Up": "End Up", "End Left": "End Left", "End s-Down": "End s-Down", "F8 move": "F8 Down Right F8",
    "End Home": "End Home", "a-Semicolon": "a-Semicolon", "F8 end": "F8 c-Down Escape",
}
EDITS = {
    "type 7": "'7 Enter", "type 7 Tab": "'7 Tab", "type 7 c-Enter": "'7 c-Enter", "type ab": "'ab Enter",
    "type 7 s-Enter": "'7 s-Enter", "type 7 s-Tab": "'7 s-Tab", "type 7 Down": "'7 Down", "type 7 Right": "'7 Right",
    "type 7 Esc": "'7 Escape", "type a": "'a Enter", "type t": "'t Enter", "type 12.5%": "'12.5% Enter", "type -3": "'-3 Enter",
    "point up": "'= Up '+ Left Enter", "point sum": "'=sum( Up s-Up Enter", "point c-Up": "'=sum( Up c-s-Up ') Enter",
    "point F4": "'= Left F4 Enter", "type =1+2": "'=1+2 Enter", "type =a1 c-Enter": "'=a1*2 c-Enter",
    "F2 append": "F2 '5 Enter", "F2 Home": "F2 Home '1 Enter", "F2 bs": "F2 Backspace Enter", "F2 Esc": "F2 '9 Escape",
    "F2 F2 point": "F2 '+ F2 Left F2 Enter", "F2 c-Enter": "F2 c-Enter", "F2 Tab": "F2 Tab", "F2 s-Home del": "F2 s-Home Delete '4 Enter",
    "Delete": "Delete", "Backspace type": "Backspace '8 Enter", "Backspace Enter": "Backspace Enter", "Backspace Esc": "Backspace Escape",
    "c-D": "c-D", "c-R": "c-R", "c-Quote": "c-Quote Enter", "c-s-Quote": "c-s-Quote Enter", "AutoSum": "a-Equal Enter",
    "c-B": "c-B", "c-9": "c-9 W Down", "c-s-9": "c-s-9", "c-0": "c-0 W Right", "c-Z": "c-Z", "F4": "F4",
    "row del": "s-Space c-Minus", "row ins": "s-Space c-s-Equal", "col del": "c-Space c-Minus", "col ins": "c-Space c-s-Equal",
    "c-s-L": "c-s-L", "arr": "'=a1:a2*2 c-s-Enter", "spill": "'=a1:a2 Enter", "a-Enter": "'a a-Enter 'b Enter",
    "c-Z c-Z": "c-Z c-Z", "c-Z c-Y": "c-Z c-Y", "c-s-7": "c-s-7", "c-s-Minus": "c-s-Minus", "c-5": "c-5",
    "c-I": "c-I", "c-U": "c-U", "c-s-5": "c-s-5", "c-s-6": "c-s-6", "F2 c-Left": "F2 c-Left '3 Enter", "F2 c-s-Left": "F2 c-s-Left Delete '6 Enter",
    "F2 Left bs": "F2 Left Backspace Enter", "type 1e3": "'1e3 Enter", "type 50%": "'50% Enter", "type 1 1/2": "'1_1/2 Enter",
    "type ='x": "'' '007 Enter", "type TRUE": "'true Enter", "group rows": "s-Space a-s-Right", "ungroup rows": "s-Space a-s-Left",
    "c-[": "c-[", "c-]": "c-]", "c-s-[": "c-s-[", "c-s-]": "c-s-]", "point c-Space": "'=sum( Left c-Space ') Enter", "point 2": "'=sum( Up ', Left ') Enter", "point F4 F4": "'= Up F4 F4 Enter",
    "type c-Enter =": "'=row() c-Enter", "type &": "'=a1&b1 Enter", "F2 c-Home": "F2 c-Home Delete Enter", "type 7 Up": "'7 Up", "type 7 Left": "'7 Left",
    "type 7 c-Down": "'7 c-Down", "type 7 Home": "'7 Home", "type 7 c-Home": "'7 c-Home", "type 7 s-Right": "'7 s-Right",
    }
# clicks: M:<what>:<where>[:<modifiers>] (a drag can't be measured in a hidden Excel: it follows the real pointer)
CLICKS = {}
for _a in ("A1", "B3", "D4", "E5", "F2", "C7", "B6"):
    CLICKS[f"click {_a}"] = f"M:cell:{_a}"
    CLICKS[f"c-click {_a}"] = f"M:cell:{_a}:c"
    CLICKS[f"s-click {_a}"] = f"M:cell:{_a}:s"
    CLICKS[f"7 click {_a}"] = f"'7 M:cell:{_a}"
    CLICKS[f"= click {_a}"] = f"'= M:cell:{_a} Enter"
    CLICKS[f"dbl {_a}"] = f"M:dbl:{_a} '5 Enter"
for _a in ("B", "D", "F"):
    CLICKS[f"col {_a}"] = f"M:col:{_a}"
    CLICKS[f"s-col {_a}"] = f"M:col:{_a}:s"
    CLICKS[f"c-col {_a}"] = f"M:col:{_a}:c"
    CLICKS[f"sum col {_a}"] = f"'=sum( M:col:{_a} ') Enter"
for _a in ("2", "4", "7"):
    CLICKS[f"row {_a}"] = f"M:row:{_a}"
    CLICKS[f"s-row {_a}"] = f"M:row:{_a}:s"
    CLICKS[f"c-row {_a}"] = f"M:row:{_a}:c"
    CLICKS[f"sum row {_a}"] = f"'=sum( M:row:{_a} ') Enter"
CLICKS |= {
    "corner": "M:corner:A1", "=sum click s-click": "'=sum( M:cell:B3 M:cell:D5:s ') Enter", "=sum click c-click": "'=sum( M:cell:B3 M:cell:D5:c ') Enter",
    "= click + click": "'= M:cell:B2 '+ M:cell:C3 Enter", "= click F4": "'= M:cell:B2 F4 Enter", "= click Down": "'= M:cell:B2 Down Enter",
    "=sum click s-Down": "'=sum( M:cell:B2 s-Down s-Down ') Enter", "F2 = click": "F2 '+ M:cell:C3 Enter", "F2 + Enter": "F2 '+ Enter", "type -3+": "'-3+ Enter", "type +1+": "'+1+ Enter", "type -1)": "'-1) Enter", "type +(1": "'+(1 Enter", "type -A1:": "'-A1: Enter", "type -1 2": "'-1_2 Enter", "type +2x3": "'+2x3 Enter", "type -B2*": "'-B2* Enter", "type =-3+": "'=-3+ Enter", "type -SUM(B2": "'-SUM(B2 Enter", "F2 = Up +1": "F2 End '= Up '+1 Enter", "F2 Up +1": "F2 Up '+1 Enter", "F2 = Up": "F2 End '= Up Enter", "F2 Down +1": "F2 Down '+1 Enter", "F2 = Up Up +1": "F2 '= Up Up '+1 Enter", "type a1&x": "'=a1&\"x\" Enter", "type x&a1": "'=\"x\"&a1 Enter", "type b1&a1": "'=b1&a1 Enter", "type concat": "'=concat(a1,b1) Enter", "type a1": "'=a1 Enter", "type a1&a2": "'=a1&a2 Enter", "type -a1&b1": "'=-a1&b1 Enter", "type text(a1)": "'=text(a1,\"0\") Enter", "type a1&b1&c1": "'=a1&b1&c1 Enter", "type a1&b1&d1": "'=a1&b1&d1 Enter", "type (a1&b1)": "'=(a1&b1) Enter", "type a1&b1+0": "'=a1&b1+0 Enter", "type sum(a1)&b1": "'=sum(a1)&b1 Enter", "type a1&a1": "'=a1&a1 Enter", "type a1*b1": "'=a1*b1 Enter", "type a1/b1": "'=a1/b1 Enter", "c-s-Quote x": "c-s-Quote 'x Enter", "c-Quote x": "c-Quote 'x Enter", "type tr": "'tr Enter", "type Trade": "'Trade Enter", "type fa": "'fa Enter", "type Fast": "'Fast Enter", "type FALSE": "'false Enter", "type ts": "'ts Enter", "type TRADE": "'TRADE Enter", "type trade": "'trade Enter", "type 5": "'5 Enter", "type TR": "'TR Enter", "F2 + click B3": "F2 '+ M:cell:B3 Enter", "= click click": "'= M:cell:B2 M:cell:D4 Enter",
    "= click Esc": "'= M:cell:B2 Escape", "=sum col s-col": "'=sum( M:col:B M:col:D:s ') Enter", "7 col D": "'7 M:col:D", "7 row 4": "'7 M:row:4",
    "dbl fill": "M:dblfill:", "dbl edge down": "M:dbledge:down", "dbl edge right": "M:dbledge:right", "dbl edge up": "M:dbledge:up", "dbl edge left": "M:dbledge:left",
    "s-dbl edge down": "M:dbledge:down:s", "s-dbl edge right": "M:dbledge:right:s",
}
# (not drawn: what an edge double-click or a caret placed by a click does depends on pixels and fonts)
RANDOM_CLICKS = [k for k in CLICKS if "dbl edge" not in k and not k.startswith("dbl ")]
# typed by hand (--keys) only: a date, a time and an amount read by the region in a hidden Excel (Taiwan's takes
# 1/5/2026 as text, shows 8:30 as hh:mm and $5 as $#,##0;[Red]-$#,##0), so random cases would measure the region
HAND = {# Ctrl+click on a cell of the selection while a formula is typed, after a click or not (key_diff seed 7969)
        "=sum C3 c-C4": "'=sum( M:cell:C3 M:cell:C4:c ') Enter", "=sum F3 c-C4": "'=sum( M:cell:F3 M:cell:C4:c ') Enter",
        "=sum C3 c-F4": "'=sum( M:cell:C3 M:cell:F4:c ') Enter", "=sum c-C4": "'=sum( M:cell:C4:c ') Enter",
        "=sum B3 c-C4": "'=sum( M:cell:B3 M:cell:C4:c ') Enter", "=sum F3 c-F4": "'=sum( M:cell:F3 M:cell:F4:c ') Enter",
        "=sum C3 c-C3": "'=sum( M:cell:C3 M:cell:C3:c ') Enter",
        "type 1/5/2026": "'1/5/2026 Enter","F2 Enter": "F2 Enter", "c-Quote Tab": "c-Quote Tab",
        "type 8:30": "'8:30 Enter", "type $5": "'$5 Enter", "ins keys": "c-s-Equal", "del keys": "c-Minus",
        # a reference pointed at with one arrow, then Enter or Tab: where the entry ends after pointing into a merged cell
        "point Left": "'= Left Enter", "point Up": "'= Up Enter", "point Right": "'= Right Enter", "point Down": "'= Down Enter",
        "point Left Tab": "'= Left Tab", "point Up Tab": "'= Up Tab", "point Left Left": "'= Left Left Enter",
        "point Left Right": "'= Left Right Enter", "point Left Esc": "'= Left Escape", "point Left s-Enter": "'= Left s-Enter",
        "point Left plus Up": "'= Left '+ Up Enter", "point Left c-Enter": "'= Left c-Enter", "point Left F2": "'= Left F2 Enter",
        "point Left s-Tab": "'= Left s-Tab", "point Up s-Enter": "'= Up s-Enter", "point Down Enter": "'= Down Enter",
        "point Right Tab": "'= Right Tab", "point Down Tab": "'= Down Tab", "point Right s-Enter": "'= Right s-Enter",
        # an entry with a format of its own over several cells (Ctrl+Enter): which cells take its format
        "type 50% c-Enter": "'50% c-Enter", "type 12.5 c-Enter": "'12.5 c-Enter", "type $5 c-Enter": "'$5 c-Enter",
        "type 1e3 c-Enter": "'1e3 c-Enter",
        # a click points, then an arrow goes on: where the entry ends
        "= click B2 Enter": "'= M:cell:B2 Enter", "= click B2 Right": "'= M:cell:B2 Right Enter", "= click A2 Down": "'= M:cell:A2 Down Enter",
        "= click B2 Down Tab": "'= M:cell:B2 Down Tab", "= click E2 Left": "'= M:cell:E2 Left Enter", "= click B5 Up": "'= M:cell:B5 Up Enter",
        # what Formula AutoCorrect makes of a value typed after a closing parenthesis, or a parenthesis after a value
        "typo )5": "'=(1+2)5 Enter", "typo SUM()5": "'=SUM(1,2)5 Enter", "typo 2(": "'=2(3) Enter", "typo )(": "'=(1)(2) Enter",
        "typo )A1": "'=(2)A1 Enter", "typo A1(": "'=A1(2) Enter", "typo )2.5": "'=(2)2.5 Enter", "typo )_5": "'=(1+2)_5 Enter",
        "typo )5)": "'=SUM((1)5) Enter", "typo )-5": "'=(2)-5 Enter",
        # a total above the cell AutoSum is pressed in (key_diff seed 15601: =SUM(D3:D5) in D3 of a filtered list)
        "type =SUM(D3:D5)": "'=SUM(D3:D5) Enter", "type =SUM(D4:D5)": "'=SUM(D4:D5) Enter",
        "type =SUM(B3:C3)": "'=SUM(B3:C3) Enter", "type =SUM(D2:D2)": "'=SUM(D2:D2) Enter",
        "type subtotal D2:D2": "'=SUBTOTAL(9,D2:D2) Enter", "type =SUM(B2:C2)": "'=SUM(B2:C2) Enter", "type =SUM(D1:D2)": "'=SUM(D1:D2) Enter",
        "type =SUM(B2:B2)": "'=SUM(B2:B2) Enter"}
class _Ops(dict):
    """The operations by name, any text typed and ended with Enter as `type:<text>` (_ for a space, {c} for a comma), and any
    keys as `keys:<token>~<token>...` (the tokens the named operations use, `'+` for typed text): a matrix of entries
    (typos Formula AutoCorrect fixes, key_diff seed 17101) or of key sequences needs no name of its own for each."""

    @staticmethod
    def _generic(op):
        if not isinstance(op, str) or " " in op:
            return None
        op = op.replace("{c}", ",")
        if op.startswith("type:") and len(op) > 5:
            return f"'{op[5:]} Enter"
        if op.startswith("keys:") and len(op) > 5:
            return " ".join(t for t in op[5:].split("~") if t)
        return None

    def __contains__(self, op):
        return super().__contains__(op) or self._generic(op) is not None

    def __missing__(self, op):
        g = self._generic(op)
        if g is None:
            raise KeyError(op)
        return g


OPS = _Ops({**MOVES, **EDITS, **CLICKS, **HAND})
LAST_CELL = {"c-End", "c-s-End", "End Home"}
SHRINKS = {"row del", "col del", "Delete", "Backspace Enter", "c-Z", "c-Z c-Y", "c-Z c-Z"}
# "W" in an operation: a person's pause before the next key, past the engine's work on the one before: Ctrl+9 over
# rows 4:1048576 takes YCGrid's engine about 60 ms, and Down one frame after it read the rows still shown (seed 7900)
PAUSE = "w:15"
REPEATABLE = {"Delete", "c-B", "c-5", "c-D", "c-R", "row del", "row ins", "col del", "col ins", "c-9", "c-0", "c-s-7"}

VK = {"Enter": 0x0D, "Tab": 0x09, "Escape": 0x1B, "Backspace": 0x08, "Delete": 0x2E, "Space": 0x20, "Left": 0x25, "Up": 0x26,
      "Right": 0x27, "Down": 0x28, "Home": 0x24, "End": 0x23, "F2": 0x71, "F4": 0x73, "F8": 0x77, "Period": 0xBE, "Quote": 0xDE,
      "Semicolon": 0xBA, "Equal": 0xBB, "Minus": 0xBD, "[": 0xDB, "]": 0xDD}
CHARS = {"=": (0, 0xBB), "+": (1, 0xBB), "-": (0, 0xBD), "*": (1, 0x38), "(": (1, 0x39), ")": (1, 0x30), ".": (0, 0xBE), ",": (0, 0xBC),
         ":": (1, 0xBA), "%": (1, 0x35), "/": (0, 0xBF), "'": (0, 0xDE), "$": (1, 0x34), "&": (1, 0x37), " ": (0, 0x20), '"': (1, 0xDE),
         "^": (1, 0x36), ">": (1, 0xBE), "<": (1, 0xBC), "@": (1, 0x32), "#": (1, 0x33), "!": (1, 0x31), "{": (1, 0xDB), "}": (1, 0xDD)}
MISSING = None
EXT = {"Left", "Up", "Right", "Down", "Home", "End", "Delete"}


def case_for(seed, n, k, clicks=False):
    rng = random.Random(f"{seed}:{n}")
    sheet = rng.choice(list(SHEETS))
    start = rng.choice(["A1", "B2", "B3", "C5", "D4", "E2", "F3", "A7", "B2:C4", "D2:D6", "A3:C3", "G9"])
    if sheet in ("filter", "hidden"):  # a key right after a hidden cell was selected through COM is lost in Excel
        start = rng.choice(["A1", "B3", "D3", "E5", "F3", "A7", "A5:B6", "D5:D6"])
    ops = []
    for _ in range(k):
        op = rng.choice(RANDOM_CLICKS) if clicks and rng.random() < 0.5 else rng.choice(list(MOVES) if rng.random() < 0.45 else list(EDITS))
        while op == "c-Z c-Y" and not (ops and ops[-1].startswith(("type 7", "type a", "point", "Delete", "c-B", "c-5"))):
            op = rng.choice(list(EDITS))  # with nothing undone, Excel's Ctrl+Y repeats an earlier case's command
        while op == "F4" and not (ops and ops[-1] in REPEATABLE):  # F4 would repeat an earlier case's command
            op = rng.choice(list(EDITS))
        while op in LAST_CELL and any(o in SHRINKS for o in ops):  # Excel's last cell stays where it was until a save
            op = rng.choice(list(MOVES))
        # an outline's symbols take a margin beside the headers that Excel's places for clicks (`prepare`) don't know:
        # a click after grouping landed a column or row early (=A6 for B6, seed 7600)
        while clicks and op.startswith("group"):
            op = rng.choice(list(EDITS))
        ops.append(op)
    return {"n": n, "sheet": sheet, "start": start, "ops": ops}


def own_cell_click(tokens, n, ws, edited):
    """A click on the cell being typed into (its merged area): it lands in the editor over the cell for a person, and one
    posted to Excel's sheet window passes under the editor and pointed at the cell (=D4 in D4, seed 7600), so neither
    side clicks it."""
    what, where = (tokens[n].split(":") + ["", ""])[1:3]
    typing = any(t.startswith("'") or t == "F2" for t in tokens[:n])
    return typing and what in ("cell", "dbl") and ws.Range(where).MergeArea.Address() == edited


# --- Excel ---

class Keys:
    def __init__(self, xl, hwnd_top):
        self.u = ctypes.windll.user32
        self.xl = xl
        self.hwnd = self._find(hwnd_top, "EXCEL7")
        self.tid = self.u.GetWindowThreadProcessId(ctypes.c_void_p(self.hwnd), None)
        self.me = ctypes.windll.kernel32.GetCurrentThreadId()

    def _find(self, top, cls):
        found = []
        proc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def cb(h, _):
            buf = ctypes.create_unicode_buffer(64)
            self.u.GetClassNameW(ctypes.c_void_p(h), buf, 64)
            if buf.value == cls:
                found.append(h)
                return False
            return True
        self.u.EnumChildWindows(ctypes.c_void_p(top), proc(cb), None)
        return found[0]

    def ready(self, tries=1):
        for _ in range(tries):
            try:
                return bool(self.xl.Ready)
            except Exception:  # noqa: BLE001 (refused while a cell is edited)
                time.sleep(0.01)
        return False

    def chord(self, vk, ctrl=0, shift=0, alt=0, ext=False):
        u = self.u
        u.AttachThreadInput(self.me, self.tid, True)
        st = (ctypes.c_ubyte * 256)()
        u.GetKeyboardState(st)
        old = bytes(st)
        for on, a, b in ((ctrl, 0x11, 0xA2), (shift, 0x10, 0xA0), (alt, 0x12, 0xA4)):
            st[a] = st[b] = 0x80 if on else 0
        # Caps Lock off for the keys sent (the state is shared with the machine's keyboard: with the user's Caps Lock on,
        # every letter typed into Excel came out upper case, key_diff seed 7968); put back with the rest after
        st[0x14] = 0
        u.SetKeyboardState(st)
        down, up = (0x104, 0x105) if alt else (0x100, 0x101)
        bits = (0x20000000 if alt else 0) | (0x01000000 if ext else 0) | 1
        u.PostMessageW(ctypes.c_void_p(self.hwnd), down, ctypes.c_void_p(vk), ctypes.c_void_p(bits))
        time.sleep(0.12 if vk in (0xBB, 0xBD) and ctrl else 0.04)  # a COM call inside a row's insertion crashed Excel itself
        self.ready()
        u.PostMessageW(ctypes.c_void_p(self.hwnd), up, ctypes.c_void_p(vk), ctypes.c_void_p(bits | 0xC0000000))
        self.ready()
        time.sleep(0.01)
        u.SetKeyboardState((ctypes.c_ubyte * 256)(*old))
        u.AttachThreadInput(self.me, self.tid, False)

    def mouse(self, tok):
        """A click of the sheet window, hidden as it is: its pixels are 96 dpi ones, the headers 30 x 24 of them."""
        what, where, mods = (tok.split(":") + ["", ""])[1:4]
        u = self.u
        if self.places[tok] is None:
            return
        x, y = self.places[tok]
        lp = ctypes.c_void_p((int(y) << 16) | (int(x) & 0xFFFF))
        u.AttachThreadInput(self.me, self.tid, True)
        st = (ctypes.c_ubyte * 256)()
        u.GetKeyboardState(st)
        old = bytes(st)
        st[0x11] = st[0xA2] = 0x80 if "c" in mods else 0
        st[0x10] = st[0xA0] = 0x80 if "s" in mods else 0
        u.SetKeyboardState(st)
        flags = (8 if "c" in mods else 0) | (4 if "s" in mods else 0)
        posts = [(0x200, flags), (0x201, flags | 1), (0x202, flags)]
        if what.startswith("dbl"):
            posts += [(0x203, flags | 1), (0x202, flags)]
        for m, wp in posts:
            u.PostMessageW(ctypes.c_void_p(self.hwnd), m, ctypes.c_void_p(wp), lp)
            time.sleep(0.04)
            self.ready()
        u.SetKeyboardState((ctypes.c_ubyte * 256)(*old))
        u.AttachThreadInput(self.me, self.tid, False)
        time.sleep(0.6 if what.startswith("dbl") else 0.02)  # (the next click is no double-click)

    def prepare(self, tokens):
        """Where the clicks of an operation go, asked before it starts: Excel answers nothing while a cell is edited."""
        self.places = {}
        k = 4 / 3
        ws, win = self.xl.ActiveSheet, self.xl.ActiveWindow
        edited = self.xl.ActiveCell.MergeArea.Address()
        for n, tok in enumerate(tokens):
            if not tok.startswith("M:"):
                continue
            if own_cell_click(tokens, n, ws, edited):
                self.places[tok] = None
                continue
            if win.ScrollRow != 1 or win.ScrollColumn != 1:
                win.ScrollRow = win.ScrollColumn = 1
            what, where, _ = (tok.split(":") + ["", ""])[1:4]
            if what in ("cell", "dbl"):
                c = ws.Range(where)
                x, y = 30 + (c.Left + c.Width / 2) * k, 24 + (c.Top + c.Height / 2) * k
            elif what == "col":
                c = ws.Range(where + "1")
                x, y = 30 + (c.Left + c.Width / 2) * k, 12
            elif what == "row":
                c = ws.Range("A" + where)
                x, y = 12, 24 + (c.Top + c.Height / 2) * k
            elif what == "corner":
                x, y = 10, 10
            else:
                c = self.xl.Selection
                right, bottom = 30 + (c.Left + c.Width) * k, 24 + (c.Top + c.Height) * k
                x, y = {"down": ((30 + c.Left * k + right) / 2, bottom - 2), "up": ((30 + c.Left * k + right) / 2, 24 + c.Top * k + 1),
                        "left": (30 + c.Left * k + 1, (24 + c.Top * k + bottom) / 2), "right": (right - 2, (24 + c.Top * k + bottom) / 2)}.get(where, (right - 1, bottom - 1))
            # (a header's click is placed from the line's first cell: with row 1 or column A hidden it isn't made, as a
            # click posted to a column's header over hidden rows left this Excel stuck; click_steps skips it the same way)
            hidden = what in ("cell", "dbl", "col", "row") and (c.Width == 0 or c.Height == 0)
            # (a whole row's far edge is off the window; a hidden line has no place, a click there drags its border)
            self.places[tok] = (x, y) if 0 < x < 1500 and 0 < y < 800 and not hidden else None

    def token(self, tok):
        if tok == "W":  # a person's pause: Excel has finished by the time it reads the next key
            return
        if tok.startswith("M:"):
            self.mouse(tok)
            return
        if tok.startswith("'"):
            for ch in tok[1:].replace("_", " "):
                if ch in CHARS:
                    sh, vk = CHARS[ch]
                elif not ch.isascii() or not ch.isalnum():
                    raise ValueError(f"no key is known for {ch!r} (CHARS)")
                else:
                    # (a capital with Shift: posted without it, Trade arrived as trade and every measured difference in
                    # case was the probe's, key_diff seed 17301)
                    sh, vk = int(ch.isupper()), ord(ch.upper())
                self.chord(vk, 0, sh)
            return
        c = s = a = 0
        while len(tok) > 2 and tok[1] == "-" and tok[0] in "csa":
            c, s, a = c or tok[0] == "c", s or tok[0] == "s", a or tok[0] == "a"
            tok = tok[2:]
        self.chord(VK[tok] if tok in VK else ord(tok), c, s, a, tok in EXT)


def plain_format(code):
    return "General" if code.startswith("G/") else code


def record(ws, app, side, formats=False):
    """What both sides are compared by after an operation."""
    out = {}
    try:
        out["sel"] = app.Selection.Address(False, False)
        out["act"] = app.ActiveCell.Address(False, False)
    except Exception as e:  # noqa: BLE001
        out["sel"] = "?" + str(e)[:60]
    rng = ws.Range("A1:J16")
    # read whole, else cell by cell: comtypes failed on one value of the array (typecode 0x900, then E_INVALIDARG) after
    # a column delete left =#REF!*2 arrays (key_diff seed 7902)
    def each(prop, bad):
        def one(i, j):
            try:
                return getattr(ws.Cells(i + 1, j + 1), prop)
            except Exception:  # noqa: BLE001
                return bad
        return [[one(i, j) for j in range(10)] for i in range(16)]
    fprop = "Formula2" if side == "excel" else "Formula"
    try:
        f = getattr(rng, fprop)
    except Exception:  # noqa: BLE001
        f = each(fprop, "")
    def value(vx):
        if isinstance(vx, bool):
            return str(vx).upper()
        if isinstance(vx, (int, float)):
            return float(vx)
        if vx is None:
            return None
        vx = str(vx)
        return "#error" if vx.startswith(("VARIANT", "#")) else vx  # comtypes reads an error in an array as a VARIANT

    def table(v):
        cells = {}
        for i in range(16):
            for j in range(10):
                fx, vx = f[i][j], v[i][j]
                if fx in (None, "") and vx in (None, ""):
                    continue
                vx = value(vx)
                fx = "" if fx is None else fx
                if isinstance(fx, (int, float)) and not isinstance(fx, bool):
                    fx = repr(float(fx)).removesuffix(".0")
                cells[chr(65 + j) + str(i + 1)] = [str(fx), vx]
        return cells
    # an error value read through the whole range can come back as a value comtypes can't convert (#NAME? in an array
    # entered with Ctrl+Shift+Enter: an unknown typecode, or an access violation; key_diff seed 14301): read cell by cell
    try:
        out["cells"] = table(rng.Value2)
    except Exception:  # noqa: BLE001
        out["cells"] = table(each("Value2", "#error"))
    hid = []
    for i in range(1, 11):
        if ws.Rows(i).Hidden:
            hid.append(f"r{i}")
    for j in range(1, 9):
        if ws.Columns(j).Hidden:
            hid.append(f"c{j}")
    try:  # the AutoFilter's range, and whether it filters
        hid.append("af " + ws.AutoFilter.Range.Address(False, False) + (" filtering" if ws.FilterMode else "") if ws.AutoFilterMode else "no af")
    except Exception:  # noqa: BLE001
        hid.append("af ?")
    out["hidden"] = hid
    if formats:  # the number formats and fonts, a call a cell: at a case's end only
        fm = {}
        for i in range(1, 9):
            for j in range(1, 8):
                c = ws.Cells(i, j)
                f = c.Font
                got = [c.NumberFormat if side == "ycgrid" else plain_format(c.NumberFormat), bool(f.Bold), bool(f.Italic), f.Underline not in (None, -4142), bool(f.Strikethrough)]
                if got != ["General", False, False, False, False]:
                    fm[chr(64 + j) + str(i)] = got
        out["formats"] = fm
    return out


def run_excel(cases, out, comtypes_dir):
    global MISSING
    if comtypes_dir:
        sys.path.insert(0, comtypes_dir)
    import comtypes.client
    from comtypes.automation import VARIANT
    MISSING = VARIANT.missing
    results = {}
    while cases:  # a case that leaves Excel in a dialog ends that Excel; the rest go on in a new one
        cases = excel_session(cases, out, results)


def excel_session(cases, out, results):
    import comtypes.client
    xl = comtypes.client.CreateObject("Excel.Application", dynamic=True)
    pid = ctypes.c_ulong()
    ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(xl.Hwnd), ctypes.byref(pid))
    # (the animation of inserted cells crashed a hidden Excel while the screen was off; every one of these is put back)
    kept = {n: getattr(xl, n) for n in ("DisplayFormulaAutoComplete", "DisplayFunctionToolTips", "DisplayInsertOptions", "DisplayPasteOptions", "EnableAnimations")}
    try:
        xl.DisplayAlerts = False
        for n in kept:
            setattr(xl, n, False)
        wb = xl.Workbooks.Add()
        k = Keys(xl, xl.Hwnd)
        for i, c in enumerate(cases):
            rec = []
            stuck = False
            watchdog = threading.Timer(60, lambda: os.system(f"taskkill /F /PID {pid.value} >nul 2>&1"))  # a modal loop answers nothing
            watchdog.start()
            try:
                old = wb.ActiveSheet
                ws = wb.Worksheets.Add()
                old.Delete()
                k.chord(0x24, 1, 0, 0, True)  # Ctrl+Home: the first chord on a new sheet arrives without its modifiers
                k.chord(0x1B)
                {**SHEETS, **MORE_SHEETS}[c["sheet"]](ws)
                ws.Range(c["start"]).Select()
                for n_op, op in enumerate(c["ops"]):
                    k.prepare(OPS[op].split())
                    for tok in OPS[op].split():
                        k.token(tok)
                    time.sleep(0.03)
                    note = {}
                    if not k.ready(30):  # still editing (a refused entry): Escape, as a person would
                        k.chord(0x1B)
                        k.chord(0x1B)
                        note = {"note": "escaped"}
                    rec.append(note | record(ws, xl, "excel", n_op + 1 == len(c["ops"])))
            except Exception as e:  # noqa: BLE001
                rec.append({"error": str(e)[:200]})
                stuck = True
            watchdog.cancel()
            results[str(c["n"])] = {**c, "rec": rec}
            print(c["n"], c["sheet"], len(rec), "stuck" if stuck else "", flush=True)
            with open(out, "w", encoding="utf-8") as fh:
                json.dump(results, fh)
            if stuck:
                return cases[i + 1:]
        return []
    finally:
        if not results or "error" not in list(results.values())[-1]["rec"][-1]:
            try:
                for n, v in kept.items():
                    setattr(xl, n, v)
                xl.Quit()
            except Exception:  # noqa: BLE001
                pass
        os.system(f"taskkill /F /PID {pid.value} >nul 2>&1")


# --- YCGrid ---

def run_ycgrid(cases, out, exe):
    import yc
    p = yc.launch(hidden=True, exe=exe, lang="en", size=(1400, 900))
    yc.connect(target=p.pid)
    results = {}
    try:
        for c in cases:
            rec = replay(c)
            results[str(c["n"])] = {**c, "rec": rec}
            print(c["n"], c["sheet"], len(rec), rec[-1].get("error", ""), flush=True)
            with open(out, "w", encoding="utf-8") as fh:
                json.dump(results, fh)
    finally:
        p.kill()


def click_steps(tok, ui):
    """A click token as ui.input steps (pixels of the window, its sheet scrolled to A1)."""
    what, where, mods = (tok.split(":") + ["", ""])[1:4]
    if what in ("cell", "dbl"):
        # (read again a few frames later when the first read scrolled: from the bottom of the sheet the row headers narrow
        # from 7 digits after it, and a click on A1 hit nothing there, seed 8401 case 75)
        first = ui.cell_rect(where)
        ui._rq("ui.input", script="w:3")
        x0, y0, x1, y1 = ui.cell_rect(where)
        if (x0, y0, x1, y1) != tuple(first):
            ui._rq("ui.input", script="w:3")
            x0, y0, x1, y1 = ui.cell_rect(where)
        x, y = (x0 + x1) / 2, (y0 + y1) / 2
    elif what == "col":
        # (made only where Excel's side makes it: with row 1 hidden too, seed 7937 clicked column F here and not there)
        x0, y0, x1, y1 = ui.cell_rect(where + "1")
        x, y = (x0 + x1) / 2, y0 - 8
    elif what == "row":
        x0, y0, x1, y1 = ui.cell_rect("A" + where)
        x, y = x0 - 8, (y0 + y1) / 2
    elif what == "corner":
        # A1 is scrolled into view by the first call, and the row headers narrow from 7 digits a frame later: read its
        # place again after that (taken at once from the bottom of the sheet, the click hit column A's header, seed 7929)
        ui.cell_rect("A1")
        ui._rq("ui.input", script="w:3")
        x0, y0, _, _ = ui.cell_rect("A1")
        x, y = x0 - 8, y0 - 8
    else:
        from yc import excel
        x0, y0, x1, y1 = ui.cell_rect(excel.Selection.Address(False, False).split(",")[0])
        x, y = {"down": ((x0 + x1) / 2, y1 - 1), "up": ((x0 + x1) / 2, y0), "left": (x0, (y0 + y1) / 2), "right": (x1 - 1, (y0 + y1) / 2)}.get(where, (x1 - 1, y1 - 1))
    if what in ("cell", "dbl", "col", "row") and (x1 - x0 < 2 or y1 - y0 < 2):
        return ["w:1"]  # hidden
    if what in ("dblfill", "dbledge") and not (0 < x < 1350 and 0 < y < 800):
        return ["w:1"]
    at = f"{int(x)},{int(y)}"
    hold = [f"H:{m}" for m in (["ctrl"] if "c" in mods else []) + (["shift"] if "s" in mods else [])]
    return [f"m:{at}", "w:3", *hold, ("D:" if what.startswith("dbl") else "c:") + at, "w:2", *(["h:"] if hold else []), "w:2"]


def replay(c, last_only=False):
    """One case in the YCGrid connected to: the record after each operation, or after the last alone."""
    import yc
    from yc import excel, ui
    conn = yc._conn.current()
    excel.Application.DisplayAlerts = False
    rec = []
    try:
        old = excel.ActiveWorkbook.ActiveSheet
        ws = excel.ActiveWorkbook.Worksheets.Add()
        old.Delete()
        {**SHEETS, **MORE_SHEETS}[c["sheet"]](ws)
        ws.Range(c["start"]).Select()
        made, avail, redo = ui.state()["undo"]["made"], 0, 0  # the case's own steps, and those it undid
        for n_op, op in enumerate(c["ops"]):
            steps = []
            toks = OPS[op].split()
            edited = excel.ActiveCell.MergeArea.Address() if any(t.startswith("M:") for t in toks) else ""
            for i_tok, tok in enumerate(toks):
                if tok.startswith("M:"):
                    steps += ["w:1"] if own_cell_click(toks, i_tok, excel.ActiveSheet, edited) else click_steps(tok, ui)
                elif tok == "W":
                    steps.append(PAUSE)
                elif tok.startswith("'"):
                    steps += ["t:" + ch for ch in tok[1:].replace("_", " ")]
                else:
                    pre = ""
                    while len(tok) > 2 and tok[1] == "-" and tok[0] in "csa":
                        pre, tok = pre + tok[:2], tok[2:]
                    steps.append("k:" + pre + {"Quote": "Apostrophe"}.get(tok, tok))
            keep = []
            for st_ in steps:  # Excel's COM writes end its undo list, YCGrid's are steps: undo only the case's own
                if st_ == "k:c-Z":
                    if avail < 1:
                        continue
                    avail, redo = avail - 1, redo + 1
                elif st_ == "k:c-Y":
                    if redo < 1:
                        continue
                    avail, redo = avail + 1, redo - 1
                keep.append(st_)
            steps = keep or ["w:1"]
            if any(x.startswith("m:") for x in steps) and excel.ActiveWindow.ScrollRow + excel.ActiveWindow.ScrollColumn != 2:
                excel.ActiveWindow.ScrollRow = excel.ActiveWindow.ScrollColumn = 1
                steps = [x for i_tok, tok in enumerate(toks) for x in ((["w:1"] if own_cell_click(toks, i_tok, excel.ActiveSheet, edited) else click_steps(tok, ui)) if tok.startswith("M:") else
                         [PAUSE] if tok == "W" else ["t:" + ch for ch in tok[1:].replace("_", " ")] if tok.startswith("'") else ["k:" + tok])]
            conn.request("ui.input", {"script": "m:2,2|" + "|w:1|".join(steps) + "|w:3", "timeout_ms": 15000}, timeout=30)
            st = ui.state()
            if st["undo"]["made"] > made:
                avail, redo, made = avail + st["undo"]["made"] - made, 0, st["undo"]["made"]
            note = {}
            if st.get("dialog") or st.get("dialog_text"):
                note = {"note": "dialog " + str(st.get("dialog_text") or st.get("dialog"))[:120]}
                # a question takes its default answer, as Excel's do with DisplayAlerts off (=B2+ Enter takes the offered
                # =B2 there, seed 7929); a dialog is cancelled
                if st.get("dialog_text"):
                    conn.request("ui.input", {"script": "k:Enter|w:3", "timeout_ms": 8000}, timeout=20)
                    st = ui.state()
                    # the answer made the entry's step: a Ctrl+Z after it is the case's own (counted before the answer,
                    # the Ctrl+Z after -1) Enter was left out and the entry stayed; key_diff seed 18101)
                    if st["undo"]["made"] > made:
                        avail, redo, made = avail + st["undo"]["made"] - made, 0, st["undo"]["made"]
                if st.get("dialog") or st.get("dialog_text"):
                    conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3", "timeout_ms": 8000}, timeout=20)
                elif st.get("edit"):
                    conn.request("ui.input", {"script": "k:Escape|w:2|k:Escape|w:2", "timeout_ms": 8000}, timeout=20)
            elif st.get("edit"):  # a refused entry stays in the editor: Escape, as on the Excel side
                note = {"note": "escaped"}
                conn.request("ui.input", {"script": "k:Escape|w:2|k:Escape|w:2", "timeout_ms": 8000}, timeout=20)
            if not last_only or n_op + 1 == len(c["ops"]):
                rec.append(note | record(ws, excel, "ycgrid", n_op + 1 == len(c["ops"])))
    except Exception as e:  # noqa: BLE001
        rec.append({"error": str(e)[:200]})
    return rec


def plain(x):
    """A Chinese Excel's default names of tables and columns as the English ones."""
    if not isinstance(x, str):
        return x
    x = re.sub("\u8868\u683c\\d*", "Table1", x)
    return re.sub("\u6b04(\\d+)", r"Column\1", x)


def close(a, b):
    a, b = plain(a), plain(b)
    if isinstance(a, float) and isinstance(b, float):
        return a == b or abs(a - b) <= 1e-12 * max(abs(a), abs(b))
    return a == b


def differences(x, y):
    """What differs between two records (x Excel's), as texts."""
    if "error" in y:
        return [f"error excel={x.get('error')} yc={y.get('error')}"]
    if "error" in x:
        return ["Excel shows a dialog or a message"]
    why = []
    if x["sel"] != y["sel"] or x["act"] != y["act"]:
        why.append(f"selection excel={x['sel']} ({x['act']}) yc={y['sel']} ({y['act']})")
    hx, hy = x["hidden"], y["hidden"]
    if not any("af" in h for h in hx):  # measured before the AutoFilter was recorded
        hy = [h for h in hy if "af" not in h]
    if hx != hy:
        why.append(f"hidden excel={hx} yc={hy}")
    if x.get("formats") is not None and x["formats"] != y.get("formats"):
        fx, fy = x["formats"], y.get("formats") or {}
        fd = [f"{k}: excel={fx.get(k)} yc={fy.get(k)}" for k in sorted(set(fx) | set(fy)) if fx.get(k) != fy.get(k)]
        why.append("formats " + "; ".join(fd[:4]))
    d = []
    for k in sorted(set(x["cells"]) | set(y["cells"])):
        p, q = x["cells"].get(k), y["cells"].get(k)
        if p is None or q is None or plain(p[0]) != plain(q[0]) or not close(p[1], q[1]):
            d.append(f"{k}: excel={p} yc={q}")
    if d:
        why.append("cells " + "; ".join(d[:4]) + (f" (+{len(d) - 4})" if len(d) > 4 else ""))
    return why


def compare(fa, fb):
    with open(fa, encoding="utf-8") as fh:
        a = json.load(fh)
    with open(fb, encoding="utf-8") as fh:
        b = json.load(fh)
    n = 0
    for key, ca in a.items():
        cb = b.get(key)
        if cb is None or any(cb[q] != ca[q] for q in ("ops", "sheet", "start")):
            continue
        for i, (x, y) in enumerate(zip(ca["rec"], cb["rec"])):
            if str(y.get("note", "")).startswith("dialog") or ("error" in x and y.get("note")):
                break  # a dialog or a question: Excel's answered itself with DisplayAlerts off
            why = differences(x, y)
            if why:
                n += 1
                print(f"#{key} {ca['sheet']} {ca['start']} ops {ca['ops'][:i]} -> [{ca['ops'][i]}] before={cb['rec'][i - 1]['sel'] if i else ca['start']} "
                      f"{x.get('note', '')}/{y.get('note', '')}\n    " + "\n    ".join(why))
                break
    print("cases that differ:", n, "of", len(a))


def fixture(out, files):
    """The measured cases for tests.test_excel_keys: each one's last record, without those that ended in a dialog or a
    refusal. `known` marks the ones YCGrid doesn't match yet (written by the test run with YC_KEYS_MARK=1). The cases already
    in `out` stay: the new ones are added after them (a run that wrote only its own threw 4,009 measured cases away)."""
    cases, seen = [], set()
    if os.path.exists(out):
        with open(out, encoding="utf-8") as fh:
            cases = json.load(fh)
        seen = {(c["sheet"], c["start"], tuple(c["ops"])) for c in cases}
    for f in files:
        with open(f, encoding="utf-8") as fh:
            data = json.load(fh)
        for c in data.values():
            if any("error" in r or r.get("note") for r in c["rec"]) or any(op not in OPS for op in c["ops"]):
                continue
            key = (c["sheet"], c["start"], tuple(c["ops"]))
            if key in seen:
                continue
            seen.add(key)
            r = c["rec"][-1]
            cells = {k: [plain(v[0]), plain(v[1])] for k, v in r["cells"].items()}
            one = {"sheet": c["sheet"], "start": c["start"], "ops": c["ops"], "sel": r["sel"], "act": r["act"], "hidden": r["hidden"], "cells": cells}
            if r.get("formats") is not None:
                one["formats"] = r["formats"]
            cases.append(one)
    save_cases(out, cases)
    print(len(cases), "cases")


def save_cases(out, cases):
    with open(out, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("[\n" + ",\n".join(json.dumps(c, ensure_ascii=True, separators=(",", ":")) for c in cases) + "\n]\n")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("side", choices=("excel", "ycgrid", "compare", "fixture"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--seed", default="1")
    ap.add_argument("--cases", type=int, default=20)
    ap.add_argument("--ops", type=int, default=8)
    ap.add_argument("--first", type=int, default=0)
    ap.add_argument("--only", default="")
    ap.add_argument("--clicks", action="store_true", help="half of the random operations are clicks")
    ap.add_argument("--keys", default="", help="operations by name, separated by commas, instead of random ones")
    ap.add_argument("--sheets", default="", help="with --keys: the sheets to run them on (all)")
    ap.add_argument("--starts", default="B3", help="with --keys: the cells to start from, separated by |")
    ap.add_argument("--comtypes", default="")
    ap.add_argument("--exe", default=os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    args = ap.parse_args()
    if args.side == "compare":
        compare(args.files[0], args.files[1])
        return
    if args.side == "fixture":
        fixture(args.files[0], args.files[1:])
        return
    if args.keys:
        cases = []
        for sh in (args.sheets.split(",") if args.sheets else SHEETS):
            for st in args.starts.split("|"):
                for seq in args.keys.split("|"):
                    cases.append({"n": len(cases), "sheet": sh, "start": st, "ops": seq.split(",")})
    else:
        cases = [case_for(args.seed, n, args.ops, args.clicks) for n in range(args.first, args.first + args.cases)]
    if args.only:
        keep = set(args.only.split(","))
        cases = [c for c in cases if str(c["n"]) in keep]
    if args.side == "excel":
        run_excel(cases, args.files[0], args.comtypes)
    else:
        run_ycgrid(cases, args.files[0], args.exe)


if __name__ == "__main__":
    main()
