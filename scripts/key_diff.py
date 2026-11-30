# SPDX-License-Identifier: Apache-2.0
r"""Random sequences of the keys a person presses, in a hidden Excel of the script's own and in a hidden YCGrid, compared.

    <YCGrid>\runtime\python\python.exe -E -s scripts\key_diff.py excel  OUT.json --comtypes DIR [--seed S] [--cases N] [--ops K]
    <YCGrid>\runtime\python\python.exe -E -s scripts\key_diff.py ycgrid OUT.json [--seed S] [--cases N] [--ops K]
    <YCGrid>\runtime\python\python.exe -E -s scripts\key_diff.py compare EXCEL.json YCGRID.json

Each case is a sheet set up in a state (SHEETS) and a sequence of operations (OPS: a key, an entry typed and ended with
Enter, Tab or Ctrl+Enter, a formula made by pointing with the arrows). After every operation both sides record the
formulas and values of A1:J16, the selection, the active cell, which rows and columns are hidden and the bold cells, so
`compare` names the first operation that differs. Excel gets its keys posted to its sheet window (EXCEL7) with the
modifiers in the shared keyboard state, as AGENTS.md describes; no operation copies, cuts or pastes, since Windows'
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
    ws.ListObjects.Add(1, ws.Range("A1:D6"), MISSING, 1)


def sheet_arrays(ws):
    put(ws, [[1, 2], [3, 4], [5, 6], [7, 8]])
    ws.Range("D1:D4").FormulaArray = "=A1:A4*2"
    ws.Range("F1").Formula2 = "=SEQUENCE(3)"


def sheet_empty(ws):
    pass


SHEETS = {"list": sheet_list, "gaps": sheet_gaps, "holes": sheet_holes, "merged": sheet_merged, "hidden": sheet_hidden, "filter": sheet_filter,
          "table": sheet_table, "arrays": sheet_arrays, "empty": sheet_empty}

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
    "type 7 Esc": "'7 Escape", "type a": "'a Enter", "type 12.5%": "'12.5% Enter", "type -3": "'-3 Enter",
    "point up": "'= Up '+ Left Enter", "point sum": "'=sum( Up s-Up Enter", "point c-Up": "'=sum( Up c-s-Up ') Enter",
    "point F4": "'= Left F4 Enter", "type =1+2": "'=1+2 Enter", "type =a1 c-Enter": "'=a1*2 c-Enter",
    "F2 append": "F2 '5 Enter", "F2 Home": "F2 Home '1 Enter", "F2 bs": "F2 Backspace Enter", "F2 Esc": "F2 '9 Escape",
    "F2 F2 point": "F2 '+ F2 Left F2 Enter", "F2 c-Enter": "F2 c-Enter", "F2 Tab": "F2 Tab", "F2 s-Home del": "F2 s-Home Delete '4 Enter",
    "Delete": "Delete", "Backspace type": "Backspace '8 Enter", "Backspace Enter": "Backspace Enter", "Backspace Esc": "Backspace Escape",
    "c-D": "c-D", "c-R": "c-R", "c-Quote": "c-Quote Enter", "c-s-Quote": "c-s-Quote Enter", "AutoSum": "a-Equal Enter",
    "c-B": "c-B", "c-9": "c-9 Down", "c-s-9": "c-s-9", "c-0": "c-0 Right", "c-Z": "c-Z", "F4": "F4",
    "row del": "s-Space c-Minus", "row ins": "s-Space c-s-Equal", "col del": "c-Space c-Minus", "col ins": "c-Space c-s-Equal",
    "c-s-L": "c-s-L", "arr": "'=a1:a2*2 c-s-Enter", "spill": "'=a1:a2 Enter", "a-Enter": "'a a-Enter 'b Enter",
    "c-Z c-Z": "c-Z c-Z", "c-Z c-Y": "c-Z c-Y", "c-s-7": "c-s-7", "c-s-Minus": "c-s-Minus", "c-5": "c-5",
    }
OPS = {**MOVES, **EDITS}
LAST_CELL = {"c-End", "c-s-End", "End Home"}
SHRINKS = {"row del", "col del", "Delete", "Backspace Enter", "c-Z", "c-Z c-Y", "c-Z c-Z"}
REPEATABLE = {"Delete", "c-B", "c-5", "c-D", "c-R", "row del", "row ins", "col del", "col ins", "c-9", "c-0", "c-s-7"}

VK = {"Enter": 0x0D, "Tab": 0x09, "Escape": 0x1B, "Backspace": 0x08, "Delete": 0x2E, "Space": 0x20, "Left": 0x25, "Up": 0x26,
      "Right": 0x27, "Down": 0x28, "Home": 0x24, "End": 0x23, "F2": 0x71, "F4": 0x73, "F8": 0x77, "Period": 0xBE, "Quote": 0xDE,
      "Semicolon": 0xBA, "Equal": 0xBB, "Minus": 0xBD}
CHARS = {"=": (0, 0xBB), "+": (1, 0xBB), "-": (0, 0xBD), "*": (1, 0x38), "(": (1, 0x39), ")": (1, 0x30), ".": (0, 0xBE), ",": (0, 0xBC),
         ":": (1, 0xBA), "%": (1, 0x35), "/": (0, 0xBF), "'": (0, 0xDE), "$": (1, 0x34), "&": (1, 0x37), " ": (0, 0x20), '"': (1, 0xDE)}
MISSING = None
EXT = {"Left", "Up", "Right", "Down", "Home", "End", "Delete"}


def case_for(seed, n, k):
    rng = random.Random(f"{seed}:{n}")
    sheet = rng.choice(list(SHEETS))
    start = rng.choice(["A1", "B2", "B3", "C5", "D4", "E2", "F3", "A7", "B2:C4", "D2:D6", "A3:C3", "G9"])
    if sheet in ("filter", "hidden"):  # a key right after a hidden cell was selected through COM is lost in Excel
        start = rng.choice(["A1", "B3", "D3", "E5", "F3", "A7", "A5:B6", "D5:D6"])
    ops = []
    for _ in range(k):
        op = rng.choice(list(MOVES) if rng.random() < 0.45 else list(EDITS))
        while op == "c-Z c-Y" and not (ops and ops[-1].startswith(("type 7", "type a", "point", "Delete", "c-B", "c-5"))):
            op = rng.choice(list(EDITS))  # with nothing undone, Excel's Ctrl+Y repeats an earlier case's command
        while op == "F4" and not (ops and ops[-1] in REPEATABLE):  # F4 would repeat an earlier case's command
            op = rng.choice(list(EDITS))
        while op in LAST_CELL and any(o in SHRINKS for o in ops):  # Excel's last cell stays where it was until a save
            op = rng.choice(list(MOVES))
        ops.append(op)
    return {"n": n, "sheet": sheet, "start": start, "ops": ops}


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
        u.SetKeyboardState(st)
        down, up = (0x104, 0x105) if alt else (0x100, 0x101)
        bits = (0x20000000 if alt else 0) | (0x01000000 if ext else 0) | 1
        u.PostMessageW(ctypes.c_void_p(self.hwnd), down, ctypes.c_void_p(vk), ctypes.c_void_p(bits))
        self.ready()
        time.sleep(0.03)
        u.PostMessageW(ctypes.c_void_p(self.hwnd), up, ctypes.c_void_p(vk), ctypes.c_void_p(bits | 0xC0000000))
        self.ready()
        time.sleep(0.01)
        u.SetKeyboardState((ctypes.c_ubyte * 256)(*old))
        u.AttachThreadInput(self.me, self.tid, False)

    def token(self, tok):
        if tok.startswith("'"):
            for ch in tok[1:].replace("_", " "):
                if ch in CHARS:
                    sh, vk = CHARS[ch]
                else:
                    sh, vk = 0, ord(ch.upper())
                self.chord(vk, 0, sh)
            return
        c = s = a = 0
        while len(tok) > 2 and tok[1] == "-" and tok[0] in "csa":
            c, s, a = c or tok[0] == "c", s or tok[0] == "s", a or tok[0] == "a"
            tok = tok[2:]
        self.chord(VK[tok] if tok in VK else ord(tok), c, s, a, tok in EXT)


def record(ws, app, side):
    """What both sides are compared by after an operation."""
    out = {}
    try:
        out["sel"] = app.Selection.Address(False, False)
        out["act"] = app.ActiveCell.Address(False, False)
    except Exception as e:  # noqa: BLE001
        out["sel"] = "?" + str(e)[:60]
    rng = ws.Range("A1:J16")
    f = rng.Formula2 if side == "excel" else rng.Formula
    v = rng.Value2
    cells = {}
    for i in range(16):
        for j in range(10):
            fx, vx = f[i][j], v[i][j]
            if fx in (None, "") and vx in (None, ""):
                continue
            if isinstance(vx, bool):
                vx = str(vx).upper()
            elif isinstance(vx, (int, float)):
                vx = float(vx)
            elif vx is not None:
                vx = str(vx)
                if vx.startswith(("VARIANT", "#")):  # comtypes reads an error in an array as a VARIANT
                    vx = "#error"
            fx = "" if fx is None else fx
            if isinstance(fx, (int, float)) and not isinstance(fx, bool):
                fx = repr(float(fx)).removesuffix(".0")
            cells[chr(65 + j) + str(i + 1)] = [str(fx), vx]
    out["cells"] = cells
    hid = []
    for i in range(1, 11):
        if ws.Rows(i).Hidden:
            hid.append(f"r{i}")
    for j in range(1, 9):
        if ws.Columns(j).Hidden:
            hid.append(f"c{j}")
    out["hidden"] = hid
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
    fac, ftt = xl.DisplayFormulaAutoComplete, xl.DisplayFunctionToolTips
    try:
        xl.DisplayAlerts = False
        xl.DisplayFormulaAutoComplete = False
        xl.DisplayFunctionToolTips = False
        wb = xl.Workbooks.Add()
        k = Keys(xl, xl.Hwnd)
        for i, c in enumerate(cases):
            rec = []
            stuck = False
            try:
                old = wb.ActiveSheet
                ws = wb.Worksheets.Add()
                old.Delete()
                k.chord(0x24, 1, 0, 0, True)  # Ctrl+Home: the first chord on a new sheet arrives without its modifiers
                k.chord(0x1B)
                SHEETS[c["sheet"]](ws)
                ws.Range(c["start"]).Select()
                for op in c["ops"]:
                    for tok in OPS[op].split():
                        k.token(tok)
                    time.sleep(0.03)
                    note = {}
                    if not k.ready(30):  # still editing (a refused entry): Escape, as a person would
                        k.chord(0x1B)
                        k.chord(0x1B)
                        note = {"note": "escaped"}
                    rec.append(note | record(ws, xl, "excel"))
            except Exception as e:  # noqa: BLE001
                rec.append({"error": str(e)[:200]})
                stuck = True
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
                xl.DisplayFormulaAutoComplete, xl.DisplayFunctionToolTips = fac, ftt
                xl.Quit()
            except Exception:  # noqa: BLE001
                pass
        os.system(f"taskkill /F /PID {pid.value} >nul 2>&1")


# --- YCGrid ---

def run_ycgrid(cases, out, exe):
    import yc
    p = yc.launch(hidden=True, exe=exe, lang="en", size=(1400, 900))
    yc.connect(target=p.pid)
    conn = yc._conn.current()
    from yc import excel, ui
    results = {}
    names = {"Quote": "Apostrophe", "Minus": "Minus"}
    try:
        excel.Application.DisplayAlerts = False
        for c in cases:
            rec = []
            try:
                old = excel.ActiveWorkbook.ActiveSheet
                ws = excel.ActiveWorkbook.Worksheets.Add()
                old.Delete()
                SHEETS[c["sheet"]](ws)
                ws.Range(c["start"]).Select()
                made, avail, redo = ui.state()["undo"]["made"], 0, 0  # the case's own steps, and those it undid
                for op in c["ops"]:
                    steps = []
                    for tok in OPS[op].split():
                        if tok.startswith("'"):
                            steps += ["t:" + ch for ch in tok[1:].replace("_", " ")]
                        else:
                            pre = ""
                            while len(tok) > 2 and tok[1] == "-" and tok[0] in "csa":
                                pre, tok = pre + tok[:2], tok[2:]
                            steps.append("k:" + pre + names.get(tok, tok))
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
                    conn.request("ui.input", {"script": "m:2,2|" + "|w:1|".join(steps) + "|w:3", "timeout_ms": 15000}, timeout=30)
                    st = ui.state()
                    if st["undo"]["made"] > made:
                        avail, redo, made = avail + st["undo"]["made"] - made, 0, st["undo"]["made"]
                    note = {}
                    if st.get("dialog") or st.get("dialog_text"):
                        note = {"note": "dialog " + str(st.get("dialog_text") or st.get("dialog"))[:120]}
                        conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3", "timeout_ms": 8000}, timeout=20)
                    elif st.get("edit"):  # a refused entry stays in the editor: Escape, as on the Excel side
                        note = {"note": "escaped"}
                        conn.request("ui.input", {"script": "k:Escape|w:2|k:Escape|w:2", "timeout_ms": 8000}, timeout=20)
                    rec.append(note | record(ws, excel, "ycgrid"))
            except Exception as e:  # noqa: BLE001
                rec.append({"error": str(e)[:200]})
            results[str(c["n"])] = {**c, "rec": rec}
            print(c["n"], c["sheet"], len(rec), rec[-1].get("error", ""), flush=True)
            with open(out, "w", encoding="utf-8") as fh:
                json.dump(results, fh)
    finally:
        p.kill()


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


def compare(fa, fb, verbose):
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
            why = []
            if str(y.get("note", "")).startswith("dialog"):
                break  # a dialog or a question: Excel's answered itself with DisplayAlerts off
            if "error" in x and "error" not in y:
                if y.get("note"):
                    break  # a dialog on both sides
                why.append("Excel shows a dialog or a message")
            elif "error" in y:
                why.append(f"error excel={x.get('error')} yc={y.get('error')}")
            else:
                if x["sel"] != y["sel"] or x["act"] != y["act"]:
                    why.append(f"selection excel={x['sel']} ({x['act']}) yc={y['sel']} ({y['act']})")
                if x["hidden"] != y["hidden"]:
                    why.append(f"hidden excel={x['hidden']} yc={y['hidden']}")
                d = []
                for k in sorted(set(x["cells"]) | set(y["cells"])):
                    p, q = x["cells"].get(k), y["cells"].get(k)
                    if p is None or q is None or plain(p[0]) != plain(q[0]) or not close(p[1], q[1]):
                        d.append(f"{k}: excel={p} yc={q}")
                if d:
                    why.append("cells " + "; ".join(d[:4]) + (f" (+{len(d) - 4})" if len(d) > 4 else ""))
            if why:
                n += 1
                print(f"#{key} {ca['sheet']} {ca['start']} ops {ca['ops'][:i]} -> [{ca['ops'][i]}] before={cb['rec'][i - 1]['sel'] if i else ca['start']} "
                      f"{x.get('note', '')}/{y.get('note', '')}\n    " + "\n    ".join(why))
                break
    print("cases that differ:", n, "of", len(a))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("side", choices=("excel", "ycgrid", "compare"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--seed", default="1")
    ap.add_argument("--cases", type=int, default=20)
    ap.add_argument("--ops", type=int, default=8)
    ap.add_argument("--first", type=int, default=0)
    ap.add_argument("--only", default="")
    ap.add_argument("--keys", default="", help="operations by name, separated by commas, instead of random ones")
    ap.add_argument("--sheets", default="", help="with --keys: the sheets to run them on (all)")
    ap.add_argument("--starts", default="B3", help="with --keys: the cells to start from, separated by |")
    ap.add_argument("--comtypes", default="")
    ap.add_argument("--exe", default=os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    args = ap.parse_args()
    if args.side == "compare":
        compare(args.files[0], args.files[1], False)
        return
    if args.keys:
        cases = []
        for sh in (args.sheets.split(",") if args.sheets else SHEETS):
            for st in args.starts.split("|"):
                for seq in args.keys.split("|"):
                    cases.append({"n": len(cases), "sheet": sh, "start": st, "ops": seq.split(",")})
    else:
        cases = [case_for(args.seed, n, args.ops) for n in range(args.first, args.first + args.cases)]
    if args.only:
        keep = set(args.only.split(","))
        cases = [c for c in cases if str(c["n"]) in keep]
    if args.side == "excel":
        run_excel(cases, args.files[0], args.comtypes)
    else:
        run_ycgrid(cases, args.files[0], args.exe)


if __name__ == "__main__":
    main()
