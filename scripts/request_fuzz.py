# SPDX-License-Identifier: Apache-2.0
r"""Requests no client of YCGrid's own would send, to a hidden YCGrid: every request the bridge takes (read from its
source) with parameters missing, of the wrong type, out of range or nearly right. An older `yc` beside a newer YCGrid, a
script talking the protocol itself or a mistake in a client may send any of them: the answer is a result or an error,
never a crash, a hang or gigabytes of memory.

    <YCGrid>\runtime\python\python.exe -E -s scripts\request_fuzz.py [--exe path] [--seed S] [--rounds N] [--only REGEX]

A round sends one request of each kind over a sheet with a little of everything on it (a table, a chart, a rule, a
report, a shape). A failure prints the requests before the crash; --seed S --rounds 1 --only REGEX sends them again.
Left out: requests that end, save or open something, or reach outside YCGrid (printers, web, other programs).
Exit code 1 when a request crashed YCGrid, took over 10 s or failed a check of ImGui's.
"""
import argparse
import os
import random
import re
import sys
import tempfile
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
LEFT_OUT = re.compile(r"^(debug\.|wb\.(save|close|new|new_window|open|open_window|password)$|env\.|print\.|host\.|autorecover\.|image\.|macro\.|console\.|"
                      r"notebook\.export|cellstyle\.export|cellstyle\.merge|errors\.folder|replay\.(record|play|compare|live)|app\.(file_dialog|trust|automation)|ui\.(lock|msgbox|inputbox|"
                      r"answer_file|screenshot|dialog_open|dialog_show|command$|input|activate)|link\.get|links\.|hello$|sync$|layout\.(print|capture|backstage)|job\.|python\.|event\.|"
                      r"ribbon\.activate|safety\.(kill|log)|spell\.|notebook\.|data\.channel|view\.float_sheet|window\.float|topic\.|udf\.|stream\.|log$|perf\.set|scenario\.merge)")


def requests_of(folder):
    """method -> the names of the parameters its code reads, from YCGrid's source."""
    out = {}
    for name in sorted(os.listdir(folder)):
        if not name.endswith(".cpp"):
            continue
        with open(os.path.join(folder, name), encoding="utf-8") as fh:
            text = fh.read()
        at = [(m.start(), re.findall(r'\bm(?:ethod)? == "([a-z_0-9]+\.[a-z_0-9.]+)"', m.group(0))) for m in re.finditer(r'^[^\n]*\bm(?:ethod)? == "[a-z_0-9]+\.[^\n]*', text, re.M)]
        for i, (start, names) in enumerate(at):
            body = text[start:at[i + 1][0] if i + 1 < len(at) else start + 4000][:12000]
            params = {x or y for x, y in re.findall(r'\b(?:p|params)\.(?:Get\w*|Has)\("(\w+)"|\bNeed\((?:p|params), "(\w+)"', body)}
            for n in names:
                out.setdefault(n, set()).update(params)
    return out


def odd(r, name, ids):
    """A value for a parameter: right often enough to get past the first check, wrong the rest of the time."""
    rect = lambda: r.choice([[0, 0, 5, 3], [1, 1, 1, 1], [0, 0, 0xFFFFFFFF, 0], [2, 0, 2, 16383], [5, 3, 0, 0], [0, 0, 1048575, 16383],  # noqa: E731
                             [-1, -5, 3, 2], [1 << 40, 0, 1 << 41, 5], [0.5, "a", None, True], [1, 2], [], [1048575, 16383, 1048575, 16383]])
    any_value = lambda: r.choice([None, True, False, 0, 1, -1, 2, 7, 1 << 31, -(1 << 31), 1 << 62, 0.5, -1.5, 1e300, float("nan"), float("inf"), "", "a", "A1",  # noqa: E731
                                  "=A1+1", "%s%n", "x" * 5000, "\u4e2d\u6587", "\x00\x01", [], [1], [[1, 2], [3]], [None, "a"], {}, {"a": 1}, {"type": "x"}, b"\xff\xfe"])
    if r.random() < 0.35:
        return any_value()
    if name in ("sheet", "sheet_id", "to_sheet"):
        return r.choice([ids[0], ids[0], ids[-1], 999, -1])
    if name in ("rect", "src", "dest", "range", "orig", "source", "area", "target"):
        return rect()
    if name in ("rects", "areas", "runs", "ranges"):
        return [rect() for _ in range(r.randint(0, 3))]
    if name in ("row", "col", "r", "c", "r0", "c0", "r1", "c1", "index", "count", "n", "field", "level", "size", "width", "height", "x", "y", "w", "h", "id", "chart", "item", "at", "pos"):
        return r.choice([0, 1, 1, 2, 3, -1, 1 << 20, 1 << 33, 1e18, 0.5])
    if name in ("name", "title", "text", "formula", "value", "key", "address", "fmt", "code"):
        return r.choice(["Table1", "Sheet1", "x", "=SUM(A1:A3)", "0.00", "v", "", 5])
    return any_value()


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--rounds", type=int, default=20)
    ap.add_argument("--only", default="")
    ap.add_argument("--verbose", action="store_true")
    a = ap.parse_args()
    a.exe = os.path.abspath(a.exe)
    os.environ["YCGRID_SETTINGS"] = os.path.join(tempfile.mkdtemp(prefix="yc_request_fuzz_"), "settings.json")
    sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
    import yc

    methods = requests_of(os.path.join(ROOT, "apps", "ycgrid"))
    names = sorted(m for m in methods if not LEFT_OUT.search(m) and re.search(a.only or ".", m))
    failures, sent, answered = [], 0, 0
    proc = None

    def start():
        p = yc.launch(hidden=True, exe=a.exe, lang="en")
        yc.connect(target=p.pid)
        return p

    def fill():
        from yc import excel

        ws = excel.Worksheets.Add()
        ws.Range("A1:C6").Value = [["v", "w", "x"]] + [[i, i * 2.5, "ab"[i % 2]] for i in range(5)]
        ws.Range("D2:D6").Formula = "=A2*2"
        ws.Range("F2").Formula2 = "=SEQUENCE(3)"
        ws.ListObjects.Add(1, ws.Range("A1:D6"), None, 1)
        ws.Range("A2:A6").FormatConditions.Add(1, 5, "2")
        ws.Shapes.AddShape(1, 200, 20, 60, 40)
        ws.Shapes.AddChart2(201, 51, 300, 20, 200, 120, True)
        ws.Range("H1").AddComment("note")
        return ws

    try:
        for n in range(a.seed, a.seed + a.rounds):
            r = random.Random(n)
            order = names[:]
            r.shuffle(order)
            last = []
            if proc is None:
                proc = start()
            ws = fill()
            ids = [ws._id, 1]
            for m in order:
                params = {k: odd(r, k, ids) for k in sorted(methods[m]) if r.random() < 0.8}
                last = (last + [(m, params)])[-6:]
                if a.verbose:
                    print(n, m, str(params)[:300], flush=True)
                t = time.monotonic()
                error = ""
                try:
                    sent += 1
                    yc.connect(target=proc.pid).request(m, params, timeout=20)
                    answered += 1
                except Exception as e:  # noqa: BLE001 - an error is an answer
                    error = f"{type(e).__name__} {e}"
                took = time.monotonic() - t
                dead = proc.poll() is not None or "Connection" in error[:24]
                if dead or took > 10:
                    failures.append(m)
                    print(f"seed {n}: {'YCGrid is gone' if dead else f'{took:.1f} s'} at {m} {str(params)[:600]}\n  {error[:200]}")
                    for q in last[:-1]:
                        print("   before it:", str(q)[:300])
                    proc.kill()
                    proc = start()
                    ws = fill()
                    ids = [ws._id, 1]
            from yc import ui

            st = ui.state()
            if st.get("imgui_asserts"):
                failures.append("imgui")
                print(f"seed {n}: ImGui: {st.get('imgui_assert_last')} at {st.get('imgui_assert_stack')} (dump_stack.py --offsets)")
            proc.kill()
            proc = None
    finally:
        if proc is not None:
            proc.kill()
    print(f"request_fuzz: {sent} requests of {len(names)} kinds, {answered} done, {len(failures)} problems" + (": " + ", ".join(sorted(set(failures))) if failures else ""))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
