# SPDX-License-Identifier: Apache-2.0
r"""UI smoke sweeps against a hidden YCGrid, the way a user would hit them (see docs/developing.md).

    <YCGrid>\runtime\python\python.exe -E -s scripts\ui_sweep.py [commands] [dialogs] [examples] [--exe path] [--out dir]

commands  run every UI command once on a sample OHLC sheet: the process must stay alive, the UI must answer, nothing
          unexpected may reach the Error Log (dialogs are closed with Escape afterwards), and the keyboard isn't left
          in a pane that takes no typing
dialogs   open every dialog, press Enter (the default button), reopen, press Escape: both must close it (or show its
          result page); a dialog that keeps the keyboard is a failure. Opened again, its box's text is selected, and
          what was ticked and cancelled with Escape isn't ticked
examples  open every example's workbook (examples/<name>/<name>.ycg) in a fresh instance, let its Workbook_Open
          build the screen and run, screenshot it (look at the pictures), and close it as a person does while it runs
Without arguments all three run. Exit code 1 when something failed. Screenshots go to --out (default: a temp folder).
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import tempfile
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
# commands that leave the session, print, or touch files / installs: not part of a sweep
SKIP = re.compile(r"(Quit|Exit|FileClose|CloseAll|FileOpen|SaveAs|^Save$|FileSave|FileNew|NewWindow|Print|Install|Uninstall|"
                  r"Register|Update|Shutdown|Restart|Reload|Delete.?Sheet|Registry|Kill|OperatorMode)", re.I)
# commands whose message on the sample sheet is the expected answer (as in Excel)
EXPECTED_MESSAGES = {"FlashFill", "EvaluateFormula", "DataTableDialog", "TextToColumns", "Spelling"}
# dialogs whose choices stay when they are cancelled, on purpose: Solver's model is the sheet's (Excel keeps it too),
# and the others choose what the dialog shows or how a picture looks, not what a command does to the cells
KEPT_CHOICES = {"Solver", "InsertHyperlink", "ForecastSheet", "ArrangeAll"}
# windows that have the keyboard when their command opens them, on purpose: the panes of the selected object (Excel's
# Selection and Format panes take it too), windows that close on Escape as a dialog does, what a command makes to be
# worked in next (a comment to write, a container), and ImGui's own demos. Every other pane opens beside the work and
# leaves the keyboard on the sheet (BeginSidePane); F6 and Shift+F6 are the commands that go to one
KEYBOARD_WINDOWS = ("yc_selpane", "yc_props", "yc_symbol", "yc_param", "yc_container_", "yc_chart", "yc_view", "yc_recovery",
                    "yc_comment_thread", "Dear ImGui", "ImPlot")
KEYBOARD_COMMANDS = {"NextPane", "PrevPane"}


def sample(excel):
    from yc import safety

    safety.set_operator_mode(True)  # a command may have switched to read-only mode
    # or activated a chart sheet, or put a PivotTable on a new sheet before this one (its cells take no values)
    sheets = list(excel.ActiveWorkbook.Worksheets)
    ws = next((s for s in sheets if s.Name == "Sheet1"), None) or next((s for s in sheets if not s.PivotTables.Count), sheets[-1])
    for f in (ws.Unprotect, excel.ActiveWorkbook.Unprotect):
        try:
            f()
        except Exception:  # noqa: BLE001 - not protected
            pass
    ws.Visible = True  # Hide Sheet may have hidden it, and a hidden sheet can't be activated (Excel)
    ws.Activate()
    # the shapes and charts commands insert pile up on the sheet and every frame draws them all: keep the newest few
    # (commands that format a shape still find one), or the sweep slows to seconds a command
    try:
        while ws.Shapes.Count > 8:
            ws.Shapes(1).Delete()
    except Exception:  # noqa: BLE001 - a shape that can't be deleted: leave the rest
        pass
    ws.Range("A1:E1").Value = [["Date", "Open", "High", "Low", "Close"]]
    ws.Range("A2:E41").Value = [[46000 + i, 100 + i, 103 + i, 98 + i, 101 + i] for i in range(40)]
    ws.Range("A2:A41").NumberFormat = "yyyy-mm-dd"


def launch(exe):
    import yc

    p = yc.launch(hidden=True, exe=exe, lang="en")
    return p, yc.connect(target=p.pid)


def sweep_commands(exe, failures):
    from yc import excel, ui

    p, conn = launch(exe)
    try:
        sample(excel)
        n = 0
        seen_asserts = 0
        shrunk = set()
        for c in ui.commands():
            cid = c["id"]
            if SKIP.search(cid):
                continue
            conn.request("ui.input", {"script": "g:B2:E41|w:2", "timeout_ms": 5000}, timeout=15)
            try:
                conn.request("ui.command", {"id": cid}, timeout=20)
                time.sleep(0.2)
                conn.request("ui.input", {"script": "w:12", "timeout_ms": 5000}, timeout=15)  # long enough to see a window shrink
                st = conn.request("ui.state", {}, timeout=10)
            except Exception as e:  # noqa: BLE001
                failures.append(f"command {cid}: {e}" + (" (YCGrid ended)" if p.poll() is not None else ""))
                if p.poll() is not None:
                    p, conn = launch(exe)
                    sample(excel)
                    seen_asserts = 0
                continue
            n += 1
            # a window that fits its contents and narrows by itself frame after frame (the Password dialog did)
            for name in st.get("shrinking_windows", []):
                if name not in shrunk:
                    shrunk.add(name)
                    failures.append(f"command {cid}: the window {name!r} shrinks by itself")
            # a dialog narrower than its contents: the right part is cut off (a fixed width too small)
            for name in st.get("clipped_windows", []):
                if name not in shrunk:
                    shrunk.add(name)
                    failures.append(f"command {cid}: the dialog {name!r} cuts off its contents on the right")
            # an ImGui rule broken while the command ran: a release build counts it, a debug build stops on it
            asserts = st.get("imgui_asserts", 0)
            if asserts > seen_asserts:
                failures.append(f"command {cid}: {asserts - seen_asserts} ImGui check(s) failed (a debug build stops here)")
                seen_asserts = asserts
            # a pane the command opened has the keyboard and nothing in it takes what is typed: the arrows and the keys
            # typed next go nowhere until a cell is clicked (the Watch Window and the Error Log did)
            kb = st.get("keyboard") or {}
            if not kb.get("sheet", True) and not (st.get("dialog") or st.get("text_box") or st["ribbon"].get("popup_open") or st["ribbon"].get("backstage")):
                if cid not in KEYBOARD_COMMANDS and not any(part in kb.get("window", "") for part in KEYBOARD_WINDOWS):
                    failures.append(f"command {cid}: the keyboard is left in {kb.get('window')!r}, which takes no typing")
            for e in ui.errors():
                if cid not in EXPECTED_MESSAGES and "answered automatically" not in e.get("text", "") and e.get("error"):
                    failures.append(f"command {cid}: {e.get('title')}: {e.get('text', '')[:160]}")
            ui.clear_errors()
            if st.get("dialog") or st["ribbon"].get("popup_open") or st["ribbon"].get("backstage"):
                conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3", "timeout_ms": 5000}, timeout=15)
        print(f"commands: {n} run")
    finally:
        p.terminate()


def sweep_dialogs(exe, failures):
    from yc import excel, ui

    p, conn = launch(exe)
    try:
        sample(excel)
        seen = {}
        windows = {}  # dialogs that don't block the sheet (Symbol, Find and Replace): a window with Cancel or Close
        for c in ui.commands():  # find the commands that open a dialog
            cid = c["id"]
            if SKIP.search(cid):
                continue
            conn.request("ui.input", {"script": "g:B2:E41|w:2", "timeout_ms": 5000}, timeout=15)
            before = {x["name"] for x in ui.windows()}
            try:
                conn.request("ui.command", {"id": cid}, timeout=20)
            except Exception as e:  # noqa: BLE001 - e.g. refused on a protected sheet: no dialog to check
                print(f"  {cid}: {e}")
                sample(excel)
                continue
            time.sleep(0.15)
            d = conn.request("ui.state", {}, timeout=10).get("dialog")
            if d:
                seen.setdefault(d, cid)
            for x in ui.windows():
                if x["name"] not in before and x["name"] not in windows and not x.get("docked"):
                    labels = {i.get("label", "").split("##")[0] for i in ui.items(x["label"])}
                    if labels & {"Cancel", "Close"}:
                        windows[x["name"]] = (cid, x["label"])
            conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3", "timeout_ms": 5000}, timeout=15)
            for x in ui.windows():  # what Escape left open: closed here so the next command starts clean
                if x["name"] in windows and x["name"] not in before:
                    conn.request("ui.input", {"script": "k:Escape|w:3", "timeout_ms": 5000}, timeout=15)
            sample(excel)
        for name, (cid, label) in sorted(windows.items()):  # Escape right after it opens closes it, as Excel's dialogs
            conn.request("ui.input", {"script": "g:B2:E41|w:2", "timeout_ms": 5000}, timeout=15)
            conn.request("ui.command", {"id": cid}, timeout=20)
            time.sleep(0.3)
            if name not in {x["name"] for x in ui.windows()}:
                continue
            conn.request("ui.input", {"script": "k:Escape|w:6", "timeout_ms": 5000}, timeout=15)
            time.sleep(0.3)
            if name in {x["name"] for x in ui.windows()}:
                failures.append(f"window {name} ({cid}): Escape doesn't close it")
                p_items = [i for i in ui.items(label) if i.get("label", "").split("##")[0] in ("Cancel", "Close")]
                if p_items:  # close it with its own button for the next checks
                    r = p_items[0]["rect"]
                    x, y = int((r[0] + r[2]) / 2), int((r[1] + r[3]) / 2)
                    conn.request("ui.input", {"script": f"m:{x},{y}|w:2|c:{x},{y}|w:4", "timeout_ms": 5000}, timeout=15)
            sample(excel)
        print(f"windows: {len(windows)} checked with Escape")
        seen_asserts = conn.request("ui.state", {}).get("imgui_asserts", 0)  # the first pass reports none: commands do
        for d, cid in sorted(seen.items()):
            for key in ("Escape", "Enter"):
                conn.request("ui.input", {"script": "g:B2:E41|w:2", "timeout_ms": 5000}, timeout=15)
                try:
                    conn.request("ui.command", {"id": cid}, timeout=20)
                except Exception:  # noqa: BLE001
                    break
                time.sleep(0.3)
                if conn.request("ui.state", {}).get("dialog") != d:
                    break
                conn.request("ui.input", {"script": f"k:{key}|w:6", "timeout_ms": 5000}, timeout=15)
                time.sleep(0.3)
                if key == "Escape" and conn.request("ui.state", {}).get("dialog") == d:
                    failures.append(f"dialog {d} ({cid}): Escape doesn't close it")
                conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3", "timeout_ms": 5000}, timeout=15)
                ui.clear_errors()
                sample(excel)
                asserts = conn.request("ui.state", {}).get("imgui_asserts", 0)
                if asserts > seen_asserts:
                    failures.append(f"dialog {d} ({cid}): {asserts - seen_asserts} ImGui check(s) failed (a debug build stops here)")
                    seen_asserts = asserts
        print(f"dialogs: {len(seen)} checked with Enter and Escape")
        # a dialog opened again: the text its box holds is selected, and what is typed replaces it (Excel). A box that
        # came back with its caret added the new search to the old one (Find what: "AAPLMSFT", and nothing found)
        again = 0
        modeless = {name for name in windows}
        for cid in sorted(set(seen.values()) | {c for c, _ in windows.values()}):
            for close in ("k:Escape", "k:Enter|w:6|k:Escape"):  # left with Escape, and after its default button
                for n in range(2):
                    conn.request("ui.input", {"script": "g:B2:E41|w:2", "timeout_ms": 5000}, timeout=15)
                    try:
                        conn.request("ui.command", {"id": cid}, timeout=20)
                    except Exception:  # noqa: BLE001
                        break
                    time.sleep(0.3)
                    st = conn.request("ui.state", {}, timeout=10)
                    box = st.get("text_box")
                    if not box or not (st.get("dialog") or box["window"] in modeless):
                        conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3", "timeout_ms": 5000}, timeout=15)
                        break
                    if n == 1:
                        again += 1
                        if box["text"] and box["selection"] != [0, len(box["text"])]:
                            failures.append(f"dialog of {cid}, opened again after {close.split('|')[0][2:]}: its box holds {box['text']!r} "
                                            f"with {box['selection']} selected, and what is typed is added to it")
                    conn.request("ui.input", {"script": f"t:zq|w:3|{close}|w:4|k:Escape|w:3|k:Escape|w:3", "timeout_ms": 8000}, timeout=20)
                ui.clear_errors()
                sample(excel)
        print(f"text boxes: {again} looked at in a dialog opened again")
        # what is ticked in a dialog and cancelled isn't ticked the next time it opens: Fill > Series kept its stop value
        # and Advanced Filter its Unique records only, which changed what the next one did without a word
        def choices():
            return {(i["window"], i["label"] or i["id"]): (i["checked"], i["rect"]) for i in ui.items() if "checked" in i and i.get("window") and not i.get("disabled")}

        ticked = 0
        for d, cid in sorted(seen.items()):
            if cid in KEPT_CHOICES:
                continue
            conn.request("ui.input", {"script": "g:B2:E41|w:2", "timeout_ms": 5000}, timeout=15)
            try:
                conn.request("ui.command", {"id": cid}, timeout=20)
            except Exception:  # noqa: BLE001
                continue
            time.sleep(0.3)
            first = choices() if conn.request("ui.state", {}, timeout=10).get("dialog") == d else {}
            for _, rect in first.values():
                x, y = int(rect[0] + 8), int((rect[1] + rect[3]) / 2)
                conn.request("ui.input", {"script": f"m:{x},{y}|w:2|c:{x},{y}|w:3", "timeout_ms": 5000}, timeout=15)
                if conn.request("ui.state", {}, timeout=10).get("dialog") != d:
                    break  # (the click opened or closed something)
            conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3|k:Escape|w:3|g:B2:E41|w:2", "timeout_ms": 8000}, timeout=20)
            if first:
                ticked += 1
                try:
                    conn.request("ui.command", {"id": cid}, timeout=20)
                except Exception:  # noqa: BLE001
                    sample(excel)
                    continue
                time.sleep(0.3)
                if conn.request("ui.state", {}, timeout=10).get("dialog") == d:
                    again_now = choices()
                    kept = sorted(k[1] for k in first if k in again_now and again_now[k][0] != first[k][0])
                    if kept:
                        failures.append(f"dialog of {cid}: picked, cancelled with Escape, and still picked when it opens again: {', '.join(kept[:6])}")
                conn.request("ui.input", {"script": "k:Escape|w:3|k:Escape|w:3|k:Escape|w:3", "timeout_ms": 8000}, timeout=20)
            ui.clear_errors()
            sample(excel)
        print(f"choices: {ticked} dialogs ticked and cancelled")
    finally:
        p.terminate()


def sweep_examples(exe, out, failures):
    import example_build
    from yc import ui

    for name in example_build.names():
        p = None
        try:
            p, conn = example_build.open_example(exe, name)
            time.sleep(8)  # live screens: let them draw
            ui.screenshot(os.path.join(out, f"example_{name}.png"))
            errs = [e for e in ui.errors() if e.get("error")]
            built = example_build.built()
            if not built or errs or p.poll() is not None:
                failures.append(f"example {name}: {'not built' if not built else [e.get('text', '')[:160] for e in errs]}")
            # figure windows floating over each other: the one opened first (the screen's own chart) lay under the
            # others (quick_plot's heatmap covered its ten million points); a screen docks or places them apart
            figs = [x for x in ui.windows() if "###yc_fig" in x["name"] and not x.get("docked") and x.get("visible", True)]
            for i, a in enumerate(figs):
                for b in figs[i + 1:]:
                    ra, rb = a["rect"], b["rect"]
                    over = max(0.0, min(ra[2], rb[2]) - max(ra[0], rb[0])) * max(0.0, min(ra[3], rb[3]) - max(ra[1], rb[1]))
                    if over > 0.25 * min((ra[2] - ra[0]) * (ra[3] - ra[1]), (rb[2] - rb[0]) * (rb[3] - rb[1])):
                        failures.append(f"example {name}: the figures {a['label']!r} and {b['label']!r} cover each other")
            # a floating figure over most of the sheet hid the cells the screen shows (backtest_report's statistics and
            # the trade list meant to be clicked): a screen docks its figures beside the sheet
            grid = next((x["rect"] for x in ui.windows() if x["name"].startswith("Workbook")), None)
            for f in figs if grid else []:
                r = f["rect"]
                over = max(0.0, min(r[2], grid[2]) - max(r[0], grid[0])) * max(0.0, min(r[3], grid[3]) - max(r[1], grid[1]))
                if over > 0.4 * (grid[2] - grid[0]) * (grid[3] - grid[1]):
                    failures.append(f"example {name}: the figure {f['label']!r} floats over {over / ((grid[2] - grid[0]) * (grid[3] - grid[1])):.0%} of the sheet")
            # Closed as a person closes it (File > Close) with its feeds and charts still running: it ends, with code 0.
            # The tests end their YCGrid at once, so this is where the way out is walked; the sanitizer's build ends
            # with 1 when a thread goes on with what the window has freed (scripts\asan_check.py --only live)
            if p.poll() is None:
                from yc import excel

                excel.ActiveWorkbook.Saved = True
                try:
                    conn.request("ui.command", {"id": "FileClose"})
                except Exception:  # noqa: BLE001 (closed before it answered)
                    pass
                try:
                    code = p.wait(60)
                except Exception:  # noqa: BLE001 (still open)
                    code = None
                if code != 0:
                    failures.append(f"example {name}: closed with its screen running, it " + ("didn't end" if code is None else f"ended with code {code}"))
        except Exception as e:  # noqa: BLE001
            failures.append(f"example {name}: {e}")
        finally:
            if p is not None:
                p.terminate()
            time.sleep(0.5)
    print(f"examples: screenshots in {out}")


def main():
    ap = argparse.ArgumentParser()
    # no choices= here: argparse checks the empty default against them and refuses a run without arguments
    ap.add_argument("what", nargs="*", help="commands, dialogs, examples (default: all three)")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--out", default=tempfile.mkdtemp(prefix="yc_sweep_"))
    a = ap.parse_args()
    unknown = [w for w in a.what if w not in ("commands", "dialogs", "examples")]
    if unknown:
        ap.error(f"unknown part(s): {', '.join(unknown)} (choose from commands, dialogs, examples)")
    os.makedirs(a.out, exist_ok=True)  # the screenshots go here; --out may name a new folder
    sys.path.insert(0, os.path.join(os.path.dirname(a.exe), "python"))
    what = a.what or ["commands", "dialogs", "examples"]
    failures: list[str] = []
    if "commands" in what:
        sweep_commands(a.exe, failures)
    if "dialogs" in what:
        sweep_dialogs(a.exe, failures)
    if "examples" in what:
        sweep_examples(a.exe, a.out, failures)
    for f in failures:
        print("FAIL", f)
    print(f"{len(failures)} failure(s)")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
