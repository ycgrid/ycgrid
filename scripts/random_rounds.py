# SPDX-License-Identifier: Apache-2.0
"""Rounds of random testing, and whether they still find what matters (docs/random-testing.md).

    python scripts/random_rounds.py run [--rounds N] [--jobs J] [--tools common_use,doc_fuzz,...] [--snapshot]
    python scripts/random_rounds.py triage ROUND P0|P1|P2|ignored|tool "what it was"
    python scripts/random_rounds.py report

`run` starts N rounds spread over the tools (fresh seeds), J at a time, each against its own hidden YCGrid (doc_fuzz needs
none), and logs each in build/random-rounds.csv. A failed round keeps its output (%TEMP%\\yc_rounds\\<round>.txt).

`triage` says what a failed round was, by the table in AGENTS.md; a P0 or P1 once it is fixed and has its test. ROUND
`hand` logs one a person found.

`report` says whether the rounds have converged: since the last P0 or P1 was fixed, STOP_HOURS of rounds and
STOP_SCENARIOS scenarios of everyday work, and no failed round left to triage.
"""
from __future__ import annotations

import argparse
import csv
import datetime
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOG = os.path.join(ROOT, "build", "random-rounds.csv")  # this machine's; not in the repository
RPY = os.path.join(ROOT, "dist_release", "runtime", "python", "python.exe")
REXE = os.path.join(ROOT, "dist_release", "ycgrid.exe")
DPY = os.path.join(ROOT, "dist_debug", "runtime", "python", "python.exe")
DEXE = os.path.join(ROOT, "dist_debug", "ycgrid.exe")
DOC_FUZZ = os.path.join(ROOT, "build", "msvc-release", "tests", "yc_doc_fuzz.exe")
FUZZ_DIR = os.path.dirname(DOC_FUZZ)  # of yc_open_fuzz and yc_input_fuzz
FIELDS = ["time", "tool", "seed", "seconds", "scenarios", "result", "severity", "triaged", "note"]
SEVERITIES = ("P0", "P1", "P2", "ignored", "tool")
STOP_HOURS = 10.0
STOP_SCENARIOS = 500
SCENARIOS = 25  # of common_use a round
TOOLS = "common_use,doc_fuzz,chaos,basics,calc_fuzz,common_use,formula_fuzz,gaps_fuzz,request_fuzz,open_fuzz,input_fuzz"


def use_snapshot() -> None:
    """Copy the builds the rounds run (dist_release, dist_debug, yc_doc_fuzz) aside and run those: a build started
    meanwhile (a fix) restages dist_* under the running rounds. The copy is refreshed when a build is newer."""
    global RPY, REXE, DPY, DEXE, DOC_FUZZ, FUZZ_DIR
    base = os.path.join(tempfile.gettempdir(), "yc_rounds_dist")
    for name in ("dist_release", "dist_debug"):
        src, dst = os.path.join(ROOT, name), os.path.join(base, name)
        stamp = os.path.join(src, "ycgrid.exe")
        if not os.path.exists(os.path.join(dst, "ycgrid.exe")) or os.path.getmtime(stamp) > os.path.getmtime(os.path.join(dst, "ycgrid.exe")):
            print(f"[rounds] copying {name} to {dst}", flush=True)
            shutil.rmtree(dst, ignore_errors=True)
            shutil.copytree(src, dst)
    os.makedirs(os.path.join(base, "fuzz"), exist_ok=True)
    shutil.copy2(DOC_FUZZ, os.path.join(base, "fuzz", "yc_doc_fuzz.exe"))
    for name in ("yc_open_fuzz.exe", "yc_input_fuzz.exe"):
        if os.path.exists(os.path.join(FUZZ_DIR, name)):
            shutil.copy2(os.path.join(FUZZ_DIR, name), os.path.join(base, "fuzz", name))
    FUZZ_DIR = os.path.join(base, "fuzz")
    RPY = os.path.join(base, "dist_release", "runtime", "python", "python.exe")
    REXE = os.path.join(base, "dist_release", "ycgrid.exe")
    DPY = os.path.join(base, "dist_debug", "runtime", "python", "python.exe")
    DEXE = os.path.join(base, "dist_debug", "ycgrid.exe")
    DOC_FUZZ = os.path.join(base, "fuzz", "yc_doc_fuzz.exe")


def S(name: str) -> str:
    return os.path.join(ROOT, "scripts", name)


def read_log() -> list[dict]:
    if not os.path.exists(LOG):
        return []
    with open(LOG, encoding="utf-8", newline="") as f:
        return [row for row in csv.DictReader(f) if row.get("time")]


def write_log(rows: list[dict]) -> None:
    os.makedirs(os.path.dirname(LOG), exist_ok=True)
    with open(LOG + ".new", "w", encoding="utf-8", newline="") as out:
        w = csv.DictWriter(out, FIELDS, lineterminator="\n")
        w.writeheader()
        w.writerows(rows)
    os.replace(LOG + ".new", LOG)


def now() -> str:
    return datetime.datetime.now().isoformat(timespec="seconds")


def next_seed(tool: str, rows: list[dict]) -> int:
    """After the last one logged; a new log starts at the day's own seeds, so a fresh machine tries new ones."""
    first = (datetime.date.today() - datetime.date(2026, 1, 1)).days * 100
    return max([first - 1] + [int(r["seed"]) for r in rows if r["tool"] == tool and r["seed"].isdigit()]) + 1


def plan(rounds: int, tools: list[str]) -> list[tuple[str, str, int, list[str]]]:
    """(name, tool, seed, command) for each round, the tools taken in turn."""
    rows = read_log()
    seeds = {t: next_seed(t, rows) for t in tools}
    out = []
    for i in range(rounds):
        tool = tools[i % len(tools)]
        seed = seeds[tool]
        seeds[tool] += 1
        lang = "zh-TW" if seed % 2 else "en"
        if tool == "common_use":
            cmd = [RPY, "-E", "-s", S("common_use.py"), "--exe", REXE, "--seed", str(seed * 100), "--count", str(SCENARIOS), "--tasks", "30"]
            if seed % 8 == 0:  # a list of 300,000 rows
                cmd = [RPY, "-E", "-s", S("common_use.py"), "--exe", REXE, "--seed", str(seed * 100), "--count", "2", "--tasks", "15", "--big"]
        elif tool == "doc_fuzz":
            # --keep-case: a case that ends the process (the job's memory limit) leaves its stream as
            # %TEMP%\doc_fuzz_current_<seed>.bin
            cmd = [DOC_FUZZ, "--keep-case", "--seed", str(seed * 10000), "--cases", "4000", "--out", tempfile.gettempdir()]  # about a minute
            if seed % 4 == 2:  # the Excel copy's round trip too
                cmd.insert(1, "--xlsx")
            if seed % 2:  # Paste Special, borders, fonts, hidden lines, Replace, Subtotal, outlines, notes; and each copy
                # read from the bytes another window gets
                cmd[1:1] = ["--more", "--xlsx", "--clip"]
            if seed % 8 == 3:  # the --more operations and the calculation settings (1904, precision as displayed, a
                # sheet's calculation off, an interrupted calculation)
                cmd = [DOC_FUZZ, "--gaps", "--xlsx", "--keep-case", "--seed", str(seed * 10000), "--cases", "4000", "--out", tempfile.gettempdir()]
            if seed % 4 == 0:  # whole columns, rows and the sheet now and then: slower cases, so a minute of them
                cmd = [DOC_FUZZ, "--wide", "--keep-case", "--seed", str(seed * 10000), "--seconds", "90", "--out", tempfile.gettempdir()]
                if seed % 8 == 0:  # with the twelve more operations and ranges to the sheet's last cell
                    cmd.insert(2, "--more")
        elif tool == "chaos":
            cmd = [DPY, "-E", "-s", S("chaos.py"), "--seed", str(seed), "--lang", lang, "--minutes", "6", "--exe", DEXE]
            if seed % 3 == 0:  # on a window station of its own: what floats is a real window (one such round at a time)
                cmd.append("--station")
        elif tool == "basics":
            # sequences seed*100 .. seed*100+59: a round's sequences are seeds of their own, and the next round's don't
            # overlap them (with --seed seed, round s ran s..s+59, so one round in sixty tried a new sequence)
            cmd = [RPY, "-E", "-s", S("basics.py"), "--exe", REXE, "--sequences", "60", "--seed", str(seed * 100), "--lang", lang]
        elif tool == "calc_fuzz":
            mode = ("recalc", "undo", "files")[seed % 3]
            cmd = [RPY, "-E", "-s", S("calc_fuzz.py"), "--mode", mode, "--seed", str(seed), "--steps", {"recalc": "4000", "undo": "2000", "files": "400"}[mode],
                   "--exe", REXE]
            if mode == "recalc":  # in turn: plain, each kind of thing a sheet holds, all of them, long lists, manual
                every = ["--names", "--tables", "--data", "--edits", "--arrays", "--sheets", "--live"]
                cmd += [[], ["--names"], ["--tables"], ["--data"], ["--edits"], ["--arrays"], ["--sheets"], ["--live"], ["--udf"], every, ["--lists"],
                        ["--manual"] + every, ["--lists", "--edits", "--arrays", "--live"], ["--lists", "--manual"] + every,
                        ["--udf", "--names", "--tables", "--data", "--edits"]][(seed // 3) % 15]
            elif mode == "undo":  # in turn: plain, names and a table on each sheet, bulk edits, arrays and sheets, live, manual, all
                every = ["--names", "--tables", "--edits", "--arrays", "--sheets", "--live"]
                cmd += [[], ["--names", "--tables"], ["--edits"], ["--arrays", "--sheets"], ["--live", "--edits"], ["--manual", "--edits"],
                        ["--udf", "--edits"], every, ["--manual"] + every][(seed // 3) % 9]
        elif tool == "gaps_fuzz":
            # rounds seed*1000 .. seed*1000+599: the next round's don't overlap them
            cmd = [RPY, "-E", "-s", S("gaps_fuzz.py"), "--exe", REXE, "--seed", str(seed * 1000), "--rounds", "600", "--lang", lang]
        elif tool == "request_fuzz":
            cmd = [RPY, "-E", "-s", S("request_fuzz.py"), "--exe", REXE, "--seed", str(seed * 100), "--rounds", "12"]
        elif tool == "open_fuzz":   # damaged copies of the example workbooks and of tests/compat, a minute of them
            cmd = [os.path.join(FUZZ_DIR, "yc_open_fuzz.exe"), "--seed", str(seed), "--seconds", "60", "--out", tempfile.gettempdir(),
                   os.path.join(ROOT, "tests", "compat"), os.path.join(ROOT, "examples")]
        elif tool == "input_fuzz":  # any text typed, in formulas, as formats and as lines of files
            cmd = [os.path.join(FUZZ_DIR, "yc_input_fuzz.exe"), "--seed", str(seed), "--seconds", "60", "--out", tempfile.gettempdir()]
        else:
            cmd = [RPY, "-E", "-s", S("formula_fuzz.py"), "--seed", str(seed), "--n", "20000", "--eval", "--exe", REXE]
        out.append((f"{tool}_{seed}", tool, seed, cmd))
    return out


ROUND_MEMORY_GB = 6  # each process of a round (the tool, and the YCGrid it starts) at most


def few_cores(seed: int) -> int:
    """Four processor cores, as a small laptop has, other ones for the next seed: 24 of them hide work that grows with the
    square of the rows."""
    n = os.cpu_count() or 4
    return 0 if n <= 4 else 0xF << (4 * (seed % (min(n, 64) // 4)))


def run_capped(cmd, cwd, env, stdout, timeout, cores=0):
    """Run cmd inside a Windows job object that limits every process in it to ROUND_MEMORY_GB: past it an allocation
    fails in that process, which ends the round as a failure instead of taking the machine's memory. Two --wide
    doc_fuzz rounds held 80 GB each, Windows ran out of memory, and a YCGrid beside them died of an uncaught bad_alloc.
    `cores` is a mask of the processor cores they may use, 0 for all.
    The return code, and the peak memory one process of the job reached."""
    import ctypes
    from ctypes import wintypes as w

    class Basic(ctypes.Structure):
        _fields_ = [("a", ctypes.c_longlong), ("b", ctypes.c_longlong), ("LimitFlags", w.DWORD), ("c", ctypes.c_size_t),
                    ("d", ctypes.c_size_t), ("e", w.DWORD), ("Affinity", ctypes.c_size_t), ("g", w.DWORD), ("h", w.DWORD)]

    class Extended(ctypes.Structure):
        _fields_ = [("Basic", Basic), ("Io", ctypes.c_ulonglong * 6), ("ProcessMemoryLimit", ctypes.c_size_t),
                    ("JobMemoryLimit", ctypes.c_size_t), ("PeakProcessMemoryUsed", ctypes.c_size_t), ("PeakJobMemoryUsed", ctypes.c_size_t)]

    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.CreateJobObjectW.restype = w.HANDLE
    k.OpenProcess.restype = w.HANDLE
    job = k.CreateJobObjectW(None, None)
    info = Extended()
    info.Basic.LimitFlags = 0x100 | 0x2000  # JOB_OBJECT_LIMIT_PROCESS_MEMORY | JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
    if cores:
        info.Basic.LimitFlags |= 0x10  # JOB_OBJECT_LIMIT_AFFINITY
        info.Basic.Affinity = cores
    info.ProcessMemoryLimit = int(ROUND_MEMORY_GB * (1 << 30))
    k.SetInformationJobObject(w.HANDLE(job), 9, ctypes.byref(info), ctypes.sizeof(info))
    p = subprocess.Popen(cmd, cwd=cwd, env=env, stdout=stdout, stderr=subprocess.STDOUT)
    h = k.OpenProcess(0x1F0FFF, False, p.pid)
    k.AssignProcessToJobObject(w.HANDLE(job), w.HANDLE(h))
    k.CloseHandle(w.HANDLE(h))
    try:
        rc = p.wait(timeout=timeout)
    except subprocess.TimeoutExpired:
        p.kill()
        p.wait()
        raise
    finally:
        k.QueryInformationJobObject(w.HANDLE(job), 9, ctypes.byref(info), ctypes.sizeof(info), None)
        peak = info.PeakProcessMemoryUsed / (1 << 30)
        k.CloseHandle(w.HANDLE(job))  # ends whatever of the round is still running
    return rc, peak


def run_round(name, tool, seed, cmd, lock, logdir):
    tmp = tempfile.mkdtemp(prefix="yc_round_")
    env = dict(os.environ, TEMP=tmp, TMP=tmp, PYTHONIOENCODING="utf-8")
    t0 = time.time()
    log = os.path.join(logdir, name + ".txt")
    with open(log, "w", encoding="utf-8", errors="replace") as f:
        try:
            rc, peak = run_capped(cmd, ROOT, env, f, 3000, few_cores(seed) if tool == "common_use" else 0)
            if peak > ROUND_MEMORY_GB * 0.95:
                f.write(f"\n[rounds] a process reached the {ROUND_MEMORY_GB} GB limit ({peak:.2f} GB)\n")
        except subprocess.TimeoutExpired:
            rc = -9
            f.write("\n[rounds] timed out\n")
    shutil.rmtree(tmp, ignore_errors=True)
    seconds = time.time() - t0
    with lock:
        print(f"{'ok  ' if rc == 0 else 'FAIL'} {name} ({seconds:.0f} s){'' if rc == 0 else '  log: ' + log}", flush=True)
        write_log(read_log() + [{"time": now(), "tool": tool, "seed": seed, "seconds": f"{seconds:.0f}",
                                 "scenarios": cmd[cmd.index("--count") + 1] if tool == "common_use" else 0, "result": "ok" if rc == 0 else "fail"}])


def cmd_run(a):
    tools = [t for t in a.tools.split(",") if t]
    missing = [p for p, needed in ((DOC_FUZZ, "doc_fuzz"), (REXE, "basics"), (DEXE, "chaos")) if needed in tools and not os.path.exists(p)]
    if missing:
        sys.exit(f"build first (scripts\\build.cmd release /silent, and debug for chaos): {missing}")
    if a.snapshot:
        use_snapshot()
    logdir = os.path.join(tempfile.gettempdir(), "yc_rounds")
    os.makedirs(logdir, exist_ok=True)
    items = plan(a.rounds, tools)
    lock = threading.Lock()
    running: list[threading.Thread] = []
    while items or running:
        running = [t for t in running if t.is_alive()]
        while items and len(running) < a.jobs:
            t = threading.Thread(target=run_round, args=(*items.pop(0), lock, logdir), daemon=True)
            t.start()
            running.append(t)
        time.sleep(0.5)
    print("done; python scripts/random_rounds.py report")


def cmd_triage(a) -> int:
    rows = read_log()
    if a.round == "hand":
        rows.append({"time": now(), "tool": "hand", "seed": "", "seconds": 0, "scenarios": 0, "result": "fail"})
        hit = rows[-1:]
    else:
        hit = [r for r in rows if f"{r['tool']}_{r['seed']}" == a.round and r["result"] != "ok"]
    if not hit:
        print(f"no failed round {a.round} in {LOG}")
        return 1
    hit[-1].update(severity=a.severity, triaged=now(), note=a.what)
    write_log(rows)
    return 0


def standing(rows: list[dict]) -> tuple[float, int, list[str]]:
    """The stopping rule's numbers: hours of rounds and scenarios of everyday work that ended after the last P0 or P1 was
    fixed, and the failed rounds nobody has triaged."""
    since = max([r["triaged"] for r in rows if r.get("severity") in ("P0", "P1")], default="")
    after = [r for r in rows if r["time"] > since]
    todo = [f"{r['tool']}_{r['seed']}" for r in rows if r["result"] != "ok" and not r.get("severity")]
    return sum(float(r["seconds"] or 0) for r in after) / 3600, sum(int(r["scenarios"] or 0) for r in after), todo


def cmd_report(_a) -> int:
    rows = read_log()
    print(f"{'tool':14} {'hours':>7} {'rounds':>7} {'failed':>7}" + "".join(f"{k:>9}" for k in SEVERITIES))
    for tool in sorted({r["tool"] for r in rows}):
        rs = [r for r in rows if r["tool"] == tool]
        print(f"{tool:14} {sum(float(r['seconds'] or 0) for r in rs) / 3600:7.1f} {len(rs):7d} {sum(r['result'] != 'ok' for r in rs):7d}"
              + "".join(f"{sum(r.get('severity') == k for r in rs):9d}" for k in SEVERITIES))
    for r in rows:
        if r.get("severity") in ("P0", "P1"):
            print(f"  {r['severity']} {r['tool']}_{r['seed']}: {r['note']}")
    hours, scenarios, todo = standing(rows)
    done = hours >= STOP_HOURS and scenarios >= STOP_SCENARIOS and not todo
    print(f"since the last P0 / P1: {hours:.1f} of {STOP_HOURS:.0f} hours, {scenarios} of {STOP_SCENARIOS} scenarios; "
          f"to triage: {', '.join(todo) or 'none'} -> {'converged' if done else 'not converged'}")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("run")
    r.add_argument("--rounds", type=int, default=18)
    r.add_argument("--jobs", type=int, default=6)
    r.add_argument("--tools", default=TOOLS)
    r.add_argument("--snapshot", action="store_true", help="run copies of the builds, so a build can run meanwhile")
    t = sub.add_parser("triage")
    t.add_argument("round")
    t.add_argument("severity", choices=SEVERITIES)
    t.add_argument("what")
    sub.add_parser("report")
    a = ap.parse_args()
    if a.cmd == "run":
        cmd_run(a)
        return 0
    return cmd_triage(a) if a.cmd == "triage" else cmd_report(a)


if __name__ == "__main__":
    sys.exit(main())
