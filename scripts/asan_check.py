# SPDX-License-Identifier: Apache-2.0
r"""The memory checks: the unit tests and the fuzzers in the AddressSanitizer build, side by side.

    scripts\build.cmd asan /notest
    <YCGrid>\runtime\python\python.exe -E -s scripts\asan_check.py [--jobs N] [--seconds S] [--seed N]
        [--only unit,doc_fuzz,open_fuzz,input_fuzz,live,chaos] [--live python:test_core,common_use]

A read or a write outside a block of memory, or of memory already freed, goes unnoticed in the release build until the
day it lands on something that matters: a crash nobody can repeat, or a changed cell. The sanitizer's build stops at
the first one and says where the memory was allocated, freed and used. This runs in it
  unit       every Catch2 test, in shards
  doc_fuzz   every stream that failed once (tests/fuzz/corpus), then fresh ones for --seconds
  open_fuzz  damaged copies of the example workbooks and of tests/compat, as .ycg, .xlsx and .csv, for --seconds
  input_fuzz any text typed into a cell, given to the text functions, as a number format, as a line of a file
  live       the Python tests, basics.py and common_use.py (check_parallel.py --quick's jobs) and ui_sweep.py examples
             (every example's screen closed while it runs) against dist_asan\ycgrid.exe: the UI, the bridge and the
             way out. Not in the default set: three hours. --live takes the jobs' names (prefixes); a long test
             module runs in parts, each with a YCGrid of its own (PART)
  chaos      eight fresh seeds of chaos.py against dist_asan\ycgrid.exe, six minutes each: a hurried person's clicks,
             keys and dialogs, where the tests don't go. Not in the default set
Each job's output is in %TEMP%\yc_asan_<job>.txt. A report is printed with its frames in YCGrid's own code; a test that
failed without one is listed too (a time limit: the sanitizer's build is many times slower, YCGRID_TEST_SLOWER says how
much; a live job fails only by a report, its program's is in %TEMP%\yc_asan_<job>.app.<pid>). Run it after a change to
how memory is held (caches, undo, the readers of files), and before a release.
"""
from __future__ import annotations

import argparse
import concurrent.futures
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
BUILD = os.path.join(ROOT, "build", "msvc-asan", "tests")
DIST = os.path.join(ROOT, "dist_asan")
UNIT_SHARDS = 12
# A test module of more than twice this many tests runs in parts of this many at most, each with a YCGrid of its own:
# the sanitizer keeps what the program frees, so one YCGrid that works through hundreds of tests passes the memory a
# process may use, and every test left then waits for its time limit
PART = 60
# (arguments: module, k, n) every n-th test of the module from its k-th, in the order unittest runs them
PART_RUN = ("import importlib.util, sys, unittest\n"   # (importlib.util: as python -m has it loaded for the modules)
            "tests = []\n"
            "def walk(suite):\n"
            "    for t in suite:\n"
            "        walk(t) if isinstance(t, unittest.TestSuite) else tests.append(t)\n"
            "walk(unittest.defaultTestLoader.loadTestsFromName(sys.argv[1]))\n"
            "part = unittest.TestSuite(tests[int(sys.argv[2])::int(sys.argv[3])])\n"
            "sys.exit(not unittest.TextTestRunner().run(part).wasSuccessful())\n")


def module_tests(cmd: list[str]) -> int:
    """How many tests a job that runs a whole test module holds (0 for any other job)."""
    if cmd[-3:-1] != ["-m", "unittest"] or cmd[-1].count(".") != 1:
        return 0
    with open(os.path.join(ROOT, "python", *cmd[-1].split(".")) + ".py", encoding="utf-8") as f:
        return len(re.findall(r"^    def test_", f.read(), re.M))


def jobs(seconds: int, seed: int, only: set[str], live: str) -> list[tuple[str, list[str], dict]]:
    out: list[tuple[str, list[str], dict]] = []
    tmp = tempfile.gettempdir()
    corpus = os.path.join(ROOT, "tests", "fuzz", "corpus")
    unit, doc, opn, inp = (os.path.join(BUILD, n) for n in ("yc_unit_tests.exe", "yc_doc_fuzz.exe", "yc_open_fuzz.exe", "yc_input_fuzz.exe"))
    if "unit" in only:
        for i in range(UNIT_SHARDS):
            out.append((f"unit_{i}", [unit, "--order", "decl", "--shard-count", str(UNIT_SHARDS), "--shard-index", str(i)], {}))
    if "doc_fuzz" in only:
        # (not the streams of whole columns and rows, tests/fuzz/corpus/wide: they are about time, and take an hour here)
        for name, flags, folder in (("doc_fuzz", ["--xlsx"], ""), ("doc_fuzz_more", ["--more", "--xlsx"], "more"), ("doc_fuzz_gaps", ["--gaps", "--xlsx"], "gaps")):
            out.append((name, [doc, *flags, "--corpus", os.path.join(corpus, folder) if folder else corpus, "--seed", str(seed), "--seconds", str(seconds), "--out", tmp], {}))
    if "open_fuzz" in only:
        for k in range(4):
            out.append((f"open_fuzz_{k}", [opn, "--seed", str(seed + k), "--seconds", str(seconds), "--out", tmp, os.path.join(ROOT, "tests", "compat"),
                                           os.path.join(ROOT, "examples")], {}))
    if "input_fuzz" in only:
        for k in range(4):
            out.append((f"input_fuzz_{k}", [inp, "--seed", str(seed + k), "--seconds", str(seconds), "--out", tmp], {}))
    if "chaos" in only:
        py = os.path.join(DIST, "runtime", "python", "python.exe")
        for k in range(8):
            out.append((f"live_chaos_{seed + k}", [py, "-E", "-s", os.path.join(ROOT, "scripts", "chaos.py"), "--seed", str(seed + k), "--minutes", "6",
                                                    "--lang", "zh-TW" if k % 2 else "en", "--exe", os.path.join(DIST, "ycgrid.exe")], {}))
    if "live" in only:
        import check_parallel as cp

        cp.PY, cp.EXE = os.path.join(DIST, "runtime", "python", "python.exe"), os.path.join(DIST, "ycgrid.exe")
        keep = [x for x in live.split(",") if x]
        for name, cmd, cwd in cp.jobs(True)[0]:
            if keep and not any(name.startswith(k) for k in keep):
                continue
            if name.endswith("CrashDumpTest"):   # (it ends the program on purpose, to see its dump written)
                continue
            safe = "".join(ch if ch.isalnum() else "_" for ch in name)
            env = {"YCGRID_EXE": cp.EXE, "CWD": cwd}
            parts = -(-module_tests(cmd) // PART)
            if parts > 2:
                for k in range(parts):
                    out.append((f"live_{safe}_part{k}", cmd[:-3] + ["-c", PART_RUN, cmd[-1], str(k), str(parts)], env))
            else:
                out.append((f"live_{safe}", cmd, env))
        # every example's screen, opened and closed as a person closes it with its feeds and charts still running
        if not keep or any("ui_sweep:examples".startswith(k) for k in keep):
            out.append(("live_ui_sweep_examples", [cp.PY, "-E", "-s", os.path.join(ROOT, "scripts", "ui_sweep.py"), "examples", "--exe", cp.EXE],
                        {"CWD": ROOT}))
    return out


def run(job: tuple[str, list[str], dict]) -> tuple[str, int, float, str]:
    name, cmd, extra = job
    log = os.path.join(tempfile.gettempdir(), f"yc_asan_{name}.txt")
    env = dict(os.environ, PYTHONIOENCODING="utf-8", YCGRID_TEST_SLOWER=os.environ.get("YCGRID_TEST_SLOWER", "40"))
    extra = dict(extra)
    cwd = extra.pop("CWD", ROOT)
    env.update(extra)
    live = name.startswith("live_")
    app = os.path.join(tempfile.gettempdir(), f"yc_asan_{name}.app")
    for old in glob.glob(app + ".*"):
        os.remove(old)
    if live:
        # the program a test starts writes its report to a file of its own (its output isn't the test's), and each
        # job has its own TEMP folder, as in check_parallel.py
        env["ASAN_OPTIONS"] = f"log_path='{app}'"   # (quoted: a colon ends an option, and the path has one)
        env["TEMP"] = env["TMP"] = tempfile.mkdtemp(prefix="yc_asan_job_")
    t0 = time.time()
    with open(log, "w", encoding="utf-8", errors="replace") as f:
        try:
            code = subprocess.run(cmd, cwd=cwd, env=env, stdout=f, stderr=subprocess.STDOUT, timeout=4 * 3600).returncode
        except subprocess.TimeoutExpired:
            code = -999
    if live:
        shutil.rmtree(env["TEMP"], ignore_errors=True)
        reports = sorted(glob.glob(app + ".*"))
        # (the sanitizer's allocator holds 8 GB of blocks of one size: a test that fills whole columns in thousands of
        # sheets passes it, which is no read or write outside memory)
        full = [r for r in reports if "out of memory" in open(r, encoding="utf-8", errors="replace").read(2000).lower()]
        reports = [r for r in reports if r not in full]
        if reports:
            return name, 1, time.time() - t0, reports[0]
        if full:
            return name, 0, time.time() - t0, log + " (it ran out of the sanitizer's memory)"
        # (a failed test without a report: a time limit, which says nothing here)
        return name, 0, time.time() - t0, log if code == 0 else log + " (its tests failed without a report)"
    return name, code, time.time() - t0, log


OWN = re.compile(r"\\(?:src|apps|tests)\\[^ ]+:\d+")


def report(log: str) -> list[str]:
    """What a failed job said: the sanitizer's error with the frames in the repository's code, or the failed tests."""
    with open(log, encoding="utf-8", errors="replace") as f:
        lines = f.read().splitlines()
    out: list[str] = []
    for i, line in enumerate(lines):
        if "ERROR: AddressSanitizer" in line:
            out.append("  " + re.sub(r"^==\d+==", "", line).strip()[:200])
            frames = 0
            for nxt in lines[i + 1:i + 400]:
                if nxt.startswith("SUMMARY") or nxt.startswith("Shadow bytes"):
                    break
                head = re.match(r"^(freed by|previously allocated by|allocated by|READ|WRITE)", nxt.strip())
                if head:
                    out.append("  " + nxt.strip()[:120])
                    frames = 0
                m = re.match(r"\s*#\d+ \S+ in (.+?) (\S+:\d+)\s*$", nxt)
                if m and OWN.search(m[2]) and frames < 6:
                    out.append(f"      {m[1][:90]}  {os.path.relpath(m[2], ROOT) if m[2].lower().startswith(ROOT.lower()) else m[2]}")
                    frames += 1
            break
    if not out:
        failed = [ln.strip() for ln in lines if "FAILED" in ln or "seed " in ln and "FAILED" in ln]
        out += ["  " + ln[:200] for ln in failed[:12]]
        if not failed:
            out += ["  " + ln[:200] for ln in lines[-6:]]
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--jobs", type=int, default=max(2, (os.cpu_count() or 4) // 2))
    ap.add_argument("--seconds", type=int, default=120, help="of fresh fuzzing a job")
    ap.add_argument("--seed", type=int, default=int(time.time()) % 1_000_000_000, help="of the fresh rounds (printed, so a finding is run again)")
    ap.add_argument("--only", default="unit,doc_fuzz,open_fuzz,input_fuzz", help="unit, doc_fuzz, open_fuzz, input_fuzz, live, chaos")
    ap.add_argument("--live", default="", help="the live jobs to run, by the start of their names (check_parallel.py --list)")
    a = ap.parse_args()
    if not os.path.exists(os.path.join(BUILD, "yc_unit_tests.exe")):
        print("asan_check: no sanitizer build: run scripts\\build.cmd asan /notest first")
        return 2
    todo = jobs(a.seconds, a.seed, set(a.only.split(",")), a.live)
    print(f"[asan] {len(todo)} jobs, {a.jobs} at a time, seed {a.seed}", flush=True)
    t0, bad = time.time(), 0
    with concurrent.futures.ThreadPoolExecutor(a.jobs) as pool:
        for name, code, took, log in pool.map(run, todo):
            if code == 0:
                print(f"[asan] ok   {name} ({took:.0f} s)" + (log[log.index(" ("):] if " (" in log else ""), flush=True)
                continue
            bad += 1
            print(f"[asan] FAIL {name} (exit {code}, {took:.0f} s): {log}", flush=True)
            for line in report(log):
                print(line, flush=True)
    print(f"[asan] {len(todo) - bad} passed, {bad} failed in {time.time() - t0:.0f} s", flush=True)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
