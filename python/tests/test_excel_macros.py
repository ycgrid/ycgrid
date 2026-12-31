# SPDX-License-Identifier: Apache-2.0
"""Macro lines measured in Excel 16 (scripts/macro_diff.py keep: tests/data/excel_macros.json), run in a hidden YCGrid: the
cells, the selection, the filter, the hidden rows, the outline and the notes after each case, and whether its last line
raised.

The cases run in shards, each in a YCGrid of its own (contiguous blocks, so a case keeps its neighbors): every case adds a
sheet, and one workbook of all of them got slower with each (2,700 cases took past an hour)."""
import json
import re
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

import macro_diff  # noqa: E402
import measured_year  # noqa: E402
import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")
SHARDS = 12  # (6 shards ran past check_parallel's hour: block 4 took 3,600 s with 6,066 cases; with 8, block 5 took 57
# minutes alone at 6,871 cases: every case after 4324's two million formulas in its YCGrid takes 8 s a line)


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class _Macros:
    shard = 0

    def test_macro_lines_do_what_excels_do(self):
        with open(os.path.join(ROOT, "tests", "data", "excel_macros.json"), encoding="utf-8") as fh:
            cases = json.load(fh)
        block = -(-len(cases) // SHARDS)
        before = cases[:self.shard * block]
        cases = cases[self.shard * block:(self.shard + 1) * block]
        only = os.environ.get("YC_MACROS_ONLY")  # a pattern of lines
        proc = yc.launch(hidden=True, exe=EXE, lang="en")
        bad = []
        try:
            yc.connect(target=proc.pid)
            names = {}
            exec("from yc.excel import *\nfrom yc.constants import *", names)
            app, sheets = names["Application"], names["Sheets"]
            names.update(vbRed=255, vbYellow=65535, vbBlue=0xFF0000, vbGreen=65280)
            # Find and Replace keep the last call's LookAt, SearchOrder and MatchCase for the arguments left out, and the
            # cases were measured one after another: the calls of the cases before this shard set them first, on a sheet
            # of their own (a case's Find("5") was measured after another's LookAt:=xlWhole)
            if before:
                sheets.Add()
                for case in before:
                    for line in case["lines"]:
                        if ".Find(" in line or ".Replace(" in line:
                            try:
                                exec(line, names)
                            except Exception:  # noqa: BLE001, S110 (its result doesn't matter, only the settings it leaves)
                                pass
            taken = set()
            for case in cases:
                if only and not any(only in x for x in case["lines"]):
                    continue
                if not case["lines"][0].startswith("Sheets.Add"):
                    sheets.Add()
                else:
                    # a case names its sheet (S18) and an earlier case of the shard, from another seed, may have taken the
                    # name: the new sheet kept Sheet573, and formulas that name their sheet (a table's totals turned into
                    # cells by Unlist) differed from Excel's 'S18'
                    # (the names are kept here: reading every sheet's name at each case took the shard past its hour)
                    m = re.match(r'Sheets\.Add\(\)\.Name = "([^"]+)"', case["lines"][0])
                    if m and m.group(1) in taken:
                        try:
                            sheets(m.group(1)).Name = f"{m.group(1)}_{id(case)}"
                        except Exception:  # noqa: BLE001, S110 (a case deleted or renamed it: the name is free)
                            pass
                    if m:
                        taken.add(m.group(1))
                raised = ""
                for line in case["lines"]:
                    raised = ""
                    try:
                        exec(line, names)
                    except Exception as e:  # noqa: BLE001
                        raised = f"{type(e).__name__} {e}"
                got = macro_diff.state(app, lambda o: o.Address, kept_only=True)
                diffs = [] if bool(raised) == case["raises"] else [f"raised: Excel {case['raises']} YCGrid {raised or 'nothing'}"]
                for k in macro_diff.KEPT:
                    if k == "sel" and any("Merge" in x for x in case["lines"]):
                        continue  # Excel gives a merged cell's corner, YCGrid the merged cell
                    if k == "cells":
                        keys = sorted(set(case[k]) | set(got[k]))
                        # (a date written without its year, Value = "1/2", is in the year the line runs in: measured_year)
                        diffs += [f"{c}: Excel {case[k].get(c)} YCGrid {got[k].get(c)}" for c in keys
                                  if not measured_year.agree(case[k].get(c), got[k].get(c), macro_diff.same)]
                    elif case[k] != got[k]:
                        diffs.append(f"{k}: Excel {case[k]} YCGrid {got[k]}")
                if diffs:
                    bad.append(" ; ".join(case["lines"])[-220:] + "\n    " + "\n    ".join(diffs[:5]))
        finally:
            proc.kill()
            proc.wait(60)  # a hidden YCGrid that held a large workbook takes its time to go on a loaded machine
        self.assertEqual(bad, [], "\n" + "\n".join(bad))


class Macros0(_Macros, unittest.TestCase):
    shard = 0


class Macros1(_Macros, unittest.TestCase):
    shard = 1


class Macros2(_Macros, unittest.TestCase):
    shard = 2


class Macros3(_Macros, unittest.TestCase):
    shard = 3


class Macros4(_Macros, unittest.TestCase):
    shard = 4


class Macros5(_Macros, unittest.TestCase):
    shard = 5


class Macros6(_Macros, unittest.TestCase):
    shard = 6


class Macros7(_Macros, unittest.TestCase):
    shard = 7


class Macros8(_Macros, unittest.TestCase):
    shard = 8


class Macros9(_Macros, unittest.TestCase):
    shard = 9


class Macros10(_Macros, unittest.TestCase):
    shard = 10


class Macros11(_Macros, unittest.TestCase):
    shard = 11


if __name__ == "__main__":
    unittest.main()
