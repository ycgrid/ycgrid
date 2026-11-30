# SPDX-License-Identifier: Apache-2.0
"""One operation over random data (fill, sort, filter, charts, tables, copies...) measured in Excel 16
(tests/data/excel_data_measured.json, scripts/data_diff.py) and replayed in a hidden YCGrid.

A case marked "known" is one YCGrid doesn't match, or a regional setting decides; a known case that matches is reported
too. YC_DATA_MARK=1 writes the marks again after a fixture was made."""
import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")
FIXTURE = os.path.join(ROOT, "tests", "data", "excel_data_measured.json")


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class ExcelDataTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(10)

    def test_each_operation_gives_excels_result(self):
        import data_diff
        from yc import excel

        with open(FIXTURE, encoding="utf-8") as fh:
            cases = json.load(fh)
        ws = excel.ActiveSheet
        bad, good = [], []
        for n, c in enumerate(cases):
            got = json.loads(json.dumps(data_diff.one(ws, c["section"], c["q"], None)))
            ok = data_diff.same(c["r"], got)
            if not ok and not c.get("known"):
                bad.append((n, c["section"], c["q"], c["r"], got))
            elif ok and c.get("known"):
                good.append(n)
        if os.environ.get("YC_DATA_MARK") == "1":
            for n, *_ in bad:
                cases[n]["known"] = 1
            for n in good:
                del cases[n]["known"]
            data_diff.save_cases(FIXTURE, cases)
            print(len(bad), "marked known,", len(good), "no longer")
            return
        self.assertEqual([], [f"{n} {s}: {json.dumps(q)[:160]} excel {json.dumps(e)[:200]} yc {json.dumps(g)[:200]}" for n, s, q, e, g in bad][:10],
                         f"{len(bad)} of {len(cases)} differ from Excel")
        self.assertEqual([], good, "known cases that match now: run with YC_DATA_MARK=1")


if __name__ == "__main__":
    unittest.main()
