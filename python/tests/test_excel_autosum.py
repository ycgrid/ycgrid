# SPDX-License-Identifier: Apache-2.0
"""AutoSum over selections whose total column mixes numbers, texts, blanks, references and SUMs, measured in Excel 16
(tests/data/excel_autosum_measured.json, scripts/autosum_diff.py) and replayed in a hidden YCGrid: the cells it writes are
Excel's. A case marked "known" is one YCGrid doesn't match yet (columns made of SUMs of several areas, of rows and of
references, docs/excel-parity-backlog.md); a known case that matches is reported too, so its mark comes off."""
import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")
FIXTURE = os.path.join(ROOT, "tests", "data", "excel_autosum_measured.json")
PRESSES = os.path.join(ROOT, "tests", "data", "excel_autosum_presses_measured.json")


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class AutoSumTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(60)

    def test_autosum_writes_what_excel_writes(self):
        import autosum_diff
        with open(FIXTURE, encoding="utf-8") as fh:
            cases = json.load(fh)
        bad, good = [], []
        for n, c in enumerate(cases):
            got = autosum_diff.replay(c["lay"], c["sel"])["got"]
            if got != c["got"] and not c.get("known"):
                bad.append(f"#{n} {c['sel']} {' '.join(c['lay'])}: excel {c['got']} yc {got}")
            elif got == c["got"] and c.get("known"):
                good.append(n)
        self.assertFalse(bad, f"{len(bad)} measured AutoSums differ from Excel's:\n" + "\n".join(bad[:12]))
        self.assertFalse(good, f"known differences that match now, take their mark off: {good[:20]}")

    def test_the_buttons_functions_one_after_another_write_what_excel_writes(self):
        # Average twice over B2:B6 is a second =AVERAGE(B2:B6) under the first in Excel 16, where YCGrid took its own
        # AVERAGE for a total to redo, as Sum does with a SUM (feature walk f4-18, measured by scripts/autosum_presses.py)
        import autosum_presses
        with open(PRESSES, encoding="utf-8") as fh:
            cases = json.load(fh)
        bad, good = [], []
        for n, c in enumerate(cases):
            got = autosum_presses.replay(c["sheet"], c["steps"])
            if c["sheet"] == "table":  # what is written; the hidden Excel's Enter in a table didn't move on
                got, c["rec"] = ([{"got": x["got"]} for x in rec] for rec in (got, c["rec"]))
            if got != c["rec"] and not c.get("known"):
                bad.append(f"#{n} {c['sheet']} {c['steps']}: excel {c['rec'][-1]} yc {got[-1]}")
            elif got == c["rec"] and c.get("known"):
                good.append(n)
        self.assertFalse(bad, f"{len(bad)} of {len(cases)} measured sequences differ from Excel's:\n" + "\n".join(bad[:12]))
        self.assertFalse(good, f"known differences that match now, take their mark off: {good[:20]}")


if __name__ == "__main__":
    unittest.main()
