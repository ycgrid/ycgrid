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


if __name__ == "__main__":
    unittest.main()
