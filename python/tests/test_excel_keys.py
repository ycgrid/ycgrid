# SPDX-License-Identifier: Apache-2.0
"""Key sequences measured in Excel 16 (tests/data/excel_keys_measured.json, scripts/key_diff.py), replayed in a hidden
YCGrid: the cells, the selection, the active cell, the hidden lines and the AutoFilter after the last key are Excel's.

A case marked "known" in the file is one YCGrid doesn't match yet (most are corners: circular references, the order of
areas, a selection's corner remembered across entries); it must not start to fail silently the other way round, so a
known case that matches is reported too. YC_KEYS_MARK=1 writes the marks again after a fixture was made."""
import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe")
FIXTURE = os.path.join(ROOT, "tests", "data", "excel_keys_measured.json")
SHARDS = 8


@unittest.skipUnless(os.path.exists(EXE), "ycgrid.exe is not built")
class _Keys:
    shard = 0

    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en", size=(1400, 900))
        yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.kill()
        cls.proc.wait(60)  # a hidden YCGrid that held a large workbook takes its time to go on a loaded machine

    def test_the_keys_do_what_excel_does(self):
        import key_diff
        with open(FIXTURE, encoding="utf-8") as fh:
            cases = json.load(fh)
        mark = os.environ.get("YC_KEYS_MARK") == "1"
        bad, good = [], []
        for n, c in enumerate(cases):
            if n % SHARDS != self.shard:
                continue
            got = key_diff.replay(c, last_only=True)[-1]
            why = key_diff.differences(c, got)
            if why and got.get("note", "").startswith("dialog"):
                why = ["a dialog: " + got["note"]]
            if why and not c.get("known"):
                # once more, alone: a key that waits for a timer (a double press) can come a frame late under load
                why = key_diff.differences(c, key_diff.replay(c, last_only=True)[-1])
            if why and not c.get("known"):
                bad.append((n, why))
            elif not why and c.get("known"):
                good.append(n)
        if mark:
            with open(FIXTURE + f".marks{self.shard}", "w", encoding="utf-8") as fh:
                json.dump({"bad": [n for n, _ in bad], "good": good}, fh)
            return
        text = "\n".join(f"#{n} {cases[n]['sheet']} {cases[n]['start']} {','.join(cases[n]['ops'])}\n    " + "; ".join(w)[:300] for n, w in bad[:12])
        self.assertFalse(bad, f"{len(bad)} measured key sequences differ from Excel's:\n{text}")
        self.assertFalse(good, f"known differences that match now, take their mark off: {good[:20]}")


class Keys0(_Keys, unittest.TestCase):
    shard = 0


class Keys1(_Keys, unittest.TestCase):
    shard = 1


class Keys2(_Keys, unittest.TestCase):
    shard = 2


class Keys3(_Keys, unittest.TestCase):
    shard = 3


class Keys4(_Keys, unittest.TestCase):
    shard = 4


class Keys5(_Keys, unittest.TestCase):
    shard = 5


class Keys6(_Keys, unittest.TestCase):
    shard = 6


class Keys7(_Keys, unittest.TestCase):
    shard = 7


if __name__ == "__main__":
    unittest.main()
