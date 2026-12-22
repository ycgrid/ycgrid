# SPDX-License-Identifier: Apache-2.0
"""Commands over more cells than a cap once allowed, as a person runs them: each did nothing past it, without a word (feature
walk f37, 2026-12-22). Every test fails without its fix.

Run: python -m unittest tests.test_live_limits (with the bundled Python).
"""
from __future__ import annotations

import os
import sys
import time
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import yc  # noqa: E402

EXE = os.environ.get("YCGRID_EXE") or os.path.join(os.path.dirname(__file__), "..", "..", "dist_release", "ycgrid.exe")


class LimitsTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.proc = yc.launch(hidden=True, exe=EXE, lang="en")
        cls.conn = yc.connect(target=cls.proc.pid)

    @classmethod
    def tearDownClass(cls):
        cls.proc.terminate()
        cls.proc.wait(10)

    def setUp(self):
        from yc import excel

        self.ws = excel.Worksheets.Add()
        self.ws.Activate()

    def command(self, name):
        from yc import ui

        ui.command(name)
        self.conn.request("ui.input", {"script": "w:6", "timeout_ms": 60000}, timeout=80)
        time.sleep(0.2)

    def test_decrease_indent_takes_back_a_whole_column_and_rows(self):
        for where, cell in (("A:A", "A9"), ("20:119", "C30")):
            self.ws.Range(where).Select()
            self.command("IndentIncrease")
            self.assertEqual(self.ws.Range(cell).IndentLevel, 1, where)
            self.command("IndentDecrease")
            self.assertEqual(self.ws.Range(cell).IndentLevel, 0, where)
        # cells of which one isn't indented stay as they are, as in Excel
        self.ws.Range("B:B").Select()
        self.command("IndentIncrease")
        self.ws.Range("B:C").Select()
        self.command("IndentDecrease")
        self.assertEqual(self.ws.Range("B9").IndentLevel, 1)

    def test_a_format_of_a_million_rows_of_25_columns(self):
        self.ws.Range("B2:Z1000001").Select()
        self.command("Bold")
        self.assertTrue(self.ws.Range("C500").Font.Bold)
        self.assertTrue(self.ws.Range("Z1000001").Font.Bold)
        self.assertFalse(self.ws.Range("B1000002").Font.Bold)
        self.ws.Range("B2:Z1000001").NumberFormat = "0.00"
        self.assertEqual(self.ws.Range("C500").NumberFormat, "0.00")
        self.ws.Cells.Clear()


if __name__ == "__main__":
    unittest.main()
