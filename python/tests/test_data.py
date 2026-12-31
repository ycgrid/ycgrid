# SPDX-License-Identifier: Apache-2.0
"""yc.data: column frames, formats and table-like inputs (no YCGrid needed)."""
import datetime as dt
import os
import struct
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from yc import data  # noqa: E402


def decode(frame: bytes):
    """A Python reader of the frame format (the C++ decoder is engine/bind.cpp)."""
    magic, ver, op, ncols, nrows, key, name_off, name_len, _, sent, total = data._HDR.unpack_from(frame, 0)
    assert magic == data._MAGIC and ver == 1 and total == len(frame) and total % 8 == 0
    table = frame[name_off:name_off + name_len].decode()
    cols = {}
    for i in range(ncols):
        n_off, n_len, t, v_off, v_len, o_off, valid = data._DESC.unpack_from(frame, data._HDR.size + i * data._DESC.size)
        name = frame[n_off:n_off + n_len].decode()
        assert v_off % 8 == 0 and (o_off % 8 == 0) and (valid % 8 == 0)
        ok = [True] * nrows if not valid else [(frame[valid + j // 8] >> (j % 8)) & 1 == 1 for j in range(nrows)]
        if t == data._F64:
            vals = list(struct.unpack_from(f"<{nrows}d", frame, v_off))
        elif t == data._I64:
            vals = list(struct.unpack_from(f"<{nrows}q", frame, v_off))
        elif t == data._BOOL:
            vals = [bool((frame[v_off + j // 8] >> (j % 8)) & 1) for j in range(nrows)]
        elif t == data._UTF8:
            offs = struct.unpack_from(f"<{nrows + 1}i", frame, o_off)
            vals = [frame[v_off + offs[j]:v_off + offs[j + 1]].decode() for j in range(nrows)]
        else:
            vals = [None] * nrows
        cols[name] = (t, [v if k else None for v, k in zip(vals, ok)])
    return table, op, key, sent, cols


class FrameTest(unittest.TestCase):
    def test_lists(self):
        frame, dates = data.encode_frame("Chain", data.UPSERT, ["k", "bid", "ok", "note", "when", "empty"],
                                         [[23000, 23100], [1.5, None], [True, False], ["a", "中"],
                                          [dt.datetime(2026, 1, 2, 12), None], [None, None]], key_col=0, sent_ns=42)
        table, op, key, sent, cols = decode(frame)
        self.assertEqual((table, op, key, sent), ("Chain", data.UPSERT, 0, 42))
        self.assertEqual(cols["k"][1], [23000, 23100])
        self.assertEqual(cols["bid"][1][0], 1.5)
        self.assertIsNone(cols["bid"][1][1])
        self.assertEqual(cols["ok"], (data._BOOL, [True, False]))
        self.assertEqual(cols["note"], (data._UTF8, ["a", "中"]))
        self.assertAlmostEqual(cols["when"][1][0], 46024.5)
        self.assertEqual(cols["empty"][0], data._NULL)
        self.assertEqual(dates, [False, False, False, False, True, False])

    def test_numpy_and_pandas(self):
        try:
            import numpy as np
            import pandas as pd
        except ImportError:
            self.skipTest("numpy / pandas not installed")
        df = pd.DataFrame({"strike": np.array([1, 2, 3], dtype=np.int32), "iv": [0.2, np.nan, 0.3], "flag": [True, False, True],
                           "sym": ["A", None, "C"], "t": pd.to_datetime(["2026-01-02", "2026-01-03", None])})
        names, cols = data._columns(df)
        self.assertEqual(names, ["strike", "iv", "flag", "sym", "t"])
        frame, dates = data.encode_frame("T", data.REPLACE, names, cols)
        _, _, key, _, out = decode(frame)
        self.assertEqual(key, 0xFFFFFFFF)
        self.assertEqual(out["strike"], (data._I64, [1, 2, 3]))
        self.assertTrue(out["iv"][1][1] != out["iv"][1][1])  # NaN = missing
        self.assertEqual(out["flag"][1], [True, False, True])
        self.assertEqual(out["sym"][1], ["A", None, "C"])
        self.assertAlmostEqual(out["t"][1][0], 46024.0)
        self.assertEqual(dates[4], True)
        # a dict of numpy columns, a list of dicts
        self.assertEqual(data._columns({"a": np.arange(3)})[0], ["a"])
        self.assertEqual(data._columns([{"a": 1}, {"a": 2, "b": 3}]), (["a", "b"], [[1, 2], [None, 3]]))

    def test_a_time_zones_column_keeps_its_own_clock(self):
        """Times with a time zone reach a bound table as that zone's wall-clock time, as they reach a Data View. They
        arrived as UTC: 09:30 in Taipei showed 01:30."""
        try:
            import pandas as pd
        except ImportError:
            self.skipTest("numpy / pandas not installed")
        times = pd.to_datetime(["2026-01-02 09:30", "2026-01-02 13:30"]).tz_localize("Asia/Taipei")
        for df in (pd.DataFrame({"t": times, "px": [1.5, 2.5]}), pd.DataFrame({"px": [1.5, 2.5]}, index=pd.Index(times, name="t"))):
            names, cols = data._columns(df)
            frame, dates = data.encode_frame("T", data.REPLACE, names, cols)
            out = decode(frame)[4]
            self.assertAlmostEqual(out["t"][1][0], 46024 + 9.5 / 24, places=9)
            self.assertAlmostEqual(out["t"][1][1], 46024 + 13.5 / 24, places=9)
            self.assertTrue(dates[names.index("t")])

    def test_lengths_must_match(self):
        with self.assertRaises(data.YcError):
            data.encode_frame("T", data.UPSERT, ["a", "b"], [[1, 2], [1]])


class FormatTest(unittest.TestCase):
    def test_decode_frame(self):
        frame, _ = data.encode_frame("T", data.REPLACE, ["n", "s", "b", "d"],
                                     [[1.5, None, 3.0], ["x", None, "中"], [True, False, None], [46024.5, 46025.0, None]])
        table, cols = data.decode_frame(frame, [False, False, False, True])
        self.assertEqual(table, "T")
        self.assertEqual(cols["s"], ["x", None, "中"])
        try:
            import numpy as np
        except ImportError:
            self.assertEqual(cols["n"], [1.5, None, 3.0])
            return
        self.assertEqual(cols["n"][0], 1.5)
        self.assertTrue(np.isnan(cols["n"][1]))
        self.assertEqual(list(cols["b"]), [True, False, None])
        self.assertEqual(cols["d"][0], np.datetime64("2026-01-02T12:00:00.000"))
        self.assertTrue(np.isnat(cols["d"][2]))

    def test_specs(self):
        self.assertEqual(data.number_format("pct"), "0.00%")
        self.assertEqual(data.number_format("pct1"), "0.0%")
        self.assertEqual(data.number_format("bp"), '[mul=10000]0.0" bp"')
        self.assertEqual(data.number_format("bp2"), '[mul=10000]0.00" bp"')
        self.assertEqual(data.number_format({"tick": 0.05}), "#,##0.00")
        self.assertEqual(data.number_format({"tick": 1}), "#,##0")
        self.assertEqual(data.number_format({"tick": 0.00001}), "#,##0.00000")  # repr is "1e-05"
        self.assertEqual(data.number_format({"max_hz": 4}), "")
        self.assertEqual(data.number_format({"format": "pct1", "max_hz": 2}), "0.0%")
        self.assertEqual(data._column_defs(["bid"], {"bid": {"max_hz": 4}}, None, ()), [{"name": "bid", "number_format": "", "max_hz": 4}])
        with self.assertRaises(Exception):
            data.number_format({"tik": 0.05})
        self.assertEqual(data.number_format({"decimals": 3, "thousands": False}), "0.000")
        self.assertEqual(data.number_format("price4"), "#,##0.0000")
        self.assertEqual(data.number_format("0.000"), "0.000")
        defs = data._column_defs(["bid", "ask", "t"], {"bid": {"tick": 0.5}}, ["bid"], {"t"})
        self.assertEqual(defs[0]["number_format"], "#,##0.0")
        self.assertEqual(defs[0]["flash"], 1)
        self.assertEqual(defs[1]["number_format"], "yyyy-mm-dd hh:mm:ss")
        self.assertEqual(data._color("#2e7d32"), 0xFF2E7D32)
        self.assertEqual(data._color(255), 0xFFFF0000)


class SyncTest(unittest.TestCase):
    """BoundTable.sync: only the difference against the previous snapshot is sent."""

    def make(self):
        sent = []

        class T(data.BoundTable):
            def _send(self, op, d, wait):
                sent.append((op, {k: list(v.tolist() if hasattr(v, "tolist") else v) for k, v in d.items()}))

        return T("Pos", key="sym"), sent

    def test_diff(self):
        t, sent = self.make()
        r = t.sync({"sym": ["A", "B", "C"], "qty": [1, 2, 3], "px": [10.0, float("nan"), 30.0]})
        self.assertEqual((sent[0][0], r["added"]), (data.REPLACE, 3))
        sent.clear()
        # nothing changed (NaN equals NaN): nothing is sent
        r = t.sync({"sym": ["A", "B", "C"], "qty": [1, 2, 3], "px": [10.0, float("nan"), 30.0]})
        self.assertEqual(sent, [])
        self.assertEqual(r, {"added": 0, "changed": 0, "removed": 0, "cells": 0})
        # B's qty changes, C is gone, D is new; rows may come in any order
        r = t.sync({"sym": ["D", "B", "A"], "qty": [7, 5, 1], "px": [1.0, float("nan"), 10.0]})
        self.assertEqual(r, {"added": 1, "changed": 1, "removed": 1, "cells": 2 + 3 + 1})
        self.assertEqual(sent[0], (data.UPSERT, {"sym": ["B"], "qty": [5]}))
        self.assertEqual(sent[1], (data.UPSERT, {"sym": ["D"], "qty": [7], "px": [1.0]}))
        self.assertEqual(sent[2], (data.DELETE, {"sym": ["C"]}))
        sent.clear()
        # keep rows that are missing from a partial snapshot
        r = t.sync({"sym": ["A"], "qty": [2], "px": [10.0]}, delete_missing=False)
        self.assertEqual(r["removed"], 0)
        self.assertEqual(sent, [(data.UPSERT, {"sym": ["A"], "qty": [2]})])

    def test_needs_key(self):
        t, _ = self.make()
        with self.assertRaises(Exception):
            t.sync({"qty": [1]})


class ColumnFilesTest(unittest.TestCase):
    """save_columns: the .npy files a Data View and plot_files read, from pandas, pyarrow-like tables and dicts."""

    def setUp(self):
        import tempfile

        tmp = tempfile.TemporaryDirectory()  # a folder of the test's own: the default one is the caller's to delete
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name

    def test_pandas_and_arrow_tables(self):
        import numpy as np
        import pandas as pd

        df = pd.DataFrame({"t": pd.date_range("2026-01-01", periods=3, freq="min"), "px": [1.5, 2.5, 3.5],
                           "side": ["B", "S", "B"], "n": [1, 2, 3]})
        files = data.save_columns(df, os.path.join(self.dir, "a"))
        self.assertEqual(list(files), ["t", "px", "side", "n"])
        self.assertEqual(np.load(files["t"]).dtype, np.dtype("datetime64[ns]"))
        self.assertEqual(list(np.load(files["side"])), ["B", "S", "B"])

        class Column:  # what pyarrow's ChunkedArray offers here
            def __init__(self, values):
                self.values = values

            def to_numpy(self):
                return np.asarray(self.values)

        class ArrowTable:  # duck-typed pyarrow.Table (pyarrow isn't in YCGrid's runtime)
            column_names = ["px", "side"]

            def column(self, name):
                return Column(df[name].tolist())

        files = data.save_columns(ArrowTable(), os.path.join(self.dir, "b"))
        self.assertEqual(list(files), ["px", "side"])
        self.assertEqual(list(np.load(files["px"])), [1.5, 2.5, 3.5])
        self.assertEqual(list(np.load(files["side"])), ["B", "S", "B"])

    def test_text_is_made_once_a_distinct_value_and_missing_values_are_blank(self):
        # a str() a row made fifty million B / S the slowest column to write; None and NaN were "None" and "nan"
        import numpy as np
        import pandas as pd

        files = data.save_columns(pd.DataFrame({"side": ["B", None, "S", float("nan"), "B"]}), self.dir)
        self.assertEqual(list(np.load(files["side"])), ["B", "", "S", "", "B"])

    def test_small_dtypes_and_bytes_stay_as_they_are(self):
        # bytes columns (dtype S) were turned into float64 and failed; YCGrid reads them, and 1- and 2-byte numbers, as they are
        import numpy as np

        cols = {"s": np.array([b"ab", b"c"]), "i2": np.array([1, 2], dtype=np.int16), "f2": np.array([0.5, 1], dtype=np.float16)}
        files = data.save_columns(cols, self.dir)
        self.assertEqual(np.load(files["s"]).dtype.kind, "S")
        self.assertEqual(np.load(files["i2"]).dtype, np.dtype("int16"))
        self.assertEqual(np.load(files["f2"]).dtype, np.dtype("float16"))


class ViewColumnsTest(unittest.TestCase):
    """yc.data.view hands the columns to YCGrid through shared memory in their own types (a file a call left 1.3 GB in
    the temporary folder for 50 million rows, agent report 2026-12-20): what YCGrid reads, decoded the way it reads it."""

    def setUp(self):
        import tempfile
        from unittest import mock

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = tmp.name
        p = mock.patch("tempfile.tempdir", self.tmp)  # nothing may be written there
        p.start()
        self.addCleanup(p.stop)

    def open(self, frame, fail=False, keep=()):
        """view(frame) against a fake YCGrid that reads the shared memory as YCGrid does; returns {name: (type, values, tick_ns)}"""
        import mmap
        from unittest import mock

        import numpy as np

        got = {}
        types = {"i1": np.int8, "i2": np.int16, "i4": np.int32, "i8": np.int64, "u1": np.uint8, "u2": np.uint16, "u4": np.uint32,
                 "u8": np.uint64, "f4": np.float32, "f8": np.float64, "b1": np.uint8, "time": np.int64}

        class Conn:
            def request(_, method, params):
                self.assertEqual(method, "dataview.open")
                mm = mmap.mmap(-1, params["size"], tagname=params["shm"])
                try:
                    for d in params["columns"]:
                        n, t = d["rows"], d["type"]
                        self.assertEqual(d["offset"] % 64, 0)
                        if t == "dict":
                            codes = np.frombuffer(mm, np.int32, n, d["offset"]).tolist()
                            offs = np.frombuffer(mm, np.uint64, d["dict_count"] + 1, d["dict_offsets"]).tolist()
                            text = bytes(mm[d["dict_data"]:d["dict_data"] + d["dict_bytes"]])
                            words = [text[offs[i]:offs[i + 1]].decode("utf-8") for i in range(d["dict_count"])]
                            vals = [None if k < 0 else words[k] for k in codes]
                        else:
                            vals = np.frombuffer(mm, types[t], n, d["offset"]).tolist()
                            if "valid" in d:
                                bits = np.unpackbits(np.frombuffer(mm, np.uint8, (n + 7) // 8, d["valid"]), bitorder="little")[:n]
                                vals = [v if b else None for v, b in zip(vals, bits)]
                        got[d["name"]] = (t, vals, d.get("tick_ns"))
                finally:
                    mm.close()
                if fail:
                    raise data.YcError("E_APP", "px: bad")
                return 7

        with mock.patch.object(data, "_conn", lambda: Conn()):
            v = data.view(frame, title="t")
        self.assertEqual(v.id, 7)
        self.assertEqual([f for f in os.listdir(self.tmp) if f not in keep], [])  # no file written
        return got

    def test_pandas_columns_in_their_own_types_missing_values_blank(self):
        import numpy as np
        import pandas as pd

        df = pd.DataFrame({
            "px": [1.5, np.nan, 3.25],
            "qty": np.array([1, 2, 3], dtype=np.int32),
            "n": pd.array([1, None, 3], dtype="Int64"),
            "ok": [True, False, True],
            "t": pd.to_datetime(["2026-01-02 08:45:00.123", None, "2026-01-02 08:45:01.000"]),
            "tz": pd.to_datetime(["2026-01-02 00:45", "2026-01-02 01:00", "2026-01-02 01:15"]).tz_localize("UTC").tz_convert("Asia/Taipei"),
            "side": ["B", None, "S"],
            "cat": pd.Categorical(["x", None, "y"]),
            "s": pd.array(["a", None, "a"], dtype="string"),
            "f2": np.array([0.5, 1, 2], dtype=np.float16),
        })
        got = self.open(df)
        self.assertEqual(got["px"][0], "f8")
        self.assertTrue(np.isnan(got["px"][1][1]))
        self.assertEqual(got["qty"], ("i4", [1, 2, 3], None))
        self.assertEqual(got["n"], ("i8", [1, None, 3], None))
        self.assertEqual(got["ok"], ("b1", [1, 0, 1], None))
        def ns(text):
            return int(np.datetime64(text, "ns").astype(np.int64))

        t, vals, tick = got["t"]  # in the column's own unit (pandas 2 may keep microseconds)
        self.assertEqual(t, "time")
        self.assertEqual(vals[0] * tick, ns("2026-01-02T08:45:00.123"))
        self.assertEqual(vals[1], np.iinfo(np.int64).min)  # NaT
        # a time zone's column: the wall-clock time in its own zone (00:45 UTC is 08:45 in Taipei)
        self.assertEqual(got["tz"][1][0] * got["tz"][2], ns("2026-01-02T08:45"))
        self.assertEqual(got["side"], ("dict", ["B", None, "S"], None))
        self.assertEqual(got["cat"], ("dict", ["x", None, "y"], None))
        self.assertEqual(got["s"], ("dict", ["a", None, "a"], None))
        self.assertEqual(got["f2"], ("f4", [0.5, 1.0, 2.0], None))

    def test_dicts_lists_and_repeated_names(self):
        import pandas as pd

        got = self.open({"a": [1, 2], "b": ["x", "y"], "d": [dt.datetime(2026, 1, 2, 8, 45), None]})
        self.assertEqual(got["a"][0], "i8")
        self.assertEqual(got["b"], ("dict", ["x", "y"], None))
        self.assertEqual(got["d"][0], "time")
        df = pd.DataFrame([[1, 2]], columns=["x", "x"])  # names may repeat in pandas
        self.open(df)

    def test_a_failed_open_and_unequal_lengths(self):
        with self.assertRaises(data.YcError):
            self.open({"px": [1.5, 2.5]}, fail=True)
        self.assertEqual(os.listdir(self.tmp), [])
        with self.assertRaises(data.YcError):
            data._view_columns({"a": [1, 2], "b": [1]})

    def test_npy_files_are_handed_over_as_paths(self):
        from unittest import mock

        sent = []

        class Conn:
            def request(_, method, params):
                sent.append(params)
                return 3

        files = data.save_columns({"px": [1.5, 2.5]}, os.path.join(self.tmp, "mine"))
        with mock.patch.object(data, "_conn", lambda: Conn()):
            data.view(files)
        self.assertEqual(sent[0]["columns"], [{"name": "px", "path": os.path.abspath(files["px"])}])
        self.assertTrue(os.path.exists(files["px"]))  # the caller's files stay

    @unittest.skipUnless(data._arrow()[0] is not None, "pyarrow isn't installed")
    def test_arrow_columns(self):
        import pyarrow as pa

        t = pa.table({"i": pa.array([1, None, 3], pa.int16()), "s": pa.array(["B", None, "S"]),
                      "d": pa.array(["x", "y", "x"]).dictionary_encode(), "b": pa.array([True, None, False])})
        got = self.open(t)
        self.assertEqual(got["i"], ("i2", [1, None, 3], None))
        self.assertEqual(got["s"], ("dict", ["B", None, "S"], None))
        self.assertEqual(got["d"], ("dict", ["x", "y", "x"], None))
        self.assertEqual(got["b"], ("b1", [1, None, 0], None))
        # a Feather file read through Arrow (memory mapped), and a timestamp with a time zone as its wall-clock time
        import pyarrow.feather as feather

        path = os.path.join(self.tmp, "t.feather")
        feather.write_feather(pa.table({"x": pa.array([1.5, None]), "t": pa.array([1767314700000, None], pa.timestamp("ms", tz="Asia/Taipei"))}), path)
        got = self.open(path, keep=("t.feather",))
        self.assertEqual(got["x"][0], "f8")
        self.assertIsNone(got["x"][1][1])  # an Arrow null: missing through the validity bitmap
        self.assertEqual(got["t"][0], "time")
        self.assertEqual(got["t"][1][0] * got["t"][2], 1767343500000 * 1_000_000)  # 00:45 UTC is 08:45 in Taipei
        os.remove(path)

    @unittest.skipUnless(__import__("importlib").util.find_spec("polars") is not None, "polars isn't installed")
    def test_polars_columns(self):
        import polars as pl

        got = self.open(pl.DataFrame({"i": [1, None, 3], "s": ["B", None, "S"], "c": pl.Series(["x", "y", "x"], dtype=pl.Categorical)}))
        self.assertEqual(got["i"], ("i8", [1, None, 3], None))
        self.assertEqual(got["s"], ("dict", ["B", None, "S"], None))
        self.assertEqual(got["c"], ("dict", ["x", "y", "x"], None))


if __name__ == "__main__":
    unittest.main()
