#!/usr/bin/env python3
"""Tests for csv_to_json.py — run with:  python -m unittest -v test_csv_to_json

Covers the --limit / --offset window feature, the blank-row fix, and
regression checks for conversion, delimiter detection, and type inference.
Standard library only.
"""

import io
import json
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import csv_to_json  # noqa: E402

SAMPLE = "name,age,active\nAda,36,true\nGrace,28,false\nAlan,41,true\nMarie,33,false\n"


def run_cli(*argv):
    """Run the tool as a subprocess; return (exit_code, stdout, stderr)."""
    proc = subprocess.run(
        [sys.executable, str(Path(__file__).resolve().parent / "csv_to_json.py"),
         *argv],
        capture_output=True, text=True, timeout=30,
    )
    return proc.returncode, proc.stdout, proc.stderr


class WindowTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.csv = Path(self.tmp.name) / "data.csv"
        self.csv.write_text(SAMPLE, encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, *extra):
        code, out, err = run_cli(str(self.csv), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def test_limit(self):
        rows = self._convert("--limit", "2")
        self.assertEqual([r["name"] for r in rows], ["Ada", "Grace"])

    def test_offset(self):
        rows = self._convert("--offset", "2")
        self.assertEqual([r["name"] for r in rows], ["Alan", "Marie"])

    def test_limit_and_offset_combined(self):
        rows = self._convert("--offset", "1", "--limit", "2")
        self.assertEqual([r["name"] for r in rows], ["Grace", "Alan"])

    def test_limit_zero(self):
        self.assertEqual(self._convert("--limit", "0"), [])

    def test_offset_past_end(self):
        self.assertEqual(self._convert("--offset", "99"), [])

    def test_limit_beyond_rows(self):
        rows = self._convert("--limit", "100")
        self.assertEqual(len(rows), 4)

    def test_no_window_is_full_file(self):
        self.assertEqual(len(self._convert()), 4)

    def test_window_applies_to_csv(self):
        data = json.loads(
            json.dumps([{"a": i} for i in range(5)])
        )
        jf = Path(self.tmp.name) / "data.json"
        jf.write_text(json.dumps(data), encoding="utf-8")
        code, out, err = run_cli(str(jf), "--to-csv", "--offset", "2", "--limit", "2")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["a", "2", "3"])

    def test_negative_limit_rejected(self):
        code, _, err = run_cli(str(self.csv), "--limit", "-1")
        self.assertEqual(code, 2)
        self.assertIn("--limit must be 0 or greater", err)

    def test_negative_offset_rejected(self):
        code, _, err = run_cli(str(self.csv), "--offset", "-5")
        self.assertEqual(code, 2)
        self.assertIn("--offset must be 0 or greater", err)

    def test_non_integer_limit_rejected(self):
        code, _, err = run_cli(str(self.csv), "--limit", "abc")
        self.assertEqual(code, 2)
        self.assertIn("invalid int value", err)


class BlankRowTests(unittest.TestCase):
    def test_delimiter_only_line_skipped(self):
        rows = csv_to_json.read_csv(_write("a,b\n1,2\n,\n3,4\n"), None, True)
        self.assertEqual(rows, [{"a": 1, "b": 2}, {"a": 3, "b": 4}])

    def test_whitespace_only_line_skipped(self):
        rows = csv_to_json.read_csv(_write("a,b\n1,2\n   \n3,4\n"), None, True)
        self.assertEqual(rows, [{"a": 1, "b": 2}, {"a": 3, "b": 4}])

    def test_truly_empty_line_skipped(self):
        rows = csv_to_json.read_csv(_write("a,b\n1,2\n\n3,4\n"), None, True)
        self.assertEqual(rows, [{"a": 1, "b": 2}, {"a": 3, "b": 4}])

    def test_blank_row_skipped_with_no_infer(self):
        rows = csv_to_json.read_csv(_write("a,b\n1,2\n,\n3,4\n"), None, False)
        self.assertEqual(rows, [{"a": "1", "b": "2"}, {"a": "3", "b": "4"}])

    def test_row_with_only_some_empty_fields_kept(self):
        rows = csv_to_json.read_csv(_write("a,b\n,2\n0,0\n"), None, True)
        self.assertEqual(rows, [{"a": None, "b": 2}, {"a": 0, "b": 0}])

    def test_semicolon_blank_row_skipped(self):
        rows = csv_to_json.read_csv(_write("a;b\n1;2\n;\n3;4\n"), None, True)
        self.assertEqual(rows, [{"a": 1, "b": 2}, {"a": 3, "b": 4}])


def _write(text):
    path = Path(tempfile.mktemp(suffix=".csv"))
    path.write_text(text, encoding="utf-8")
    return path


class RegressionTests(unittest.TestCase):
    def test_basic_conversion_and_inference(self):
        rows = csv_to_json.read_csv(
            _write("name,age,active,score,note\nAda,36,true,9.5,\"loves, commas\"\nGrace,,false,8,\"\"\n"),
            None, True)
        self.assertEqual(rows[0], {"name": "Ada", "age": 36, "active": True,
                                   "score": 9.5, "note": "loves, commas"})
        self.assertEqual(rows[1], {"name": "Grace", "age": None, "active": False,
                                   "score": 8, "note": None})

    def test_nan_inf_stay_strings(self):
        rows = csv_to_json.read_csv(_write("x\nnan\ninf\n-Infinity\n1_000\n1e999\n"),
                                    None, True)
        self.assertEqual([r["x"] for r in rows],
                         ["nan", "inf", "-Infinity", "1_000", "1e999"])

    def test_semicolon_delimiter_detected(self):
        rows = csv_to_json.read_csv(
            _write("name;note\nAda;\"loves, commas\"\nBob;\"hi; there\"\n"), None, True)
        self.assertEqual(rows[0]["note"], "loves, commas")
        self.assertEqual(rows[1]["note"], "hi; there")

    def test_no_infer_keeps_strings(self):
        rows = csv_to_json.read_csv(_write("zip\n007\n"), None, False)
        self.assertEqual(rows, [{"zip": "007"}])

    def test_json_output_is_valid_json(self):
        rows = csv_to_json.read_csv(_write(SAMPLE), None, True)
        buf = io.StringIO()
        with redirect_stdout(buf):
            csv_to_json.write_json(rows, None, 2)
        self.assertEqual(json.loads(buf.getvalue()), rows)

    def test_round_trip(self):
        rows = csv_to_json.read_csv(_write(SAMPLE), None, True)
        buf = io.StringIO()
        csv_to_json._dump_csv(rows, ["name", "age", "active"], ",", buf)
        self.assertEqual(buf.getvalue().splitlines(),
                         ["name,age,active", "Ada,36,true", "Grace,28,false",
                          "Alan,41,true", "Marie,33,false"])

    def test_duplicate_header_rejected(self):
        with self.assertRaises(csv_to_json.ConversionError):
            csv_to_json.read_csv(_write("a,a\n1,2\n"), None, True)

    def test_extra_fields_rejected(self):
        with self.assertRaises(csv_to_json.ConversionError):
            csv_to_json.read_csv(_write("a,b\n1,2,3\n"), None, True)

    def test_apply_window_unit(self):
        rows = [{"n": i} for i in range(5)]
        self.assertEqual(csv_to_json.apply_window(rows, 0, None), rows)
        self.assertEqual(csv_to_json.apply_window(rows, 2, 2),
                         [{"n": 2}, {"n": 3}])
        self.assertEqual(csv_to_json.apply_window(rows, 5, None), [])


if __name__ == "__main__":
    unittest.main()
