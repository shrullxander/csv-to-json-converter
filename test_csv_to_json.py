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

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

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


class NestedTests(unittest.TestCase):
    def test_basic_nesting(self):
        rows = csv_to_json.read_csv(
            _write("user.name,user.age,city\nAda,36,Paris\n"), None, True)
        self.assertEqual(csv_to_json.nest_rows(rows),
                         [{"user": {"name": "Ada", "age": 36},
                           "city": "Paris"}])

    def test_deep_nesting(self):
        rows = csv_to_json.read_csv(
            _write("a.b.c,a.b.d,a.x\n1,2,3\n"), None, True)
        self.assertEqual(csv_to_json.nest_rows(rows),
                         [{"a": {"b": {"c": 1, "d": 2}, "x": 3}}])

    def test_nested_with_no_infer_keeps_strings(self):
        rows = csv_to_json.read_csv(
            _write("user.age\n36\n"), None, False)
        self.assertEqual(csv_to_json.nest_rows(rows),
                         [{"user": {"age": "36"}}])

    def test_conflict_scalar_then_object(self):
        rows = csv_to_json.read_csv(_write("a,a.b\n1,2\n"), None, True)
        with self.assertRaisesRegex(csv_to_json.ConversionError,
                                    "conflicting nested keys"):
            csv_to_json.nest_rows(rows)

    def test_conflict_object_then_scalar(self):
        rows = csv_to_json.read_csv(_write("a.b,a\n2,1\n"), None, True)
        with self.assertRaisesRegex(csv_to_json.ConversionError,
                                    "conflicting nested keys"):
            csv_to_json.nest_rows(rows)

    def test_conflict_leaf_is_object(self):
        rows = csv_to_json.read_csv(_write("a.b.c,a.b\n1,2\n"), None, True)
        with self.assertRaisesRegex(csv_to_json.ConversionError,
                                    "conflicting nested keys"):
            csv_to_json.nest_rows(rows)

    def test_empty_segment_rejected(self):
        for header in ("a..b", ".a", "a."):
            rows = csv_to_json.read_csv(_write(f"{header}\n1\n"), None, True)
            with self.assertRaisesRegex(csv_to_json.ConversionError,
                                        "empty segment"):
                csv_to_json.nest_rows(rows)

    def test_nested_cli(self):
        path = _write("user.name,user.age,city\nAda,36,Paris\nGrace,28,Rome\n")
        code, out, err = run_cli(str(path), "--nested")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(json.loads(out),
                         [{"user": {"name": "Ada", "age": 36}, "city": "Paris"},
                          {"user": {"name": "Grace", "age": 28}, "city": "Rome"}])

    def test_nested_with_window(self):
        path = _write("user.name\nAda\nGrace\nAlan\n")
        code, out, err = run_cli(str(path), "--nested", "--offset", "1",
                                 "--limit", "1")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(json.loads(out), [{"user": {"name": "Grace"}}])

    def test_nested_with_to_csv_rejected(self):
        path = _write("a.b\n1\n")
        code, _, err = run_cli(str(path), "--nested", "--to-csv")
        self.assertEqual(code, 2)
        self.assertIn("--nested only applies to CSV -> JSON", err)

    def test_nested_conflict_cli_error(self):
        path = _write("a,a.b\n1,2\n")
        code, _, err = run_cli(str(path), "--nested")
        self.assertEqual(code, 1)
        self.assertIn("conflicting nested keys", err)


class WhitespaceCellTests(unittest.TestCase):
    def test_whitespace_only_cell_is_null(self):
        # An empty cell becomes null; a whitespace-only cell used to
        # survive as " " — same emptiness, same result now.
        rows = csv_to_json.read_csv(_write("a,b\n ,2\n"), None, True)
        self.assertEqual(rows, [{"a": None, "b": 2}])

    def test_whitespace_only_cell_no_infer(self):
        rows = csv_to_json.read_csv(_write("a,b\n ,2\n"), None, False)
        self.assertEqual(rows, [{"a": "", "b": "2"}])

    def test_tab_only_cell_is_null(self):
        rows = csv_to_json.read_csv(_write("a,b\n\t,2\n"), None, True)
        self.assertEqual(rows, [{"a": None, "b": 2}])

    def test_value_with_surrounding_spaces_kept(self):
        # Only *entirely* whitespace cells are emptied; " x " keeps
        # its spaces.
        rows = csv_to_json.read_csv(_write("a\n x \n"), None, True)
        self.assertEqual(rows, [{"a": " x "}])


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

    def test_whitespace_only_header_rejected(self):
        # Regression: a header of "a, ,c" used to pass the empty-name
        # check (only "" was rejected) and produce a " " key.
        with self.assertRaisesRegex(csv_to_json.ConversionError,
                                    "empty column name"):
            csv_to_json.read_csv(_write("a, ,c\n1,2,3\n"), None, True)


@unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
class XlsxTests(unittest.TestCase):
    """Excel .xlsx input (v1.4.0, optional openpyxl dependency)."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _write_xlsx(self, sheets, name="data.xlsx"):
        """sheets: {sheet_name: [row, ...]}; returns the file path."""
        wb = openpyxl.Workbook()
        first = True
        for title, rows in sheets.items():
            ws = wb.active if first else wb.create_sheet(title)
            ws.title = title
            for row in rows:
                ws.append(row)
            first = False
        path = self.dir / name
        wb.save(path)
        return str(path)

    def _convert(self, path, *extra):
        code, out, err = run_cli(path, *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def test_basic_xlsx_keeps_native_types(self):
        import datetime
        path = self._write_xlsx({"Sheet": [
            ["name", "age", "active", "score", "joined", "note"],
            ["Ada", 36, True, 9.5, datetime.date(2026, 12, 6), None],
            ["Grace", 28, False, 8, datetime.date(2026, 1, 2), "hi"],
        ]})
        rows = self._convert(path)
        # NOTE: Excel stores dates as datetimes, so a date cell comes
        # back as midnight datetime -> "2026-12-06T00:00:00".
        self.assertEqual(rows, [
            {"name": "Ada", "age": 36, "active": True, "score": 9.5,
             "joined": "2026-12-06T00:00:00", "note": None},
            {"name": "Grace", "age": 28, "active": False, "score": 8,
             "joined": "2026-01-02T00:00:00", "note": "hi"},
        ])

    def test_xlsx_blank_rows_skipped_and_short_rows_padded(self):
        path = self._write_xlsx({"Sheet": [
            ["a", "b", "c"],
            [1, 2, 3],
            [None, None, None],
            [4, 5],
        ]})
        self.assertEqual(self._convert(path), [
            {"a": 1, "b": 2, "c": 3},
            {"a": 4, "b": 5, "c": None},
        ])

    def test_xlsx_nested_and_window(self):
        path = self._write_xlsx({"Sheet": [
            ["user.name", "user.age", "city"],
            ["Ada", 36, "Paris"],
            ["Grace", 28, "Lyon"],
        ]})
        rows = self._convert(path, "--nested", "--limit", "1")
        self.assertEqual(rows, [
            {"user": {"name": "Ada", "age": 36}, "city": "Paris"}])

    def test_xlsx_no_infer_stringifies(self):
        import datetime
        path = self._write_xlsx({"Sheet": [
            ["n", "flag", "when"],
            [42, True, datetime.date(2026, 12, 6)],
        ]})
        self.assertEqual(self._convert(path, "--no-infer"), [
            {"n": "42", "flag": "true", "when": "2026-12-06T00:00:00"}])

    def test_xlsx_sheet_selection(self):
        path = self._write_xlsx({
            "First": [["a"], [1]],
            "Second": [["b"], [2]],
        })
        self.assertEqual(self._convert(path, "--sheet", "Second"),
                         [{"b": 2}])
        # Default is the active (first) sheet.
        self.assertEqual(self._convert(path), [{"a": 1}])

    def test_xlsx_missing_sheet(self):
        path = self._write_xlsx({"Only": [["a"], [1]]})
        code, _, err = run_cli(path, "--sheet", "Nope")
        self.assertEqual(code, 1)
        self.assertIn("sheet 'Nope' not found", err)
        self.assertIn("Only", err)

    def test_xlsx_rejects_delimiter_and_to_csv(self):
        path = self._write_xlsx({"Sheet": [["a"], [1]]})
        code, _, err = run_cli(path, "--delimiter", ";")
        self.assertEqual(code, 2)
        self.assertIn("--delimiter does not apply to .xlsx", err)
        code, _, err = run_cli(path, "--to-csv")
        self.assertEqual(code, 2)
        self.assertIn("--to-csv needs a JSON file", err)

    def test_sheet_flag_needs_xlsx(self):
        csv_path = self.dir / "data.csv"
        csv_path.write_text("a\n1\n", encoding="utf-8")
        code, _, err = run_cli(str(csv_path), "--sheet", "Sheet1")
        self.assertEqual(code, 2)
        self.assertIn("--sheet only applies to .xlsx", err)


class ColumnsTests(unittest.TestCase):
    """--columns (v1.5.0): output only the named columns, in order."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return out

    def test_select_subset_and_reorder_csv(self):
        path = self.dir / "data.csv"
        path.write_text("a,b,c\n1,2,3\n4,5,6\n", encoding="utf-8")
        rows = json.loads(self._convert(path, "--columns", "c,a"))
        self.assertEqual(rows, [{"c": 3, "a": 1}, {"c": 6, "a": 4}])
        self.assertEqual([list(r) for r in rows], [["c", "a"], ["c", "a"]])

    def test_unknown_column_rejected_with_available_list(self):
        path = self.dir / "data.csv"
        path.write_text("a,b\n1,2\n", encoding="utf-8")
        code, _, err = run_cli(str(path), "--columns", "a,zz")
        self.assertEqual(code, 1)
        self.assertIn("unknown column(s): zz", err)
        self.assertIn("available columns: a, b", err)

    def test_empty_name_rejected(self):
        path = self.dir / "data.csv"
        path.write_text("a,b\n1,2\n", encoding="utf-8")
        code, _, err = run_cli(str(path), "--columns", "a,,b")
        self.assertEqual(code, 2)
        self.assertIn("--columns must not contain empty names", err)

    def test_repeated_name_kept_once(self):
        path = self.dir / "data.csv"
        path.write_text("a,b\n1,2\n", encoding="utf-8")
        rows = json.loads(self._convert(path, "--columns", "b,a,b"))
        self.assertEqual(rows, [{"b": 2, "a": 1}])

    def test_columns_with_nested_selects_flat_first(self):
        path = self.dir / "data.csv"
        path.write_text("user.name,user.age,city\nAda,36,Paris\n",
                        encoding="utf-8")
        rows = json.loads(self._convert(path, "--columns", "user.age,city",
                                        "--nested"))
        self.assertEqual(rows, [{"user": {"age": 36}, "city": "Paris"}])

    def test_columns_to_csv(self):
        path = self.dir / "data.json"
        path.write_text('[{"a": 1, "b": 2, "c": 3}, {"a": 4, "b": 5}]\n',
                        encoding="utf-8")
        out = self._convert(path, "--to-csv", "--columns", "c,a")
        self.assertEqual(out.splitlines(), ["c,a", "3,1", ",4"])

    def test_columns_unknown_in_to_csv(self):
        path = self.dir / "data.json"
        path.write_text('[{"a": 1}]\n', encoding="utf-8")
        code, _, err = run_cli(str(path), "--to-csv", "--columns", "zz")
        self.assertEqual(code, 1)
        self.assertIn("unknown column(s): zz", err)

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_columns_xlsx(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "age", "city"])
        ws.append(["Ada", 36, "Paris"])
        path = self.dir / "data.xlsx"
        wb.save(path)
        rows = json.loads(self._convert(path, "--columns", "city,name"))
        self.assertEqual(rows, [{"city": "Paris", "name": "Ada"}])


class TestStrictConstantsToCsv(unittest.TestCase):
    """--to-csv used to accept JSON with NaN/Infinity and write bare
    nan/inf out (v1.5.0 fix) — the opposite of the CSV -> JSON rule,
    which keeps "nan"/"inf" cells as strings."""

    def test_to_csv_rejects_nan(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "data.json"
            path.write_text('[{"a": NaN}]\n', encoding="utf-8")
            code, out, err = run_cli(str(path), "--to-csv")
            self.assertEqual(code, 1)
            self.assertIn("invalid JSON", err)
            self.assertEqual(out, "")

    def test_to_csv_rejects_infinity(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "data.json"
            path.write_text('[{"a": Infinity}]\n', encoding="utf-8")
            code, _, err = run_cli(str(path), "--to-csv")
            self.assertEqual(code, 1)
            self.assertIn("invalid JSON", err)

    def test_to_csv_valid_numbers_still_work(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "data.json"
            path.write_text('[{"a": 1e3, "b": "NaN"}]\n', encoding="utf-8")
            code, out, err = run_cli(str(path), "--to-csv")
            self.assertEqual(code, 0, msg=err)
            self.assertEqual(out.splitlines(), ["a,b", "1000.0,NaN"])


if __name__ == "__main__":
    unittest.main()
