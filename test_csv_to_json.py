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


class FilterTests(unittest.TestCase):
    """--filter COL=VALUE (v1.6.0): keep only matching rows (AND)."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text(
            "name,age,active,city,note\n"
            "Ada,36,true,Paris,hi\n"
            "Grace,28,false,Paris,\n"
            "Alan,41,true,Lyon,hi\n"
            "Marie,33,false,Paris,bye\n",
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return out

    def test_single_filter_csv(self):
        rows = json.loads(self._convert(self.csv, "--filter", "city=Paris"))
        self.assertEqual([r["name"] for r in rows],
                         ["Ada", "Grace", "Marie"])

    def test_filter_matches_inferred_number(self):
        rows = json.loads(self._convert(self.csv, "--filter", "age=36"))
        self.assertEqual(rows, [{"name": "Ada", "age": 36, "active": True,
                                 "city": "Paris", "note": "hi"}])

    def test_filter_matches_boolean(self):
        rows = json.loads(self._convert(self.csv, "--filter", "active=true"))
        self.assertEqual([r["name"] for r in rows], ["Ada", "Alan"])

    def test_multiple_filters_are_and(self):
        rows = json.loads(self._convert(
            self.csv, "--filter", "city=Paris", "--filter", "active=false"))
        self.assertEqual([r["name"] for r in rows], ["Grace", "Marie"])

    def test_no_match_is_empty_array(self):
        self.assertEqual(
            json.loads(self._convert(self.csv, "--filter", "city=Rome")), [])

    def test_filter_is_case_sensitive(self):
        self.assertEqual(
            json.loads(self._convert(self.csv, "--filter", "city=paris")), [])

    def test_empty_value_matches_empty_cell(self):
        rows = json.loads(self._convert(self.csv, "--filter", "note="))
        self.assertEqual([r["name"] for r in rows], ["Grace"])

    def test_filter_on_column_dropped_by_columns(self):
        # Filtering runs before --columns, so a filtered-out column
        # can still be the filter column.
        rows = json.loads(self._convert(
            self.csv, "--filter", "city=Lyon", "--columns", "name"))
        self.assertEqual(rows, [{"name": "Alan"}])

    def test_filter_with_nested_uses_flat_header(self):
        path = self.dir / "nested.csv"
        path.write_text("user.name,user.age\nAda,36\nGrace,28\n",
                        encoding="utf-8")
        rows = json.loads(self._convert(path, "--filter", "user.age=28",
                                        "--nested"))
        self.assertEqual(rows, [{"user": {"name": "Grace", "age": 28}}])

    def test_window_counts_matching_rows_only(self):
        rows = json.loads(self._convert(
            self.csv, "--filter", "city=Paris", "--offset", "1",
            "--limit", "1"))
        self.assertEqual([r["name"] for r in rows], ["Grace"])

    def test_filter_no_infer_matches_string(self):
        rows = json.loads(self._convert(
            self.csv, "--filter", "age=36", "--no-infer"))
        self.assertEqual([r["name"] for r in rows], ["Ada"])

    def test_unknown_filter_column_rejected(self):
        code, _, err = run_cli(str(self.csv), "--filter", "zz=1")
        self.assertEqual(code, 1)
        self.assertIn("unknown column(s): zz", err)
        self.assertIn("available columns: name, age, active, city, note",
                      err)

    def test_malformed_filter_rejected(self):
        for spec in ("city", "=Paris"):
            code, _, err = run_cli(str(self.csv), "--filter", spec)
            self.assertEqual(code, 2)
            self.assertIn("--filter", err)

    def test_filter_to_csv(self):
        jf = self.dir / "data.json"
        jf.write_text(
            '[{"a": 1, "b": "x"}, {"a": 2, "b": "y"}, '
            '{"a": 1, "b": "y"}]\n', encoding="utf-8")
        out = self._convert(jf, "--to-csv", "--filter", "a=1",
                            "--filter", "b=y")
        self.assertEqual(out.splitlines(), ["a,b", "1,y"])

    def test_filter_to_csv_unknown_column(self):
        jf = self.dir / "data.json"
        jf.write_text('[{"a": 1}]\n', encoding="utf-8")
        code, _, err = run_cli(str(jf), "--to-csv", "--filter", "zz=1")
        self.assertEqual(code, 1)
        self.assertIn("unknown column(s): zz", err)

    def test_filter_unit(self):
        rows = [{"a": 36, "b": True, "c": None, "d": "x"},
                {"a": "36", "b": False, "c": "", "d": "y"}]
        self.assertEqual(csv_to_json.filter_rows(rows, [("a", "36")]), rows)
        self.assertEqual(csv_to_json.filter_rows(rows, [("b", "true")]),
                         [rows[0]])
        self.assertEqual(csv_to_json.filter_rows(rows, [("c", "")]), rows)
        self.assertEqual(csv_to_json.filter_rows(
            rows, [("a", "36"), ("d", "y")]), [rows[1]])

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_filter_xlsx_native_types(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "age", "active"])
        ws.append(["Ada", 36, True])
        ws.append(["Grace", 28, False])
        path = self.dir / "data.xlsx"
        wb.save(path)
        rows = json.loads(self._convert(path, "--filter", "age=36"))
        self.assertEqual(rows, [{"name": "Ada", "age": 36, "active": True}])


class EmptyCsvTests(unittest.TestCase):
    """--to-csv with an empty window (v1.6.0 fix): --limit 0 used to
    emit a stray blank line instead of a header-only (or empty) CSV."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.json = self.dir / "data.json"
        self.json.write_text('[{"a": 1, "b": 2}, {"a": 3, "b": 4}]\n',
                             encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def test_limit_zero_with_columns_writes_header_only(self):
        code, out, err = run_cli(str(self.json), "--to-csv",
                                 "--columns", "b,a", "--limit", "0")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["b,a"])

    def test_limit_zero_without_columns_writes_nothing(self):
        code, out, err = run_cli(str(self.json), "--to-csv", "--limit", "0")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out, "")

    def test_limit_zero_to_file_with_columns(self):
        out_path = self.dir / "out.csv"
        code, _, err = run_cli(str(self.json), "--to-csv",
                               "--columns", "a", "--limit", "0",
                               "--out", str(out_path))
        self.assertEqual(code, 0, msg=err)
        # newline="" keeps the csv module's \r\n terminator intact.
        with out_path.open(encoding="utf-8", newline="") as handle:
            self.assertEqual(handle.read(), "a\r\n")


class RenameTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text(SAMPLE, encoding="utf-8")
        self.json = self.dir / "data.json"
        self.json.write_text(
            '[{"a": 1, "b": 2}, {"a": 3, "b": 4}]\n', encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, *extra):
        code, out, err = run_cli(str(self.csv), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def test_rename_single_column(self):
        rows = self._convert("--rename", "name=full_name")
        self.assertEqual(list(rows[0].keys()),
                         ["full_name", "age", "active"])
        self.assertEqual(rows[0]["full_name"], "Ada")

    def test_rename_multiple_columns(self):
        rows = self._convert("--rename", "name=full_name,age=years")
        self.assertEqual(list(rows[0].keys()),
                         ["full_name", "years", "active"])

    def test_rename_keeps_values_and_order(self):
        rows = self._convert("--rename", "active=is_active")
        self.assertEqual(rows[1], {"name": "Grace", "age": 28,
                                   "is_active": False})

    def test_rename_after_columns_uses_original_names(self):
        rows = self._convert("--columns", "name,age",
                             "--rename", "name=full_name")
        self.assertEqual(list(rows[0].keys()), ["full_name", "age"])

    def test_rename_after_filter_uses_original_names(self):
        rows = self._convert("--filter", "name=Ada",
                             "--rename", "name=full_name")
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["full_name"], "Ada")

    def test_rename_before_nested(self):
        rows = self._convert("--rename", "name=user.name",
                             "--nested")
        self.assertEqual(rows[0], {"user": {"name": "Ada"}, "age": 36,
                                   "active": True})

    def test_rename_chain_is_allowed(self):
        rows = self._convert("--rename", "name=age,age=name")
        self.assertEqual(list(rows[0].keys()),
                         ["age", "name", "active"])
        self.assertEqual(rows[0]["age"], "Ada")
        self.assertEqual(rows[0]["name"], 36)

    def test_rename_to_csv_renames_header(self):
        code, out, err = run_cli(str(self.json), "--to-csv",
                                 "--rename", "a=alpha,b=beta")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["alpha,beta", "1,2", "3,4"])

    def test_rename_to_csv_with_columns(self):
        code, out, err = run_cli(str(self.json), "--to-csv",
                                 "--columns", "b,a",
                                 "--rename", "b=beta")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["beta,a", "2,1", "4,3"])

    def test_rename_unknown_column_rejected(self):
        code, out, err = run_cli(str(self.csv),
                                 "--rename", "nope=new")
        self.assertEqual(code, 1)
        self.assertIn("--rename names unknown column(s): nope", err)
        self.assertIn("available columns: name, age, active", err)
        self.assertNotIn("Traceback", err)

    def test_rename_to_existing_name_rejected(self):
        code, out, err = run_cli(str(self.csv),
                                 "--rename", "name=age")
        self.assertEqual(code, 1)
        self.assertIn("duplicate column name(s): age", err)
        self.assertNotIn("Traceback", err)

    def test_rename_two_columns_to_same_name_rejected(self):
        code, out, err = run_cli(str(self.csv),
                                 "--rename", "name=x,age=x")
        self.assertEqual(code, 1)
        self.assertIn("duplicate column name(s): x", err)

    def test_rename_of_dropped_column_rejected(self):
        code, out, err = run_cli(str(self.csv), "--columns", "name",
                                 "--rename", "age=years")
        self.assertEqual(code, 1)
        self.assertIn("--rename names unknown column(s): age", err)

    def test_rename_malformed_specs_rejected(self):
        for spec in ("name", "name=", "=new", "name=full,name"):
            code, out, err = run_cli(str(self.csv), "--rename", spec)
            self.assertEqual(code, 2, msg=(spec, err))
            self.assertNotIn("Traceback", err)

    def test_rename_flag_is_repeatable_and_accumulates(self):
        # v1.12.0: --rename already took comma-separated pairs, but a
        # second --rename flag silently replaced the first. Every
        # occurrence now accumulates into one mapping.
        rows = self._convert("--rename", "name=full_name",
                             "--rename", "age=years")
        self.assertEqual(list(rows[0].keys()),
                         ["full_name", "years", "active"])
        # Repeats and comma pairs mix freely.
        rows = self._convert("--rename", "name=full_name,age=years",
                             "--rename", "active=is_active")
        self.assertEqual(list(rows[0].keys()),
                         ["full_name", "years", "is_active"])
        # ... including in --to-csv mode.
        code, out, err = run_cli(str(self.json), "--to-csv",
                                 "--rename", "a=alpha",
                                 "--rename", "b=beta")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["alpha,beta", "1,2", "3,4"])

    def test_rename_same_column_twice_across_repeats_rejected(self):
        code, out, err = run_cli(str(self.csv),
                                 "--rename", "name=full_name",
                                 "--rename", "name=other")
        self.assertEqual(code, 2)
        self.assertIn("--rename names column(s) twice: name", err)
        self.assertEqual(out, "")

    def test_rename_two_columns_to_same_name_across_repeats_rejected(self):
        code, _, err = run_cli(str(self.csv),
                               "--rename", "name=x",
                               "--rename", "age=x")
        self.assertEqual(code, 1)
        self.assertIn("duplicate column name(s): x", err)

    def test_rename_unit(self):
        self.assertEqual(
            csv_to_json.rename_rows([{"a": 1, "b": 2}], [("a", "x")]),
            [{"x": 1, "b": 2}])
        with self.assertRaises(csv_to_json.ConversionError):
            csv_to_json.validate_rename([("z", "y")], ["a", "b"])
        with self.assertRaises(csv_to_json.ConversionError):
            csv_to_json.validate_rename([("a", "b")], ["a", "b"])


class NonUtf8Tests(unittest.TestCase):
    """A file that is not valid UTF-8 is a clean error (exit 1), not
    an uncaught UnicodeDecodeError traceback."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_csv_auto_detect_non_utf8(self):
        bad = self.dir / "bad.csv"
        bad.write_bytes(b"name,age\nAda,\xff\n")
        code, out, err = run_cli(str(bad))
        self.assertEqual(code, 1)
        self.assertIn("not valid UTF-8", err)
        self.assertNotIn("Traceback", err)

    def test_csv_explicit_delimiter_non_utf8(self):
        bad = self.dir / "bad.csv"
        bad.write_bytes(b"name;age\nAda;\xff\n")
        code, out, err = run_cli(str(bad), "--delimiter", ";")
        self.assertEqual(code, 1)
        self.assertIn("not valid UTF-8", err)
        self.assertNotIn("Traceback", err)

    def test_csv_bad_byte_after_first_lines(self):
        # The sniffer only reads the first 8 KiB; a bad byte past the
        # header must still fail cleanly while iterating the rows.
        bad = self.dir / "bad.csv"
        bad.write_bytes(b"a,b\n" + b"1,2\n" * 5000 + b"3,\xff\n")
        code, out, err = run_cli(str(bad))
        self.assertEqual(code, 1)
        self.assertIn("not valid UTF-8", err)
        self.assertNotIn("Traceback", err)

    def test_json_to_csv_non_utf8(self):
        bad = self.dir / "bad.json"
        bad.write_bytes(b'[{"a": 1, "b": "\xff"}]')
        code, out, err = run_cli(str(bad), "--to-csv")
        self.assertEqual(code, 1)
        self.assertIn("not valid UTF-8", err)
        self.assertNotIn("Traceback", err)


class TestSortBy(unittest.TestCase):
    """--sort-by (v1.8.0): sort rows by a column before output."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text(
            "name,age,score\nAda,36,9.5\nGrace,28,10\nAlan,41,9.5\n"
            "Marie,33,\n",
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return out

    def test_sorts_numbers_numerically(self):
        # 9.5 < 10, and a numeric sort puts 9.5 before 10 (a text
        # sort would put "10" first).
        rows = json.loads(self._convert(self.csv, "--sort-by", "score"))
        self.assertEqual([r["name"] for r in rows],
                         ["Marie", "Ada", "Alan", "Grace"])
        rows = json.loads(self._convert(self.csv, "--sort-by", "age"))
        self.assertEqual([r["name"] for r in rows],
                         ["Grace", "Marie", "Ada", "Alan"])

    def test_null_sorts_first_and_ties_keep_input_order(self):
        # Marie's empty score is null and sorts first; Ada and Alan
        # tie at 9.5 and keep their input order (stable sort).
        rows = json.loads(self._convert(self.csv, "--sort-by", "score"))
        self.assertEqual(rows[0]["name"], "Marie")
        self.assertEqual([r["name"] for r in rows[1:3]], ["Ada", "Alan"])

    def test_sorts_strings_as_text(self):
        rows = json.loads(self._convert(self.csv, "--sort-by", "name"))
        self.assertEqual([r["name"] for r in rows],
                         ["Ada", "Alan", "Grace", "Marie"])

    def test_sort_by_column_dropped_by_columns(self):
        # Sorting runs before --columns, so a dropped column can
        # still be the sort column.
        rows = json.loads(self._convert(
            self.csv, "--sort-by", "age", "--columns", "name"))
        self.assertEqual(rows, [{"name": "Grace"}, {"name": "Marie"},
                                {"name": "Ada"}, {"name": "Alan"}])

    def test_sort_composes_with_filter_and_limit(self):
        # Filter first, then sort, then the window takes the top rows
        # of the sorted order.
        rows = json.loads(self._convert(
            self.csv, "--filter", "age=36", "--sort-by", "age"))
        self.assertEqual([r["name"] for r in rows], ["Ada"])
        rows = json.loads(self._convert(
            self.csv, "--sort-by", "age", "--limit", "2"))
        self.assertEqual([r["name"] for r in rows], ["Grace", "Marie"])

    def test_sort_with_nested_uses_flat_header(self):
        path = self.dir / "nested.csv"
        path.write_text("user.name,user.age\nAda,36\nGrace,28\n",
                        encoding="utf-8")
        rows = json.loads(self._convert(path, "--sort-by", "user.age",
                                        "--nested"))
        self.assertEqual(rows, [{"user": {"name": "Grace", "age": 28}},
                                {"user": {"name": "Ada", "age": 36}}])

    def test_sort_to_csv(self):
        jf = self.dir / "data.json"
        jf.write_text(
            '[{"a": 2, "b": "y"}, {"a": 10, "b": "x"}, {"a": 1}]\n',
            encoding="utf-8")
        out = self._convert(jf, "--to-csv", "--sort-by", "a")
        self.assertEqual(out.splitlines(), ["a,b", "1,", "2,y", "10,x"])

    def test_unknown_sort_column_rejected(self):
        code, _, err = run_cli(str(self.csv), "--sort-by", "zz")
        self.assertEqual(code, 1)
        self.assertIn("--sort-by names unknown column: zz", err)
        self.assertIn("available columns: name, age, score", err)
        self.assertNotIn("Traceback", err)

    def test_sort_to_csv_unknown_column(self):
        jf = self.dir / "data.json"
        jf.write_text('[{"a": 1}]\n', encoding="utf-8")
        code, _, err = run_cli(str(jf), "--to-csv", "--sort-by", "zz")
        self.assertEqual(code, 1)
        self.assertIn("--sort-by names unknown column: zz", err)

    def test_sort_unit_mixed_types(self):
        rows = [{"v": "b"}, {"v": 10}, {"v": None}, {"v": True},
                {"v": 9}, {"v": "a"}, {"v": False}]
        ordered = [r["v"] for r in csv_to_json.sort_rows(rows, "v")]
        self.assertEqual(ordered, [None, False, True, 9, 10, "a", "b"])

    def test_sort_unit_missing_column_sorts_as_null(self):
        rows = [{"a": 2}, {"b": 1}, {"a": 1}]
        self.assertEqual([r.get("a") for r in
                          csv_to_json.sort_rows(rows, "a")],
                         [None, 1, 2])


class TestToCsvIgnoredFlags(unittest.TestCase):
    """--to-csv with --indent / --no-infer (v1.8.0 fix): both used to
    be silently ignored — the conversion never indents JSON or infers
    CSV cell types — so a typo'd flag looked like it did something."""

    def test_indent_rejected_with_to_csv(self):
        jf = Path(tempfile.mkdtemp()) / "data.json"
        jf.write_text('[{"a": 1}]\n', encoding="utf-8")
        code, _, err = run_cli(str(jf), "--to-csv", "--indent", "4")
        self.assertEqual(code, 2)
        self.assertIn("--indent only applies to CSV -> JSON", err)

    def test_no_infer_rejected_with_to_csv(self):
        jf = Path(tempfile.mkdtemp()) / "data.json"
        jf.write_text('[{"a": 1}]\n', encoding="utf-8")
        code, _, err = run_cli(str(jf), "--to-csv", "--no-infer")
        self.assertEqual(code, 2)
        self.assertIn("--no-infer only applies to CSV -> JSON", err)


class GroupByTests(unittest.TestCase):
    """--group-by COLUMN (v1.9.0): group rows by a column value."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text(
            "name,city,age,active\n"
            "Ada,Paris,36,true\n"
            "Grace,Paris,28,false\n"
            "Alan,Lyon,41,true\n"
            "Marie,,33,false\n"
            "Bob,Paris,28,true\n",
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def test_basic_grouping(self):
        grouped = self._convert(self.csv, "--group-by", "city")
        self.assertEqual(grouped, {
            "Paris": [
                {"name": "Ada", "city": "Paris", "age": 36, "active": True},
                {"name": "Grace", "city": "Paris", "age": 28, "active": False},
                {"name": "Bob", "city": "Paris", "age": 28, "active": True},
            ],
            "Lyon": [
                {"name": "Alan", "city": "Lyon", "age": 41, "active": True},
            ],
            "": [
                {"name": "Marie", "city": None, "age": 33, "active": False},
            ],
        })

    def test_keys_in_first_seen_order(self):
        # Lyon appears first in this file, so it is the first key even
        # though Paris has more rows.
        path = self.dir / "order.csv"
        path.write_text("city,name\nLyon,Alan\nParis,Ada\nLyon,Marie\n"
                        "Paris,Grace\n", encoding="utf-8")
        grouped = self._convert(path, "--group-by", "city")
        self.assertEqual(list(grouped), ["Lyon", "Paris"])
        self.assertEqual([r["name"] for r in grouped["Lyon"]],
                         ["Alan", "Marie"])

    def test_empty_value_groups_under_empty_key(self):
        grouped = self._convert(self.csv, "--group-by", "city")
        self.assertIn("", grouped)
        self.assertEqual([r["name"] for r in grouped[""]], ["Marie"])

    def test_group_by_numeric_column_uses_plain_spelling(self):
        grouped = self._convert(self.csv, "--group-by", "age")
        self.assertEqual(list(grouped), ["36", "28", "41", "33"])
        self.assertEqual([r["name"] for r in grouped["28"]],
                         ["Grace", "Bob"])

    def test_group_by_boolean_column(self):
        grouped = self._convert(self.csv, "--group-by", "active")
        self.assertEqual(list(grouped), ["true", "false"])
        self.assertEqual([r["name"] for r in grouped["true"]],
                         ["Ada", "Alan", "Bob"])

    def test_unknown_group_column_rejected(self):
        code, _, err = run_cli(str(self.csv), "--group-by", "zz")
        self.assertEqual(code, 1)
        self.assertIn("--group-by names unknown column: zz", err)
        self.assertIn("available columns: name, city, age, active", err)
        self.assertNotIn("Traceback", err)

    def test_group_by_with_to_csv_rejected(self):
        jf = self.dir / "data.json"
        jf.write_text('[{"a": 1}]\n', encoding="utf-8")
        code, _, err = run_cli(str(jf), "--to-csv", "--group-by", "a")
        self.assertEqual(code, 2)
        self.assertIn("--group-by only applies to CSV -> JSON", err)

    def test_group_by_column_dropped_by_columns(self):
        # Grouping runs before --columns, so the group column need
        # not be output — same rule as --sort-by.
        grouped = self._convert(self.csv, "--group-by", "city",
                                "--columns", "name")
        self.assertEqual(grouped, {
            "Paris": [{"name": "Ada"}, {"name": "Grace"}, {"name": "Bob"}],
            "Lyon": [{"name": "Alan"}],
            "": [{"name": "Marie"}],
        })

    def test_composes_with_filter_sort_columns_and_limit(self):
        # Filter first (age=28 -> Grace, Bob), sort by name (Bob
        # before Grace), window takes the first flat row (Bob), then
        # group; --columns keeps only the name.
        grouped = self._convert(
            self.csv, "--group-by", "city", "--filter", "age=28",
            "--sort-by", "name", "--columns", "name", "--limit", "1")
        self.assertEqual(grouped, {"Paris": [{"name": "Bob"}]})

    def test_composes_with_offset(self):
        # Window counts flat rows before grouping: skip the first
        # two rows (Ada, Grace), group the rest.
        grouped = self._convert(self.csv, "--group-by", "city",
                                "--offset", "2")
        self.assertEqual(list(grouped), ["Lyon", "", "Paris"])
        self.assertEqual([r["name"] for r in grouped["Paris"]], ["Bob"])

    def test_composes_with_nested(self):
        path = self.dir / "nested.csv"
        path.write_text("user.name,user.city\nAda,Paris\nGrace,Paris\n"
                        "Alan,Lyon\n", encoding="utf-8")
        grouped = self._convert(path, "--group-by", "user.city", "--nested")
        self.assertEqual(grouped, {
            "Paris": [{"user": {"name": "Ada", "city": "Paris"}},
                      {"user": {"name": "Grace", "city": "Paris"}}],
            "Lyon": [{"user": {"name": "Alan", "city": "Lyon"}}],
        })

    def test_no_matching_rows_groups_to_empty_object(self):
        grouped = self._convert(self.csv, "--group-by", "city",
                                "--filter", "city=Rome")
        self.assertEqual(grouped, {})

    def test_group_unit(self):
        rows = [{"c": 1, "n": "a"}, {"c": 2, "n": "b"}, {"c": 1, "n": "c"},
                {"n": "d"}]
        # Keys are the cell rendered as text (numbers by plain
        # spelling); a row missing the column groups under "".
        self.assertEqual(csv_to_json.group_rows(rows, "c"),
                         {"1": [rows[0], rows[2]], "2": [rows[1]],
                          "": [rows[3]]})

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_group_by_xlsx(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "city"])
        ws.append(["Ada", "Paris"])
        ws.append(["Grace", "Paris"])
        ws.append(["Alan", "Lyon"])
        path = self.dir / "data.xlsx"
        wb.save(path)
        grouped = self._convert(path, "--group-by", "city")
        self.assertEqual(grouped, {
            "Paris": [{"name": "Ada", "city": "Paris"},
                      {"name": "Grace", "city": "Paris"}],
            "Lyon": [{"name": "Alan", "city": "Lyon"}],
        })


@unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
class XlsxPaddingTests(unittest.TestCase):
    """read_xlsx used to count openpyxl's padding as real columns:
    one value (or even a styled-but-empty cell) in a far column made
    every row — header included — look too long, so a good sheet was
    rejected with a bogus "empty column name" error (v1.9.0 fix)."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _write_xlsx(self, sheets, name="data.xlsx"):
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
        return path

    def test_styled_empty_far_cell_no_longer_rejects_sheet(self):
        # A cell with only formatting in column F must not reject a
        # two-column sheet: it holds no data.
        from openpyxl.styles import PatternFill
        path = self._write_xlsx({"Sheet": [
            ["a", "b"], [1, 2], [3, 4]]})
        wb = openpyxl.load_workbook(path)
        wb.active["F3"].fill = PatternFill("solid", fgColor="FF0000")
        wb.save(path)
        self.assertEqual(csv_to_json.read_xlsx(path, None, True),
                         [{"a": 1, "b": 2}, {"a": 3, "b": 4}])

    def test_far_value_blames_the_offending_row_not_the_header(self):
        # A real value in column D on row 3 is a long row — but the
        # error must name line 3, not the header or the innocent
        # row 2 (both used to be blamed: the header failed first
        # with a bogus "empty column name").
        path = self._write_xlsx({"Sheet": [
            ["a", "b"], [1, 2], [3, 4, None, 99]]})
        with self.assertRaisesRegex(csv_to_json.ConversionError,
                                    r"line 3: row has more fields"):
            csv_to_json.read_xlsx(path, None, True)

    def test_trailing_empty_cells_are_not_extra_fields(self):
        # Rows padded with trailing empties (e.g. from a far value
        # elsewhere) are fine as long as they hold no extra data.
        path = self._write_xlsx({"Sheet": [
            ["a", "b"], [1, 2, None, None], [3, 4]]})
        self.assertEqual(csv_to_json.read_xlsx(path, None, True),
                         [{"a": 1, "b": 2}, {"a": 3, "b": 4}])

    def test_genuine_long_row_still_rejected(self):
        path = self._write_xlsx({"Sheet": [
            ["a", "b"], [1, 2, 3]]})
        with self.assertRaisesRegex(csv_to_json.ConversionError,
                                    r"line 2: row has more fields"):
            csv_to_json.read_xlsx(path, None, True)


class StatsTests(unittest.TestCase):
    """--stats (v1.10.0): summarise the rows that would be output."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text(
            "name,age,score,active,note\n"
            "Ada,36,9.5,true,hi\n"
            "Grace,28,10,false,\n"
            "Alan,41,9.5,true,hi\n"
            "Marie,33,,false,bye\n",
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def test_basic_stats(self):
        stats = self._convert(self.csv, "--stats")
        self.assertEqual(stats["rows"], 4)
        self.assertEqual(stats["columns"]["name"],
                         {"type": "string", "count": 4, "null": 0,
                          "distinct": 4})
        self.assertEqual(stats["columns"]["age"],
                         {"type": "number", "count": 4, "null": 0,
                          "distinct": 4, "min": 28, "max": 41,
                          "mean": 34.5})
        self.assertEqual(stats["columns"]["active"],
                         {"type": "boolean", "count": 4, "null": 0,
                          "distinct": 2})
        # score has one null; min/max/mean cover the three numbers.
        self.assertEqual(stats["columns"]["score"],
                         {"type": "number", "count": 3, "null": 1,
                          "distinct": 2, "min": 9.5, "max": 10,
                          "mean": 29.0 / 3})
        # note: "hi" twice and "bye" once, so 2 distinct values over
        # 3 non-null rows.
        self.assertEqual(stats["columns"]["note"],
                         {"type": "string", "count": 3, "null": 1,
                          "distinct": 2})

    def test_column_order_matches_output(self):
        stats = self._convert(self.csv, "--stats")
        self.assertEqual(list(stats["columns"]),
                         ["name", "age", "score", "active", "note"])

    def test_stats_with_filter_and_window(self):
        # Filter first (active=true -> Ada, Alan), window takes the
        # first of those; the summary covers that one row only.
        stats = self._convert(self.csv, "--stats",
                              "--filter", "active=true", "--limit", "1")
        self.assertEqual(stats["rows"], 1)
        self.assertEqual(stats["columns"]["age"],
                         {"type": "number", "count": 1, "null": 0,
                          "distinct": 1, "min": 36, "max": 36,
                          "mean": 36.0})

    def test_stats_with_columns_and_rename(self):
        # --columns selects (and orders) the summarised columns;
        # --rename renames them in the summary, like in the output.
        stats = self._convert(self.csv, "--stats",
                              "--columns", "age,name",
                              "--rename", "age=years")
        self.assertEqual(list(stats["columns"]), ["years", "name"])
        self.assertEqual(stats["columns"]["years"]["mean"], 34.5)

    def test_stats_with_no_infer(self):
        # With --no-infer every cell is a string, so age is a string
        # column with no min/max/mean.
        stats = self._convert(self.csv, "--stats", "--no-infer")
        self.assertEqual(stats["columns"]["age"]["type"], "string")
        self.assertNotIn("min", stats["columns"]["age"])
        self.assertEqual(stats["columns"]["age"]["distinct"], 4)

    def test_stats_empty_result(self):
        stats = self._convert(self.csv, "--stats",
                              "--filter", "name=Nobody")
        self.assertEqual(stats, {"rows": 0, "columns": {}})

    def test_stats_empty_result_with_columns(self):
        # With --columns the selected names are still summarised,
        # all counts zero.
        stats = self._convert(self.csv, "--stats",
                              "--filter", "name=Nobody",
                              "--columns", "age,name")
        self.assertEqual(stats, {
            "rows": 0,
            "columns": {
                "age": {"type": "null", "count": 0, "null": 0,
                        "distinct": 0},
                "name": {"type": "null", "count": 0, "null": 0,
                         "distinct": 0},
            }})

    def test_stats_all_null_column(self):
        path = self.dir / "nulls.csv"
        path.write_text("a,b\n,1\n,2\n", encoding="utf-8")
        stats = self._convert(path, "--stats")
        self.assertEqual(stats["columns"]["a"],
                         {"type": "null", "count": 0, "null": 2,
                          "distinct": 0})

    def test_stats_to_file(self):
        out_path = self.dir / "stats.json"
        code, out, err = run_cli(str(self.csv), "--stats",
                                 "--out", str(out_path))
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out, "")
        self.assertEqual(json.loads(out_path.read_text(encoding="utf-8"))["rows"], 4)

    def test_stats_rejected_with_to_csv(self):
        jf = self.dir / "data.json"
        jf.write_text('[{"a": 1}]\n', encoding="utf-8")
        code, _, err = run_cli(str(jf), "--to-csv", "--stats")
        self.assertEqual(code, 2)
        self.assertIn("--stats only applies to CSV -> JSON", err)

    def test_stats_rejected_with_nested(self):
        code, _, err = run_cli(str(self.csv), "--stats", "--nested")
        self.assertEqual(code, 2)
        self.assertIn("--stats cannot be combined with --nested", err)

    def test_stats_rejected_with_group_by(self):
        code, _, err = run_cli(str(self.csv), "--stats", "--group-by", "active")
        self.assertEqual(code, 2)
        self.assertIn("--stats cannot be combined with --group-by", err)

    def test_stats_unit_mixed_types(self):
        # 36 (number) and "36" (string) are distinct values; the
        # column type is mixed and gets no min/max/mean.
        self.assertEqual(
            csv_to_json.column_stats([36, "36", None, True]),
            {"type": "mixed", "count": 3, "null": 1, "distinct": 3})
        # Booleans are not numbers: no min/max/mean for them.
        self.assertEqual(
            csv_to_json.column_stats([True, False, True]),
            {"type": "boolean", "count": 3, "null": 0, "distinct": 2})
        # Nested values compare by content for distinctness.
        self.assertEqual(
            csv_to_json.column_stats([{"x": 1}, {"x": 1}, {"x": 2}]),
            {"type": "object", "count": 3, "null": 0, "distinct": 2})

    def test_stats_unit_empty(self):
        self.assertEqual(csv_to_json.compute_stats([], ["a", "b"]), {
            "rows": 0,
            "columns": {
                "a": {"type": "null", "count": 0, "null": 0, "distinct": 0},
                "b": {"type": "null", "count": 0, "null": 0, "distinct": 0},
            }})

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_stats_xlsx(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "age"])
        ws.append(["Ada", 36])
        ws.append(["Grace", 28])
        path = self.dir / "data.xlsx"
        wb.save(path)
        stats = self._convert(path, "--stats")
        self.assertEqual(stats["rows"], 2)
        self.assertEqual(stats["columns"]["age"],
                         {"type": "number", "count": 2, "null": 0,
                          "distinct": 2, "min": 28, "max": 36,
                          "mean": 32.0})


class TestToCsvOverflowNumbers(unittest.TestCase):
    """--to-csv used to accept JSON numbers that overflow float64
    (1e999) — json.loads silently turns them into inf — and write
    bare "inf" into the CSV, destroying the number (v1.10.0 fix).
    The CSV -> JSON direction already keeps "1e999" a string for
    exactly this reason, and the NaN/Infinity literals were already
    rejected (v1.5.0); overflowing literals are the same hole."""

    def _run(self, text):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "data.json"
            path.write_text(text, encoding="utf-8")
            return run_cli(str(path), "--to-csv")

    def test_to_csv_rejects_positive_overflow(self):
        code, out, err = self._run('[{"a": 1e999}]\n')
        self.assertEqual(code, 1)
        self.assertIn("invalid JSON", err)
        self.assertIn("out of range", err)
        self.assertEqual(out, "")

    def test_to_csv_rejects_negative_overflow(self):
        code, out, err = self._run('[{"a": -1e999}]\n')
        self.assertEqual(code, 1)
        self.assertIn("invalid JSON", err)
        self.assertEqual(out, "")

    def test_to_csv_rejects_overflow_in_nested_value(self):
        # Nested values are written as compact JSON strings, so an
        # overflow inside one would have become "Infinity" there.
        code, out, err = self._run('[{"a": {"b": 1e400}}]\n')
        self.assertEqual(code, 1)
        self.assertIn("invalid JSON", err)
        self.assertEqual(out, "")

    def test_to_csv_finite_exponents_still_work(self):
        code, out, err = self._run('[{"a": 1e3, "b": 1e-3}]\n')
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["a,b", "1000.0,0.001"])


class FillMissingTests(unittest.TestCase):
    """--fill-missing VALUE (v1.11.0): fill empty cells with a default."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text(
            "name,age,note\nAda,36,\nGrace,,hi\nBob,0,false\n",
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def test_fills_empty_with_string(self):
        rows = self._convert(self.csv, "--fill-missing", "N/A")
        self.assertEqual(rows[0]["note"], "N/A")
        self.assertEqual(rows[1]["age"], "N/A")
        # Present-but-falsy values are not empty: 0 and false stay.
        self.assertEqual(rows[2], {"name": "Bob", "age": 0,
                                   "note": False})

    def test_fill_value_is_inferred_like_a_cell(self):
        rows = self._convert(self.csv, "--fill-missing", "0")
        self.assertEqual(rows[0]["note"], 0)
        self.assertEqual(rows[1]["age"], 0)
        rows = self._convert(self.csv, "--fill-missing", "true")
        self.assertIs(rows[0]["note"], True)
        # Not a strict number, so it stays a string like a cell would.
        rows = self._convert(self.csv, "--fill-missing", "nan")
        self.assertEqual(rows[0]["note"], "nan")

    def test_fill_no_infer_keeps_literal_string(self):
        rows = self._convert(self.csv, "--fill-missing", "0",
                             "--no-infer")
        self.assertEqual(rows[0], {"name": "Ada", "age": "36",
                                   "note": "0"})
        self.assertEqual(rows[1]["age"], "0")

    def test_whitespace_only_cell_filled_and_blank_row_not_revived(self):
        path = self.dir / "ws.csv"
        path.write_text("a,b\n ,2\n,\n3,\n", encoding="utf-8")
        self.assertEqual(self._convert(path, "--fill-missing", "x"),
                         [{"a": "x", "b": 2}, {"a": 3, "b": "x"}])

    def test_composes_with_filter(self):
        # Filling runs before --filter, so the filled value matches
        # and the empty spelling no longer does.
        rows = self._convert(self.csv, "--fill-missing", "N/A",
                             "--filter", "note=N/A")
        self.assertEqual([r["name"] for r in rows], ["Ada"])
        rows = self._convert(self.csv, "--fill-missing", "N/A",
                             "--filter", "note=")
        self.assertEqual(rows, [])

    def test_composes_with_columns_and_nested(self):
        path = self.dir / "nested.csv"
        path.write_text("user.name,user.age,city\nAda,,Paris\n",
                        encoding="utf-8")
        rows = self._convert(path, "--fill-missing", "0",
                             "--columns", "user.age,city", "--nested")
        self.assertEqual(rows, [{"user": {"age": 0}, "city": "Paris"}])

    def test_composes_with_group_by(self):
        # Filled rows group under the fill value, not "".
        grouped = self._convert(self.csv, "--fill-missing", "none",
                                "--group-by", "note",
                                "--columns", "name")
        self.assertEqual(grouped, {"none": [{"name": "Ada"}],
                                   "hi": [{"name": "Grace"}],
                                   "false": [{"name": "Bob"}]})

    def test_composes_with_stats(self):
        # The fill counts as a value: no nulls, and a numeric fill
        # joins min/max/mean.
        stats = self._convert(self.csv, "--fill-missing", "0",
                              "--stats", "--columns", "age")
        self.assertEqual(stats["columns"]["age"],
                         {"type": "number", "count": 3, "null": 0,
                          "distinct": 2, "min": 0, "max": 36,
                          "mean": 12.0})

    def test_composes_with_sort_by(self):
        # Filled age (0) sorts as a number, not null-first-by-type:
        # Grace (filled 0) ties Bob (real 0), input order kept.
        rows = self._convert(self.csv, "--fill-missing", "0",
                             "--sort-by", "age", "--columns", "name")
        self.assertEqual([r["name"] for r in rows],
                         ["Grace", "Bob", "Ada"])

    def test_empty_fill_value_rejected(self):
        for value in ("", "   "):
            code, _, err = run_cli(str(self.csv), "--fill-missing",
                                   value)
            self.assertEqual(code, 2)
            self.assertIn("--fill-missing VALUE must not be empty", err)

    def test_fill_missing_with_to_csv_rejected(self):
        jf = self.dir / "data.json"
        jf.write_text('[{"a": null}]\n', encoding="utf-8")
        code, _, err = run_cli(str(jf), "--to-csv",
                               "--fill-missing", "0")
        self.assertEqual(code, 2)
        self.assertIn("--fill-missing only applies to CSV -> JSON", err)

    def test_fill_unit(self):
        rows = [{"a": None, "b": "", "c": 0, "d": False, "e": "x"}]
        self.assertEqual(csv_to_json.fill_missing(rows, "F"),
                         [{"a": "F", "b": "F", "c": 0, "d": False,
                           "e": "x"}])

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_fill_missing_xlsx(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "age", "note"])
        ws.append(["Ada", 36, None])
        ws.append(["Grace", None, "  "])
        path = self.dir / "data.xlsx"
        wb.save(path)
        rows = self._convert(path, "--fill-missing", "0")
        self.assertEqual(rows, [{"name": "Ada", "age": 36, "note": 0},
                                {"name": "Grace", "age": 0, "note": 0}])


class EmptyResultValidationTests(unittest.TestCase):
    """v1.11.0 fixes: validation on an empty (--filter-emptied) result.

    --group-by validated against --columns when no rows survived, so
    grouping by a column dropped from the output falsely errored as
    unknown; --sort-by was not validated at all on an empty result,
    so a typo silently produced []. Both names are now validated
    against the header in the reader. --stats on an empty result
    also summarised pre-rename column names.
    """

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text("name,age,city\nAda,36,Paris\n",
                            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def test_group_by_dropped_column_empty_result_is_empty_object(self):
        code, out, err = run_cli(str(self.csv), "--group-by", "city",
                                 "--columns", "name",
                                 "--filter", "name=Nobody")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(json.loads(out), {})

    def test_group_by_unknown_column_empty_result_still_errors(self):
        code, _, err = run_cli(str(self.csv), "--group-by", "zz",
                               "--filter", "name=Nobody")
        self.assertEqual(code, 1)
        self.assertIn("--group-by names unknown column: zz", err)
        self.assertIn("available columns: name, age, city", err)

    def test_sort_by_unknown_column_empty_result_errors(self):
        code, _, err = run_cli(str(self.csv), "--sort-by", "zz",
                               "--filter", "name=Nobody")
        self.assertEqual(code, 1)
        self.assertIn("--sort-by names unknown column: zz", err)

    def test_rename_unknown_column_empty_result_errors(self):
        # v1.12.0 fix: --rename was validated only against surviving
        # rows, so on a --filter-emptied result an unknown rename was
        # silently ignored ([] with exit 0) instead of erroring like
        # --sort-by/--group-by on an empty result.
        code, out, err = run_cli(str(self.csv), "--filter", "name=Nobody",
                                 "--rename", "zz=new")
        self.assertEqual(code, 1)
        self.assertIn("--rename names unknown column(s): zz", err)
        self.assertIn("available columns: name, age, city", err)
        self.assertEqual(out, "")

    def test_rename_unknown_column_header_only_errors(self):
        header_only = self.dir / "header.csv"
        header_only.write_text("name,age\n", encoding="utf-8")
        code, out, err = run_cli(str(header_only), "--rename", "zz=new")
        self.assertEqual(code, 1)
        self.assertIn("--rename names unknown column(s): zz", err)
        self.assertEqual(out, "")
        # A valid rename on an empty result is still just [].
        code, out, err = run_cli(str(header_only),
                                 "--rename", "name=full_name",
                                 "--rename", "age=years")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(json.loads(out), [])

    def test_rename_of_dropped_column_empty_result_errors(self):
        code, _, err = run_cli(str(self.csv), "--columns", "name",
                               "--filter", "name=Nobody",
                               "--rename", "age=years")
        self.assertEqual(code, 1)
        self.assertIn("--rename names unknown column(s): age", err)

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_rename_unknown_column_empty_xlsx_errors(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "age"])
        path = self.dir / "header.xlsx"
        wb.save(path)
        code, out, err = run_cli(str(path), "--rename", "zz=new")
        self.assertEqual(code, 1)
        self.assertIn("--rename names unknown column(s): zz", err)
        self.assertEqual(out, "")

    def test_stats_empty_result_uses_renamed_columns(self):
        code, out, err = run_cli(str(self.csv), "--stats",
                                 "--filter", "name=Nobody",
                                 "--columns", "age,name",
                                 "--rename", "age=years")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(list(json.loads(out)["columns"]),
                         ["years", "name"])


class DedupeTests(unittest.TestCase):
    """--dedupe (v1.13.0): drop exact duplicate rows, keeping the
    first occurrence; removed count on stderr (and in --stats)."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text(
            "name,age,city\n"
            "Ada,36,Paris\n"
            "Grace,28,Rome\n"
            "Ada,36,Paris\n"
            "Ada,99,Paris\n"
            "Grace,28,Rome\n", encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out), err

    def test_basic_keeps_first_occurrence_and_order(self):
        rows, err = self._convert(self.csv, "--dedupe")
        self.assertEqual(rows, [
            {"name": "Ada", "age": 36, "city": "Paris"},
            {"name": "Grace", "age": 28, "city": "Rome"},
            {"name": "Ada", "age": 99, "city": "Paris"},
        ])
        self.assertIn("note: --dedupe removed 2 duplicate row(s)", err)

    def test_no_duplicates_reports_zero_and_stdout_stays_json(self):
        path = self.dir / "uniq.csv"
        path.write_text("a\n1\n2\n", encoding="utf-8")
        rows, err = self._convert(path, "--dedupe")
        self.assertEqual(rows, [{"a": 1}, {"a": 2}])
        self.assertIn("removed 0 duplicate", err)

    def test_exact_is_type_sensitive(self):
        # 1, 1.0, true, "1", null, and "" are all different values.
        kept, keys, removed = csv_to_json.dedupe_rows([
            {"a": 1}, {"a": 1.0}, {"a": True}, {"a": "1"},
            {"a": None}, {"a": ""}, {"a": 1}, {"a": None},
        ])
        self.assertEqual([r["a"] for r in kept],
                         [1, 1.0, True, "1", None, ""])
        self.assertIsNone(keys)
        self.assertEqual(removed, 2)
        # Nested values compare by content, key order aside.
        kept, _, removed = csv_to_json.dedupe_rows(
            [{"a": {"x": 1, "y": 2}}, {"a": {"y": 2, "x": 1}}])
        self.assertEqual((len(kept), removed), (1, 1))

    def test_filter_runs_before_dedupe(self):
        rows, err = self._convert(self.csv, "--dedupe",
                                  "--filter", "city=Paris")
        self.assertEqual([r["age"] for r in rows], [36, 99])
        self.assertIn("removed 1 duplicate", err)

    def test_columns_projection_counts_as_duplicate(self):
        # Rows differing only in a dropped column are duplicates of
        # the output shape.
        rows, err = self._convert(self.csv, "--dedupe",
                                  "--columns", "name")
        self.assertEqual(rows, [{"name": "Ada"}, {"name": "Grace"}])
        self.assertIn("removed 3 duplicate", err)

    def test_sort_and_window_after_dedupe(self):
        # Sorted by age: 28, 28, 36, 36, 99 -> dedupe -> 28, 36, 99;
        # limit 2 then takes 28 and 36 (window counts deduped rows).
        rows, _ = self._convert(self.csv, "--dedupe",
                                "--sort-by", "age", "--limit", "2")
        self.assertEqual([r["age"] for r in rows], [28, 36])
        rows, _ = self._convert(self.csv, "--dedupe", "--offset", "1",
                                "--limit", "1")
        self.assertEqual(rows, [{"name": "Grace", "age": 28,
                                 "city": "Rome"}])

    def test_rename_nested_and_fill_missing(self):
        rows, _ = self._convert(self.csv, "--dedupe",
                                "--rename", "name=full_name",
                                "--columns", "name,age")
        self.assertEqual(rows[0], {"full_name": "Ada", "age": 36})
        self.assertEqual(len(rows), 3)
        path = self.dir / "nested.csv"
        path.write_text("user.name,user.age\nAda,36\nAda,36\n",
                        encoding="utf-8")
        rows, err = self._convert(path, "--dedupe", "--nested")
        self.assertEqual(rows, [{"user": {"name": "Ada", "age": 36}}])
        self.assertIn("removed 1 duplicate", err)
        # Filling runs first, so a filled row can duplicate another.
        path.write_text("name,note\nAda,\nAda,N/A\n", encoding="utf-8")
        rows, err = self._convert(path, "--dedupe",
                                  "--fill-missing", "N/A")
        self.assertEqual(rows, [{"name": "Ada", "note": "N/A"}])
        self.assertIn("removed 1 duplicate", err)

    def test_group_by_identity_includes_group_value(self):
        path = self.dir / "group.csv"
        path.write_text("city,name\nParis,Ada\nRome,Ada\nParis,Ada\n",
                        encoding="utf-8")
        # --columns drops the group column: the Rome Ada is not a
        # duplicate of the Paris Ada, but the second Paris Ada is.
        grouped, err = self._convert(path, "--dedupe",
                                     "--group-by", "city",
                                     "--columns", "name")
        self.assertEqual(grouped, {"Paris": [{"name": "Ada"}],
                                   "Rome": [{"name": "Ada"}]})
        self.assertIn("removed 1 duplicate", err)
        # Window counts deduped flat rows before grouping.
        grouped, _ = self._convert(path, "--dedupe",
                                   "--group-by", "city",
                                   "--limit", "2")
        self.assertEqual(list(grouped), ["Paris", "Rome"])

    def test_stats_summarises_deduped_and_reports_field(self):
        stats, err = self._convert(self.csv, "--dedupe", "--stats")
        self.assertEqual(stats["rows"], 3)
        self.assertEqual(stats["deduped"], 2)
        self.assertEqual(stats["columns"]["age"]["count"], 3)
        self.assertIn("removed 2 duplicate", err)
        # Without --dedupe there is no deduped field.
        stats, _ = self._convert(self.csv, "--stats")
        self.assertNotIn("deduped", stats)

    def test_to_csv_supported(self):
        path = self.dir / "data.json"
        path.write_text(json.dumps([
            {"a": 1, "b": "x"}, {"a": 1, "b": "x"},
            {"a": 1.0, "b": "x"}, {"a": 2, "b": "y"},
        ]), encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv", "--dedupe")
        self.assertEqual(code, 0, msg=err)
        # 1 and 1.0 are different values, so both survive.
        self.assertEqual(out.replace("\r\n", "\n"),
                         "a,b\n1,x\n1.0,x\n2,y\n")
        self.assertIn("removed 1 duplicate", err)

    def test_out_file_still_reports_on_stderr(self):
        out_path = self.dir / "out.json"
        code, out, err = run_cli(str(self.csv), "--dedupe",
                                 "--out", str(out_path))
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out, "")
        self.assertIn("removed 2 duplicate", err)
        self.assertEqual(len(json.loads(
            out_path.read_text(encoding="utf-8"))), 3)

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_xlsx_dedupe(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "age"])
        ws.append(["Ada", 36])
        ws.append(["Ada", 36])
        ws.append(["Grace", 28])
        path = self.dir / "data.xlsx"
        wb.save(path)
        rows, err = self._convert(path, "--dedupe")
        self.assertEqual(rows, [{"name": "Ada", "age": 36},
                                {"name": "Grace", "age": 28}])
        self.assertIn("removed 1 duplicate", err)


class StatsMeanOverflowTests(unittest.TestCase):
    """v1.13.0 fix: --stats mean overflowed on extreme numbers —
    [1e308, 1e308] emitted bare Infinity (invalid JSON) and a
    400-digit int column crashed with an uncaught OverflowError."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_float_mean_does_not_overflow_to_infinity(self):
        path = self.dir / "big.csv"
        path.write_text("a\n1e308\n1e308\n", encoding="utf-8")
        code, out, err = run_cli(str(path), "--stats")
        self.assertEqual(code, 0, msg=err)
        self.assertNotIn("Infinity", out)
        # Strict parse: reject NaN/Infinity constants outright.
        stats = json.loads(
            out, parse_constant=lambda name: (_ for _ in ()).throw(
                ValueError(name)))
        self.assertEqual(stats["columns"]["a"]["mean"], 1e308)

    def test_huge_int_mean_does_not_crash(self):
        digits = "9" * 400
        path = self.dir / "huge.csv"
        path.write_text(f"a\n{digits}\n{digits}\n", encoding="utf-8")
        code, out, err = run_cli(str(path), "--stats")
        self.assertEqual(code, 0, msg=err)
        self.assertNotIn("Traceback", err)
        stats = json.loads(out)
        self.assertEqual(stats["columns"]["a"]["mean"], int(digits))

    def test_unit_mean_edge_cases(self):
        # Cancellation through overflow: exact mean is finite.
        self.assertEqual(
            csv_to_json.column_stats([1e308, 1e308, -1e308])["mean"],
            1e308 / 3)
        # Non-integer mean beyond float range rounds to nearest int.
        huge = 10 ** 400
        self.assertEqual(
            csv_to_json.column_stats([huge, huge + 1])["mean"], huge)
        # Ordinary means are unchanged floats.
        self.assertEqual(csv_to_json.column_stats([1, 2])["mean"], 1.5)
        self.assertIsInstance(
            csv_to_json.column_stats([2, 4])["mean"], float)


class TransposeTests(unittest.TestCase):
    """--transpose (v1.14.0): flip the final table, rows <-> columns.

    Each original column becomes one output row {"column": name,
    "row_1": ..., "row_2": ...}; it runs last, after every flag that
    shapes the original orientation, and conflicts (exit 2) with
    --nested/--group-by/--stats, whose outputs are not flat tables.
    """

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "data.csv"
        self.csv.write_text(
            "name,age,active,score\n"
            "Ada,36,true,9.5\n"
            "Grace,28,false,\n"
            "Alan,41,true,8\n",
            encoding="utf-8")
        self.json = self.dir / "data.json"
        self.json.write_text(
            '[{"name": "Ada", "age": 36}, {"name": "Grace", "age": 28}]\n',
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _json(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def _csv(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return out

    def test_basic_csv_to_json_preserves_types_and_order(self):
        rows = self._json(self.csv, "--transpose")
        self.assertEqual(rows, [
            {"column": "name", "row_1": "Ada", "row_2": "Grace",
             "row_3": "Alan"},
            {"column": "age", "row_1": 36, "row_2": 28, "row_3": 41},
            {"column": "active", "row_1": True, "row_2": False,
             "row_3": True},
            {"column": "score", "row_1": 9.5, "row_2": None, "row_3": 8},
        ])
        self.assertEqual([list(r) for r in rows],
                         [["column", "row_1", "row_2", "row_3"]] * 4)

    def test_column_named_column_or_row_1_cannot_collide(self):
        # Original names are values under "column", never output
        # keys, so even these names transpose cleanly.
        path = self.dir / "odd.csv"
        path.write_text("column,row_1\nx,y\n", encoding="utf-8")
        self.assertEqual(self._json(path, "--transpose"), [
            {"column": "column", "row_1": "x"},
            {"column": "row_1", "row_1": "y"},
        ])

    def test_short_csv_row_pads_with_null(self):
        path = self.dir / "short.csv"
        path.write_text("a,b,c\n1,2\n3,4,5\n", encoding="utf-8")
        self.assertEqual(self._json(path, "--transpose"), [
            {"column": "a", "row_1": 1, "row_2": 3},
            {"column": "b", "row_1": 2, "row_2": 4},
            {"column": "c", "row_1": None, "row_2": 5},
        ])

    def test_no_surviving_rows_still_lists_columns(self):
        # Header-only, a filter matching nothing, and --limit 0 all
        # transpose to one {"column": name} row per column — the
        # header is data once transposed, so it is not dropped.
        header_only = self.dir / "header.csv"
        header_only.write_text("name,age\n", encoding="utf-8")
        expected = [{"column": "name"}, {"column": "age"}]
        self.assertEqual(self._json(header_only, "--transpose"), expected)
        self.assertEqual(
            self._json(self.csv, "--transpose", "--filter", "name=Zed",
                       "--columns", "name,age"),
            expected)
        self.assertEqual(
            self._json(self.csv, "--transpose", "--limit", "0",
                       "--columns", "age,name", "--rename", "age=years"),
            [{"column": "years"}, {"column": "name"}])

    def test_composes_with_original_orientation_flags(self):
        # Filter/sort/columns/rename/window all shape the original
        # table; only the surviving table is flipped. Filter
        # active=true (Ada, Alan), sort by age (Ada, Alan), keep
        # name+age renamed, window takes both.
        rows = self._json(
            self.csv, "--transpose", "--filter", "active=true",
            "--sort-by", "age", "--columns", "age,name",
            "--rename", "age=years", "--offset", "0", "--limit", "2")
        self.assertEqual(rows, [
            {"column": "years", "row_1": 36, "row_2": 41},
            {"column": "name", "row_1": "Ada", "row_2": "Alan"},
        ])

    def test_composes_with_fill_missing_dedupe_and_no_infer(self):
        path = self.dir / "dup.csv"
        path.write_text("a,b\n1,\n1,\n2,x\n", encoding="utf-8")
        code, out, err = run_cli(str(path), "--transpose",
                                 "--fill-missing", "N/A", "--dedupe")
        self.assertEqual(code, 0, msg=err)
        self.assertIn("removed 1 duplicate", err)
        self.assertEqual(json.loads(out), [
            {"column": "a", "row_1": 1, "row_2": 2},
            {"column": "b", "row_1": "N/A", "row_2": "x"},
        ])
        rows = self._json(self.csv, "--transpose", "--no-infer",
                          "--columns", "age", "--limit", "1")
        self.assertEqual(rows, [{"column": "age", "row_1": "36"}])

    def test_to_csv_basic_and_ragged_keys(self):
        out = self._csv(self.json, "--to-csv", "--transpose")
        self.assertEqual(out.splitlines(), [
            "column,row_1,row_2", "name,Ada,Grace", "age,36,28"])
        ragged = self.dir / "ragged.json"
        ragged.write_text(
            '[{"a": 1, "b": 2}, {"a": 3}, {"b": 4, "c": 5}]\n',
            encoding="utf-8")
        # Columns are the union of keys in first-appearance order;
        # a row missing a key pads with an empty cell.
        out = self._csv(ragged, "--to-csv", "--transpose")
        self.assertEqual(out.splitlines(), [
            "column,row_1,row_2,row_3",
            "a,1,3,", "b,2,,4", "c,,,5"])

    def test_to_csv_composes_and_empty_window(self):
        out = self._csv(self.json, "--to-csv", "--transpose",
                        "--columns", "age,name", "--rename", "age=years",
                        "--sort-by", "age", "--delimiter", ";")
        self.assertEqual(out.splitlines(), [
            "column;row_1;row_2", "years;28;36", "name;Grace;Ada"])
        # Zero surviving rows: a "column"-only CSV, one line per
        # original column (unlike plain --to-csv --limit 0).
        out = self._csv(self.json, "--to-csv", "--transpose",
                        "--limit", "0")
        self.assertEqual(out.splitlines(), ["column", "name", "age"])
        out = self._csv(self.json, "--to-csv", "--transpose",
                        "--filter", "name=Zed")
        self.assertEqual(out.splitlines(), ["column", "name", "age"])

    def test_conflicts_are_usage_errors(self):
        for extra in (("--nested",), ("--group-by", "name"),
                      ("--stats",)):
            code, out, err = run_cli(str(self.csv), "--transpose",
                                     *extra)
            self.assertEqual(code, 2, msg=(extra, err))
            self.assertIn("--transpose cannot be combined with", err)
            self.assertEqual(out, "")

    def test_transpose_unit(self):
        self.assertEqual(
            csv_to_json.transpose_rows(
                [{"a": 1}, {"b": 2}], ["a", "b"]),
            [{"column": "a", "row_1": 1, "row_2": None},
             {"column": "b", "row_1": None, "row_2": 2}])
        self.assertEqual(csv_to_json.transpose_rows([], ["a", "b"]),
                         [{"column": "a"}, {"column": "b"}])
        self.assertEqual(
            csv_to_json.transpose_rows([{"a": 1}], []), [])

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_transpose_xlsx(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "age"])
        ws.append(["Ada", 36])
        ws.append(["Grace", 28])
        path = self.dir / "data.xlsx"
        wb.save(path)
        self.assertEqual(self._json(path, "--transpose"), [
            {"column": "name", "row_1": "Ada", "row_2": "Grace"},
            {"column": "age", "row_1": 36, "row_2": 28},
        ])
        # Header-only sheet: columns still list, like CSV.
        wb = openpyxl.Workbook()
        wb.active.append(["name", "age"])
        wb.save(path)
        self.assertEqual(self._json(path, "--transpose"),
                         [{"column": "name"}, {"column": "age"}])


class HugeIntJsonTests(unittest.TestCase):
    """--to-csv with an integer past Python's int<->str digit cap
    (v1.14.0 fix): json.loads raised a bare ValueError, which
    crashed with an uncaught traceback instead of a clean error."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_huge_int_rejected_cleanly(self):
        for text in ('[{"a": ' + "1" * 5000 + "}]",
                     '[{"a": -' + "9" * 5000 + "}]",
                     '[{"a": {"b": ' + "1" * 5000 + "}}]"):
            path = self.dir / "big.json"
            path.write_text(text, encoding="utf-8")
            code, out, err = run_cli(str(path), "--to-csv")
            self.assertEqual(code, 1, msg=err)
            self.assertIn("invalid JSON", err)
            self.assertIn("5000 digits", err)
            self.assertNotIn("Traceback", err)
            self.assertEqual(out, "")

    def test_large_but_convertible_int_still_works(self):
        digits = "9" * 400
        path = self.dir / "big.json"
        path.write_text(f'[{{"a": {digits}}}]\n', encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["a", digits])


class PivotUnpivotTests(unittest.TestCase):
    """--pivot / --unpivot (v1.15.0): reshape long <-> wide.

    --unpivot ID[,ID...] melts every non-ID column into
    variable/value rows; --pivot INDEX,COLUMN,VALUE spreads long
    rows wide (duplicate pairs are an error, exit 2). Both reshape
    mid-pipeline: --fill-missing/--filter/--sort-by name the
    original columns, --columns/--rename/--group-by/--dedupe/
    --limit/--offset/--nested/--stats/--transpose name the
    reshaped ones.
    """

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.wide = self.dir / "wide.csv"
        self.wide.write_text(
            "city,country,jan,feb\n"
            "Paris,FR,3,5\n"
            "Oslo,NO,9,\n",
            encoding="utf-8")
        self.long = self.dir / "long.csv"
        self.long.write_text(
            "city,month,rain\n"
            "Paris,jan,3\n"
            "Paris,feb,5\n"
            "Oslo,jan,9\n",
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _json(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def test_unpivot_basic_types_nulls_and_order(self):
        rows = self._json(self.wide, "--unpivot", "city,country")
        self.assertEqual(rows, [
            {"city": "Paris", "country": "FR",
             "variable": "jan", "value": 3},
            {"city": "Paris", "country": "FR",
             "variable": "feb", "value": 5},
            {"city": "Oslo", "country": "NO",
             "variable": "jan", "value": 9},
            # Null cells melt too — nothing is silently dropped.
            {"city": "Oslo", "country": "NO",
             "variable": "feb", "value": None},
        ])
        # ID fields come in the order named, not header order.
        rows = self._json(self.wide, "--unpivot", "country,city",
                          "--limit", "1")
        self.assertEqual(list(rows[0]),
                         ["country", "city", "variable", "value"])

    def test_pivot_basic_missing_cell_pads_null(self):
        rows = self._json(self.long, "--pivot", "city,month,rain")
        self.assertEqual(rows, [
            {"city": "Paris", "jan": 3, "feb": 5},
            {"city": "Oslo", "jan": 9, "feb": None},
        ])
        self.assertEqual([list(r) for r in rows],
                         [["city", "jan", "feb"]] * 2)

    def test_pivot_first_seen_order_and_sort_by_original(self):
        path = self.dir / "order.csv"
        path.write_text(
            "city,month,rain\n"
            "Oslo,feb,1\nParis,jan,3\nOslo,jan,9\nParis,feb,5\n",
            encoding="utf-8")
        rows = self._json(path, "--pivot", "city,month,rain")
        self.assertEqual([r["city"] for r in rows], ["Oslo", "Paris"])
        self.assertEqual(list(rows[0]), ["city", "feb", "jan"])
        # --sort-by names the original columns: sorting by month
        # orders the pivoted columns, by city the pivoted rows.
        rows = self._json(path, "--pivot", "city,month,rain",
                          "--sort-by", "month")
        self.assertEqual(list(rows[0]), ["city", "feb", "jan"])
        rows = self._json(path, "--pivot", "city,month,rain",
                          "--sort-by", "city")
        self.assertEqual([r["city"] for r in rows], ["Oslo", "Paris"])
        self.assertEqual(rows[1], {"city": "Paris", "feb": 5, "jan": 3})

    def test_pivot_types_and_text_keyed_merging(self):
        # INDEX/COLUMN match as rendered text (36 == "36", true ==
        # "true"); the output INDEX keeps the first-seen type and
        # COLUMN values render as column names.
        path = self.dir / "types.json"
        path.write_text(
            '[{"id": 36, "k": true, "v": 1},'
            ' {"id": "36", "k": "x", "v": 2},'
            ' {"id": 7, "k": "true", "v": 3},'
            ' {"id": 7, "k": null, "v": 4}]\n',
            encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--pivot", "id,k,v")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(),
                         ["id,true,x,", "36,1,2,", "7,3,,4"])

    def test_pivot_extra_columns_ignored(self):
        path = self.dir / "extra.csv"
        path.write_text(
            "city,month,rain,note\nParis,jan,3,a\nParis,feb,5,b\n",
            encoding="utf-8")
        self.assertEqual(
            self._json(path, "--pivot", "city,month,rain"),
            [{"city": "Paris", "jan": 3, "feb": 5}])

    def test_pivot_duplicate_pair_is_exit_2(self):
        path = self.dir / "dup.csv"
        # Even byte-identical rows duplicate the pair: no silent
        # overwrite, no aggregation.
        path.write_text(
            "city,month,rain\nParis,jan,3\nParis,jan,3\n",
            encoding="utf-8")
        code, out, err = run_cli(str(path), "--pivot",
                                 "city,month,rain")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("duplicate (city, month) pair", err)
        self.assertEqual(out, "")

    def test_pivot_column_value_colliding_with_index_is_exit_2(self):
        path = self.dir / "clash.csv"
        path.write_text("city,month,rain\nParis,city,3\n",
                        encoding="utf-8")
        code, out, err = run_cli(str(path), "--pivot",
                                 "city,month,rain")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("collides with the index column name", err)
        self.assertEqual(out, "")

    def test_spec_errors(self):
        # Malformed specs are usage errors (exit 2).
        for extra in (("--pivot", "city,month"),
                      ("--pivot", "city,month,rain,extra"),
                      ("--pivot", "city,city,rain"),
                      ("--pivot", "city,,rain"),
                      ("--unpivot", "city,,country"),
                      ("--unpivot", "city,city"),
                      ("--pivot", "city,month,rain",
                       "--unpivot", "city")):
            code, out, err = run_cli(str(self.long), *extra)
            self.assertEqual(code, 2, msg=(extra, err))
            self.assertEqual(out, "")
        # Unknown names error like --columns (exit 1), even when
        # --filter empties the result.
        for extra in (("--pivot", "city,month,nope"),
                      ("--unpivot", "nope"),
                      ("--pivot", "city,month,rain",
                       "--filter", "city=Zed", "--columns", "nope"),
                      ("--unpivot", "city", "--filter", "city=Zed",
                       "--rename", "nope=x")):
            code, out, err = run_cli(str(self.long), *extra)
            self.assertEqual(code, 1, msg=(extra, err))
            self.assertIn("unknown column", err)
            self.assertEqual(out, "")

    def test_unpivot_id_collisions_and_nothing_to_melt(self):
        path = self.dir / "odd.csv"
        path.write_text("value,jan\nx,3\n", encoding="utf-8")
        code, _, err = run_cli(str(path), "--unpivot", "value")
        self.assertEqual(code, 1, msg=err)
        self.assertIn("collide with the generated", err)
        code, _, err = run_cli(str(self.wide), "--unpivot",
                               "city,country,jan,feb")
        self.assertEqual(code, 1, msg=err)
        self.assertIn("no column to melt", err)

    def test_composes_with_filter_window_columns_rename(self):
        # --filter names original columns; --limit counts melted
        # rows; --columns/--rename name the melted columns.
        rows = self._json(
            self.wide, "--unpivot", "city",
            "--filter", "country=FR", "--limit", "2",
            "--columns", "variable,value",
            "--rename", "variable=month")
        self.assertEqual(rows, [{"month": "country", "value": "FR"},
                                {"month": "jan", "value": 3}])
        # --offset windows pivoted rows.
        rows = self._json(self.long, "--pivot", "city,month,rain",
                          "--offset", "1",
                          "--columns", "feb,city",
                          "--rename", "city=town")
        self.assertEqual(rows, [{"feb": None, "town": "Oslo"}])

    def test_composes_with_fill_missing_no_infer_dedupe(self):
        rows = self._json(self.wide, "--unpivot", "city,country",
                          "--fill-missing", "0", "--no-infer")
        self.assertEqual(rows[-1]["value"], "0")
        self.assertEqual(rows[0]["value"], "3")
        # --dedupe sees the reshaped rows.
        path = self.dir / "dupwide.csv"
        path.write_text("city,jan\nParis,3\nParis,3\n",
                        encoding="utf-8")
        code, out, err = run_cli(str(path), "--unpivot", "city",
                                 "--dedupe")
        self.assertEqual(code, 0, msg=err)
        self.assertIn("removed 1 duplicate", err)
        self.assertEqual(json.loads(out),
                         [{"city": "Paris", "variable": "jan",
                           "value": 3}])

    def test_composes_with_group_stats_transpose_nested(self):
        grouped = self._json(self.wide, "--unpivot", "city",
                             "--group-by", "variable",
                             "--columns", "city,value")
        self.assertEqual(list(grouped),
                         ["country", "jan", "feb"])
        self.assertEqual(grouped["jan"],
                         [{"city": "Paris", "value": 3},
                          {"city": "Oslo", "value": 9}])
        stats = self._json(self.long, "--pivot", "city,month,rain",
                           "--stats")
        self.assertEqual(stats["rows"], 2)
        self.assertEqual(stats["columns"]["feb"],
                         {"type": "number", "count": 1, "null": 1,
                          "distinct": 1, "min": 5, "max": 5,
                          "mean": 5.0})
        rows = self._json(self.long, "--pivot", "city,month,rain",
                          "--transpose")
        self.assertEqual(rows, [
            {"column": "city", "row_1": "Paris", "row_2": "Oslo"},
            {"column": "jan", "row_1": 3, "row_2": 9},
            {"column": "feb", "row_1": 5, "row_2": None},
        ])
        # --nested nests reshaped names (a dotted ID column).
        path = self.dir / "dotted.csv"
        path.write_text("user.name,jan\nAda,3\n", encoding="utf-8")
        self.assertEqual(
            self._json(path, "--unpivot", "user.name", "--nested"),
            [{"user": {"name": "Ada"}, "variable": "jan",
              "value": 3}])

    def test_empty_results(self):
        header_only = self.dir / "header.csv"
        header_only.write_text("city,jan,feb\n", encoding="utf-8")
        self.assertEqual(self._json(header_only, "--unpivot", "city"),
                         [])
        long_header = self.dir / "longheader.csv"
        long_header.write_text("city,month,rain\n", encoding="utf-8")
        self.assertEqual(
            self._json(long_header, "--pivot", "city,month,rain"),
            [])
        # Reshaped columns are known with zero rows: --stats names
        # them (all-zero counts) and --transpose lists them.
        stats = self._json(header_only, "--unpivot", "city",
                           "--stats")
        self.assertEqual(list(stats["columns"]),
                         ["city", "variable", "value"])
        self.assertEqual(stats["rows"], 0)
        self.assertEqual(
            self._json(header_only, "--unpivot", "city",
                       "--transpose"),
            [{"column": "city"}, {"column": "variable"},
             {"column": "value"}])
        self.assertEqual(
            self._json(long_header, "--pivot", "city,month,rain",
                       "--transpose"),
            [{"column": "city"}])

    def test_to_csv_pivot_unpivot_and_empty_window(self):
        path = self.dir / "wide.json"
        path.write_text(
            '[{"city": "Paris", "jan": 3, "feb": 5},'
            ' {"city": "Oslo", "jan": 9}]\n',
            encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--unpivot", "city")
        self.assertEqual(code, 0, msg=err)
        # Ragged JSON keys melt as empty cells.
        self.assertEqual(out.splitlines(), [
            "city,variable,value",
            "Paris,jan,3", "Paris,feb,5",
            "Oslo,jan,9", "Oslo,feb,",
        ])
        # A reshaped table's columns are known with zero rows, so
        # --limit 0 still writes the header (unlike plain --to-csv).
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--unpivot", "city", "--limit", "0")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["city,variable,value"])
        long_json = self.dir / "long.json"
        long_json.write_text(
            '[{"city": "Paris", "month": "jan", "rain": 3}]\n',
            encoding="utf-8")
        code, out, err = run_cli(str(long_json), "--to-csv",
                                 "--pivot", "city,month,rain",
                                 "--limit", "0")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["city,jan"])
        code, out, err = run_cli(str(long_json), "--to-csv",
                                 "--pivot", "city,month,rain",
                                 "--filter", "city=Zed")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["city"])

    def test_round_trip_unpivot_then_pivot(self):
        melted, columns = csv_to_json.unpivot_rows(
            [{"city": "Paris", "jan": 3, "feb": 5},
             {"city": "Oslo", "jan": 9, "feb": None}],
            ["city", "jan", "feb"], ["city"])
        self.assertEqual(columns, ["city", "variable", "value"])
        pivoted, columns = csv_to_json.pivot_rows(
            melted, "city", "variable", "value")
        self.assertEqual(columns, ["city", "jan", "feb"])
        self.assertEqual(pivoted, [
            {"city": "Paris", "jan": 3, "feb": 5},
            {"city": "Oslo", "jan": 9, "feb": None},
        ])
        self.assertEqual(csv_to_json.pivot_rows([], "a", "b", "c"),
                         ([], ["a"]))
        self.assertEqual(
            csv_to_json.unpivot_rows([], ["a", "b"], ["a"]),
            ([], ["a", "variable", "value"]))
        with self.assertRaises(csv_to_json.PivotConflictError):
            csv_to_json.pivot_rows(
                [{"a": 1, "b": 2, "c": 3}, {"a": 1, "b": 2, "c": 4}],
                "a", "b", "c")

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_xlsx_pivot_unpivot(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["city", "jan", "feb"])
        ws.append(["Paris", 3, 5])
        ws.append(["Oslo", 9, None])
        path = self.dir / "data.xlsx"
        wb.save(path)
        self.assertEqual(self._json(path, "--unpivot", "city"), [
            {"city": "Paris", "variable": "jan", "value": 3},
            {"city": "Paris", "variable": "feb", "value": 5},
            {"city": "Oslo", "variable": "jan", "value": 9},
            {"city": "Oslo", "variable": "feb", "value": None},
        ])
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["city", "month", "rain"])
        ws.append(["Paris", "jan", 3])
        ws.append(["Oslo", "jan", 9])
        wb.save(path)
        self.assertEqual(
            self._json(path, "--pivot", "city,month,rain"),
            [{"city": "Paris", "jan": 3},
             {"city": "Oslo", "jan": 9}])


class AggregateRollingTests(unittest.TestCase):
    """--aggregate / --rolling (v1.16.0): collapse to aggregates
    (optionally per --group-by group, flat rows) and append
    trailing-window columns. Both repeatable, work for CSV,
    .xlsx, and --to-csv, run after --pivot/--unpivot, and
    validate columns/funcs as usage errors (exit 2). Plus the
    v1.16.0 --sort-by fix: an empty string sorts with null,
    first, as documented."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.sales = self.dir / "sales.csv"
        self.sales.write_text(
            "city,amount,note\n"
            "Paris,10,a\nParis,,b\nOslo,5,c\nParis,20,d\nOslo,7,e\n",
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _json(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def test_aggregate_no_group_all_funcs(self):
        rows = self._json(
            self.sales,
            "--aggregate", "amount:sum", "--aggregate", "amount:avg",
            "--aggregate", "amount:min", "--aggregate", "amount:max",
            "--aggregate", "amount:count",
            "--aggregate", "note:count")
        # Empty amount is skipped by sum/avg/min/max and by count;
        # note:count counts every non-empty cell.
        self.assertEqual(rows, [{
            "amount_sum": 42, "amount_avg": 10.5, "amount_min": 5,
            "amount_max": 20, "amount_count": 4, "note_count": 5}])
        self.assertEqual(list(rows[0]),
                         ["amount_sum", "amount_avg", "amount_min",
                          "amount_max", "amount_count", "note_count"])

    def test_aggregate_group_by_flat_rows_first_seen(self):
        rows = self._json(self.sales, "--group-by", "city",
                          "--aggregate", "amount:sum",
                          "--aggregate", "amount:count")
        self.assertEqual(rows, [
            {"city": "Paris", "amount_sum": 30, "amount_count": 2},
            {"city": "Oslo", "amount_sum": 12, "amount_count": 2}])
        # Groups match as rendered text (36 == "36"), the output
        # group value keeps the first-seen type, empty groups
        # under "" — via --to-csv, where --group-by is valid as
        # the aggregate key.
        path = self.dir / "types.json"
        path.write_text(
            '[{"id": 36, "v": 1}, {"id": "36", "v": 2},'
            ' {"id": null, "v": 3}, {"v": 4}]\n', encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--group-by", "id",
                                 "--aggregate", "v:sum")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(),
                         ["id,v_sum", "36,3", ",7"])

    def test_aggregate_empty_input(self):
        header = self.dir / "header.csv"
        header.write_text("city,amount\n", encoding="utf-8")
        # No group: one row even with no data.
        self.assertEqual(
            self._json(header, "--aggregate", "amount:sum",
                       "--aggregate", "amount:avg",
                       "--aggregate", "amount:min",
                       "--aggregate", "amount:count"),
            [{"amount_sum": 0, "amount_avg": None,
              "amount_min": None, "amount_count": 0}])
        # With a group: no groups, no rows.
        self.assertEqual(
            self._json(header, "--group-by", "city",
                       "--aggregate", "amount:sum"), [])
        # A --filter matching nothing behaves the same, and an
        # unknown aggregate column still errors (exit 2).
        self.assertEqual(
            self._json(self.sales, "--filter", "city=Zed",
                       "--aggregate", "amount:sum"),
            [{"amount_sum": 0}])
        code, _, err = run_cli(str(self.sales), "--filter",
                               "city=Zed", "--aggregate", "nope:sum")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("unknown column", err)

    def test_aggregate_numeric_strings_and_overflow(self):
        # --no-infer cells are strings; numeric ones aggregate.
        rows = self._json(self.sales, "--no-infer",
                          "--aggregate", "amount:sum",
                          "--aggregate", "amount:min")
        self.assertEqual(rows, [{"amount_sum": 42, "amount_min": 5}])
        # Sums/averages never emit bare Infinity.
        path = self.dir / "big.csv"
        path.write_text("a\n1e308\n1e308\n", encoding="utf-8")
        rows = self._json(path, "--aggregate", "a:sum",
                          "--aggregate", "a:avg")
        self.assertEqual(rows[0]["a_avg"], 1e308)
        self.assertGreater(rows[0]["a_sum"], 10 ** 308)
        code, out, err = run_cli(str(path), "--aggregate", "a:sum")
        self.assertEqual(code, 0, msg=err)
        self.assertNotIn("Infinity", out)

    def test_aggregate_spec_and_data_errors_exit_2(self):
        for extra in (("--aggregate", "nope:sum"),
                      ("--aggregate", "amount:median"),
                      ("--aggregate", "amount"),
                      ("--aggregate", ":sum"),
                      ("--aggregate", "amount:sum",
                       "--aggregate", "amount:SUM"),
                      # Non-numeric / boolean cells under a
                      # numeric func are never silently skipped.
                      ("--aggregate", "note:sum"),
                      ("--group-by", "amount_sum",
                       "--aggregate", "amount:sum")):
            # The last case needs an amount_sum column to group
            # by; give it its own file below.
            if "amount_sum" in extra:
                continue
            code, out, err = run_cli(str(self.sales), *extra)
            self.assertEqual(code, 2, msg=(extra, err))
            self.assertEqual(out, "")
        path = self.dir / "clash.csv"
        path.write_text("amount_sum,amount\nx,1\n", encoding="utf-8")
        code, _, err = run_cli(str(path), "--group-by", "amount_sum",
                               "--aggregate", "amount:sum")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("collide with the --group-by column", err)
        bool_path = self.dir / "bool.csv"
        bool_path.write_text("flag\ntrue\nfalse\n", encoding="utf-8")
        code, _, err = run_cli(str(bool_path),
                               "--aggregate", "flag:sum")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("boolean", err)
        # ...but count counts booleans/strings fine.
        self.assertEqual(
            self._json(bool_path, "--aggregate", "flag:count"),
            [{"flag_count": 2}])

    def test_rolling_basic_partial_windows_and_nulls(self):
        rows = self._json(self.sales,
                          "--rolling", "amount:2:sum",
                          "--rolling", "amount:2:avg",
                          "--rolling", "amount:3:count",
                          "--rolling", "amount:2:min",
                          "--rolling", "amount:2:max")
        self.assertEqual(
            [r["amount_rolling_2_sum"] for r in rows],
            [10, 10, 5, 25, 27])
        self.assertEqual(
            [r["amount_rolling_2_avg"] for r in rows],
            [10.0, 10.0, 5.0, 12.5, 13.5])
        self.assertEqual(
            [r["amount_rolling_3_count"] for r in rows],
            [1, 1, 2, 2, 3])
        self.assertEqual(
            [r["amount_rolling_2_min"] for r in rows],
            [10, 10, 5, 5, 7])
        self.assertEqual(
            [r["amount_rolling_2_max"] for r in rows],
            [10, 10, 5, 20, 20])
        # Original columns/order untouched, generated appended.
        self.assertEqual(list(rows[0])[:3], ["city", "amount", "note"])
        # Window 1 is the value itself; a window past the start
        # is partial, not padded; all-empty window sum 0/avg null.
        path = self.dir / "gaps.csv"
        path.write_text("a,b\n,x\n,y\n3,z\n", encoding="utf-8")
        rows = self._json(path, "--rolling", "a:2:sum",
                          "--rolling", "a:2:avg",
                          "--rolling", "a:99:count")
        self.assertEqual([r["a_rolling_2_sum"] for r in rows],
                         [0, 0, 3])
        self.assertEqual([r["a_rolling_2_avg"] for r in rows],
                         [None, None, 3.0])
        self.assertEqual([r["a_rolling_99_count"] for r in rows],
                         [0, 0, 1])

    def test_rolling_per_group_and_chained(self):
        grouped = self._json(self.sales, "--group-by", "city",
                             "--rolling", "amount:2:sum")
        # Windows never cross the Paris/Oslo boundary.
        self.assertEqual(
            [r["amount_rolling_2_sum"] for r in grouped["Paris"]],
            [10, 10, 20])
        self.assertEqual(
            [r["amount_rolling_2_sum"] for r in grouped["Oslo"]],
            [5, 12])
        # A later spec may roll an earlier rolling column.
        rows = self._json(self.sales, "--rolling", "amount:2:sum",
                          "--rolling",
                          "amount_rolling_2_sum:2:max")
        self.assertEqual(
            [r["amount_rolling_2_sum_rolling_2_max"] for r in rows],
            [10, 10, 10, 25, 27])

    def test_rolling_spec_and_data_errors_exit_2(self):
        for extra in (("--rolling", "nope:2:sum"),
                      ("--rolling", "amount:2:median"),
                      ("--rolling", "amount:0:sum"),
                      ("--rolling", "amount:-1:sum"),
                      ("--rolling", "amount:2.5:sum"),
                      ("--rolling", "amount:sum"),
                      ("--rolling", "amount:2:sum",
                       "--rolling", "amount:2:sum"),
                      ("--rolling", "note:2:sum")):
            code, out, err = run_cli(str(self.sales), *extra)
            self.assertEqual(code, 2, msg=(extra, err))
            self.assertEqual(out, "")
        # Generated name already present in the input.
        path = self.dir / "clash.csv"
        path.write_text("amount,amount_rolling_2_sum\n1,9\n",
                        encoding="utf-8")
        code, _, err = run_cli(str(path), "--rolling",
                               "amount:2:sum")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("already exists", err)

    def test_composes_with_pipeline(self):
        # --filter/--sort-by name originals; rolling computed
        # before the window; --limit counts aggregated rows.
        rows = self._json(self.sales, "--filter", "city=Paris",
                          "--sort-by", "amount",
                          "--rolling", "amount:2:sum",
                          "--limit", "2",
                          "--columns", "amount,amount_rolling_2_sum",
                          "--rename", "amount_rolling_2_sum=run")
        self.assertEqual(rows, [{"amount": None, "run": 0},
                                {"amount": 10, "run": 10}])
        rows = self._json(self.sales, "--group-by", "city",
                          "--aggregate", "amount:sum",
                          "--limit", "1", "--offset", "1",
                          "--columns", "amount_sum",
                          "--rename", "amount_sum=total")
        self.assertEqual(rows, [{"total": 12}])
        # Rolling feeds aggregate; aggregate lifts the
        # --stats/--transpose bans on --group-by.
        rows = self._json(self.sales, "--group-by", "city",
                          "--rolling", "amount:2:sum",
                          "--aggregate",
                          "amount_rolling_2_sum:max")
        self.assertEqual(rows, [
            {"city": "Paris", "amount_rolling_2_sum_max": 20},
            {"city": "Oslo", "amount_rolling_2_sum_max": 12}])
        stats = self._json(self.sales, "--group-by", "city",
                           "--aggregate", "amount:sum", "--stats")
        self.assertEqual(stats["rows"], 2)
        self.assertEqual(stats["columns"]["amount_sum"]["max"], 30)
        rows = self._json(self.sales, "--group-by", "city",
                          "--aggregate", "amount:sum", "--transpose")
        self.assertEqual(rows, [
            {"column": "city", "row_1": "Paris", "row_2": "Oslo"},
            {"column": "amount_sum", "row_1": 30, "row_2": 12}])
        # Without --aggregate those bans still apply.
        for extra in (("--group-by", "city", "--rolling",
                       "amount:2:sum", "--stats"),
                      ("--group-by", "city", "--transpose"),
                      ("--group-by", "city", "--rolling",
                       "amount:2:sum", "--transpose")):
            code, _, err = run_cli(str(self.sales), *extra)
            self.assertEqual(code, 2, msg=(extra, err))
        # --fill-missing runs first, so filled values aggregate.
        rows = self._json(self.sales, "--fill-missing", "0",
                          "--aggregate", "amount:count")
        self.assertEqual(rows, [{"amount_count": 5}])
        # --nested nests aggregated names; --dedupe sees them.
        path = self.dir / "dotted.csv"
        path.write_text("user.amount\n3\n4\n", encoding="utf-8")
        self.assertEqual(
            self._json(path, "--aggregate", "user.amount:sum",
                       "--nested"),
            [{"user": {"amount_sum": 7}}])

    def test_composes_with_pivot_unpivot(self):
        wide = self.dir / "wide.csv"
        wide.write_text("city,jan,feb\nParis,3,5\nOslo,9,\n",
                        encoding="utf-8")
        # Melt, then aggregate the melted value per variable.
        rows = self._json(wide, "--unpivot", "city",
                          "--group-by", "variable",
                          "--aggregate", "value:sum")
        self.assertEqual(rows, [{"variable": "jan", "value_sum": 12},
                                {"variable": "feb", "value_sum": 5}])
        long = self.dir / "long.csv"
        long.write_text("city,month,rain\nParis,jan,3\n"
                        "Paris,feb,5\nOslo,jan,9\n", encoding="utf-8")
        rows = self._json(long, "--pivot", "city,month,rain",
                          "--aggregate", "jan:avg")
        self.assertEqual(rows, [{"jan_avg": 6.0}])

    def test_to_csv_aggregate_rolling_and_empty(self):
        path = self.dir / "data.json"
        path.write_text(
            '[{"city": "Paris", "amount": 10},'
            ' {"city": "Paris", "amount": 20},'
            ' {"city": "Oslo", "amount": 5}]\n', encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--group-by", "city",
                                 "--aggregate", "amount:sum")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(),
                         ["city,amount_sum", "Paris,30", "Oslo,5"])
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--rolling", "amount:2:sum",
                                 "--columns", "amount_rolling_2_sum")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(),
                         ["amount_rolling_2_sum", "10", "30", "25"])
        # --group-by without --aggregate is still a usage error
        # in --to-csv mode.
        code, _, err = run_cli(str(path), "--to-csv",
                               "--group-by", "city")
        self.assertEqual(code, 2, msg=err)
        # Known columns: --limit 0 still writes the header.
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--group-by", "city",
                                 "--aggregate", "amount:sum",
                                 "--limit", "0")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines(), ["city,amount_sum"])

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_xlsx_aggregate_rolling(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["city", "amount"])
        ws.append(["Paris", 10])
        ws.append(["Paris", None])
        ws.append(["Oslo", 5])
        path = self.dir / "data.xlsx"
        wb.save(path)
        self.assertEqual(
            self._json(path, "--group-by", "city",
                       "--aggregate", "amount:sum",
                       "--aggregate", "amount:count"),
            [{"city": "Paris", "amount_sum": 10, "amount_count": 1},
             {"city": "Oslo", "amount_sum": 5, "amount_count": 1}])
        rows = self._json(path, "--rolling", "amount:2:sum")
        self.assertEqual([r["amount_rolling_2_sum"] for r in rows],
                         [10, 10, 5])

    def test_unit_aggregate_rolling(self):
        rows, columns = csv_to_json.aggregate_rows(
            [{"g": "a", "v": 1}, {"g": "a", "v": None},
             {"g": "b", "v": 4}],
            [("v", "sum"), ("v", "count")], group_by="g")
        self.assertEqual(columns, ["g", "v_sum", "v_count"])
        self.assertEqual(rows, [{"g": "a", "v_sum": 1, "v_count": 1},
                                {"g": "b", "v_sum": 4, "v_count": 1}])
        self.assertEqual(
            csv_to_json.aggregate_rows([], [("v", "avg")]),
            ([{"v_avg": None}], ["v_avg"]))
        rows, added = csv_to_json.rolling_rows(
            [{"v": 3}, {"v": 1}, {"v": 4}], [("v", 2, "min")])
        self.assertEqual(added, ["v_rolling_2_min"])
        self.assertEqual([r["v_rolling_2_min"] for r in rows],
                         [3, 1, 1])
        with self.assertRaises(csv_to_json.AggregationError):
            csv_to_json.aggregate_rows([{"v": "x"}], [("v", "sum")])
        with self.assertRaises(csv_to_json.AggregationError):
            csv_to_json.rolling_rows([{"v": True}], [("v", 1, "sum")])

    def test_sort_by_empty_string_sorts_first(self):
        # v1.16.0 fix: "" is an empty cell and sorts with null,
        # before booleans/numbers/strings — it used to sort as a
        # string, after numbers.
        path = self.dir / "mixed.json"
        path.write_text(
            '[{"a": 10}, {"a": ""}, {"a": 2}, {"a": null},'
            ' {"a": true}, {"a": "x"}]\n', encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--sort-by", "a")
        self.assertEqual(code, 0, msg=err)
        # Both empty rows write as "" (a lone empty CSV field).
        self.assertEqual(out.splitlines(),
                         ["a", '""', '""', "true", "2", "10", "x"])
        self.assertEqual(csv_to_json._sort_key(""),
                         csv_to_json._sort_key(None))


class DeepNestingTests(unittest.TestCase):
    """Deeply nested input/output (v1.15.0 fix): a JSON value
    nested tens of thousands of levels deep crashed --to-csv with
    an uncaught RecursionError traceback from json.loads, and
    --nested on a header with thousands of dotted segments crashed
    the same way in json.dumps. Both are clean errors now."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_deep_json_rejected_cleanly(self):
        path = self.dir / "deep.json"
        path.write_text('[{"a": ' + "[" * 20000 + "1" + "]" * 20000
                        + "}]", encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv")
        self.assertEqual(code, 1, msg=err)
        self.assertIn("nested too deeply", err)
        self.assertNotIn("Traceback", err)
        self.assertEqual(out, "")

    def test_deep_nested_header_rejected_cleanly(self):
        path = self.dir / "deep.csv"
        path.write_text(".".join(["a"] * 5000) + "\n1\n",
                        encoding="utf-8")
        code, out, err = run_cli(str(path), "--nested")
        self.assertEqual(code, 1, msg=err)
        self.assertIn("nested too deeply", err)
        self.assertNotIn("Traceback", err)
        self.assertEqual(out, "")

    def test_moderate_nesting_still_works(self):
        path = self.dir / "ok.csv"
        path.write_text(".".join(["a"] * 100) + "\n1\n",
                        encoding="utf-8")
        code, out, err = run_cli(str(path), "--nested",
                                 "--indent", "0")
        self.assertEqual(code, 0, msg=err)
        value = json.loads(out)[0]
        for _ in range(99):
            value = value["a"]
        self.assertEqual(value, {"a": 1})
        path = self.dir / "ok.json"
        path.write_text('[{"a": ' + "[" * 100 + "1" + "]" * 100
                        + "}]", encoding="utf-8")
        code, out, err = run_cli(str(path), "--to-csv")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines()[0], "a")


class JoinTests(unittest.TestCase):
    """--join FILE --on COLUMN (v1.17.0): join a second CSV/.xlsx
    table onto the input by a shared key column, inner/left/
    right/full, duplicate keys cartesian, name collisions
    suffixed "_right", keys matched as rendered text. Runs right
    after reading, so every later flag names the joined table.
    Plus the v1.17.0 --delimiter fix: the quote character and
    line terminators are rejected (exit 2) instead of producing
    unparseable CSV / silently merging input columns."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.people = self.dir / "people.csv"
        self.people.write_text(
            "id,name,city\n1,Ada,Paris\n2,Grace,Oslo\n3,Alan,\n",
            encoding="utf-8")
        # Semicolon-delimited: the join file's delimiter is
        # auto-detected independently of the input's.
        self.scores = self.dir / "scores.csv"
        self.scores.write_text(
            "id;city;score\n1;Paris;9.5\n1;Lyon;8\n4;Rome;7\n",
            encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def _json(self, path, *extra):
        code, out, err = run_cli(str(path), *extra)
        self.assertEqual(code, 0, msg=err)
        return json.loads(out)

    def _join(self, *extra):
        return self._json(self.people, "--join", str(self.scores),
                          "--on", "id", *extra)

    def test_inner_join_collision_suffix_and_cartesian(self):
        rows = self._join()
        # Inner: only id 1 matches; its two right rows both pair
        # (duplicate keys are cartesian, right-file order). The
        # right "city" collides with the left one -> city_right;
        # types are inferred on both sides (score 9.5/8 numeric).
        self.assertEqual(rows, [
            {"id": 1, "name": "Ada", "city": "Paris",
             "city_right": "Paris", "score": 9.5},
            {"id": 1, "name": "Ada", "city": "Paris",
             "city_right": "Lyon", "score": 8},
        ])
        self.assertEqual(list(rows[0]),
                         ["id", "name", "city", "city_right", "score"])

    def test_left_right_full_unmatched_rows(self):
        left = self._join("--join-type", "left")
        self.assertEqual([r["id"] for r in left], [1, 1, 2, 3])
        self.assertEqual(left[2], {"id": 2, "name": "Grace",
                                   "city": "Oslo",
                                   "city_right": None, "score": None})
        right = self._join("--join-type", "RIGHT")
        # Unmatched right rows append after the pairs, left
        # fields null, key from the right row.
        self.assertEqual([r["id"] for r in right], [1, 1, 4])
        self.assertEqual(right[2], {"id": 4, "name": None,
                                    "city": None,
                                    "city_right": "Rome", "score": 7})
        full = self._join("--join-type", "full")
        self.assertEqual([r["id"] for r in full], [1, 1, 2, 3, 4])

    def test_no_infer_empty_fields_and_keys(self):
        rows = self._join("--join-type", "left", "--no-infer")
        self.assertEqual(rows[0]["id"], "1")
        self.assertEqual(rows[0]["score"], "9.5")
        # Unmatched fields are "" with --no-infer, like an empty
        # cell, not null.
        self.assertEqual(rows[2]["score"], "")
        self.assertEqual(rows[2]["city_right"], "")

    def test_suffix_repeats_until_unique(self):
        left = self.dir / "left.csv"
        left.write_text("id,name,name_right\n1,Ada,x\n",
                        encoding="utf-8")
        right = self.dir / "right.csv"
        right.write_text("id,name,name_right\n1,Bob,y\n",
                         encoding="utf-8")
        rows = self._json(left, "--join", str(right), "--on", "id")
        self.assertEqual(rows, [{"id": 1, "name": "Ada",
                                 "name_right": "x",
                                 "name_right_right": "Bob",
                                 "name_right_right_right": "y"}])

    def test_empty_key_matches_empty_key(self):
        left = self.dir / "left.csv"
        left.write_text("id,name\n,Ada\n1,Grace\n", encoding="utf-8")
        right = self.dir / "right.csv"
        right.write_text("id,city\n,Paris\n2,Oslo\n",
                         encoding="utf-8")
        rows = self._json(left, "--join", str(right), "--on", "id")
        self.assertEqual(rows, [{"id": None, "name": "Ada",
                                 "city": "Paris"}])

    def test_missing_key_column_is_exit_2(self):
        code, out, err = run_cli(str(self.people), "--join",
                                 str(self.scores), "--on", "nope")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("available columns in the input file", err)
        self.assertEqual(out, "")
        other = self.dir / "other.csv"
        other.write_text("code,city\n1,Paris\n", encoding="utf-8")
        code, out, err = run_cli(str(self.people), "--join",
                                 str(other), "--on", "id")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("available columns in the --join file", err)

    def test_join_usage_errors_are_exit_2(self):
        cases = [
            (str(self.people), "--on", "id"),
            (str(self.people), "--join-type", "left"),
            (str(self.people), "--join-type", "inner"),
            (str(self.people), "--join", str(self.scores)),
            (str(self.people), "--join", str(self.scores),
             "--on", "id", "--join-type", "outer"),
            (str(self.people), "--join", str(self.scores),
             "--join", str(self.scores), "--on", "id"),
            (str(self.people), "--join", str(self.scores),
             "--on", "id", "--on", "id"),
            (str(self.people), "--join", str(self.scores),
             "--on", "id", "--join-type", "left",
             "--join-type", "left"),
            (str(self.people), "--join", "data.json", "--on", "id"),
        ]
        for argv in cases:
            code, out, err = run_cli(*argv)
            self.assertEqual(code, 2, msg=f"{argv}: {err}")
            self.assertEqual(out, "")
        path = self.dir / "data.json"
        path.write_text('[{"id": 1}]\n', encoding="utf-8")
        code, _, err = run_cli(str(path), "--to-csv", "--join",
                               str(self.scores), "--on", "id")
        self.assertEqual(code, 2, msg=err)
        self.assertIn("--join only applies to CSV -> JSON", err)

    def test_join_file_problems_are_exit_1(self):
        code, _, err = run_cli(str(self.people), "--join",
                               str(self.dir / "missing.csv"),
                               "--on", "id")
        self.assertEqual(code, 1, msg=err)
        self.assertIn("--join file not found", err)
        bad = self.dir / "bad.csv"
        bad.write_text("id,city\n1,Paris,extra\n", encoding="utf-8")
        code, _, err = run_cli(str(self.people), "--join", str(bad),
                               "--on", "id")
        self.assertEqual(code, 1, msg=err)
        self.assertIn("--join file:", err)

    def test_composes_with_pipeline_flags(self):
        # --filter/--sort-by/--columns/--rename name joined
        # columns, including join-file and suffixed ones.
        rows = self._join("--filter", "score=8",
                          "--columns", "name,city_right",
                          "--rename", "city_right=alt_city")
        self.assertEqual(rows, [{"name": "Ada", "alt_city": "Lyon"}])
        rows = self._join("--join-type", "left",
                          "--sort-by", "score", "--limit", "2")
        # Null scores sort first; the window counts joined rows.
        self.assertEqual([r["id"] for r in rows], [2, 3])
        rows = self._join("--offset", "1")
        self.assertEqual([r["city_right"] for r in rows], ["Lyon"])
        # --fill-missing fills unmatched join fields too.
        rows = self._join("--join-type", "left",
                          "--fill-missing", "0", "--filter", "id=2")
        self.assertEqual(rows[0]["score"], 0)
        # --group-by and --aggregate see the joined table.
        grouped = self._join("--group-by", "city_right",
                             "--columns", "name")
        self.assertEqual(grouped, {"Paris": [{"name": "Ada"}],
                                   "Lyon": [{"name": "Ada"}]})
        rows = self._join("--aggregate", "score:sum")
        self.assertEqual(rows, [{"score_sum": 17.5}])
        # --dedupe and --nested likewise.
        rows = self._join("--columns", "name", "--dedupe")
        self.assertEqual(rows, [{"name": "Ada"}])
        # --stats summarises joined columns; an empty join still
        # names them (known from the two headers).
        stats = self._join("--filter", "name=Nobody", "--stats")
        self.assertEqual(stats["rows"], 0)
        self.assertEqual(list(stats["columns"]),
                         ["id", "name", "city", "city_right", "score"])
        # Unknown joined-column names error even on empty joins.
        code, _, err = run_cli(str(self.people), "--join",
                               str(self.scores), "--on", "id",
                               "--filter", "nope=1")
        self.assertEqual(code, 1, msg=err)
        self.assertIn("city_right", err)

    def test_header_only_sides(self):
        empty_right = self.dir / "empty.csv"
        empty_right.write_text("id,city,score\n", encoding="utf-8")
        rows = self._json(self.people, "--join", str(empty_right),
                          "--on", "id", "--join-type", "left")
        self.assertEqual(len(rows), 3)
        self.assertIsNone(rows[0]["score"])
        rows = self._json(self.people, "--join", str(empty_right),
                          "--on", "id")
        self.assertEqual(rows, [])

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_xlsx_on_either_side(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["id", "score"])
        ws.append([1, 9.5])
        ws.append([2, 7])
        book = self.dir / "scores.xlsx"
        wb.save(book)
        # CSV input joined with an .xlsx file (active sheet).
        rows = self._json(self.people, "--join", str(book),
                          "--on", "id")
        self.assertEqual([(r["name"], r["score"]) for r in rows],
                         [("Ada", 9.5), ("Grace", 7)])
        # .xlsx input joined with a CSV file.
        rows = self._json(book, "--join", str(self.people),
                          "--on", "id")
        self.assertEqual([(r["name"], r["score"]) for r in rows],
                         [("Ada", 9.5), ("Grace", 7)])

    def test_unit_join_rows_text_keys(self):
        # Keys match as rendered text: 36 == "36", True == "true".
        rows, columns = csv_to_json.join_rows(
            [{"id": 36, "a": 1}, {"id": True, "a": 2}], ["id", "a"],
            [{"id": "36", "b": 3}, {"id": "true", "b": 4}],
            ["id", "b"], "id")
        self.assertEqual(columns, ["id", "a", "b"])
        self.assertEqual(rows, [{"id": 36, "a": 1, "b": 3},
                                {"id": True, "a": 2, "b": 4}])
        with self.assertRaises(csv_to_json.JoinError):
            csv_to_json.join_rows([], ["id"], [], ["code"], "id")

    def test_delimiter_quote_and_newline_rejected(self):
        # v1.17.0 fix: these used to exit 0 — --to-csv wrote
        # unparseable CSV (delimiter == quote/terminator) and
        # CSV input silently merged every column into one.
        path = self.dir / "data.json"
        path.write_text('[{"a": 1, "b": 2}]\n', encoding="utf-8")
        for delim in ('"', "\n", "\r"):
            code, out, err = run_cli(str(path), "--to-csv",
                                     "--delimiter", delim)
            self.assertEqual(code, 2, msg=f"{delim!r}: {err}")
            self.assertEqual(out, "")
            code, out, err = run_cli(str(self.people),
                                     "--delimiter", delim)
            self.assertEqual(code, 2, msg=f"{delim!r}: {err}")
        # Ordinary delimiters still work in both directions.
        code, out, err = run_cli(str(path), "--to-csv",
                                 "--delimiter", "\t")
        self.assertEqual(code, 0, msg=err)
        self.assertEqual(out.splitlines()[0], "a\tb")


if __name__ == "__main__":
    unittest.main()
