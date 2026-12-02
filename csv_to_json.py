#!/usr/bin/env python3
"""csv-to-json-converter: convert CSV to JSON and JSON back to CSV.

Usage:
    python csv_to_json.py input.csv [--out output.json] [--indent N]
                            [--delimiter ,] [--no-infer]
    python csv_to_json.py input.json --to-csv [--out output.csv]
                            [--delimiter ,]

Type inference (CSV -> JSON, on by default):
    ""          -> null
    "true"/"false" (any case) -> boolean
    "42"        -> 42 (int), "3.14" -> 3.14 (float)
    anything else -> string (unchanged)

With --no-infer every cell stays a string (empty cells stay "").

JSON -> CSV requires a top-level array of objects. Values are written as:
    null -> "", true/false -> "true"/"false", numbers as-is,
    nested objects/arrays -> compact JSON string.
"""

import argparse
import csv
import json
import sys
from pathlib import Path

__version__ = "1.0.0"


class ConversionError(Exception):
    """A clean, user-facing error (bad input, malformed row, ...)."""


def infer_value(raw: str | None):
    """Infer the JSON type of one CSV cell. None (a missing field in a
    short row) stays None."""
    if raw is None or raw == "":
        return None
    lowered = raw.lower()
    if lowered == "true":
        return True
    if lowered == "false":
        return False
    try:
        return int(raw)
    except ValueError:
        pass
    try:
        return float(raw)
    except ValueError:
        pass
    return raw


def read_csv(path: Path, delimiter: str, infer: bool) -> list[dict]:
    """Read a CSV file into a list of dicts. Raises ConversionError."""
    try:
        handle = path.open("r", encoding="utf-8-sig", newline="")
    except OSError as exc:
        raise ConversionError(f"cannot read input file: {exc.strerror or exc}") from exc

    with handle:
        try:
            reader = csv.DictReader(handle, delimiter=delimiter, strict=True)
            if reader.fieldnames is None:
                raise ConversionError("input file is empty (no header row found)")
            if any(name is None or name == "" for name in reader.fieldnames):
                raise ConversionError(
                    "header row contains an empty column name; "
                    "check the delimiter and the header"
                )
            if len(set(reader.fieldnames)) != len(reader.fieldnames):
                dupes = sorted({
                    name
                    for name in reader.fieldnames
                    if reader.fieldnames.count(name) > 1
                })
                raise ConversionError(
                    "header row contains duplicate column name(s): "
                    + ", ".join(dupes)
                )
            rows: list[dict] = []
            for line_no, row in enumerate(reader, start=2):
                if None in row:
                    raise ConversionError(
                        f"line {line_no}: row has more fields than the header "
                        f"({len(reader.fieldnames)} columns); check for an "
                        f"unquoted delimiter inside a value"
                    )
                if infer:
                    rows.append({k: infer_value(v) for k, v in row.items()})
                else:
                    rows.append({k: ("" if v is None else v) for k, v in row.items()})
        except csv.Error as exc:
            raise ConversionError(f"malformed CSV: {exc}") from exc
    return rows


def write_json(rows: list[dict], out: Path | None, indent: int) -> None:
    text = json.dumps(rows, indent=indent, ensure_ascii=False) + "\n"
    if out is None:
        sys.stdout.write(text)
    else:
        _write_text(out, text)


def read_json(path: Path) -> list[dict]:
    """Read a JSON array of objects. Raises ConversionError."""
    try:
        raw = path.read_text(encoding="utf-8-sig")
    except OSError as exc:
        raise ConversionError(f"cannot read input file: {exc.strerror or exc}") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise ConversionError(f"invalid JSON: {exc}") from exc
    if not isinstance(data, list):
        raise ConversionError(
            "JSON input must be a top-level array of objects, "
            f"got {type(data).__name__}"
        )
    if not data:
        raise ConversionError("JSON array is empty; cannot infer CSV columns")
    for i, item in enumerate(data):
        if not isinstance(item, dict):
            raise ConversionError(
                f"JSON item {i} is not an object (got {type(item).__name__}); "
                "JSON -> CSV needs an array of objects"
            )
    return data


def _csv_cell(value) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def write_csv(rows: list[dict], out: Path | None, delimiter: str) -> None:
    fieldnames: list[str] = []
    for row in rows:
        for key in row:
            if key not in fieldnames:
                fieldnames.append(key)
    if out is None:
        _dump_csv(rows, fieldnames, delimiter, sys.stdout)
    else:
        try:
            with out.open("w", encoding="utf-8", newline="") as handle:
                _dump_csv(rows, fieldnames, delimiter, handle)
        except OSError as exc:
            raise ConversionError(
                f"cannot write output file: {exc.strerror or exc}"
            ) from exc


def _dump_csv(rows, fieldnames, delimiter, handle) -> None:
    writer = csv.DictWriter(
        handle, fieldnames=fieldnames, delimiter=delimiter, extrasaction="ignore"
    )
    writer.writeheader()
    for row in rows:
        writer.writerow({k: _csv_cell(row.get(k)) for k in fieldnames})


def _write_text(out: Path, text: str) -> None:
    try:
        out.write_text(text, encoding="utf-8")
    except OSError as exc:
        raise ConversionError(
            f"cannot write output file: {exc.strerror or exc}"
        ) from exc


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="csv_to_json",
        description="Convert CSV to JSON and JSON back to CSV.",
    )
    parser.add_argument("input", help="input file (.csv, or .json with --to-csv)")
    parser.add_argument("--out", help="output file (default: print to stdout)")
    parser.add_argument(
        "--to-csv", action="store_true",
        help="convert JSON (array of objects) to CSV instead",
    )
    parser.add_argument(
        "--indent", type=int, default=2,
        help="JSON indent spaces (default: 2)",
    )
    parser.add_argument(
        "--delimiter", default=",",
        help="CSV field delimiter (default: ',')",
    )
    parser.add_argument(
        "--no-infer", action="store_true",
        help="CSV -> JSON: keep every cell a string (no type inference)",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = parser.parse_args(argv)

    if len(args.delimiter) != 1:
        parser.error("--delimiter must be exactly one character")
    if args.indent < 0:
        parser.error("--indent must be 0 or greater")
    return args


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    in_path = Path(args.input)
    out_path = Path(args.out) if args.out else None

    if not in_path.is_file():
        print(f"error: input file not found: {args.input}", file=sys.stderr)
        return 1

    try:
        if args.to_csv:
            rows = read_json(in_path)
            write_csv(rows, out_path, args.delimiter)
        else:
            rows = read_csv(in_path, args.delimiter, infer=not args.no_infer)
            write_json(rows, out_path, args.indent)
    except ConversionError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
