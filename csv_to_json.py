#!/usr/bin/env python3
"""csv-to-json-converter: convert CSV to JSON and JSON back to CSV.

Usage:
    python csv_to_json.py input.csv [--out output.json] [--indent N]
                            [--delimiter C] [--no-infer]
                            [--limit N] [--offset N] [--nested]
    python csv_to_json.py input.json --to-csv [--out output.csv]
                            [--delimiter C] [--limit N] [--offset N]

CSV -> JSON auto-detects the delimiter (comma, semicolon, or tab) from
the file when --delimiter is omitted; --delimiter overrides the guess.

--limit N converts at most N data rows; --offset N skips the first N
data rows. Both are optional and combine (skip N, then take at most M).
The header row is never counted. Negative values are rejected.

Blank data rows — a completely empty line, a line holding only the
delimiter (",,") or only whitespace — are skipped, not converted into
an all-null object.

Type inference (CSV -> JSON, on by default):
    ""          -> null
    "true"/"false" (any case) -> boolean
    "42"        -> 42 (int), "3.14" -> 3.14 (float)
    anything else -> string (unchanged)
    ("nan", "inf", "1_000" stay strings — they are not strict numbers.)
    (A cell holding only whitespace counts as empty, like "" — the same
    rule the blank-row check already uses.)

With --no-infer every cell stays a string (empty cells stay "").

With --nested, dot-notation headers become nested objects:
    user.name,user.age,city  ->  {"user": {"name": ..., "age": ...},
                                  "city": ...}
Headers that would collide (both "a" and "a.b") or hold an empty
segment ("a..b", ".a", "a.") are rejected with a clear error.

JSON -> CSV requires a top-level array of objects. Values are written as:
    null -> "", true/false -> "true"/"false", numbers as-is,
    nested objects/arrays -> compact JSON string.
"""

import argparse
import csv
import json
import math
import re
import sys
from pathlib import Path

__version__ = "1.3.0"

#: Delimiters the auto-detector considers (CSV -> JSON, no --delimiter given).
_CANDIDATE_DELIMITERS = (",", ";", "\t")

_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_RE = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+)(?:[eE][+-]?\d+)?$")


class ConversionError(Exception):
    """A clean, user-facing error (bad input, malformed row, ...)."""


def infer_value(raw: str | None):
    """Infer the JSON type of one CSV cell. None (a missing field in a
    short row) stays None.

    Only strict numeric spellings are converted: "nan"/"inf"/"Infinity"
    stay strings (they would otherwise become float('nan') and be dumped
    as bare NaN/Infinity, which is not valid JSON), and "1_000" stays a
    string (int() would silently accept the underscores and yield 1000).
    """
    if raw is None or raw == "":
        return None
    lowered = raw.lower()
    if lowered == "true":
        return True
    if lowered == "false":
        return False
    if _INT_RE.match(raw):
        try:
            return int(raw)
        except ValueError:
            pass
    if _FLOAT_RE.match(raw):
        try:
            value = float(raw)
        except ValueError:
            pass
        else:
            if math.isfinite(value):
                return value
    return raw


def detect_delimiter(handle) -> str:
    """Guess the delimiter of a CSV stream from its first lines.

    Tries csv.Sniffer first, then a consistency heuristic (the delimiter
    whose per-line count is highest and most uniform), and falls back to
    "," when nothing looks delimited (e.g. a single-column file).
    The stream is rewound to the start before returning.
    """
    sample = handle.read(8192)
    handle.seek(0)
    if not sample.strip():
        return ","
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters="".join(_CANDIDATE_DELIMITERS))
        if dialect.delimiter in _CANDIDATE_DELIMITERS:
            return dialect.delimiter
    except csv.Error:
        pass
    lines = [line for line in sample.splitlines() if line.strip()][:5]
    best: str | None = None
    best_score = 0.0
    for delim in _CANDIDATE_DELIMITERS:
        counts = [line.count(delim) for line in lines]
        total = sum(counts)
        if total == 0:
            continue
        # Prefer a delimiter present on every sampled line with a stable
        # count; a stray delimiter inside one value scores poorly.
        uniform = min(counts) / max(counts) if max(counts) else 0.0
        score = total * uniform
        if score > best_score:
            best_score, best = score, delim
    return best or ","


def read_csv(path: Path, delimiter: str | None, infer: bool) -> list[dict]:
    """Read a CSV file into a list of dicts. Raises ConversionError.

    delimiter=None means auto-detect from the file's first lines.
    """
    try:
        handle = path.open("r", encoding="utf-8-sig", newline="")
    except OSError as exc:
        raise ConversionError(f"cannot read input file: {exc.strerror or exc}") from exc

    with handle:
        if delimiter is None:
            delimiter = detect_delimiter(handle)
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
                # Skip blank data rows: the csv module already drops truly
                # empty lines, but a line holding only delimiters (",,") or
                # only whitespace still yields a row — every field empty or
                # missing — which used to become a phantom all-null object
                # ({"a": null, "b": null}) in the output. A row is blank
                # only when *every* field is empty, so a row like "0,0"
                # or `"",x` is kept.
                if all(v is None or v.strip() == "" for v in row.values()):
                    continue
                # A cell holding only whitespace is empty, like an empty
                # cell: the blank-row check above already treats such
                # rows as blank, but a whitespace-only cell in a
                # non-blank row used to survive as " " (a string) while
                # an empty cell became null. Normalise first so both
                # paths agree; values with real content (even " x ")
                # are left untouched.
                clean = {k: ("" if v is None or v.strip() == "" else v)
                         for k, v in row.items()}
                if infer:
                    rows.append({k: infer_value(v) for k, v in clean.items()})
                else:
                    rows.append(clean)
        except csv.Error as exc:
            raise ConversionError(f"malformed CSV: {exc}") from exc
    return rows


_MISSING = object()  # sentinel: "key not present yet" for nest_row()


def nest_row(row: dict) -> dict:
    """Turn one flat row with dot-notation headers into nested objects.

    ``{"user.name": "Ada", "user.age": 36, "city": "Paris"}`` becomes
    ``{"user": {"name": "Ada", "age": 36}, "city": "Paris"}``. Raises
    ConversionError on an empty segment (``"a..b"``, ``".a"``, ``"a."``)
    or on headers that collide — ``"a"`` together with ``"a.b"`` would
    need ``"a"`` to be both a value and an object.
    """
    out: dict = {}
    for key, value in row.items():
        parts = key.split(".")
        if any(part == "" for part in parts):
            raise ConversionError(
                f"invalid nested key {key!r}: empty segment in dotted "
                f"header (from --nested); check the header row"
            )
        target = out
        for part in parts[:-1]:
            existing = target.get(part, _MISSING)
            if existing is _MISSING:
                target[part] = {}
            elif not isinstance(existing, dict):
                raise ConversionError(
                    f"conflicting nested keys: {key!r} needs {part!r} to "
                    f"be an object, but it already holds a value"
                )
            target = target[part]
        leaf = parts[-1]
        if leaf in target:
            raise ConversionError(
                f"conflicting nested keys: {key!r} collides with an "
                f"earlier header"
            )
        target[leaf] = value
    return out


def nest_rows(rows: list[dict]) -> list[dict]:
    """Apply nest_row() to every row (CSV -> JSON with --nested)."""
    return [nest_row(row) for row in rows]


def apply_window(rows: list[dict], offset: int, limit: int | None) -> list[dict]:
    """Keep rows[offset:offset + limit] (limit None means no cap).

    The header row is never counted: offset/limit apply to data rows only.
    """
    if offset:
        rows = rows[offset:]
    if limit is not None:
        rows = rows[:limit]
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
        "--delimiter", default=None,
        help="CSV field delimiter, exactly one character "
        "(CSV -> JSON: auto-detected when omitted; "
        "JSON -> CSV: default ',')",
    )
    parser.add_argument(
        "--no-infer", action="store_true",
        help="CSV -> JSON: keep every cell a string (no type inference)",
    )
    parser.add_argument(
        "--limit", type=int, default=None, metavar="N",
        help="convert at most N data rows (default: no limit)",
    )
    parser.add_argument(
        "--nested", action="store_true",
        help="CSV -> JSON: turn dot-notation headers into nested objects "
             "(e.g. user.name -> {\"user\": {\"name\": ...}}); "
             "not valid with --to-csv",
    )
    parser.add_argument(
        "--offset", type=int, default=0, metavar="N",
        help="skip the first N data rows (default: 0); "
        "combines with --limit",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = parser.parse_args(argv)

    if args.delimiter is not None and len(args.delimiter) != 1:
        parser.error("--delimiter must be exactly one character")
    if args.indent < 0:
        parser.error("--indent must be 0 or greater")
    if args.limit is not None and args.limit < 0:
        parser.error("--limit must be 0 or greater")
    if args.offset < 0:
        parser.error("--offset must be 0 or greater")
    if args.nested and args.to_csv:
        parser.error("--nested only applies to CSV -> JSON, not --to-csv")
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
            rows = apply_window(rows, args.offset, args.limit)
            write_csv(rows, out_path, args.delimiter or ",")
        else:
            rows = read_csv(in_path, args.delimiter, infer=not args.no_infer)
            if args.nested:
                rows = nest_rows(rows)
            rows = apply_window(rows, args.offset, args.limit)
            write_json(rows, out_path, args.indent)
    except ConversionError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
