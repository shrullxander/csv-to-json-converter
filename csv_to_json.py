#!/usr/bin/env python3
"""csv-to-json-converter: convert CSV to JSON and JSON back to CSV.

Usage:
    python csv_to_json.py input.csv [--out output.json] [--indent N]
                            [--delimiter C] [--no-infer]
                            [--limit N] [--offset N] [--nested]
                            [--columns A,B] [--filter COL=VALUE ...]
                            [--rename OLD=NEW,... ...] [--sort-by COLUMN]
                            [--group-by COLUMN] [--stats]
                            [--fill-missing VALUE] [--dedupe] [--transpose]
                            [--pivot INDEX,COLUMN,VALUE]
                            [--unpivot ID[,ID...]]
                            [--aggregate COL:FUNC ...]
                            [--rolling COL:WINDOW:FUNC ...]
                            [--join other.csv --on COLUMN
                             [--join-type inner|left|right|full]]
    python csv_to_json.py input.xlsx [--sheet NAME] [--out output.json]
                            [--no-infer] [--limit N] [--offset N] [--nested]
                            [--filter COL=VALUE ...] [--transpose]
                            [--pivot INDEX,COLUMN,VALUE]
                            [--unpivot ID[,ID...]]
                            [--aggregate COL:FUNC ...]
                            [--rolling COL:WINDOW:FUNC ...]
    python csv_to_json.py input.json --to-csv [--out output.csv]
                            [--delimiter C] [--limit N] [--offset N]
                            [--filter COL=VALUE ...] [--sort-by COLUMN]
                            [--dedupe] [--transpose]
                            [--pivot INDEX,COLUMN,VALUE]
                            [--unpivot ID[,ID...]]
                            [--aggregate COL:FUNC ...]
                            [--rolling COL:WINDOW:FUNC ...]

CSV -> JSON auto-detects the delimiter (comma, semicolon, or tab) from
the file when --delimiter is omitted; --delimiter overrides the guess.

An .xlsx file (Excel workbook) is also accepted as CSV -> JSON input:
the active sheet is read (or the one named by --sheet), its first row
is the header, and cells keep their native types — numbers stay
numbers, booleans stay booleans, dates become ISO-8601 strings (JSON
has no date type). Reading .xlsx needs the optional openpyxl package.
--delimiter does not apply to .xlsx input.

--limit N converts at most N data rows; --offset N skips the first N
data rows. Both are optional and combine (skip N, then take at most M).
The header row is never counted. Negative values are rejected.

--filter COL=VALUE keeps only rows whose column COL equals VALUE
(exact, case-sensitive); repeatable, and a row must match every
filter. It applies to CSV, .xlsx, and --to-csv input, and it runs
before --columns (so you can filter on a column you do not output)
and before --limit/--offset (so the window counts matching rows
only). With --nested, names refer to the flat header before nesting.
A value is compared as text: null/empty is "", booleans are
"true"/"false", numbers use their plain spelling (36, 9.5), so
--filter age=36 matches the inferred int 36 and the string "36"
alike; --filter note= matches an empty/null cell. An unknown column
name is an error naming the available columns, like --columns.

--columns A,B outputs only those columns, in that order (CSV -> JSON,
.xlsx, and JSON -> CSV). Names must match the header (or the JSON keys
for --to-csv); an unknown name is an error naming the available
columns. With --nested, names refer to the flat header before nesting.
Column names containing a comma cannot be selected this way.

--rename OLD=NEW,... renames columns in the output (names are
comma-separated, and the flag itself is repeatable — every occurrence
accumulates, so --rename name=full_name --rename age=years is the same
as --rename name=full_name,age=years; renaming one column twice,
within one flag or across repeats, is a usage error; a NEW name may
itself contain "="). It applies
after --filter and --columns — so filters and column selection still
use the original names — and before --nested, so a renamed key is
nested like any other header. Renaming to a name that already exists
in the output (or renaming two columns to the same name) is an error,
as is renaming a column that is not in the output. In JSON -> CSV mode
the renamed names become the CSV header row.

--sort-by COLUMN sorts the rows by that column before output
(ascending, stable — rows that tie keep their input order). Numbers
sort numerically, so 9 comes before 10; strings sort as text
(case-sensitive); null/empty sorts first, then booleans (false before
true), then numbers, then strings, then nested objects/arrays (by
their compact JSON spelling). It applies after --filter and before
--columns/--rename/--limit/--offset, so it sorts by the original
column names (like --filter) and the window takes the top rows of the
sorted order. An unknown column name is an error naming the available
columns, like --columns. It applies to CSV, .xlsx, and --to-csv input.
With --nested, the name refers to the flat header before nesting.

--group-by COLUMN groups the output rows by that column: the output
becomes a JSON object mapping each distinct value to the array of
rows with that value, keys in first-seen order, rows keeping their
shape (including --nested). The key is the cell rendered as text,
like --filter comparison (numbers by plain spelling, booleans as
"true"/"false"); empty/missing values group under "". It applies
after --filter/--sort-by and before --columns/--rename/--nested, so
the name is the original column (like --filter/--sort-by) and the
group column need not be output. The --limit/--offset window counts
flat rows before grouping (after --dedupe, when it is on). An unknown column name is an error naming
the available columns, like --columns. It applies to CSV and .xlsx
input; with --to-csv it is valid only as the --aggregate grouping
key (see --aggregate below).

--fill-missing VALUE replaces every empty cell (null with inference
on, "" with --no-infer; whitespace-only cells count as empty, like
elsewhere) with VALUE, for CSV and .xlsx input. The fill value is
treated like a cell: with inference on it is inferred the same way
(--fill-missing 0 fills the number 0, --fill-missing true fills
true, --fill-missing N/A fills the string "N/A"); with --no-infer it
stays the literal string. An empty or whitespace-only VALUE is a
usage error (it would fill emptiness with emptiness). Filling runs
right after reading, before --filter/--sort-by/--group-by/
--columns/--rename/--dedupe/--nested/--stats, so the filled value
behaves
exactly as if the source had contained it: --filter can match it,
--group-by groups under it (not ""), and --stats counts it instead
of a null. Blank rows are still skipped before filling, so an
all-empty row is not resurrected. It is not valid with --to-csv.

--dedupe drops exact duplicate rows, keeping the first occurrence
and the order of the rest. It works for CSV, .xlsx, and --to-csv
input. "Exact" is type-sensitive: 1, 1.0, true, and "1" are four
different cell values, and null differs from "". The pipeline order
is: --fill-missing, then --filter, then --sort-by, then
--columns/--rename, then --dedupe, then the --limit/--offset window,
then --nested/--group-by assembly (and --stats summarises the
deduped window). So dedupe sees the rows as they will be output —
two rows that differ only in a column dropped by --columns count
as duplicates — and the window counts deduped rows, not raw ones.
With --group-by, a row's group value is part of its identity, so
identical output rows in different groups are both kept, while a
duplicate inside one group is dropped. The number of rows removed
is reported on stderr ("note: --dedupe removed N duplicate
row(s)"), never on stdout, so the JSON/CSV output stays clean;
with --stats the summary also gains a "deduped": N field.

--transpose flips the final table (rows become columns, columns
become rows). It runs last, after --fill-missing/--filter/
--sort-by/--columns/--rename/--dedupe and the --limit/--offset
window, so every other flag names and shapes the original
orientation and only the surviving table is flipped. Each original
column becomes one output row: {"column": <original name>,
"row_1": <first row's value>, "row_2": ..., ...} for CSV/.xlsx ->
JSON, and a CSV with header "column,row_1,row_2,..." and one line
per original column for --to-csv (whose columns are the union of
the JSON keys, in first-appearance order, or --columns when given).
Original names are values in the "column" field, never output keys,
so a column literally named "column" or "row_1" cannot collide.
Values keep their types (inferred, --no-infer, or native .xlsx /
JSON types). Ragged rows are padded: a short CSV/.xlsx row already
reads as null, and a JSON row missing a key transposes as null
(empty in CSV output). With no surviving data rows (header-only
input, a --filter matching nothing, --limit 0) the output still
has one row per original column, holding just its name
({"column": name} / a "column"-only CSV) — the header is data once
transposed, so it is not dropped. --transpose cannot be combined
with --nested, --group-by, or --stats (those outputs are not flat
tables); that is a usage error.

--unpivot ID[,ID...] melts a wide table into long form: the named
ID columns are kept as-is (in the order named) and every other
column becomes rows of {"variable": <column name>, "value": <cell>}
appended after the ID fields — one output row per input row per
melted column, input rows in order and melted columns in header
order. Null/empty cells melt too (a row with a null "value"), so
no data is silently dropped. At least one column must be left to
melt, and an ID column literally named "variable" or "value" is an
error (it would collide with the generated fields).

--pivot INDEX,COLUMN,VALUE is the inverse: it spreads a long table
wide. Each distinct INDEX value becomes one output row (first-seen
order, the INDEX field first), each distinct COLUMN value becomes
an output column (first-seen order, named by the value rendered as
text like --group-by keys: numbers by plain spelling, booleans as
"true"/"false", null/empty as ""), and the cell at their crossing
holds that row's VALUE. A missing (INDEX, COLUMN) combination pads
with null (empty in CSV output). INDEX and COLUMN values are
matched as rendered text, so 36 and "36" are the same row/column
(the output INDEX value keeps the first-seen original type);
columns other than the three named are ignored. Two rows with the
same (INDEX, COLUMN) pair cannot both fit one cell, so that is an
error (exit 2), never a silent overwrite or aggregation — as is a
COLUMN value that renders to the INDEX column's own name, which
would collide with the INDEX field. INDEX, COLUMN, and VALUE must
be three different columns.

Both work for CSV, .xlsx, and --to-csv input, and values keep
their types (inferred, --no-infer, or native .xlsx / JSON types).
They reshape the table in the middle of the pipeline: --fill-
missing, --filter, and --sort-by run first and name the original
columns (so --sort-by on the pivot COLUMN orders the new columns,
and on INDEX orders the new rows), while --columns, --rename,
--group-by, --dedupe, --limit/--offset, --nested, --stats, and
--transpose run afterwards and name the reshaped columns (so
--limit counts melted/pivoted rows, --rename can rename
"variable"/"value", and --stats summarises the reshaped table).
The usual conflicts among those later flags still apply
(--stats with --nested/--group-by/--transpose, --transpose with
--nested/--group-by). --pivot and --unpivot cannot be combined
with each other. An unknown name in either spec is an error
listing the available columns, even when no rows survive; with no
surviving rows the output is [] (or a header-only CSV naming the
reshaped columns: the ID columns plus "variable"/"value", or just
INDEX for --pivot, whose other columns come from the data).

--aggregate COL:FUNC (repeatable; FUNC is sum, avg, min, max, or
count) collapses the table to aggregate values, one output column
per spec named COL_FUNC. Without --group-by the output is a single
row — even for empty input, where sum/count are 0 and avg/min/max
are null. With --group-by COLUMN the output is one flat row per
group instead of the usual grouped object: the group column first
(first-seen original value; groups match as rendered text, like
--group-by keys), then the aggregates, groups in first-seen order;
empty input then yields no rows. That flat shape is also what makes
--group-by valid with --to-csv when --aggregate is present, and
lifts the --stats/--transpose bans on --group-by (they then see the
aggregated rows). count counts non-empty cells of any type; the
other functions skip empty cells and need numbers — numeric strings
count as numbers (so --no-infer and JSON string values aggregate),
but a non-numeric or boolean cell is an error (exit 2), never
silently skipped. An unknown column, an unknown function, a
malformed spec, a repeated output column, or an aggregate column
colliding with the group column is likewise exit 2. Sums and
averages are overflow-safe like --stats mean (no bare Infinity).

--rolling COL:WINDOW:FUNC (repeatable; WINDOW a positive integer,
FUNC as above) appends a column COL_rolling_WINDOW_FUNC holding,
for each row, FUNC over the trailing WINDOW rows ending at that
row (fewer at the start — partial windows, never null padding).
Empty cells are skipped (count counts the non-empty ones in the
window; sum over an all-empty window is 0, avg/min/max null), and
non-numeric cells error as with --aggregate. With --group-by (and
no --aggregate) windows never cross a group boundary and the
output is the usual grouped object; with --aggregate too, rolling
runs per group first and the aggregate may then name the rolling
column. A generated name that already exists is an error (exit 2),
as are an unknown column/function and a non-positive window.
Later --rolling specs may name an earlier rolling column.

Both work for CSV, .xlsx, and --to-csv, and sit in the pipeline
just after --pivot/--unpivot: --fill-missing/--filter/--sort-by
name the original columns (so --sort-by sets the rolling window
order), --pivot/--unpivot reshape first (so aggregates can name
"variable"/"value" or a pivoted column), --group-by names the
pre-aggregate columns, and --columns/--rename/--dedupe/
--limit/--offset/--nested/--stats/--transpose name the
aggregated/rolled columns. In particular --limit/--offset count
aggregated rows, while rolling is computed over every surviving
row before the window selects from it.

--join FILE --on COLUMN joins a second table onto the input by a
key column present under the same name in both. The input (left)
may be CSV or .xlsx; FILE (right) may be CSV (its delimiter is
auto-detected independently — --delimiter names the left file
only) or .xlsx (its active sheet; --sheet names the left file
only). --join-type is inner (default: only matching pairs), left
(every left row, unmatched right fields empty), right (every
right row, unmatched left fields empty, appended after the
matched rows in right-file order), or full (both). Rows keep
left-file order; duplicate keys on either side produce every
pairing (cartesian, like SQL), matches in right-file order. Keys
match as rendered text, like --group-by keys, so 36 matches "36",
true matches "true", and an empty key matches an empty key; the
output key keeps the left value (the right value for an unmatched
right row). Output columns are the left columns in order, then
the right columns except the key; a right column whose name the
left already has gains a "_right" suffix (repeated until unique,
so "name" can become "name_right_right"). Type inference (or
--no-infer) applies to both files alike, and unmatched fields are
null ("" with --no-infer). The join runs right after reading,
before everything else, so --fill-missing (which also fills
unmatched fields), --filter, --sort-by, --pivot/--unpivot,
--rolling/--aggregate, --group-by, --columns, --rename,
--dedupe, --limit/--offset, --nested, --stats, and --transpose
all name and shape the joined table. A key column missing from
either file, --join without --on (or vice versa), --join-type
without --join, a repeated --join/--on/--join-type, a JSON join
file, and --join with --to-csv are usage errors (exit 2); an
unreadable or malformed join file is a clean error (exit 1).

--stats replaces the row output with a summary of the rows that
would have been output: {"rows": N, "columns": {name: {...}}}, one
entry per column (in output order) with its type ("string",
"number", "boolean", "mixed", or "null" when every value is null),
the count of non-null values, the count of null values, and the
count of distinct non-null values; numeric columns also get min,
max, and mean. It applies after --filter/--sort-by/--columns/
--rename/--dedupe/--limit/--offset, so it summarises the filtered,
selected, renamed, deduped window (column names are the output
names; with --dedupe the summary gains a "deduped" count), and it
works
for CSV and .xlsx input. It is not valid with --to-csv, --nested,
--group-by, or --transpose.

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
import datetime
import json
import math
import re
import sys
from fractions import Fraction
from pathlib import Path

__version__ = "1.17.0"

#: Delimiters the auto-detector considers (CSV -> JSON, no --delimiter given).
_CANDIDATE_DELIMITERS = (",", ";", "\t")

_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_RE = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+)(?:[eE][+-]?\d+)?$")


class ConversionError(Exception):
    """A clean, user-facing error (bad input, malformed row, ...)."""


class PivotConflictError(ConversionError):
    """A --pivot shape conflict in the data (a duplicate
    (INDEX, COLUMN) pair, or a COLUMN value colliding with the
    INDEX field name). Reported like a usage error (exit 2): the
    requested pivot cannot represent the table as specified, and
    silently overwriting or aggregating a cell would lose data."""


class JoinError(ConversionError):
    """A --join key column missing from either file. Reported
    like a usage error (exit 2), like PivotConflictError: the
    requested join cannot be formed as specified, and guessing a
    different key would silently join on the wrong column."""


class AggregationError(ConversionError):
    """An --aggregate/--rolling spec or data conflict: an unknown
    column, a non-numeric cell under a numeric function, or a
    generated column name colliding with an existing one. Reported
    like a usage error (exit 2), like PivotConflictError: the
    requested aggregation cannot represent the table as specified,
    and silently skipping a value would corrupt the result."""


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


def _reject_constant(name):
    """Reject NaN/Infinity/-Infinity as invalid JSON.

    ``json.loads`` accepts these by default, but they are not valid
    JSON. The CSV -> JSON direction already treats "nan"/"inf" cells
    as plain strings for exactly this reason; accepting them in a
    --to-csv input file and writing them out as bare nan/inf would
    contradict that. Raising JSONDecodeError here makes read_json
    report them like any other invalid input.
    """
    raise json.JSONDecodeError(
        f"invalid constant {name!r}: not valid JSON", name, 0)


def _validate_columns(columns: list[str], available: list[str]) -> None:
    """Reject a --columns name that is not a real column.

    Raises ConversionError naming the unknown column(s) and the
    available columns, so a typo is diagnosable at a glance.
    """
    unknown = [c for c in columns if c not in available]
    if unknown:
        raise ConversionError(
            "--columns names unknown column(s): " + ", ".join(unknown)
            + "; available columns: " + ", ".join(available)
        )


def select_columns(rows: list[dict], columns: list[str]) -> list[dict]:
    """Keep only *columns*, in that order, from every row.

    A row missing a column gets null for it (JSON -> CSV rows can have
    ragged keys; CSV/.xlsx rows always carry every header column).
    """
    return [{c: row.get(c) for c in columns} for row in rows]


def validate_rename(mapping: list[tuple[str, str]],
                    available: list[str]) -> None:
    """Reject a --rename mapping that cannot be applied to *available*.

    Raises ConversionError naming the unknown old name(s) and the
    available columns, like _validate_columns — and naming a collision
    when two columns would end up with the same name (two olds renamed
    to one new, or a new name that an unrenamed column already has).
    A rename chain (``a=b,b=c``) is fine: the output names are still
    unique, so only the final names are compared.
    """
    rename = dict(mapping)
    unknown = [old for old, _ in mapping if old not in available]
    if unknown:
        raise ConversionError(
            "--rename names unknown column(s): " + ", ".join(unknown)
            + "; available columns: " + ", ".join(available)
        )
    renamed = [rename.get(c, c) for c in available]
    dupes = sorted({name for name in renamed if renamed.count(name) > 1})
    if dupes:
        raise ConversionError(
            "--rename would create duplicate column name(s): "
            + ", ".join(dupes)
        )


def rename_rows(rows: list[dict],
                mapping: list[tuple[str, str]]) -> list[dict]:
    """Rename row keys per *mapping* (``--rename OLD=NEW,...``).

    Keys not in the mapping keep their name and their position; a
    renamed key stays where it was, so column order is unchanged.
    Callers validate the mapping first with validate_rename().
    """
    rename = dict(mapping)
    return [{rename.get(k, k): v for k, v in row.items()} for row in rows]


def _validate_filters(filters: list[tuple[str, str]],
                      available: list[str]) -> None:
    """Reject a --filter name that is not a real column.

    Raises ConversionError naming the unknown column(s) and the
    available columns, like _validate_columns for --columns.
    """
    unknown = [c for c, _ in filters if c not in available]
    if unknown:
        raise ConversionError(
            "--filter names unknown column(s): " + ", ".join(unknown)
            + "; available columns: " + ", ".join(available)
        )


def _filter_text(value) -> str:
    """Render one cell value as text for --filter comparison.

    Mirrors how values appear in the output: null/empty is "",
    booleans are "true"/"false", numbers use str() (36, 9.5),
    nested values become a compact JSON string, strings are
    unchanged. So --filter age=36 matches both the inferred int 36
    and the string "36" (--no-infer), and --filter note= matches an
    empty/null cell.
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def filter_rows(rows: list[dict],
               filters: list[tuple[str, str]]) -> list[dict]:
    """Keep only rows matching every --filter (COL=VALUE, AND).

    Comparison is exact and case-sensitive, against the cell rendered
    as text (see _filter_text). A row missing the column counts as
    empty ("") for that filter.
    """
    return [row for row in rows
            if all(_filter_text(row.get(col)) == value
                   for col, value in filters)]


def fill_missing(rows: list[dict], value) -> list[dict]:
    """Replace every empty cell with *value* (--fill-missing).

    Empty means None (inference on) or "" (--no-infer); whitespace-
    only cells were already normalised to one of those by the
    readers. *value* is resolved by the caller (inferred like a cell
    when inference is on, the literal string with --no-infer), so
    this just substitutes. Non-empty cells — including 0 and False,
    which are falsy but present — are untouched.
    """
    return [{k: (value if v is None or v == "" else v)
             for k, v in row.items()} for row in rows]


def _validate_sort_by(column: str, available: list[str]) -> None:
    """Reject a --sort-by name that is not a real column.

    Raises ConversionError naming the unknown column and the available
    columns, like _validate_columns for --columns.
    """
    if column not in available:
        raise ConversionError(
            "--sort-by names unknown column: " + column
            + "; available columns: " + ", ".join(available)
        )


def _sort_key(value) -> tuple:
    """One value's sort key for --sort-by.

    A total order across JSON types, so a column mixing types still
    sorts deterministically: null/empty first, then booleans (false
    before true), then numbers numerically (9 before 10, not "10"
    before "9"), then strings as text (case-sensitive), then nested
    objects/arrays by their compact JSON spelling. Booleans are
    checked before numbers because in Python bool is a subclass of
    int (True == 1), so without the check True would sort as the
    number 1.
    """
    if value is None or value == "":
        # "" is an empty cell too (--no-infer CSV, a JSON ""), and
        # the documented order puts null/empty first; it used to
        # sort as a string, after booleans and numbers, so a
        # --to-csv column mixing "" with numbers put the empty
        # cell last instead of first (v1.16.0 fix).
        return (0, 0, "")
    if isinstance(value, bool):
        return (1, int(value), "")
    if isinstance(value, (int, float)):
        return (2, value, "")
    if isinstance(value, str):
        return (3, 0, value)
    return (4, 0, json.dumps(value, ensure_ascii=False))


def sort_rows(rows: list[dict], column: str) -> list[dict]:
    """Sort rows by *column* (--sort-by), ascending.

    Python's sort is stable, so rows that tie on the column keep
    their input order. A row missing the column sorts as null (first).
    Callers validate the column first with _validate_sort_by().
    """
    return sorted(rows, key=lambda row: _sort_key(row.get(column)))


def _validate_group_by(column: str, available: list[str]) -> None:
    """Reject a --group-by name that is not a real column.

    Raises ConversionError naming the unknown column and the available
    columns, like _validate_columns for --columns.
    """
    if column not in available:
        raise ConversionError(
            "--group-by names unknown column: " + column
            + "; available columns: " + ", ".join(available)
        )


def _group_key(value) -> str:
    """One row's group key for --group-by: the cell rendered as text.

    Reuses _filter_text, so the key spelling matches --filter
    comparison: null/empty is "", booleans are "true"/"false",
    numbers use their plain spelling (36, 9.5), strings are
    unchanged. A row missing the column groups under "".
    """
    return _filter_text(value)


def group_rows(rows: list[dict], column: str) -> dict:
    """Group rows by *column* (--group-by) into an insertion-ordered
    dict mapping each distinct value to its rows.

    Keys appear in first-seen order (dicts preserve insertion order);
    rows inside a group keep their order and shape. Callers validate
    the column first with _validate_group_by().
    """
    grouped: dict = {}
    for row in rows:
        grouped.setdefault(_group_key(row.get(column)), []).append(row)
    return grouped


def dedupe_rows(rows: list[dict],
                group_keys: list[str] | None = None):
    """Drop exact duplicate rows, keeping first occurrences (--dedupe).

    Returns ``(kept_rows, kept_group_keys, removed_count)``;
    *kept_group_keys* is None when *group_keys* is None. A row's
    identity is its compact JSON spelling with sorted keys, which
    is type-sensitive — 1, 1.0, True, and "1" all spell differently,
    as do None and "" — and compares nested values by content. With
    --group-by the caller passes the parallel *group_keys* and the
    group value joins the identity: identical output rows belonging
    to different groups (possible when --columns drops the group
    column) are not duplicates of each other, while a repeat inside
    one group is. First occurrences keep their position, so the
    surviving order is the input (or --sort-by) order.
    """
    seen: set = set()
    kept: list[dict] = []
    kept_keys: list[str] | None = [] if group_keys is not None else None
    for i, row in enumerate(rows):
        identity = json.dumps(row, ensure_ascii=False, sort_keys=True,
                              separators=(",", ":"))
        if group_keys is not None:
            identity = (group_keys[i], identity)
        if identity in seen:
            continue
        seen.add(identity)
        kept.append(row)
        if kept_keys is not None:
            kept_keys.append(group_keys[i])
    return kept, kept_keys, len(rows) - len(kept)


def _report_dedupe(removed: int) -> None:
    """Report --dedupe's removed count on stderr, never stdout, so
    the JSON/CSV output stays machine-readable. Always reported
    (even 0) so a script can tell dedupe actually ran."""
    print(f"note: --dedupe removed {removed} duplicate row(s)",
          file=sys.stderr)


def transpose_rows(rows: list[dict], columns: list[str]) -> list[dict]:
    """Flip a flat table (--transpose): one output row per column.

    ``[{"name": "Ada", "age": 36}, {"name": "Grace", "age": 28}]``
    with columns ``["name", "age"]`` becomes ``[{"column": "name",
    "row_1": "Ada", "row_2": "Grace"}, {"column": "age", "row_1": 36,
    "row_2": 28}]``. The original column names are values under the
    ``"column"`` key and the original rows are numbered from 1
    (``row_1``, ``row_2``, ...), so no original name — not even
    ``"column"`` or ``"row_1"`` itself — can collide with an output
    key. *columns* is explicit (not read off the first row) so an
    empty *rows* still transposes to one ``{"column": name}`` row
    per column, and ragged rows (JSON -> CSV rows with differing
    keys) pad with None for a column they lack. Keys in a row that
    are not in *columns* are ignored; callers pass the full output
    column list (header / --columns / union of JSON keys, renamed).
    Values are carried over unchanged, types included.
    """
    return [
        {"column": column,
         **{f"row_{i}": row.get(column)
            for i, row in enumerate(rows, start=1)}}
        for column in columns
    ]


def _validate_unpivot(id_columns: list[str],
                      available: list[str]) -> None:
    """Reject an --unpivot spec that cannot be applied to *available*.

    Unknown ID names error like --columns (naming the available
    columns); an ID column literally named "variable" or "value"
    would collide with the generated fields; and at least one
    column must be left over to melt. Callers validate against the
    header / JSON keys, so a bad spec errors even when no rows
    survive --filter.
    """
    unknown = [c for c in id_columns if c not in available]
    if unknown:
        raise ConversionError(
            "--unpivot names unknown column(s): " + ", ".join(unknown)
            + "; available columns: " + ", ".join(available)
        )
    clash = [c for c in id_columns if c in ("variable", "value")]
    if clash:
        raise ConversionError(
            "--unpivot ID column(s) " + ", ".join(clash)
            + " would collide with the generated \"variable\"/\"value\" "
            "fields; rename the column in the input first"
        )
    if len(id_columns) >= len(available):
        raise ConversionError(
            "--unpivot leaves no column to melt: every column is an "
            "ID column (" + ", ".join(id_columns) + ")"
        )


def unpivot_rows(rows: list[dict], columns: list[str],
                 id_columns: list[str]) -> tuple[list[dict], list[str]]:
    """Melt a wide table into long form (--unpivot ID[,ID...]).

    ``[{"city": "Paris", "jan": 3, "feb": 5}]`` with columns
    ``["city", "jan", "feb"]`` and ID columns ``["city"]`` becomes
    ``[{"city": "Paris", "variable": "jan", "value": 3},
    {"city": "Paris", "variable": "feb", "value": 5}]``. ID fields
    come first, in the order named; melted columns follow *columns*
    order; output rows are grouped by input row. Null/empty cells
    melt too, so nothing is silently dropped. Returns
    ``(rows, output_columns)`` — the output columns are known even
    for empty *rows* (ID columns plus "variable"/"value"), which
    --columns/--rename/--stats/--transpose validation relies on.
    Callers validate the spec first with _validate_unpivot().
    """
    value_columns = [c for c in columns if c not in id_columns]
    melted = [
        {**{c: row.get(c) for c in id_columns},
         "variable": column, "value": row.get(column)}
        for row in rows
        for column in value_columns
    ]
    return melted, [*id_columns, "variable", "value"]


def _validate_pivot(spec: tuple[str, str, str],
                    available: list[str]) -> None:
    """Reject a --pivot spec naming a column that does not exist,
    like _validate_columns for --columns. Callers validate against
    the header / JSON keys, so a bad spec errors even when no rows
    survive --filter."""
    unknown = [c for c in spec if c not in available]
    if unknown:
        raise ConversionError(
            "--pivot names unknown column(s): " + ", ".join(unknown)
            + "; available columns: " + ", ".join(available)
        )


def pivot_rows(rows: list[dict], index: str, column: str,
               value: str) -> tuple[list[dict], list[str]]:
    """Spread a long table wide (--pivot INDEX,COLUMN,VALUE).

    ``[{"city": "Paris", "month": "jan", "rain": 3},
    {"city": "Paris", "month": "feb", "rain": 5}]`` pivoted on
    ``city,month,rain`` becomes ``[{"city": "Paris", "jan": 3,
    "feb": 5}]``. Distinct INDEX values become rows and distinct
    COLUMN values become columns, both in first-seen order; a
    missing combination pads with None. INDEX/COLUMN matching is by
    rendered text (see _group_key), so 36 and "36" land in the same
    row/column — the output INDEX value keeps the first-seen
    original, and a COLUMN value's rendered text is its column
    name. Columns other than the three named are ignored. Returns
    ``(rows, output_columns)``; empty *rows* pivots to
    ``([], [index])`` since the other columns come from the data.

    Raises PivotConflictError (exit 2) when two rows share an
    (INDEX, COLUMN) pair — one cell cannot hold both values, and
    overwriting or aggregating would silently lose one — or when a
    COLUMN value renders to the INDEX column's own name, which
    would collide with the INDEX field. Callers validate the spec
    first with _validate_pivot().
    """
    index_order: list[str] = []
    index_values: dict = {}
    column_order: list[str] = []
    seen_columns: set[str] = set()
    cells: dict[tuple[str, str], object] = {}
    for row in rows:
        index_key = _group_key(row.get(index))
        column_key = _group_key(row.get(column))
        if column_key == index:
            raise PivotConflictError(
                f"--pivot column value {column_key!r} collides with "
                f"the index column name {index!r}; the pivoted "
                "table cannot hold both"
            )
        if index_key not in index_values:
            index_values[index_key] = row.get(index)
            index_order.append(index_key)
        if column_key not in seen_columns:
            seen_columns.add(column_key)
            column_order.append(column_key)
        cell = (index_key, column_key)
        if cell in cells:
            raise PivotConflictError(
                f"--pivot duplicate ({index}, {column}) pair "
                f"({index_key!r}, {column_key!r}): two rows would "
                "land in the same cell; filter the input down to "
                "one row per pair, or pick a finer index"
            )
        cells[cell] = row.get(value)
    pivoted = [
        {index: index_values[index_key],
         **{column_key: cells.get((index_key, column_key))
            for column_key in column_order}}
        for index_key in index_order
    ]
    return pivoted, [index, *column_order]


#: Join types --join-type accepts.
_JOIN_TYPES = ("inner", "left", "right", "full")


def join_rows(left_rows: list[dict], left_columns: list[str],
              right_rows: list[dict], right_columns: list[str],
              on: str, join_type: str = "inner", empty=None
              ) -> tuple[list[dict], list[str]]:
    """Join two tables on a shared key column (--join FILE --on COL).

    ``[{"id": 1, "name": "Ada"}]`` joined with
    ``[{"id": 1, "city": "Paris"}]`` on ``id`` becomes
    ``[{"id": 1, "name": "Ada", "city": "Paris"}]``. Output
    columns are the left columns in order, then the right columns
    except the key; a right column whose name is already taken
    gains a ``"_right"`` suffix, repeated until unique (the left
    may itself hold both ``name`` and ``name_right``). Keys match
    as rendered text (see _group_key), so 36 matches "36", true
    matches "true", and an empty key matches an empty key; the
    output key keeps the left row's value, or the right row's for
    an unmatched right row. Duplicate keys produce every pairing
    (cartesian, like SQL): left rows in order, each row's matches
    in right-file order. *join_type* inner keeps only pairings;
    left also keeps unmatched left rows (right fields *empty*);
    right/full also append unmatched right rows after the paired
    rows, in right-file order, with left fields *empty* (full
    keeps unmatched rows from both sides). *empty* is the
    unmatched-field value: None with inference on, "" with
    --no-infer, matching how each reader spells an empty cell.
    Returns ``(rows, output_columns)`` — the columns are known
    even when either side has no rows. Raises JoinError (exit 2)
    when *on* is missing from either side, naming that side's
    available columns.
    """
    if on not in left_columns:
        raise JoinError(
            "--on names unknown column: " + on
            + "; available columns in the input file: "
            + ", ".join(left_columns)
        )
    if on not in right_columns:
        raise JoinError(
            "--on names unknown column: " + on
            + "; available columns in the --join file: "
            + ", ".join(right_columns)
        )
    # Right output names, suffixed until unique against the left
    # columns and the right names already assigned.
    taken = set(left_columns)
    right_names: dict[str, str] = {}
    for column in right_columns:
        if column == on:
            continue
        name = column
        while name in taken:
            name += "_right"
        right_names[column] = name
        taken.add(name)
    output_columns = [*left_columns, *right_names.values()]
    # Index the right rows by rendered key, keeping file order
    # within each key so duplicate pairings are deterministic.
    right_by_key: dict[str, list[int]] = {}
    for i, row in enumerate(right_rows):
        right_by_key.setdefault(_group_key(row.get(on)), []).append(i)
    matched_right: set[int] = set()
    joined: list[dict] = []
    for left in left_rows:
        matches = right_by_key.get(_group_key(left.get(on)), [])
        if not matches and join_type in ("left", "full"):
            joined.append(
                {**{c: left.get(c) for c in left_columns},
                 **{name: empty for name in right_names.values()}})
        for i in matches:
            matched_right.add(i)
            right = right_rows[i]
            joined.append(
                {**{c: left.get(c) for c in left_columns},
                 **{name: right.get(column)
                    for column, name in right_names.items()}})
    if join_type in ("right", "full"):
        for i, right in enumerate(right_rows):
            if i in matched_right:
                continue
            row = {c: empty for c in left_columns}
            row[on] = right.get(on)
            row.update({name: right.get(column)
                        for column, name in right_names.items()})
            joined.append(row)
    return joined, output_columns


#: Functions --aggregate/--rolling accept.
_AGG_FUNCS = ("sum", "avg", "min", "max", "count")


def _aggregate_column(column: str, func: str) -> str:
    """The output column an --aggregate spec produces."""
    return f"{column}_{func}"


def _rolling_column(column: str, window: int, func: str) -> str:
    """The column a --rolling spec appends."""
    return f"{column}_rolling_{window}_{func}"


def _validate_aggregate(specs: list[tuple[str, str]],
                        available: list[str],
                        group_by: str | None = None) -> None:
    """Reject an --aggregate spec that cannot be applied.

    Unknown columns and an output name colliding with the group
    column are AggregationErrors (exit 2), validated against the
    (possibly reshaped) column list so a bad spec errors even when
    no rows survive --filter. Duplicate output names are rejected
    earlier, in parse_args.
    """
    unknown = [c for c, _ in specs if c not in available]
    if unknown:
        raise AggregationError(
            "--aggregate names unknown column(s): "
            + ", ".join(unknown)
            + "; available columns: " + ", ".join(available)
        )
    if group_by is not None:
        clash = [_aggregate_column(c, f) for c, f in specs
                 if _aggregate_column(c, f) == group_by]
        if clash:
            raise AggregationError(
                "--aggregate output column(s) " + ", ".join(clash)
                + f" would collide with the --group-by column "
                f"{group_by!r}; rename that column first"
            )


def _validate_rolling(specs: list[tuple[str, int, str]],
                      available: list[str]) -> None:
    """Reject a --rolling spec that cannot be applied.

    Like _validate_aggregate (exit 2, checked against the column
    list, empty results included). A later spec may name an
    earlier spec's generated column, so the available list grows
    as specs are checked; a generated name that already exists
    would silently overwrite that column, so it is an error.
    """
    known = list(available)
    for column, window, func in specs:
        if column not in known:
            raise AggregationError(
                "--rolling names unknown column: " + column
                + "; available columns: " + ", ".join(known)
            )
        generated = _rolling_column(column, window, func)
        if generated in known:
            raise AggregationError(
                f"--rolling would create column {generated!r}, "
                "which already exists; rename that column first"
            )
        known.append(generated)


def _is_missing(value) -> bool:
    """An empty cell for --aggregate/--rolling: null, or "" (the
    --no-infer / JSON spelling of empty)."""
    return value is None or value == ""


def _numeric_cell(value, column: str, func: str, flag: str):
    """One cell as a number for a numeric aggregate/rolling func.

    Returns None for an empty cell (skipped). Numbers pass through;
    numeric strings are read as numbers (the strict inference
    rules, so --no-infer and JSON string values aggregate, while
    "nan"/"1_000" do not). Anything else — a plain string, a
    boolean (bool is an int subclass, but true is not 1 here), a
    nested value — is an AggregationError: silently skipping it
    would corrupt the result. The offending value is named by
    type and column, not echoed whole (it could be huge).
    """
    if _is_missing(value):
        return None
    if isinstance(value, bool):
        raise AggregationError(
            f"{flag} {column}:{func} needs numbers, but column "
            f"{column!r} holds a boolean; filter those rows out "
            "or aggregate a numeric column"
        )
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        inferred = infer_value(value)
        if isinstance(inferred, (int, float)) \
                and not isinstance(inferred, bool):
            return inferred
    raise AggregationError(
        f"{flag} {column}:{func} needs numbers, but column "
        f"{column!r} holds a {_json_type_name(value)} value; "
        "filter those rows out or aggregate a numeric column"
    )


def _exact_number(exact: Fraction):
    """An exact Fraction as a JSON number, overflow-safe: a float
    when one can hold it, else the exact/nearest int (the same
    policy as _column_mean, so a sum past float range never
    becomes bare Infinity)."""
    try:
        return float(exact)
    except OverflowError:
        if exact.denominator == 1:
            return exact.numerator
        return round(exact)


def _aggregate_value(values: list, column: str, func: str,
                     flag: str):
    """FUNC over one column's values (--aggregate).

    count counts non-empty cells of any type. The numeric
    functions skip empty cells; over no numbers sum is 0 and
    avg/min/max are null. An all-int sum stays an int; other sums
    are exact (Fraction) so 1e308 + 1e308 stays finite, and avg
    reuses the overflow-safe _column_mean.
    """
    if func == "count":
        return sum(1 for v in values if not _is_missing(v))
    numbers = [n for n in (_numeric_cell(v, column, func, flag)
                           for v in values) if n is not None]
    if not numbers:
        return 0 if func == "sum" else None
    if func == "sum":
        if all(isinstance(n, int) for n in numbers):
            return sum(numbers)
        return _exact_number(sum(Fraction(n) for n in numbers))
    if func == "avg":
        return _column_mean(numbers)
    if func == "min":
        return min(numbers)
    return max(numbers)


def aggregate_rows(rows: list[dict],
                   specs: list[tuple[str, str]],
                   group_by: str | None = None
                   ) -> tuple[list[dict], list[str]]:
    """Collapse rows to aggregates (--aggregate COL:FUNC ...).

    Without *group_by*: one output row holding COL_FUNC per spec,
    even for empty *rows* (sum/count 0, avg/min/max null). With
    *group_by*: one flat row per group — the group column first
    (first-seen original value; groups match as rendered text,
    like --group-by keys, so 36 and "36" are one group), then the
    aggregates, groups in first-seen order; empty *rows* yields
    no rows. Returns ``(rows, output_columns)``, known even for
    empty input. Callers validate first with _validate_aggregate().
    """
    columns = [_aggregate_column(c, f) for c, f in specs]
    if group_by is None:
        buckets: list[tuple[object, list[dict]]] = [(None, rows)]
        output_columns = columns
    else:
        order: list[str] = []
        grouped: dict[str, tuple[object, list[dict]]] = {}
        for row in rows:
            key = _group_key(row.get(group_by))
            if key not in grouped:
                grouped[key] = (row.get(group_by), [])
                order.append(key)
            grouped[key][1].append(row)
        buckets = [grouped[key] for key in order]
        output_columns = [group_by, *columns]
    aggregated = []
    for group_value, bucket in buckets:
        out: dict = {}
        if group_by is not None:
            out[group_by] = group_value
        for (column, func), name in zip(specs, columns):
            out[name] = _aggregate_value(
                [row.get(column) for row in bucket],
                column, func, "--aggregate")
        aggregated.append(out)
    return aggregated, output_columns


def rolling_rows(rows: list[dict],
                 specs: list[tuple[str, int, str]],
                 group_keys: list[str] | None = None
                 ) -> tuple[list[dict], list[str]]:
    """Append rolling-window columns (--rolling COL:WINDOW:FUNC).

    Each spec appends COL_rolling_WINDOW_FUNC: for every row, FUNC
    over the trailing WINDOW rows ending at that row, in the
    current row order (partial windows at the start). With
    *group_keys* (the parallel --group-by keys) windows never
    cross a group boundary — each group's rows form their own
    sequence, in row order. Empty cells are skipped (count counts
    non-empty cells in the window; sum over an all-empty window
    is 0, avg/min/max null); non-numeric cells error like
    --aggregate. Specs apply in order, so a later spec may roll
    an earlier spec's column. Returns ``(rows, added_columns)``.
    Callers validate first with _validate_rolling().

    Sliding state per partition (running exact sum + count, a
    monotonic deque for min/max) keeps this O(rows) per spec
    instead of O(rows x window).
    """
    from collections import deque

    out = [dict(row) for row in rows]
    added: list[str] = []
    # Partition row indices by group key, preserving row order
    # within each partition (one partition when ungrouped).
    partitions: dict[str | None, list[int]] = {}
    for i in range(len(out)):
        key = group_keys[i] if group_keys is not None else None
        partitions.setdefault(key, []).append(i)
    for column, window, func in specs:
        name = _rolling_column(column, window, func)
        added.append(name)
        if func == "count":
            # Presence as 1/None, so the shared present-tally
            # below is the window count.
            cells: list = [None if _is_missing(row.get(column)) else 1
                           for row in out]
        else:
            cells = [_numeric_cell(row.get(column), column, func,
                                   "--rolling") for row in out]
        for indices in partitions.values():
            running = Fraction(0)   # exact window sum (sum/avg)
            present = 0             # non-empty cells in window
            floats = 0              # float cells in window (sum
                                    # stays int while this is 0)
            extremes: deque = deque()  # monotonic, for min/max
            for pos, i in enumerate(indices):
                value = cells[i]
                if value is not None:
                    present += 1
                    if isinstance(value, float):
                        floats += 1
                    if func in ("sum", "avg"):
                        running += Fraction(value)
                    elif func in ("min", "max"):
                        while extremes and (
                                (func == "min"
                                 and cells[extremes[-1]] >= value)
                                or (func == "max"
                                    and cells[extremes[-1]] <= value)):
                            extremes.pop()
                        extremes.append(i)
                if pos >= window:
                    leaving = cells[indices[pos - window]]
                    if leaving is not None:
                        present -= 1
                        if isinstance(leaving, float):
                            floats -= 1
                        if func in ("sum", "avg"):
                            running -= Fraction(leaving)
                    if extremes and extremes[0] == indices[pos - window]:
                        extremes.popleft()
                if func == "count":
                    out[i][name] = present
                elif func == "sum":
                    if not present:
                        out[i][name] = 0
                    elif floats:
                        out[i][name] = _exact_number(running)
                    else:
                        out[i][name] = running.numerator
                elif func == "avg":
                    out[i][name] = (_exact_number(running / present)
                                    if present else None)
                else:  # min / max
                    out[i][name] = (cells[extremes[0]]
                                    if extremes else None)
    return out, added


def _json_type_name(value) -> str:
    """One value's JSON type name for --stats.

    Booleans are checked before numbers because in Python bool is a
    subclass of int (True == 1), so without the check True would
    count as a number.
    """
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, (int, float)):
        return "number"
    if isinstance(value, str):
        return "string"
    if isinstance(value, list):
        return "array"
    if isinstance(value, dict):
        return "object"
    return "null"


def _column_mean(values: list):
    """Mean of a numeric column's values, overflow-safe (v1.13.0 fix).

    The plain ``sum(values) / len(values)`` overflowed two ways:
    floats near the float64 ceiling summed to inf, so --stats
    emitted bare ``Infinity`` — not valid JSON — for a column like
    [1e308, 1e308] whose mean is a perfectly finite 1e308; and
    huge ints (a 400-digit CSV cell infers to an int) raised an
    uncaught OverflowError converting the quotient to float. The
    plain computation is kept when it yields a finite float (so
    ordinary means are bit-for-bit what they were); otherwise the
    mean is computed exactly with Fraction and converted back —
    an exact integer mean beyond float range stays an int, and a
    non-integer mean beyond float range rounds to the nearest int
    (its fractional part is far below float resolution there).
    """
    try:
        mean = sum(values) / len(values)
    except OverflowError:
        mean = None
    if mean is not None and math.isfinite(mean):
        return mean
    exact = sum(Fraction(v) for v in values) / len(values)
    try:
        return float(exact)
    except OverflowError:
        # Beyond float range entirely: an exact integer mean stays
        # that int; a fractional one rounds to the nearest int.
        if exact.denominator == 1:
            return exact.numerator
        return round(exact)


def column_stats(values: list) -> dict:
    """Summarise one column's values (--stats).

    Returns {"type", "count", "null", "distinct"}: "type" is the
    single JSON type of the non-null values, "mixed" when they differ,
    or "null" when every value is null; "count" is the non-null
    count, "null" the null count, "distinct" the number of distinct
    non-null values (compared by JSON spelling, so 36 and "36" are
    distinct, and nested values compare by content). A column whose
    non-null values are all numbers also gets "min", "max", and
    "mean" (mean is a float, even for all-int columns — except when
    the exact mean is beyond float range, where it stays an int;
    see _column_mean).
    """
    non_null = [v for v in values if v is not None]
    types = {_json_type_name(v) for v in non_null}
    if not non_null:
        type_name = "null"
    elif len(types) == 1:
        type_name = next(iter(types))
    else:
        type_name = "mixed"
    distinct = len({json.dumps(v, ensure_ascii=False, sort_keys=True)
                    for v in non_null})
    stats = {"type": type_name, "count": len(non_null),
             "null": len(values) - len(non_null), "distinct": distinct}
    if non_null and all(isinstance(v, (int, float))
                        and not isinstance(v, bool) for v in non_null):
        stats["min"] = min(non_null)
        stats["max"] = max(non_null)
        stats["mean"] = _column_mean(non_null)
    return stats


def compute_stats(rows: list[dict], columns: list[str],
                  deduped: int | None = None) -> dict:
    """Summarise *rows* (--stats): row count plus one per-column
    summary (see column_stats), in column order.

    A row missing a column counts as null for it (JSON -> CSV rows
    can have ragged keys; CSV/.xlsx rows always carry every header
    column, and --columns guarantees the named columns exist). When
    *deduped* is given (--dedupe was on), the summary gains a
    "deduped" field with the number of duplicate rows removed, so
    the count is in the JSON as well as on stderr.
    """
    stats: dict = {"rows": len(rows)}
    if deduped is not None:
        stats["deduped"] = deduped
    stats["columns"] = {c: column_stats([row.get(c) for row in rows])
                        for c in columns}
    return stats


def _read_csv_table(path: Path, delimiter: str | None, infer: bool,
                    columns: list[str] | None = None,
                    filters: list[tuple[str, str]] | None = None,
                    sort_by: str | None = None,
                    group_by: str | None = None,
                    rename: list[tuple[str, str]] | None = None
                    ) -> tuple[list[dict], list[str]]:
    """Read a CSV file into (rows, header). Raises ConversionError.

    The header is returned alongside the rows because --transpose
    needs the column names even when no data rows survive
    (header-only input, a --filter matching nothing, --limit 0);
    read_csv() below keeps the rows-only shape for other callers.

    delimiter=None means auto-detect from the file's first lines.
    columns (from --columns) is validated against the header here, so
    an unknown name fails before any row is converted; filters (from
    --filter) is validated the same way, as are sort_by/group_by —
    validating those against the header (not the surviving rows)
    means an unknown name errors even when --filter empties the
    result, and a group column dropped by --columns is not falsely
    reported unknown on an empty result. rename (from --rename) is
    validated the same way, against the columns that will actually be
    output (--columns when given, else the header): it used to be
    validated only against surviving rows, so an unknown rename on a
    --filter-emptied or header-only file was silently ignored and the
    tool printed [] with exit 0 (v1.12.0 fix).
    """
    try:
        handle = path.open("r", encoding="utf-8-sig", newline="")
    except OSError as exc:
        raise ConversionError(f"cannot read input file: {exc.strerror or exc}") from exc

    with handle:
        if delimiter is None:
            try:
                delimiter = detect_delimiter(handle)
            except UnicodeDecodeError as exc:
                # A file that is not valid UTF-8 used to crash with an
                # uncaught traceback from inside the sniffer; report it
                # like any other unreadable input.
                raise ConversionError(
                    f"input file is not valid UTF-8 text: {exc}"
                ) from exc
        try:
            reader = csv.DictReader(handle, delimiter=delimiter, strict=True)
            if reader.fieldnames is None:
                raise ConversionError("input file is empty (no header row found)")
            for i, name in enumerate(reader.fieldnames):
                # A whitespace-only column name is an empty name too: it
                # used to slip through (only "" was rejected) and become
                # a " " key in the output.
                if name is None or name.strip() == "":
                    raise ConversionError(
                        "header row contains an empty column name "
                        f"(column {i + 1}); check the delimiter and the header"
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
            if columns is not None:
                _validate_columns(columns, reader.fieldnames)
            if filters is not None:
                _validate_filters(filters, reader.fieldnames)
            if sort_by is not None:
                _validate_sort_by(sort_by, reader.fieldnames)
            if group_by is not None:
                _validate_group_by(group_by, reader.fieldnames)
            if rename is not None:
                validate_rename(
                    rename,
                    columns if columns is not None else reader.fieldnames)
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
        except UnicodeDecodeError as exc:
            # Decoding happens lazily while iterating the reader, so a
            # bad byte mid-file surfaces here, not at open() time; same
            # clean error as a bad byte in the sniffed sample above.
            raise ConversionError(
                f"input file is not valid UTF-8 text: {exc}"
            ) from exc
        except csv.Error as exc:
            raise ConversionError(f"malformed CSV: {exc}") from exc
        header = list(reader.fieldnames or [])
    return rows, header


def read_csv(path: Path, delimiter: str | None, infer: bool,
             columns: list[str] | None = None,
             filters: list[tuple[str, str]] | None = None,
             sort_by: str | None = None,
             group_by: str | None = None,
             rename: list[tuple[str, str]] | None = None) -> list[dict]:
    """Read a CSV file into a list of dicts (see _read_csv_table)."""
    rows, _header = _read_csv_table(
        path, delimiter, infer, columns=columns, filters=filters,
        sort_by=sort_by, group_by=group_by, rename=rename)
    return rows


_MISSING = object()  # sentinel: "key not present yet" for nest_row()


def _xlsx_cell_string(value):
    """Render one .xlsx cell value as a string (--no-infer mode).

    Booleans become "true"/"false" (matching CSV --no-infer, where the
    cell text "true" stays "true"), dates/times become ISO-8601 strings,
    everything else uses str(). Empty cells are "".
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (datetime.datetime, datetime.date,
                          datetime.time)):
        return value.isoformat()
    return str(value)


def _xlsx_header_cell(value, column: int) -> str:
    """One header cell of an .xlsx sheet as a column name.

    Numeric headers become their str() ("2020"); empty or
    whitespace-only headers are an error, like the CSV path.
    """
    if value is None or (isinstance(value, str) and value.strip() == ""):
        raise ConversionError(
            "header row contains an empty column name "
            f"(column {column + 1}); check the sheet's first row"
        )
    return value if isinstance(value, str) else str(value)


def _read_xlsx_table(path: Path, sheet: str | None, infer: bool,
                     columns: list[str] | None = None,
                     filters: list[tuple[str, str]] | None = None,
                     sort_by: str | None = None,
                     group_by: str | None = None,
                     rename: list[tuple[str, str]] | None = None
                     ) -> tuple[list[dict], list[str]]:
    """Read an .xlsx workbook into (rows, header). Raises ConversionError.

    The header rides along for --transpose, like _read_csv_table;
    read_xlsx() below keeps the rows-only shape.

    The active sheet is read, or *sheet* when named. Same row model as
    read_csv: the first row is the header, blank rows are skipped,
    short rows are padded with null, long rows are an error, and
    duplicate/empty header names are an error. Cell values keep their
    native types (numbers, booleans, strings); dates/times become
    ISO-8601 strings, since JSON has no date type. Requires the
    optional openpyxl package. columns (from --columns) is validated
    against the header here, like read_csv; filters (from --filter),
    sort_by, group_by, and rename (against the output columns) are
    validated the same way, so an unknown name errors even when no
    rows survive.
    """
    try:
        import openpyxl
    except ImportError:
        raise ConversionError(
            "reading .xlsx files needs the 'openpyxl' package "
            "(pip install openpyxl)"
        ) from None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except OSError as exc:
        raise ConversionError(
            f"cannot read input file: {exc.strerror or exc}") from exc
    except Exception as exc:
        raise ConversionError(f"cannot read .xlsx file: {exc}") from exc
    if sheet is not None:
        if sheet not in wb.sheetnames:
            raise ConversionError(
                f"sheet {sheet!r} not found in {path.name}; available "
                f"sheets: {', '.join(wb.sheetnames)}"
            )
        ws = wb[sheet]
    else:
        ws = wb.active
    if ws is None:
        raise ConversionError(f".xlsx file {path.name} has no sheets")

    rows_iter = ws.iter_rows(values_only=True)
    try:
        header = next(rows_iter)
    except StopIteration:
        raise ConversionError("input file is empty (no header row found)")
    # openpyxl pads every row to the sheet's widest row, so a value —
    # or even a styled-but-empty cell — in a far column makes the
    # header (and every data row) look longer than it is; a trailing
    # run of empty cells is padding, not columns. Drop it before the
    # header is read, or a good sheet is rejected with a bogus
    # "empty column name" error (see the long-row check below, which
    # trims the same way).
    header = list(header)
    while header and header[-1] is None:
        header.pop()
    fieldnames = [_xlsx_header_cell(c, i) for i, c in enumerate(header)]
    if len(set(fieldnames)) != len(fieldnames):
        dupes = sorted({name for name in fieldnames
                        if fieldnames.count(name) > 1})
        raise ConversionError(
            "header row contains duplicate column name(s): "
            + ", ".join(dupes)
        )
    if columns is not None:
        _validate_columns(columns, fieldnames)
    if filters is not None:
        _validate_filters(filters, fieldnames)
    if sort_by is not None:
        _validate_sort_by(sort_by, fieldnames)
    if group_by is not None:
        _validate_group_by(group_by, fieldnames)
    if rename is not None:
        validate_rename(
            rename, columns if columns is not None else fieldnames)
    rows: list[dict] = []
    for line_no, values in enumerate(rows_iter, start=2):
        values = list(values)
        # Same padding as the header above: drop trailing empty cells
        # before the long-row check, or a value in a far column on
        # one row makes every other (innocent) row look too long and
        # the error blames the wrong line.
        while values and values[-1] is None:
            values.pop()
        if len(values) > len(fieldnames):
            raise ConversionError(
                f"line {line_no}: row has more fields than the header "
                f"({len(fieldnames)} columns)"
            )
        values += [None] * (len(fieldnames) - len(values))
        if all(v is None or (isinstance(v, str) and v.strip() == "")
               for v in values):
            continue
        clean: dict = {}
        for name, v in zip(fieldnames, values):
            if v is None or (isinstance(v, str) and v.strip() == ""):
                clean[name] = ""
            elif isinstance(v, (datetime.datetime, datetime.date,
                                datetime.time)):
                clean[name] = v.isoformat()
            else:
                clean[name] = v
        if infer:
            rows.append({k: (infer_value(v) if isinstance(v, str) else v)
                         for k, v in clean.items()})
        else:
            rows.append({k: _xlsx_cell_string(v) for k, v in clean.items()})
    return rows, fieldnames


def read_xlsx(path: Path, sheet: str | None, infer: bool,
              columns: list[str] | None = None,
              filters: list[tuple[str, str]] | None = None,
              sort_by: str | None = None,
              group_by: str | None = None,
              rename: list[tuple[str, str]] | None = None) -> list[dict]:
    """Read an .xlsx workbook into a list of dicts (see _read_xlsx_table)."""
    rows, _header = _read_xlsx_table(
        path, sheet, infer, columns=columns, filters=filters,
        sort_by=sort_by, group_by=group_by, rename=rename)
    return rows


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


def write_json(rows: list[dict] | dict, out: Path | None, indent: int) -> None:
    try:
        text = json.dumps(rows, indent=indent, ensure_ascii=False) + "\n"
    except RecursionError:
        # --nested on a header with thousands of dotted segments
        # builds an object nested deeper than the (indented) JSON
        # encoder can recurse; it used to crash with an uncaught
        # traceback instead of the clean error every other bad
        # input gets (v1.15.0 fix).
        raise ConversionError(
            "output is nested too deeply to write as JSON "
            "(--nested header with too many dotted segments)"
        ) from None
    if out is None:
        sys.stdout.write(text)
    else:
        _write_text(out, text)


def _parse_float(raw: str):
    """Parse one JSON number literal, rejecting overflow to infinity.

    ``json.loads`` silently turns a literal like ``1e999`` into
    float('inf'); the CSV -> JSON direction already keeps "1e999" a
    string for exactly this reason, and --to-csv used to write the
    overflowed value out as bare "inf", destroying the number (and
    breaking the round-trip: the cell reads back as the string
    "inf"). Raising JSONDecodeError here makes read_json report it
    like any other invalid input, the same way _reject_constant
    handles the NaN/Infinity literals.
    """
    value = float(raw)
    if not math.isfinite(value):
        raise json.JSONDecodeError(
            f"number {raw!r} is out of range (not a finite number)",
            raw, 0)
    return value


def _parse_int(raw: str):
    """Parse one JSON integer literal, rejecting absurd digit counts.

    Python caps int<->str conversion (4300 digits by default), so a
    JSON integer with more digits than that made json.loads raise a
    bare ValueError — uncaught, it crashed --to-csv with a traceback
    instead of the clean error every other bad input gets (v1.14.0
    fix). Such a value could not be written back out as CSV text
    either (the same cap applies), so reject it here like
    _parse_float rejects overflow to infinity. The digit count is
    reported, never the literal itself (thousands of digits).
    """
    try:
        return int(raw)
    except ValueError:
        digits = len(raw.lstrip("-"))
        raise json.JSONDecodeError(
            f"integer with {digits} digits is out of range "
            f"(too many digits to convert)",
            raw, 0) from None


def read_json(path: Path) -> list[dict]:
    """Read a JSON array of objects. Raises ConversionError."""
    try:
        raw = path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError as exc:
        # read_text() decodes eagerly, and UnicodeDecodeError is a
        # ValueError, not an OSError — without this clause a
        # non-UTF-8 JSON file crashed with an uncaught traceback
        # instead of the clean error every other bad input gets.
        raise ConversionError(
            f"input file is not valid UTF-8 text: {exc}"
        ) from exc
    except OSError as exc:
        raise ConversionError(f"cannot read input file: {exc.strerror or exc}") from exc
    try:
        data = json.loads(raw, parse_constant=_reject_constant,
                          parse_float=_parse_float, parse_int=_parse_int)
    except json.JSONDecodeError as exc:
        raise ConversionError(f"invalid JSON: {exc}") from exc
    except RecursionError:
        # A value nested tens of thousands of levels deep exceeds
        # the JSON decoder's recursion limit; it used to crash with
        # an uncaught traceback instead of the clean error every
        # other bad input gets (v1.15.0 fix).
        raise ConversionError(
            "invalid JSON: value is nested too deeply to read"
        ) from None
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


def write_csv(rows: list[dict], out: Path | None, delimiter: str,
              fieldnames: list[str] | None = None) -> None:
    """Write rows as CSV. fieldnames (from --columns) is the column
    order when the caller knows it; otherwise it follows first
    appearance of each key across the rows.

    With no rows and no known columns (--to-csv --limit 0 and no
    --columns) there is nothing to write — not even a blank line,
    which is what the old code emitted (a lone "\\r\\n" from a
    header-less DictWriter). With known columns the header is still
    written, so --to-csv --columns a,b --limit 0 yields "a,b".
    """
    if fieldnames is None:
        fieldnames = []
        for row in rows:
            for key in row:
                if key not in fieldnames:
                    fieldnames.append(key)
    if not fieldnames:
        if out is not None:
            _write_text(out, "")
        return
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
        "--columns", metavar="A,B", default=None,
        help="output only these columns, in this order "
             "(comma-separated names; must match the header, or the JSON "
             "keys for --to-csv; with --nested, names refer to the flat "
             "header before nesting)",
    )
    parser.add_argument(
        "--filter", action="append", default=None, metavar="COL=VALUE",
        help="keep only rows where column COL equals VALUE (exact, "
             "case-sensitive); repeatable, rows must match all filters; "
             "applies to CSV, .xlsx, and --to-csv; runs before "
             "--columns and --limit/--offset; with --nested, names refer "
             "to the flat header before nesting",
    )
    parser.add_argument(
        "--rename", metavar="OLD=NEW,...", action="append", default=None,
        help="rename columns in the output: OLD=NEW pairs, comma-"
             "separated (e.g. --rename name=full_name,age=years); "
             "repeatable, every occurrence accumulates (so --rename "
             "name=full_name --rename age=years is the same); "
             "renaming one column twice is an error; applies after "
             "--filter/--columns (which use the original names) and "
             "before --nested; renaming to an existing name, or to "
             "the same name twice, is an error",
    )
    parser.add_argument(
        "--sort-by", metavar="COLUMN", default=None,
        help="sort rows by this column before output (ascending, "
             "stable; numbers sort numerically, strings as text; "
             "null sorts first); applies after --filter and before "
             "--columns/--rename/--limit/--offset, so the name refers "
             "to the original column (like --filter); an unknown name "
             "is an error naming the available columns",
    )
    parser.add_argument(
        "--group-by", metavar="COLUMN", default=None,
        help="group the output rows by this column: emit a JSON "
             "object mapping each distinct value to the array of rows "
             "with that value (keys in first-seen order; empty or "
             "missing values group under \"\"); applies after "
             "--filter/--sort-by and before --columns/--rename, so "
             "the name refers to the original column (like "
             "--filter/--sort-by) and the group column need not be "
             "output; the --limit/--offset window counts flat rows "
             "before grouping; an unknown name is an error naming "
             "the available columns; not valid with --to-csv "
             "except as the --aggregate grouping key (flat rows "
             "per group; see --aggregate)",
    )
    parser.add_argument(
        "--stats", action="store_true",
        help="CSV -> JSON: instead of the rows, emit a summary object "
             "({\"rows\": N, \"columns\": {name: {type, count, null, "
             "distinct, min, max, mean}}}); applies after --filter, "
             "--sort-by, --columns, --rename, and --limit/--offset, "
             "so it summarises the filtered, selected, renamed "
             "window; not valid with --to-csv, --nested, "
             "--group-by (unless --aggregate makes the output "
             "flat), or --transpose",
    )
    parser.add_argument(
        "--fill-missing", metavar="VALUE", default=None,
        help="CSV -> JSON: replace every empty cell (null, or \"\" "
             "with --no-infer) with VALUE; VALUE is inferred like a "
             "cell (--fill-missing 0 fills the number 0, "
             "--fill-missing N/A fills the string \"N/A\"), or kept "
             "as the literal string with --no-infer; runs right "
             "after reading, before --filter/--sort-by/--group-by/"
             "--columns/--rename/--nested/--stats, so the filled "
             "value behaves as if the source had contained it; "
             "not valid with --to-csv",
    )
    parser.add_argument(
        "--dedupe", action="store_true",
        help="drop exact duplicate rows, keeping the first "
             "occurrence and the order of the rest (type-sensitive: "
             "1, 1.0, true and \"1\" are different values); works "
             "for CSV, .xlsx, and --to-csv; runs after --fill-missing, "
             "--filter, --sort-by and --columns/--rename (so rows "
             "differing only in a dropped column count as "
             "duplicates) and before --limit/--offset, --nested, "
             "--group-by assembly and --stats; with --group-by the "
             "group value is part of a row's identity; the removed "
             "count is reported on stderr (and as a \"deduped\" "
             "field with --stats), never on stdout",
    )
    parser.add_argument(
        "--transpose", action="store_true",
        help="flip the final table: each original column becomes "
             "one output row {\"column\": name, \"row_1\": ..., "
             "\"row_2\": ...} (CSV/.xlsx -> JSON) or one CSV line "
             "under a \"column,row_1,row_2,...\" header (--to-csv); "
             "runs last, after --fill-missing/--filter/--sort-by/"
             "--columns/--rename/--dedupe and --limit/--offset, so "
             "those flags shape the original orientation; ragged "
             "rows pad with null/empty; with no surviving rows the "
             "output still has one row per original column; not "
             "valid with --nested, --group-by, or --stats",
    )
    parser.add_argument(
        "--pivot", metavar="INDEX,COLUMN,VALUE", default=None,
        help="spread a long table wide: each distinct INDEX value "
             "becomes a row, each distinct COLUMN value becomes a "
             "column (named by its rendered text, like --group-by "
             "keys), and the crossing cell holds VALUE; missing "
             "combinations pad with null; a duplicate (INDEX, "
             "COLUMN) pair is an error (exit 2), never an overwrite "
             "or aggregation; other columns are ignored; works for "
             "CSV, .xlsx, and --to-csv; reshapes mid-pipeline: "
             "--fill-missing/--filter/--sort-by name the original "
             "columns, --columns/--rename/--group-by/--dedupe/"
             "--limit/--offset/--nested/--stats/--transpose name "
             "the pivoted columns; cannot combine with --unpivot",
    )
    parser.add_argument(
        "--unpivot", metavar="ID[,ID...]", default=None,
        help="melt a wide table long: keep the named ID columns "
             "and turn every other column into "
             "{\"variable\": name, \"value\": cell} rows (one per "
             "input row per melted column, null cells included); "
             "at least one column must be left to melt, and an ID "
             "column named \"variable\" or \"value\" is an error; "
             "works for CSV, .xlsx, and --to-csv; reshapes "
             "mid-pipeline like --pivot (earlier flags name the "
             "original columns, later flags the melted ones); "
             "cannot combine with --pivot",
    )
    parser.add_argument(
        "--aggregate", metavar="COL:FUNC", action="append",
        default=None,
        help="collapse the table to aggregates: COL:FUNC with "
             "FUNC one of sum/avg/min/max/count, repeatable, one "
             "output column COL_FUNC per spec; without --group-by "
             "the output is a single row (even for empty input: "
             "sum/count 0, avg/min/max null), with --group-by "
             "COLUMN one flat row per group (group column first, "
             "first-seen order) instead of the grouped object — "
             "which also makes --group-by valid with --to-csv "
             "and lifts its --stats/--transpose bans; count counts "
             "non-empty cells of any type, the other functions "
             "skip empty cells and need numbers (numeric strings "
             "count; a non-numeric or boolean cell is an error, "
             "exit 2, as are an unknown column/function and a "
             "repeated output column); works for CSV, .xlsx, and "
             "--to-csv; runs after --fill-missing/--filter/"
             "--sort-by/--pivot/--unpivot/--rolling, and "
             "--columns/--rename/--dedupe/--limit/--offset/"
             "--nested/--stats/--transpose name the aggregated "
             "columns (--limit counts aggregated rows)",
    )
    parser.add_argument(
        "--rolling", metavar="COL:WINDOW:FUNC", action="append",
        default=None,
        help="append a rolling-window column "
             "COL_rolling_WINDOW_FUNC: for each row, FUNC (sum/"
             "avg/min/max/count) over the trailing WINDOW rows "
             "ending at that row (partial windows at the start); "
             "repeatable, later specs may name an earlier rolling "
             "column; empty cells are skipped (count counts "
             "non-empty cells; sum over an all-empty window is 0, "
             "avg/min/max null) and non-numeric cells error like "
             "--aggregate (exit 2, as do an unknown column/"
             "function, a non-positive window, and a generated "
             "name that already exists); with --group-by windows "
             "never cross a group boundary; works for CSV, .xlsx, "
             "and --to-csv; runs after --fill-missing/--filter/"
             "--sort-by (which sets the window order) and "
             "--pivot/--unpivot, before --aggregate and "
             "--columns/--rename/--dedupe/--limit/--offset/"
             "--nested/--stats/--transpose (rolling is computed "
             "over every surviving row, then the window selects)",
    )
    parser.add_argument(
        "--join", metavar="FILE", action="append", default=None,
        help="join a second table onto the input by a shared key "
             "column (see --on): FILE is CSV (its delimiter is "
             "auto-detected independently; --delimiter names the "
             "input only) or .xlsx (its active sheet; --sheet "
             "names the input only); the join runs right after "
             "reading, so --fill-missing/--filter/--sort-by/"
             "--pivot/--unpivot/--rolling/--aggregate/--group-by/"
             "--columns/--rename/--dedupe/--limit/--offset/"
             "--nested/--stats/--transpose all name and shape the "
             "joined table; output columns are the input columns, "
             "then the join file's columns except the key, with "
             "a \"_right\" suffix on a name the input already has; "
             "not valid with --to-csv; one --join only",
    )
    parser.add_argument(
        "--on", metavar="COLUMN", action="append", default=None,
        help="the --join key column, present under this name in "
             "both files (a name missing from either is an error, "
             "exit 2); keys match as rendered text, like "
             "--group-by keys (36 matches \"36\", an empty key "
             "matches an empty key), and duplicate keys produce "
             "every pairing (cartesian, like SQL)",
    )
    parser.add_argument(
        "--join-type", metavar="TYPE", action="append", default=None,
        help="how --join treats unmatched rows: inner (default, "
             "only matching pairs), left (keep every input row, "
             "unmatched join fields empty), right (keep every "
             "join-file row, appended after the pairs in file "
             "order), or full (keep unmatched rows from both)",
    )
    parser.add_argument(
        "--sheet", metavar="NAME", default=None,
        help=".xlsx input: read this sheet instead of the active sheet",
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
    if args.delimiter in ('"', "\r", "\n"):
        # The quote character and the line terminators cannot be
        # delimiters: --to-csv with --delimiter '"' (or a newline)
        # used to exit 0 writing unparseable CSV (the delimiter
        # was also the quoting/row-terminating character), and
        # CSV input with --delimiter '"' silently read a plain
        # file as one merged column (v1.17.0 fix).
        parser.error("--delimiter must not be the quote character "
                     "or a line terminator (got "
                     f"{args.delimiter!r})")
    if args.indent < 0:
        parser.error("--indent must be 0 or greater")
    if args.limit is not None and args.limit < 0:
        parser.error("--limit must be 0 or greater")
    if args.offset < 0:
        parser.error("--offset must be 0 or greater")
    if args.nested and args.to_csv:
        parser.error("--nested only applies to CSV -> JSON, not --to-csv")
    if args.group_by is not None and args.to_csv \
            and args.aggregate is None:
        # With --aggregate the group key becomes a flat column,
        # which CSV can hold; the grouped object cannot.
        parser.error("--group-by only applies to CSV -> JSON, not "
                     "--to-csv (except as the --aggregate "
                     "grouping key)")
    if args.stats and args.to_csv:
        parser.error("--stats only applies to CSV -> JSON, not --to-csv")
    if args.stats and args.nested:
        parser.error("--stats cannot be combined with --nested "
                     "(stats summarise flat rows, not nested objects)")
    if args.fill_missing is not None and args.to_csv:
        parser.error("--fill-missing only applies to CSV -> JSON, "
                     "not --to-csv")
    if args.fill_missing is not None and args.fill_missing.strip() == "":
        parser.error("--fill-missing VALUE must not be empty or "
                     "whitespace-only (it would fill empty cells "
                     "with emptiness)")
    if args.stats and args.group_by is not None \
            and args.aggregate is None:
        # With --aggregate the output is flat rows again, which
        # --stats can summarise.
        parser.error("--stats cannot be combined with --group-by "
                     "(grouped output is already a summary by value)")
    if args.transpose and args.nested:
        parser.error("--transpose cannot be combined with --nested "
                     "(transpose flips a flat table; nested output "
                     "is not one)")
    if args.transpose and args.group_by is not None \
            and args.aggregate is None:
        # With --aggregate the output is a flat table again,
        # which --transpose can flip.
        parser.error("--transpose cannot be combined with --group-by "
                     "(grouped output is an object of row arrays, "
                     "not a flat table)")
    if args.transpose and args.stats:
        parser.error("--transpose cannot be combined with --stats "
                     "(stats summarise the table; transpose flips it)")
    if args.pivot is not None and args.unpivot is not None:
        parser.error("--pivot cannot be combined with --unpivot "
                     "(one reshapes long to wide, the other wide "
                     "to long; pick one)")
    if args.pivot is not None:
        spec = [c.strip() for c in args.pivot.split(",")]
        if len(spec) != 3 or any(c == "" for c in spec):
            parser.error("--pivot needs INDEX,COLUMN,VALUE "
                         f"(got {args.pivot!r})")
        if len(set(spec)) != 3:
            parser.error("--pivot INDEX, COLUMN, and VALUE must be "
                         f"three different columns (got {args.pivot!r})")
        args.pivot = tuple(spec)
    if args.unpivot is not None:
        id_columns = [c.strip() for c in args.unpivot.split(",")]
        if any(c == "" for c in id_columns):
            parser.error("--unpivot must not contain empty names "
                         "(got empty item in "
                         f"{args.unpivot!r}; separate ID columns "
                         "with commas)")
        if len(set(id_columns)) != len(id_columns):
            dupes = sorted({c for c in id_columns
                            if id_columns.count(c) > 1})
            parser.error("--unpivot names ID column(s) twice: "
                         + ", ".join(dupes))
        args.unpivot = id_columns
    if args.aggregate is not None:
        # COL:FUNC, split from the right so a column name may
        # itself contain ":"; FUNC is case-insensitive.
        specs: list[tuple[str, str]] = []
        for spec in args.aggregate:
            column, sep, func = spec.rpartition(":")
            column, func = column.strip(), func.strip().lower()
            if not sep or column == "" or func not in _AGG_FUNCS:
                parser.error("--aggregate needs COL:FUNC with FUNC "
                             "one of " + "/".join(_AGG_FUNCS)
                             + f" (got {spec!r})")
            specs.append((column, func))
        outputs = [_aggregate_column(c, f) for c, f in specs]
        if len(set(outputs)) != len(outputs):
            dupes = sorted({o for o in outputs
                            if outputs.count(o) > 1})
            parser.error("--aggregate names output column(s) "
                         "twice: " + ", ".join(dupes))
        args.aggregate = specs
    if args.rolling is not None:
        # COL:WINDOW:FUNC, split from the right twice so a column
        # name may itself contain ":".
        rolling_specs: list[tuple[str, int, str]] = []
        for spec in args.rolling:
            column, sep, rest = spec.rpartition(":")
            column, sep2, window_text = column.rpartition(":")
            column = column.strip()
            func = rest.strip().lower()
            window_text = window_text.strip()
            window = None
            if sep and sep2 and column != "" \
                    and func in _AGG_FUNCS \
                    and window_text.isdigit():
                try:
                    window = int(window_text)
                except ValueError:
                    window = None  # absurd digit count
            if window is None or window < 1:
                parser.error("--rolling needs COL:WINDOW:FUNC with "
                             "WINDOW a positive integer and FUNC "
                             "one of " + "/".join(_AGG_FUNCS)
                             + f" (got {spec!r})")
            rolling_specs.append((column, window, func))
        outputs = [_rolling_column(c, w, f)
                   for c, w, f in rolling_specs]
        if len(set(outputs)) != len(outputs):
            dupes = sorted({o for o in outputs
                            if outputs.count(o) > 1})
            parser.error("--rolling names output column(s) "
                         "twice: " + ", ".join(dupes))
        args.rolling = rolling_specs
    if args.to_csv and args.no_infer:
        # --no-infer controls CSV cell type inference, which --to-csv
        # never does (its values already have JSON types); it used to
        # be silently ignored here, so a typo'd flag looked like it
        # did something while the conversion ignored it.
        parser.error("--no-infer only applies to CSV -> JSON, not --to-csv")
    if args.to_csv and args.indent != 2:
        # --indent only affects JSON output, which --to-csv never
        # produces; same silent-ignore as --no-infer above. The
        # default 2 is indistinguishable from an explicit --indent 2,
        # which is a no-op either way, so only a changed value errors.
        parser.error("--indent only applies to CSV -> JSON, not --to-csv")
    if args.columns is not None:
        columns = [c.strip() for c in args.columns.split(",")]
        if any(c == "" for c in columns):
            parser.error("--columns must not contain empty names "
                         "(got empty item in "
                         f"{args.columns!r}; separate names with commas)")
        # A repeated name cannot produce a repeated key; keep the first.
        args.columns = list(dict.fromkeys(columns))
    if args.filter is not None:
        filters: list[tuple[str, str]] = []
        for spec in args.filter:
            if "=" not in spec:
                parser.error("--filter needs COL=VALUE "
                             f"(got {spec!r})")
            col, value = spec.split("=", 1)
            if col == "":
                parser.error("--filter needs a column name before '=' "
                             f"(got {spec!r})")
            filters.append((col, value))
        args.filters = filters
    else:
        args.filters = None
    if args.rename is not None:
        # --rename is repeatable: each occurrence holds comma-separated
        # OLD=NEW pairs and all of them accumulate into one mapping
        # (a second --rename used to silently replace the first).
        mapping: list[tuple[str, str]] = []
        for spec in (pair for occurrence in args.rename
                     for pair in occurrence.split(",")):
            if "=" not in spec:
                parser.error("--rename needs OLD=NEW "
                             f"(got {spec!r})")
            old, new = spec.split("=", 1)
            old, new = old.strip(), new.strip()
            if old == "" or new == "":
                parser.error("--rename needs non-empty OLD and NEW names "
                             f"(got {spec!r})")
            mapping.append((old, new))
        # One old name renamed twice is ambiguous — within one flag or
        # across repeats — so it is an error, never first/last-wins.
        if len({old for old, _ in mapping}) != len(mapping):
            dupes = sorted({old for old, _ in mapping
                            if [o for o, _ in mapping].count(old) > 1})
            parser.error("--rename names column(s) twice: "
                         + ", ".join(dupes))
        args.rename = mapping
    else:
        args.rename = None
    # --join/--on/--join-type are single-use: collected with
    # action="append" so a repeat is an error here instead of
    # silently replacing the first occurrence.
    for flag, values in (("--join", args.join), ("--on", args.on),
                         ("--join-type", args.join_type)):
        if values is not None and len(values) > 1:
            parser.error(f"{flag} may be given only once "
                         "(one join per run)")
    join_type_given = args.join_type is not None
    args.join = args.join[0] if args.join else None
    args.on = args.on[0] if args.on else None
    args.join_type = (args.join_type[0].strip().lower()
                      if args.join_type else "inner")
    if args.join is None and args.on is not None:
        parser.error("--on only applies with --join FILE")
    if args.join is None and join_type_given:
        parser.error("--join-type only applies with --join FILE")
    if args.join is not None and args.on is None:
        parser.error("--join needs --on COLUMN (the key column "
                     "present in both files)")
    if args.join_type not in _JOIN_TYPES:
        parser.error("--join-type must be one of "
                     + "/".join(_JOIN_TYPES)
                     + f" (got {args.join_type!r})")
    if args.join is not None and args.to_csv:
        parser.error("--join only applies to CSV -> JSON, "
                     "not --to-csv")
    if args.join is not None \
            and args.join.lower().endswith(".json"):
        parser.error("--join needs a CSV (or .xlsx) file, "
                     "not JSON")
    is_xlsx = args.input.lower().endswith(".xlsx")
    if is_xlsx and args.to_csv:
        parser.error("--to-csv needs a JSON file; .xlsx input is "
                     "for CSV -> JSON (drop --to-csv)")
    if is_xlsx and args.delimiter is not None:
        parser.error("--delimiter does not apply to .xlsx input")
    if args.sheet is not None and not is_xlsx:
        parser.error("--sheet only applies to .xlsx input")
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
            available: list[str] = []
            for row in rows:
                for key in row:
                    if key not in available:
                        available.append(key)
            if args.filters is not None:
                _validate_filters(args.filters, available)
                rows = filter_rows(rows, args.filters)
            if args.sort_by is not None:
                # Sorting applies to the flat rows, after --filter and
                # before --columns drops columns — so a sort column
                # need not be output.
                _validate_sort_by(args.sort_by, available)
                rows = sort_rows(rows, args.sort_by)
            # --pivot/--unpivot reshape mid-pipeline: --filter and
            # --sort-by above named the original keys, everything
            # below (--columns/--rename/--dedupe/window/--transpose)
            # names the reshaped columns. The spec is validated
            # against every key seen, so an unknown name errors
            # even when --filter emptied the rows.
            reshaped_columns = available
            if args.pivot is not None:
                _validate_pivot(args.pivot, available)
                rows, reshaped_columns = pivot_rows(rows, *args.pivot)
            elif args.unpivot is not None:
                _validate_unpivot(args.unpivot, available)
                rows, reshaped_columns = unpivot_rows(
                    rows, available, args.unpivot)
            # --rolling then --aggregate, after the reshape:
            # --group-by (only valid here with --aggregate) names
            # the reshaped columns and partitions the rolling
            # windows; --columns/--rename/--dedupe/window/
            # --transpose below name the rolled/aggregated
            # columns. Specs validate against the column list, so
            # an unknown name errors (exit 2) even when --filter
            # emptied the rows.
            group_keys = None
            if args.group_by is not None:
                _validate_group_by(args.group_by, reshaped_columns)
                group_keys = [_group_key(row.get(args.group_by))
                              for row in rows]
            if args.rolling is not None:
                _validate_rolling(args.rolling, reshaped_columns)
                rows, added = rolling_rows(rows, args.rolling,
                                           group_keys)
                reshaped_columns = [*reshaped_columns, *added]
            if args.aggregate is not None:
                _validate_aggregate(args.aggregate,
                                    reshaped_columns,
                                    group_by=args.group_by)
                rows, reshaped_columns = aggregate_rows(
                    rows, args.aggregate, group_by=args.group_by)
            if args.columns is not None:
                _validate_columns(args.columns, reshaped_columns)
                rows = select_columns(rows, args.columns)
            # The output columns in order, known even if no rows
            # survive: --columns when given, else the reshaped
            # columns (or every key seen, first-appearance order,
            # so ragged JSON rows transpose with null/empty
            # padding). --transpose needs this list; the plain path
            # keeps fieldnames=None so an empty window without
            # --columns still writes nothing — but a reshaped
            # table's columns are known even with zero rows, so
            # its header is written like the --columns case.
            output_columns = (args.columns if args.columns is not None
                              else reshaped_columns)
            fieldnames = (output_columns
                          if args.pivot is not None
                          or args.unpivot is not None
                          or args.aggregate is not None
                          or args.rolling is not None
                          else args.columns)
            if args.rename is not None:
                # Validation uses the columns actually being output
                # (--columns when given, else the reshaped columns
                # or every key seen), so a rename of a dropped
                # column is an error, not a silent no-op — same
                # rule as --columns/--filter.
                validate_rename(args.rename, output_columns)
                rows = rename_rows(rows, args.rename)
                rename = dict(args.rename)
                output_columns = [rename.get(c, c)
                                  for c in output_columns]
                if fieldnames is not None:
                    fieldnames = [rename.get(c, c) for c in fieldnames]
            if args.dedupe:
                # Dedupe sees the output shape (after --filter,
                # --sort-by, --columns, --rename) and runs before
                # the window, so --limit counts deduped rows.
                rows, _, removed = dedupe_rows(rows)
                _report_dedupe(removed)
            rows = apply_window(rows, args.offset, args.limit)
            if args.transpose:
                # Flip last: the header is the original column
                # names as data under "column", then one row_N
                # column per surviving row — with zero rows that is
                # a "column"-only CSV, one line per column name.
                write_csv(
                    transpose_rows(rows, output_columns),
                    out_path, args.delimiter or ",",
                    fieldnames=["column"] + [f"row_{i}" for i in
                                             range(1, len(rows) + 1)])
            else:
                write_csv(rows, out_path, args.delimiter or ",",
                          fieldnames=fieldnames)
        else:
            # With --pivot/--unpivot/--aggregate/--rolling,
            # --columns/--rename/--group-by name the reshaped/
            # aggregated/rolled columns, not the header, so their
            # validation is deferred until after the reshape below
            # (the readers would reject e.g. --columns variable
            # against the original header). --filter/--sort-by keep
            # naming the original columns and are validated by the
            # readers as usual.
            reshaping = (args.pivot is not None
                         or args.unpivot is not None
                         or args.aggregate is not None
                         or args.rolling is not None
                         or args.join is not None)
            # With --join, --filter/--sort-by also name the joined
            # columns (they may name a join-file column), so their
            # validation is deferred until after the join too;
            # without it they keep naming the original columns,
            # even under --pivot/--unpivot.
            if in_path.suffix.lower() == ".xlsx":
                rows, header = _read_xlsx_table(
                    in_path, args.sheet, infer=not args.no_infer,
                    columns=None if reshaping else args.columns,
                    filters=None if args.join else args.filters,
                    sort_by=None if args.join else args.sort_by,
                    group_by=None if reshaping else args.group_by,
                    rename=None if reshaping else args.rename)
            else:
                rows, header = _read_csv_table(
                    in_path, args.delimiter, infer=not args.no_infer,
                    columns=None if reshaping else args.columns,
                    filters=None if args.join else args.filters,
                    sort_by=None if args.join else args.sort_by,
                    group_by=None if reshaping else args.group_by,
                    rename=None if reshaping else args.rename)
            if args.join is not None:
                # The join runs first, right after reading, so
                # every later flag names the joined table. The
                # join file is read like the input (same inference
                # setting) but independently: a CSV join file's
                # delimiter is auto-detected (--delimiter names
                # the input only) and an .xlsx join file reads
                # its active sheet (--sheet names the input only).
                join_path = Path(args.join)
                if not join_path.is_file():
                    raise ConversionError(
                        f"--join file not found: {args.join}")
                try:
                    if join_path.suffix.lower() == ".xlsx":
                        right_rows, right_header = _read_xlsx_table(
                            join_path, None,
                            infer=not args.no_infer)
                    else:
                        right_rows, right_header = _read_csv_table(
                            join_path, None,
                            infer=not args.no_infer)
                except ConversionError as exc:
                    raise ConversionError(
                        f"--join file: {exc}") from exc
                rows, header = join_rows(
                    rows, header, right_rows, right_header,
                    args.on, args.join_type,
                    empty="" if args.no_infer else None)
                # --filter/--sort-by name joined columns; validate
                # against the joined header so an unknown name
                # errors even when the join produced no rows.
                if args.filters is not None:
                    _validate_filters(args.filters, header)
                if args.sort_by is not None:
                    _validate_sort_by(args.sort_by, header)
            if args.fill_missing is not None:
                # Filling runs first, right after reading: the fill
                # value is inferred like a cell (or kept literal
                # with --no-infer) and then behaves as if the
                # source had contained it for --filter, --sort-by,
                # --group-by, --columns, --nested, and --stats.
                fill = (args.fill_missing if args.no_infer
                        else infer_value(args.fill_missing))
                rows = fill_missing(rows, fill)
            if args.filters is not None:
                # Filtering applies to the flat rows, before --columns
                # drops columns and before --nested nests them.
                rows = filter_rows(rows, args.filters)
            if args.sort_by is not None:
                # Sorting applies to the flat rows, after --filter and
                # before --columns/--rename/--nested — so a sort column
                # need not be output, and the names are the flat
                # headers. The name was already validated against
                # the header in the reader, so an unknown column
                # errors even when --filter emptied the result.
                if rows:
                    _validate_sort_by(args.sort_by, list(rows[0].keys()))
                rows = sort_rows(rows, args.sort_by)
            # --pivot/--unpivot reshape here, mid-pipeline:
            # --fill-missing/--filter/--sort-by above named the
            # original columns, everything below (--group-by,
            # --columns, --rename, --dedupe, the window, --nested,
            # --stats, --transpose) names the reshaped columns.
            # The spec is validated against the header, so an
            # unknown name errors even when no rows survive.
            reshaped_columns = header
            if args.pivot is not None:
                _validate_pivot(args.pivot, header)
                rows, reshaped_columns = pivot_rows(rows, *args.pivot)
            elif args.unpivot is not None:
                _validate_unpivot(args.unpivot, header)
                rows, reshaped_columns = unpivot_rows(
                    rows, header, args.unpivot)
            group_keys: list[str] | None = None
            if args.group_by is not None:
                # Grouping applies to the flat rows, after --filter
                # and --sort-by (and after --pivot/--unpivot, whose
                # reshaped columns it then names) and before
                # --columns/--rename/--nested — so without a reshape
                # the name is the flat header (like --filter and
                # --sort-by) and the group column need not be output.
                # The keys are captured now because --columns/--rename
                # may drop or rename the group column afterwards; the
                # --limit/--offset window counts flat rows before
                # grouping and runs below, after --dedupe, so it
                # counts deduped rows. The name was already validated
                # against the header in the reader, so an empty result
                # (e.g. --filter matched nothing) groups to {} even
                # when --columns drops the group column — validating
                # against --columns here used to falsely report that
                # column as unknown.
                # Validate against the (possibly reshaped) column
                # list, not the surviving rows: with --pivot/
                # --unpivot the name is a reshaped column and the
                # reader never saw it, and an unknown name must
                # error even when no rows survive. Without a
                # reshape reshaped_columns is the header, which the
                # reader already validated against.
                _validate_group_by(args.group_by, reshaped_columns)
                group_keys = [_group_key(row.get(args.group_by))
                              for row in rows]
            # --rolling then --aggregate, after the reshape and
            # the group-key capture: rolling windows partition by
            # group (never crossing a boundary), aggregate
            # collapses to one row per group (or one row total)
            # and may name a rolling column. Afterwards the output
            # is flat, so group_keys is cleared — --dedupe, the
            # window, --nested/--stats/--transpose below all see
            # the aggregated rows, and --limit counts them.
            # Specs validate against the column list, so an
            # unknown name errors (exit 2) even when no rows
            # survive.
            if args.rolling is not None:
                _validate_rolling(args.rolling, reshaped_columns)
                rows, added = rolling_rows(rows, args.rolling,
                                           group_keys)
                reshaped_columns = [*reshaped_columns, *added]
            if args.aggregate is not None:
                _validate_aggregate(args.aggregate,
                                    reshaped_columns,
                                    group_by=args.group_by)
                rows, reshaped_columns = aggregate_rows(
                    rows, args.aggregate, group_by=args.group_by)
                group_keys = None
            if args.columns is not None:
                # Selection applies to the flat rows, before --nested
                # turns dot-notation headers into objects. With
                # --pivot/--unpivot the names are reshaped columns
                # (validated here, since the reader was not given
                # them); without, the reader already validated
                # against the header and this is the same check.
                _validate_columns(args.columns, reshaped_columns)
                rows = select_columns(rows, args.columns)
            # The output columns in order, known even if no rows
            # survive (--transpose/--stats below rely on it).
            output_columns = (args.columns if args.columns is not None
                              else reshaped_columns)
            if args.rename is not None:
                # Renaming applies to the flat rows, after --filter and
                # --columns (which use the original names — or the
                # reshaped names with --pivot/--unpivot) and before
                # --nested (so a renamed key nests like any header).
                # Validating against output_columns (known even
                # with zero rows) means an unknown name errors on
                # an empty result too, like the reader-side check
                # it replaces for the reshaped case.
                validate_rename(args.rename, output_columns)
                rows = rename_rows(rows, args.rename)
                rename = dict(args.rename)
                output_columns = [rename.get(c, c)
                                  for c in output_columns]
            deduped = 0
            if args.dedupe:
                # Dedupe sees the output shape: after --fill-missing,
                # --filter, --sort-by, --columns, and --rename, so
                # rows differing only in a dropped column count as
                # duplicates; before the window, --nested, grouping,
                # and --stats, so all of those see deduped rows. The
                # group keys ride along: a row's group value is part
                # of its identity (see dedupe_rows).
                rows, group_keys, deduped = dedupe_rows(rows, group_keys)
                _report_dedupe(deduped)
            rows = apply_window(rows, args.offset, args.limit)
            if group_keys is not None:
                end = (None if args.limit is None
                       else args.offset + args.limit)
                group_keys = group_keys[args.offset:end]
            if args.transpose:
                # Flip last (--nested/--group-by/--stats are usage
                # errors with --transpose, so group_keys is None
                # here). output_columns is known even with no
                # surviving rows (selected/renamed header, or the
                # reshaped columns with --pivot/--unpivot), so the
                # column names still transpose to one
                # {"column": name} row each instead of vanishing
                # into [].
                write_json(transpose_rows(rows, output_columns),
                           out_path, args.indent)
            elif group_keys is not None:
                if args.nested:
                    rows = nest_rows(rows)
                grouped: dict = {}
                for key, row in zip(group_keys, rows):
                    grouped.setdefault(key, []).append(row)
                write_json(grouped, out_path, args.indent)
            elif args.stats:
                # Summarise the rows that would have been output
                # (after --filter/--sort-by/--columns/--rename and
                # the --limit/--offset window — and after
                # --pivot/--unpivot, whose reshaped table is what
                # gets summarised), under their output names. With
                # no rows left and no --columns there is nothing
                # to name, so the columns map is empty; with
                # --columns (or a reshape, whose columns are known
                # even with zero rows) the names are still
                # summarised, all counts zero.
                if rows:
                    columns = list(rows[0].keys())
                elif args.columns is not None or reshaping:
                    # output_columns already has --rename applied,
                    # or an empty result summarised the pre-rename
                    # names while a non-empty one used the new.
                    columns = output_columns
                else:
                    columns = []
                write_json(compute_stats(
                    rows, columns,
                    deduped=deduped if args.dedupe else None),
                    out_path, args.indent)
            else:
                if args.nested:
                    rows = nest_rows(rows)
                write_json(rows, out_path, args.indent)
    except (PivotConflictError, AggregationError, JoinError) as exc:
        # A duplicate (INDEX, COLUMN) pair / index-name collision,
        # an --aggregate/--rolling spec/data conflict, or a
        # --join key column missing from either file: the
        # requested reshape cannot represent the table, reported
        # as a usage error (exit 2) like other flag-shape problems.
        print(f"error: {exc}", file=sys.stderr)
        return 2
    except ConversionError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
