# csv-to-json-converter

A small command-line tool that converts CSV to JSON and JSON back to
CSV, with sensible type inference. It also reads Excel `.xlsx` files
(needs the optional `openpyxl` package).

## What's new in 1.17.0

- `--join FILE --on COLUMN` joins a second table onto the input
  by a shared key column, with `--join-type inner` (default),
  `left`, `right`, or `full`. The input may be CSV or `.xlsx`;
  `FILE` may be CSV (delimiter auto-detected independently) or
  `.xlsx` (active sheet). Duplicate keys produce every pairing
  (cartesian, like SQL), keys match as rendered text (`36`
  matches `"36"`, an empty key matches an empty key), and a
  right column whose name the input already has gains a
  `_right` suffix. The join runs right after reading, so every
  other flag names and shapes the joined table. A key column
  missing from either file is a usage error (exit 2). See
  "Join two tables" below.
- `--delimiter` quote/newline fix: `--delimiter '"'` (or a line
  terminator) used to exit 0 — `--to-csv` wrote unparseable CSV
  (the delimiter was also the quoting/row-terminating
  character) and CSV input silently merged every column into
  one. Both are usage errors (exit 2) now.

## What's new in 1.16.0

- `--aggregate COL:FUNC` (repeatable; `sum`/`avg`/`min`/`max`/
  `count`) collapses the table to one `COL_FUNC` column per spec —
  a single row, or with `--group-by COLUMN` one flat row per group
  (which also makes `--group-by` valid with `--to-csv` and lifts
  its `--stats`/`--transpose` bans). `--rolling COL:WINDOW:FUNC`
  (repeatable) appends a `COL_rolling_WINDOW_FUNC` trailing-window
  column, per group when `--group-by` is on. Both work for CSV,
  `.xlsx`, and `--to-csv`, run after `--pivot`/`--unpivot`, and
  validate columns/functions as usage errors (exit 2); a
  non-numeric cell under a numeric function is an error, never
  silently skipped. See "Aggregate and rolling windows" below.
- `--sort-by` empty-string fix: an empty string cell (`""`, e.g.
  from JSON input) sorted as a string — after booleans and
  numbers — instead of with `null`, first, as documented.

## What's new in 1.15.0

- `--pivot INDEX,COLUMN,VALUE` spreads a long table wide (each
  distinct INDEX value becomes a row, each distinct COLUMN value a
  column, missing combinations pad with `null`; a duplicate
  (INDEX, COLUMN) pair is an error, exit 2 — never a silent
  overwrite or aggregation) and `--unpivot ID[,ID...]` melts a
  wide table long (ID columns kept, every other column becomes
  `variable`/`value` rows, null cells included). Both work for
  CSV, `.xlsx`, and `--to-csv`, and reshape mid-pipeline:
  `--fill-missing`/`--filter`/`--sort-by` name the original
  columns, while `--columns`/`--rename`/`--group-by`/`--dedupe`/
  `--limit`/`--offset`/`--nested`/`--stats`/`--transpose` name
  the reshaped ones. See "Pivot and unpivot" below.
- Deep-nesting crash fix: a JSON value nested tens of thousands
  of levels deep crashed `--to-csv` with an uncaught
  `RecursionError` traceback, and `--nested` on a header with
  thousands of dotted segments crashed the same way writing the
  output. Both are clean errors now.

## What's new in 1.14.0

- `--transpose` flips the final table (rows become columns, columns
  become rows) for CSV, `.xlsx`, and `--to-csv`. It runs last, after
  `--fill-missing`/`--filter`/`--sort-by`/`--columns`/`--rename`/
  `--dedupe` and the `--limit`/`--offset` window, so those flags
  shape the original orientation; each original column becomes one
  output row (`{"column": name, "row_1": ..., "row_2": ...}`, or one
  CSV line under a `column,row_1,row_2,...` header). It cannot be
  combined with `--nested`, `--group-by`, or `--stats`. See
  "Transpose rows and columns" below.
- `--to-csv` huge-integer fix: a JSON integer with more digits than
  Python's int↔str conversion cap (4300 by default) crashed with an
  uncaught `ValueError` traceback. It is now a clean error, like the
  `1e999` overflow rejection.

## What's new in 1.13.0

- `--dedupe` drops exact duplicate rows, keeping the first
  occurrence. It works for CSV, `.xlsx`, and `--to-csv`; runs after
  `--fill-missing`/`--filter`/`--sort-by`/`--columns`/`--rename`
  and before `--limit`/`--offset`/`--nested`/`--group-by`/`--stats`;
  and reports the removed count on stderr (plus a `"deduped"` field
  in `--stats` output), never on stdout. See "Drop duplicate rows"
  below.
- `--stats` mean overflow fix: a column like `[1e308, 1e308]` used
  to emit bare `Infinity` (invalid JSON) as its mean, and a
  400-digit integer column crashed with an uncaught
  `OverflowError`. The mean is now computed overflow-safely
  (exactly, when the plain sum would overflow).

## What's new in 1.12.0

- `--rename` is now repeatable: `--rename name=full_name
  --rename age=years` accumulates into one mapping (the same as
  `--rename name=full_name,age=years`, and the two forms mix). A
  second `--rename` used to silently replace the first. Renaming
  one column twice — within one flag or across repeats — is a
  usage error.
- Empty-result validation fix: an unknown `--rename` column now
  errors even when `--filter` matches nothing or the file is
  header-only (CSV and `.xlsx`), instead of being silently ignored
  and producing `[]` with exit 0.

## Install

Requires Python 3.10 or newer. No third-party packages for the CSV ↔
JSON core — standard library only. For `.xlsx` input:

```bash
pip install -r requirements.txt   # openpyxl, optional
```

## Usage

### CSV → JSON

```bash
python csv_to_json.py data.csv
python csv_to_json.py data.csv --out data.json
python csv_to_json.py data.csv --out data.json --indent 4
python csv_to_json.py data.tsv --out data.json
python csv_to_json.py data.csv --rename name=full_name,age=years
python csv_to_json.py data.csv --rename name=full_name --rename age=years
```

### Excel `.xlsx` input

```bash
python csv_to_json.py data.xlsx
python csv_to_json.py data.xlsx --sheet "Sales Q4" --out data.json
python csv_to_json.py data.xlsx --nested --limit 10
```

The active sheet is read by default (`--sheet NAME` picks another).
The first row is the header; cells keep their native types — numbers
stay numbers, booleans stay booleans — and dates/times become
ISO-8601 strings (`2026-12-06T00:00:00`), since JSON has no date type.
Blank rows are skipped, short rows are padded with `null`, and long
rows are an error, exactly like CSV input. `--nested`, `--limit`,
`--offset`, and `--no-infer` all work with `.xlsx`. Reading workbooks
needs `openpyxl` (`pip install -r requirements.txt`); `--delimiter`
does not apply to `.xlsx` input, and `--to-csv` needs a JSON file.

Limit how many rows convert, or skip the first rows — useful for paging
through a large file or spot-checking the top of it:

```bash
python csv_to_json.py data.csv --limit 10            # first 10 data rows
python csv_to_json.py data.csv --offset 100           # skip the first 100
python csv_to_json.py data.csv --offset 100 --limit 10  # rows 101–110
```

`--limit` / `--offset` count data rows only (the header is never counted)
and work in both directions, including `--to-csv`. `--limit 0` outputs an
empty array / header-only CSV. Negative or non-integer values are rejected.

Output only the columns you need, in the order you name them:

```bash
python csv_to_json.py data.csv --columns city,name   # [{"city": ...}, ...]
python csv_to_json.py data.json --to-csv --columns c,a
```

`--columns A,B` works for CSV, `.xlsx`, and `--to-csv` alike. Names must
match the header (or the JSON keys for `--to-csv`); an unknown name is an
error that lists the available columns. With `--nested`, names refer to
the flat header before nesting. Column names containing a comma cannot
be selected this way.

Filter rows before converting — keep only the rows you need:

```bash
python csv_to_json.py data.csv --filter city=Paris
python csv_to_json.py data.csv --filter city=Paris --filter active=true
python csv_to_json.py data.json --to-csv --filter status=shipped
```

`--filter COL=VALUE` is repeatable; a row must match **all** filters.
Matching is exact and case-sensitive, compared as text: `age=36`
matches the inferred number `36` and the string `"36"` alike,
`active=true` matches a boolean, and `note=` matches an empty/null
cell. It works for CSV, `.xlsx`, and `--to-csv`, runs before
`--columns` (so you can filter on a column you do not output) and
before `--limit` / `--offset` (so the window counts matching rows
only), and with `--nested` names refer to the flat header before
nesting. An unknown column name is an error listing the available
columns, like `--columns`. A filter value containing `=` is fine —
only the first `=` splits the name from the value.

Sort rows by a column before output:

```bash
python csv_to_json.py data.csv --sort-by age
python csv_to_json.py data.csv --sort-by score --limit 3   # top 3 by score
python csv_to_json.py data.json --to-csv --sort-by name
```

`--sort-by COLUMN` sorts ascending and stable — rows that tie keep
their input order. Numbers sort numerically (9 before 10, not "10"
before "9"); strings sort as text (case-sensitive); null/empty sorts
first, then booleans (false before true), then numbers, then strings,
then nested values. It works for CSV, `.xlsx`, and `--to-csv`, runs
after `--filter` and before `--columns`/`--rename`/`--limit`/`--offset`
(so you can sort by a column you do not output, and the window takes
the top rows of the sorted order), and with `--nested` the name refers
to the flat header before nesting. An unknown column name is an error
listing the available columns, like `--columns`.

Group rows by a column's value:

```bash
python csv_to_json.py data.csv --group-by city
python csv_to_json.py data.csv --group-by city --columns name
```

Instead of an array, the output is a JSON object mapping each
distinct value to the array of rows with that value, keys in
first-seen order. Empty/missing values group under `""`; numbers use
their plain spelling (`36`, not `"36.0"`), booleans become
`"true"`/`"false"`. It works for CSV and `.xlsx`, runs after
`--filter`/`--sort-by` and before `--columns`/`--rename`/`--nested`
(so the name is the original column, the group column need not be
output, and grouped rows are nested like any other when `--nested`
is on), and the `--limit`/`--offset` window counts flat rows before
grouping (after `--dedupe`, when it is on). An unknown column name is an error listing the available
columns, like `--columns`. `--group-by` is CSV → JSON only; with
`--to-csv` it is a usage error.

Drop duplicate rows:

```bash
python csv_to_json.py data.csv --dedupe
python csv_to_json.py data.xlsx --dedupe --columns name,city
python csv_to_json.py data.json --to-csv --dedupe
# note: --dedupe removed 2 duplicate row(s)   (on stderr)
```

`--dedupe` removes exact duplicate rows, keeping the first
occurrence and the order of the rest. It works for CSV, `.xlsx`,
and `--to-csv` alike. "Exact" is type-sensitive: `1`, `1.0`,
`true`, and `"1"` are four different cell values, and `null`
differs from `""`. The pipeline order is `--fill-missing`, then
`--filter`, then `--sort-by`, then `--columns`/`--rename`, then
`--dedupe`, then the `--limit`/`--offset` window, then
`--nested`/`--group-by` assembly (and `--stats` summarises the
deduped window) — so dedupe sees the rows as they will be output
(two rows differing only in a column dropped by `--columns` count
as duplicates) and the window counts deduped rows, not raw ones.
With `--group-by`, a row's group value is part of its identity:
identical output rows in different groups are both kept, while a
duplicate inside one group is dropped. The removed count is
reported on stderr (`note: --dedupe removed N duplicate row(s)`,
even when N is 0), never on stdout, so the JSON/CSV output stays
machine-readable; with `--stats` the summary also gains a
`"deduped": N` field.

Transpose rows and columns:

```bash
python csv_to_json.py data.csv --transpose
python csv_to_json.py data.xlsx --transpose --columns name,age
python csv_to_json.py data.json --to-csv --transpose
```

`--transpose` flips the final table: each original column becomes
one output row, and each original row becomes a numbered field.
For CSV/`.xlsx` → JSON, `name,age` with rows `Ada,36` and
`Grace,28` becomes:

```json
[
  {"column": "name", "row_1": "Ada", "row_2": "Grace"},
  {"column": "age", "row_1": 36, "row_2": 28}
]
```

For `--to-csv` the same table becomes CSV with a
`column,row_1,row_2` header and one line per original column
(`name,Ada,Grace` / `age,36,28`). The original column names are
values in the `column` field, never output keys, so a column
literally named `column` or `row_1` cannot collide. Values keep
their types (inferred, `--no-infer`, or native `.xlsx`/JSON types).

Transpose runs **last** — after `--fill-missing`, `--filter`,
`--sort-by`, `--columns`, `--rename`, `--dedupe`, and the
`--limit`/`--offset` window (and after `--pivot`/`--unpivot`,
whose reshaped table it flips) — so every other flag names and
shapes the table being flipped, and only the surviving table is flipped
(e.g. `--sort-by age --limit 3 --transpose` flips the three
youngest rows). Ragged rows pad with `null` (empty in CSV output):
a short CSV row, or a JSON row missing a key (the `--to-csv`
columns are the union of the JSON keys in first-appearance order,
or `--columns` when given). With no surviving data rows —
header-only input, a `--filter` matching nothing, `--limit 0` —
the output still has one row per original column holding just its
name (`{"column": "age"}`, or a `column`-only CSV): the header is
data once transposed, so it is not dropped. `--transpose` cannot
be combined with `--nested`, `--group-by`, or `--stats` (those
outputs are not flat tables); that is a usage error.

Pivot and unpivot (reshape long ↔ wide):

```bash
python csv_to_json.py wide.csv --unpivot city
python csv_to_json.py wide.csv --unpivot city,country --limit 10
python csv_to_json.py long.csv --pivot city,month,rain
python csv_to_json.py long.json --to-csv --pivot city,month,rain
```

`--unpivot ID[,ID...]` melts a wide table into long form: the ID
columns are kept as-is (in the order named) and every other column
becomes rows of `{"variable": <column name>, "value": <cell>}` after
the ID fields — one output row per input row per melted column,
input rows in order, melted columns in header order. So
`city,jan,feb` with `Paris,3,5` and `--unpivot city` becomes
`{"city": "Paris", "variable": "jan", "value": 3}` and
`{"city": "Paris", "variable": "feb", "value": 5}`. Null/empty
cells melt too (a row with a `null` value), so nothing is silently
dropped. At least one column must be left to melt, and an ID column
literally named `variable` or `value` is an error (it would collide
with the generated fields).

`--pivot INDEX,COLUMN,VALUE` is the inverse: each distinct INDEX
value becomes one output row (first-seen order, INDEX field first),
each distinct COLUMN value becomes an output column (first-seen
order), and the cell at their crossing holds that row's VALUE.
COLUMN values are named by their rendered text, like `--group-by`
keys (numbers by plain spelling, booleans as `true`/`false`,
null/empty as `""`), and INDEX/COLUMN matching is by that rendered
text too — `36` and `"36"` are the same row/column, with the output
INDEX value keeping the first-seen original type. A missing
(INDEX, COLUMN) combination pads with `null` (empty in CSV output);
columns other than the three named are ignored. Two rows with the
same (INDEX, COLUMN) pair cannot both fit one cell, so that is an
error (exit 2), never a silent overwrite or aggregation — as is a
COLUMN value that renders to the INDEX column's own name. INDEX,
COLUMN, and VALUE must be three different columns.

Both work for CSV, `.xlsx`, and `--to-csv`, values keep their types
(inferred, `--no-infer`, or native `.xlsx`/JSON types), and they
reshape the table **mid-pipeline**: `--fill-missing`, `--filter`,
and `--sort-by` run first and name the original columns (so
`--sort-by` on the pivot COLUMN orders the new columns, and on
INDEX orders the new rows), while `--columns`, `--rename`,
`--group-by`, `--dedupe`, `--limit`/`--offset`, `--nested`,
`--stats`, and `--transpose` run afterwards and name the reshaped
columns (so `--limit` counts melted/pivoted rows, `--rename` can
rename `variable`/`value`, `--group-by variable` groups a melt,
and `--stats` summarises the reshaped table). The usual conflicts
among those later flags still apply (`--stats` with
`--nested`/`--group-by`/`--transpose`, `--transpose` with
`--nested`/`--group-by`); `--pivot` and `--unpivot` cannot be
combined with each other. An unknown name in either spec is an
error listing the available columns, even when no rows survive;
with no surviving rows the output is `[]` (or a header-only CSV
naming the reshaped columns — the ID columns plus
`variable`/`value`, or just INDEX for `--pivot`, whose other
columns come from the data).

Aggregate and rolling windows:

```bash
python csv_to_json.py sales.csv --aggregate amount:sum --aggregate amount:avg
python csv_to_json.py sales.csv --group-by city --aggregate amount:sum
python csv_to_json.py sales.csv --rolling amount:7:avg
python csv_to_json.py sales.json --to-csv --group-by city --aggregate amount:sum
```

`--aggregate COL:FUNC` is repeatable; `FUNC` is `sum`, `avg`,
`min`, `max`, or `count`, and each spec produces one output column
named `COL_FUNC`. Without `--group-by` the output is a single row —
even for empty input, where `sum`/`count` are `0` and
`avg`/`min`/`max` are `null`. With `--group-by COLUMN` the output
is one **flat** row per group instead of the usual grouped object:
the group column first (first-seen original value; groups match as
rendered text, like `--group-by` keys, so `36` and `"36"` are one
group), then the aggregates, groups in first-seen order; empty
input then yields no rows. That flat shape also makes `--group-by`
valid with `--to-csv` when `--aggregate` is present, and lifts the
`--stats`/`--transpose` bans on `--group-by` (they then see the
aggregated rows). `count` counts non-empty cells of any type; the
other functions skip empty cells and need numbers — numeric strings
count as numbers (so `--no-infer` and JSON string values aggregate),
but a non-numeric or boolean cell is an error (exit 2), never
silently skipped. An unknown column, an unknown function, a
malformed spec, a repeated output column, or an aggregate column
colliding with the group column is likewise exit 2. Sums and
averages are overflow-safe like `--stats` mean (no bare
`Infinity`).

`--rolling COL:WINDOW:FUNC` is repeatable; `WINDOW` is a positive
integer and `FUNC` as above. It appends a column
`COL_rolling_WINDOW_FUNC` holding, for each row, `FUNC` over the
trailing `WINDOW` rows ending at that row (fewer at the start —
partial windows, never null padding). Empty cells are skipped
(`count` counts the non-empty ones in the window; `sum` over an
all-empty window is `0`, `avg`/`min`/`max` `null`), and
non-numeric cells error as with `--aggregate`. With `--group-by`
(and no `--aggregate`) windows never cross a group boundary and
the output is the usual grouped object; with `--aggregate` too,
rolling runs per group first and the aggregate may then name the
rolling column. A generated name that already exists is an error
(exit 2), as are an unknown column/function and a non-positive
window. Later `--rolling` specs may name an earlier rolling
column.

Both work for CSV, `.xlsx`, and `--to-csv`, and sit in the pipeline
just after `--pivot`/`--unpivot`: `--fill-missing`/`--filter`/
`--sort-by` name the original columns (so `--sort-by` sets the
rolling window order), `--pivot`/`--unpivot` reshape first (so
aggregates can name `variable`/`value` or a pivoted column),
`--group-by` names the pre-aggregate columns, and `--columns`/
`--rename`/`--dedupe`/`--limit`/`--offset`/`--nested`/`--stats`/
`--transpose` name the aggregated/rolled columns. In particular
`--limit`/`--offset` count aggregated rows, while rolling is
computed over every surviving row before the window selects from
it.

Join two tables on a key column:

```bash
python csv_to_json.py people.csv --join scores.csv --on id
python csv_to_json.py people.csv --join scores.csv --on id --join-type left
python csv_to_json.py people.xlsx --join scores.csv --on id --filter score=8
```

`--join FILE --on COLUMN` joins a second table onto the input by
a key column present under the same name in both files. The input
may be CSV or `.xlsx`; `FILE` may be CSV or `.xlsx` (its active
sheet — `--sheet` names the input only, and a CSV join file's
delimiter is auto-detected independently, since `--delimiter`
names the input only). Type inference (or `--no-infer`) applies
to both files alike.

`--join-type` decides what happens to unmatched rows: `inner`
(the default) keeps only matching pairs; `left` keeps every
input row, with unmatched join fields `null` (`""` with
`--no-infer`); `right` keeps every join-file row, appended after
the pairs in file order with the input fields empty; `full`
keeps unmatched rows from both sides. Rows otherwise keep input
order, and duplicate keys on either side produce **every**
pairing (cartesian, like SQL), each row's matches in join-file
order.

Keys match as rendered text, like `--group-by` keys: `36`
matches `"36"`, `true` matches `"true"`, and an empty key matches
an empty key. The output key keeps the input row's value (the
join row's, for an unmatched right/full row). Output columns are
the input columns in order, then the join file's columns except
the key; a join column whose name the input already has gains a
`_right` suffix, repeated until unique (`name` → `name_right`,
or `name_right_right` when both are taken).

The join runs **right after reading**, before everything else, so
`--fill-missing` (which also fills unmatched fields), `--filter`,
`--sort-by`, `--pivot`/`--unpivot`, `--rolling`/`--aggregate`,
`--group-by`, `--columns`, `--rename`, `--dedupe`,
`--limit`/`--offset`, `--nested`, `--stats`, and `--transpose`
all name and shape the joined table — you can filter or sort on
a join-file column, and `--limit` counts joined rows. A key
column missing from either file, `--join` without `--on` (or
vice versa), `--join-type` without `--join`, a repeated
`--join`/`--on`/`--join-type`, a JSON join file, and `--join`
with `--to-csv` are usage errors (exit 2); an unreadable or
malformed join file is a clean error (exit 1). One join per run.

Summarise a file instead of converting it:

```bash
python csv_to_json.py data.csv --stats
python csv_to_json.py data.csv --stats --filter city=Paris --limit 100
```

Instead of the rows, the output is a summary object:

```json
{
  "rows": 4,
  "columns": {
    "name": {"type": "string", "count": 4, "null": 0, "distinct": 4},
    "age": {"type": "number", "count": 4, "null": 0, "distinct": 4,
            "min": 28, "max": 41, "mean": 34.5},
    "active": {"type": "boolean", "count": 4, "null": 0, "distinct": 2}
  }
}
```

`type` is the single JSON type of the column's non-null values
(`"string"`, `"number"`, `"boolean"`, `"mixed"` when they differ, or
`"null"` when every value is null); `count` is the non-null count,
`null` the null count, and `distinct` the number of distinct
non-null values. Numeric columns also get `min`, `max`, and `mean`
(a float, even for all-int columns — except an exact mean beyond
float range, which stays an integer; v1.13.0 fix: `[1e308, 1e308]`
used to report `Infinity`, and a 400-digit integer column crashed). It works for CSV and `.xlsx`,
applies after `--filter`/`--sort-by`/`--columns`/`--rename`/
`--dedupe`/`--limit`/`--offset` — so it summarises the filtered,
selected, renamed, deduped window, under the output column names
(with `--dedupe` it gains a `"deduped"` count) — and takes
`--indent`
and `--out` like normal output. It is not valid with `--to-csv`,
`--nested`, `--group-by`, or `--transpose`.

Fill empty cells with a default value:

```bash
python csv_to_json.py data.csv --fill-missing N/A
python csv_to_json.py data.csv --fill-missing 0 --stats
python csv_to_json.py data.xlsx --fill-missing unknown
```

`--fill-missing VALUE` replaces every empty cell (`null`, or `""` with
`--no-infer`; whitespace-only cells count as empty) in CSV and
`.xlsx` input. The fill value is treated like a cell: with inference
on it is inferred the same way (`0` → the number `0`, `true` → `true`,
`N/A` → the string `"N/A"`), and with `--no-infer` it stays the
literal string. An empty or whitespace-only `VALUE` is a usage error.
Filling runs right after reading, before `--filter`, `--sort-by`,
`--group-by`, `--columns`, `--rename`, `--dedupe`, `--nested`, and
`--stats` — so
`--filter note=N/A` matches filled cells, `--group-by` groups them
under `N/A` rather than `""`, and `--stats` counts the fill instead
of a null. Blank rows are still skipped before filling, so an
all-empty row is not resurrected, and present-but-falsy values (`0`,
`false`) are untouched. `--fill-missing` is CSV → JSON only; with
`--to-csv` it is a usage error.

Rename columns in the output:

```bash
python csv_to_json.py data.csv --rename name=full_name,age=years
python csv_to_json.py data.csv --rename name=full_name --rename age=years
python csv_to_json.py data.json --to-csv --rename a=alpha --rename b=beta
```

`--rename OLD=NEW,...` takes comma-separated pairs and the flag itself
is repeatable — every occurrence accumulates into one mapping, so the
two CSV examples above are identical, and the forms mix
(`--rename name=full_name,age=years --rename active=is_active`).
Renaming one column twice, within one flag or across repeats, is a
usage error. It applies after `--filter`/`--columns` (so those still
use the original names) and before `--nested` (a renamed key nests
like any other header); in `--to-csv` mode the new names become the
CSV header. Renaming to a name that already exists in the output, or
two columns to the same name, is an error, as is renaming a column
that is not in the output — including on an empty result (a
`--filter` that matches nothing, or a header-only file), where an
unknown rename used to be silently ignored.

### Nested JSON output (`--nested`)

Dot-notation headers become nested objects — handy for config-like CSVs:

```bash
python csv_to_json.py users.csv --nested
```

Input CSV:

```csv
user.name,user.age,address.city,address.zip
Ada,36,Paris,75001
```

Output JSON:

```json
[
  {
    "user": {
      "name": "Ada",
      "age": 36
    },
    "address": {
      "city": "Paris",
      "zip": 75001
    }
  }
]
```

Nesting works at any depth (`a.b.c`), mixes with flat headers, and
combines with `--limit` / `--offset` / `--no-infer`. Headers that would
collide — both `a` and `a.b`, or `a.b` and `a.b.c` where `a.b` holds a
value — are rejected with a clear error, as are empty segments (`a..b`,
`.a`, `a.`). `--nested` is CSV → JSON only; with `--to-csv` it is a
usage error.

The delimiter is **auto-detected** (comma, semicolon, or tab) from the
file's first lines, so `.csv`, `;`-separated, and `.tsv` files all work
with no extra flag. Pass `--delimiter` to override the guess explicitly:

```bash
python csv_to_json.py data.tsv --delimiter $'\t' --out data.json
python csv_to_json.py weird.csv --delimiter ';'   # force semicolon
```

A file with no delimiter at all (single column) converts as-is.

Input CSV:

```csv
name,age,active,score,note
Ada,36,true,9.5,"loves, commas"
Grace,,false,8,""
```

Output JSON:

```json
[
  {
    "name": "Ada",
    "age": 36,
    "active": true,
    "score": 9.5,
    "note": "loves, commas"
  },
  {
    "name": "Grace",
    "age": null,
    "active": false,
    "score": 8,
    "note": null
  }
]
```

### JSON → CSV

```bash
python csv_to_json.py data.json --to-csv
python csv_to_json.py data.json --to-csv --out data.csv
python csv_to_json.py data.json --to-csv --delimiter ';'
```

The JSON input must be a top-level array of objects. Column order follows
first appearance of each key. Values are written as:

| JSON value | CSV cell |
|---|---|
| `null` | (empty) |
| `true` / `false` | `true` / `false` |
| numbers | as-is (`42`, `3.14`) |
| nested object/array | compact JSON string |
| string | as-is |

### Round-trip

```bash
python csv_to_json.py data.csv --out data.json
python csv_to_json.py data.json --to-csv --out back.csv
diff data.csv back.csv   # identical for plain values
```

### Options

| Flag | Description |
|---|---|
| `input` | Input file (required). CSV by default, JSON with `--to-csv`. |
| `--out PATH` | Write to a file instead of stdout. |
| `--to-csv` | Reverse mode: JSON array-of-objects → CSV. |
| `--indent N` | JSON indent spaces (default `2`). |
| `--delimiter C` | CSV field delimiter, exactly one character. CSV → JSON: auto-detected (`,`, `;`, tab) when omitted. JSON → CSV: default `,`. |
| `--no-infer` | CSV → JSON: keep every cell a string (empty cells stay `""`). |
| `--limit N` | Convert at most N data rows (default: no limit). Must be 0 or greater. |
| `--offset N` | Skip the first N data rows (default: `0`). Combines with `--limit`. Must be 0 or greater. |
| `--nested` | CSV → JSON: turn dot-notation headers into nested objects. Not valid with `--to-csv`. |
| `--columns A,B` | Output only these columns, in this order (names must match the header, or the JSON keys for `--to-csv`; with `--nested`, names refer to the flat header). |
| `--filter COL=VALUE` | Keep only rows where column `COL` equals `VALUE` (exact, case-sensitive); repeatable, rows must match all filters. Works for CSV, `.xlsx`, and `--to-csv`; runs before `--columns` and `--limit`/`--offset`. |
| `--rename OLD=NEW,...` | Rename columns in the output (`--rename name=full_name,age=years`); repeatable, every occurrence accumulates. Applies after `--filter`/`--columns` (which use the original names) and before `--nested`; in `--to-csv` mode the new names become the CSV header. Renaming one column twice, renaming to an existing name, or two columns to the same name is an error. |
| `--sort-by COLUMN` | Sort rows by this column before output (ascending, stable; numbers sort numerically, strings as text; null sorts first). Runs after `--filter` and before `--columns`/`--rename`/`--limit`/`--offset`. |
| `--group-by COLUMN` | Group the output rows by this column: emit a JSON object mapping each distinct value to its rows (keys in first-seen order; empty/missing values group under `""`). Runs after `--filter`/`--sort-by` and before `--columns`/`--rename`/`--nested`; the `--limit`/`--offset` window counts flat rows before grouping. CSV → JSON only, except as the `--aggregate` grouping key (flat rows per group). |
| `--dedupe` | Drop exact duplicate rows, keeping the first occurrence (type-sensitive: `1`, `1.0`, `true`, `"1"` differ). Works for CSV, `.xlsx`, and `--to-csv`; runs after `--fill-missing`/`--filter`/`--sort-by`/`--columns`/`--rename` and before `--limit`/`--offset`/`--nested`/`--group-by`/`--stats`. Removed count goes to stderr (and a `"deduped"` field with `--stats`). |
| `--fill-missing VALUE` | CSV → JSON: replace every empty cell with `VALUE`, inferred like a cell (`0` → number, `N/A` → string; literal with `--no-infer`). Runs before `--filter`/`--sort-by`/`--group-by`/`--columns`/`--rename`/`--nested`/`--stats`. Not valid with `--to-csv`. |
| `--stats` | CSV → JSON: emit a row/column summary instead of the rows (row count; per column: type, non-null/null counts, distinct count, and min/max/mean for numeric columns). Applies after `--filter`/`--sort-by`/`--columns`/`--rename`/`--limit`/`--offset`, under the output column names. Not valid with `--to-csv`, `--nested`, `--group-by`, or `--transpose`. |
| `--transpose` | Flip the final table: each original column becomes one output row `{"column": name, "row_1": ..., "row_2": ...}` (CSV/`.xlsx` → JSON) or one CSV line under a `column,row_1,row_2,...` header (`--to-csv`). Runs last, after `--fill-missing`/`--filter`/`--sort-by`/`--columns`/`--rename`/`--dedupe` and `--limit`/`--offset`; ragged rows pad with `null`/empty; with no surviving rows the output still lists one row per original column. Not valid with `--nested`, `--group-by`, or `--stats`. |
| `--pivot INDEX,COLUMN,VALUE` | Spread a long table wide: distinct INDEX values become rows, distinct COLUMN values become columns (named by rendered text, like `--group-by` keys), crossing cells hold VALUE, missing combinations pad with `null`. A duplicate (INDEX, COLUMN) pair — or a COLUMN value colliding with the INDEX name — is an error (exit 2), never an overwrite/aggregation; other columns are ignored. Works for CSV, `.xlsx`, and `--to-csv`; reshapes mid-pipeline (`--fill-missing`/`--filter`/`--sort-by` name the original columns, `--columns`/`--rename`/`--group-by`/`--dedupe`/`--limit`/`--offset`/`--nested`/`--stats`/`--transpose` name the pivoted ones). Not valid with `--unpivot`. |
| `--unpivot ID[,ID...]` | Melt a wide table long: keep the ID columns, turn every other column into `{"variable": name, "value": cell}` rows (null cells included). At least one column must be left to melt; an ID column named `variable`/`value` is an error. Works for CSV, `.xlsx`, and `--to-csv`; reshapes mid-pipeline like `--pivot`. Not valid with `--pivot`. |
| `--aggregate COL:FUNC` | Collapse the table to aggregates (`FUNC` = `sum`/`avg`/`min`/`max`/`count`), repeatable, one `COL_FUNC` column per spec. Single output row, or with `--group-by` one flat row per group (group column first, first-seen order; also valid with `--to-csv`, and lifts the `--stats`/`--transpose` bans on `--group-by`). `count` counts non-empty cells of any type; numeric functions skip empty cells, accept numeric strings, and error (exit 2) on non-numeric/boolean cells, unknown columns/functions, and repeated output columns. Works for CSV, `.xlsx`, and `--to-csv`; runs after `--fill-missing`/`--filter`/`--sort-by`/`--pivot`/`--unpivot`/`--rolling`; `--columns`/`--rename`/`--dedupe`/`--limit`/`--offset`/`--nested`/`--stats`/`--transpose` name the aggregated columns. |
| `--rolling COL:WINDOW:FUNC` | Append a `COL_rolling_WINDOW_FUNC` column: `FUNC` (`sum`/`avg`/`min`/`max`/`count`) over the trailing `WINDOW` rows ending at each row (partial windows at the start). Repeatable; later specs may name an earlier rolling column. With `--group-by` windows never cross a group boundary. Empty cells are skipped; non-numeric cells, unknown columns/functions, non-positive windows, and generated-name collisions are exit 2. Works for CSV, `.xlsx`, and `--to-csv`; runs after `--fill-missing`/`--filter`/`--sort-by`/`--pivot`/`--unpivot`, before `--aggregate` and `--columns`/`--rename`/`--dedupe`/`--limit`/`--offset`/`--nested`/`--stats`/`--transpose`. |
| `--join FILE` | Join a second table (CSV with auto-detected delimiter, or `.xlsx` active sheet) onto the input by the `--on` key column; runs right after reading, so all other flags name the joined table; output columns are the input's, then the join file's except the key, with a `_right` suffix on name collisions. CSV → JSON only; one join per run. |
| `--on COLUMN` | The `--join` key column, present under this name in both files (missing from either: exit 2). Keys match as rendered text (`36` = `"36"`, empty = empty); duplicate keys are cartesian. |
| `--join-type TYPE` | `inner` (default, only pairs), `left` (keep every input row), `right` (keep every join-file row, appended after the pairs), or `full` (keep unmatched from both); unmatched fields are `null` (`""` with `--no-infer`). |
| `--sheet NAME` | `.xlsx` input: read this sheet instead of the active sheet. |
| `--version` | Print version and exit. |

### Type inference (CSV → JSON, on by default)

| CSV cell | JSON value |
|---|---|
| empty (or only whitespace) | `null` |
| `true` / `false` (any case) | boolean |
| `42` | `42` (int) |
| `3.14`, `1e3` | float |
| `nan`, `inf`, `1_000` | string, unchanged (not strict numbers) |
| anything else | string, unchanged |

Use `--no-infer` when your data must stay strings — e.g. ZIP codes like
`007` or IDs like `00123` that inference would turn into numbers.

## Honest limits

- **CSV → JSON is lossy about types.** A CSV cell is just text; `007` becomes
  `7` with inference on, and `1e3` becomes `1000.0`. Use `--no-infer` if the
  original text matters.
- **JSON → CSV needs an array of objects.** A bare object, a nested structure,
  or a mixed array is rejected with an error — flatten your data first.
- **Nested values become JSON strings in CSV.** An object or array inside a
  JSON value is written as a compact JSON string in one cell, not expanded
  into columns. A round-trip through CSV will not restore the original
  nested type unless you parse that cell yourself.
- **`.xlsx` reads the active sheet (or `--sheet`), values only.** Dates
  become ISO-8601 strings; formulas read their last calculated value
  (`data_only=True`), and charts/images are ignored. Needs `openpyxl`.
- **Ragged rows are rejected on extra fields, padded on missing ones.** A row
  with more fields than the header is an error; a row with fewer fields gets
  `null` for the missing columns. A header with duplicate column names is
  rejected — duplicate names would silently drop data. (`.xlsx` only: a
  value — or a styled-but-empty cell — in a far column used to make every
  row look too long and reject a good sheet; trailing empty cells are now
  ignored, and a genuinely long row is blamed on its own line.)
- **Blank data rows are skipped.** A completely empty line, a line holding
  only the delimiter (`,,`), or a whitespace-only line produces no row in
  the output. A row is blank only when *every* field is empty, so a row
  like `0,0` or `"",x` is kept.
- **`--limit 0` with `--to-csv` no longer emits a stray blank line.**
  With `--columns` it now writes the header only; without `--columns`
  (no columns can be inferred from zero rows) it writes nothing.
- **Whole file in memory.** The entire input is loaded at once, so very large
  files (gigabytes) will use a lot of RAM. There is no streaming mode.
- **No schema validation.** The tool converts structure, it does not check
  that values match any expected type or range.
- **`--to-csv` rejects numbers that overflow float64.** A literal like
  `1e999` is valid JSON text but has no float64 value; it used to be
  written out as bare `inf`. (CSV → JSON keeps such cells as strings
  for the same reason; `nan`/`inf` literals were already rejected.)
  An integer with more digits than Python's int↔str conversion cap
  (4300 by default) is likewise rejected with a clean error — it
  used to crash with an uncaught traceback (v1.14.0 fix), and it
  could not be written back out as CSV text either.
- **`--transpose` invents its output names.** Original column names
  become values under a `column` field and original rows become
  `row_1`, `row_2`, … fields/columns; there is no way to name them
  yourself (rename the original columns with `--rename` first if
  the `column` values need different names). Transposing twice
  does not restore the original table.
- **`--aggregate`/`--rolling` have five functions and fixed
  names.** Only `sum`/`avg`/`min`/`max`/`count` — no median,
  distinct-count, or first/last — and the output columns are
  always `COL_FUNC` / `COL_rolling_WINDOW_FUNC` (rename them with
  `--rename` afterwards). Rolling windows are row-count windows
  in the current row order, not time-based; sort first if order
  matters. A column name containing `:` works (specs split from
  the right), but one ending in `:sum`-like text is ambiguous in
  the same way.
- **`--pivot` never aggregates.** A duplicate (INDEX, COLUMN) pair
  is an error (exit 2), even for byte-identical rows — filter the
  input down to one row per pair or pick a finer INDEX. INDEX and
  COLUMN values match as rendered text, so `36` and `"36"` merge
  into one row/column (like `--group-by` keys), and columns other
  than the three named are dropped. `--unpivot` likewise cannot
  keep an ID column named `variable` or `value`.
- **Extreme nesting is rejected, not crashed on.** A JSON value
  nested tens of thousands of levels deep, or a `--nested` header
  with thousands of dotted segments, exceeds Python's recursion
  limit in the JSON decoder/encoder; both used to crash with an
  uncaught `RecursionError` traceback and are clean errors now
  (v1.15.0 fix). Ordinary nesting (hundreds of levels) is fine.
- **`--join` is one same-name key, text-matched.** The key column
  must carry the same name in both files (rename one side first
  if it does not), keys match as rendered text (so `36` joins
  `"36"` and an empty key joins an empty key, unlike SQL
  `NULL`), duplicate keys multiply rows cartesian-style, and
  only one join runs per invocation. The quote character and
  line terminators cannot be `--delimiter` values (v1.17.0 fix:
  they used to produce unparseable `--to-csv` output and
  silently merge CSV input columns).
- **UTF-8 only.** Input is read as UTF-8 (a BOM is tolerated). Other
  encodings (e.g. Latin-1, UTF-16) are not supported.
- **Quoting follows Python's `csv` module** (RFC 4180 style). Exotic quoting
  or unquoted embedded newlines outside quoted fields may fail.

## License

MIT — see [LICENSE](LICENSE).
