# dmtool — SAP data migration reconciliation (source → target)

Compares SE16N extracts from the source and the target system, object by migration object.
The comparison rules live in Excel (`mapping.xlsx`); the result is an Excel report in the layout of
`FI03.xlsb` (`SRC_` / `DST_` / `_Comparison`, `CONFIDENCE_PERCENT`, `NOT_MIGRATED`).

## Folder structure

```
objects/<OBJ>/mapping.xlsx   rules of the object (sheets Tables, Fields, ValueMaps, Help)
objects/<OBJ>/source/        extracts from the source system (P09)
objects/<OBJ>/target/        extracts from the target system (S/4)
objects/<OBJ>/reports/       reconciliation reports
ddic/source, ddic/target     (optional) DD03M exports used to recognise column headings,
                             DD03L exports used to set the record keys
DMD/                         (optional) FMD workbooks; `init --fmd <part of file name>` searches here
examples/                    sample mapping workbooks
```

`init --fmd` also accepts the full path of an FMD workbook, so the `DMD/` folder is not mandatory.

## Setup (once per machine)

Python 3.11 or newer is required (tested on 3.12 and 3.15). The tool runs on the installed Python,
it only needs four libraries:

Double-click `setup.bat`, or run:

```
py -m pip install -r requirements.txt
```

`py` is the Python launcher for Windows; it starts the newest installed Python. If you use `python` instead,
make sure it is the same interpreter the libraries were installed into.

All commands below are run from the project folder.

## Creating a new object

```
py -m dmtool list R2R_09
py -m dmtool init R2R_09 --fmd R2R_09_FIXED
```

`init` reads the *Field Mapping* sheet of the FMD and creates `mapping.xlsx`: table pairs, fields and rules
(Direct move → DIRECT, Mapping → MAP, Constant → CONST, N/A → not compared). Then:

1. Sheet **Fields**: check `KEY` (record key), `COMPARE`, and the rows marked `REVIEW`.
2. Sheet **Tables**: add filters if needed (`BUKRS in ['0010','0134']`) and mode `AGG` for balances.
3. Sheet **ValueMaps**: value conversions for `MAP` rules.
4. Put the extracts into `source/` and `target/`. By default the file name must contain the table name
   (`*ANLA*.xlsx`); any other pattern can be set in `SRC_FILE` / `TGT_FILE`.

**Record keys.** `init` knows the primary keys of the common finance tables. For any other table, export
`DD03L` from SE16N (selection: `TABNAME` = your tables, `KEYFLAG` = X; columns `TABNAME`, `FIELDNAME`, `KEYFLAG`,
`POSITION`) and save the file anywhere under `ddic/`. `init` then sets `KEY = Y` automatically (the client field
is left out). Review the key afterwards: validity dates or renumbered fields may have to be taken out of it.

If there is no FMD, the field list can be taken from an extract that carries technical names:

```
py -m dmtool init R2R_02 --from-extract "path\file.xlsx#Sheet" --table COST --header-row 1+1
```

Things about the project files the tool handles by itself:

- two header rows (labels + technical names, in either order) — the right row is detected automatically;
  set it manually in `SRC_HEADER_ROW` / `TGT_HEADER_ROW` (`2` or `1+1`);
- several sheets in one file: `*.xlsx#CSKS`; with a wildcard (`*.xlsx#COST_*`) the sheets are stacked;
- time-dependent master data: `LATEST_BY = DATBI` on sheet Tables — only the latest validity period per key
  is compared (otherwise re-cut validity periods look like "not migrated").

## Running

Double-click `run.bat`, or:

```
py -m dmtool run MDG_01
```

## The report

- **Summary** — per table pair: rows in source/target, migrated, not migrated, extra in target, fully matching.
- **FieldStats** — Match / No Match per field.
- **<table>** — record by record, as in `FI03.xlsb`. Above 200,000 records only rows with differences are
  written (`REPORT_ROWS` on sheet Object: AUTO / ALL / DIFF).
- **<table>_Extra** — target records without a source record.
- **Columns** — how the extract headings were matched to technical field names. Yellow rows
  (POSITION / FUZZY) must be checked by eye.

## Column headings of the extracts

The most reliable option is to switch SE16N to technical field names as column headings. Otherwise a column is
looked up by: `SRC_HEADER` / `TGT_HEADER` from the mapping → a DD03M export in `ddic/` → position (when the whole
table was exported in dictionary order) → similarity of the heading.

## Mapping reference

Sheet **Tables** — one row per table pair:

| Column | Meaning |
|---|---|
| `SRC_TABLE`, `TGT_TABLE` | technical table names |
| `SRC_FILE`, `TGT_FILE` | file pattern inside `source/` / `target/`, optional `#Sheet` |
| `SRC_FILTER`, `TGT_FILTER` | pandas query on technical names, values are text; unmapped columns keep their heading: `` `Load Status` == 'Loaded' `` |
| `MODE` | `REC` record by record, `AGG` group by key and sum the `NUM` fields |
| `ACTIVE` | `N` switches the pair off |
| `SRC_HEADER_ROW`, `TGT_HEADER_ROW` | blank = automatic, `N`, or `N+K` (names in row N, skip K rows) |
| `LATEST_BY` | compare only the row with the highest value of this field per key |

Sheet **Fields** — one row per field:

| Column | Meaning |
|---|---|
| `KEY` | `Y` = part of the record key |
| `COMPARE` | `Y` = compared, `N` = ignored |
| `RULE` | `DIRECT` (1:1), `MAP` (`RULE_PARAM` = map name in ValueMaps, unmapped values pass through), `CONST` (`RULE_PARAM` = expected value), `EXPR` (`RULE_PARAM` = pandas expression on the source frame `s`, e.g. `s.BUKRS + '-' + s.ANLN1`), `IGNORE` |
| `TYPE` | blank = text, `NUM` = numeric with `TOLERANCE` (default 0.005) |
| `OPTIONS` | `MATCH_CASE`, `STRIP_ZEROS`, `BLANK_OK`, comma separated |

## Comparison rules

- Text: case-insensitive, extra whitespace ignored; leading zeros are significant (`STRIP_ZEROS` ignores them).
- `TYPE = NUM`: numeric comparison within `TOLERANCE`; formats like `1.234,56-` are understood, blank counts as 0.
- Dates are normalised to `YYYY-MM-DD`; `00.00.0000` counts as blank.
- Keys are compared after the rules are applied, so key conversion (old number → new number) works.
- Each table pair is compared on its own key; a lookup of a value from another table is not supported.
