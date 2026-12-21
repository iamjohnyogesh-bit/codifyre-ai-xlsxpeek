# xlsxpeek

**Codifyre AI** · read an Excel workbook from the command line, with no pandas.

`xlsxpeek` opens an `.xlsx` file with the Python standard library alone, lists
its sheets, and exports any sheet to CSV, TSV or JSON. It is for the everyday
case that otherwise drags in pandas and openpyxl: someone sent you a workbook
and you want the numbers out of it, now, on a machine where installing packages
is not an option.

Pure Python standard library. No dependencies, no Excel, no network, read-only.

## Quickstart

```bash
git clone https://github.com/iamjohnyogesh-bit/codifyre-ai-xlsxpeek.git
cd codifyre-ai-xlsxpeek

python3 examples/make_example.py
python3 -m xlsxpeek examples/sales.xlsx --list
```

Real output:

```
xlsxpeek 0.1.0
file: examples/sales.xlsx
sheets: 2
  Sales  4 rows x 5 cols
  Notes  2 rows x 1 cols
```

Export a sheet:

```bash
python3 -m xlsxpeek examples/sales.xlsx
```

```
claim_id,payer,billed,paid,denied
C-1001,Aetna,4800,3840,FALSE
C-1002,Medicare,1250.5,,TRUE
C-1003,Cigna,980,#N/A,FALSE
```

Or look before you export:

```bash
python3 -m xlsxpeek examples/sales.xlsx --format preview
```

```
sheet: Sales  (4 rows x 5 cols)
  claim_id  payer     billed  paid  denied
  --------  --------  ------  ----  ------
  C-1001    Aetna     4800    3840  FALSE
  C-1002    Medicare  1250.5        TRUE
  C-1003    Cigna     980     #N/A  FALSE
```

## What it handles

- **Sheets**: every worksheet in the workbook, in workbook order, with its
  dimensions and whether it is hidden. `--sheet` picks one by name, ignoring case.
- **Cell types**: shared strings (including rich text runs joined into one
  string), inline strings, numbers as written, booleans as `TRUE`/`FALSE`,
  Excel errors such as `#N/A` kept as text, and formula cells using their cached
  value.
- **Gaps**: an empty cell in the middle of a row is padded so columns stay
  aligned, and a completely empty row is kept as an empty row.
- **Anything else**: the file is not a zip, the workbook part is missing, a sheet
  points at a missing part, or the sheet name does not exist. Each of those is a
  clear error and exit code 2, never a half-written export.

Dates are Excel serial numbers, and `xlsxpeek` prints them as the number that is
in the file. It does not guess a date format, because the workbook's number
formats are the only thing that could tell you, and guessing is worse than
being explicit.

## Options

| Option | What it does |
| --- | --- |
| `--list` | list the sheets and stop |
| `--sheet NAME` | export this sheet (default: the first one) |
| `--format csv\|tsv\|json\|preview` | output format (default `csv`) |
| `--out FILE` | write to a file instead of stdout |
| `--limit N` | read at most N rows (default `0` = all) |
| `--no-header` | treat the first row as data, not as column names |
| `--quiet` | print nothing on success |

Exit codes: `0` the workbook was read, `2` it could not be read or an argument
was invalid.

## In a pipeline

```bash
python3 -m xlsxpeek report.xlsx --sheet "Q4" --format json --out q4.json
python3 -m xlsxpeek report.xlsx --limit 5 --format preview
```

JSON output is an array of objects keyed by the header row, so it drops straight
into `jq` or another script. `--no-header` gives plain arrays instead.

## What is checked

- **The package**: workbook and relationship parsing, shared strings, rich-text
  runs, inline strings, booleans, error cells, empty rows, cell-reference
  arithmetic beyond column Z, a missing sharedStrings part, a file that is not a
  zip, a workbook part that is missing, a sheet pointing at a missing part.
- **The output**: CSV quoting, TSV, JSON with and without a header, ragged rows,
  the terminal preview with and without a row limit.
- **The CLI**: every format, `--out`, `--limit`, `--no-header`, `--quiet`, an
  unknown sheet, a missing file, a negative limit and an unwritable target.

## Install

```bash
python3 -m pip install -e .
xlsxpeek examples/sales.xlsx --list
```

Python 3.9 or newer.

## Tests

```bash
python3 -m unittest discover -s tests -t .
```

42 tests cover the workbook reader, the four output formats and every CLI exit
code. The test fixtures are real `.xlsx` packages built with `zipfile`, so the
reader is exercised against the format, not against a mock.

## License

MIT, Copyright (c) 2026 Yogesh Ramasubbu. See [LICENSE](LICENSE).

Built by [Codifyre AI](https://github.com/iamjohnyogesh-bit).
