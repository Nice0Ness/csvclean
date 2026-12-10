# csvclean

Tidy a messy CSV and hand back a clean, typed Excel workbook.

```
python3 csvclean.py input.csv -o outdir        # -> outdir/input.xlsx + input.json
python3 csvclean.py input.csv -o out --sep ';'  # force delimiter
python3 csvclean.py input.csv -o out --sheet Orders
```

Requires: Python 3.8+ and `openpyxl` (`pip install openpyxl`).

## What it fixes

| Problem in the file | What you get |
|---|---|
| Mixed encodings (UTF-8 BOM, cp1252, latin-1), null bytes | decoded text, no replacement junk |
| Unknown delimiter (`,` `;` `|` tab) | autodetected by column-count consistency |
| `"1,234.50"`, `"$1,234"`, `"(2,500)"` | real numbers: `1234.5`, `1234`, `-2500` |
| `"12%"`, `"-4.5%"` | `0.12`, `-0.045` with a percent cell format |
| Date columns (`2026-01-15`, `15/01/2026`, `Jan 15, 2026`) | real dates with `yyyy-mm-dd` format |
| Leading/trailing spaces, non-breaking and zero-width chars | stripped |
| Fully empty rows, header row repeated mid-file | dropped, counted in the report |
| Duplicate column names | `Name`, `Name_1`, ... |
| Quoted multi-line fields | reassembled into one cell |

## Output

- `.xlsx`: bold header with filter and frozen top row, grid borders, column widths fitted, `0.00%` / `yyyy-mm-dd` formats where detected.
- `.json` cleaning report: delimiter used, rows in/out, dropped rows by reason, per-column detected type.

## Design notes

- Column typing is decided per column over its non-empty values, not per cell, so one odd cell does not turn a text column into garbage.
- A "number" must match a strict pattern; 10-digit ID codes fail it and stay text.
- Delimiter autodetection scores each candidate by the most consistent column count.
- Zero third-party deps beyond `openpyxl`.

## Tests

```
python3 tests/test_csvclean.py    # 10/10 green
```

Covers: thousands separators and currency, negative parentheses, percents, date typing, semicolon/pipe/tab detection, cp1252 + CRLF, quoted multi-line fields, empty and duplicate header rows, duplicate column names, custom sheet name, missing input error.

License: MIT.
