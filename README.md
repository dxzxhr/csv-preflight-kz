# CSV Preflight KZ

Check a spreadsheet export before importing it into a CRM. The CLI reads local files
and prints JSON with error codes and line numbers, without copying cell values into
the report. Requires Python 3.10+ and only the standard library.

## Try it

    python preflight.py clean.csv
    python preflight.py errors.csv
    python preflight.py export.csv --delimiter , --key customer_id --amount balance --digits 8

The second example flags a duplicate on line 3 (first seen on line 2),
a grouped amount on line 3 and a scientific-notation identifier on line 4.
Fix the original spreadsheet and export again. Never guess lost leading zeroes.

## Input contract

- UTF-8 with optional BOM. Default separator is semicolon. Comma and tab are supported.
- Headers must be unique and nonempty after trimming. Names are case-sensitive.
- id is exactly 12 ASCII digits by default. Leading zeroes matter.
  This is a format check only. It does not verify identity or checksum.
- amount is nonnegative with an optional decimal comma or point and one or two
  fractional digits. No grouping separators, currency signs or spaces.
- Extra named columns are ignored. Wrong-width rows are reported and skipped.
  Line numbers refer to the last physical line of each CSV record.

Exit codes: 0 clean, 1 data issues, 2 input, schema or argument error.
Memory grows with unique keys and reported issues. Use a unique record key
when one customer may legitimately appear more than once.

## Contributing

Run `python -B -m unittest -v` from the repository root.
Include a regression test with synthetic data for each new rule.
Never attach customer files or real identifiers to issues.

MIT licensed.
