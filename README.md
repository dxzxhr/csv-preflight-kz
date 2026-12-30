# CSV Preflight KZ

Check a CSV or Excel file locally before importing it into a CRM.
The desktop app validates Kazakhstan IIN/BIN check digits, distinguishes duplicate
records from conflicting ones and exports a clean batch or a value-free error report.

**[Инструкция на русском](GUIDE_RU.md)** · [Windows builds](https://github.com/dxzxhr/csv-preflight-kz/releases) · MIT

## Try it in two minutes

On Windows, download the ZIP from Releases and extract it. Run CSV-Preflight-KZ.exe.
For Linux, macOS or Windows with Python 3.10+ and Tk installed, run from source:

    python -m pip install -r requirements.txt
    python desktop.py

1. Switch to English with **RU / EN**. Open **demo.csv**. Check the three mappings.
2. Click **Validate**. Expect three records and zero issues. Two records share an ID
   but have different case numbers. Export CSV to a new file.
3. Open **demo-errors.csv**. Expect six issues across five records. Both sides of
   each duplicate or conflict are flagged. Export is blocked. Save the JSON report
   to locate the source rows without including cell values.

## Desktop rules

| Field | Rule |
| --- | --- |
| Record key | Unique, case-sensitive. Starts with a letter, digit or underscore. Also allows dot, slash and hyphen afterward. |
| IIN / BIN | 12 ASCII digits, two-pass modulo-11 check, rejects all zeros. Format screening only. No registry or ownership checks. |
| Amount | Nonnegative. Dot or comma decimal separator, up to two fractional digits. Space-separated thousands allowed in groups of three. No rounding. |

Select the same field for key and ID only if your import allows one record per ID.
Column suggestions use exact header aliases. Always verify mapping before validating.
Empty rows are ignored. Quoted multiline CSV records use their final physical line.
The app checks only the selected sheet. Mapped formulas, dates, booleans and Excel
error cells block export. Use trusted XLSX files and store identifiers as text.
Excel display formatting cannot restore missing leading zeroes.

CSV input supports UTF-8 and Windows-1251 with semicolon, comma or tab delimiters.
Output is UTF-8 with BOM, semicolon-delimited, with record_id (if separate),
iin_bin and amount. Example:

    record_id;iin_bin;amount
    A-001;000000000010;12345,50

The export contains personal data when real identifiers are used. Protect it.
Only mapped fields are exported. Check your CRM schema before importing.
Validation runs in a worker thread. Results are a snapshot, so revalidate after
changing the source. Memory usage grows with batch size. No network calls or
automatic uploads. Existing files are never overwritten.

## Original CSV CLI

    python preflight.py clean.csv
    python preflight.py errors.csv
    python preflight.py export.csv --delimiter , --key customer_id --amount balance --digits 8

This independent standard-library CLI checks unique fixed-width numeric keys
and plain nonnegative amounts. It does not run the desktop checksum rules.
Exit status 0 means clean, 1 means issues, 2 means invalid input or arguments.

## Development

Run **python -B -m unittest -v** with the desktop dependencies installed.
For a Windows build, install PyInstaller and run:

    python -m PyInstaller --onefile --windowed --name CSV-Preflight-KZ desktop.py

Include synthetic fixtures and regression tests in contributions. Report the
app version, OS, steps and expected result. Never post customer files, screenshots
with personal data or real identifiers in public issues.
