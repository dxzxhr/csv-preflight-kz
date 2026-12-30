"""Read-only preflight checks for CSV imports."""
import argparse
import csv
import json
import re
import sys
from pathlib import Path


def audit(stream, delimiter=";", key="id", amount="amount", digits=12):
    reader = csv.reader(stream, delimiter=delimiter, strict=True)
    names = [name.strip() for name in next(reader, [])]
    if not all(names) or len(set(names)) != len(names):
        raise ValueError("Blank or duplicate header")
    if key == amount or key not in names or amount not in names:
        raise ValueError("Specify two distinct existing columns")
    key_idx, amount_idx = names.index(key), names.index(amount)
    pattern = re.compile(rf"[0-9]{{{digits}}}")
    seen = {}
    count = 0
    issues = []
    for count, row in enumerate(reader, 1):
        line = reader.line_num
        if len(row) != len(names):
            issues.append({"line": line, "error": "column_count"})
            continue
        identifier = row[key_idx]
        if not pattern.fullmatch(identifier):
            issues.append({"line": line, "error": "invalid_id"})
        elif identifier in seen:
            issues.append({"line": line, "error": "duplicate_id",
                           "first_line": seen[identifier]})
        else:
            seen[identifier] = line
        if not re.fullmatch(r"[0-9]+(?:[.,][0-9]{1,2})?", row[amount_idx]):
            issues.append({"line": line, "error": "invalid_amount"})
    if not count:
        issues.append({"line": 1, "error": "no_records"})
    return {"records": count, "issues": issues}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    parser.add_argument("--key", default="id")
    parser.add_argument("--amount", default="amount")
    parser.add_argument("--digits", type=int, default=12)
    parser.add_argument("--delimiter", choices=[";", ",", "tab"], default=";")
    args = parser.parse_args()
    if not 1 <= args.digits <= 128:
        parser.error("digits must be between 1 and 128")
    delimiter = "\t" if args.delimiter == "tab" else args.delimiter
    try:
        with args.file.open(encoding="utf-8-sig", newline="") as stream:
            result = audit(stream, delimiter, args.key, args.amount, args.digits)
    except UnicodeError:
        print("Expected UTF-8 input", file=sys.stderr)
        return 2
    except (OSError, csv.Error, ValueError) as exc:
        print(getattr(exc, "strerror", None) or str(exc), file=sys.stderr)
        return 2
    print(json.dumps(result, indent=2))
    return int(bool(result["issues"]))


if __name__ == "__main__":
    sys.exit(main())
