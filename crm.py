"""Offline import engine. No writes until explicit export."""
import csv
import json
import re
from collections import defaultdict
from dataclasses import asdict, dataclass
from decimal import Decimal
from pathlib import Path


def valid_kz(value):
    if not re.fullmatch(r"[0-9]{12}", value) or value == "0" * 12:
        return False
    for weights in (range(1, 12), (3, 4, 5, 6, 7, 8, 9, 10, 11, 1, 2)):
        digit = sum(int(c) * w for c, w in zip(value, weights)) % 11
        if digit != 10:
            return digit == int(value[-1])
    return False


def money(value):
    value = value.strip().replace("\xa0", " ").replace("\u202f", " ")
    if not re.fullmatch(r"(?:[0-9]+|[0-9]{1,3}(?: [0-9]{3})+)(?:[.,][0-9]{1,2})?", value):
        raise ValueError
    return format(Decimal(value.replace(" ", "").replace(",", ".")), ".2f").replace(".", ",")


def cell_text(cell):
    if cell.data_type in ("f", "e", "b", "d"):
        return None
    if cell.value is None:
        return ""
    if isinstance(cell.value, float):
        return format(Decimal(str(cell.value)), "f")
    return str(cell.value)


def rows(path, sheet="", sep=";", encoding="utf-8-sig"):
    path = Path(path)
    if path.suffix.lower() == ".xlsx":
        import openpyxl
        book = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            ws = book[sheet or book.sheetnames[0]]
            ws.reset_dimensions()
            for n, row in enumerate(ws.rows, 1):
                yield n, [cell_text(c) for c in row]
        finally:
            book.close()
    elif path.suffix.lower() == ".csv":
        with path.open(encoding=encoding, newline="") as src:
            reader = csv.reader(src, delimiter=sep, strict=True)
            for row in reader:
                yield reader.line_num, row
    else:
        raise ValueError("Unsupported file")


def header(source):
    names = [(x or "").strip() for x in next(source, (0, []))[1]]
    if not names or not all(names) or len(names) != len(set(names)):
        raise ValueError("Invalid headers")
    return names


@dataclass(frozen=True)
class Issue:
    line: int
    code: str
    first: int = 0


@dataclass
class Result:
    total: int
    issues: list
    data: list
    separate: bool

    def report(self, dest):
        with open(dest, "x", encoding="utf-8") as out:
            json.dump({"records": self.total, "issues": [asdict(i) for i in self.issues]},
                      out, indent=2)

    def export(self, dest):
        if self.issues or not self.data or len(self.data) != self.total:
            raise ValueError("Batch blocked")
        with open(dest, "x", encoding="utf-8-sig", newline="") as out:
            writer = csv.writer(out, delimiter=";")
            writer.writerow(["record_id", "iin_bin", "amount"] if self.separate
                            else ["iin_bin", "amount"])
            writer.writerows(self.data)


def check(source, columns, key, identity, amount, excel=False):
    if amount in (identity, key):
        raise ValueError("Amount must be a separate column")
    ki, ii, ai = (columns.index(c) for c in (key, identity, amount))
    groups = defaultdict(list)
    issues, data = [], []
    total = 0
    for line, row in source:
        if not row or all(v == "" for v in row):
            continue
        total += 1
        if excel and len(row) < len(columns):
            row = row + [""] * (len(columns) - len(row))
        if len(row) != len(columns):
            issues.append(Issue(line, "width"))
            continue
        k, ident, raw = row[ki], row[ii], row[ai]
        if None in (k, ident, raw):
            issues.append(Issue(line, "cell"))
            continue
        if not re.fullmatch(r"[\w][\w./-]*", k):
            issues.append(Issue(line, "key"))
        if not valid_kz(ident):
            issues.append(Issue(line, "identity"))
        try:
            value = money(raw)
        except ValueError:
            issues.append(Issue(line, "amount"))
            value = ""
        if k:
            groups[k].append((line, ident, value))
        data.append((k, ident, value) if ki != ii else (ident, value))
    for group in groups.values():
        if len(group) > 1:
            code = "conflict" if len({item[1:] for item in group}) > 1 else "duplicate"
            issues.extend(Issue(item[0], code, group[0][0]) for item in group)
    if not total:
        issues.append(Issue(1, "empty"))
    issues.sort(key=lambda i: i.line)
    return Result(total, issues, [] if issues else data, ki != ii)
