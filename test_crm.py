import json
import tempfile
import unittest
from pathlib import Path

import openpyxl

import crm
from desktop import inspect_file, validate

ID = "000000000010"
NAMES = ["case_id", "iin_bin", "amount"]


def batch(*rows):
    return crm.check(enumerate(rows, 2), NAMES, *NAMES)


class Checks(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dest = Path(tmp.name) / "out.csv"

    def test_first_pass(self):
        self.assertTrue(crm.valid_kz(ID))

    def test_second_pass(self):
        self.assertTrue(crm.valid_kz("000000000150"))
        self.assertFalse(crm.valid_kz("000000000151"))

    def test_bad_identity(self):
        for v in ("0"*12, "000000000011", "10", "1E+11", "１２３４５６７８９０１２"):
            self.assertFalse(crm.valid_kz(v))

    def test_grouping(self):
        self.assertEqual(crm.money("1\u202f234 567.5"), "1234567,50")

    def test_reject_ambiguous_amounts(self):
        for v in ("1,000", "-1", "1 00", "NaN", "1e3", "1.200,00"):
            with self.assertRaises(ValueError):
                crm.money(v)

    def test_duplicate(self):
        r = batch(["A", ID, "2"], ["A", ID, "2,00"])
        self.assertEqual(r.issues, [crm.Issue(n, "duplicate", 2) for n in (2, 3)])

    def test_conflicting_id(self):
        r = batch(["A", ID, "2"], ["A", "000000000020", "2"])
        self.assertEqual([i.code for i in r.issues], ["conflict"] * 2)

    def test_conflicting_amount_blocks_export(self):
        r = batch(["A", ID, "2"], ["A", ID, "3"])
        with self.assertRaises(ValueError):
            r.export(self.dest)
        self.assertFalse(self.dest.exists())

    def test_multiple_records(self):
        r = batch(["A", ID, "2"], ["B", ID, "3"])
        r.export(self.dest)
        self.assertEqual(self.dest.read_text(encoding="utf-8-sig").splitlines(),
                         ["record_id;iin_bin;amount", f"A;{ID};2,00", f"B;{ID};3,00"])

    def test_forbid_overwrite(self):
        self.dest.write_bytes(b"keep")
        with self.assertRaises(FileExistsError):
            batch(["A", ID, "0"]).export(self.dest)
        self.assertEqual(self.dest.read_bytes(), b"keep")

    def test_report_has_no_values(self):
        batch(["private-key", ID, "wrong"]).report(self.dest)
        report = self.dest.read_text()
        self.assertNotIn(ID, report)
        self.assertNotIn("private", report)
        self.assertEqual(json.loads(report)["issues"][0]["line"], 2)

    def test_bad_key(self):
        for key in ("A B", "=1+1", "+1", "@A", ""):
            self.assertIn("key", [i.code for i in batch([key, ID, "5"]).issues])

    def test_no_data(self):
        self.assertEqual(batch().issues[0].code, "empty")

    def test_cp1251(self):
        self.dest.write_bytes(f"key;id;price\nД-1;{ID};2,1".encode("cp1251"))
        names = ["key", "id", "price"]
        r = validate(self.dest, {"encoding": "cp1251"}, names, names)
        self.assertEqual(r.data, [("Д-1", ID, "2,10")])

    def test_excel_sheet_selection(self):
        path = self.dest.with_suffix(".xlsx")
        wb = openpyxl.Workbook()
        wb.active.title = "Cover"
        ws = wb.create_sheet("Cases")
        ws.append(NAMES)
        ws.append(["A", ID, 12.5])
        ws.append(["B", ID, "=1+1"])
        wb.save(path)
        wb.close()
        self.assertEqual(inspect_file(path, {"sheet": ""}), (["Cover", "Cases"], []))
        self.assertEqual(validate(path, {"sheet": "Cases"}, NAMES, NAMES).issues,
                         [crm.Issue(3, "cell")])

    def test_same_key_and_identity(self):
        r = crm.check([(2, [ID, "5"])], ["id", "amount"], "id", "id", "amount")
        self.assertEqual(r.data, [(ID, "5,00")])
