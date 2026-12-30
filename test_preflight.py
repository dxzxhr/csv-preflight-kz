import json
import unittest
from io import StringIO

from preflight import audit


class AuditTests(unittest.TestCase):
    def check_rows(self, rows):
        return audit(StringIO("id;amount\n" + rows), digits=3)["issues"]

    def test_decimals(self):
        self.assertEqual(self.check_rows("001;1,25\n002;0\n003;2.1"), [])

    def test_first_occurrence(self):
        issues = self.check_rows("001;1\n001;2\n001;3")
        self.assertEqual([i["first_line"] for i in issues], [2, 2])

    def test_bad_keys(self):
        for key in ("", "1E2", " 01", "01", "1234"):
            self.assertEqual(self.check_rows(key + ";5")[0]["error"], "invalid_id")

    def test_bad_amounts(self):
        for value in ("-1", "0,001", "NaN", "1 000", "=A1", ""):
            self.assertEqual(self.check_rows("001;" + value)[0]["error"], "invalid_amount")

    def test_privacy(self):
        self.assertNotIn("private", json.dumps(self.check_rows("private;private")))

    def test_shape(self):
        self.assertEqual(self.check_rows("001;1;2")[0]["error"], "column_count")

    def test_no_records(self):
        self.assertEqual(self.check_rows("")[0]["error"], "no_records")

    def test_headers(self):
        for header in ("", "id;id;amount", "id;price", "id;;amount"):
            with self.assertRaises(ValueError):
                audit(StringIO(header))

    def test_custom_columns(self):
        data = StringIO('price,code\n"2,30",01')
        self.assertFalse(audit(data, ",", "code", "price", 2)["issues"])
