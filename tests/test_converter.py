"""Run with python -m unittest discover -s tests."""

from datetime import datetime, time
from io import BytesIO
import json
import unittest

from openpyxl import Workbook

from converter import convert_upload


def upload(data, name):
    stream = BytesIO(data)
    stream.name = name
    return stream


def workbook(*rows):
    book = Workbook()
    for row in rows:
        book.active.append(row)
    stream = upload(b"", "report.xlsx")
    book.save(stream)
    return stream


def reject_constant(value):
    raise ValueError(f"Invalid JSON constant {value}")


class ConversionTests(unittest.TestCase):
    def read(self, stream):
        _, document = convert_upload(stream)
        return json.loads(document, parse_constant=reject_constant)

    def test_blank_and_nonfinite_cells_are_null(self):
        data = b"user,score\nA,\nB,10\nC,inf\nD,-inf\n"
        rows = self.read(upload(data, "report.csv"))
        self.assertEqual([row["score"] for row in rows], [None, 10, None, None])

    def test_uppercase_csv_with_bom_and_unicode(self):
        data = "\ufeffid,name\n1,علی\n".encode("utf-8")
        self.assertEqual(self.read(upload(data, "DATA.CSV")), [{"id": 1, "name": "علی"}])

    def test_excel_dates_times_and_blank_cells(self):
        stream = workbook(["id", "date", "time"], [1, datetime(2025, 6, 13, 14), time(9, 15)], [2])
        self.assertEqual(self.read(stream), [
            {"id": 1, "date": "2025-06-13T14:00:00", "time": "09:15:00"},
            {"id": 2, "date": None, "time": None},
        ])

    def test_numeric_header_is_text_for_details_and_json(self):
        table, document = convert_upload(workbook([2025], [12]))
        self.assertEqual(", ".join(table.columns), "2025")
        self.assertEqual(json.loads(document), [{"2025": 12}])

    def test_ambiguous_excel_headers_cannot_overwrite_a_key(self):
        with self.assertRaisesRegex(ValueError, "unique"):
            convert_upload(workbook([1, "1"], [10, 20]))

    def test_invalid_csv_raises_before_export(self):
        with self.assertRaises(UnicodeDecodeError):
            convert_upload(upload(b"na\xffme", "broken.csv"))

    def test_broken_excel_raises_before_export(self):
        with self.assertRaises(ValueError):
            convert_upload(upload(b"invalid workbook", "report.xlsx"))

    def test_header_only_csv(self):
        self.assertEqual(self.read(upload(b"col1,col2\n", "empty.csv")), [])

    def test_csv_text_mode_keeps_leading_zeros_and_literal_na(self):
        data = b"PolicyId,Market,Amount\n00123,NA,10\n123,PK,\n"
        stream = upload(data, "policies.csv")
        table, document = convert_upload(stream, preserve_text=True)
        self.assertEqual(json.loads(document), [
            {"PolicyId": "00123", "Market": "NA", "Amount": "10"},
            {"PolicyId": "123", "Market": "PK", "Amount": None},
        ])
        self.assertEqual(table["PolicyId"].tolist(), ["00123", "123"])
        # A second read of the same upload should respect the new setting.
        self.assertEqual(self.read(stream)[0]["Amount"], 10)

    def test_excel_text_mode_preserves_text_without_stringifying_numbers(self):
        stream = workbook(["PolicyId", "Market", "Amount"], ["00123", "NA", 10], ["123", "PK"])
        _, document = convert_upload(stream, preserve_text=True)
        self.assertEqual(json.loads(document), [
            {"PolicyId": "00123", "Market": "NA", "Amount": 10},
            {"PolicyId": "123", "Market": "PK", "Amount": None},
        ])
