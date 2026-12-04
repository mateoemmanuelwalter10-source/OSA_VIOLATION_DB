import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

import database


class DatabaseTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp_dir.name)
        self.database_path = self.folder / "student_violations.csv"

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def test_create_database_writes_headers_and_empty_record_set(self) -> None:
        database.create_database(self.database_path)

        with self.database_path.open(encoding="utf-8-sig", newline="") as source:
            self.assertEqual(next(csv.reader(source)), list(database.FIELDS))
        self.assertEqual(database.load_records(self.database_path), [])

    def test_append_record_to_new_database_preserves_csv_headers(self) -> None:
        database.create_database(self.database_path)
        database.append_record(
            self.database_path,
            {
                "student_id": "1001",
                "student_name": "Ada",
                "violation_description": "Sample entry",
                "date": "2026-01-02",
                "notes": "",
            },
        )

        self.assertEqual(len(database.load_records(self.database_path)), 1)

    def test_import_csv_reorders_fields_and_defaults_optional_notes(self) -> None:
        source = self.folder / "import.csv"
        source.write_text(
            "date,student_name,student_id,violation_description\n"
            "2026-01-02,Ada,1001,Sample entry\n",
            encoding="utf-8",
        )

        imported = database.import_database(source, self.database_path)

        self.assertEqual(imported, 1)
        self.assertEqual(
            database.load_records(self.database_path),
            [
                {
                    "student_id": "1001",
                    "student_name": "Ada",
                    "violation_description": "Sample entry",
                    "date": "2026-01-02",
                    "notes": "",
                }
            ],
        )

    def test_import_xlsx_reads_first_sheet_and_writes_csv(self) -> None:
        source = self.folder / "import.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(list(database.FIELDS))
        sheet.append(["1002", "Grace", "Sample entry", "2026-02-03", ""])
        workbook.create_sheet("Ignored").append(["not imported"])
        workbook.save(source)

        imported = database.import_database(source, self.database_path)

        self.assertEqual(imported, 1)
        self.assertEqual(database.load_records(self.database_path)[0]["student_name"], "Grace")

    def test_invalid_import_does_not_create_destination(self) -> None:
        source = self.folder / "bad.csv"
        source.write_text("student_id,student_name\n1001,Ada\n", encoding="utf-8")

        with self.assertRaisesRegex(database.ImportValidationError, "missing required columns"):
            database.import_database(source, self.database_path)

        self.assertFalse(self.database_path.exists())

    def test_import_rejects_rows_missing_required_values(self) -> None:
        source = self.folder / "incomplete.csv"
        source.write_text(
            "student_id,student_name,violation_description,date\n1001,Ada,,2026-01-02\n",
            encoding="utf-8",
        )

        with self.assertRaisesRegex(database.ImportValidationError, "Row 2"):
            database.import_database(source, self.database_path)

        self.assertFalse(self.database_path.exists())

    def test_import_reports_unreadable_excel_workbook(self) -> None:
        source = self.folder / "unreadable.xlsx"
        source.write_bytes(b"not an Excel workbook")

        with self.assertRaisesRegex(database.ImportValidationError, "Could not read the Excel workbook"):
            database.import_database(source, self.database_path)

        self.assertFalse(self.database_path.exists())

    def test_create_database_does_not_overwrite_existing_file(self) -> None:
        self.database_path.write_text("keep this content", encoding="utf-8")

        with self.assertRaises(FileExistsError):
            database.create_database(self.database_path)

        self.assertEqual(self.database_path.read_text(encoding="utf-8"), "keep this content")


if __name__ == "__main__":
    unittest.main()
