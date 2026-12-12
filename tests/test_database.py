import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

import database
import policy_catalog


class DatabaseTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp_dir.name)
        self.database_path = self.folder / "student_violations.csv"

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def initialize_store(self) -> None:
        database.create_database(self.database_path)
        database.initialize_store(self.folder)

    def add_student(self, student_id: str = "1001", full_name: str = "Ada") -> None:
        database.save_student(
            self.folder,
            {
                "student_id": student_id,
                "full_name": full_name,
                "college": "College of Arts and Sciences",
                "program": "Sample program",
                "year_level": "1",
                "notes": "",
            },
        )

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

    def test_initialization_migrates_legacy_records_and_is_idempotent(self) -> None:
        database.create_database(self.database_path)
        database.append_record(
            self.database_path,
            {
                "student_id": "1001",
                "student_name": "Ada",
                "violation_description": "Existing legacy entry",
                "date": "2026-01-02",
                "notes": "Preserve me",
            },
        )

        database.initialize_store(self.folder)
        database.initialize_store(self.folder)

        self.assertEqual(database.list_students(self.folder)[0]["full_name"], "Ada")
        violations = database.list_violations(self.folder, "1001")
        self.assertEqual(len(violations), 1)
        self.assertEqual(violations[0]["violation_name"], "Existing legacy entry")
        self.assertEqual(violations[0]["notes"], "Preserve me")

    def test_student_create_update_and_delete_integrity(self) -> None:
        self.initialize_store()
        database.create_student(
            self.folder,
            {
                "student_id": "1001",
                "full_name": "Ada",
                "college": "College of Arts and Sciences",
                "program": "Sample program",
                "year_level": "1",
                "notes": "",
            },
        )
        with self.assertRaisesRegex(database.DataIntegrityError, "already exists"):
            database.create_student(
                self.folder,
                {
                    "student_id": "1001",
                    "full_name": "Wrong replacement",
                },
            )
        database.save_student(
            self.folder,
            {
                "student_id": "1001",
                "full_name": "Ada Updated",
                "college": "",
                "program": "",
                "year_level": "",
                "notes": "",
            },
        )
        self.assertEqual(database.get_student(self.folder, "1001")["full_name"], "Ada Updated")

        database.create_violation(
            self.folder,
            {
                "student_id": "1001",
                "date": "2026-02-01",
                "violation_name": "Manual record",
            },
        )
        with self.assertRaisesRegex(database.DataIntegrityError, "violation history"):
            database.delete_student(self.folder, "1001")
        with self.assertRaises(database.DataIntegrityError):
            database.create_violation(
                self.folder,
                {
                    "student_id": "missing",
                    "date": "2026-02-01",
                    "violation_name": "Manual record",
                },
            )

    def test_card_id_is_distinct_and_exact_lookup_works(self) -> None:
        self.initialize_store()
        database.create_student(
            self.folder,
            {
                "student_id": "OFFICIAL-1001",
                "full_name": "Ada",
                "rfid_id": "CARD-ABC-01",
            },
        )

        self.assertIsNone(database.get_student(self.folder, "CARD-ABC-01"))
        match = database.find_student_by_card(self.folder, "CARD-ABC-01")
        self.assertEqual(match["student_id"], "OFFICIAL-1001")
        self.assertEqual(
            database.lookup_student_scan(self.folder, "OFFICIAL-1001")["full_name"],
            "Ada",
        )
        self.assertIsNone(database.find_student_by_card(self.folder, "card-abc-01"))
        self.assertEqual(len(database.list_students(self.folder, "CARD-ABC")), 1)

    def test_duplicate_card_id_rejected_for_create_and_update(self) -> None:
        self.initialize_store()
        self.add_student("1001", "Ada")
        database.save_student(self.folder, {**database.get_student(self.folder, "1001"), "rfid_id": "CARD-1"})
        with self.assertRaisesRegex(database.DataIntegrityError, "already assigned"):
            database.create_student(
                self.folder,
                {
                    "student_id": "1002",
                    "full_name": "Grace",
                    "rfid_id": "CARD-1",
                },
            )
        self.add_student("1002", "Grace")
        with self.assertRaisesRegex(database.DataIntegrityError, "already assigned"):
            database.update_student(
                self.folder,
                "1002",
                {"full_name": "Grace", "rfid_id": "CARD-1"},
            )
        self.assertEqual(database.get_student(self.folder, "1002")["rfid_id"], "")

    def test_card_id_cannot_overlap_another_official_student_number(self) -> None:
        self.initialize_store()
        self.add_student("1001", "Ada")
        self.add_student("1002", "Grace")
        with self.assertRaisesRegex(database.DataIntegrityError, "official student number"):
            database.update_student(
                self.folder,
                "1001",
                {"full_name": "Ada", "rfid_id": "1002"},
            )

    def test_scan_detects_card_id_conflict_with_official_number(self) -> None:
        self.initialize_store()
        students_path = self.folder / database.STORE_FILES["students"][0]
        with students_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.STUDENT_FIELDS)
            writer.writeheader()
            writer.writerows(
                [
                    {"student_id": "1001", "full_name": "Ada", "rfid_id": "1002"},
                    {"student_id": "1002", "full_name": "Grace", "rfid_id": ""},
                ]
            )

        with self.assertRaisesRegex(database.DataIntegrityError, "both a card ID"):
            database.lookup_student_scan(self.folder, "1002")

    def test_older_student_csv_schema_reads_with_blank_card_id(self) -> None:
        self.initialize_store()
        students_path = self.folder / database.STORE_FILES["students"][0]
        old_fields = database.STUDENT_FIELDS[:-1]
        with students_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=old_fields)
            writer.writeheader()
            writer.writerow(
                {
                    "student_id": "1001",
                    "full_name": "Ada",
                    "college": "",
                    "program": "Sample",
                    "year_level": "1",
                    "notes": "",
                }
            )

        student = database.get_student(self.folder, "1001")

        self.assertIsNotNone(student)
        self.assertEqual(student["rfid_id"], "")
        self.assertIsNone(database.find_student_by_card(self.folder, ""))

    def test_import_rejects_duplicate_card_ids_across_students(self) -> None:
        self.initialize_store()
        import_folder = self.folder / "imports"
        import_folder.mkdir()
        source = import_folder / "students.csv"
        source.write_text(
            "student_id,full_name,rfid_id\n"
            "1001,Ada,CARD-SHARED\n"
            "1002,Grace,CARD-SHARED\n",
            encoding="utf-8",
        )

        with self.assertRaisesRegex(database.ImportValidationError, "multiple student records"):
            database.import_collection(self.folder, "students", source)

        self.assertEqual(database.list_students(self.folder), [])

    def test_scan_fails_closed_if_legacy_data_contains_duplicate_cards(self) -> None:
        self.initialize_store()
        students_path = self.folder / database.STORE_FILES["students"][0]
        with students_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.STUDENT_FIELDS)
            writer.writeheader()
            writer.writerows(
                [
                    {"student_id": "1001", "full_name": "Ada", "rfid_id": "SHARED"},
                    {"student_id": "1002", "full_name": "Grace", "rfid_id": "SHARED"},
                ]
            )

        with self.assertRaisesRegex(database.DataIntegrityError, "multiple student records"):
            database.lookup_student_scan(self.folder, "SHARED")

    def test_violation_class_is_staff_selected_and_counts_are_informational(self) -> None:
        self.initialize_store()
        self.add_student()
        handbook_entry = policy_catalog.BY_NAME["Alcohol possession or drunkenness on school premises"]
        record_id = database.create_violation(
            self.folder,
            {
                "student_id": "1001",
                "date": "2026-02-01",
                "term": "First semester",
                "school_year": "2025-2026",
                "violation_code": handbook_entry["code"],
                "violation_name": handbook_entry["name"],
                "selected_class": "C",
                "description": "Staff-entered description",
                "notes": "",
            },
        )

        self.assertEqual(len(database.list_violations(self.folder, "1001")), 1)
        counts = database.profile_counts(self.folder, "1001")
        self.assertEqual(counts["class"], {"C": 1})
        self.assertEqual(counts["term"], {"First semester": 1})
        self.assertEqual(counts["school_year"], {"2025-2026": 1})
        self.assertEqual(database.dashboard_counts(self.folder)["violations"], 1)
        database.update_violation(
            self.folder,
            record_id,
            {
                "student_id": "1001",
                "date": "2026-02-02",
                "term": "",
                "school_year": "",
                "violation_name": "Manual correction",
                "selected_class": "B",
                "description": "",
                "notes": "",
            },
        )
        self.assertEqual(database.list_violations(self.folder, "1001")[0]["selected_class"], "B")
        self.assertTrue(database.list_audit_history(self.folder))

    def test_clearance_graduation_history_stays_manual(self) -> None:
        self.initialize_store()
        self.add_student()
        event_id = database.add_clearance_history(
            self.folder,
            {
                "student_id": "1001",
                "event_type": "Graduation",
                "event_date": "2026-03-01",
                "term": "",
                "school_year": "",
                "notes": "Manually recorded note",
            },
        )

        events = database.list_clearance_history(self.folder, "1001")
        self.assertEqual(events[0]["event_id"], event_id)
        self.assertEqual(database.dashboard_counts(self.folder)["clearance_history"], 1)
        with self.assertRaisesRegex(ValueError, "Clearance or Graduation"):
            database.add_clearance_history(
                self.folder,
                {
                    "student_id": "1001",
                    "event_type": "Cleared",
                    "event_date": "2026-03-01",
                },
            )

    def test_attachment_copy_backup_and_delete_guard(self) -> None:
        self.initialize_store()
        self.add_student()
        record_id = database.create_violation(
            self.folder,
            {
                "student_id": "1001",
                "date": "2026-02-01",
                "violation_name": "Manual record",
            },
        )
        source = self.folder / "evidence.pdf"
        source.write_bytes(b"sample document")
        attachment = database.add_attachment(self.folder, record_id, source)
        stored = self.folder / "attachments" / attachment["stored_name"]
        self.assertEqual(stored.read_bytes(), b"sample document")
        with self.assertRaisesRegex(database.DataIntegrityError, "attachments"):
            database.delete_violation(self.folder, record_id)

        backup = database.create_backup(self.folder)
        self.assertTrue((backup / "violations.csv").is_file())
        self.assertEqual(
            (backup / "attachments" / attachment["stored_name"]).read_bytes(),
            b"sample document",
        )
        database.remove_attachment(self.folder, attachment["attachment_id"])
        self.assertFalse(stored.exists())

    def test_video_attachments_are_rejected(self) -> None:
        self.initialize_store()
        self.add_student()
        record_id = database.create_violation(
            self.folder,
            {
                "student_id": "1001",
                "date": "2026-02-01",
                "violation_name": "Manual record",
            },
        )
        source = self.folder / "clip.mp4"
        source.write_bytes(b"video")

        with self.assertRaisesRegex(ValueError, "Videos are not supported"):
            database.add_attachment(self.folder, record_id, source)

    def test_import_of_linked_violation_validates_before_writing(self) -> None:
        self.initialize_store()
        self.add_student()
        import_folder = self.folder / "imports"
        import_folder.mkdir()
        source = import_folder / "violations.csv"
        source.write_text(
            "student_id,date,violation_name\n"
            "1001,2026-01-02,Valid entry\n"
            "unknown,2026-01-03,Invalid link\n",
            encoding="utf-8",
        )

        with self.assertRaisesRegex(database.ImportValidationError, "not in the local student list"):
            database.import_collection(self.folder, "violations", source)

        self.assertEqual(database.list_violations(self.folder), [])

    def test_csv_and_excel_export_round_trip(self) -> None:
        self.initialize_store()
        self.add_student()
        csv_export = self.folder / "students-export.csv"
        excel_export = self.folder / "students-export.xlsx"
        database.export_collection(self.folder, "students", csv_export)
        database.export_collection(self.folder, "students", excel_export, excel=True)

        self.assertEqual(
            database.import_collection(self.folder, "students", csv_export),
            1,
        )
        self.assertEqual(
            database.import_collection(self.folder, "students", excel_export),
            1,
        )
        self.assertEqual(len(database.list_students(self.folder)), 1)

    def test_partial_student_import_preserves_existing_optional_fields(self) -> None:
        self.initialize_store()
        self.add_student()
        source_dir = self.folder / "imports"
        source_dir.mkdir()
        source = source_dir / "students.csv"
        source.write_text(
            "student_id,full_name\n1001,Ada Updated\n",
            encoding="utf-8",
        )

        database.import_collection(self.folder, "students", source)

        student = database.get_student(self.folder, "1001")
        self.assertEqual(student["full_name"], "Ada Updated")
        self.assertEqual(student["program"], "Sample program")
        self.assertEqual(student["college"], "College of Arts and Sciences")

    def test_handbook_catalog_preserves_multiple_class_choices(self) -> None:
        entry = policy_catalog.BY_NAME["Plagiarism"]

        self.assertEqual(entry["classes"], ("C", "D"))
        self.assertNotIn("sanction", entry)


if __name__ == "__main__":
    unittest.main()
