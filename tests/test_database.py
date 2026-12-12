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
        course_key = self.course_key()
        database.save_student(
            self.folder,
            {
                "student_id": student_id,
                "full_name": full_name,
                "first_name": full_name,
                "surname": "",
                "college": "College of Arts and Sciences",
                "program": "Sample program",
                "course_key": course_key,
                "section": "A",
                "year_level": "1",
                "notes": "",
            },
        )

    def course_key(self, name: str = "Sample program") -> str:
        existing = next(
            (course for course in database.list_courses(self.folder) if course["course_name"] == name),
            None,
        )
        return existing["course_key"] if existing else database.save_course(self.folder, name)

    def create_violation(self, record: dict[str, str]) -> str:
        defaults = {
            "course_key": self.course_key(),
            "calendar_missing": "1",
        }
        if "violation_class" not in record and "selected_class" not in record:
            defaults["violation_class"] = "A"
        return database.create_violation(
            self.folder,
            {
                **defaults,
                **record,
            },
        )

    def student_key(self, student_id: str = "1001") -> str:
        student = database.get_student(self.folder, student_id)
        assert student is not None
        return student["student_key"]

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
        violations = database.list_violations(self.folder, self.student_key("1001"))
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

        student_key = self.student_key("1001")
        self.create_violation(
            {
                "student_key": student_key,
                "date": "2026-02-01",
                "violation_name": "Manual record",
            },
        )
        with self.assertRaisesRegex(database.DataIntegrityError, "violation history"):
            database.delete_student(self.folder, student_key)
        with self.assertRaises(database.DataIntegrityError):
            database.create_violation(
                self.folder,
                {
                    "student_key": "missing",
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
                self.student_key("1002"),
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
                self.student_key("1001"),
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
        old_fields = database.LEGACY_STUDENT_FIELDS_WITH_RFID
        (self.folder / ".store_schema_version").unlink()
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

    def test_changing_official_number_preserves_internal_violation_and_clearance_links(self) -> None:
        self.initialize_store()
        self.add_student()
        student_key = self.student_key()
        self.create_violation(
            {
                "student_key": student_key,
                "date": "2026-02-01",
                "violation_name": "Manual record",
            },
        )
        database.add_clearance_history(
            self.folder,
            {
                "student_key": student_key,
                "event_type": "Graduation",
                "event_date": "2026-03-01",
            },
        )

        database.update_student(
            self.folder,
            student_key,
            {
                "student_id": "UPDATED-1001",
                "full_name": "Ada Updated",
                "college": "",
                "program": "",
                "year_level": "",
                "notes": "",
            },
        )

        updated = database.get_student(self.folder, "UPDATED-1001")
        self.assertEqual(updated["student_key"], student_key)
        self.assertIsNone(database.get_student(self.folder, "1001"))
        self.assertEqual(database.list_violations(self.folder, student_key)[0]["student_key"], student_key)
        self.assertEqual(database.list_clearance_history(self.folder, student_key)[0]["student_key"], student_key)
        with (self.folder / "violations.csv").open(encoding="utf-8-sig", newline="") as source:
            reader = csv.DictReader(source)
            self.assertIn("student_key", reader.fieldnames)
            self.assertNotIn("student_id", reader.fieldnames)
            row = next(reader)
        self.assertEqual(row["student_key"], student_key)
        self.assertNotIn("UPDATED-1001", row.values())

    def test_legacy_number_references_migrate_to_internal_keys(self) -> None:
        students_path = self.folder / "students.csv"
        violations_path = self.folder / "violations.csv"
        clearance_path = self.folder / "clearance_history.csv"
        with students_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.LEGACY_STUDENT_FIELDS_WITH_RFID)
            writer.writeheader()
            writer.writerow(
                {
                    "student_id": "1001",
                    "full_name": "Ada",
                    "college": "",
                    "program": "",
                    "year_level": "",
                    "notes": "",
                    "rfid_id": "CARD-1",
                }
            )
        with violations_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.LEGACY_VIOLATION_FIELDS)
            writer.writeheader()
            writer.writerow(
                {
                    "record_id": "old-record",
                    "student_id": "1001",
                    "date": "2026-01-02",
                    "violation_name": "Legacy record",
                }
            )
        with clearance_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.LEGACY_CLEARANCE_FIELDS)
            writer.writeheader()
            writer.writerow(
                {
                    "event_id": "old-event",
                    "student_id": "1001",
                    "event_type": "Graduation",
                    "event_date": "2026-03-01",
                }
            )

        database.initialize_store(self.folder)

        student = database.get_student(self.folder, "1001")
        violations = database.list_violations(self.folder, student["student_key"])
        self.assertEqual(len(violations), 1)
        self.assertEqual(violations[0]["student_key"], student["student_key"])
        events = database.list_clearance_history(self.folder, student["student_key"])
        self.assertEqual(len(events), 1)
        self.assertEqual(events[0]["student_key"], student["student_key"])
        with violations_path.open(encoding="utf-8-sig", newline="") as source:
            reader = csv.DictReader(source)
            self.assertIn("student_key", reader.fieldnames)
            self.assertNotIn("student_id", reader.fieldnames)
            self.assertEqual(next(reader)["student_key"], student["student_key"])
        with clearance_path.open(encoding="utf-8-sig", newline="") as source:
            reader = csv.DictReader(source)
            self.assertIn("student_key", reader.fieldnames)
            self.assertNotIn("student_id", reader.fieldnames)
            self.assertEqual(next(reader)["student_key"], student["student_key"])

    def test_legacy_orphan_link_stops_migration_without_rewriting_source(self) -> None:
        students_path = self.folder / "students.csv"
        violations_path = self.folder / "violations.csv"
        with students_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.LEGACY_STUDENT_FIELDS_WITH_RFID)
            writer.writeheader()
        with violations_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.LEGACY_VIOLATION_FIELDS)
            writer.writeheader()
            writer.writerow(
                {
                    "record_id": "orphan",
                    "student_id": "MISSING",
                    "date": "2026-01-02",
                    "violation_name": "Legacy record",
                }
            )

        with self.assertRaisesRegex(database.DataIntegrityError, "cannot be matched"):
            database.initialize_store(self.folder)

        with violations_path.open(encoding="utf-8-sig", newline="") as source:
            rows = list(csv.DictReader(source))
        self.assertEqual(rows[0]["student_id"], "MISSING")

    def test_v2_store_migration_preserves_internal_student_key_and_violation_data(self) -> None:
        student_key = "preserved-internal-key"
        students_path = self.folder / "students.csv"
        violations_path = self.folder / "violations.csv"
        with students_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.STUDENT_FIELDS_V2)
            writer.writeheader()
            writer.writerow(
                {
                    "student_key": student_key,
                    "student_id": "1001",
                    "full_name": "Ada",
                    "program": "Sample program",
                }
            )
        with violations_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(
                output,
                fieldnames=database.LEGACY_VIOLATION_FIELDS_V2,
            )
            writer.writeheader()
            writer.writerow(
                {
                    "record_id": "v2-record",
                    "student_key": student_key,
                    "date": "2026-01-02",
                    "term": "First semester",
                    "violation_name": "Legacy type",
                    "selected_class": "B",
                    "description": "Historical description",
                }
            )
        (self.folder / ".store_schema_version").write_text("2\n", encoding="ascii")

        database.initialize_store(self.folder)

        student = database.get_student_by_key(self.folder, student_key)
        violation = database.list_violations(self.folder, student_key)[0]
        self.assertEqual(student["student_id"], "1001")
        self.assertEqual(violation["violation_type"], "Legacy type")
        self.assertEqual(violation["violation_class"], "B")
        self.assertEqual(violation["semester"], "First semester")
        self.assertEqual(violation["additional_information"], "Historical description")

    def test_v3_store_migration_adds_optional_punishment_dates_and_review_table(self) -> None:
        self.initialize_store()
        self.add_student()
        record_id = self.create_violation(
            {
                "student_key": self.student_key(),
                "date": "2026-01-02",
                "violation_type": "Historical record",
            }
        )
        current_path = self.folder / "violations.csv"
        with current_path.open(encoding="utf-8-sig", newline="") as source:
            record = next(csv.DictReader(source))
        with current_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.VIOLATION_FIELDS_V3)
            writer.writeheader()
            writer.writerow(
                {field: record[field] for field in database.VIOLATION_FIELDS_V3}
            )
        (self.folder / "clearance_reviews.csv").unlink()
        (self.folder / ".store_schema_version").write_text("3\n", encoding="ascii")

        database.initialize_store(self.folder)

        migrated = database.list_violations(self.folder, self.student_key())[0]
        self.assertEqual(migrated["record_id"], record_id)
        self.assertEqual(migrated["punishment_assigned_date"], "")
        self.assertEqual(migrated["punishment_expected_completion_date"], "")
        self.assertTrue((self.folder / "clearance_reviews.csv").is_file())
        self.assertEqual(
            (self.folder / ".store_schema_version").read_text(encoding="ascii").strip(),
            "4",
        )

    def test_duplicate_legacy_student_numbers_block_migration(self) -> None:
        students_path = self.folder / "students.csv"
        with students_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.LEGACY_STUDENT_FIELDS_WITH_RFID)
            writer.writeheader()
            writer.writerows(
                [
                    {"student_id": "1001", "full_name": "Ada"},
                    {"student_id": "1001", "full_name": "Different Ada"},
                ]
            )

        with self.assertRaisesRegex(database.DataIntegrityError, "appears more than once"):
            database.initialize_store(self.folder)

        with students_path.open(encoding="utf-8-sig", newline="") as source:
            self.assertEqual(len(list(csv.DictReader(source))), 2)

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
        student_key = self.student_key()
        record_id = self.create_violation(
            {
                "student_key": student_key,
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

        self.assertEqual(len(database.list_violations(self.folder, student_key)), 1)
        counts = database.profile_counts(self.folder, student_key)
        self.assertEqual(counts["class"], {"C": 1})
        self.assertEqual(counts["semester"], {"First semester": 1})
        self.assertEqual(counts["school_year"], {"2025-2026": 1})
        self.assertEqual(database.dashboard_counts(self.folder)["violations"], 1)
        database.update_violation(
            self.folder,
            record_id,
            {
                "student_key": student_key,
                "date": "2026-02-02",
                "term": "",
                "school_year": "",
                "violation_name": "Manual correction",
                "selected_class": "B",
                "description": "",
                "notes": "",
            },
        )
        self.assertEqual(database.list_violations(self.folder, student_key)[0]["selected_class"], "B")
        self.assertTrue(database.list_audit_history(self.folder))

    def test_clearance_graduation_history_stays_manual(self) -> None:
        self.initialize_store()
        self.add_student()
        event_id = database.add_clearance_history(
            self.folder,
            {
                "student_key": self.student_key(),
                "event_type": "Graduation",
                "event_date": "2026-03-01",
                "term": "",
                "school_year": "",
                "notes": "Manually recorded note",
            },
        )
        events = database.list_clearance_history(self.folder, self.student_key())
        self.assertEqual(events[0]["event_id"], event_id)
        self.assertEqual(database.dashboard_counts(self.folder)["clearance_history"], 1)
        with self.assertRaisesRegex(ValueError, "Clearance or Graduation"):
            database.add_clearance_history(
                self.folder,
                {
                    "student_key": self.student_key(),
                    "event_type": "Cleared",
                    "event_date": "2026-03-01",
                },
            )

    def test_clearance_review_log_is_manual_and_audited(self) -> None:
        self.initialize_store()
        self.add_student()
        student_key = self.student_key()
        with self.assertRaisesRegex(ValueError, "Reviewer"):
            database.add_clearance_review(
                self.folder,
                {
                    "student_key": student_key,
                    "reviewed_at": "2026-03-01T10:30:00+08:00",
                    "review_note": "Reviewed documents",
                },
            )
        with self.assertRaisesRegex(ValueError, "date and time"):
            database.add_clearance_review(
                self.folder,
                {
                    "student_key": student_key,
                    "reviewer_name": "OSA Staff",
                    "reviewed_at": "2026-03-01",
                },
            )

        review_id = database.add_clearance_review(
            self.folder,
            {
                "student_key": student_key,
                "reviewer_name": "OSA Staff",
                "reviewed_at": "2026-03-01T10:30:00+08:00",
                "review_note": "Documents reviewed; follow-up requested.",
            },
        )

        review = database.list_clearance_reviews(self.folder, student_key)[0]
        self.assertEqual(review["review_id"], review_id)
        self.assertEqual(review["reviewer_name"], "OSA Staff")
        self.assertEqual(review["review_note"], "Documents reviewed; follow-up requested.")
        self.assertEqual(database.list_clearance_history(self.folder, student_key), [])
        audit = [
            row for row in database.list_audit_history(self.folder)
            if row["entity"] == "clearance_review"
        ]
        self.assertEqual(len(audit), 1)

    def test_attachment_copy_backup_and_delete_guard(self) -> None:
        self.initialize_store()
        self.add_student()
        student_key = self.student_key()
        record_id = self.create_violation(
            {
                "student_key": student_key,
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

    def test_backup_restore_round_trip_preserves_related_records_and_attachments(self) -> None:
        self.initialize_store()
        self.add_student()
        student = database.get_student(self.folder, "1001")
        assert student is not None
        student_key = student["student_key"]
        course_key = student["course_key"]
        database.save_course_year(
            self.folder,
            course_key,
            "2025-2026",
            [
                {
                    "semester": "Semester 1",
                    "start_date": "2025-08-01",
                    "end_date": "2025-12-20",
                }
            ],
        )
        period = database.list_course_periods(self.folder, course_key)[0]
        record_id = self.create_violation(
            {
                "student_key": student_key,
                "course_key": course_key,
                "calendar_period_key": period["period_key"],
                "date": "2025-09-10",
                "violation_type": "Manual record",
                "violation_class": "B",
                "punishment_assigned_date": "2025-09-11",
            }
        )
        database.add_clearance_history(
            self.folder,
            {
                "student_key": student_key,
                "event_type": "Clearance",
                "event_date": "2025-10-10",
                "notes": "Manual history record",
            },
        )
        database.add_clearance_review(
            self.folder,
            {
                "student_key": student_key,
                "reviewer_name": "OSA Staff",
                "reviewed_at": "2025-10-10T09:30:00+08:00",
                "review_note": "Manual review record",
            },
        )
        source = self.folder / "evidence.pdf"
        source.write_bytes(b"restore round-trip evidence")
        attachment = database.add_attachment(self.folder, record_id, source)

        backup = database.create_backup(self.folder)
        summary = database.preview_backup(backup)
        saved_tables = {
            filename: (backup / filename).read_bytes()
            for filename, _ in database.STORE_FILES.values()
        }
        saved_schema = (backup / ".store_schema_version").read_bytes()
        saved_attachment = (
            backup / "attachments" / attachment["stored_name"]
        ).read_bytes()
        database.update_student(
            self.folder,
            student_key,
            {**student, "full_name": "Changed after backup"},
        )
        database.update_violation(
            self.folder, record_id, {"punishment_status": "Finished"}
        )
        database.remove_attachment(self.folder, attachment["attachment_id"])

        safety_backup = database.restore_backup(self.folder, backup)

        self.assertTrue((safety_backup / "students.csv").is_file())
        self.assertEqual(summary["students"], 1)
        self.assertEqual(summary["calendar_periods"], 1)
        self.assertEqual(summary["violations"], 1)
        self.assertEqual(summary["clearance_history"], 1)
        self.assertEqual(summary["clearance_reviews"], 1)
        self.assertEqual(summary["attachments"], 1)
        self.assertGreater(summary["edit_history"], 0)
        for filename, expected in saved_tables.items():
            self.assertEqual((self.folder / filename).read_bytes(), expected)
        self.assertEqual(
            (self.folder / ".store_schema_version").read_bytes(),
            saved_schema,
        )
        self.assertEqual(
            (
                self.folder / "attachments" / attachment["stored_name"]
            ).read_bytes(),
            saved_attachment,
        )
        restored_student = database.get_student_by_key(self.folder, student_key)
        restored_violation = database.list_violations(self.folder, student_key)[0]
        self.assertEqual(restored_student["full_name"], "Ada")
        self.assertEqual(restored_violation["punishment_status"], "")

    def test_backup_preview_rejects_incomplete_folder_without_touching_live_store(self) -> None:
        self.initialize_store()
        self.add_student()
        backup = database.create_backup(self.folder)
        (backup / "violations.csv").unlink()
        students_before = (self.folder / "students.csv").read_bytes()

        with self.assertRaisesRegex(database.ImportValidationError, "missing violations.csv"):
            database.preview_backup(backup)

        self.assertEqual((self.folder / "students.csv").read_bytes(), students_before)

    def test_video_attachments_are_rejected(self) -> None:
        self.initialize_store()
        self.add_student()
        record_id = self.create_violation(
            {
                "student_key": self.student_key(),
                "date": "2026-02-01",
                "violation_name": "Manual record",
            },
        )
        source = self.folder / "clip.mp4"
        source.write_bytes(b"video")

        with self.assertRaisesRegex(ValueError, "Videos are not supported"):
            database.add_attachment(self.folder, record_id, source)

    def test_calendar_suggestion_is_course_specific_and_override_is_saved(self) -> None:
        self.initialize_store()
        self.add_student()
        first_course = self.course_key()
        second_course = database.save_course(self.folder, "Different program")
        database.save_course_year(
            self.folder,
            first_course,
            "2025-2026",
            [
                {
                    "semester": "Semester A",
                    "start_date": "2025-08-01",
                    "end_date": "2025-12-20",
                },
                {
                    "semester": "Semester B",
                    "start_date": "2026-01-05",
                    "end_date": "2026-05-30",
                },
            ],
        )
        database.save_course_year(
            self.folder,
            second_course,
            "2025-2026",
            [
                {
                    "semester": "Trimester 1",
                    "start_date": "2025-09-01",
                    "end_date": "2026-01-15",
                },
            ],
        )

        first_suggestion = database.find_calendar_period(
            self.folder, first_course, "2025-10-10"
        )
        second_suggestion = database.find_calendar_period(
            self.folder, second_course, "2025-10-10"
        )
        self.assertEqual(first_suggestion["semester"], "Semester A")
        self.assertEqual(second_suggestion["semester"], "Trimester 1")
        self.assertIsNone(
            database.find_calendar_period(self.folder, first_course, "2025-07-01")
        )

        second_period = database.list_course_periods(
            self.folder, first_course, school_year="2025-2026"
        )[1]
        record_id = self.create_violation(
            {
                "student_key": self.student_key(),
                "course_key": first_course,
                "calendar_period_key": second_period["period_key"],
                "student_surname": "Example",
                "student_first_name": "Ada",
                "course": "Sample program",
                "section": "A",
                "year_level": "1",
                "date": "2025-10-10",
                "violation_type": "Manual record",
                "violation_class": "B",
            }
        )
        persisted = next(
            record for record in database.list_violations(self.folder)
            if record["record_id"] == record_id
        )
        self.assertEqual(persisted["calendar_period_key"], second_period["period_key"])
        self.assertEqual(persisted["semester"], "Semester B")
        self.assertEqual(persisted["school_year"], "2025-2026")

    def test_historical_snapshots_and_manual_punishment_status_are_audited(self) -> None:
        self.initialize_store()
        self.add_student()
        course_key = self.course_key()
        database.save_course_year(
            self.folder,
            course_key,
            "2025-2026",
            [
                {
                    "semester": "Semester 1",
                    "start_date": "2025-08-01",
                    "end_date": "2025-12-20",
                }
            ],
        )
        period = database.list_course_periods(self.folder, course_key)[0]
        record_id = self.create_violation(
            {
                "student_key": self.student_key(),
                "course_key": course_key,
                "calendar_period_key": period["period_key"],
                "student_surname": "Example",
                "student_first_name": "Ada",
                "course": "Sample program",
                "section": "A-1",
                "year_level": "1",
                "date": "2025-09-10",
                "violation_type": "Manual record",
                "violation_class": "B",
                "course_of_action": "Staff-entered action",
            }
        )

        database.update_violation(
            self.folder,
            record_id,
            {
                "punishment_assigned_date": "2025-09-11",
                "punishment_expected_completion_date": "2025-10-01",
                "punishment_completion_reported_date": "",
            },
        )
        self.assertEqual(
            next(
                record for record in database.list_violations(self.folder)
                if record["record_id"] == record_id
            )["punishment_status"],
            "",
        )
        with self.assertRaisesRegex(ValueError, "Expected completion date"):
            database.update_violation(
                self.folder,
                record_id,
                {"punishment_expected_completion_date": "not-a-date"},
            )
        database.update_violation(self.folder, record_id, {"punishment_status": "Active"})
        database.update_violation(self.folder, record_id, {"punishment_status": "Finished"})
        self.add_student("1001", "Ada Changed")
        persisted = next(
            record for record in database.list_violations(self.folder)
            if record["record_id"] == record_id
        )

        self.assertEqual(persisted["punishment_status"], "Finished")
        self.assertEqual(persisted["course_of_action"], "Staff-entered action")
        self.assertEqual(persisted["student_surname"], "Example")
        self.assertEqual(persisted["student_first_name"], "Ada")
        self.assertEqual(persisted["course"], "Sample program")
        self.assertEqual(persisted["section"], "A-1")
        self.assertEqual(persisted["punishment_assigned_date"], "2025-09-11")
        self.assertEqual(persisted["punishment_expected_completion_date"], "2025-10-01")
        self.assertEqual(persisted["punishment_completion_reported_date"], "")
        history = database.list_audit_history(self.folder)
        status_updates = [
            record for record in history
            if record["entity"] == "violation" and record["entity_id"] == record_id
        ]
        self.assertGreaterEqual(len(status_updates), 4)
        self.assertTrue(
            any('"punishment_status": "Finished"' in record["after_json"] for record in status_updates)
        )

    def test_calendar_period_linked_to_history_cannot_be_removed_or_changed(self) -> None:
        self.initialize_store()
        self.add_student()
        course_key = self.course_key()
        database.save_course_year(
            self.folder,
            course_key,
            "2025-2026",
            [
                {
                    "semester": "Semester 1",
                    "start_date": "2025-08-01",
                    "end_date": "2025-12-20",
                }
            ],
        )
        period = database.list_course_periods(self.folder, course_key)[0]
        self.create_violation(
            {
                "student_key": self.student_key(),
                "course_key": course_key,
                "calendar_period_key": period["period_key"],
                "student_surname": "Example",
                "student_first_name": "Ada",
                "date": "2025-09-10",
                "violation_type": "Manual record",
                "violation_class": "B",
            }
        )

        with self.assertRaisesRegex(database.DataIntegrityError, "linked to historical violations"):
            database.save_course_year(self.folder, course_key, "2025-2026", [])
        with self.assertRaisesRegex(database.DataIntegrityError, "linked to historical violations"):
            database.save_course_year(
                self.folder,
                course_key,
                "2025-2026",
                [
                    {
                        **period,
                        "semester": "Renamed",
                    }
                ],
            )
        database.archive_course(self.folder, course_key)
        self.assertEqual(database.get_course(self.folder, course_key)["archived"], "1")

    def test_import_of_linked_violation_validates_before_writing(self) -> None:
        self.initialize_store()
        self.add_student()
        import_folder = self.folder / "imports"
        import_folder.mkdir()
        source = import_folder / "violations.csv"
        source.write_text(
            "student_key,date,violation_name\n"
            f"{self.student_key()},2026-01-02,Valid entry\n"
            "unknown-key,2026-01-03,Invalid link\n",
            encoding="utf-8",
        )

        with self.assertRaisesRegex(database.ImportValidationError, "internal student keys"):
            database.import_collection(self.folder, "violations", source)

        self.assertEqual(database.list_violations(self.folder), [])

    def test_import_preview_flags_duplicate_student_numbers_and_incomplete_rows(self) -> None:
        self.initialize_store()
        self.add_student()
        source = self.folder / "duplicate-students.csv"
        source.write_text(
            "student_id,full_name\n"
            "1002,Grace Hopper\n"
            "1002,Grace H.\n"
            ",Missing number\n",
            encoding="utf-8",
        )

        preview = database.preview_import_collection(
            self.folder, "students", source
        )

        self.assertEqual(preview["row_count"], 3)
        self.assertTrue(
            any("Duplicate official student numbers" in error for error in preview["errors"])
        )
        self.assertTrue(any("Row 4 is incomplete" in error for error in preview["errors"]))
        self.assertEqual(len(database.list_students(self.folder)), 1)

    def test_import_commit_rejects_file_changed_after_preview(self) -> None:
        self.initialize_store()
        self.add_student()
        source = self.folder / "students-import.csv"
        source.write_text(
            "student_id,full_name\n1002,Grace Hopper\n",
            encoding="utf-8",
        )
        preview = database.preview_import_collection(
            self.folder, "students", source
        )
        source.write_text(
            "student_id,full_name\n1003,Katherine Johnson\n",
            encoding="utf-8",
        )

        with self.assertRaisesRegex(database.ImportValidationError, "changed after preview"):
            database.import_collection(
                self.folder,
                "students",
                source,
                expected_fingerprint=str(preview["source_fingerprint"]),
            )

        self.assertIsNone(database.get_student(self.folder, "1002"))
        self.assertIsNone(database.get_student(self.folder, "1003"))
        self.assertEqual(len(database.list_students(self.folder)), 1)

    def test_import_preview_matches_legacy_violation_only_by_official_number(self) -> None:
        self.initialize_store()
        self.add_student()
        student = database.get_student(self.folder, "1001")
        assert student is not None
        database.update_student(
            self.folder,
            student["student_key"],
            {**student, "rfid_id": "CARD1001"},
        )
        source = self.folder / "legacy-violations.csv"
        source.write_text(
            "student_id,date,violation_name\nCARD1001,2026-01-02,Legacy import\n",
            encoding="utf-8",
        )

        card_preview = database.preview_import_collection(
            self.folder, "violations", source
        )
        self.assertTrue(
            any("official student number" in error for error in card_preview["errors"])
        )
        self.assertEqual(database.list_violations(self.folder), [])

        source.write_text(
            "student_id,date,violation_name\n1001,2026-01-02,Legacy import\n",
            encoding="utf-8",
        )
        official_preview = database.preview_import_collection(
            self.folder, "violations", source
        )
        self.assertFalse(official_preview["errors"])
        self.assertTrue(
            any("not by RFID/card ID" in warning for warning in official_preview["warnings"])
        )
        self.assertEqual(database.list_violations(self.folder), [])

    def test_import_preview_flags_unconfigured_semester_and_invalid_course(self) -> None:
        self.initialize_store()
        self.add_student()
        import_folder = self.folder / "imports"
        import_folder.mkdir()
        source = import_folder / "violations.csv"
        source.write_text(
            "student_key,course_key,date,school_year,semester,violation_type,calendar_missing\n"
            f"{self.student_key()},{self.course_key()},2026-01-02,2025-2026,Future Semester,"
            "Manual record,1\n",
            encoding="utf-8",
        )

        preview = database.preview_import_collection(
            self.folder, "violations", source
        )
        self.assertTrue(
            any("does not match a configured calendar period" in warning
                for warning in preview["warnings"])
        )
        self.assertFalse(preview["errors"])

        source.write_text(
            "student_key,course_key,date,violation_type,calendar_missing\n"
            f"{self.student_key()},unknown-course,2026-01-02,Manual record,1\n",
            encoding="utf-8",
        )
        invalid_course = database.preview_import_collection(
            self.folder, "violations", source
        )
        self.assertTrue(
            any("not in the local course list" in error for error in invalid_course["errors"])
        )
        self.assertEqual(database.list_violations(self.folder), [])

    def test_legacy_violation_import_resolves_official_number_to_internal_key(self) -> None:
        self.initialize_store()
        self.add_student()
        source_dir = self.folder / "imports"
        source_dir.mkdir()
        source = source_dir / "legacy-violations.csv"
        source.write_text(
            "student_id,date,violation_name\n1001,2026-01-02,Legacy import\n",
            encoding="utf-8",
        )

        self.assertEqual(database.import_collection(self.folder, "violations", source), 1)

        student_key = self.student_key()
        record = database.list_violations(self.folder, student_key)[0]
        self.assertEqual(record["student_key"], student_key)
        self.assertNotIn("student_id", record)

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
