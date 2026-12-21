import csv
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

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

    def test_manual_student_search_matches_names_not_card_ids(self) -> None:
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
        self.assertEqual(database.list_students(self.folder, "CARD-ABC"), [])
        self.assertEqual(
            database.list_students(self.folder, "Ada")[0]["student_id"], "OFFICIAL-1001"
        )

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

    def test_v3_store_migration_drops_obsolete_tracking_fields_and_adds_review_table(self) -> None:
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
                {
                    field: record.get(field, "")
                    for field in database.VIOLATION_FIELDS_V3
                }
            )
        (self.folder / "clearance_reviews.csv").unlink()
        (self.folder / ".store_schema_version").write_text("3\n", encoding="ascii")

        database.initialize_store(self.folder)

        migrated = database.list_violations(self.folder, self.student_key())[0]
        self.assertEqual(migrated["record_id"], record_id)
        self.assertNotIn("punishment_status", migrated)
        self.assertNotIn("punishment_assigned_date", migrated)
        self.assertTrue((self.folder / "clearance_reviews.csv").is_file())
        self.assertEqual(
            (self.folder / ".store_schema_version").read_text(encoding="ascii").strip(),
            database.STORE_SCHEMA_VERSION,
        )

    def test_account_passwords_are_salted_hashed_and_admin_managed(self) -> None:
        self.initialize_store()
        with self.assertRaisesRegex(ValueError, "at least 6"):
            database.create_account(self.folder, "Admin User", "admin", "12345", role="admin")

        admin_id, recovery_key = database.create_initial_admin(
            self.folder,
            "Admin User",
            "admin",
            "Adm123",
        )
        account_rows = database._read_store(self.folder, "accounts")
        self.assertEqual(account_rows[0]["role"], "admin")
        self.assertTrue(account_rows[0]["recovery_hash"])
        self.assertNotEqual(account_rows[0]["recovery_hash"], recovery_key)
        self.assertNotEqual(account_rows[0]["password_hash"], "Adm123")
        self.assertEqual(len(account_rows[0]["password_salt"]), 32)
        self.assertEqual(account_rows[0]["iterations"], str(database.PASSWORD_HASH_ITERATIONS))
        self.assertIsNone(
            database.authenticate(self.folder, "admin", "wrong-password-123")
        )
        signed_in = database.authenticate(
            self.folder, "ADMIN", "Adm123"
        )
        self.assertEqual(signed_in["user_id"], admin_id)
        self.assertNotIn("password_hash", signed_in)
        self.assertNotIn("password_salt", signed_in)

        with self.assertRaisesRegex(database.DataIntegrityError, "administrator"):
            database.create_account(
                self.folder,
                "Unapproved User",
                "staff",
                "another-password-123",
            )
        staff_id = database.create_account(
            self.folder,
            "Staff User",
            "staff",
            "sixsix",
            actor_user_id=admin_id,
        )
        initial_staff_login = database.authenticate(self.folder, "staff", "sixsix")
        self.assertEqual(initial_staff_login["user_id"], staff_id)
        self.assertEqual(database.list_accounts(self.folder)[1]["role"], "staff")
        database.set_account_role(
            self.folder, staff_id, "admin", actor_user_id=admin_id
        )
        self.assertEqual(
            next(row for row in database.list_accounts(self.folder) if row["user_id"] == staff_id)["role"],
            "admin",
        )
        database.set_account_role(
            self.folder, staff_id, "staff", actor_user_id=admin_id
        )
        with self.assertRaisesRegex(database.DataIntegrityError, "last active"):
            database.set_account_role(
                self.folder, admin_id, "staff", actor_user_id=admin_id
            )
        with self.assertRaisesRegex(database.DataIntegrityError, "administrator"):
            database.set_account_role(
                self.folder, admin_id, "staff", actor_user_id=staff_id
            )
        with self.assertRaisesRegex(database.DataIntegrityError, "administrator"):
            database.reset_account_password(
                self.folder,
                staff_id,
                "reset-password-1234",
                actor_user_id=staff_id,
            )
        with self.assertRaisesRegex(database.DataIntegrityError, "other users"):
            database.reset_account_password(
                self.folder,
                admin_id,
                "reset-admin-password-1234",
                actor_user_id=admin_id,
            )
        with self.assertRaisesRegex(database.DataIntegrityError, "Only account holders"):
            database.change_account_password(
                self.folder,
                staff_id,
                "admin-set-password-12345",
                actor_user_id=admin_id,
            )
        database.reset_account_password(
            self.folder,
            staff_id,
            "reset-password-1234",
            actor_user_id=admin_id,
        )
        self.assertIsNone(
            database.authenticate(self.folder, "staff", "another-password-123")
        )
        temporary_login = database.authenticate(
            self.folder, "staff", "reset-password-1234"
        )
        self.assertEqual(temporary_login["user_id"], staff_id)
        self.assertEqual(temporary_login["must_change_password"], "1")
        database.change_account_password(
            self.folder,
            staff_id,
            "staff-new-password-123",
            actor_user_id=staff_id,
        )
        final_login = database.authenticate(
            self.folder, "staff", "staff-new-password-123"
        )
        self.assertEqual(final_login["must_change_password"], "0")
        audit_actions = [
            row["action"] for row in database.list_audit_history(self.folder)
        ]
        self.assertIn("change_role", audit_actions)
        self.assertIn("reset_password", audit_actions)
        self.assertIn("change_password", audit_actions)
        audit_text = json.dumps(database.list_audit_history(self.folder))
        self.assertNotIn("reset-password-1234", audit_text)
        self.assertNotIn(recovery_key, audit_text)

    def test_one_time_recovery_key_recovers_admin_and_rotates(self) -> None:
        self.initialize_store()
        admin_id, recovery_key = database.create_initial_admin(
            self.folder,
            "Admin User",
            "admin",
            "correct-horse-battery-1",
        )
        self.assertIsNone(
            database.recover_admin_access(
                self.folder,
                "admin",
                "incorrect-recovery-key",
                "new-admin-password-123",
            )
        )
        replacement_key = database.recover_admin_access(
            self.folder,
            "admin",
            recovery_key,
            "new-admin-password-123",
        )
        self.assertTrue(replacement_key)
        self.assertNotEqual(replacement_key, recovery_key)
        self.assertIsNone(
            database.recover_admin_access(
                self.folder,
                "admin",
                recovery_key,
                "another-admin-password-123",
            )
        )
        signed_in = database.authenticate(
            self.folder, "admin", "new-admin-password-123"
        )
        self.assertEqual(signed_in["user_id"], admin_id)
        self.assertEqual(signed_in["role"], "admin")
        second_replacement_key = database.recover_admin_access(
            self.folder,
            "admin",
            replacement_key,
            "second-admin-password-123",
        )
        self.assertTrue(second_replacement_key)
        self.assertIsNone(
            database.recover_admin_access(
                self.folder,
                "admin",
                replacement_key,
                "third-admin-password-123",
            )
        )

    def test_v6_account_schema_migrates_credentials_and_role(self) -> None:
        self.initialize_store()
        admin_id, _ = database.create_initial_admin(
            self.folder,
            "Admin User",
            "admin",
            "correct-horse-battery-1",
        )
        staff_id = database.create_account(
            self.folder,
            "Staff User",
            "staff",
            "another-password-123",
            actor_user_id=admin_id,
        )
        legacy_rows = database._read_store(self.folder, "accounts")
        with (self.folder / "accounts.csv").open(
            "w", encoding="utf-8-sig", newline=""
        ) as output:
            writer = csv.DictWriter(output, fieldnames=database.ACCOUNT_FIELDS_V6)
            writer.writeheader()
            writer.writerows(
                {field: row[field] for field in database.ACCOUNT_FIELDS_V6}
                for row in legacy_rows
            )
        (self.folder / ".store_schema_version").write_text("6\n", encoding="ascii")

        database.initialize_store(self.folder)

        self.assertEqual(
            (self.folder / ".store_schema_version").read_text(encoding="ascii").strip(),
            database.STORE_SCHEMA_VERSION,
        )
        migrated = database.list_accounts(self.folder)
        self.assertEqual(
            {row["user_id"]: row["role"] for row in migrated},
            {admin_id: "admin", staff_id: "staff"},
        )
        migrated_admin = database.authenticate(
            self.folder, "admin", "correct-horse-battery-1"
        )
        self.assertEqual(migrated_admin["must_change_password"], "0")
        self.assertEqual(migrated_admin["recovery_key_configured"], "0")
        self.assertTrue(
            database.rotate_account_recovery_key(
                self.folder,
                admin_id,
                actor_user_id=admin_id,
            )
        )
        self.assertEqual(
            database.authenticate(
                self.folder, "staff", "another-password-123"
            )["must_change_password"],
            "0",
        )

    def test_student_contact_number_persists_and_exports(self) -> None:
        self.initialize_store()
        database.create_student(
            self.folder,
            {
                "student_id": "1001",
                "full_name": "Ada",
                "college": "College of Arts and Sciences",
                "program": "Sample program",
                "section": "A",
                "contact_number": "+63 912 345 6789",
            },
        )
        student = database.get_student(self.folder, "1001")
        self.assertEqual(student["contact_number"], "+63 912 345 6789")

        exported = self.folder / "students-export.csv"
        database.export_collection(self.folder, "students", exported)
        with exported.open(encoding="utf-8-sig", newline="") as source:
            row = next(csv.DictReader(source))
        self.assertEqual(row["contact_number"], "+63 912 345 6789")

    def test_violation_keeps_subject_teacher_and_entered_by_identity(self) -> None:
        self.initialize_store()
        self.add_student()
        self.create_violation(
            {
                "student_key": self.student_key(),
                "date": "2026-01-02",
                "violation_type": "Manual record",
                "violation_class": "B",
                "subject_teacher": "Subject Teacher",
                "noted_by": "Signed-in OSA staff",
            }
        )
        record = database.list_violations(self.folder, self.student_key())[0]
        self.assertEqual(record["subject_teacher"], "Subject Teacher")
        self.assertEqual(record["noted_by"], "Signed-in OSA staff")

    def test_summer_calendar_period_can_be_selected_manually(self) -> None:
        self.initialize_store()
        self.add_student()
        course_key = self.course_key()
        database.save_course_year(
            self.folder,
            course_key,
            "2026-2027",
            [
                {
                    "semester": "Summer",
                    "start_date": "2026-06-01",
                    "end_date": "2026-08-31",
                }
            ],
        )
        period = database.list_course_periods(self.folder, course_key)[0]
        self.create_violation(
            {
                "student_key": self.student_key(),
                "course_key": course_key,
                "calendar_period_key": period["period_key"],
                "date": "2026-01-02",
                "violation_type": "Manual summer selection",
                "violation_class": "A",
            }
        )
        saved = database.list_violations(self.folder, self.student_key())[0]
        self.assertEqual(saved["semester"], "Summer")
        self.assertEqual(saved["school_year"], "2026-2027")

    def test_course_owns_year_levels_and_new_violation_must_use_configured_level(self) -> None:
        self.initialize_store()
        self.add_student()
        course_key = self.course_key()
        database.save_course(
            self.folder,
            "Sample program",
            course_key=course_key,
            year_levels="1st Year, 2nd Year",
        )
        course = database.get_course(self.folder, course_key)
        self.assertEqual(
            database.get_course_year_levels(course), ["1st Year", "2nd Year"]
        )
        with self.assertRaisesRegex(database.DataIntegrityError, "configured"):
            database.update_student(
                self.folder,
                self.student_key(),
                {
                    **database.get_student_by_key(self.folder, self.student_key()),
                    "year_level": "3rd Year",
                },
            )
        with self.assertRaisesRegex(ValueError, "year level configured"):
            self.create_violation(
                {
                    "student_key": self.student_key(),
                    "course_key": course_key,
                    "date": "2026-01-02",
                    "year_level": "3rd Year",
                    "violation_type": "Invalid year level",
                    "violation_class": "A",
                }
            )

    def test_v5_course_schema_migrates_with_unconfigured_year_levels(self) -> None:
        self.initialize_store()
        course_key = database.save_course(self.folder, "Sample program")
        course_path = self.folder / "courses.csv"
        course = database.get_course(self.folder, course_key)
        with course_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.COURSE_FIELDS_V5)
            writer.writeheader()
            writer.writerow(
                {field: course[field] for field in database.COURSE_FIELDS_V5}
            )
        (self.folder / ".store_schema_version").write_text("5\n", encoding="ascii")

        database.initialize_store(self.folder)

        migrated = database.get_course(self.folder, course_key)
        self.assertEqual(database.get_course_year_levels(migrated), [])
        self.assertEqual(
            (self.folder / ".store_schema_version").read_text(encoding="ascii").strip(),
            database.STORE_SCHEMA_VERSION,
        )

    def test_v4_store_migration_preserves_links_and_adds_blank_new_fields(self) -> None:
        self.initialize_store()
        self.add_student()
        student_key = self.student_key()
        record_id = self.create_violation(
            {
                "student_key": student_key,
                "date": "2026-01-02",
                "violation_type": "Prior record",
                "subject_teacher": "Prior teacher",
                "noted_by": "Prior user",
            }
        )
        student_path = self.folder / "students.csv"
        students = database._read_store(self.folder, "students")
        with student_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.STUDENT_FIELDS_V4)
            writer.writeheader()
            writer.writerows(
                {field: row[field] for field in database.STUDENT_FIELDS_V4}
                for row in students
            )
        violation_path = self.folder / "violations.csv"
        violations = database._read_store(self.folder, "violations")
        with violation_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.VIOLATION_FIELDS_V4)
            writer.writeheader()
            writer.writerows(
                {
                    field: row.get(field, "")
                    for field in database.VIOLATION_FIELDS_V4
                }
                for row in violations
            )
        (self.folder / ".store_schema_version").write_text("4\n", encoding="ascii")

        database.initialize_store(self.folder)

        student = database.get_student_by_key(self.folder, student_key)
        violation = database.list_violations(self.folder, student_key)[0]
        self.assertEqual(student["contact_number"], "")
        self.assertEqual(violation["record_id"], record_id)
        self.assertEqual(violation["subject_teacher"], "")
        self.assertEqual(violation["noted_by"], "")
        self.assertTrue(database.authenticate(self.folder, "not-yet-created", "x" * 12) is None)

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

    def test_schema_v7_migration_removes_attachment_storage_and_preserves_other_tables(self) -> None:
        self.initialize_store()
        attachment_table = self.folder / "attachments.csv"
        attachment_table.write_text("legacy attachment table", encoding="utf-8")
        attachment_folder = self.folder / "attachments"
        attachment_folder.mkdir()
        (attachment_folder / "legacy.pdf").write_bytes(b"legacy file")
        protected_files = {
            filename: (self.folder / filename).read_bytes()
            for filename, _ in database.STORE_FILES.values()
            if filename != "violations.csv"
        }
        unrelated_files = {
            path.name: path.read_bytes()
            for path in self.folder.glob("*.csv")
            if path.name not in {"attachments.csv", "violations.csv"}
        }
        (self.folder / ".store_schema_version").write_text("7\n", encoding="ascii")

        database.initialize_store(self.folder)

        self.assertFalse(attachment_table.exists())
        self.assertFalse(attachment_folder.exists())
        self.assertEqual(
            (self.folder / ".store_schema_version").read_text(encoding="ascii"),
            f'{database.STORE_SCHEMA_VERSION}\n',
        )
        for filename, expected in protected_files.items():
            self.assertEqual((self.folder / filename).read_bytes(), expected)
        for filename, expected in unrelated_files.items():
            self.assertEqual((self.folder / filename).read_bytes(), expected)

    def test_schema_v8_migration_drops_tracking_fields_and_preserves_violation_data(self) -> None:
        self.initialize_store()
        self.add_student()
        record_id = self.create_violation(
            {
                "student_key": self.student_key(),
                "date": "2026-01-02",
                "violation_type": "Historical record",
                "violation_class": "Minor",
                "course_of_action": "Staff-entered sanction",
            }
        )
        current_path = self.folder / "violations.csv"
        with current_path.open(encoding="utf-8-sig", newline="") as source:
            record = next(csv.DictReader(source))
        record.update(
            {
                "punishment_status": "Finished",
                "punishment_assigned_date": "2026-01-03",
                "punishment_expected_completion_date": "2026-01-10",
                "punishment_completion_reported_date": "2026-01-09",
            }
        )
        with current_path.open("w", encoding="utf-8-sig", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=database.VIOLATION_FIELDS_V8)
            writer.writeheader()
            writer.writerow(
                {field: record.get(field, "") for field in database.VIOLATION_FIELDS_V8}
            )
        (self.folder / ".store_schema_version").write_text("8\n", encoding="ascii")

        database.initialize_store(self.folder)

        migrated = database.list_violations(self.folder, self.student_key())[0]
        self.assertEqual(migrated["record_id"], record_id)
        self.assertEqual(migrated["course_of_action"], "Staff-entered sanction")
        for field in database.PUNISHMENT_TRACKING_FIELDS:
            self.assertNotIn(field, migrated)
        with current_path.open(encoding="utf-8-sig", newline="") as source:
            self.assertEqual(
                next(csv.reader(source)),
                list(database.VIOLATION_FIELDS),
            )

    def test_backup_restore_round_trip_preserves_related_records(self) -> None:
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
                "course_of_action": "Staff-entered sanction",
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
        backup = database.create_backup(self.folder)
        summary = database.preview_backup(backup)
        saved_tables = {
            filename: (backup / filename).read_bytes()
            for filename, _ in database.STORE_FILES.values()
        }
        saved_schema = (backup / ".store_schema_version").read_bytes()
        self.assertFalse((backup / "attachments").exists())
        self.assertNotIn("attachments", summary)
        database.update_student(
            self.folder,
            student_key,
            {**student, "full_name": "Changed after backup"},
        )
        database.update_violation(
            self.folder, record_id, {"course_of_action": "Changed after backup"}
        )
        safety_backup = database.restore_backup(self.folder, backup)

        self.assertTrue((safety_backup / "students.csv").is_file())
        self.assertEqual(summary["students"], 1)
        self.assertEqual(summary["calendar_periods"], 1)
        self.assertEqual(summary["violations"], 1)
        self.assertEqual(summary["clearance_history"], 1)
        self.assertEqual(summary["clearance_reviews"], 1)
        self.assertGreater(summary["edit_history"], 0)
        for filename, expected in saved_tables.items():
            self.assertEqual((self.folder / filename).read_bytes(), expected)
        self.assertEqual(
            (self.folder / ".store_schema_version").read_bytes(),
            saved_schema,
        )
        restored_student = database.get_student_by_key(self.folder, student_key)
        restored_violation = database.list_violations(self.folder, student_key)[0]
        self.assertEqual(restored_student["full_name"], "Ada")
        self.assertEqual(restored_violation["course_of_action"], "Staff-entered sanction")
        self.assertNotIn("punishment_status", restored_violation)

    def test_backup_preview_rejects_incomplete_folder_without_touching_live_store(self) -> None:
        self.initialize_store()
        self.add_student()
        backup = database.create_backup(self.folder)
        (backup / "violations.csv").unlink()
        students_before = (self.folder / "students.csv").read_bytes()

        with self.assertRaisesRegex(database.ImportValidationError, "missing violations.csv"):
            database.preview_backup(backup)

        self.assertEqual((self.folder / "students.csv").read_bytes(), students_before)

    def test_store_encryption_protects_account_and_student_data(self) -> None:
        self.initialize_store()
        self.add_student()
        database.create_initial_admin(
            self.folder,
            "Admin User",
            "admin",
            "password123",
        )
        pre_encryption_backup = database.create_backup(self.folder)

        with (
            patch(
                "database.data_protection.protect_key_for_current_windows_user",
                side_effect=lambda key: key,
            ),
            patch(
                "database.data_protection.unprotect_key_for_current_windows_user",
                side_effect=lambda key: key,
            ),
        ):
            master_key = database.enable_store_encryption(self.folder)
            self.addCleanup(database.clear_store_encryption_key)

            self.assertEqual(
                (pre_encryption_backup / database.BACKUP_ENCRYPTION_FILE).read_bytes(),
                database._BACKUP_ENCRYPTION_MARKER,
            )
            self.assertTrue(
                (pre_encryption_backup / "accounts.csv")
                .read_bytes()
                .startswith(b"OSAENC1\x00")
            )
            self.assertEqual(database.preview_backup(pre_encryption_backup)["students"], 1)

            students_csv = (self.folder / "students.csv").read_text(encoding="utf-8")
            accounts_file = (self.folder / "accounts.csv").read_bytes()
            audit_file = (self.folder / "edit_history.csv").read_bytes()
            legacy_file = (self.folder / "student_violations.csv").read_bytes()
            self.assertNotIn("1001", students_csv)
            self.assertTrue(accounts_file.startswith(b"OSAENC1\x00"))
            self.assertTrue(audit_file.startswith(b"OSAENC1\x00"))
            self.assertTrue(legacy_file.startswith(b"OSAENC1\x00"))
            self.assertEqual(database.get_student(self.folder, "1001")["full_name"], "Ada")
            self.assertIsNotNone(
                database.authenticate(self.folder, "admin", "password123")
            )

            database.clear_store_encryption_key()
            with self.assertRaisesRegex(ValueError, "master key"):
                database.unlock_store_encryption(
                    self.folder,
                    database.data_protection.encode_master_key(
                        database.data_protection.new_master_key()
                    ),
                )
            database.unlock_store_encryption(self.folder, master_key)
            self.assertEqual(database.get_student(self.folder, "1001")["full_name"], "Ada")

    def test_interrupted_encryption_migration_can_resume_without_losing_data(self) -> None:
        self.initialize_store()
        self.add_student()

        with (
            patch(
                "database.data_protection.protect_key_for_current_windows_user",
                side_effect=lambda key: key,
            ),
            patch(
                "database.data_protection.unprotect_key_for_current_windows_user",
                side_effect=lambda key: key,
            ),
        ):
            commit_tables = database._commit_tables

            def fail_student_migration(root, updates, **kwargs):
                if "students" in updates:
                    raise OSError("simulated write failure")
                commit_tables(root, updates, **kwargs)

            with patch(
                "database._commit_tables",
                side_effect=fail_student_migration,
            ):
                with self.assertRaisesRegex(OSError, "Could not encrypt"):
                    database.enable_store_encryption(self.folder)

            self.addCleanup(database.clear_store_encryption_key)
            self.assertTrue(database.store_encryption_enabled(self.folder))
            self.assertEqual(
                database._read_store_encryption_config(self.folder)[
                    "migration_complete"
                ],
                False,
            )
            self.assertTrue(database.load_local_store_key(self.folder))
            self.assertEqual(database.get_student(self.folder, "1001")["full_name"], "Ada")
            self.assertTrue(
                database._read_store_encryption_config(self.folder)[
                    "migration_complete"
                ]
            )

    def test_encrypted_backup_protects_contents_and_restores(self) -> None:
        self.initialize_store()
        self.add_student()
        student = database.get_student(self.folder, "1001")
        assert student is not None

        with patch(
            "database.data_protection.protect_key_for_current_windows_user",
            side_effect=lambda key: key,
        ):
            database.enable_store_encryption(self.folder)
            self.addCleanup(database.clear_store_encryption_key)
            backup = database.create_backup(self.folder)
            self.assertEqual(
                (backup / database.BACKUP_ENCRYPTION_FILE).read_bytes(),
                database._BACKUP_ENCRYPTION_MARKER,
            )
            self.assertTrue(
                (backup / "students.csv").read_bytes().startswith(b"OSAENC1\x00")
            )
            summary = database.preview_backup(backup)
            self.assertEqual(summary["students"], 1)
            self.assertNotIn("attachments", summary)
            self.assertFalse((backup / "attachments").exists())

            database.update_student(
                self.folder,
                student["student_key"],
                {**student, "full_name": "Changed"},
            )
            database.restore_backup(self.folder, backup)

        restored_student = database.get_student(self.folder, "1001")
        self.assertIsNotNone(restored_student)
        self.assertEqual(restored_student["full_name"], "Ada")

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

    def test_historical_snapshots_and_course_of_action_are_audited(self) -> None:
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
            {"course_of_action": "Staff-updated action"},
        )
        self.add_student("1001", "Ada Changed")
        persisted = next(
            record for record in database.list_violations(self.folder)
            if record["record_id"] == record_id
        )

        self.assertEqual(persisted["course_of_action"], "Staff-updated action")
        self.assertEqual(persisted["student_surname"], "Example")
        self.assertEqual(persisted["student_first_name"], "Ada")
        self.assertEqual(persisted["course"], "Sample program")
        self.assertEqual(persisted["section"], "A-1")
        self.assertNotIn("punishment_status", persisted)
        self.assertNotIn("punishment_assigned_date", persisted)
        history = database.list_audit_history(self.folder)
        violation_audit = [
            record for record in history
            if record["entity"] == "violation" and record["entity_id"] == record_id
        ]
        self.assertGreaterEqual(len(violation_audit), 2)
        self.assertTrue(
            any('"course_of_action": "Staff-updated action"' in record["after_json"]
                for record in violation_audit)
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
