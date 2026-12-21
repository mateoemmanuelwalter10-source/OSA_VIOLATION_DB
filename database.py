import csv
import hashlib
import hmac
import io
import json
import os
import secrets
import shutil
import subprocess
import tempfile
import uuid
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Iterable, TypedDict

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException

import data_protection


FIELDS = (
    "student_id",
    "student_name",
    "violation_description",
    "date",
    "notes",
)
REQUIRED_FIELDS = FIELDS[:-1]

STUDENT_FIELDS = (
    "student_key",
    "student_id",
    "full_name",
    "first_name",
    "surname",
    "college",
    "program",
    "course_key",
    "section",
    "year_level",
    "notes",
    "rfid_id",
    "contact_number",
)
STUDENT_FIELDS_V2 = (
    "student_key",
    "student_id",
    "full_name",
    "college",
    "program",
    "year_level",
    "notes",
    "rfid_id",
)
LEGACY_STUDENT_FIELDS = (
    "student_id",
    "full_name",
    "college",
    "program",
    "year_level",
    "notes",
)
LEGACY_STUDENT_FIELDS_WITH_RFID = LEGACY_STUDENT_FIELDS + ("rfid_id",)
VIOLATION_FIELDS_V8 = (
    "record_id",
    "student_key",
    "course_key",
    "calendar_period_key",
    "student_surname",
    "student_first_name",
    "course",
    "section",
    "date",
    "school_year",
    "semester",
    "year_level",
    "violation_code",
    "violation_type",
    "violation_class",
    "additional_information",
    "course_of_action",
    "punishment_status",
    "punishment_assigned_date",
    "punishment_expected_completion_date",
    "punishment_completion_reported_date",
    "calendar_missing",
    "notes",
    "legacy_record_id",
    "subject_teacher",
    "noted_by",
)
PUNISHMENT_TRACKING_FIELDS = (
    "punishment_status",
    "punishment_assigned_date",
    "punishment_expected_completion_date",
    "punishment_completion_reported_date",
)
VIOLATION_FIELDS = tuple(
    field for field in VIOLATION_FIELDS_V8
    if field not in PUNISHMENT_TRACKING_FIELDS
)
STUDENT_FIELDS_V4 = STUDENT_FIELDS[:-1]
STUDENT_FIELDS_V5 = STUDENT_FIELDS
VIOLATION_FIELDS_V4 = VIOLATION_FIELDS_V8[:-2]
VIOLATION_FIELDS_V3 = VIOLATION_FIELDS_V4[:18] + VIOLATION_FIELDS_V4[21:]
CLEARANCE_FIELDS = (
    "event_id",
    "student_key",
    "event_type",
    "event_date",
    "term",
    "school_year",
    "notes",
)
CLEARANCE_FIELDS_V3 = CLEARANCE_FIELDS
CLEARANCE_REVIEW_FIELDS = (
    "review_id",
    "student_key",
    "reviewer_name",
    "reviewed_at",
    "review_note",
)
LEGACY_VIOLATION_FIELDS_V2 = (
    "record_id",
    "student_key",
    "date",
    "term",
    "school_year",
    "violation_code",
    "violation_name",
    "selected_class",
    "description",
    "notes",
    "legacy_record_id",
)
LEGACY_VIOLATION_FIELDS = (
    "record_id",
    "student_id",
    "date",
    "term",
    "school_year",
    "violation_code",
    "violation_name",
    "selected_class",
    "description",
    "notes",
    "legacy_record_id",
)
COURSE_FIELDS = ("course_key", "course_name", "archived", "year_levels")
COURSE_FIELDS_V5 = COURSE_FIELDS[:-1]
CALENDAR_PERIOD_FIELDS = (
    "period_key",
    "course_key",
    "school_year",
    "semester",
    "start_date",
    "end_date",
)
LEGACY_CLEARANCE_FIELDS = (
    "event_id",
    "student_id",
    "event_type",
    "event_date",
    "term",
    "school_year",
    "notes",
)
ACCOUNT_FIELDS = (
    "user_id",
    "full_name",
    "username",
    "password_salt",
    "password_hash",
    "iterations",
    "role",
    "created_at",
    "active",
    "must_change_password",
    "recovery_salt",
    "recovery_hash",
)
ACCOUNT_FIELDS_V6 = ACCOUNT_FIELDS[:9]
AUDIT_FIELDS = (
    "history_id",
    "changed_at",
    "action",
    "entity",
    "entity_id",
    "before_json",
    "after_json",
)

STORE_FILES = {
    "students": ("students.csv", STUDENT_FIELDS),
    "courses": ("courses.csv", COURSE_FIELDS),
    "calendar": ("course_calendar.csv", CALENDAR_PERIOD_FIELDS),
    "violations": ("violations.csv", VIOLATION_FIELDS),
    "clearance": ("clearance_history.csv", CLEARANCE_FIELDS),
    "clearance_reviews": ("clearance_reviews.csv", CLEARANCE_REVIEW_FIELDS),
    "audit": ("edit_history.csv", AUDIT_FIELDS),
    "accounts": ("accounts.csv", ACCOUNT_FIELDS),
}

IMPORT_FIELDS = {
    "students": (STUDENT_FIELDS, ("student_id", "full_name")),
    "violations": (
        VIOLATION_FIELDS,
        ("student_key", "course_key", "date", "violation_type"),
    ),
    "clearance": (
        CLEARANCE_FIELDS,
        ("student_key", "event_type", "event_date"),
    ),
}

STORE_SCHEMA_VERSION = "9"
PASSWORD_HASH_ITERATIONS = 600_000
PASSWORD_MIN_LENGTH = 6
STORE_ENCRYPTION_FILE = ".store_encryption.json"
LOCAL_STORE_KEY_FILE = ".store_local_key"
BACKUP_ENCRYPTION_FILE = ".backup_encryption"
_BACKUP_ENCRYPTION_MARKER = b"OSA-BACKUP-ENC-V1"
_ENCRYPTED_TABLES = frozenset({"accounts", "audit"})
_DATA_ENCRYPTION_KEY: bytes | None = None


class ImportValidationError(ValueError):
    """Raised when an import file cannot be used as a violation database."""


class DataIntegrityError(ValueError):
    """Raised when a requested change would leave inconsistent local records."""


class StoreEncryptionConfig(TypedDict):
    version: int
    key_check: str
    migration_complete: bool


def create_database(destination: Path) -> None:
    """Create the initial legacy-compatible CSV marker used by first-run setup."""
    destination = Path(destination)
    if destination.exists():
        raise FileExistsError("A database file already exists.")

    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open("x", encoding="utf-8-sig", newline="") as output:
        csv.writer(output).writerow(FIELDS)
    _restrict_local_access(destination)


def database_exists(root: Path) -> bool:
    root = Path(root)
    return (root / "student_violations.csv").is_file() or (
        root / STORE_FILES["students"][0]
    ).is_file()


def store_encryption_enabled(root: Path) -> bool:
    return (Path(root) / STORE_ENCRYPTION_FILE).is_file()


def load_local_store_key(root: Path) -> bool:
    config = _read_store_encryption_config(root)
    if config is None:
        return False
    local_key_path = Path(root) / LOCAL_STORE_KEY_FILE
    if not local_key_path.is_file():
        return False
    try:
        key = data_protection.unprotect_key_for_current_windows_user(
            local_key_path.read_bytes()
        )
    except (OSError, ValueError):
        return False
    if not hmac.compare_digest(_store_key_check(key), config["key_check"]):
        return False
    global _DATA_ENCRYPTION_KEY
    _DATA_ENCRYPTION_KEY = key
    if not config["migration_complete"]:
        _complete_store_encryption_migration(Path(root))
    return True


def unlock_store_encryption(root: Path, master_key: str) -> None:
    config = _read_store_encryption_config(root)
    if config is None:
        raise DataIntegrityError("This database does not have encryption enabled.")
    key = data_protection.decode_master_key(master_key)
    if not hmac.compare_digest(_store_key_check(key), config["key_check"]):
        raise ValueError("That master key does not unlock this database.")
    _store_local_master_key(Path(root), key)
    global _DATA_ENCRYPTION_KEY
    _DATA_ENCRYPTION_KEY = key
    if not config["migration_complete"]:
        _complete_store_encryption_migration(Path(root))


def enable_store_encryption(root: Path) -> str:
    root = Path(root)
    config_path = root / STORE_ENCRYPTION_FILE
    if config_path.exists():
        raise DataIntegrityError("Database encryption is already configured.")
    key = data_protection.new_master_key()
    config: StoreEncryptionConfig = {
        "version": 1,
        "key_check": _store_key_check(key),
        "migration_complete": False,
    }
    try:
        _store_local_master_key(root, key)
        _write_store_encryption_config(config_path, config)
        global _DATA_ENCRYPTION_KEY
        _DATA_ENCRYPTION_KEY = key
        _complete_store_encryption_migration(root)
    except (OSError, ValueError, ImportValidationError, DataIntegrityError) as error:
        _DATA_ENCRYPTION_KEY = None
        raise OSError(f"Could not encrypt the local account and student data: {error}") from error
    return data_protection.encode_master_key(key)


def clear_store_encryption_key() -> None:
    global _DATA_ENCRYPTION_KEY
    _DATA_ENCRYPTION_KEY = None


def get_local_store_master_key(root: Path) -> str:
    if _DATA_ENCRYPTION_KEY is None and not load_local_store_key(root):
        raise DataIntegrityError("Unlock the local database before accessing its master key.")
    return data_protection.encode_master_key(_require_store_encryption_key())


def _read_store_encryption_config(root: Path) -> StoreEncryptionConfig | None:
    config_path = Path(root) / STORE_ENCRYPTION_FILE
    if not config_path.is_file():
        return None
    try:
        config = json.loads(config_path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as error:
        raise DataIntegrityError("The local encryption settings are unreadable.") from error
    if (
        not isinstance(config, dict)
        or config.get("version") != 1
        or not isinstance(config.get("key_check"), str)
        or not isinstance(config.get("migration_complete"), bool)
    ):
        raise DataIntegrityError("The local encryption settings are invalid.")
    return {
        "version": 1,
        "key_check": config["key_check"],
        "migration_complete": config["migration_complete"],
    }


def _store_key_check(key: bytes) -> str:
    return hmac.new(key, b"OSA local store key check v1", hashlib.sha256).hexdigest()


def _store_local_master_key(root: Path, key: bytes) -> None:
    protected_key = data_protection.protect_key_for_current_windows_user(key)
    local_key_path = Path(root) / LOCAL_STORE_KEY_FILE
    _write_bytes_atomic(local_key_path, protected_key)
    _restrict_local_access(local_key_path)


def _write_store_encryption_config(
    path: Path, config: StoreEncryptionConfig
) -> None:
    encoded = json.dumps(config, sort_keys=True).encode("utf-8")
    _write_bytes_atomic(path, encoded)
    _restrict_local_access(path)


def _complete_store_encryption_migration(root: Path) -> None:
    config = _read_store_encryption_config(root)
    if config is None:
        raise DataIntegrityError("The local encryption settings are missing.")
    key = _require_store_encryption_key()
    for collection in ("accounts", "students", "audit"):
        records = _read_store(root, collection)
        _commit_tables(root, {collection: records})
    legacy = root / "student_violations.csv"
    if legacy.is_file():
        raw_legacy = legacy.read_bytes()
        if not data_protection.is_encrypted_blob(raw_legacy):
            _write_bytes_atomic(
                legacy,
                data_protection.encrypt_blob(
                    key,
                    raw_legacy,
                    b"OSA-store:legacy-student-violations:v1",
                ),
            )
    backup_directory = root / "backups"
    if backup_directory.is_dir():
        for backup in backup_directory.iterdir():
            if backup.is_dir():
                _encrypt_backup_tree(
                    backup,
                    resume=(backup / BACKUP_ENCRYPTION_FILE).is_file(),
                )
    _write_store_encryption_config(
        root / STORE_ENCRYPTION_FILE,
        {**config, "migration_complete": True},
    )


def initialize_store(root: Path) -> None:
    """Create current tables and migrate student-number links to stable UUID keys."""
    root = Path(root)
    root.mkdir(parents=True, exist_ok=True)
    schema_marker = root / ".store_schema_version"
    if schema_marker.exists():
        schema_version = schema_marker.read_text(encoding="ascii").strip()
        if schema_version == "7":
            _remove_attachment_storage(root)
            _write_bytes_atomic(
                schema_marker,
                b"8\n",
            )
            _restrict_local_access(schema_marker)
            schema_version = "8"
        if schema_version == "8":
            _remove_attachment_storage(root)
            violations = _read_raw_store(root, "violations")
            _commit_tables(
                root,
                {
                    "violations": [
                        {field: row.get(field, "") for field in VIOLATION_FIELDS}
                        for row in violations
                    ]
                },
            )
            _write_bytes_atomic(
                schema_marker,
                f"{STORE_SCHEMA_VERSION}\n".encode("ascii"),
            )
            _secure_store(root)
            return
        if schema_version == STORE_SCHEMA_VERSION:
            _remove_attachment_storage(root)
            _ensure_store_files(root)
            _secure_store(root)
            return

    old_students = _read_raw_store(root, "students")
    old_courses = _read_raw_store(root, "courses")
    old_calendar = _read_raw_store(root, "calendar")
    old_violations = _read_raw_store(root, "violations")
    old_clearance = _read_raw_store(root, "clearance")
    old_clearance_reviews = _read_raw_store(root, "clearance_reviews")
    old_accounts = _read_raw_store(root, "accounts")
    legacy_path = root / "student_violations.csv"
    legacy_records = load_records(legacy_path) if legacy_path.is_file() else []

    migrated_courses: list[dict[str, str]] = []
    courses_by_key: dict[str, dict[str, str]] = {}
    courses_by_name: dict[str, dict[str, str]] = {}
    for old in old_courses:
        course_key = old.get("course_key", "").strip() or str(uuid.uuid4())
        course_name = old.get("course_name", "").strip()
        if not course_name or course_key in courses_by_key:
            raise DataIntegrityError("A course has a missing name or duplicate internal key.")
        name_key = course_name.casefold()
        if name_key in courses_by_name:
            raise DataIntegrityError(f"Course name {course_name} is duplicated.")
        course = {
            "course_key": course_key,
            "course_name": course_name,
            "archived": old.get("archived", "").strip() or "0",
            "year_levels": old.get("year_levels", "").strip(),
        }
        courses_by_key[course_key] = course
        courses_by_name[name_key] = course
        migrated_courses.append(course)

    def get_or_create_course(course_name: str) -> dict[str, str]:
        existing = courses_by_name.get(course_name.casefold())
        if existing is not None:
            return existing
        course = {
            "course_key": str(uuid.uuid4()),
            "course_name": course_name,
            "archived": "0",
            "year_levels": "",
        }
        courses_by_key[course["course_key"]] = course
        courses_by_name[course_name.casefold()] = course
        migrated_courses.append(course)
        return course

    students_by_number: dict[str, dict[str, str]] = {}
    keys_seen: set[str] = set()
    migrated_students: list[dict[str, str]] = []
    for old in old_students:
        student_number = old.get("student_id", "").strip()
        name = old.get("full_name", "").strip()
        if not student_number or not name:
            raise DataIntegrityError(
                "A student row is missing its official student number or name; "
                "student links cannot be migrated safely."
            )
        if student_number in students_by_number:
            raise DataIntegrityError(
                f"Official student number {student_number} appears more than once. "
                "Resolve duplicate student records before migrating violation links."
            )
        student_key = old.get("student_key", "").strip() or str(uuid.uuid4())
        if student_key in keys_seen:
            raise DataIntegrityError(
                f"Internal student key {student_key} is duplicated; migration stopped."
            )
        keys_seen.add(student_key)
        course_key = old.get("course_key", "").strip()
        program = old.get("program", "").strip()
        if course_key and course_key not in courses_by_key:
            raise DataIntegrityError(
                f"Student {student_number} references unknown course key {course_key}."
            )
        if not course_key and program:
            course_key = get_or_create_course(program)["course_key"]
        student = {
            "student_key": student_key,
            "student_id": student_number,
            "full_name": name,
            "first_name": old.get("first_name", "").strip(),
            "surname": old.get("surname", "").strip(),
            "college": old.get("college", "").strip(),
            "program": program,
            "course_key": course_key,
            "section": old.get("section", "").strip(),
            "year_level": old.get("year_level", "").strip(),
            "notes": old.get("notes", "").strip(),
            "rfid_id": old.get("rfid_id", "").strip(),
            "contact_number": old.get("contact_number", "").strip(),
        }
        students_by_number[student_number] = student
        migrated_students.append(student)

    migrated_calendar = [
        {
            "period_key": old.get("period_key", "").strip() or str(uuid.uuid4()),
            "course_key": old.get("course_key", "").strip(),
            "school_year": old.get("school_year", "").strip(),
            "semester": old.get("semester", "").strip(),
            "start_date": old.get("start_date", "").strip(),
            "end_date": old.get("end_date", "").strip(),
        }
        for old in old_calendar
    ]
    _validate_calendar_periods(migrated_calendar, courses_by_key)
    periods_by_key = {period["period_key"]: period for period in migrated_calendar}

    migrated_violations: list[dict[str, str]] = []
    for old in old_violations:
        student_key = old.get("student_key", "").strip()
        if not student_key:
            student_number = old.get("student_id", "").strip()
            student = students_by_number.get(student_number)
            if student is None:
                raise DataIntegrityError(
                    f"Violation record {old.get('record_id', '(unknown)')} references "
                    f"student number {student_number or '(blank)'}, which cannot be matched "
                    "to exactly one student. Correct the student records before migration."
                )
            student_key = student["student_key"]
        elif student_key not in keys_seen:
            raise DataIntegrityError(
                f"Violation record {old.get('record_id', '(unknown)')} references unknown "
                f"internal student key {student_key}; migration stopped."
            )
        course_key = old.get("course_key", "").strip()
        period_key = old.get("calendar_period_key", "").strip()
        if course_key and course_key not in courses_by_key:
            raise DataIntegrityError(
                f"Violation record {old.get('record_id', '(unknown)')} references "
                f"unknown course key {course_key}."
            )
        if period_key and (
            period_key not in periods_by_key
            or periods_by_key[period_key]["course_key"] != course_key
        ):
            raise DataIntegrityError(
                f"Violation record {old.get('record_id', '(unknown)')} references "
                f"an invalid course calendar period {period_key}."
            )
        migrated_violations.append({
            "record_id": old.get("record_id", "").strip() or str(uuid.uuid4()),
            "student_key": student_key,
            "course_key": course_key,
            "calendar_period_key": period_key,
            "student_surname": old.get("student_surname", "").strip(),
            "student_first_name": old.get("student_first_name", "").strip(),
            "course": old.get("course", "").strip(),
            "section": old.get("section", "").strip(),
            "date": old.get("date", "").strip(),
            "school_year": old.get("school_year", "").strip(),
            "semester": old.get("semester", old.get("term", "")).strip(),
            "year_level": old.get("year_level", "").strip(),
            "violation_code": old.get("violation_code", "").strip(),
            "violation_type": old.get("violation_type", old.get("violation_name", "")).strip(),
            "violation_class": old.get("violation_class", old.get("selected_class", "")).strip(),
            "additional_information": old.get(
                "additional_information", old.get("description", "")
            ).strip(),
            "course_of_action": old.get("course_of_action", "").strip(),
            "calendar_missing": old.get("calendar_missing", "").strip(),
            "notes": old.get("notes", "").strip(),
            "legacy_record_id": old.get("legacy_record_id", "").strip(),
            "subject_teacher": old.get("subject_teacher", "").strip(),
            "noted_by": old.get("noted_by", "").strip(),
        })

    for index, record in enumerate(legacy_records, start=1):
        student_number = record["student_id"].strip()
        student_name = record["student_name"].strip()
        if student_number in students_by_number:
            if students_by_number[student_number]["full_name"] != student_name:
                raise DataIntegrityError(
                    "Legacy records use the same student ID for different names. "
                    "Resolve the duplicate before continuing."
                )
        else:
            student = {
                "student_key": str(uuid.uuid4()),
                "student_id": student_number,
                "full_name": student_name,
                "first_name": "",
                "surname": "",
                "college": "",
                "program": "",
                "course_key": "",
                "section": "",
                "year_level": "",
                "notes": "",
                "rfid_id": "",
                "contact_number": "",
            }
            migrated_students.append(student)
            students_by_number[student_number] = student

        # A legacy row is an event, not a unique student; preserve each one.
        student_key = students_by_number[student_number]["student_key"]
        migrated_violations.append(
            {
                "record_id": str(uuid.uuid4()),
                "student_key": student_key,
                "course_key": "",
                "calendar_period_key": "",
                "student_surname": "",
                "student_first_name": "",
                "course": "",
                "section": "",
                "date": record["date"].strip(),
                "school_year": "",
                "semester": "",
                "year_level": "",
                "violation_code": "",
                "violation_type": record["violation_description"].strip(),
                "violation_class": "",
                "additional_information": record["violation_description"].strip(),
                "course_of_action": "",
                "calendar_missing": "",
                "notes": record.get("notes", "").strip(),
                "legacy_record_id": str(index),
                "subject_teacher": "",
                "noted_by": "",
            }
        )

    migrated_clearance = []
    for old in old_clearance:
        student_key = old.get("student_key", "").strip()
        if not student_key:
            student_number = old.get("student_id", "").strip()
            student = students_by_number.get(student_number)
            if student is None:
                raise DataIntegrityError(
                    f"Clearance history record {old.get('event_id', '(unknown)')} references "
                    f"student number {student_number or '(blank)'}, which cannot be matched "
                    "to exactly one student. Correct the student records before migration."
                )
            student_key = student["student_key"]
        elif student_key not in keys_seen and not any(
            student["student_key"] == student_key for student in migrated_students
        ):
            raise DataIntegrityError(
                f"Clearance history record {old.get('event_id', '(unknown)')} references "
                f"unknown internal student key {student_key}; migration stopped."
            )
        migrated_clearance.append(
            {
                "event_id": old.get("event_id", "").strip() or str(uuid.uuid4()),
                "student_key": student_key,
                "event_type": old.get("event_type", "").strip(),
                "event_date": old.get("event_date", "").strip(),
                "term": old.get("term", "").strip(),
                "school_year": old.get("school_year", "").strip(),
                "notes": old.get("notes", "").strip(),
            }
        )

    migrated_clearance_reviews = []
    known_student_keys = {student["student_key"] for student in migrated_students}
    for old in old_clearance_reviews:
        student_key = old.get("student_key", "").strip()
        if student_key not in known_student_keys:
            raise DataIntegrityError(
                f"Clearance review {old.get('review_id', '(unknown)')} references "
                f"unknown internal student key {student_key or '(blank)'}."
            )
        migrated_clearance_reviews.append(
            {
                "review_id": old.get("review_id", "").strip() or str(uuid.uuid4()),
                "student_key": student_key,
                "reviewer_name": old.get("reviewer_name", "").strip(),
                "reviewed_at": old.get("reviewed_at", "").strip(),
                "review_note": old.get("review_note", "").strip(),
            }
        )

    updates = {
        "students": migrated_students,
        "courses": migrated_courses,
        "calendar": migrated_calendar,
        "violations": migrated_violations,
        "clearance": migrated_clearance,
        "clearance_reviews": migrated_clearance_reviews,
        "accounts": [
            {
                **{field: old.get(field, "").strip() for field in ACCOUNT_FIELDS_V6},
                "must_change_password": old.get("must_change_password", "").strip() or "0",
                "recovery_salt": old.get("recovery_salt", "").strip(),
                "recovery_hash": old.get("recovery_hash", "").strip(),
            }
            for old in old_accounts
        ],
    }
    _commit_tables(root, updates)
    _ensure_store_files(root)
    _remove_attachment_storage(root)
    schema_marker.write_text(f"{STORE_SCHEMA_VERSION}\n", encoding="ascii")
    _secure_store(root)


def import_database(
    source: Path,
    destination: Path,
    *,
    expected_fingerprint: str | None = None,
) -> int:
    """Import the first-run legacy CSV/Excel format into its local CSV marker."""
    if expected_fingerprint and _file_fingerprint(source) != expected_fingerprint:
        raise ImportValidationError("The selected file changed after preview; preview it again.")
    records = _read_import(source)
    if expected_fingerprint and _file_fingerprint(source) != expected_fingerprint:
        raise ImportValidationError("The selected file changed during import; no rows were saved.")
    _write_csv_atomic(Path(destination), FIELDS, records)
    return len(records)


def preview_legacy_import(source: Path) -> dict[str, object]:
    fingerprint = _file_fingerprint(source)
    rows = _read_import_rows(source)
    if _file_fingerprint(source) != fingerprint:
        raise ImportValidationError("The selected file changed while it was being previewed.")
    if not rows:
        raise ImportValidationError("The file is empty.")
    headers = [
        str(value).strip().lower() if value is not None else ""
        for value in rows[0]
    ]
    errors: list[str] = []
    warnings: list[str] = []
    if any(not header for header in headers):
        errors.append("Every column in the header row must have a name.")
    duplicates = _duplicate_values(headers)
    if duplicates:
        errors.append("Duplicate column names: " + ", ".join(duplicates))
    missing_columns = [field for field in REQUIRED_FIELDS if field not in headers]
    if missing_columns:
        errors.append("Missing required columns: " + ", ".join(missing_columns))

    records: list[dict[str, str]] = []
    for row_number, values in enumerate(rows[1:], start=2):
        if not any(_cell_text(value).strip() for value in values):
            continue
        mapped = {
            header: _cell_text(values[index]).strip() if index < len(values) else ""
            for index, header in enumerate(headers)
        }
        record = {field: mapped.get(field, "") for field in FIELDS}
        records.append(record)
        missing_values = [field for field in REQUIRED_FIELDS if not record[field]]
        if missing_values:
            errors.append(
                f"Row {row_number} is incomplete; missing values for "
                + ", ".join(missing_values)
                + "."
            )
    if not records:
        errors.append("The file has no records to import.")

    names_by_number: dict[str, set[str]] = {}
    for row in records:
        names_by_number.setdefault(row["student_id"], set()).add(row["student_name"])
    conflicting_numbers = sorted(
        number for number, names in names_by_number.items() if len(names) > 1
    )
    if conflicting_numbers:
        errors.append(
            "Official student numbers are associated with multiple names: "
            + ", ".join(conflicting_numbers)
        )
    repeated_numbers = _duplicate_values(
        row["student_id"] for row in records if row["student_id"]
    )
    if repeated_numbers and not conflicting_numbers:
        warnings.append(
            "Repeated official student numbers represent separate violation entries; "
            "the student profile will be matched by that number."
        )
    if not errors:
        try:
            _read_import(source)
        except ImportValidationError as error:
            errors.append(str(error))
    if _file_fingerprint(source) != fingerprint:
        raise ImportValidationError("The selected file changed while it was being previewed.")
    return {
        "row_count": len(records),
        "headers": headers,
        "display_fields": [
            field for field in FIELDS if field in headers
        ][:8],
        "sample_rows": records[:100],
        "warnings": warnings,
        "errors": errors,
        "source_fingerprint": fingerprint,
    }


def load_records(database_path: Path) -> list[dict[str, str]]:
    """Read the first-run legacy-compatible CSV file."""
    return _read_import(Path(database_path), allow_empty_records=True)


def append_record(database_path: Path, record: dict[str, str]) -> None:
    """Append one complete legacy violation record to a CSV."""
    missing = [field for field in REQUIRED_FIELDS if not record.get(field, "").strip()]
    if missing:
        raise ValueError("Student ID, student name, violation description, and date are required.")

    with Path(database_path).open("a", encoding="utf-8", newline="") as output:
        csv.DictWriter(output, fieldnames=FIELDS).writerow(
            {field: record.get(field, "").strip() for field in FIELDS}
        )


def list_students(root: Path, query: str = "") -> list[dict[str, str]]:
    _require_store(root)
    students = _read_store(root, "students")
    query = query.strip().casefold()
    if query:
        students = [
            student
            for student in students
            if query in student["full_name"].casefold()
        ]
    return sorted(students, key=lambda row: (row["full_name"].casefold(), row["student_id"]))


def get_student(root: Path, student_id: str) -> dict[str, str] | None:
    _require_store(root)
    return next(
        (row for row in _read_store(root, "students") if row["student_id"] == student_id),
        None,
    )


def find_student_by_card(root: Path, card_id: str) -> dict[str, str] | None:
    """Resolve an exact card identifier without conflating it with student number."""
    _require_store(root)
    card_id = card_id.strip()
    if not card_id:
        return None
    matches = [
        row
        for row in _read_store(root, "students")
        if row.get("rfid_id", "").strip() == card_id
    ]
    if len(matches) > 1:
        raise DataIntegrityError(
            "This RFID/card identifier is assigned to multiple student records. "
            "Correct the duplicate before using card lookup."
        )
    return matches[0] if matches else None


def lookup_student_scan(root: Path, scanned_value: str) -> dict[str, str] | None:
    """Resolve a scan as card ID first, then as an exact official student number."""
    scanned_value = scanned_value.strip()
    if not scanned_value:
        return None
    card_match = find_student_by_card(root, scanned_value)
    student_number_match = get_student(root, scanned_value)
    if (
        card_match is not None
        and student_number_match is not None
        and card_match["student_id"] != student_number_match["student_id"]
    ):
        raise DataIntegrityError(
            "This scanned value is both a card ID and another student's official number. "
            "Resolve the conflict before using scan lookup."
        )
    return card_match or student_number_match


def get_student_by_key(root: Path, student_key: str) -> dict[str, str] | None:
    _require_store(root)
    return next(
        (row for row in _read_store(root, "students") if row["student_key"] == student_key),
        None,
    )


def has_accounts(root: Path) -> bool:
    _require_store(root)
    return bool(_read_store(root, "accounts"))


def list_accounts(root: Path) -> list[dict[str, str]]:
    _require_store(root)
    return [
        {
            key: row[key]
            for key in (
                "user_id",
                "full_name",
                "username",
                "role",
                "created_at",
                "active",
                "must_change_password",
            )
        }
        for row in sorted(
            _read_store(root, "accounts"),
            key=lambda item: item["username"].casefold(),
        )
    ]


def create_account(
    root: Path,
    full_name: str,
    username: str,
    password: str,
    *,
    actor_user_id: str | None = None,
    role: str = "staff",
) -> str:
    """Create the initial admin or an account explicitly authorized by an admin."""
    _require_store(root)
    full_name = full_name.strip()
    username = username.strip()
    if not full_name or not username:
        raise ValueError("Full name and username are required.")
    if len(username) < 3:
        raise ValueError("Username must be at least 3 characters.")
    _validate_password(password)
    rows = _read_store(root, "accounts")
    if any(row["username"].casefold() == username.casefold() for row in rows):
        raise DataIntegrityError("That username is already in use.")
    if rows:
        _require_admin(rows, actor_user_id)
        if role not in ("admin", "staff"):
            raise ValueError("Choose the Admin or Staff account role.")
    else:
        if actor_user_id is not None or role != "admin":
            raise DataIntegrityError("The first local account must be the initial administrator.")
        role = "admin"

    salt = secrets.token_bytes(16)
    account = {
        "user_id": str(uuid.uuid4()),
        "full_name": full_name,
        "username": username,
        "password_salt": salt.hex(),
        "password_hash": _password_digest(password, salt, PASSWORD_HASH_ITERATIONS).hex(),
        "iterations": str(PASSWORD_HASH_ITERATIONS),
        "role": role,
        "created_at": _now(),
        "active": "1",
        "must_change_password": "0",
        "recovery_salt": "",
        "recovery_hash": "",
    }
    rows.append(account)
    _commit_tables(
        root,
        {"accounts": rows},
        audit=(
            "create",
            "account",
            account["user_id"],
            None,
            {"full_name": full_name, "username": username, "role": role},
        ),
    )
    return account["user_id"]


def create_initial_admin(
    root: Path, full_name: str, username: str, password: str
) -> tuple[str, str]:
    """Create the first admin and a one-time recovery key shown only to the caller."""
    if has_accounts(root):
        raise DataIntegrityError("The initial administrator has already been created.")
    user_id = create_account(root, full_name, username, password, role="admin")
    recovery_key = rotate_account_recovery_key(
        root, user_id, actor_user_id=user_id
    )
    return user_id, recovery_key


def authenticate(root: Path, username: str, password: str) -> dict[str, str] | None:
    """Verify a local username/password and return only non-secret account fields."""
    _require_store(root)
    row = next(
        (
            account
            for account in _read_store(root, "accounts")
            if account["username"].casefold() == username.strip().casefold()
            and account["active"] == "1"
        ),
        None,
    )
    if row is None:
        salt = b"\0" * 16
        iterations = PASSWORD_HASH_ITERATIONS
        expected = b"\0" * 32
    else:
        try:
            salt = bytes.fromhex(row["password_salt"])
            iterations = int(row["iterations"])
            expected = bytes.fromhex(row["password_hash"])
        except (ValueError, TypeError) as error:
            raise DataIntegrityError(
                "The local account credential file is invalid. Restore a protected backup "
                "or follow your administrator support process."
            ) from error
        if (
            iterations < PASSWORD_HASH_ITERATIONS
            or iterations > 2_000_000
            or len(salt) < 16
            or len(expected) != 32
        ):
            raise DataIntegrityError("The local account credential parameters are invalid.")
    actual = _password_digest(password, salt, iterations)
    if row is None or not hmac.compare_digest(actual, expected):
        return None
    user = {
        key: row[key]
        for key in (
            "user_id",
            "full_name",
            "username",
            "role",
            "created_at",
            "active",
            "must_change_password",
        )
    }
    user["recovery_key_configured"] = "1" if row["recovery_hash"] else "0"
    return user


def reset_account_password(
    root: Path,
    user_id: str,
    new_password: str,
    *,
    actor_user_id: str,
) -> None:
    """Let an authenticated administrator assign a new password without recovering the old one."""
    _require_store(root)
    _validate_password(new_password)
    rows = _read_store(root, "accounts")
    _require_admin(rows, actor_user_id)
    if user_id == actor_user_id:
        raise DataIntegrityError(
            "Administrators reset other users' passwords. Change your own password from the sign-in flow."
        )
    target = next((row for row in rows if row["user_id"] == user_id), None)
    if target is None:
        raise DataIntegrityError("The account to reset was not found.")
    before = {
        "full_name": target["full_name"],
        "username": target["username"],
        "role": target["role"],
    }
    salt = secrets.token_bytes(16)
    target["password_salt"] = salt.hex()
    target["password_hash"] = _password_digest(
        new_password, salt, PASSWORD_HASH_ITERATIONS
    ).hex()
    target["iterations"] = str(PASSWORD_HASH_ITERATIONS)
    target["must_change_password"] = "1"
    _commit_tables(
        root,
        {"accounts": rows},
        audit=(
            "reset_password",
            "account",
            user_id,
            before,
            {**before, "must_change_password": "1"},
        ),
    )


def change_account_password(
    root: Path,
    user_id: str,
    new_password: str,
    *,
    actor_user_id: str,
) -> None:
    """Change a signed-in user's password and clear any temporary-password requirement."""
    _require_store(root)
    _validate_password(new_password)
    if actor_user_id != user_id:
        raise DataIntegrityError("Only account holders may change their own password here.")
    rows = _read_store(root, "accounts")
    target = next((row for row in rows if row["user_id"] == user_id), None)
    if target is None or target["active"] != "1":
        raise DataIntegrityError("The local account was not found or is inactive.")
    before = {
        "full_name": target["full_name"],
        "username": target["username"],
        "role": target["role"],
        "must_change_password": target["must_change_password"],
    }
    salt = secrets.token_bytes(16)
    target["password_salt"] = salt.hex()
    target["password_hash"] = _password_digest(
        new_password, salt, PASSWORD_HASH_ITERATIONS
    ).hex()
    target["iterations"] = str(PASSWORD_HASH_ITERATIONS)
    target["must_change_password"] = "0"
    after = {**before, "must_change_password": "0"}
    _commit_tables(
        root,
        {"accounts": rows},
        audit=("change_password", "account", user_id, before, after),
    )


def set_account_role(
    root: Path,
    user_id: str,
    role: str,
    *,
    actor_user_id: str,
) -> None:
    """Promote or demote an account, preserving at least one active administrator."""
    _require_store(root)
    if role not in ("admin", "staff"):
        raise ValueError("Choose the Admin or Staff account role.")
    rows = _read_store(root, "accounts")
    _require_admin(rows, actor_user_id)
    target = next((row for row in rows if row["user_id"] == user_id), None)
    if target is None or target["active"] != "1":
        raise DataIntegrityError("The account to change was not found or is inactive.")
    if target["role"] == role:
        return
    if target["role"] == "admin" and role != "admin":
        active_admins = sum(
            row["role"] == "admin" and row["active"] == "1" for row in rows
        )
        if active_admins <= 1:
            raise DataIntegrityError(
                "The last active administrator cannot be demoted."
            )
    before = {
        "full_name": target["full_name"],
        "username": target["username"],
        "role": target["role"],
    }
    target["role"] = role
    after = {**before, "role": role}
    _commit_tables(
        root,
        {"accounts": rows},
        audit=("change_role", "account", user_id, before, after),
    )


def rotate_account_recovery_key(
    root: Path, user_id: str, *, actor_user_id: str
) -> str:
    """Replace this administrator's one-time recovery key and return it for secure storage."""
    _require_store(root)
    rows = _read_store(root, "accounts")
    _require_admin(rows, actor_user_id)
    if user_id != actor_user_id:
        raise DataIntegrityError(
            "An administrator may generate a recovery key only for their own account."
        )
    target = next((row for row in rows if row["user_id"] == user_id), None)
    if target is None:
        raise DataIntegrityError("The administrator account was not found.")
    recovery_key = secrets.token_urlsafe(32)
    salt = secrets.token_bytes(16)
    before = {"username": target["username"], "recovery_key_configured": bool(target["recovery_hash"])}
    target["recovery_salt"] = salt.hex()
    target["recovery_hash"] = _password_digest(
        recovery_key, salt, PASSWORD_HASH_ITERATIONS
    ).hex()
    _commit_tables(
        root,
        {"accounts": rows},
        audit=(
            "rotate_recovery_key",
            "account",
            user_id,
            before,
            {"username": target["username"], "recovery_key_configured": True},
        ),
    )
    return recovery_key


def recover_admin_access(
    root: Path, username: str, recovery_key: str, new_password: str
) -> str | None:
    """Consume the matching admin's one-time key, reset its password, and rotate the key."""
    _require_store(root)
    _validate_password(new_password)
    rows = _read_store(root, "accounts")
    target = next(
        (
            row for row in rows
            if row["username"].casefold() == username.strip().casefold()
            and row["role"] == "admin"
            and row["active"] == "1"
        ),
        None,
    )
    try:
        salt = bytes.fromhex(target["recovery_salt"]) if target else b"\0" * 16
        expected = bytes.fromhex(target["recovery_hash"]) if target else b"\0" * 32
    except ValueError as error:
        raise DataIntegrityError("The administrator recovery data is invalid.") from error
    if len(salt) < 16 or len(expected) != 32:
        actual = _password_digest(recovery_key, b"\0" * 16, PASSWORD_HASH_ITERATIONS)
        hmac.compare_digest(actual, b"\0" * 32)
        return None
    actual = _password_digest(recovery_key, salt, PASSWORD_HASH_ITERATIONS)
    if not hmac.compare_digest(actual, expected):
        return None

    before = {
        "full_name": target["full_name"],
        "username": target["username"],
        "role": target["role"],
        "recovery_key_configured": True,
    }
    password_salt = secrets.token_bytes(16)
    target["password_salt"] = password_salt.hex()
    target["password_hash"] = _password_digest(
        new_password, password_salt, PASSWORD_HASH_ITERATIONS
    ).hex()
    target["iterations"] = str(PASSWORD_HASH_ITERATIONS)
    target["must_change_password"] = "0"
    new_recovery_key = secrets.token_urlsafe(32)
    recovery_salt = secrets.token_bytes(16)
    target["recovery_salt"] = recovery_salt.hex()
    target["recovery_hash"] = _password_digest(
        new_recovery_key, recovery_salt, PASSWORD_HASH_ITERATIONS
    ).hex()
    _commit_tables(
        root,
        {"accounts": rows},
        audit=(
            "recover_admin",
            "account",
            target["user_id"],
            before,
            {**before, "recovery_key_configured": True},
        ),
    )
    return new_recovery_key


def _validate_password(password: str) -> None:
    if len(password) < PASSWORD_MIN_LENGTH:
        raise ValueError(
            f"Password must contain at least {PASSWORD_MIN_LENGTH} characters."
        )


def _password_digest(password: str, salt: bytes, iterations: int) -> bytes:
    return hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), salt, iterations, dklen=32
    )


def _require_admin(accounts: list[dict[str, str]], user_id: str | None) -> None:
    actor = next(
        (
            row for row in accounts
            if user_id and row["user_id"] == user_id and row["active"] == "1"
        ),
        None,
    )
    if actor is None or actor["role"] != "admin":
        raise DataIntegrityError("Only a signed-in administrator may manage local accounts.")


def list_courses(root: Path, *, include_archived: bool = True) -> list[dict[str, str]]:
    _require_store(root)
    courses = _read_store(root, "courses")
    if not include_archived:
        courses = [course for course in courses if course["archived"] != "1"]
    return sorted(courses, key=lambda row: row["course_name"].casefold())


def get_course(root: Path, course_key: str) -> dict[str, str] | None:
    _require_store(root)
    return next(
        (course for course in _read_store(root, "courses") if course["course_key"] == course_key),
        None,
    )


def save_course(
    root: Path,
    course_name: str,
    *,
    course_key: str = "",
    year_levels: str | Iterable[str] | None = None,
) -> str:
    _require_store(root)
    course_name = course_name.strip()
    if not course_name:
        raise ValueError("Course name is required.")
    courses = _read_store(root, "courses")
    existing = next(
        (course for course in courses if course["course_key"] == course_key),
        None,
    )
    duplicate = next(
        (
            course for course in courses
            if course["course_name"].casefold() == course_name.casefold()
            and course["course_key"] != course_key
        ),
        None,
    )
    if duplicate is not None:
        raise DataIntegrityError("A course with that name already exists.")
    if year_levels is None:
        configured_levels = (
            get_course_year_levels(existing) if existing else []
        )
    elif isinstance(year_levels, str):
        configured_levels = [
            item.strip()
            for item in year_levels.replace("\r", "\n").replace("\n", ",").split(",")
            if item.strip()
        ]
    else:
        configured_levels = [str(item).strip() for item in year_levels if str(item).strip()]
    normalized_levels: list[str] = []
    seen_levels: set[str] = set()
    for level in configured_levels:
        if level.casefold() not in seen_levels:
            normalized_levels.append(level)
            seen_levels.add(level.casefold())
    course = {
        "course_key": course_key or str(uuid.uuid4()),
        "course_name": course_name,
        "archived": existing["archived"] if existing else "0",
        "year_levels": json.dumps(normalized_levels, ensure_ascii=False),
    }
    if existing is None:
        courses.append(course)
        action, before = "create", None
    else:
        courses[courses.index(existing)] = course
        action, before = "update", existing
    _commit_tables(
        root,
        {"courses": courses},
        audit=("course_" + action, "course", course["course_key"], before, course),
    )
    return course["course_key"]


def get_course_year_levels(course: dict[str, str] | None) -> list[str]:
    if course is None:
        return []
    raw = course.get("year_levels", "").strip()
    if not raw:
        return []
    try:
        decoded = json.loads(raw)
    except json.JSONDecodeError:
        decoded = raw.replace("|", ",").split(",")
    if not isinstance(decoded, list):
        return []
    return [str(level).strip() for level in decoded if str(level).strip()]


def archive_course(root: Path, course_key: str, archived: bool = True) -> None:
    _require_store(root)
    courses = _read_store(root, "courses")
    existing = next((course for course in courses if course["course_key"] == course_key), None)
    if existing is None:
        raise DataIntegrityError("Course was not found.")
    updated = {**existing, "archived": "1" if archived else "0"}
    courses[courses.index(existing)] = updated
    _commit_tables(
        root,
        {"courses": courses},
        audit=("archive" if archived else "restore", "course", course_key, existing, updated),
    )


def list_course_periods(
    root: Path,
    course_key: str,
    *,
    school_year: str | None = None,
) -> list[dict[str, str]]:
    _require_store(root)
    rows = [
        row for row in _read_store(root, "calendar")
        if row["course_key"] == course_key
        and (school_year is None or row["school_year"] == school_year)
    ]
    return sorted(rows, key=lambda row: (row["school_year"], row["start_date"], row["semester"]))


def list_course_years(root: Path, course_key: str) -> list[dict[str, object]]:
    years: dict[str, list[dict[str, str]]] = {}
    for period in list_course_periods(root, course_key):
        years.setdefault(period["school_year"], []).append(period)
    return [
        {
            "school_year": school_year,
            "semester_count": len(periods),
            "periods": periods,
        }
        for school_year, periods in sorted(years.items())
    ]


def save_course_year(
    root: Path,
    course_key: str,
    school_year: str,
    periods: list[dict[str, str]],
) -> None:
    _require_store(root)
    course = get_course(root, course_key)
    if course is None:
        raise DataIntegrityError("Select an existing course before configuring its calendar.")
    school_year = school_year.strip()
    if not school_year:
        raise ValueError("School year is required.")
    current = _read_store(root, "calendar")
    existing = [
        period for period in current
        if period["course_key"] == course_key and period["school_year"] == school_year
    ]
    existing_by_key = {period["period_key"]: period for period in existing}
    violation_rows = _read_store(root, "violations")
    referenced_keys = {
        row["calendar_period_key"] for row in violation_rows if row["calendar_period_key"]
    }
    normalized: list[dict[str, str]] = []
    seen_keys: set[str] = set()
    for item in periods:
        semester = item.get("semester", "").strip()
        start_date = item.get("start_date", "").strip()
        end_date = item.get("end_date", "").strip()
        if not semester:
            raise ValueError("Every semester needs a label.")
        try:
            start = date.fromisoformat(start_date)
            end = date.fromisoformat(end_date)
        except ValueError as error:
            raise ValueError("Enter valid semester dates in YYYY-MM-DD format.") from error
        if start > end:
            raise ValueError("A semester start date must be on or before its end date.")
        key = item.get("period_key", "").strip()
        previous = existing_by_key.get(key) if key else None
        if key and previous is None and any(row["period_key"] == key for row in current):
            raise DataIntegrityError("A calendar period cannot be moved between school years or courses.")
        key = key or str(uuid.uuid4())
        if key in seen_keys:
            raise ValueError("A semester was included more than once.")
        seen_keys.add(key)
        entry = {
            "period_key": key,
            "course_key": course_key,
            "school_year": school_year,
            "semester": semester,
            "start_date": start_date,
            "end_date": end_date,
        }
        if previous is not None and key in referenced_keys and any(
            previous[field] != entry[field]
            for field in ("school_year", "semester", "start_date", "end_date")
        ):
            raise DataIntegrityError(
                f"{previous['semester']} is linked to historical violations and cannot be changed."
            )
        normalized.append(entry)
    missing_references = referenced_keys.intersection(
        period["period_key"] for period in existing
    ) - seen_keys
    if missing_references:
        raise DataIntegrityError(
            "A semester linked to historical violations cannot be removed; archive the course instead."
        )
    if not normalized:
        raise ValueError("Configure at least one semester.")
    other_periods = [
        period for period in current
        if not (period["course_key"] == course_key and period["school_year"] == school_year)
    ]
    combined = other_periods + normalized
    _validate_calendar_periods(combined, {row["course_key"]: row for row in _read_store(root, "courses")})
    new_calendar = other_periods + normalized
    _commit_tables(
        root,
        {"calendar": new_calendar},
        audit=(
            "configure",
            "course_calendar",
            f"{course_key}:{school_year}",
            {period["period_key"]: period for period in existing},
            {period["period_key"]: period for period in normalized},
        ),
    )


def find_calendar_period(
    root: Path, course_key: str, incident_date: str
) -> dict[str, str] | None:
    try:
        incident = date.fromisoformat(incident_date)
    except ValueError as error:
        raise ValueError("Incident date must be a valid YYYY-MM-DD date.") from error
    matches = []
    for period in list_course_periods(root, course_key):
        start = date.fromisoformat(period["start_date"])
        end = date.fromisoformat(period["end_date"])
        if start <= incident <= end:
            matches.append(period)
    if len(matches) > 1:
        raise DataIntegrityError(
            "This course has overlapping semester date ranges. Fix its calendar before recording an incident."
        )
    return matches[0] if matches else None


def _validate_calendar_periods(
    periods: list[dict[str, str]],
    courses_by_key: dict[str, dict[str, str]],
) -> None:
    seen_keys: set[str] = set()
    seen_semesters: set[tuple[str, str, str]] = set()
    by_course: dict[str, list[tuple[date, date, str]]] = {}
    for period in periods:
        key = period["period_key"]
        course_key = period["course_key"]
        if key in seen_keys:
            raise DataIntegrityError(f"Duplicate calendar period key {key}.")
        seen_keys.add(key)
        if course_key not in courses_by_key:
            raise DataIntegrityError(f"Calendar period {key} references an unknown course.")
        if not period["school_year"].strip() or not period["semester"].strip():
            raise DataIntegrityError("Calendar periods require a school year and semester label.")
        semester_key = (
            course_key,
            period["school_year"].casefold(),
            period["semester"].casefold(),
        )
        if semester_key in seen_semesters:
            raise DataIntegrityError(
                f"Semester {period['semester']} is duplicated within {period['school_year']}."
            )
        seen_semesters.add(semester_key)
        try:
            start = date.fromisoformat(period["start_date"])
            end = date.fromisoformat(period["end_date"])
        except ValueError as error:
            raise DataIntegrityError(
                f"Calendar period {period['semester']} has an invalid date range."
            ) from error
        if start > end:
            raise DataIntegrityError(
                f"Calendar period {period['semester']} starts after it ends."
            )
        by_course.setdefault(course_key, []).append((start, end, period["semester"]))
    for ranges in by_course.values():
        ranges.sort(key=lambda item: item[0])
        for previous, current in zip(ranges, ranges[1:]):
            if current[0] <= previous[1]:
                raise DataIntegrityError(
                    f"Calendar periods {previous[2]} and {current[2]} overlap."
                )


def save_student(root: Path, record: dict[str, str]) -> str:
    """Create or update a student while preserving its internal relationship key."""
    _require_store(root)
    student_id = record.get("student_id", "").strip()
    full_name = record.get("full_name", "").strip()
    if not student_id or not full_name:
        raise ValueError("Student ID and full name are required.")
    course_key = record.get("course_key", "").strip()
    if course_key:
        course = get_course(root, course_key)
        if course is None:
            raise DataIntegrityError("Select an existing course for this student.")
        configured_levels = get_course_year_levels(course)
    else:
        configured_levels = []

    rows = _read_store(root, "students")
    supplied_key = record.get("student_key", "").strip()
    existing = next(
        (row for row in rows if supplied_key and row["student_key"] == supplied_key),
        None,
    )
    if existing is None:
        existing = next((row for row in rows if row["student_id"] == student_id), None)
    year_level = record.get("year_level", "").strip()
    if (
        year_level
        and configured_levels
        and year_level not in configured_levels
        and (
            existing is None
            or existing.get("course_key", "") != course_key
            or existing.get("year_level", "") != year_level
        )
    ):
        raise DataIntegrityError(
            "Choose a year level configured for the student's course."
        )
    student = {field: record.get(field, "").strip() for field in STUDENT_FIELDS}
    conflicting_number = next(
        (
            row for row in rows
            if row["student_id"] == student_id
            and row["student_key"] != (existing or {}).get("student_key", student.get("student_key", ""))
        ),
        None,
    )
    if conflicting_number is not None:
        raise DataIntegrityError("That official student number already belongs to another student.")
    student["student_key"] = (
        existing["student_key"] if existing is not None
        else student["student_key"] or str(uuid.uuid4())
    )
    rfid_id = student["rfid_id"]
    duplicate = next(
        (
            row
            for row in rows
            if rfid_id
            and (
                row.get("rfid_id", "").strip() == rfid_id
                or row["student_id"] == rfid_id
            )
            and row["student_key"] != student["student_key"]
        ),
        None,
    )
    if duplicate is not None:
        raise DataIntegrityError(
            f"RFID/card identifier is already assigned to or conflicts with student "
            f"{duplicate['student_id']}'s card ID or official student number."
        )
    student_id_conflict = next(
        (
            row
            for row in rows
            if row["student_key"] != student["student_key"]
            and row.get("rfid_id", "").strip() == student_id
        ),
        None,
    )
    if student_id_conflict is not None:
        raise DataIntegrityError(
            f"Student ID conflicts with student {student_id_conflict['student_id']}'s RFID/card identifier."
        )
    if existing is None:
        rows.append(student)
        action = "create"
    else:
        rows[rows.index(existing)] = student
        action = "update"
    _commit_tables(
        root,
        {"students": rows},
        audit=(action, "student", student["student_key"], existing, student),
    )
    return action


def create_student(root: Path, record: dict[str, str]) -> None:
    student_id = record.get("student_id", "").strip()
    if get_student(root, student_id) is not None:
        raise DataIntegrityError("That student ID already exists. Edit the existing student instead.")
    save_student(root, record)


def update_student(root: Path, student_key: str, record: dict[str, str]) -> None:
    existing = get_student_by_key(root, student_key)
    if existing is None:
        raise DataIntegrityError("Student record was not found.")
    updated = {
        **record,
        "student_key": existing["student_key"],
        "student_id": record.get("student_id", existing["student_id"]),
    }
    save_student(root, updated)


def delete_student(root: Path, student_key: str) -> None:
    _require_store(root)
    students = _read_store(root, "students")
    existing = next((row for row in students if row["student_key"] == student_key), None)
    if existing is None:
        raise DataIntegrityError("Student record was not found.")
    if any(row["student_key"] == student_key for row in _read_store(root, "violations")):
        raise DataIntegrityError(
            "This student has violation history and cannot be deleted without removing that history."
        )
    if any(row["student_key"] == student_key for row in _read_store(root, "clearance")):
        raise DataIntegrityError(
            "This student has clearance or graduation history and cannot be deleted."
        )

    students.remove(existing)
    _commit_tables(
        root,
        {"students": students},
        audit=("delete", "student", student_key, existing, None),
    )


def list_violations(root: Path, student_key: str | None = None) -> list[dict[str, str]]:
    _require_store(root)
    rows = _read_store(root, "violations")
    if student_key is not None:
        rows = [row for row in rows if row["student_key"] == student_key]
    return [
        _with_violation_aliases(row)
        for row in sorted(rows, key=lambda row: (row["date"], row["record_id"]), reverse=True)
    ]


def _with_violation_aliases(record: dict[str, str]) -> dict[str, str]:
    return {
        **record,
        "term": record.get("semester", ""),
        "violation_name": record.get("violation_type", ""),
        "selected_class": record.get("violation_class", ""),
        "description": record.get("additional_information", ""),
    }


def _normalize_violation(
    root: Path,
    record: dict[str, str],
    *,
    existing: dict[str, str] | None = None,
    require_course: bool,
) -> dict[str, str]:
    values = dict(existing or {})
    aliases = {
        "semester": "term",
        "violation_type": "violation_name",
        "violation_class": "selected_class",
        "additional_information": "description",
    }
    for field in VIOLATION_FIELDS:
        if field in record:
            values[field] = record[field].strip()
        elif field in aliases and aliases[field] in record:
            values[field] = record.get(aliases[field], "").strip()
        elif field not in values:
            values[field] = ""

    student = get_student_by_key(root, values["student_key"])
    if student is None:
        raise DataIntegrityError("Select an existing student before recording a violation.")
    if not values["date"]:
        raise ValueError("Date is required.")
    try:
        date.fromisoformat(values["date"])
    except ValueError as error:
        raise ValueError("Incident date must be a valid YYYY-MM-DD date.") from error
    course_key = values["course_key"]
    if course_key:
        course = get_course(root, course_key)
        if course is None:
            raise DataIntegrityError("Select an existing course.")
        if not existing:
            values["course"] = values["course"] or course["course_name"]
        if require_course and course["archived"] == "1":
            raise DataIntegrityError("Archived courses cannot be used for new violation entries.")
        configured_levels = get_course_year_levels(course)
        if not existing and configured_levels and values["year_level"] not in configured_levels:
            raise ValueError(
                "Choose a year level configured for the selected course."
            )
    elif require_course:
        raise DataIntegrityError("Select a course before recording a violation.")

    period_key = values["calendar_period_key"]
    if period_key:
        period = next(
            (row for row in _read_store(root, "calendar") if row["period_key"] == period_key),
            None,
        )
        if period is None or period["course_key"] != course_key:
            raise DataIntegrityError("Choose a calendar period configured for the selected course.")
        values["school_year"] = period["school_year"]
        values["semester"] = period["semester"]
        values["calendar_missing"] = ""
    elif require_course and values["calendar_missing"] != "1":
        raise ValueError(
            "No configured semester is selected. Select a course calendar period or confirm the calendar is missing."
        )

    if not existing:
        values["student_surname"] = values["student_surname"] or student.get("surname", "")
        values["student_first_name"] = values["student_first_name"] or student.get("first_name", "")
        values["section"] = values["section"] or student.get("section", "")
        values["year_level"] = values["year_level"] or student.get("year_level", "")
    return {field: values.get(field, "").strip() for field in VIOLATION_FIELDS}


def create_violation(root: Path, record: dict[str, str]) -> str:
    _require_store(root)
    item = _normalize_violation(root, record, require_course=True)
    if not item["violation_type"]:
        raise ValueError("Violation type is required.")
    if not item["violation_class"]:
        raise ValueError("Violation class is required.")
    item["record_id"] = record.get("record_id", "").strip() or str(uuid.uuid4())
    item["legacy_record_id"] = ""
    rows = _read_store(root, "violations")
    rows.append(item)
    _commit_tables(
        root,
        {"violations": rows},
        audit=("create", "violation", item["record_id"], None, item),
    )
    return item["record_id"]


def update_violation(root: Path, record_id: str, changes: dict[str, str]) -> None:
    _require_store(root)
    rows = _read_store(root, "violations")
    existing = next((row for row in rows if row["record_id"] == record_id), None)
    if existing is None:
        raise DataIntegrityError("Violation record was not found.")
    updated = _normalize_violation(
        root,
        changes,
        existing=existing,
        require_course=False,
    )
    updated["record_id"] = existing["record_id"]
    updated["legacy_record_id"] = existing["legacy_record_id"]
    if not updated["violation_type"]:
        raise ValueError("Violation type is required.")
    rows[rows.index(existing)] = updated
    _commit_tables(
        root,
        {"violations": rows},
        audit=("update", "violation", record_id, existing, updated),
    )


def delete_violation(root: Path, record_id: str) -> None:
    _require_store(root)
    rows = _read_store(root, "violations")
    existing = next((row for row in rows if row["record_id"] == record_id), None)
    if existing is None:
        raise DataIntegrityError("Violation record was not found.")
    rows.remove(existing)
    _commit_tables(
        root,
        {"violations": rows},
        audit=("delete", "violation", record_id, existing, None),
    )


def list_clearance_history(
    root: Path, student_key: str | None = None
) -> list[dict[str, str]]:
    _require_store(root)
    rows = _read_store(root, "clearance")
    if student_key is not None:
        rows = [row for row in rows if row["student_key"] == student_key]
    return sorted(rows, key=lambda row: (row["event_date"], row["event_id"]), reverse=True)


def list_clearance_reviews(
    root: Path, student_key: str | None = None
) -> list[dict[str, str]]:
    _require_store(root)
    rows = _read_store(root, "clearance_reviews")
    if student_key is not None:
        rows = [row for row in rows if row["student_key"] == student_key]
    return sorted(rows, key=lambda row: (row["reviewed_at"], row["review_id"]), reverse=True)


def add_clearance_review(root: Path, record: dict[str, str]) -> str:
    _require_store(root)
    student_key = record.get("student_key", "").strip()
    if get_student_by_key(root, student_key) is None:
        raise DataIntegrityError("Select an existing student.")
    reviewer_name = record.get("reviewer_name", "").strip()
    if not reviewer_name:
        raise ValueError("Reviewer name or identity is required.")
    reviewed_at = record.get("reviewed_at", "").strip()
    try:
        datetime.fromisoformat(reviewed_at)
    except ValueError as error:
        raise ValueError("Review date and time must be a valid ISO date-time.") from error
    if "T" not in reviewed_at and " " not in reviewed_at:
        raise ValueError("Review date and time must include both a date and a time.")
    item = {
        "review_id": str(uuid.uuid4()),
        "student_key": student_key,
        "reviewer_name": reviewer_name,
        "reviewed_at": reviewed_at,
        "review_note": record.get("review_note", "").strip(),
    }
    rows = _read_store(root, "clearance_reviews")
    rows.append(item)
    _commit_tables(
        root,
        {"clearance_reviews": rows},
        audit=("create", "clearance_review", item["review_id"], None, item),
    )
    return item["review_id"]


def add_clearance_history(root: Path, record: dict[str, str]) -> str:
    _require_store(root)
    student_key = record.get("student_key", "").strip()
    if get_student_by_key(root, student_key) is None:
        raise DataIntegrityError("Select an existing student.")
    event_type = record.get("event_type", "").strip()
    if event_type not in ("Clearance", "Graduation"):
        raise ValueError("Choose Clearance or Graduation for the history entry.")
    if not record.get("event_date", "").strip():
        raise ValueError("Event date is required.")
    item = {
        field: record.get(field, "").strip()
        for field in CLEARANCE_FIELDS
        if field != "event_id"
    }
    item["event_id"] = str(uuid.uuid4())
    rows = _read_store(root, "clearance")
    rows.append(item)
    _commit_tables(
        root,
        {"clearance": rows},
        audit=("create", "clearance_history", item["event_id"], None, item),
    )
    return item["event_id"]


def list_audit_history(root: Path) -> list[dict[str, str]]:
    _require_store(root)
    return sorted(
        _read_store(root, "audit"),
        key=lambda row: row["changed_at"],
        reverse=True,
    )


def profile_counts(root: Path, student_key: str) -> dict[str, dict[str, int]]:
    """Return descriptive counts only; these do not determine policy outcomes."""
    records = list_violations(root, student_key)
    groups: dict[str, dict[str, int]] = {
        "class": {},
        "semester": {},
        "school_year": {},
    }
    for record in records:
        for group, field in (
            ("class", "violation_class"),
            ("semester", "semester"),
            ("school_year", "school_year"),
        ):
            value = record.get(field, "").strip() or "Not specified"
            groups[group][value] = groups[group].get(value, 0) + 1
    return groups


def dashboard_counts(root: Path) -> dict[str, int]:
    _require_store(root)
    students = _read_store(root, "students")
    violations = _read_store(root, "violations")
    return {
        "students": len(students),
        "violations": len(violations),
        "clearance_history": len(_read_store(root, "clearance")),
    }


def create_backup(root: Path) -> Path:
    _require_store(root)
    root = Path(root)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    target = root / "backups" / f"backup-{stamp}"
    target.mkdir(parents=True, exist_ok=False)
    try:
        _restrict_local_access(target, directory=True)
        for filename, _ in STORE_FILES.values():
            shutil.copy2(root / filename, target / filename)
            _restrict_local_access(target / filename)
        shutil.copy2(root / ".store_schema_version", target / ".store_schema_version")
        _restrict_local_access(target / ".store_schema_version")
        legacy = root / "student_violations.csv"
        if legacy.exists():
            shutil.copy2(legacy, target / legacy.name)
            _restrict_local_access(target / legacy.name)
        config = _read_store_encryption_config(root)
        if config is not None:
            if not config["migration_complete"]:
                raise DataIntegrityError("Database encryption is not fully configured.")
            _encrypt_backup_tree(target)
    except (OSError, ValueError):
        shutil.rmtree(target)
        raise
    return target


def preview_backup(source: Path) -> dict[str, int]:
    staging = _prepare_backup_stage(source)
    try:
        return _backup_summary(staging)
    finally:
        shutil.rmtree(staging)


def restore_backup(root: Path, source: Path) -> Path:
    _require_store(root)
    root = Path(root).resolve()
    source = Path(source).resolve()
    if source == root:
        raise ImportValidationError("Choose a backup folder, not the live database folder.")
    staging = _prepare_backup_stage(source, parent=root.parent)
    safety_backup: Path | None = None
    try:
        if not (source / "accounts.csv").is_file():
            shutil.copy2(root / "accounts.csv", staging / "accounts.csv")
        safety_backup = create_backup(root)
        try:
            _install_backup_stage(root, staging)
        except (OSError, ImportValidationError, DataIntegrityError, ValueError) as error:
            try:
                safety_stage = _prepare_backup_stage(safety_backup, parent=root.parent)
                try:
                    _install_backup_stage(root, safety_stage)
                finally:
                    shutil.rmtree(safety_stage)
            except (OSError, ValueError, ImportValidationError) as rollback_error:
                raise OSError(
                    f"Restore failed ({error}); rollback from {safety_backup} also failed "
                    f"({rollback_error})."
                ) from error
            raise
        return safety_backup
    finally:
        shutil.rmtree(staging)


def _prepare_backup_stage(source: Path, *, parent: Path | None = None) -> Path:
    source = Path(source).resolve()
    if not source.is_dir():
        raise ImportValidationError("Choose a backup folder.")
    if parent is not None and source == parent:
        raise ImportValidationError("Choose a backup folder, not the database's parent folder.")
    staging = Path(tempfile.mkdtemp(prefix="osa-restore-", dir=parent))
    _restrict_local_access(staging, directory=True)
    try:
        encrypted = (source / BACKUP_ENCRYPTION_FILE).is_file()
        if encrypted and (source / BACKUP_ENCRYPTION_FILE).read_bytes() != _BACKUP_ENCRYPTION_MARKER:
            raise ImportValidationError("This backup has an unrecognized encryption format.")
        for collection, (filename, _) in STORE_FILES.items():
            path = source / filename
            if not path.is_file():
                if collection in ("clearance_reviews", "accounts"):
                    continue
                raise ImportValidationError(
                    f"This backup is missing {filename}; no data were restored."
                )
            _copy_backup_file(path, staging / filename, filename, encrypted)

        marker = source / ".store_schema_version"
        if marker.is_file():
            _copy_backup_file(marker, staging / marker.name, marker.name, encrypted)
        legacy = source / "student_violations.csv"
        if legacy.is_file():
            _copy_backup_file(
                legacy,
                staging / ".legacy_source",
                legacy.name,
                encrypted,
            )
            legacy_copy = staging / ".legacy_source"
            legacy_contents = legacy_copy.read_bytes()
            if data_protection.is_encrypted_blob(legacy_contents):
                legacy_copy.write_bytes(
                    data_protection.decrypt_blob(
                        _require_store_encryption_key(),
                        legacy_contents,
                        b"OSA-store:legacy-student-violations:v1",
                    )
                )
        initialize_store(staging)
        legacy_staging = staging / ".legacy_source"
        if legacy_staging.is_file():
            shutil.copy2(legacy_staging, staging / "student_violations.csv")
            legacy_staging.unlink()
        _validate_store_snapshot(staging)
        return staging
    except (OSError, ImportValidationError, DataIntegrityError, ValueError):
        shutil.rmtree(staging)
        raise


def _backup_associated_data(relative_path: str) -> bytes:
    normalized_path = relative_path.replace("\\", "/")
    return f"OSA-backup:v1:{normalized_path}".encode("utf-8")


def _encrypt_backup_tree(root: Path, *, resume: bool = False) -> None:
    key = _require_store_encryption_key()
    marker = root / BACKUP_ENCRYPTION_FILE
    if resume and marker.read_bytes() != _BACKUP_ENCRYPTION_MARKER:
        raise DataIntegrityError("A local backup has an unrecognized encryption format.")
    marker.write_bytes(_BACKUP_ENCRYPTION_MARKER)
    _restrict_local_access(marker)
    for path in root.rglob("*"):
        if not path.is_file():
            continue
        relative_path = path.relative_to(root).as_posix()
        if relative_path == BACKUP_ENCRYPTION_FILE:
            continue
        contents = path.read_bytes()
        if resume and data_protection.is_encrypted_blob(contents):
            try:
                data_protection.decrypt_blob(
                    key,
                    contents,
                    _backup_associated_data(relative_path),
                )
            except ValueError:
                if not _is_live_store_encrypted_file(relative_path, contents, key):
                    raise
            else:
                continue
        path.write_bytes(
            data_protection.encrypt_blob(
                key,
                contents,
                _backup_associated_data(relative_path),
            )
        )


def _is_live_store_encrypted_file(
    relative_path: str,
    contents: bytes,
    key: bytes,
) -> bool:
    for collection in _ENCRYPTED_TABLES:
        if relative_path == STORE_FILES[collection][0]:
            data_protection.decrypt_blob(
                key,
                contents,
                f"OSA-store:{collection}:v1".encode("ascii"),
            )
            return True
    if relative_path == "student_violations.csv":
        data_protection.decrypt_blob(
            key,
            contents,
            b"OSA-store:legacy-student-violations:v1",
        )
        return True
    return False


def _copy_backup_file(
    source: Path,
    destination: Path,
    relative_path: str,
    encrypted: bool,
) -> None:
    contents = source.read_bytes()
    if encrypted:
        contents = data_protection.decrypt_blob(
            _require_store_encryption_key(),
            contents,
            _backup_associated_data(relative_path),
        )
    destination.write_bytes(contents)


def _backup_summary(root: Path) -> dict[str, int]:
    return {
        "students": len(_read_store(root, "students")),
        "courses": len(_read_store(root, "courses")),
        "calendar_periods": len(_read_store(root, "calendar")),
        "violations": len(_read_store(root, "violations")),
        "clearance_history": len(_read_store(root, "clearance")),
        "clearance_reviews": len(_read_store(root, "clearance_reviews")),
        "edit_history": len(_read_store(root, "audit")),
    }


def _validate_store_snapshot(root: Path) -> None:
    students = _read_store(root, "students")
    student_keys = {row["student_key"] for row in students}
    student_ids = [row["student_id"] for row in students]
    if len(student_keys) != len(students) or len(set(student_ids)) != len(student_ids):
        raise DataIntegrityError("Backup contains duplicate student keys or official student numbers.")

    courses = _read_store(root, "courses")
    courses_by_key = {row["course_key"]: row for row in courses}
    if len(courses_by_key) != len(courses):
        raise DataIntegrityError("Backup contains duplicate course keys.")
    periods = _read_store(root, "calendar")
    _validate_calendar_periods(periods, courses_by_key)
    periods_by_key = {row["period_key"]: row for row in periods}

    violations = _read_store(root, "violations")
    for row in violations:
        if row["student_key"] not in student_keys:
            raise DataIntegrityError(
                f"Violation {row['record_id']} references a missing student."
            )
        if row["course_key"] and row["course_key"] not in courses_by_key:
            raise DataIntegrityError(
                f"Violation {row['record_id']} references a missing course."
            )
        period_key = row["calendar_period_key"]
        if period_key and (
            period_key not in periods_by_key
            or periods_by_key[period_key]["course_key"] != row["course_key"]
        ):
            raise DataIntegrityError(
                f"Violation {row['record_id']} references an invalid calendar period."
            )
    for row in _read_store(root, "clearance"):
        if row["student_key"] not in student_keys:
            raise DataIntegrityError(
                f"Clearance history {row['event_id']} references a missing student."
            )
    for row in _read_store(root, "clearance_reviews"):
        if row["student_key"] not in student_keys:
            raise DataIntegrityError(
                f"Clearance review {row['review_id']} references a missing student."
            )
        try:
            datetime.fromisoformat(row["reviewed_at"])
        except ValueError as error:
            raise DataIntegrityError(
                f"Clearance review {row['review_id']} has an invalid date/time."
            ) from error

def _install_backup_stage(root: Path, staging: Path) -> None:
    _remove_attachment_storage(root)
    config = _read_store_encryption_config(root)
    if config is not None:
        _require_store_encryption_key()
        updates = {
            collection: _read_store(staging, collection)
            for collection in STORE_FILES
        }
        _commit_tables(root, updates)
    else:
        for filename, _ in STORE_FILES.values():
            _write_bytes_atomic(root / filename, (staging / filename).read_bytes())
    _write_bytes_atomic(
        root / ".store_schema_version",
        (staging / ".store_schema_version").read_bytes(),
    )
    legacy = root / "student_violations.csv"
    staged_legacy = staging / "student_violations.csv"
    if staged_legacy.is_file():
        legacy_contents = staged_legacy.read_bytes()
        if config is not None:
            legacy_contents = data_protection.encrypt_blob(
                _require_store_encryption_key(),
                legacy_contents,
                b"OSA-store:legacy-student-violations:v1",
            )
        _write_bytes_atomic(legacy, legacy_contents)
    else:
        legacy.unlink(missing_ok=True)
    _secure_store(root)
    _validate_store_snapshot(root)


def import_collection(
    root: Path,
    collection: str,
    source: Path,
    *,
    expected_fingerprint: str | None = None,
) -> int:
    """Import student, violation, or clearance rows from CSV or first-sheet XLSX."""
    _require_store(root)
    if expected_fingerprint and _file_fingerprint(source) != expected_fingerprint:
        raise ImportValidationError("The selected file changed after preview; preview it again.")
    if collection not in IMPORT_FIELDS:
        raise ValueError("Choose Students, Violations, or Clearance history.")
    fields, required_fields = IMPORT_FIELDS[collection]
    if collection in ("violations", "clearance"):
        source_rows = _read_import_rows(source)
        headers = (
            [str(value).strip().lower() if value is not None else "" for value in source_rows[0]]
            if source_rows
            else []
        )
        legacy_fields = (
            LEGACY_VIOLATION_FIELDS if collection == "violations"
            else LEGACY_CLEARANCE_FIELDS
        )
        if (
            collection == "violations"
            and "student_key" in headers
            and "violation_type" not in headers
            and "violation_name" in headers
        ):
            legacy_rows = _read_table_import(
                source,
                LEGACY_VIOLATION_FIELDS_V2,
                ("student_key", "date", "violation_name"),
            )
            imported = [
                {
                    field: {
                        "semester": row.get("term", ""),
                        "violation_type": row.get("violation_name", ""),
                        "violation_class": row.get("selected_class", ""),
                        "additional_information": row.get("description", ""),
                    }.get(field, row.get(field, ""))
                    for field in fields
                }
                for row in legacy_rows
            ]
        elif "student_key" not in headers and "student_id" in headers:
            legacy_required = (
                ("student_id", "date", "violation_name")
                if collection == "violations"
                else ("student_id", "event_type", "event_date")
            )
            legacy_rows = _read_table_import(source, legacy_fields, legacy_required)
            students_by_number: dict[str, list[dict[str, str]]] = {}
            for student in _read_store(root, "students"):
                students_by_number.setdefault(student["student_id"], []).append(student)
            unresolved = sorted(
                number for number in {row["student_id"] for row in legacy_rows}
                if len(students_by_number.get(number, [])) != 1
            )
            if unresolved:
                raise ImportValidationError(
                    "These legacy official student numbers do not match exactly one local student: "
                    + ", ".join(unresolved)
                )
            imported = [
                {
                    field: (
                        students_by_number[row["student_id"]][0]["student_key"]
                        if field == "student_key"
                        else row.get(field, "")
                    )
                    for field in fields
                }
                for row in legacy_rows
            ]
        else:
            imported = _read_table_import(source, fields, required_fields)
    else:
        imported = _read_table_import(source, fields, required_fields)
    current = _read_store(root, collection)
    records = list(current)
    if collection == "students":
        local_number_counts: dict[str, int] = {}
        for row in records:
            local_number_counts[row["student_id"]] = local_number_counts.get(row["student_id"], 0) + 1
        ambiguous_local_numbers = sorted(
            number for number, count in local_number_counts.items() if count > 1
        )
        if ambiguous_local_numbers:
            raise ImportValidationError(
                "Local records contain duplicate official student numbers; importing could "
                "merge ambiguous students: " + ", ".join(ambiguous_local_numbers)
            )
        incoming_numbers = [row["student_id"] for row in imported]
        duplicate_incoming_numbers = _duplicate_values(incoming_numbers)
        if duplicate_incoming_numbers:
            raise ImportValidationError(
                "The import contains duplicate official student numbers: "
                + ", ".join(duplicate_incoming_numbers)
            )
        positions_by_number = {row["student_id"]: index for index, row in enumerate(records)}
        positions_by_key = {row["student_key"]: index for index, row in enumerate(records)}
        for row in imported:
            student_id = row["student_id"]
            imported_key = row.get("student_key", "").strip()
            position = positions_by_key.get(imported_key)
            if position is None:
                position = positions_by_number.get(student_id)
            if position is not None:
                previous = records[position]
                records[position] = {
                    field: (
                        previous["student_key"]
                        if field == "student_key"
                        else row.get(field, "") or previous.get(field, "")
                    )
                    for field in STUDENT_FIELDS
                }
                positions_by_number.pop(previous["student_id"], None)
                positions_by_number[student_id] = position
            else:
                if not imported_key or any(
                    existing["student_key"] == imported_key for existing in records
                ):
                    imported_key = str(uuid.uuid4())
                row["student_key"] = imported_key
                position = len(records)
                positions_by_number[student_id] = position
                positions_by_key[imported_key] = position
                records.append(row)
        student_ids = {row["student_id"] for row in records}
        card_owner: dict[str, str] = {}
        for row in records:
            card_id = row.get("rfid_id", "").strip()
            if not card_id:
                continue
            if card_id in student_ids and card_id != row["student_id"]:
                raise ImportValidationError(
                    f"RFID/card identifier {card_id} conflicts with an official student number."
                )
            owner = card_owner.get(card_id)
            if owner is not None and owner != row["student_id"]:
                raise ImportValidationError(
                    f"RFID/card identifier {card_id} is assigned to multiple student records."
                )
            card_owner[card_id] = row["student_id"]
        for row in records:
            owner = card_owner.get(row["student_id"])
            if owner is not None and owner != row["student_id"]:
                raise ImportValidationError(
                    f"Student number {row['student_id']} conflicts with another student's RFID/card identifier."
                )
        student_keys = [row["student_key"] for row in records]
        if len(set(student_keys)) != len(student_keys):
            raise ImportValidationError("Internal student keys must be unique.")
        student_numbers = [row["student_id"] for row in records]
        if len(set(student_numbers)) != len(student_numbers):
            raise ImportValidationError("Official student numbers must be unique.")
        known_course_keys = {row["course_key"] for row in _read_store(root, "courses")}
        unknown_course_keys = sorted(
            {row["course_key"] for row in records if row["course_key"]}
            - known_course_keys
        )
        if unknown_course_keys:
            raise ImportValidationError(
                "The following course keys are not in the local course list: "
                + ", ".join(unknown_course_keys)
            )
        courses_by_key = {
            course["course_key"]: course for course in _read_store(root, "courses")
        }
        for row in records:
            course = courses_by_key.get(row.get("course_key", ""))
            configured_levels = get_course_year_levels(course)
            if (
                row.get("year_level", "")
                and configured_levels
                and row["year_level"] not in configured_levels
            ):
                raise ImportValidationError(
                    f"Student {row['student_id']} has a year level not configured "
                    f"for course {course['course_name']}."
                )
    elif collection == "violations":
        known_students = {row["student_key"] for row in _read_store(root, "students")}
        missing_students = sorted(
            {row["student_key"] for row in imported} - known_students
        )
        if missing_students:
            raise ImportValidationError(
                "The following internal student keys are not in the local student list: "
                + ", ".join(missing_students)
            )
        known_courses = {row["course_key"] for row in _read_store(root, "courses")}
        unknown_courses = sorted(
            {row["course_key"] for row in imported if row["course_key"]}
            - known_courses
        )
        if unknown_courses:
            raise ImportValidationError(
                "The following course keys are not in the local course list: "
                + ", ".join(unknown_courses)
            )
        calendar_by_key = {
            row["period_key"]: row for row in _read_store(root, "calendar")
        }
        for row in imported:
            try:
                date.fromisoformat(row["date"])
            except ValueError as error:
                raise ImportValidationError("Violation dates must use YYYY-MM-DD format.") from error
            period_key = row["calendar_period_key"]
            if period_key and (
                period_key not in calendar_by_key
                or calendar_by_key[period_key]["course_key"] != row["course_key"]
            ):
                raise ImportValidationError(
                    f"Violation record references an invalid calendar period: {period_key}."
                )
            if period_key:
                period = calendar_by_key[period_key]
                if (
                    row["semester"]
                    and row["semester"].casefold() != period["semester"].casefold()
                ) or (
                    row["school_year"]
                    and row["school_year"].casefold() != period["school_year"].casefold()
                ):
                    raise ImportValidationError(
                        f"Violation record has school-year or semester values that conflict "
                        f"with calendar period {period_key}."
                    )
            if row["course_key"] and not period_key and row["calendar_missing"] != "1":
                raise ImportValidationError(
                    "Violation rows without a calendar period must set calendar_missing to 1."
                )
        records.extend(
            {
                **row,
                "record_id": str(uuid.uuid4()),
                "legacy_record_id": "",
            }
            for row in imported
        )
    else:
        known_students = {row["student_key"] for row in _read_store(root, "students")}
        missing_students = sorted(
            {row["student_key"] for row in imported} - known_students
        )
        if missing_students:
            raise ImportValidationError(
                "The following internal student keys are not in the local student list: "
                + ", ".join(missing_students)
            )
        if any(row["event_type"] not in ("Clearance", "Graduation") for row in imported):
            raise ImportValidationError(
                "Clearance history event_type must be Clearance or Graduation."
            )
        records.extend({**row, "event_id": str(uuid.uuid4())} for row in imported)

    if expected_fingerprint and _file_fingerprint(source) != expected_fingerprint:
        raise ImportValidationError("The selected file changed during import; no rows were saved.")
    _commit_tables(
        root,
        {collection: records},
        audit=("import", collection, str(uuid.uuid4()), None, {"count": len(imported)}),
    )
    return len(imported)


def preview_import_collection(
    root: Path, collection: str, source: Path
) -> dict[str, object]:
    """Validate an import without changing the live store and return a small row preview."""
    _require_store(root)
    if collection not in IMPORT_FIELDS:
        raise ValueError("Choose Students, Violations, or Clearance history.")
    fingerprint = _file_fingerprint(source)
    source_rows = _read_import_rows(source)
    if _file_fingerprint(source) != fingerprint:
        raise ImportValidationError("The selected file changed while it was being previewed.")
    if not source_rows:
        raise ImportValidationError("The file is empty.")

    headers = [
        str(value).strip().lower() if value is not None else ""
        for value in source_rows[0]
    ]
    errors: list[str] = []
    warnings: list[str] = []
    if any(not header for header in headers):
        errors.append("Every column in the header row must have a name.")
    duplicates = _duplicate_values(headers)
    if duplicates:
        errors.append("Duplicate column names: " + ", ".join(duplicates))
    fields, required_fields = IMPORT_FIELDS[collection]
    uses_legacy_numbers = (
        collection in ("violations", "clearance")
        and "student_id" in headers
        and "student_key" not in headers
    )
    if uses_legacy_numbers:
        required_fields = (
            ("student_id", "date", "violation_name")
            if collection == "violations"
            else ("student_id", "event_type", "event_date")
        )
    missing_columns = [field for field in required_fields if field not in headers]
    if missing_columns:
        errors.append("Missing required columns: " + ", ".join(missing_columns))

    parsed_rows: list[dict[str, str]] = []
    for row_number, values in enumerate(source_rows[1:], start=2):
        if not any(_cell_text(value).strip() for value in values):
            continue
        mapped = {
            header: _cell_text(values[index]).strip() if index < len(values) else ""
            for index, header in enumerate(headers)
        }
        parsed_rows.append(mapped)
        missing_values = [field for field in required_fields if not mapped.get(field, "")]
        if missing_values:
            errors.append(
                f"Row {row_number} is incomplete; missing values for "
                + ", ".join(missing_values)
                + "."
            )
    if not parsed_rows:
        errors.append("The file has no records to import.")

    if collection == "students" and "student_id" in headers:
        incoming_ids = [row.get("student_id", "") for row in parsed_rows if row.get("student_id")]
        repeated_ids = _duplicate_values(incoming_ids)
        if repeated_ids:
            errors.append(
                "Duplicate official student numbers in the import: "
                + ", ".join(repeated_ids)
            )
        local_numbers: dict[str, int] = {}
        for student in _read_store(root, "students"):
            local_numbers[student["student_id"]] = local_numbers.get(student["student_id"], 0) + 1
        ambiguous = sorted(number for number, count in local_numbers.items() if count > 1)
        if ambiguous:
            errors.append(
                "Duplicate official student numbers already exist locally: "
                + ", ".join(ambiguous)
            )
        existing_ids = set(local_numbers)
        update_count = sum(number in existing_ids for number in incoming_ids)
        if update_count:
            warnings.append(
                f"{update_count} row(s) match existing records by unique official student number "
                "and will update those records after confirmation."
            )
        new_count = sum(number not in existing_ids for number in incoming_ids)
        warnings.append(
            f"{new_count} new student record(s) and {update_count} existing record(s) "
            "are represented in this file."
        )

    if uses_legacy_numbers:
        students_by_number: dict[str, int] = {}
        for student in _read_store(root, "students"):
            number = student["student_id"]
            students_by_number[number] = students_by_number.get(number, 0) + 1
        unresolved = sorted(
            {
                row["student_id"]
                for row in parsed_rows
                if row.get("student_id")
                and students_by_number.get(row["student_id"], 0) != 1
            }
        )
        if unresolved:
            errors.append(
                "Historical rows must match exactly one local official student number: "
                + ", ".join(unresolved)
            )
        elif parsed_rows:
            warnings.append(
                "Historical student links will be matched only by official student number, "
                "not by RFID/card ID or internal key."
            )

    if collection == "violations":
        courses = {row["course_key"] for row in _read_store(root, "courses")}
        periods = _read_store(root, "calendar")
        warnings_seen: set[str] = set()
        for row_number, row in enumerate(parsed_rows, start=2):
            course_key = row.get("course_key", "")
            semester = row.get("semester", row.get("term", ""))
            school_year = row.get("school_year", "")
            if course_key and course_key in courses and semester and school_year:
                exists = any(
                    period["course_key"] == course_key
                    and period["school_year"].casefold() == school_year.casefold()
                    and period["semester"].casefold() == semester.casefold()
                    for period in periods
                )
                if not exists:
                    warning = (
                        f"Row {row_number} has a course/school-year/semester value "
                        "that does not match a configured calendar period."
                    )
                    warnings_seen.add(warning)
        warnings.extend(sorted(warnings_seen))

    if not errors:
        try:
            with tempfile.TemporaryDirectory(prefix="osa-import-preview-") as directory:
                preview_store = Path(directory)
                for filename, _ in STORE_FILES.values():
                    shutil.copy2(Path(root) / filename, preview_store / filename)
                shutil.copy2(
                    Path(root) / ".store_schema_version",
                    preview_store / ".store_schema_version",
                )
                import_collection(
                    preview_store,
                    collection,
                    Path(source),
                    expected_fingerprint=fingerprint,
                )
        except (ValueError, OSError, ImportValidationError, DataIntegrityError) as error:
            errors.append(str(error))
    if _file_fingerprint(source) != fingerprint:
        raise ImportValidationError("The selected file changed while it was being previewed.")

    preferred_fields = {
        "students": ("student_id", "full_name", "first_name", "surname", "program", "section"),
        "violations": (
            "student_id", "student_key", "student_surname", "student_first_name",
            "course", "date", "school_year", "semester", "violation_type",
        ),
        "clearance": (
            "student_id", "student_key", "event_type", "event_date", "term",
            "school_year", "notes",
        ),
    }[collection]
    display_fields = [field for field in preferred_fields if field in headers][:8]
    if not display_fields:
        display_fields = headers[:8]
    return {
        "row_count": len(parsed_rows),
        "headers": headers,
        "display_fields": display_fields,
        "sample_rows": parsed_rows[:100],
        "warnings": warnings,
        "errors": errors,
        "source_fingerprint": fingerprint,
    }


def export_collection(
    root: Path, collection: str, destination: Path, *, excel: bool = False
) -> int:
    _require_store(root)
    if collection not in STORE_FILES:
        raise ValueError("Choose Students, Violations, Clearance history, or Edit history.")
    rows = _read_store(root, collection)
    fields = STORE_FILES[collection][1]
    destination = Path(destination)
    if excel:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = collection.replace("_", " ").title()[:31]
        sheet.append(list(fields))
        for row in rows:
            sheet.append([row.get(field, "") for field in fields])
        workbook.save(destination)
    else:
        _write_csv_atomic(destination, fields, rows)
    return len(rows)


def _require_store(root: Path) -> None:
    marker = Path(root) / ".store_schema_version"
    if (
        not marker.is_file()
        or marker.read_text(encoding="ascii").strip() != STORE_SCHEMA_VERSION
    ):
        initialize_store(Path(root))


def _ensure_store_files(root: Path) -> None:
    for collection, (filename, _) in STORE_FILES.items():
        path = root / filename
        if not path.exists():
            _commit_tables(root, {collection: []})


def _remove_attachment_storage(root: Path) -> None:
    attachment_table = root / "attachments.csv"
    if attachment_table.is_file() or attachment_table.is_symlink():
        attachment_table.unlink()
    elif attachment_table.exists():
        raise OSError(f"Cannot remove attachment storage: {attachment_table} is not a file.")

    attachment_folder = root / "attachments"
    if attachment_folder.is_symlink() or attachment_folder.is_file():
        attachment_folder.unlink()
    elif attachment_folder.is_dir():
        shutil.rmtree(attachment_folder)


def _secure_store(root: Path) -> None:
    root = Path(root)
    for filename, _ in STORE_FILES.values():
        _restrict_local_access(root / filename)
    for filename in (STORE_ENCRYPTION_FILE, LOCAL_STORE_KEY_FILE):
        path = root / filename
        if path.is_file():
            _restrict_local_access(path)
    marker = root / ".store_schema_version"
    if marker.is_file():
        _restrict_local_access(marker)
    legacy = root / "student_violations.csv"
    if legacy.is_file():
        _restrict_local_access(legacy)
    backup_directory = root / "backups"
    if backup_directory.exists():
        _restrict_local_access(backup_directory, directory=True)
    if os.name != "nt":
        for folder in (backup_directory,):
            if not folder.is_dir():
                continue
            for child in folder.rglob("*"):
                if child.is_symlink():
                    continue
                _restrict_local_access(child, directory=child.is_dir())


_cached_windows_sid: str | None = None


def _restrict_local_access(path: Path, *, directory: bool = False) -> None:
    """Restrict local data access to this user plus Windows administrators/system."""
    path = Path(path)
    if os.name != "nt":
        os.chmod(path, 0o700 if directory else 0o600)
        return

    global _cached_windows_sid
    if _cached_windows_sid is None:
        identity = subprocess.run(
            ["whoami", "/user", "/fo", "csv", "/nh"],
            check=True,
            capture_output=True,
            text=True,
        )
        identity_rows = list(csv.reader(identity.stdout.splitlines()))
        if not identity_rows or len(identity_rows[0]) < 2:
            raise OSError("Could not determine the current Windows user for data permissions.")
        _cached_windows_sid = identity_rows[0][-1].strip()
        if not _cached_windows_sid.startswith("S-"):
            raise OSError("Could not determine the current Windows user SID for data permissions.")
    user_sid = _cached_windows_sid
    grants = [
        f"*{user_sid}:(F)",
        "*S-1-5-18:(F)",
        "*S-1-5-32-544:(F)",
    ]
    command = ["icacls", str(path), "/inheritance:r", "/grant:r", *grants]
    if directory:
        command.extend(["/T", "/C"])
    commands = [command]
    if directory:
        inherited_grants = [
            f"*{user_sid}:(OI)(CI)(F)",
            "*S-1-5-18:(OI)(CI)(F)",
            "*S-1-5-32-544:(OI)(CI)(F)",
        ]
        commands.append(
            ["icacls", str(path), "/grant", *inherited_grants, "/T", "/C"]
        )
    for acl_command in commands:
        result = subprocess.run(acl_command, capture_output=True, text=True)
        if result.returncode:
            detail = (result.stderr or result.stdout).strip()
            raise OSError(
                f"Could not restrict permissions for {path.name}: "
                f"{detail or 'icacls returned an error.'}"
            )


def _read_store(root: Path, collection: str) -> list[dict[str, str]]:
    if collection not in STORE_FILES:
        raise ValueError(f"Unknown data collection: {collection}")
    path = Path(root) / STORE_FILES[collection][0]
    fields = STORE_FILES[collection][1]
    if not path.exists():
        return []
    try:
        payload = _read_store_payload(path, collection)
        reader = csv.DictReader(io.StringIO(payload.decode("utf-8-sig"), newline=""))
        actual_fields = reader.fieldnames or []
        if actual_fields != list(fields):
            raise ImportValidationError(
                f"{path.name} has an unexpected schema. Restore a backup or export its data first."
            )
        records = [
            {field: (row.get(field) or "") for field in fields}
            for row in reader
        ]
        return _decrypt_student_ids(root, records, collection)
    except (OSError, UnicodeError, csv.Error) as error:
        raise ImportValidationError(f"Could not read {path.name}: {error}") from error


def _read_raw_store(root: Path, collection: str) -> list[dict[str, str]]:
    """Read known prior schemas during startup migration without altering source files."""
    if collection not in STORE_FILES:
        raise ValueError(f"Unknown data collection: {collection}")
    path = Path(root) / STORE_FILES[collection][0]
    if not path.exists():
        return []
    current_fields = STORE_FILES[collection][1]
    allowed_fields = {
        "courses": (list(current_fields), list(COURSE_FIELDS_V5)),
        "students": (
            list(current_fields),
            list(STUDENT_FIELDS_V5),
            list(STUDENT_FIELDS_V4),
            list(STUDENT_FIELDS_V2),
            list(LEGACY_STUDENT_FIELDS),
            list(LEGACY_STUDENT_FIELDS_WITH_RFID),
        ),
        "violations": (
            list(current_fields),
            list(VIOLATION_FIELDS_V8),
            list(VIOLATION_FIELDS_V4),
            list(VIOLATION_FIELDS_V3),
            list(LEGACY_VIOLATION_FIELDS_V2),
            list(LEGACY_VIOLATION_FIELDS),
        ),
        "clearance": (
            list(current_fields),
            list(CLEARANCE_FIELDS_V3),
            list(LEGACY_CLEARANCE_FIELDS),
        ),
        "clearance_reviews": (list(current_fields),),
        "accounts": (list(current_fields), list(ACCOUNT_FIELDS_V6)),
    }.get(collection, (list(current_fields),))
    try:
        payload = _read_store_payload(path, collection)
        reader = csv.DictReader(io.StringIO(payload.decode("utf-8-sig"), newline=""))
        actual_fields = reader.fieldnames or []
        if actual_fields not in allowed_fields:
            raise ImportValidationError(
                f"{path.name} has an unrecognized schema. Restore a backup or export its data first."
            )
        records = [
            {field: (row.get(field) or "") for field in actual_fields}
            for row in reader
        ]
        return _decrypt_student_ids(root, records, collection)
    except (OSError, UnicodeError, csv.Error) as error:
        raise ImportValidationError(f"Could not read {path.name}: {error}") from error


def _read_store_payload(path: Path, collection: str) -> bytes:
    payload = path.read_bytes()
    config = _read_store_encryption_config(path.parent)
    if collection in _ENCRYPTED_TABLES:
        if data_protection.is_encrypted_blob(payload):
            payload = data_protection.decrypt_blob(
                _require_store_encryption_key(),
                payload,
                f"OSA-store:{collection}:v1".encode("ascii"),
            )
        elif config is not None and config["migration_complete"]:
            raise DataIntegrityError(
                f"{path.name} is not encrypted as required by the local store settings."
            )
    return payload


def _decrypt_student_ids(
    root: Path,
    records: list[dict[str, str]],
    collection: str,
) -> list[dict[str, str]]:
    if collection != "students":
        return records
    config = _read_store_encryption_config(root)
    for record in records:
        student_id = record.get("student_id", "")
        if data_protection.is_encrypted_text_field(student_id):
            record["student_id"] = data_protection.decrypt_text_field(
                _require_store_encryption_key(),
                student_id,
                _student_id_associated_data(record),
            )
        elif (
            student_id
            and config is not None
            and config["migration_complete"]
        ):
            raise DataIntegrityError(
                "A student number is not encrypted as required by the local store settings."
            )
    return records


def _require_store_encryption_key() -> bytes:
    if _DATA_ENCRYPTION_KEY is None:
        raise DataIntegrityError(
            "The local database is encrypted. Unlock it with its master key first."
        )
    return _DATA_ENCRYPTION_KEY


def _student_id_associated_data(record: dict[str, str]) -> bytes:
    return f"OSA-store:students:student_id:v1:{record.get('student_key', '')}".encode(
        "utf-8"
    )


def _commit_tables(
    root: Path,
    updates: dict[str, list[dict[str, str]]],
    *,
    audit: tuple[str, str, str, dict[str, str] | None, dict[str, str] | None] | None = None,
) -> None:
    root = Path(root)
    staged: dict[Path, Path] = {}
    if audit is not None:
        action, entity, entity_id, before, after = audit
        audit_rows = _read_store(root, "audit")
        audit_rows.append(
            {
                "history_id": str(uuid.uuid4()),
                "changed_at": _now(),
                "action": action,
                "entity": entity,
                "entity_id": entity_id,
                "before_json": json.dumps(before, ensure_ascii=False, sort_keys=True),
                "after_json": json.dumps(after, ensure_ascii=False, sort_keys=True),
            }
        )
        updates = {**updates, "audit": audit_rows}

    try:
        for collection, records in updates.items():
            if collection not in STORE_FILES:
                raise ValueError(f"Unknown data collection: {collection}")
            destination = root / STORE_FILES[collection][0]
            staged[destination] = _stage_store_table(
                destination,
                STORE_FILES[collection][1],
                records,
                collection,
            )
        originals = {
            destination: destination.read_bytes() if destination.exists() else None
            for destination in staged
        }
        replaced: list[Path] = []
        try:
            for destination, temporary_path in staged.items():
                os.replace(temporary_path, destination)
                replaced.append(destination)
                _restrict_local_access(destination)
        except OSError:
            for destination in reversed(replaced):
                original = originals[destination]
                if original is None:
                    destination.unlink(missing_ok=True)
                else:
                    _write_bytes_atomic(destination, original)
            raise
    except OSError:
        for temporary_path in staged.values():
            temporary_path.unlink(missing_ok=True)
        raise


def _stage_store_table(
    destination: Path,
    fields: Iterable[str],
    records: list[dict[str, str]],
    collection: str,
) -> Path:
    config = _read_store_encryption_config(destination.parent)
    if config is None:
        return _stage_csv(destination, fields, records)

    key = _require_store_encryption_key()
    records_to_write = records
    if collection == "students":
        records_to_write = []
        for record in records:
            protected = dict(record)
            protected["student_id"] = data_protection.encrypt_text_field(
                key,
                protected.get("student_id", ""),
                _student_id_associated_data(protected),
            )
            records_to_write.append(protected)

    temporary_path = _stage_csv(destination, fields, records_to_write)
    if collection not in _ENCRYPTED_TABLES:
        return temporary_path
    try:
        encrypted = data_protection.encrypt_blob(
            key,
            temporary_path.read_bytes(),
            f"OSA-store:{collection}:v1".encode("ascii"),
        )
        temporary_path.write_bytes(encrypted)
        return temporary_path
    except (OSError, ValueError):
        temporary_path.unlink(missing_ok=True)
        raise


def _write_csv_atomic(
    destination: Path,
    fields: Iterable[str],
    records: Iterable[dict[str, str]],
) -> None:
    temporary_path = _stage_csv(destination, fields, records)
    try:
        os.replace(temporary_path, destination)
        _restrict_local_access(destination)
    except OSError:
        temporary_path.unlink(missing_ok=True)
        raise


def _stage_csv(
    destination: Path,
    fields: Iterable[str],
    records: Iterable[dict[str, str]],
) -> Path:
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8-sig",
            newline="",
            dir=destination.parent,
            prefix=f".{destination.name}.",
            suffix=".tmp",
            delete=False,
        ) as output:
            temporary_path = Path(output.name)
            writer = csv.DictWriter(output, fieldnames=fields)
            writer.writeheader()
            writer.writerows(records)
        return temporary_path
    except (OSError, ValueError, csv.Error):
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)
        raise


def _read_import(
    source: Path, *, allow_empty_records: bool = False
) -> list[dict[str, str]]:
    rows = _read_import_rows(source)
    if not rows:
        raise ImportValidationError("The file is empty. Include a header row and at least one record.")

    headers = [str(value).strip().lower() if value is not None else "" for value in rows[0]]
    if any(not header for header in headers):
        raise ImportValidationError("Every column in the header row must have a name.")
    if len(set(headers)) != len(headers):
        raise ImportValidationError("The file has duplicate column names.")

    missing = [field for field in REQUIRED_FIELDS if field not in headers]
    if missing:
        expected = ", ".join(REQUIRED_FIELDS)
        raise ImportValidationError(
            f"The file is missing required columns: {', '.join(missing)}. "
            f"Required columns are: {expected}."
        )

    records: list[dict[str, str]] = []
    for row_number, values in enumerate(rows[1:], start=2):
        if not any(_cell_text(value).strip() for value in values):
            continue
        values_by_header = {
            header: _cell_text(values[index]) if index < len(values) else ""
            for index, header in enumerate(headers)
        }
        record = {field: values_by_header.get(field, "").strip() for field in FIELDS}
        missing_values = [field for field in REQUIRED_FIELDS if not record[field]]
        if missing_values:
            raise ImportValidationError(
                f"Row {row_number} is missing required values: {', '.join(missing_values)}."
            )
        records.append(record)

    if not records and not allow_empty_records:
        raise ImportValidationError("The file has no records to import.")
    return records


def _read_table_import(
    source: Path, fields: tuple[str, ...], required_fields: tuple[str, ...]
) -> list[dict[str, str]]:
    rows = _read_import_rows(source)
    if not rows:
        raise ImportValidationError("The file is empty.")
    headers = [str(value).strip().lower() if value is not None else "" for value in rows[0]]
    if any(not header for header in headers) or len(set(headers)) != len(headers):
        raise ImportValidationError("The file has blank or duplicate column names.")
    missing = [field for field in required_fields if field not in headers]
    if missing:
        raise ImportValidationError(
            f"The file is missing required columns: {', '.join(missing)}."
        )

    records = []
    for row_number, values in enumerate(rows[1:], start=2):
        if not any(_cell_text(value).strip() for value in values):
            continue
        mapped = {
            header: _cell_text(values[index]).strip() if index < len(values) else ""
            for index, header in enumerate(headers)
        }
        record = {field: mapped.get(field, "") for field in fields}
        if any(not record[field] for field in required_fields):
            raise ImportValidationError(
                f"Row {row_number} is missing one or more required values."
            )
        records.append(record)
    if not records:
        raise ImportValidationError("The file has no records to import.")
    return records


def _read_import_rows(source: Path) -> list[list[object]]:
    source = Path(source)
    if not source.is_file():
        raise ImportValidationError("The selected file does not exist or is not a file.")
    suffix = source.suffix.lower()
    if suffix == ".csv":
        try:
            with source.open("r", encoding="utf-8-sig", newline="") as input_file:
                return list(csv.reader(input_file))
        except (OSError, UnicodeError, csv.Error) as error:
            raise ImportValidationError(f"Could not read the CSV file: {error}") from error
    if suffix == ".xlsx":
        workbook = None
        try:
            workbook = load_workbook(source, read_only=True, data_only=True)
            if not workbook.worksheets:
                raise ImportValidationError("The Excel workbook does not contain a worksheet.")
            return [list(row) for row in workbook.worksheets[0].iter_rows(values_only=True)]
        except ImportValidationError:
            raise
        except (OSError, InvalidFileException, zipfile.BadZipFile, ValueError, KeyError) as error:
            raise ImportValidationError(f"Could not read the Excel workbook: {error}") from error
        finally:
            if workbook is not None:
                workbook.close()
    raise ImportValidationError("Choose a CSV (.csv) or Excel workbook (.xlsx) file.")


def _file_fingerprint(source: Path) -> str:
    digest = hashlib.sha256()
    try:
        with Path(source).open("rb") as input_file:
            for chunk in iter(lambda: input_file.read(1024 * 1024), b""):
                digest.update(chunk)
    except OSError as error:
        raise ImportValidationError(f"Could not verify the selected file: {error}") from error
    return digest.hexdigest()


def _duplicate_values(values: Iterable[str]) -> list[str]:
    counts: dict[str, int] = {}
    for value in values:
        counts[value] = counts.get(value, 0) + 1
    return sorted(value for value, count in counts.items() if count > 1)


def _cell_text(value: object) -> str:
    if value is None:
        return ""
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return str(value)


def _now() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _write_bytes_atomic(destination: Path, content: bytes) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb",
            dir=destination.parent,
            prefix=f".{destination.name}.",
            suffix=".tmp",
            delete=False,
        ) as output:
            temporary_path = Path(output.name)
            output.write(content)
        os.replace(temporary_path, destination)
        _restrict_local_access(destination)
    except OSError:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)
        raise
