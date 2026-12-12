import csv
import json
import os
import shutil
import tempfile
import uuid
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException


FIELDS = (
    "student_id",
    "student_name",
    "violation_description",
    "date",
    "notes",
)
REQUIRED_FIELDS = FIELDS[:-1]

STUDENT_FIELDS = (
    "student_id",
    "full_name",
    "college",
    "program",
    "year_level",
    "notes",
    "rfid_id",
)
VIOLATION_FIELDS = (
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
CLEARANCE_FIELDS = (
    "event_id",
    "student_id",
    "event_type",
    "event_date",
    "term",
    "school_year",
    "notes",
)
ATTACHMENT_FIELDS = (
    "attachment_id",
    "record_id",
    "original_name",
    "stored_name",
    "added_at",
)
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
    "violations": ("violations.csv", VIOLATION_FIELDS),
    "clearance": ("clearance_history.csv", CLEARANCE_FIELDS),
    "attachments": ("attachments.csv", ATTACHMENT_FIELDS),
    "audit": ("edit_history.csv", AUDIT_FIELDS),
}

IMPORT_FIELDS = {
    "students": (STUDENT_FIELDS, ("student_id", "full_name")),
    "violations": (
        VIOLATION_FIELDS,
        ("student_id", "date", "violation_name"),
    ),
    "clearance": (
        CLEARANCE_FIELDS,
        ("student_id", "event_type", "event_date"),
    ),
}


class ImportValidationError(ValueError):
    """Raised when an import file cannot be used as a violation database."""


class DataIntegrityError(ValueError):
    """Raised when a requested change would leave inconsistent local records."""


def create_database(destination: Path) -> None:
    """Create the initial legacy-compatible CSV marker used by first-run setup."""
    destination = Path(destination)
    if destination.exists():
        raise FileExistsError("A database file already exists.")

    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open("x", encoding="utf-8-sig", newline="") as output:
        csv.writer(output).writerow(FIELDS)


def database_exists(root: Path) -> bool:
    root = Path(root)
    return (root / "student_violations.csv").is_file() or (
        root / STORE_FILES["students"][0]
    ).is_file()


def initialize_store(root: Path) -> None:
    """Create modern CSV tables and migrate existing legacy records once."""
    root = Path(root)
    root.mkdir(parents=True, exist_ok=True)
    students_path = root / STORE_FILES["students"][0]
    migration_marker = root / ".legacy_migration_complete"
    if students_path.exists() and migration_marker.exists():
        _ensure_store_files(root)
        return

    existing_students = _read_store(root, "students") if students_path.exists() else []
    existing_violations = _read_store(root, "violations")
    legacy_path = root / "student_violations.csv"
    legacy_records = load_records(legacy_path) if legacy_path.is_file() else []
    known_students = {record["student_id"]: record for record in existing_students}
    known_legacy_ids = {
        record["legacy_record_id"]
        for record in existing_violations
        if record.get("legacy_record_id")
    }

    migrated_violations = list(existing_violations)
    for index, record in enumerate(legacy_records, start=1):
        student_id = record["student_id"].strip()
        student_name = record["student_name"].strip()
        if student_id in known_students:
            if known_students[student_id]["full_name"] != student_name:
                raise DataIntegrityError(
                    "Legacy records use the same student ID for different names. "
                    "Resolve the duplicate before continuing."
                )
        else:
            student = {
                "student_id": student_id,
                "full_name": student_name,
                "college": "",
                "program": "",
                "year_level": "",
                "notes": "",
            }
            existing_students.append(student)
            known_students[student_id] = student

        legacy_id = str(index)
        if legacy_id in known_legacy_ids:
            continue
        migrated_violations.append(
            {
                "record_id": str(uuid.uuid4()),
                "student_id": student_id,
                "date": record["date"].strip(),
                "term": "",
                "school_year": "",
                "violation_code": "",
                "violation_name": record["violation_description"].strip(),
                "selected_class": "",
                "description": record["violation_description"].strip(),
                "notes": record.get("notes", "").strip(),
                "legacy_record_id": legacy_id,
            }
        )

    updates = {
        "students": existing_students,
        "violations": migrated_violations,
    }
    _commit_tables(root, updates)
    _ensure_store_files(root)
    migration_marker.write_text("completed\n", encoding="ascii")


def import_database(source: Path, destination: Path) -> int:
    """Import the first-run legacy CSV/Excel format into its local CSV marker."""
    records = _read_import(source)
    _write_csv_atomic(Path(destination), FIELDS, records)
    return len(records)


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
            if query in student["student_id"].casefold()
            or query in student["full_name"].casefold()
            or query in student["program"].casefold()
            or query in student.get("rfid_id", "").casefold()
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


def save_student(root: Path, record: dict[str, str]) -> str:
    """Create or update a student; student IDs are stable primary keys."""
    _require_store(root)
    student_id = record.get("student_id", "").strip()
    full_name = record.get("full_name", "").strip()
    if not student_id or not full_name:
        raise ValueError("Student ID and full name are required.")

    rows = _read_store(root, "students")
    existing = next((row for row in rows if row["student_id"] == student_id), None)
    student = {field: record.get(field, "").strip() for field in STUDENT_FIELDS}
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
            and row["student_id"] != student_id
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
            if row["student_id"] != student_id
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
        audit=(action, "student", student_id, existing, student),
    )
    return action


def create_student(root: Path, record: dict[str, str]) -> None:
    student_id = record.get("student_id", "").strip()
    if get_student(root, student_id) is not None:
        raise DataIntegrityError("That student ID already exists. Edit the existing student instead.")
    save_student(root, record)


def update_student(root: Path, student_id: str, record: dict[str, str]) -> None:
    existing = get_student(root, student_id)
    if existing is None:
        raise DataIntegrityError("Student record was not found.")
    updated = {**record, "student_id": student_id}
    save_student(root, updated)


def delete_student(root: Path, student_id: str) -> None:
    _require_store(root)
    students = _read_store(root, "students")
    existing = next((row for row in students if row["student_id"] == student_id), None)
    if existing is None:
        raise DataIntegrityError("Student record was not found.")
    if any(row["student_id"] == student_id for row in _read_store(root, "violations")):
        raise DataIntegrityError(
            "This student has violation history and cannot be deleted without removing that history."
        )
    if any(row["student_id"] == student_id for row in _read_store(root, "clearance")):
        raise DataIntegrityError(
            "This student has clearance or graduation history and cannot be deleted."
        )

    students.remove(existing)
    _commit_tables(
        root,
        {"students": students},
        audit=("delete", "student", student_id, existing, None),
    )


def list_violations(root: Path, student_id: str | None = None) -> list[dict[str, str]]:
    _require_store(root)
    rows = _read_store(root, "violations")
    if student_id is not None:
        rows = [row for row in rows if row["student_id"] == student_id]
    return sorted(rows, key=lambda row: (row["date"], row["record_id"]), reverse=True)


def create_violation(root: Path, record: dict[str, str]) -> str:
    _require_store(root)
    student_id = record.get("student_id", "").strip()
    if not student_id or get_student(root, student_id) is None:
        raise DataIntegrityError("Select an existing student before recording a violation.")
    for field, label in (("date", "Date"), ("violation_name", "Violation name")):
        if not record.get(field, "").strip():
            raise ValueError(f"{label} is required.")

    item = {
        field: record.get(field, "").strip()
        for field in VIOLATION_FIELDS
        if field != "record_id" and field != "legacy_record_id"
    }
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
    if get_student(root, changes.get("student_id", existing["student_id"])) is None:
        raise DataIntegrityError("Select an existing student for this violation record.")
    updated = dict(existing)
    for field in VIOLATION_FIELDS:
        if field not in ("record_id", "legacy_record_id"):
            updated[field] = changes.get(field, existing.get(field, "")).strip()
    if not updated["date"] or not updated["violation_name"]:
        raise ValueError("Date and violation name are required.")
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
    if any(row["record_id"] == record_id for row in _read_store(root, "attachments")):
        raise DataIntegrityError(
            "Remove or preserve this record's attachments before deleting the violation."
        )
    rows.remove(existing)
    _commit_tables(
        root,
        {"violations": rows},
        audit=("delete", "violation", record_id, existing, None),
    )


def list_clearance_history(
    root: Path, student_id: str | None = None
) -> list[dict[str, str]]:
    _require_store(root)
    rows = _read_store(root, "clearance")
    if student_id is not None:
        rows = [row for row in rows if row["student_id"] == student_id]
    return sorted(rows, key=lambda row: (row["event_date"], row["event_id"]), reverse=True)


def add_clearance_history(root: Path, record: dict[str, str]) -> str:
    _require_store(root)
    student_id = record.get("student_id", "").strip()
    if get_student(root, student_id) is None:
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


def profile_counts(root: Path, student_id: str) -> dict[str, dict[str, int]]:
    """Return descriptive counts only; these do not determine policy outcomes."""
    records = list_violations(root, student_id)
    groups: dict[str, dict[str, int]] = {
        "class": {},
        "term": {},
        "school_year": {},
    }
    for record in records:
        for group, field in (
            ("class", "selected_class"),
            ("term", "term"),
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


def add_attachment(root: Path, record_id: str, source: Path) -> dict[str, str]:
    _require_store(root)
    source = Path(source)
    if not source.is_file():
        raise FileNotFoundError("The selected attachment was not found.")
    if not any(row["record_id"] == record_id for row in _read_store(root, "violations")):
        raise DataIntegrityError("The linked violation record was not found.")
    allowed_extensions = {
        ".pdf", ".png", ".jpg", ".jpeg", ".gif", ".webp", ".doc",
        ".docx", ".odt", ".txt", ".rtf",
    }
    if source.suffix.lower() not in allowed_extensions:
        raise ValueError("Choose a PDF, image, or document file. Videos are not supported.")

    attachment_id = str(uuid.uuid4())
    stored_name = f"{attachment_id}{source.suffix.lower()}"
    attachment_folder = Path(root) / "attachments"
    attachment_folder.mkdir(parents=True, exist_ok=True)
    destination = attachment_folder / stored_name
    shutil.copy2(source, destination)
    item = {
        "attachment_id": attachment_id,
        "record_id": record_id,
        "original_name": source.name,
        "stored_name": stored_name,
        "added_at": _now(),
    }
    rows = _read_store(root, "attachments")
    rows.append(item)
    try:
        _commit_tables(
            root,
            {"attachments": rows},
            audit=("create", "attachment", attachment_id, None, item),
        )
    except OSError:
        destination.unlink(missing_ok=True)
        raise
    return item


def list_attachments(root: Path, record_id: str) -> list[dict[str, str]]:
    _require_store(root)
    return [
        row for row in _read_store(root, "attachments") if row["record_id"] == record_id
    ]


def remove_attachment(root: Path, attachment_id: str) -> None:
    _require_store(root)
    rows = _read_store(root, "attachments")
    item = next((row for row in rows if row["attachment_id"] == attachment_id), None)
    if item is None:
        raise DataIntegrityError("Attachment was not found.")
    rows.remove(item)
    _commit_tables(
        root,
        {"attachments": rows},
        audit=("delete", "attachment", attachment_id, item, None),
    )
    stored_path = Path(root) / "attachments" / item["stored_name"]
    stored_path.unlink(missing_ok=True)


def create_backup(root: Path) -> Path:
    _require_store(root)
    root = Path(root)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    target = root / "backups" / f"backup-{stamp}"
    target.mkdir(parents=True, exist_ok=False)
    try:
        for filename, _ in STORE_FILES.values():
            shutil.copy2(root / filename, target / filename)
        legacy = root / "student_violations.csv"
        if legacy.exists():
            shutil.copy2(legacy, target / legacy.name)
        attachments = root / "attachments"
        if attachments.is_dir():
            shutil.copytree(attachments, target / "attachments")
    except OSError:
        shutil.rmtree(target)
        raise
    return target


def import_collection(root: Path, collection: str, source: Path) -> int:
    """Import student, violation, or clearance rows from CSV or first-sheet XLSX."""
    _require_store(root)
    if collection not in IMPORT_FIELDS:
        raise ValueError("Choose Students, Violations, or Clearance history.")
    fields, required_fields = IMPORT_FIELDS[collection]
    imported = _read_table_import(source, fields, required_fields)
    current = _read_store(root, collection)
    records = list(current)
    if collection == "students":
        positions = {row["student_id"]: index for index, row in enumerate(records)}
        for row in imported:
            student_id = row["student_id"]
            if student_id in positions:
                previous = records[positions[student_id]]
                records[positions[student_id]] = {
                    field: row.get(field, "") or previous.get(field, "")
                    for field in STUDENT_FIELDS
                }
            else:
                positions[student_id] = len(records)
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
    elif collection == "violations":
        known_students = {row["student_id"] for row in _read_store(root, "students")}
        missing_students = sorted(
            {row["student_id"] for row in imported} - known_students
        )
        if missing_students:
            raise ImportValidationError(
                "The following student IDs are not in the local student list: "
                + ", ".join(missing_students)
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
        known_students = {row["student_id"] for row in _read_store(root, "students")}
        missing_students = sorted(
            {row["student_id"] for row in imported} - known_students
        )
        if missing_students:
            raise ImportValidationError(
                "The following student IDs are not in the local student list: "
                + ", ".join(missing_students)
            )
        if any(row["event_type"] not in ("Clearance", "Graduation") for row in imported):
            raise ImportValidationError(
                "Clearance history event_type must be Clearance or Graduation."
            )
        records.extend({**row, "event_id": str(uuid.uuid4())} for row in imported)

    _commit_tables(
        root,
        {collection: records},
        audit=("import", collection, str(uuid.uuid4()), None, {"count": len(imported)}),
    )
    return len(imported)


def export_collection(
    root: Path, collection: str, destination: Path, *, excel: bool = False
) -> int:
    _require_store(root)
    if collection not in STORE_FILES or collection == "attachments":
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
    if not (Path(root) / STORE_FILES["students"][0]).is_file():
        initialize_store(Path(root))


def _ensure_store_files(root: Path) -> None:
    for filename, fields in STORE_FILES.values():
        path = root / filename
        if not path.exists():
            _write_csv_atomic(path, fields, [])


def _read_store(root: Path, collection: str) -> list[dict[str, str]]:
    if collection not in STORE_FILES:
        raise ValueError(f"Unknown data collection: {collection}")
    path = Path(root) / STORE_FILES[collection][0]
    fields = STORE_FILES[collection][1]
    if not path.exists():
        return []
    try:
        with path.open("r", encoding="utf-8-sig", newline="") as source:
            reader = csv.DictReader(source)
            actual_fields = reader.fieldnames or []
            backward_compatible_fields = (
                collection == "students"
                and actual_fields == list(fields[:-1])
            )
            if actual_fields != list(fields) and not backward_compatible_fields:
                raise ImportValidationError(
                    f"{path.name} has an unexpected schema. Restore a backup or export its data first."
                )
            return [
                {field: (row.get(field) or "") for field in fields}
                for row in reader
            ]
    except (OSError, UnicodeError, csv.Error) as error:
        raise ImportValidationError(f"Could not read {path.name}: {error}") from error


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
            staged[destination] = _stage_csv(destination, STORE_FILES[collection][1], records)
        originals = {
            destination: destination.read_bytes() if destination.exists() else None
            for destination in staged
        }
        replaced: list[Path] = []
        try:
            for destination, temporary_path in staged.items():
                os.replace(temporary_path, destination)
                replaced.append(destination)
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


def _write_csv_atomic(
    destination: Path,
    fields: Iterable[str],
    records: Iterable[dict[str, str]],
) -> None:
    temporary_path = _stage_csv(destination, fields, records)
    try:
        os.replace(temporary_path, destination)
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
    except OSError:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)
        raise
