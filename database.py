import csv
import os
import tempfile
import zipfile
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


FIELDS = (
    "student_id",
    "student_name",
    "violation_description",
    "date",
    "notes",
)
REQUIRED_FIELDS = FIELDS[:-1]


class ImportValidationError(ValueError):
    """Raised when an import file cannot be used as a violation database."""


def create_database(destination: Path) -> None:
    """Create a new CSV database with the expected headers."""
    destination = Path(destination)
    if destination.exists():
        raise FileExistsError("A database file already exists.")

    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open("x", encoding="utf-8-sig", newline="") as output:
        csv.writer(output).writerow(FIELDS)


def import_database(source: Path, destination: Path) -> int:
    """Validate an input file and copy its records into the local CSV database."""
    source = Path(source)
    destination = Path(destination)
    records = _read_import(source)
    _write_records_atomically(destination, records)
    return len(records)


def load_records(database_path: Path) -> list[dict[str, str]]:
    """Read and validate the local CSV database."""
    return _read_import(Path(database_path), allow_empty_records=True)


def append_record(database_path: Path, record: dict[str, str]) -> None:
    """Append one complete violation record to the local CSV database."""
    missing = [field for field in REQUIRED_FIELDS if not record.get(field, "").strip()]
    if missing:
        raise ValueError("Student ID, student name, violation description, and date are required.")

    with Path(database_path).open("a", encoding="utf-8", newline="") as output:
        csv.DictWriter(output, fieldnames=FIELDS).writerow(
            {field: record.get(field, "").strip() for field in FIELDS}
        )


def _read_import(
    source: Path, *, allow_empty_records: bool = False
) -> list[dict[str, str]]:
    if not source.is_file():
        raise ImportValidationError("The selected file does not exist or is not a file.")

    suffix = source.suffix.lower()
    if suffix == ".csv":
        rows = _read_csv_rows(source)
    elif suffix == ".xlsx":
        rows = _read_xlsx_rows(source)
    else:
        raise ImportValidationError("Choose a CSV (.csv) or Excel workbook (.xlsx) file.")

    if not rows:
        raise ImportValidationError("The file is empty. Include a header row and at least one record.")

    raw_headers = rows[0]
    headers = [str(value).strip().lower() if value is not None else "" for value in raw_headers]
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


def _read_csv_rows(source: Path) -> list[list[str]]:
    try:
        with source.open("r", encoding="utf-8-sig", newline="") as input_file:
            return list(csv.reader(input_file))
    except (OSError, UnicodeError, csv.Error) as error:
        raise ImportValidationError(f"Could not read the CSV file: {error}") from error


def _read_xlsx_rows(source: Path) -> list[list[object]]:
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


def _cell_text(value: object) -> str:
    if value is None:
        return ""
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return str(value)


def _write_records_atomically(
    destination: Path, records: Iterable[dict[str, str]]
) -> None:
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
            writer = csv.DictWriter(output, fieldnames=FIELDS)
            writer.writeheader()
            writer.writerows(records)
        os.replace(temporary_path, destination)
    except OSError:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)
        raise
