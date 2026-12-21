import tempfile
import unittest
from pathlib import Path

from violation_reports import (
    filter_violation_records,
    suggested_pdf_filename,
    write_violation_history_pdf,
)


class ViolationReportTests(unittest.TestCase):
    def setUp(self) -> None:
        self.records = [
            {
                "record_id": "record-1",
                "student_key": "student-1",
                "student_first_name": "Ada",
                "student_surname": "Lovelace",
                "course": "Computer Science",
                "year_level": "2",
                "section": "A",
                "school_year": "2025-2026",
                "semester": "Summer",
                "date": "2026-01-02",
                "violation_code": "4.1",
                "violation_type": "Tardiness",
                "violation_class": "Minor",
                "additional_information": "Arrived late",
                "course_of_action": "Staff-entered action",
                "subject_teacher": "Subject Teacher",
                "noted_by": "OSA Staff",
                "notes": "",
            },
            {
                "record_id": "record-2",
                "student_key": "student-2",
                "student_first_name": "Grace",
                "student_surname": "Hopper",
                "course": "Computer Science",
                "year_level": "1",
                "section": "B",
                "school_year": "2025-2026",
                "semester": "Semester 1",
                "date": "2025-09-10",
                "violation_code": "4.2",
                "violation_type": "Uniform",
                "violation_class": "Minor",
                "additional_information": "",
                "course_of_action": "",
                "subject_teacher": "",
                "noted_by": "",
                "notes": "",
            },
        ]

    def test_filters_match_selected_report_criteria(self) -> None:
        self.assertEqual(
            filter_violation_records(
                self.records,
                {
                    "course": "Computer Science",
                    "year_level": "2",
                    "semester": "Summer",
                },
            ),
            [self.records[0]],
        )
        self.assertEqual(
            filter_violation_records(
                self.records,
                {"student_key": "student-2", "school_year": "2025-2026"},
            ),
            [self.records[1]],
        )
        self.assertEqual(
            filter_violation_records(self.records, {"section": ""}),
            self.records,
        )

    def test_suggested_pdf_filename_is_safe_and_descriptive(self) -> None:
        self.assertEqual(
            suggested_pdf_filename(
                "student-history",
                {"Student": "Ada Lovelace / 1001"},
            ),
            "student-history-ada-lovelace-1001.pdf",
        )

    def test_pdf_contains_selected_history_and_handles_empty_reports(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "report.pdf"
            write_violation_history_pdf(
                path,
                self.records[:1],
                title="Student Violation History Report",
                criteria={"Student": "Ada Lovelace", "School year": "2025-2026"},
                students_by_key={},
                generated_by="OSA Staff",
                generated_at="2026-12-21 22:00",
            )
            self.assertTrue(path.read_bytes().startswith(b"%PDF-"))
            self.assertGreater(path.stat().st_size, 500)

            empty_path = Path(directory) / "empty.pdf"
            write_violation_history_pdf(
                empty_path,
                [],
                title="Year Level Violation Report",
                criteria={"Year level": "2"},
                students_by_key={},
                generated_by="OSA Staff",
                generated_at="2026-12-21 22:00",
            )
            self.assertTrue(empty_path.read_bytes().startswith(b"%PDF-"))


if __name__ == "__main__":
    unittest.main()
