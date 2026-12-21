import unittest

from app import (
    _course_option_counts,
    _filter_courses,
    _filter_students,
    _filter_violation_records,
    _same_class_repeat_count,
    _student_semesters,
    _student_year_levels,
    _violation_class_amounts,
    _violation_table_values,
)


class ViolationSearchTests(unittest.TestCase):
    def test_search_filters_violation_rows_by_name_or_student_id(self) -> None:
        ada_record = {
            "student_key": "ada-key",
            "student_first_name": "Ada",
            "student_surname": "Lovelace",
        }
        grace_record = {
            "student_key": "grace-key",
            "student_first_name": "Grace",
            "student_surname": "Hopper",
        }
        records = [ada_record, grace_record]
        students_by_key = {
            "ada-key": {
                "full_name": "Ada Lovelace",
                "student_id": "OSA-1001",
            },
            "grace-key": {
                "full_name": "Grace Hopper",
                "student_id": "OSA-2002",
            },
        }

        self.assertEqual(
            _filter_violation_records(records, students_by_key, "lov"),
            [ada_record],
        )
        self.assertEqual(
            _filter_violation_records(records, students_by_key, "osa-2002"),
            [grace_record],
        )
        self.assertEqual(
            _filter_violation_records(records, students_by_key, ""),
            records,
        )
        self.assertEqual(
            _filter_violation_records(records, students_by_key, "not found"),
            [],
        )

    def test_violation_table_values_follow_displayed_column_order(self) -> None:
        record = {
            "date": "2026-01-02",
            "student_first_name": "Ada",
            "student_surname": "Lovelace",
            "course": "Mathematics",
            "year_level": "Second year",
            "section": "B",
            "violation_type": "Tardiness",
            "violation_class": "Minor",
            "school_year": "2025-2026",
            "semester": "Summer",
        }

        self.assertEqual(
            _violation_table_values(record),
            (
                "2026-01-02",
                "Ada Lovelace",
                "Mathematics",
                "Second year",
                "B",
                "Tardiness",
                "Minor",
                "2025-2026",
                "Summer",
            ),
        )


class StudentSearchTests(unittest.TestCase):
    def test_search_filters_students_by_name_or_id(self) -> None:
        ada = {
            "full_name": "Ada Lovelace",
            "student_id": "OSA-1001",
        }
        grace = {
            "full_name": "Grace Hopper",
            "student_id": "OSA-2002",
        }
        students = [ada, grace]

        self.assertEqual(_filter_students(students, "lov"), [ada])
        self.assertEqual(_filter_students(students, "osa-2002"), [grace])
        self.assertEqual(_filter_students(students, ""), students)
        self.assertEqual(_filter_students(students, "not found"), [])


class CourseSearchTests(unittest.TestCase):
    def test_search_filters_courses_by_name(self) -> None:
        arts = ({"course_name": "Bachelor of Arts"}, 2, 2, 1)
        science = ({"course_name": "Computer Science"}, 3, 2, 0)
        courses = [arts, science]

        self.assertEqual(_filter_courses(courses, "computer"), [science])
        self.assertEqual(_filter_courses(courses, ""), courses)
        self.assertEqual(_filter_courses(courses, "no match"), [])

    def test_course_option_counts_count_unique_semesters_and_summer_separately(self) -> None:
        periods = [
            {"school_year": "2025-2026", "semester": "Semester 1"},
            {"school_year": "2025-2026", "semester": "Semester 2"},
            {"school_year": "2025-2026", "semester": "Summer"},
            {"school_year": "2026-2027", "semester": "Semester 1"},
            {"school_year": "2026-2027", "semester": "Semester 2"},
            {"school_year": "2026-2027", "semester": "summer"},
        ]

        self.assertEqual(
            _course_option_counts(["1", "2", "3"], periods),
            (3, 2, 1),
        )


class StudentViolationSummaryTests(unittest.TestCase):
    def setUp(self) -> None:
        self.violations = [
            {
                "student_key": "student-a",
                "year_level": "1",
                "semester": "Semester 1",
                "violation_class": "Minor",
            },
            {
                "student_key": "student-a",
                "year_level": "1",
                "semester": "Summer",
                "violation_class": "Minor",
            },
            {
                "student_key": "student-a",
                "year_level": "2",
                "semester": "Semester 1",
                "violation_class": "Major",
            },
            {
                "student_key": "student-a",
                "year_level": "1",
                "semester": "Semester 1",
                "violation_class": "Major",
            },
            {
                "student_key": "student-b",
                "year_level": "1",
                "semester": "Semester 1",
                "violation_class": "Minor",
            },
        ]

    def test_class_amounts_apply_year_and_semester_filters(self) -> None:
        self.assertEqual(
            _violation_class_amounts(self.violations, "All years", "Semester 1"),
            [("Major", 2), ("Minor", 3)],
        )
        self.assertEqual(
            _violation_class_amounts(self.violations, "1", "All semesters"),
            [("Major", 1), ("Minor", 3)],
        )
        self.assertEqual(
            _violation_class_amounts(self.violations, "1", "Summer"),
            [("Minor", 1)],
        )

    def test_years_and_semesters_include_latest_records_and_summer(self) -> None:
        student = {"year_level": "3"}
        self.assertEqual(
            _student_year_levels(student, self.violations),
            ["1", "2", "3"],
        )
        self.assertEqual(
            _student_semesters(self.violations, "1"),
            ("Semester 1", "Summer"),
        )

    def test_repeat_count_is_scoped_to_student_class_year_and_semester(self) -> None:
        self.assertEqual(
            _same_class_repeat_count(
                self.violations,
                "student-a",
                "Minor",
                "1",
                "Semester 1",
            ),
            1,
        )


if __name__ == "__main__":
    unittest.main()
