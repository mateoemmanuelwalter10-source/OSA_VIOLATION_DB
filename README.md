# Student Violation Database

A Windows desktop app for Office of Student Affairs staff to maintain college student records, manually log violation entries, and view student history. It stores data locally in CSV files. It does not determine guilt, choose sanctions, grant clearance, or make disciplinary decisions.

The home page includes counts of student records, violation entries, and clearance/graduation history entries. These are informational counts only; student profiles also group violation entries by staff-selected class, term, and school year without applying counting or reset rules.

## Student and violation records

- Add, search, update, and delete student records. Students with linked violation or clearance/graduation history cannot be deleted, which protects their record history.
- Store an optional **RFID/card ID** separately from the official student number. During new student entry, staff can tap/type a card into the card-ID field, review the prefilled form, and explicitly save it. In Student Management or before adding a violation, tap/type a card ID (or official student number) and press Enter to show the matched student. Manual search remains available.
- Card IDs must be unique and cannot equal another student's official number. Duplicate assignments and ambiguous scans are reported; scans never create or save student or violation records. The app only accepts text from a keyboard-emulating USB reader, and has no reader autodetection, hardware protocol, or SDK integration. No specific reader compatibility is claimed.
- Manage courses in **Course Management**. Each course owns its configured school years and semester date ranges; calendar periods are not global. Adding a course offers direct calendar setup. Courses are archived rather than deleted, and a calendar period referenced by a violation cannot be removed or changed.
- Log a violation only after selecting an existing student and course. The incident date defaults to the computer's local date; a matching semester is suggested from that course's configured ranges and refreshed when date/course changes. Staff can manually select another configured period. If none matches, the app does not invent a semester: staff must configure the calendar or explicitly save with a missing-calendar flag.
- Violation CSV rows retain the internal student UUID and incident-time snapshots: first/surname, course, section, year level, incident date, school year/semester, violation type/class, additional information, staff comments, and course of action. The student number remains for lookup and profile confirmation, not in violation history rows or listings.
- **Punishment Tracking** is separate from case/investigation status. OSA staff manually set implementation status to Active, Finished, or Unreported. Unreported means completion is expected but has not been reported/confirmed or the punishment may not have been carried out. A blank status remains unset until staff records one; the app does not infer completion, overdue status, sanctions, or count resets.
- Punishment records may also store staff-entered assigned, expected completion, and completion-reported dates. Dates are informational only and never update the implementation status.
- Review a student's violation history and manually recorded clearance or graduation history. History entries record only a category, date, optional term/school year, and staff note—not a clearance status or graduation decision.
- Student profiles include a separate manual clearance-review log with reviewer identity, review date/time, and a freeform note/result. It records OSA's review only; the app does not grant or deny clearance.
- Attach PDFs, images, and common document files to a violation entry. The app copies them to its local `attachments` folder. Video attachments are not accepted. Entries with attachments cannot be deleted until attachments are removed.
- Each student has a generated, stable internal record key used to link violation, clearance-history, and new edit-history entries. The official student number is not used as a relationship key; it remains on the student record for staff lookup and confirmation. Changing it does not break linked history. Violation/history listings show names and incident details, not the official number.
- Create and restore a full local backup of CSV tables, course calendars, all violation records, copied attachments, and edit history. Restore first validates and previews counts, asks for confirmation, and creates a safety backup of current data. Student, violation, clearance/graduation, review-log, and edit-history data can be exported to CSV or XLSX; courses and calendars can also be exported.
- CSV/XLSX imports show a row preview and validation warnings before the staff member confirms. Duplicate official student numbers and incomplete rows are flagged; legacy historical violation links resolve by official student number only, never by RFID/card ID or internal key. Invalid student/course/calendar links block import, while unmatched semester labels are explicitly flagged for review.
- Edit history records local create, update, delete, import, and attachment actions with before/after values. The app has no user login or separate staff identity tracking.

**Handbook notes:** The choices are a transcription of the supplied college handbook's Student Code of Discipline, Article V (printed pages 89–94). The app stores the violation label and a manually selected class only; it does not implement the handbook's sanction table or decision process. Some OCR text is unclear: the sexual-harassment subsection number, the handbook's “for review” note for misuse of school uniform, and the spelling of “cyber voyeurism” are called out in the selection guidance or source comments for human verification. No class, term, school-year, guilt, sanction, or clearance counting/reset rule is inferred.

**Not implemented:** Report Management remains a placeholder. Automated disciplinary workflows, decision-making, count-based sanction/clearance recommendations, and video evidence support are not included. XLSX import reads the first worksheet; XLS and macro/formula preservation are not supported. CSV and XLSX exports contain the selected table only, not attachment contents.

## Run from source

Install Python 3.10 or later, then install the dependency:

```powershell
python -m pip install -r requirements.txt
```

Double-click `app.pyw` to open the desktop window without a terminal, or run `python app.py` from PowerShell.

## Build a click-to-run Windows app

Double-click `build.bat`. It installs the requirements and PyInstaller, bundles the transparent DYCI seal, then creates `dist\StudentViolationDatabase.exe`. The school name uses an available serif system font with a Windows serif fallback; no additional runtime font or image library is required. Copy the executable to a writable folder and double-click it to run. CSV data, backups, and attachments are stored beside the executable (or beside `app.py` when run from source). Keep that folder writable and back it up elsewhere for protection against device loss; local files are not encrypted by the app.

## First launch and data format

When no local database exists, choose **Create blank database**, **Import CSV or Excel**, or **Cancel**. Cancel closes setup without creating a file. Import errors explain what needs fixing and leave setup open so another file can be selected. Existing `student_violations.csv` files from the earlier app version are retained and migrated into the new student/violation tables on first launch. Existing student-number links in violation and clearance-history CSVs are migrated to internal keys only when each legacy reference matches one student; missing or duplicate matches stop startup with an actionable migration error, leaving the source CSVs intact.

The app's local tables are CSV:

```text
students.csv:
student_key,student_id,full_name,first_name,surname,college,program,course_key,section,year_level,notes,rfid_id

courses.csv:
course_key,course_name,archived

course_calendar.csv:
period_key,course_key,school_year,semester,start_date,end_date

violations.csv:
record_id,student_key,course_key,calendar_period_key,student_surname,student_first_name,course,section,date,school_year,semester,year_level,violation_code,violation_type,violation_class,additional_information,course_of_action,punishment_status,punishment_assigned_date,punishment_expected_completion_date,punishment_completion_reported_date,calendar_missing,notes,legacy_record_id

clearance_history.csv:
event_id,student_key,event_type,event_date,term,school_year,notes

clearance_reviews.csv:
review_id,student_key,reviewer_name,reviewed_at,review_note
```

The first-run legacy import accepts CSV or `.xlsx` containing `student_id`, `student_name`, `violation_description`, and `date` headers. Older local stores are migrated to the current schema; historical snapshots that were never recorded are left blank rather than inferred from a student's current profile. Current-format violation and clearance imports retain explicit internal student-key links; older historical files containing `student_id` are linked only by exact official student number. RFID/card IDs are never used as student matches. Excel imports read the first worksheet; formatting, macros, and formulas without cached values are not preserved. Older `.xls` workbooks are not supported; save them as `.xlsx` or `.csv` first.

## Tests

Run the focused database tests with:

```powershell
python -m unittest discover -s tests -v
```
