# Student Violation Database

A Windows desktop app for Office of Student Affairs staff to maintain college student records, manually log violation entries, and view student history. It stores data locally in CSV files. It does not determine guilt, choose sanctions, grant clearance, or make disciplinary decisions.

The home page includes counts of student records, violation entries, and clearance/graduation history entries. These are informational counts only; student profiles also group violation entries by staff-selected class, term, and school year without applying counting or reset rules.

## Student and violation records

- Add, search, update, and delete student records. Students with linked violation or clearance/graduation history cannot be deleted, which protects their record history.
- Store an optional **RFID/card ID** separately from the official student number. During new student entry, staff can tap/type a card into the card-ID field, review the prefilled form, and explicitly save it. In Student Management or before adding a violation, tap/type a card ID (or official student number) and press Enter to show the matched student. Manual search remains available.
- Card IDs must be unique and cannot equal another student's official number. Duplicate assignments and ambiguous scans are reported; scans never create or save student or violation records. The app only accepts text from a keyboard-emulating USB reader, and has no reader autodetection, hardware protocol, or SDK integration. No specific reader compatibility is claimed.
- Log a violation only after selecting an existing student. The handbook violation names and class alternatives are available as staff-selectable choices. Where the handbook lists alternatives, staff must select the applicable class manually. All class selections require staff confirmation; the app does not infer a class.
- Review a student's violation history and manually recorded clearance or graduation history. History entries record only a category, date, optional term/school year, and staff note—not a clearance status or graduation decision.
- Attach PDFs, images, and common document files to a violation entry. The app copies them to its local `attachments` folder. Video attachments are not accepted. Entries with attachments cannot be deleted until attachments are removed.
- Create a local backup of CSV tables and copied attachments. Student, violation, clearance/graduation, and edit-history data can be imported from CSV/XLSX and exported to CSV or XLSX. Violation imports must reference student IDs already in the local student directory; invalid references prevent the batch from being imported.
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

Double-click `build.bat`. It installs the requirements and PyInstaller, then creates `dist\StudentViolationDatabase.exe`. Copy the executable to a writable folder and double-click it to run. CSV data, backups, and attachments are stored beside the executable (or beside `app.py` when run from source). Keep that folder writable and back it up elsewhere for protection against device loss; local files are not encrypted by the app.

## First launch and data format

When no local database exists, choose **Create blank database**, **Import CSV or Excel**, or **Cancel**. Cancel closes setup without creating a file. Import errors explain what needs fixing and leave setup open so another file can be selected. Existing `student_violations.csv` files from the earlier app version are retained and migrated into the new student/violation tables on first launch.

The app's local tables are CSV:

```text
students.csv:
student_id,full_name,college,program,year_level,notes,rfid_id

violations.csv:
record_id,student_id,date,term,school_year,violation_code,violation_name,selected_class,description,notes,legacy_record_id

clearance_history.csv:
event_id,student_id,event_type,event_date,term,school_year,notes
```

The first-run legacy import accepts CSV or `.xlsx` containing `student_id`, `student_name`, `violation_description`, and `date` headers. For Data Management imports, the selected table's CSV headers must match its field names; student IDs and full names, violation student ID/date/name, or clearance history student ID/type/date are required as applicable. Excel imports read the first worksheet; formatting, macros, and formulas without cached values are not preserved. Older `.xls` workbooks are not supported; save them as `.xlsx` or `.csv` first.

## Tests

Run the focused database tests with:

```powershell
python -m unittest discover -s tests -v
```
