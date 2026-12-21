# Student Violation Database

A Windows desktop app for Office of Student Affairs staff to maintain college student records, manually log violation entries, and view student history. It stores data locally in CSV files. It does not determine guilt, choose sanctions, grant clearance, or make disciplinary decisions.

The home page includes counts of student records, violation entries, and clearance/graduation history entries. These are informational counts only; student profiles also group violation entries by staff-selected class, year level, and semester without applying counting or reset rules.

## Student and violation records

- Add, search by student name, update, and delete student records. Search results open the student information view when selected. The profile displays student details and a class-level count summary beside the complete violation history. Students with linked violation or clearance/graduation history cannot be deleted.
- Student profiles store official student number, full and split name, college, program, course, section, year level, contact number, and notes. Contact number is optional and is preserved in student import/export. Existing optional RFID/card identifiers remain in storage only for backwards compatibility; there is no RFID/tap UI or lookup flow.
- Violation history is newest first and shows Year Level, Semester, Offense Number, Violation Class Level, and Date. The class-level summary can be filtered by year level and semester; **All years** ignores the semester filter. The year level defaults to the latest recorded year, and the most recently selected semester filter is remembered per signed-in user in memory until the app exits. Selecting a history row opens the complete record, including the incident snapshots, violation details, same-class count for that student and term, manually entered course of action, subject teacher, and system user who entered it. Students with no entries show **Clean History**.
- Manage courses in **Course Management**. Each course owns its allowed year levels and configured school years/semester choices; calendar periods are not global. Summer can be configured as an optional short-term semester. Adding a course offers direct calendar setup. Courses are archived rather than deleted, and a calendar period referenced by a violation cannot be removed or changed.
- Log a violation only after selecting an existing student and course. The incident date defaults to the computer's local date, but the academic year and semester are selected manually from that course's configured periods; date ranges are reference information and do not determine a term. Course calendars can include **Summer**, an optional short-term semester. If there are no configured periods, staff must configure the calendar or explicitly mark it missing.
- Violation CSV rows retain the internal student UUID and incident-time snapshots: first/surname, course, section, year level, incident date, school year/semester, violation type/class, additional information, staff comments, course of action, subject teacher, and the signed-in user who entered the record. The official student number remains on the student profile, not in violation history listings.
- **Report Management** starts with Year-Level, Semester, or Student Violation History categories. The report builder asks for the relevant year level, school year/semester, student, and optional course/section filters, then previews matching saved records. It saves a landscape PDF locally and can send that saved PDF to the Windows default print handler. Reports reproduce staff-entered records and do not infer sanctions or make disciplinary decisions.
- Review a student's violation history and manually recorded clearance or graduation history. History entries record only a category, date, optional term/school year, and staff note—not a clearance status or graduation decision.
- Student profiles include a separate manual clearance-review log with reviewer identity, review date/time, and a freeform note/result. It records OSA's review only; the app does not grant or deny clearance.
- **Admin Management** is available only to signed-in administrators. It centralizes account creation, temporary password resets, role changes, recovery-key rotation, and database master-key access; showing the master key requires confirming the administrator's current password. Recovery and master keys are shown through the existing one-time disclosure flow.
- After 10 minutes without keyboard, mouse, or wheel activity, a translucent standby overlay plays a lightweight air-hockey simulation using the school seal as the puck. Two simple paddles update on a 100 ms timer; any input dismisses the overlay. It runs only while the signed-in workspace is idle and does not use a worker thread.
- Each student has a generated, stable internal record key used to link violation, clearance-history, and new edit-history entries. The official student number is not used as a relationship key; it remains on the student record for staff lookup and confirmation. Changing it does not break linked history. Violation/history listings show names and incident details, not the official number.
- Create and restore a full local backup of CSV tables, course calendars, all violation records, and edit history. Restore first validates and previews counts, asks for confirmation, and creates a safety backup of current data. Student, violation, clearance/graduation, review-log, and edit-history data can be exported to CSV or XLSX; courses and calendars can also be exported.
- CSV/XLSX imports show a row preview and validation warnings before the staff member confirms. Duplicate official student numbers and incomplete rows are flagged; legacy historical violation links resolve by official student number only, never by RFID/card ID or internal key. Invalid student/course/calendar links block import, while unmatched semester labels are explicitly flagged for review.
- Database startup, sign-in, major record-list loads, and data import/export and backup workflows run in background tasks with a transparent loading indicator hosted by a separate helper process. It keeps animating if the OSA UI thread hangs, but cannot animate during a Windows-wide freeze.
- Local accounts require username/password sign-in. The first administrator chooses their own password during first-run onboarding; no shared default credential is shipped. Administrators retain all normal student and violation features, and additionally can create accounts, promote/demote account roles, and reset other users' passwords. These management actions are audited, and the last active administrator cannot be demoted. A reset password is temporary: the user must choose a new password at their next sign-in before records open. Passwords use unique-salt PBKDF2-HMAC-SHA256 hashes, never plaintext or reversible encryption, with a 6-character minimum.
- Initial administrator setup generates a high-entropy, one-time recovery key. It is shown once; store it separately from the computer and data folder. Only a salted verifier is stored in `accounts.csv`, so the key cannot be retrieved from the app. If locked out, enter the admin username, recovery key, and a new password locally; recovery consumes the key and rotates it, showing the replacement once. Existing administrators without a key receive one at their next successful sign-in; a signed-in administrator can also rotate a lost/compromised key from Admin Management. Losing both the password and recovery key has no app bypass; preserve the data folder and contact the organization's authorized local system custodian rather than editing account hashes or deleting account files.
- Startup encrypts account records, student numbers, edit-history snapshots, and the legacy violation file at rest with AES-GCM. Passwords remain salted PBKDF2-HMAC-SHA256 hashes; encryption does not replace hashing. The master key is protected for the current Windows user with DPAPI, and administrators can retrieve it after confirming their password. Register another Windows installation by copying the database and entering the same master key; this copies data but does not synchronize devices. Full backups encrypt every included table. Legacy plaintext backups can still be previewed and restored. CSV/XLSX exports are user-created plaintext files and should be stored securely.
- Data files, account hashes, and backups also receive restrictive local file permissions (current Windows user plus SYSTEM/Administrators on Windows; owner-only on POSIX).
- Edit history records local create, update, delete, and import actions with before/after values. New violation entries record the signed-in OSA user as “noted by”; legacy records keep this field blank rather than guessing.

**Handbook notes:** The choices are a transcription of the supplied college handbook's Student Code of Discipline, Article V (printed pages 89–94). The app stores the violation label and a manually selected class only; it does not implement the handbook's sanction table or decision process. Some OCR text is unclear: the sexual-harassment subsection number, the handbook's “for review” note for misuse of school uniform, and the spelling of “cyber voyeurism” are called out in the selection guidance or source comments for human verification. No class, term, school-year, guilt, sanction, or clearance counting/reset rule is inferred.

**Not implemented:** Automated disciplinary workflows, decision-making, and count-based sanction/clearance recommendations are not included. XLSX import reads the first worksheet; XLS and macro/formula preservation are not supported.

## Run from source

Install Python 3.10 or later, then install the dependency:

```powershell
python -m pip install -r requirements.txt
```

Double-click `app.pyw` to open the desktop window without a terminal, or run `python app.py` from PowerShell.

## Build a click-to-run Windows app

Double-click `build.bat`. It installs the requirements and PyInstaller, bundles the transparent DYCI seal, then creates `dist\StudentViolationDatabase.exe`. The school name uses an available serif system font with a Windows serif fallback. Copy the executable to a writable folder and double-click it to run. CSV data and backups are stored beside the executable (or beside `app.py` when run from source). Keep that folder writable and store the master key separately from it.

## First launch and data format

When no local database exists, choose **Create blank database**, **Import CSV or Excel**, or **Cancel**. After setup or import, the app encrypts protected data and asks you to save the master key before creating the first administrator account. Existing plaintext stores are encrypted on first launch without overwriting their records. On another Windows installation, copy the database folder and enter its master key to register that installation. Existing `student_violations.csv` files and older local stores migrate on first launch; stores through schema v6 migrate to schema v9 without deleting their records, leaving new account security fields safely defaulted where unavailable. Schema v7 stores remove obsolete attachment storage, and the schema v8-to-v9 migration removes punishment tracking fields from violation records while retaining staff-entered course-of-action data and other tables. Existing student-number links migrate only when each legacy reference matches exactly one student; ambiguous links stop startup with an actionable error. An upgraded store without accounts requires initial administrator setup before records can be opened.

The app's local tables are CSV (schema v9):

```text
students.csv:
student_key,student_id,full_name,first_name,surname,college,program,course_key,section,year_level,notes,rfid_id,contact_number

courses.csv:
course_key,course_name,archived,year_levels

course_calendar.csv:
period_key,course_key,school_year,semester,start_date,end_date

violations.csv:
record_id,student_key,course_key,calendar_period_key,student_surname,student_first_name,course,section,date,school_year,semester,year_level,violation_code,violation_type,violation_class,additional_information,course_of_action,calendar_missing,notes,legacy_record_id,subject_teacher,noted_by

clearance_history.csv:
event_id,student_key,event_type,event_date,term,school_year,notes

clearance_reviews.csv:
review_id,student_key,reviewer_name,reviewed_at,review_note

accounts.csv:
user_id,full_name,username,password_salt,password_hash,iterations,role,created_at,active,must_change_password,recovery_salt,recovery_hash
```

The first-run legacy import accepts CSV or `.xlsx` containing `student_id`, `student_name`, `violation_description`, and `date` headers. Older local stores are migrated to the current schema; schema v7 migration removes obsolete attachment storage, and schema v8 migration drops punishment status/date columns from violations while retaining the staff-entered course of action. Historical snapshots that were never recorded are left blank rather than inferred from a student's current profile. Current-format violation and clearance imports retain explicit internal student-key links; older historical files containing `student_id` are linked only by exact official student number. RFID/card IDs are never used as student matches. Excel imports read the first worksheet; formatting, macros, and formulas without cached values are not preserved. Older `.xls` workbooks are not supported; save them as `.xlsx` or `.csv` first.

## Tests

Run the focused database tests with:

```powershell
python -m unittest discover -s tests -v
```
