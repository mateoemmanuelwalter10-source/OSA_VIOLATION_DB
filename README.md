# Student Violation Database

A small Windows desktop application for keeping student violation records in a local CSV file. It does not define violation rules or automate disciplinary decisions.

After creating or importing the database, the app opens a home page with navigation to **Violation Management**, **Student Management**, **Report Management**, and **Data Management**. The existing record list and entry form are in Violation Management. Student Management and Report Management are clearly marked as not implemented; Data Management currently shows the local CSV location. The interface uses a high-contrast navy, gold, and white palette with readable labels and text-based navigation.

## Run from source

Install Python 3.10 or later, then install the dependency:

```powershell
python -m pip install -r requirements.txt
```

Double-click `app.pyw` to open the desktop window without a terminal, or run `python app.py` from PowerShell.

## Build a click-to-run Windows app

Double-click `build.bat`. It installs the requirements and PyInstaller, then creates `dist\StudentViolationDatabase.exe`. Copy the executable to a writable folder and double-click it to run. The database is stored as `student_violations.csv` beside the executable (or beside `app.py` when run from source).

## First launch and data format

When no local database exists, choose **Create blank database**, **Import CSV or Excel**, or **Cancel**. Cancel closes setup without creating a file. Import errors explain what needs fixing and leave setup open so another file can be selected.

The local database is always CSV with these columns:

```text
student_id,student_name,violation_description,date,notes
```

Imported CSV and `.xlsx` workbooks must contain `student_id`, `student_name`, `violation_description`, and `date` headers. `notes` is optional. Excel imports read the first worksheet and save its records into the local CSV; macros, formatting, formulas without cached values, and other worksheets are not preserved. Older `.xls` workbooks are not supported; save them as `.xlsx` or `.csv` first.

## Tests

Run the focused database tests with:

```powershell
python -m unittest discover -s tests -v
```
