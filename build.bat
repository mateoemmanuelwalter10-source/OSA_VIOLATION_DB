@echo off
setlocal

python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 exit /b %errorlevel%

python -m PyInstaller --noconfirm --clean --onefile --windowed --name StudentViolationDatabase --distpath dist --workpath build --specpath build app.py
if errorlevel 1 exit /b %errorlevel%

echo.
echo Application created at dist\StudentViolationDatabase.exe
echo Keep student_violations.csv in the same folder as the executable.
endlocal
