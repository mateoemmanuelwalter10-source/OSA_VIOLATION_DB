@echo off
setlocal
cd /d "%~dp0"

python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 exit /b %errorlevel%

python -m PyInstaller --noconfirm --clean --onefile --windowed --name StudentViolationDatabase --distpath dist --workpath build --specpath build --add-data "%CD%\assets\dyci_seal.png;assets" app.py
if errorlevel 1 exit /b %errorlevel%

echo.
echo Application created at dist\StudentViolationDatabase.exe
echo Keep student_violations.csv in the same folder as the executable.
endlocal
