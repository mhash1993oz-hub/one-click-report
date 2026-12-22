@echo off
rem Double click this file to make the report.
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
  echo Python is not installed. Get it from https://www.python.org/downloads/ then try again.
  pause
  exit /b 1
)
py -c "import openpyxl, xlsxwriter" 2>nul || py -m pip install --user -r requirements.txt
py make_report.py open
if errorlevel 1 echo The report was not made. Read the message above.
pause
