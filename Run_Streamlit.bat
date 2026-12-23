@echo off
setlocal
cd /d "%~dp0"
if not exist "app.py" goto missing
if exist "C:\Python314\python.exe" (
  "C:\Python314\python.exe" -I start.py
  goto done
)
where py >nul 2>&1
if errorlevel 1 (
  python -I start.py
) else (
  py -3 -I start.py
)
:done
if errorlevel 1 pause
exit /b
:missing
echo Extract the entire ZIP and run this file from the extracted folder.
pause
