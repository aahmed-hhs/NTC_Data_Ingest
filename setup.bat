@echo off
REM One-time setup: create venv, install the package, create a Desktop shortcut.
REM Does NOT run "playwright install" (blocked by the proxy) - uses installed Edge over CDP.
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment...
    py -3 -m venv .venv || python -m venv .venv
)
echo Installing package...
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -e .
if errorlevel 1 (
    echo.
    echo *** pip install failed. See messages above. ***
    pause
    exit /b 1
)

echo Creating folders from config...
".venv\Scripts\python.exe" -m ntc_data_ingest init

echo Creating Desktop shortcut...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$d=[Environment]::GetFolderPath('Desktop'); $s=(New-Object -ComObject WScript.Shell).CreateShortcut(\"$d\NTC Data Ingest.lnk\"); $s.TargetPath='%~dp0run_workflow.bat'; $s.WorkingDirectory='%~dp0'; $s.Save()"

echo.
echo Setup complete. Drop the RFI workbook into the inbox folder, then run run_workflow.bat
echo (or the "NTC Data Ingest" Desktop shortcut).
pause
