@echo off
setlocal
cd /d "%~dp0"
set NO_PROXY=127.0.0.1,localhost
set no_proxy=127.0.0.1,localhost
".venv\Scripts\python.exe" -m ntc_data_ingest run %*
echo.
if errorlevel 1 (
    echo *** Workflow FAILED - see messages above. ***
) else (
    echo Workflow finished.
)
pause
