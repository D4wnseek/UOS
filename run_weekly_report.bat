@echo off
setlocal

set "SCRIPT_DIR=%~dp0"
cd /d "%SCRIPT_DIR%"

if exist "%SCRIPT_DIR%\.vendor" (
    if defined PYTHONPATH (
        set "PYTHONPATH=%SCRIPT_DIR%\.vendor;%PYTHONPATH%"
    ) else (
        set "PYTHONPATH=%SCRIPT_DIR%\.vendor"
    )
)

set "OUTPUT_FILE="
if not "%~1"=="" set "OUTPUT_FILE=%~f1"

if not exist "%SCRIPT_DIR%generate_weekly_report.py" (
    echo Missing script: "%SCRIPT_DIR%generate_weekly_report.py"
    exit /b 1
)

where python >nul 2>nul
if %errorlevel%==0 (
    if defined OUTPUT_FILE (
        python "%SCRIPT_DIR%generate_weekly_report.py" --output "%OUTPUT_FILE%"
    ) else (
        python "%SCRIPT_DIR%generate_weekly_report.py"
    )
    exit /b %errorlevel%
)

where py >nul 2>nul
if %errorlevel%==0 (
    if defined OUTPUT_FILE (
        py -3 "%SCRIPT_DIR%generate_weekly_report.py" --output "%OUTPUT_FILE%"
    ) else (
        py -3 "%SCRIPT_DIR%generate_weekly_report.py"
    )
    exit /b %errorlevel%
)

echo Python 3 was not found.
exit /b 1
