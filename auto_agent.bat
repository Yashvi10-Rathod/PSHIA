@echo off
chcp 65001 >nul
setlocal
set PYTHONIOENCODING=utf-8

:: Locate Python binary
set "PY_BIN="
where python >nul 2>&1 && set "PY_BIN=python"
if "%PY_BIN%"=="" (
    if exist "C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe" (
        set "PY_BIN=C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe"
    )
)
if "%PY_BIN%"=="" (
    where py >nul 2>&1 && set "PY_BIN=py"
)

if "%PY_BIN%"=="" (
    echo [!] Error: Python executable not found.
    pause
    goto :eof
)

echo ==============================================================================
echo    GUJARAT POLICE -- 100%% AUTONOMOUS SHIFT HANDOVER & DISPATCH SYSTEM
echo    [Zero-Command Mode: Drop Excel File -> Agent Executes Everything]
echo ==============================================================================

if "%~1"=="" (
    echo [*] No specific file specified. Auto-detecting latest shift roster...
    "%PY_BIN%" -m src.cli --auto
) else (
    echo [*] Ingesting provided handover data file: "%~1"
    "%PY_BIN%" -m src.cli --auto "%~1"
)

echo.
echo ==============================================================================
echo   [+] Execution complete. All officer duties dispatched and email reminders sent.
echo ==============================================================================
pause
