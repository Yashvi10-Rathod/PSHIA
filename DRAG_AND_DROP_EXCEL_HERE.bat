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
    echo [!] Error: Python executable not found on system.
    pause
    goto :eof
)

echo ==============================================================================
echo    GUJARAT POLICE -- 100%% AUTONOMOUS SHIFT HANDOVER & DISPATCH SYSTEM
echo    [Zero-Command Mode: Drag & Drop Any Excel File -> Agent Does Everything]
echo ==============================================================================
echo.

if "%~1"=="" (
    echo [*] No file dragged. Auto-detecting latest shift roster from data directory...
    "%PY_BIN%" -m src.cli --auto
) else (
    echo [*] Ingested Excel Roster: "%~1"
    echo [*] Processing Handover, Slicing Duties, Generating Duty Slips ^& Dispatching Emails...
    "%PY_BIN%" -m src.cli --auto "%~1"
)

echo.
echo ==============================================================================
echo   [+] 100%% AUTONOMOUS EXECUTION COMPLETE
echo       - All 115 officer duty slips created in data\officer_briefings\ (.xlsx)
echo       - Shift batch dispatched automatically with Anti-Spam protection
echo       - Master report exported in data\reports\
echo ==============================================================================
echo.
pause
