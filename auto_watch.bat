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

echo ==========================================================================
echo   POLICE SHIFT HANDOVER AI AGENT -- 24/7 AUTONOMOUS INCOMING FILE WATCHER
echo   Directory: data\incoming\
echo   Drop any shift Excel roster file (.xlsx) into data\incoming\
echo   The agent will automatically process the file, slice duties,
echo   and dispatch email reminders to all respective officers!
echo ==========================================================================
echo.

"%PY_BIN%" -m src.core.watcher

pause
