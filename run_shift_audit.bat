@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==============================================================================
echo    GUJARAT POLICE -- SHIFT ATTENDANCE EXCEL AUDIT DISPATCHER
echo ==============================================================================
echo.
echo [*] Generating shift attendance audit and delivering Excel to Lead Officer...
echo.
if "%~1"=="" (
    "C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe" src/cli.py --email-shift-report all
) else (
    "C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe" src/cli.py --email-shift-report %1
)
echo.
pause
