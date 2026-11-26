@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==============================================================================
echo    GUJARAT POLICE SHIFT HANDOVER AI AGENT -- MASTER LAUNCHER
echo ==============================================================================
echo.
echo [*] Checking background Geofence Server on port 8080...
netstat -ano | findstr 8080 >nul
if %errorlevel% neq 0 (
    echo [+] Starting Geofence Server in background...
    start /b "" "C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe" -u src/web/run_server.py
    ping 127.0.0.1 -n 2 >nul
) else (
    echo [OK] Geofence Server is already active on port 8080.
)

echo.
echo [*] Checking automated Shift Attendance Audit Daemon (8:00 AM, 10:30 AM, 8:00 PM)...
start /b "" "C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe" -u src/core/shift_audit_daemon.py

echo.
echo [*] Local Portal Links:
echo     Commander Board : http://localhost:8080/commander
echo     Mobile Check-in : http://localhost:8080/checkin
echo [*] Lead Officer Email Reports:
echo     Delivering to: ryashviofficial10@gmail.com
echo     Instant report trigger: run_shift_audit.bat
echo.
echo [*] Starting Police Shift Handover AI Agent Console...
echo ==============================================================================
echo.
"C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe" src/cli.py
pause
