@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==============================================================================
echo    GUJARAT POLICE SHIFT HANDOVER AI AGENT -- 100% AUTONOMOUS LAUNCHER
echo    અમદાવાદ શહેર પોલીસ મુખ્યાલય -- સ્વાયત્ત સંચાલન પ્રણાલી
echo ==============================================================================
echo.
echo [*] Initializing 100% Autonomous Orchestration Engine...
echo [*] Background Watcher: Monitoring data\incoming\ for new Excel files (.xlsx)
echo [*] Shift Audit Daemon: Scheduling 08:00 AM, 10:30 AM, 20:00 PM cutoffs
echo [*] Web Commander Board: http://localhost:8080/commander
echo [*] Mobile Check-in   : http://localhost:8080/checkin
echo.
echo ==============================================================================
echo  Zero manual commands required. Drop any Excel roster into data\incoming\
echo  or use the Commander Board to monitor live duties and attendance.
echo ==============================================================================
echo.
"C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe" -u src/core/autonomous_orchestrator.py
pause
