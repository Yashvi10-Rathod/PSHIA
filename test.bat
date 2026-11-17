@echo off
setlocal

set "LOCAL_PY=C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe"
if exist "%LOCAL_PY%" (
    "%LOCAL_PY%" -m unittest discover -s tests -p "test_*.py"
    goto :eof
)

where python >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    python -m unittest discover -s tests -p "test_*.py"
    goto :eof
)

where py >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    py -m unittest discover -s tests -p "test_*.py"
    goto :eof
)

echo [!] Error: Python executable not found.
pause
