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

"%PY_BIN%" src\cli.py %*
