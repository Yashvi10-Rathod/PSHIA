@echo off
chcp 65001 >nul
cd /d "%~dp0"
"C:\Users\DELL\AppData\Local\Programs\Python\Python313\python.exe" src/cli.py --commander %*
pause
