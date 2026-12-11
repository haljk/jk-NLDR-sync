@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
"C:\Users\ASUS\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe" "sync\daily_sync.py" --apply >> "data\logs\daily_sync_console.log" 2>&1
exit /b %ERRORLEVEL%
