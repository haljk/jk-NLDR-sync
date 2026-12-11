@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
rem Prefer the DSH bundled runtime (verified on this machine); fall back to python on PATH.
set "PY=C:\Users\ASUS\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" "sync\daily_sync.py" --apply >> "data\logs\daily_sync_console.log" 2>&1
exit /b %ERRORLEVEL%
