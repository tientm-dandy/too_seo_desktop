@echo off
setlocal
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
cd /d "%~dp0"
if exist ".venv_win\Scripts\python.exe" (
 ".venv_win\Scripts\python.exe" app.py
) else (
 echo No .venv_win. Run BUILD_WINDOWS_APP.bat or set up Python manually.
 pause
 exit /b 1
)
