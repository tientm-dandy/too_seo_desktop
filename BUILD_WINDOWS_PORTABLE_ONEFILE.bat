@echo off
setlocal EnableExtensions
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
cd /d "%~dp0"
title ToolSEO v18.4.6 - Portable Onefile (optional)
set "LOG=%CD%\BUILD_WINDOWS_DIAGNOSTICS.log"
echo ToolSEO Windows v18.4.6 portable build started: %DATE% %TIME% > "%LOG%"
if /I not "%PROCESSOR_ARCHITECTURE%"=="AMD64" if /I not "%PROCESSOR_ARCHITEW6432%"=="AMD64" (
  echo This build requires Windows x64.
  goto :FAILED
)
echo [1/5] Discovering Python 3.11-3.13 x64, prioritizing local Python 3.12...
set "PYTHON_BIN="
set "PYTHON_LAUNCH="
if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
  "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" windows_python_probe.py >> "%LOG%" 2>&1
  if not errorlevel 1 set "PYTHON_BIN=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
)
if defined PYTHON_BIN goto :PY_FOUND
if exist "%LOCALAPPDATA%\Programs\Python\Python311\python.exe" (
  "%LOCALAPPDATA%\Programs\Python\Python311\python.exe" windows_python_probe.py >> "%LOG%" 2>&1
  if not errorlevel 1 set "PYTHON_BIN=%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
)
if defined PYTHON_BIN goto :PY_FOUND
if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" (
  "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" windows_python_probe.py >> "%LOG%" 2>&1
  if not errorlevel 1 set "PYTHON_BIN=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
)
if defined PYTHON_BIN goto :PY_FOUND
if defined TOOLSEO_PYTHON if exist "%TOOLSEO_PYTHON%" (
  "%TOOLSEO_PYTHON%" windows_python_probe.py >> "%LOG%" 2>&1
  if not errorlevel 1 set "PYTHON_BIN=%TOOLSEO_PYTHON%"
)
if defined PYTHON_BIN goto :PY_FOUND
where py >nul 2>&1
if errorlevel 1 goto :TRY_PATH
py -3.12 windows_python_probe.py >> "%LOG%" 2>&1
if not errorlevel 1 set "PYTHON_LAUNCH=py -3.12"
if defined PYTHON_LAUNCH goto :PY_FOUND
py -3.11 windows_python_probe.py >> "%LOG%" 2>&1
if not errorlevel 1 set "PYTHON_LAUNCH=py -3.11"
if defined PYTHON_LAUNCH goto :PY_FOUND
py -3.13 windows_python_probe.py >> "%LOG%" 2>&1
if not errorlevel 1 set "PYTHON_LAUNCH=py -3.13"
if defined PYTHON_LAUNCH goto :PY_FOUND
:TRY_PATH
where python >nul 2>&1
if errorlevel 1 goto :NO_PY
python windows_python_probe.py >> "%LOG%" 2>&1
if not errorlevel 1 set "PYTHON_LAUNCH=python"
if defined PYTHON_LAUNCH goto :PY_FOUND
:NO_PY
echo No compatible Python found. Set TOOLSEO_PYTHON to python.exe path.
echo No compatible Python found. >> "%LOG%"
goto :FAILED
:PY_FOUND
if defined PYTHON_BIN (
  echo Python: %PYTHON_BIN%
) else (
  echo Python: %PYTHON_LAUNCH%
)
echo [2/5] Creating environment if missing...
if exist ".venv_win\Scripts\python.exe" (
  ".venv_win\Scripts\python.exe" windows_python_probe.py >> "%LOG%" 2>&1
  if not errorlevel 1 goto :VENV_OK
  echo Existing .venv_win is incompatible. Renaming it and recreating...
  move ".venv_win" ".venv_win_incompatible_%RANDOM%" >> "%LOG%" 2>&1
  if errorlevel 1 goto :VENV_FAILED
)
if defined PYTHON_BIN (
  "%PYTHON_BIN%" -m venv .venv_win >> "%LOG%" 2>&1
) else (
  %PYTHON_LAUNCH% -m venv .venv_win >> "%LOG%" 2>&1
)
if errorlevel 1 goto :VENV_FAILED
:VENV_OK
if not exist ".venv_win\Scripts\python.exe" goto :VENV_FAILED
".venv_win\Scripts\python.exe" windows_python_probe.py >> "%LOG%" 2>&1
if errorlevel 1 goto :VENV_FAILED
".venv_win\Scripts\python.exe" -m pip --version >> "%LOG%" 2>&1
if errorlevel 1 ".venv_win\Scripts\python.exe" -m ensurepip --upgrade >> "%LOG%" 2>&1
if errorlevel 1 goto :VENV_FAILED
echo [3/5] Installing packages. This may use internet...
".venv_win\Scripts\python.exe" -m pip install --disable-pip-version-check --prefer-binary -r requirements_win.txt >> "%LOG%" 2>&1
if errorlevel 1 goto :DEPS_FAILED
echo [4/5] Building portable ONEFILE EXE...
".venv_win\Scripts\python.exe" -m PyInstaller --noconfirm --clean ToolSEO_Windows_ONEFILE.spec >> "%LOG%" 2>&1
if errorlevel 1 goto :BUILD_FAILED
if not exist "dist\ToolSEO.exe" goto :BUILD_FAILED
echo [5/5] Verifying the packaged standalone EXE...
".venv_win\Scripts\python.exe" tools\verify_frozen.py --exe "dist\ToolSEO.exe" >> "%LOG%" 2>&1
if errorlevel 1 goto :VERIFY_FAILED
echo SUCCESS: dist\ToolSEO.exe (single portable EXE, no Python needed on destination)
rem Portable EXE is not a wizard installer. Do not create shortcuts silently.
echo Finished portable build; send dist\ToolSEO.exe directly if desired.
if not defined TOOLSEO_NONINTERACTIVE explorer.exe "%~dp0dist"
exit /b 0
:VENV_FAILED
echo Cannot create/validate .venv_win. Open BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:DEPS_FAILED
echo Dependency installation failed. Open BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:VERIFY_FAILED
echo Portable EXE verification failed. Open BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:BUILD_FAILED
echo PyInstaller build failed. Open BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:FAILED
echo Build failed. Existing application was not replaced.
echo See file: %LOG%
if not defined TOOLSEO_NONINTERACTIVE pause
exit /b 1
