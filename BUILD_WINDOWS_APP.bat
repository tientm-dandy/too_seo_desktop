@echo off
setlocal EnableExtensions
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
cd /d "%~dp0"
title ToolSEO v18.4.6 - Build Setup Installer
set "LOG=%CD%\BUILD_WINDOWS_DIAGNOSTICS.log"
echo ToolSEO Windows v18.4.6 installer build started: %DATE% %TIME% > "%LOG%"
if /I not "%PROCESSOR_ARCHITECTURE%"=="AMD64" if /I not "%PROCESSOR_ARCHITEW6432%"=="AMD64" (
  echo This build requires Windows x64.
  goto :FAILED
)
echo [1/6] Discovering Python 3.11-3.13 x64, prioritizing local Python 3.12...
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
echo [2/6] Creating environment if missing...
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
echo [3/6] Installing packages. This may use internet...
".venv_win\Scripts\python.exe" -m pip install --disable-pip-version-check --prefer-binary -r requirements_win.txt >> "%LOG%" 2>&1
if errorlevel 1 goto :DEPS_FAILED
echo [4/6] Building PyInstaller ONEDIR bundle...
".venv_win\Scripts\python.exe" -m PyInstaller --noconfirm --clean ToolSEO_Windows_INSTALLER.spec >> "%LOG%" 2>&1
if errorlevel 1 goto :BUILD_FAILED
if not exist "dist\ToolSEO\ToolSEO.exe" goto :BUILD_FAILED

echo [5/6] Verifying all frozen worker entry points...
".venv_win\Scripts\python.exe" tools\verify_frozen.py --exe "dist\ToolSEO\ToolSEO.exe" --output "verification\frozen_installer" >> "%LOG%" 2>&1
if errorlevel 1 goto :VERIFY_FAILED

echo [6/6] Finding Inno Setup 6 to create a single Setup.exe...
set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if not defined ISCC if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if not defined ISCC if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
if not defined ISCC (
  where ISCC.exe >nul 2>&1
  if not errorlevel 1 set "ISCC=ISCC.exe"
)
if not defined ISCC (
  echo Inno Setup 6 is not installed on this BUILD computer.
  echo Inno Setup 6 is missing >> "%LOG%"
  if defined TOOLSEO_NONINTERACTIVE goto :NO_INNO
  where winget >nul 2>&1
  if not errorlevel 1 (
    echo Download Inno Setup 6 via winget? This is only for the BUILD PC.
    choice /M "Install Inno Setup 6 now"
    if errorlevel 2 goto :NO_INNO
    winget install --id JRSoftware.InnoSetup -e --accept-package-agreements --accept-source-agreements
    if errorlevel 1 goto :NO_INNO
    if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
    if not defined ISCC if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
    if not defined ISCC if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
  )
)
if not defined ISCC goto :NO_INNO
if not exist "release" mkdir "release"
"%ISCC%" "installer\ToolSEO_v18_4_6.iss" >> "%LOG%" 2>&1
if errorlevel 1 goto :INNO_FAILED
if not exist "release\ToolSEO_v18.4.6_Setup.exe" goto :INNO_FAILED

echo.
echo ==============================================================
echo   SUCCESS: release\ToolSEO_v18.4.6_Setup.exe
echo   Share ONLY Setup.exe with destination Windows x64 PCs.
echo   Installer asks whether to create a Desktop shortcut.
echo ==============================================================
if not defined TOOLSEO_NONINTERACTIVE explorer.exe "%~dp0release"
exit /b 0

:NO_INNO
echo Could not find Inno Setup 6. Build bundle at dist\ToolSEO\, but no distributable Setup.exe.
echo Install Inno Setup 6 on the BUILD PC and rerun this BAT.
goto :FAILED
:INNO_FAILED
echo Inno Setup compilation failed. Check BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:VENV_FAILED
echo Cannot create/validate .venv_win. Open BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:DEPS_FAILED
echo Dependency installation failed. Open BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:VERIFY_FAILED
echo Frozen worker verification failed. Open BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:BUILD_FAILED
echo PyInstaller ONEDIR build failed. Open BUILD_WINDOWS_DIAGNOSTICS.log.
goto :FAILED
:FAILED
echo Build failed. Existing installations were not replaced.
echo See file: %LOG%
if not defined TOOLSEO_NONINTERACTIVE pause
exit /b 1
