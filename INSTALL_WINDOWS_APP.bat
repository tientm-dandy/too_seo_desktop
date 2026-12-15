@echo off
setlocal EnableExtensions
cd /d "%~dp0"
if not exist "dist\ToolSEO.exe" (
  echo Missing dist\ToolSEO.exe. Run BUILD_WINDOWS_APP.bat first.
  pause
  exit /b 1
)
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%~dp0INSTALL_WINDOWS_APP.ps1" -ExePath "%~dp0dist\ToolSEO.exe"
if errorlevel 1 (
  echo Desktop install failed. Check the PowerShell error above.
  pause
  exit /b 1
)
echo Installation completed.
pause
