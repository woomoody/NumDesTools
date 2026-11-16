@echo off
setlocal
cd /d "%~dp0"
where uv >nul 2>nul
if errorlevel 1 (
  echo uv is required. Install uv, then run this file again.
  pause
  exit /b 1
)
uv sync --python 3.11 --no-dev
if errorlevel 1 (
  echo Failed to prepare local translation environment.
  pause
  exit /b 1
)
wscript.exe //B //Nologo "%~dp0start-hidden.vbs"
if errorlevel 1 (
  echo Could not start the hidden local service.
  pause
  exit /b 1
)
