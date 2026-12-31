@echo off
setlocal
cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
  echo Python was not found on PATH. Install Python 3.12 or later and try again.
  exit /b 1
)

if not exist "%~dp0.venv\Scripts\python.exe" (
  echo Creating virtual environment in .venv ...
  python -m venv "%~dp0.venv"
  if errorlevel 1 (
    echo Failed to create the virtual environment.
    exit /b 1
  )
)

echo Installing dependencies into .venv ...
"%~dp0.venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 (
  echo Failed to upgrade pip in the virtual environment.
  exit /b 1
)

"%~dp0.venv\Scripts\python.exe" -m pip install -r "%~dp0requirements.txt"
if errorlevel 1 (
  echo Failed to install dependencies.
  exit /b 1
)

echo Setup complete. Run the engine with run.bat
exit /b 0
