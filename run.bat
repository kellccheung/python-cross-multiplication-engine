@echo off
setlocal
cd /d "%~dp0"

set "PYTHON=%~dp0.venv\Scripts\python.exe"
if not exist "%PYTHON%" (
  echo Virtual environment not found at "%~dp0.venv"
  echo Run setup.bat first to create it and install dependencies.
  exit /b 1
)

"%PYTHON%" "%~dp0src\main.py" %*
exit /b %ERRORLEVEL%
