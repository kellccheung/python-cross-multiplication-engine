@echo off
setlocal
cd /d "%~dp0"
python "%~dp0src\main.py" %*
exit /b %ERRORLEVEL%
