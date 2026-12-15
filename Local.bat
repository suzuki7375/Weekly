@echo off
setlocal
cd /d "%~dp0" || exit /b 1
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=%USERPROFILE%\Documents\Project-5.2\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=%USERPROFILE%\Documents\Project-5.1\.venv\Scripts\python.exe"
if not exist "%PY%" goto missing
"%PY%" knowledge.py
if errorlevel 1 pause
exit /b
:missing
echo Extract these files into your existing Project-5.2 folder. No installation was attempted.
pause
