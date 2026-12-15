@echo off
setlocal
cd /d "%~dp0" || exit /b 1
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=%USERPROFILE%\Documents\Project-5.2\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=%USERPROFILE%\Documents\Project-5.1\.venv\Scripts\python.exe"
if not exist "%PY%" goto missing
echo Open VS Code - Ports - Forward a Port - 8765 - KEEP PRIVATE
echo Use the forwarded address on your phone. Sign in with the same GitHub account.
echo Keep this window and VS Code open. Ctrl+C stops the server.
"%PY%" -B mobile.py
if errorlevel 1 pause
exit /b
:missing
echo Extract these files into Project-5.2 beside your existing .venv folder.
echo No software has been installed.
pause
