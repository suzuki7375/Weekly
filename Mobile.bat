@echo off
cd /d "%~dp0" || goto fail
if exist ".venv\Scripts\python.exe" goto install
py -3.12 -m venv .venv || python -m venv .venv || goto fail
:install
echo Project 5.1
.venv\Scripts\python.exe --version
if exist ".venv\ready51" goto run
.venv\Scripts\python.exe -m pip install -r knowledge.txt || goto fail
echo installed>.venv\ready51
:run
if not exist ".venv\ocr51" call InstallOCR.bat auto
where tailscale >nul 2>&1 || goto fail
start "1.6T Mobile - keep open" cmd /k .venv\Scripts\python.exe mobile.py
tailscale serve http://127.0.0.1:8765 || goto fail
exit /b 0
:fail
pause
