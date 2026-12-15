@echo off
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" goto install
py -3.12 -m venv .venv || python -m venv .venv || goto fail
:install
if exist ".venv\ready31" goto run
.venv\Scripts\python.exe -m pip install -r knowledge.txt || goto fail
echo installed>.venv\ready31
:run
.venv\Scripts\python.exe gpt_action.py || goto fail
exit /b 0
:fail
pause
