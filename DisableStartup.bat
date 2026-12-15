@echo off
cd /d "%~dp0" || exit /b 1
.venv\Scripts\python.exe gpt_action.py --remove
pause
