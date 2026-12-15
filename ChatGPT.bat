@echo off
setlocal
cd /d "%~dp0" || exit /b 1
if exist "offline.lock" goto offline
for %%D in ("." "%USERPROFILE%\Documents\Project-5.3.1-Full" "%USERPROFILE%\Documents\Project-5.3-Full" "%USERPROFILE%\Documents\Project-5.2" "%USERPROFILE%\Documents\Project-5.1") do (
  if exist "%%~D\.venv\Scripts\python.exe" (
    "%%~D\.venv\Scripts\python.exe" -B -c "import tkinter,docx,pptx,pypdf,bs4,requests,PIL" >nul 2>&1
    if not errorlevel 1 (
      set "PY=%%~D\.venv\Scripts\python.exe"
      goto run
    )
  )
)
echo Cannot find a working environment. Extract into the existing Project-5.2 folder.
pause
exit /b 1
:offline
if not exist "wheels\*.whl" goto incomplete
py -3.13 -I -c "import sys,tkinter,struct;assert sys.version_info[:2]==(3,13) and struct.calcsize('P')==8" >nul 2>&1
if errorlevel 1 goto trydefault
py -3.13 -I offline_setup.py || goto failed
goto prepared
:trydefault
python -I -c "import sys,tkinter,struct;assert sys.version_info[:2]==(3,13) and struct.calcsize('P')==8" || goto missing
python -I offline_setup.py || goto failed
:prepared
set "PY=.project-55\Scripts\python.exe"
goto run
:incomplete
echo Extract ALL files including the wheels folder before starting.
goto failed
:missing
echo Windows Python 3.13 x64 with Tk is required.
:failed
pause
exit /b 1
:run
if /i "%~1"=="--setup" goto setup
where code.cmd >nul 2>&1 && start "" /min cmd /c code.cmd --reuse-window
"%PY%" -B launcher.py
if errorlevel 1 pause
exit /b
:setup
"%PY%" -B gpt_action.py
if errorlevel 1 pause
