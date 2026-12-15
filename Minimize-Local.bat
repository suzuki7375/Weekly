@echo off
setlocal
set "ROOT=%USERPROFILE%\Documents\Project-5.2"
if exist "%~dp0knowledge.py" set "ROOT=%~dp0."
cd /d "%ROOT%" || goto fail
if not exist "knowledge.py" goto fail
if not exist ".venv\Scripts\pythonw.exe" goto fail
".venv\Scripts\python.exe" -B -c "import knowledge,win32com.client" || goto fail
powershell.exe -NoProfile -Command "$ErrorActionPreference='Stop'; $root=(Get-Location).Path; $start=[Environment]::GetFolderPath('Startup'); $old=Join-Path $start 'Local.bat'; $dest=Join-Path $start '1.6T Local.lnk'; $backup=Join-Path $root 'Local-startup.bak'; $move=Test-Path -LiteralPath $old; if($move){if((Get-FileHash -LiteralPath $old).Hash -ne '315ec3820a52010d9b6c2963e0ef09b982b675e27158e5b885b720b621425941'){throw 'Unrecognized Local.bat. No changes made.'}; if(Test-Path -LiteralPath $backup){throw 'Backup exists. No changes made.'}}; $shell=New-Object -ComObject WScript.Shell; $link=$shell.CreateShortcut($dest); if((Test-Path -LiteralPath $dest) -and $link.Description -ne '1.6T Local minimized'){throw 'Shortcut already exists'}; $link.Description='1.6T Local minimized'; $link.TargetPath=Join-Path $root '.venv\Scripts\pythonw.exe'; $link.WorkingDirectory=$root; $link.Arguments='-c '+[char]34+'import knowledge as k; w=k.tk.Tk(); desk=k.Desk(w); w.after(200,w.iconify); w.mainloop()'+[char]34; $link.WindowStyle=7; $link.Save(); if($shell.CreateShortcut($dest).WindowStyle -ne 7){throw 'Could not verify shortcut'}; if($move){Move-Item -LiteralPath $old -Destination $backup}; Write-Host 'OK - 1.6T Local will start minimized at sign-in.'"
if errorlevel 1 goto fail
pause
exit /b 0
:fail
echo Setup failed. Check Documents\Project-5.2 and the error above.
pause
exit /b 1
