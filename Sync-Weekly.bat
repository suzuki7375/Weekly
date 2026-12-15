@echo off
setlocal
set "DEST=%USERPROFILE%\Documents\Codex\1.6T Project\Weekly"
set "URL=https://github.com/suzuki7375/Weekly.git"
where git >nul 2>&1 || goto missing
if exist "%DEST%\.git" goto check
git clone --branch main --single-branch "%URL%" "%DEST%" || goto failed
:check
cd /d "%DEST%" || goto failed
git remote get-url origin | findstr /i /x /l /c:"%URL%" >nul || goto failed
git branch --show-current | findstr /x main >nul || goto failed
git diff --quiet HEAD -- || goto failed
git fetch origin main || goto retry
git merge --ff-only FETCH_HEAD || goto failed
echo Updated %DATE% %TIME% in "%DEST%". Close this window to stop.
timeout /t 60 /nobreak >nul
goto check
:retry
echo Fetch failed. Retrying in one minute.
timeout /t 60 /nobreak >nul
goto check
:missing
echo Install Git for Windows from https://git-scm.com/download/win and reopen this file.
pause
exit /b 1
:failed
echo Sync stopped. Check access, folder, branch and local edits. No forced reset.
pause
exit /b 1
