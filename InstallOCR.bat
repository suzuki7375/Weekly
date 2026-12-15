@echo off
setlocal
cd /d "%~dp0" || exit /b 1
if not exist ".venv\Scripts\python.exe" goto fail
.venv\Scripts\python.exe -m pip install -r ocr.txt || goto fail
.venv\Scripts\python.exe -c "import rapidocr, onnxruntime" || goto fail
echo installed>.venv\ocr51
exit /b 0
:fail
echo Optional OCR unavailable. Text search can still run.
if /i not "%~1"=="auto" pause
exit /b 1
