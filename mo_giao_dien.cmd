@echo off
setlocal
pushd "%~dp0"
set "TTNT_PYTHON=%~dp0.venv\Scripts\python.exe"
"%TTNT_PYTHON%" -c "import openpyxl, scipy, xlsxwriter, pdfplumber" >nul 2>&1
if not errorlevel 1 goto run
set "TTNT_PYTHON=python"
"%TTNT_PYTHON%" -c "import openpyxl, scipy, xlsxwriter, pdfplumber" >nul 2>&1
if not errorlevel 1 goto run
set "TTNT_PYTHON=%USERPROFILE%\anaconda3\python.exe"
"%TTNT_PYTHON%" -c "import openpyxl, scipy, xlsxwriter, pdfplumber" >nul 2>&1
if not errorlevel 1 goto run
echo Chua tim thay Python co du thu vien. Hay chay lenh sau trong thu muc du an.
echo python -m pip install -r requirements.txt
pause
popd
exit /b 1

:run
"%TTNT_PYTHON%" -B gui_ttnt.py %*
set "TTNT_EXIT=%ERRORLEVEL%"
if not "%TTNT_EXIT%"=="0" pause
popd
exit /b %TTNT_EXIT%
