@echo off
chcp 65001 >nul 2>&1
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "LOG=%~dp0run.log"
title ParamSheet MD Verify

echo [%DATE% %TIME%] bat started > "%LOG%"
echo [%DATE% %TIME%] arg = [%~1] >> "%LOG%"

echo ============================================
echo   ParamSheet  MD  VERIFY
echo ============================================
echo.
echo Working dir : %~dp0
echo.

if "%~1"=="" goto usage

set "TARGET=%~1"

echo [1/4] target = %TARGET%
echo [1/4] target=%TARGET% >> "%LOG%"
if not exist "%TARGET%" (
    echo [ERROR] Path not found: %TARGET%
    echo [ERROR] Path not found >> "%LOG%"
    goto fail_pause
)

if not exist "%~dp0verify_md.py" (
    echo [ERROR] verify_md.py is missing next to this bat
    echo [ERROR] verify_md.py missing >> "%LOG%"
    goto fail_pause
)

echo [2/4] finding python...
set "PY="
python -c "import sys" >nul 2>&1
if not errorlevel 1 set "PY=python"
if not defined PY (
    py -3 -c "import sys" >nul 2>&1
    if not errorlevel 1 set "PY=py -3"
)
if not defined PY (
    py -c "import sys" >nul 2>&1
    if not errorlevel 1 set "PY=py"
)
if not defined PY (
    echo [ERROR] Python not found.
    echo [ERROR] python not found >> "%LOG%"
    echo   Install Python 3.10+ from python.org and tick "Add python.exe to PATH".
    goto fail_pause
)
echo        %PY%
echo [2/4] python=%PY% >> "%LOG%"
%PY% -c "import sys;print('       Version:',sys.version.split()[0])"

echo [3/4] checking PyMuPDF...
%PY% -c "import fitz" >nul 2>&1
if not errorlevel 1 goto run
echo        missing, installing (needs network)...
echo [3/4] installing pymupdf >> "%LOG%"
%PY% "%~dp0install_deps.py" >> "%LOG%" 2>&1
%PY% -c "import fitz" >nul 2>&1
if errorlevel 1 (
    echo [ERROR] PyMuPDF install failed
    echo [ERROR] pymupdf install failed >> "%LOG%"
    goto fail_pause
)

:run
echo [4/4] verifying now - progress prints below, do not close this window
echo.
echo ----- verify_md.py output ----- >> "%LOG%"
set "PYTHONIOENCODING=utf-8"
set "PYTHONUTF8=1"
%PY% "%~dp0verify_md.py" "%TARGET%"
set "RC=!errorlevel!"

echo.
echo ============================================
if "!RC!"=="0" (
    echo   DONE
    echo   Report copy : %~dp0last_report.txt
    echo   CSV copy    : %~dp0last_verify.csv
    echo   Full report : %TARGET%\_verify\_verify_report.txt
    echo.
    echo   If it says many files have no .md, the extraction
    echo   has probably not finished yet - wait and rerun.
    echo [OK] rc=0 >> "%LOG%"
) else (
    echo   FAILED - exit code !RC!
    echo [FAIL] rc=!RC! >> "%LOG%"
)
echo ============================================
echo.
echo Opening report copy...
if exist "%~dp0last_report.txt" start "" notepad "%~dp0last_report.txt"
echo Press any key to close...
pause >nul
exit /b 0

:fail_pause
echo.
echo Log written to: %LOG%
echo Press any key to close...
pause >nul
exit /b 1

:usage
echo Usage:
echo    Drag the folder holding your PDFs onto this .bat
echo    or run:  verify.bat "D:\your\folder"
echo.
echo The folder should contain the .pdf files and the generated
echo .md files, or an auto-detected md_out subfolder.
echo.
echo Log: %LOG%
echo.
echo Press any key to close...
pause >nul
exit /b 2
