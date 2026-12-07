@echo off
chcp 65001 >nul 2>&1
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "LOG=%~dp0convert_run.log"
title ParamSheet PDF to MD

echo ============================================
echo   ParamSheet  PDF  -^>  MD
echo ============================================
echo.
echo Tools dir : %~dp0
echo.

if "%~1"=="" goto usage

set "TARGET=%~1"
set "TARGET=%TARGET:"=%"
rem strip trailing backslash so "%TARGET%\md_out_new" does not double up
if "%TARGET:~-1%"=="\" set "TARGET=%TARGET:~0,-1%"

echo [1/5] target = %TARGET%
echo [1/5] target=%TARGET% > "%LOG%"
if not exist "%TARGET%" (
    echo [ERROR] Path not found: %TARGET%
    goto fail_pause
)

if not exist "%~dp0pdf2md.py" (
    echo [ERROR] pdf2md.py is missing next to this bat
    echo         Keep all files in the same folder.
    goto fail_pause
)

echo [2/5] finding python...
set "PY="
python -c "import sys" >nul 2>&1
if not errorlevel 1 set "PY=python"
if not defined PY (
    py -3 -c "import sys" >nul 2>&1
    if not errorlevel 1 set "PY=py -3"
)
if not defined PY (
    echo [ERROR] Python not found. Install Python 3.10+ and tick "Add to PATH".
    goto fail_pause
)
echo        %PY%

echo [3/5] checking PyMuPDF...
%PY% -c "import fitz" >nul 2>&1
if not errorlevel 1 goto tess
echo        missing, installing...
%PY% "%~dp0install_deps.py" >> "%LOG%" 2>&1
%PY% -c "import fitz" >nul 2>&1
if errorlevel 1 (
    echo [ERROR] PyMuPDF install failed
    goto fail_pause
)

:tess
echo [4/5] checking tesseract languages...
set "TESS="
if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" set "TESS=C:\Program Files\Tesseract-OCR\tesseract.exe"
if not defined TESS if exist "C:\Program Files (x86)\Tesseract-OCR\tesseract.exe" set "TESS=C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"
if not defined TESS for %%P in (tesseract.exe) do if not defined TESS set "TESS=%%~$PATH:P"

if not defined TESS (
    echo        [WARN] tesseract not found - scanned pages will be EMPTY
    echo [WARN] no tesseract >> "%LOG%"
    goto run
)
echo        %TESS%
"%TESS%" --list-langs 2>nul | findstr /C:"chi_sim" >nul 2>&1
if errorlevel 1 (
    echo        [WARN] chi_sim missing - Chinese scans will fail
    echo [WARN] chi_sim missing >> "%LOG%"
) else (
    echo        chi_sim OK
)
"%TESS%" --list-langs 2>nul | findstr /C:"eng" >nul 2>&1
if errorlevel 1 (
    echo        [WARN] eng missing - English scans will fail
    echo [WARN] eng missing >> "%LOG%"
) else (
    echo        eng OK
)

:run
echo.
echo [5/5] converting - progress prints below, do NOT close this window
echo. >> "%LOG%"
set "PYTHONIOENCODING=utf-8"
set "PYTHONUTF8=1"
%PY% "%~dp0pdf2md.py" "%TARGET%" -o "%TARGET%\md_out_new" --jobs 4
set "RC=!errorlevel!"

echo.
echo ============================================
if "!RC!"=="0" (
    echo   DONE
    echo   Output : %TARGET%\md_out_new
    echo   Log    : %TARGET%\md_out_new\_progress.log
    echo.
    echo   Look at the last lines above:
    echo     scanned pages with "OCR OK" greater than 0  = good
    echo     "OCR failed" equal to all pages             = still broken
) else (
    echo   FAILED - exit code !RC!
)
echo ============================================
echo.
echo Press any key to close...
pause >nul
exit /b 0

:fail_pause
echo.
echo Log: %LOG%
echo Press any key to close...
pause >nul
exit /b 1

:usage
echo Usage:
echo    Drag the folder holding your PDFs onto this .bat
echo    or run:  convert.bat "D:\your\folder"
echo.
echo Output goes to  ^<your folder^>\md_out_new
echo.
echo Press any key to close...
pause >nul
exit /b 2
