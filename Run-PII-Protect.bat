@echo off
setlocal
cd /d "%~dp0"
echo ============================================================
echo   VTC CAS Excel PII Protect (Encrypt / Decrypt)
echo ============================================================
echo.
set "ACTION="
set /p ACTION=Choose action (encrypt / decrypt): 
set "TARGET="
set /p TARGET=Enter Excel file or folder path (default: exports): 
if "%TARGET%"=="" set "TARGET=exports"

node "%~dp0scripts\pii-excel.js" %ACTION% --input "%TARGET%" --work-dir "%~dp0."
echo.
pause
