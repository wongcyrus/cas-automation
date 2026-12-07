@echo off
cd /d "%~dp0"
echo ============================================================
echo   Step 1/2: Exporting VTC CAS Attendance Reports...
echo ============================================================
node "%~dp0scripts\export-attendance-report.js" --work-dir "%~dp0." %*
if errorlevel 1 (
  echo.
  echo Export failed. Skipping analysis step.
  pause
  exit /b 1
)

echo.
echo ============================================================
echo   Step 2/2: Generating Whole-Year Analysis Excel Reports...
echo ============================================================
node "%~dp0scripts\analyze-attendance-report.js" --work-dir "%~dp0."
echo.
pause
