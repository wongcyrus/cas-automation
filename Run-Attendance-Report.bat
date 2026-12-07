@echo off
cd /d "%~dp0"
echo Starting VTC CAS Attendance Report Export (using config.yaml)...
node "%~dp0scripts\export-attendance-report.js" --work-dir "%~dp0." %*
echo.
pause
