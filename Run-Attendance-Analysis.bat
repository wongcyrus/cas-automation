@echo off
cd /d "%~dp0"
echo Running VTC CAS Whole-Year Attendance Analysis...
node "%~dp0scripts\analyze-attendance-report.js" --work-dir "%~dp0." %*
echo.
pause
