@echo off
cd /d "%~dp0"
echo Running VTC CAS Take Attendance (DRY-RUN by default; pass --apply to save)...
node "%~dp0scripts\take-attendance.js" --work-dir "%~dp0." %*
echo.
pause
