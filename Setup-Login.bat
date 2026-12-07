@echo off
cd /d "%~dp0"
echo Opening VTC CAS Chrome profile (close Chrome when finished)...
node "%~dp0scripts\setup-login.js" --work-dir "%~dp0."
echo.
pause
