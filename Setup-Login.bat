@echo off
cd /d "%~dp0"
where node >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Node.js is not installed or not in PATH. Please install Node.js LTS first.
  pause
  exit /b 1
)
if not exist "%~dp0node_modules\playwright-core" (
  echo First run detected: installing dependencies via npm install...
  call npm install
  if errorlevel 1 (
    echo [ERROR] npm install failed. Check your internet connection and try again.
    pause
    exit /b 1
  )
)
echo Opening VTC CAS Chrome profile (close Chrome when finished)...
node "%~dp0scripts\setup-login.js" --work-dir "%~dp0."
echo.
pause
