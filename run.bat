@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo Starting LocalSheet from source...
if not exist "node_modules" (
  echo Installing dependencies for the first run...
  call npm install
  if errorlevel 1 (
    echo [ERROR] npm install failed.
    pause
    exit /b 1
  )
)

call npm start
if errorlevel 1 pause
