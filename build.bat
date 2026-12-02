@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================
echo  LocalSheet - Windows Build Script
echo ============================================
echo.

rem 国内网络下 GitHub 下载容易失败，默认使用开源镜像；
rem 如需改用官方源，可在运行本脚本前手动设置这两个环境变量。
if not defined ELECTRON_MIRROR set ELECTRON_MIRROR=https://npmmirror.com/mirrors/electron/
if not defined ELECTRON_BUILDER_BINARIES_MIRROR set ELECTRON_BUILDER_BINARIES_MIRROR=https://npmmirror.com/mirrors/electron-builder-binaries/

where node >nul 2>nul
if errorlevel 1 (
  echo [ERROR] Node.js not found. Install Node.js LTS first.
  pause
  exit /b 1
)

if not exist "node_modules" (
  echo [1/2] Installing dependencies...
  call npm install
  if errorlevel 1 (
    echo [ERROR] npm install failed.
    pause
    exit /b 1
  )
) else (
  echo [1/2] Dependencies already installed.
)

echo [2/2] Building Windows x64 installer + portable exe...
call npm run build
if errorlevel 1 (
  echo [ERROR] Build failed. See messages above.
  pause
  exit /b 1
)

echo.
echo [OK] Build finished.
echo Output folder: %~dp0dist
echo.
pause
