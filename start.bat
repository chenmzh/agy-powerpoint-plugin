@echo off
setlocal
cd /d "%~dp0"

where node >nul 2>nul
if errorlevel 1 (
  echo [PowerPoint Live] Node.js 20+ is required. Install from https://nodejs.org/
  pause
  exit /b 1
)

if not exist "node_modules\ws" (
  echo [PowerPoint Live] Installing production dependencies...
  call npm install --omit=dev
  if errorlevel 1 (
    pause
    exit /b 1
  )
)

node scripts\cli.mjs bootstrap %*
if errorlevel 1 (
  pause
  exit /b 1
)

node scripts\cli.mjs start %*
if errorlevel 1 pause
