@echo off
cd /d "%~dp0"
where node >nul 2>nul
if errorlevel 1 (
  echo Node.js is required to run this website. Install it from https://nodejs.org and run this file again.
  pause
  exit /b 1
)
if not exist node_modules\mysql2 (
  echo Installing the MySQL driver ^(first start only^)...
  call npm install --no-audit --no-fund
)
node form-server.js
pause
