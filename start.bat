@echo off
REM SRS Builder — Windows startup script

cd /d "%~dp0"

where node >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Node.js not found. Install from https://nodejs.org ^(v18+^)
    pause
    exit /b 1
)

if not exist "node_modules" (
    echo [INFO] Installing dependencies...
    call npm install --omit=dev
)

if exist ".env" (
    echo [INFO] Loading .env
    for /f "tokens=*" %%i in (.env) do set %%i
)

echo.
echo [INFO] Starting SRS Builder...
echo.
node server.js
pause
