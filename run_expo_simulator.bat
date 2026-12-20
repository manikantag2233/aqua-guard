@echo off
setlocal
title Aqua Guard Expo Simulator
echo ===================================================
echo   Aqua Guard - Expo Go Wrapper Starter (SDK 58)
echo ===================================================
echo.

:: Detect Node.js
set "NODE_EXE=node"
if exist "C:\Program Files\nodejs\node.exe" (
    set "NODE_EXE=C:\Program Files\nodejs\node.exe"
    set "PATH=C:\Program Files\nodejs;%PATH%"
)

:: Start Backend Simulation Server in a separate window
echo [1/2] Starting Aqua Guard Simulation Server (Port 8000)...
start "Aqua Guard Simulation Server (Port 8000)" "%NODE_EXE%" "%~dp0backend\serve.js"

:: Navigate to expo_wrapper
cd /d "%~dp0expo_wrapper"

echo.
echo [2/2] Starting Expo Development Server (Metro)...
echo.
echo ===================================================
echo   Please wait a moment for the QR code to appear!
echo ===================================================
echo.

"%NODE_EXE%" "sync-dashboard.js"
"%NODE_EXE%" "node_modules\expo\bin\cli" start --tunnel --clear
pause
