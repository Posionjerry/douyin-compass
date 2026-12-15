@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "NODE_PATH=C:\Users\Administrator\.workbuddy\binaries\node\workspace\node_modules"
set "NODE_EXE=C:\Users\Administrator\.workbuddy\binaries\node\versions\22.22.2-6\node.exe"

echo.
echo   ==========================================
echo    Douyin Compass - Sales Data Tool
echo   ==========================================
echo    URL: http://127.0.0.1:5178
echo    Close this window to stop the service.
echo   ==========================================
echo.

start "" /b cmd /c "ping -n 3 127.0.0.1 >nul & start http://127.0.0.1:5178"

"%NODE_EXE%" server.js

pause
