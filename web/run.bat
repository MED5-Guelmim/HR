@echo off
title Taalim HR Suite — Server
color 0B

echo.
echo  ======================================
echo    Taalim HR Suite — Local Web Server
echo  ======================================
echo.

:: Check Python is available
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERROR] Python not found in PATH.
    echo  Please install Python from https://python.org
    echo.
    pause
    exit /b 1
)

:: Get the directory where this batch file lives
set "WEBDIR=%~dp0"

echo  Starting server at:  http://localhost:8080
echo  Serving files from:  %WEBDIR%
echo.
echo  Press Ctrl+C to stop the server.
echo.

:: Open browser after a short delay (1 second)
start "" cmd /c "timeout /t 1 /nobreak >nul & start http://localhost:8080"

:: Start Python HTTP server in the web directory
cd /d "%WEBDIR%"
python -m http.server 8080

pause
