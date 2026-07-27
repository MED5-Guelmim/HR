@echo off
title Taalim HR Suite
cd /d "%~dp0"

REM Install pywebview if not already installed
python -c "import webview" 2>nul
if errorlevel 1 (
    echo Installing pywebview, please wait...
    pip install pywebview --quiet
)

REM Launch the desktop app
python main.py
