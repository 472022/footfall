@echo off
cd /d "%~dp0"

:: Start Flask app in background
start "" /B python app.py

:: Wait for server to be ready
timeout /t 2 /nobreak >nul

:: Open browser
start "" "http://localhost:5050"
