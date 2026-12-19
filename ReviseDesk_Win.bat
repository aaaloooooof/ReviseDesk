@echo off
chcp 65001 >nul
cd /d "%~dp0"
start "" /b pythonw app_server.py --host 127.0.0.1 --port 8766 --open-browser
if errorlevel 1 (
  start "" /b python app_server.py --host 127.0.0.1 --port 8766 --open-browser
)
