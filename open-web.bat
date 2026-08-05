@echo off
cd /d "%~dp0"
start "Pasadu Server" /min "C:\Users\Modle\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" app.py 8876
timeout /t 2 /nobreak >nul
start "" "http://127.0.0.1:8876"
