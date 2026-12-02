@echo off
cd /d "%~dp0"
echo Starting Gov Notice Helper...
echo Browser will open automatically in 2 seconds.
start "" cmd /c "timeout /t 2 /nobreak >nul && start http://127.0.0.1:5000"
.\venv\Scripts\python.exe app.py
pause
