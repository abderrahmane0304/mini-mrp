@echo off
cd /d "%~dp0"
where pythonw >nul 2>nul
if %errorlevel%==0 (
    start "" pythonw "%~dp0desktop_app.py"
) else (
    python "%~dp0desktop_app.py"
    if errorlevel 1 pause
)
