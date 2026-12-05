@echo off
setlocal
where pythonw.exe >nul 2>&1
if errorlevel 1 (
    python "%~dp0app.py" %*
    if errorlevel 1 pause
    exit /b
)
start "" pythonw.exe "%~dp0app.py" %*
