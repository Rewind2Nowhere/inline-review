@echo off
setlocal
python "%~dp0app.py" %*
if errorlevel 1 pause
