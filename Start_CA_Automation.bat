@echo off
title CA Office Document Automation
cd /d "%~dp0"
where pythonw >nul 2>nul
if %ERRORLEVEL%==0 (
    start "" pythonw "%~dp0main.py"
) else (
    python "%~dp0main.py"
)
