@echo off
setlocal
cd /d "%~dp0"

set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
if not exist "%PYTHON_EXE%" (
    echo [ERROR] Project virtual environment not found: "%PYTHON_EXE%"
    exit /b 1
)

"%PYTHON_EXE%" "%~dp0main.py"
exit /b %ERRORLEVEL%
