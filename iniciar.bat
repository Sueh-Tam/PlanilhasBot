@echo off
cd /d "%~dp0"

where pythonw >nul 2>&1
if %errorlevel%==0 (
    start "" pythonw "%~dp0main.py"
    exit /b 0
)

where python >nul 2>&1
if %errorlevel%==0 (
    python "%~dp0main.py"
    if %errorlevel% neq 0 pause
    exit /b 0
)

echo Python nao encontrado no sistema. Instale o Python 3 para executar o aplicativo.
pause
exit /b 1

