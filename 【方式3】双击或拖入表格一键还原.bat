@echo off
chcp 65001 >nul
setlocal
set "TOOL_DIR=%~dp0"
set "TARGET=%TOOL_DIR%scripts\restore_launcher.py"
set "PY_CMD="

python --version >nul 2>nul
if %ERRORLEVEL%==0 set "PY_CMD=python"

if not defined PY_CMD (
    if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PY_CMD=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
)
if not defined PY_CMD (
    for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do (
        if exist "%%D\python.exe" set "PY_CMD=%%D\python.exe"
    )
)
if not defined PY_CMD (
    py -3 --version >nul 2>nul
    if %ERRORLEVEL%==0 set "PY_CMD=py -3"
)

if not defined PY_CMD (
    echo [ERROR] Python 3 not found. Please install Python 3 first.
    pause
    exit /b 1
)

if "%PY_CMD%"=="py -3" (
    py -3 "%TARGET%" %*
) else (
    "%PY_CMD%" "%TARGET%" %*
)
endlocal
