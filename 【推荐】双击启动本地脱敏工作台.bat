@echo off
chcp 65001 >nul
setlocal
set "PYTHONUTF8=1"
set "TOOL_DIR=%~dp0"
set "TARGET=%TOOL_DIR%scripts\workbench_server.py"
set "PY_CMD="

if exist "%TOOL_DIR%runtime\python-win\python.exe" set "PY_CMD=%TOOL_DIR%runtime\python-win\python.exe"

if not defined PY_CMD (
    for /f "delims=" %%P in ('where python 2^>nul') do (
        echo "%%P" | findstr /I "WindowsApps" >nul
        if errorlevel 1 (
            if not defined PY_CMD (
                "%%P" --version >nul 2>nul
                if not errorlevel 1 set "PY_CMD=%%P"
            )
        )
    )
)

if not defined PY_CMD (
    if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" set "PY_CMD=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
)
if not defined PY_CMD (
    if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PY_CMD=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
)
if not defined PY_CMD (
    for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do (
        if not defined PY_CMD (
            if exist "%%D\python.exe" set "PY_CMD=%%D\python.exe"
        )
    )
)
if not defined PY_CMD (
    py -3 --version >nul 2>nul
    if not errorlevel 1 set "PY_CMD=py -3"
)

if not defined PY_CMD (
    echo [ERROR] Python 3 not found. Please install Python 3.9+ or use the Win Portable package.
    pause
    exit /b 1
)

if "%PY_CMD%"=="py -3" (
    py -3 "%TARGET%" %*
) else (
    "%PY_CMD%" "%TARGET%" %*
)
if errorlevel 1 (
    echo.
    echo [INFO] Process exited with an error. Press any key to close.
    pause
)
endlocal
