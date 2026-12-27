@echo off
chcp 65001 >nul
setlocal
set "PS1=%~dp0scripts\setup_desktop.ps1"
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%"
pause
endlocal
