@echo off
rem Double-click to remove Snakey from desktop Excel (this Windows user only).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0snakey-setup.ps1" -Uninstall
echo.
pause
