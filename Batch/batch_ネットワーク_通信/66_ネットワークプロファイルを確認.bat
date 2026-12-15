@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-NetConnectionProfile | Format-List"
pause
