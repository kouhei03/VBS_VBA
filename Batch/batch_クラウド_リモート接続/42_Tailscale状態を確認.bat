@echo off
chcp 65001 >nul
setlocal
where tailscale >nul 2>&1
if errorlevel 1 echo Tailscaleが必要です。 & exit /b 1
tailscale status
tailscale ip -4
pause
