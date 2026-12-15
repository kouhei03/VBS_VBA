@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-VpnConnection | Format-Table -AutoSize Name,ServerAddress,ConnectionStatus"
pause
