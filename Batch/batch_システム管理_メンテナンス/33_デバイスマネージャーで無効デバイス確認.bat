@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-PnpDevice | Where-Object Status -ne 'OK' | Select-Object Status,Class,FriendlyName,InstanceId | Format-Table -AutoSize"
pause
