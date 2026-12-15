@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-PnpDevice -Class Bluetooth -PresentOnly | Select-Object Status,Class,FriendlyName,InstanceId | Format-Table -AutoSize"
pause
