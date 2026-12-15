@echo off
chcp 65001 >nul
setlocal
netsh interface show interface
powershell -NoProfile -Command "Get-NetAdapter | Select-Object Name,InterfaceDescription,Status,LinkSpeed,MacAddress | Format-Table -AutoSize"
pause
