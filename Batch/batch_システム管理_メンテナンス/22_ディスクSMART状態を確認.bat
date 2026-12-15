@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-PhysicalDisk | Select-Object DeviceId,FriendlyName,MediaType,HealthStatus,OperationalStatus,Size | Format-Table -AutoSize"
pause
