@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-Service | Where-Object Status -eq 'Stopped' | Select-Object Name,DisplayName,StartType | Sort-Object Name | Format-Table -AutoSize"
pause
