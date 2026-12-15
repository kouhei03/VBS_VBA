@echo off
chcp 65001 >nul
setlocal
sc query schedule
powershell -NoProfile -Command "Get-ScheduledTask | Where-Object State -ne 'Disabled' | Select-Object TaskName,State,TaskPath | Sort-Object TaskPath,TaskName | Format-Table -AutoSize"
pause
