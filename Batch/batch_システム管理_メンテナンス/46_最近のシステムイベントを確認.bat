@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-WinEvent -FilterHashtable @{LogName='System';Level=1,2,3} -MaxEvents 100 | Select-Object TimeCreated,LevelDisplayName,ProviderName,Id,Message | Format-Table -Wrap"
pause
