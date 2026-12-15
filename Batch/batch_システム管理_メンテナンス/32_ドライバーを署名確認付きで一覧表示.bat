@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-CimInstance Win32_PnPSignedDriver | Select-Object DeviceName,DriverProviderName,DriverVersion,IsSigned,DriverDate | Sort-Object DeviceName | Format-Table -AutoSize"
pause
