@echo off
chcp 65001 >nul
setlocal
set /p "PORT=ポート番号: "
if "%PORT%"=="" exit /b 1
powershell -NoProfile -Command "$c=Get-NetTCPConnection -LocalPort %PORT% -ErrorAction SilentlyContinue; $c | Select-Object LocalAddress,LocalPort,State,OwningProcess; $c | ForEach-Object {Get-Process -Id $_.OwningProcess -ErrorAction SilentlyContinue | Select-Object Id,ProcessName,Path}"
pause
