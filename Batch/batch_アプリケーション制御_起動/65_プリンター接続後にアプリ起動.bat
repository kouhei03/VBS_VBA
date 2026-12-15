@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "PRINTER=プリンター名またはキーワード: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$p=Get-Printer -ErrorAction SilentlyContinue | Where-Object {$_.Name -like '*%PRINTER%*'} | Select-Object -First 1; if($p){Start-Process -FilePath '%APP%'}else{Write-Host 'プリンターが見つかりません。'}"
pause
