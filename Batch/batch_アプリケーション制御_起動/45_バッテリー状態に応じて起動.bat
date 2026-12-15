@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$b=Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue; if(-not $b){Write-Host 'デスクトップまたは電源状態不明です。'; Start-Process -FilePath '%APP%'; exit}; $ac=$b.BatteryStatus -eq 1; if($ac){Start-Process -FilePath '%APP%'}else{Write-Host 'バッテリー駆動中のため起動しません。'}"
pause
