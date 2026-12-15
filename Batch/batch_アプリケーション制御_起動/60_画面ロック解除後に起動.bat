@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "while(Get-CimInstance Win32_Process -Filter \"Name='LockApp.exe'\" -ErrorAction SilentlyContinue){Start-Sleep -Seconds 2}; Start-Process -FilePath '%APP%'; Write-Host 'ロック解除後に起動しました。'"
pause
