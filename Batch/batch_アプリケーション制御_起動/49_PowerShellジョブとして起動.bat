@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "ARGS=コマンドライン引数（空欄可）: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$j=Start-Job -ArgumentList '%APP%','%ARGS%' -ScriptBlock { param($app,$args) Start-Process -FilePath $app -ArgumentList $args -Wait }; Start-Sleep -Seconds 1; Get-Job"
pause
