@echo off
chcp 65001 >nul
setlocal
set /p "HOST=確認先ホスト（例: localhost）: "
set /p "PORT=確認するTCPポート: "
set /p "APP=起動するアプリの exe パス: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$c=Test-NetConnection -ComputerName '%HOST%' -Port %PORT% -InformationLevel Quiet -WarningAction SilentlyContinue; if($c){Start-Process -FilePath '%APP%'}else{Write-Host 'ポートが利用可能ではありません。'}"
pause
