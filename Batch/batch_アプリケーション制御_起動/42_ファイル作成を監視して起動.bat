@echo off
chcp 65001 >nul
setlocal
set /p "WATCH=監視フォルダ: "
set /p "APP=起動するアプリの exe パス: "
set /p "PATTERN=監視するファイル名（例: *.csv）: "
if not exist "%WATCH%\*" echo 監視フォルダが見つかりません。 & exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$w=New-Object IO.FileSystemWatcher('%WATCH%','%PATTERN%'); $w.EnableRaisingEvents=$true; $a=Wait-Event -Timeout 300; if($a){Start-Process -FilePath '%APP%'; Write-Host '検知して起動しました。'}else{Write-Host 'タイムアウトしました。'}"
pause
